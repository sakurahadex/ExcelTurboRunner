using System.Buffers;
using System.Buffers.Text;
using System.IO;
using System.Text;
using Unsupported=ExcelTurboRunner.Core.Columnar.ParallelPackage.CompatibilityRequired;

namespace ExcelTurboRunner.Core.Columnar;

// Keep formula markup byte-for-byte. Unsupported row layouts retry through XmlReader.
internal static class Utf8SheetWriter
{
    internal static long Write(Stream input,Stream output,ColumnStore store,int sheet,CancellationToken token,Action<long> progress)
    {
        var cols=new ColumnData?[FormulaLexer.MaxColumn+1];
        foreach(var pair in store.Columns)if(pair.Key.SheetId==sheet)cols[pair.Key.ColIndex]=pair.Value;
        byte[] buffer=ArrayPool<byte>.Shared.Rent(1048576);
        try
        {
            int n=0;
            long written=0;
            bool started=false;
            while(true)
            {
                token.ThrowIfCancellationRequested();
                if(n==buffer.Length)throw new Unsupported();
                int read=input.Read(buffer,n,Math.Min(131072,buffer.Length-n));
                var rest=buffer.AsSpan(0,n+read);
                if(read==0)
                {
                    if(!started||rest.IndexOf("</sheetData>"u8)<0)throw new Unsupported();
                    output.Write(rest);
                    return written;
                }
                if(!started)
                {
                    int start=rest.IndexOf("<sheetData>"u8);
                    if(start<0){n+=read;continue;}
                    if(rest[..start].IndexOf("<!"u8)>=0)throw new Unsupported();
                    output.Write(rest[..(start+11)]);
                    rest=rest[(start+11)..];
                    started=true;
                }
                long previous=written;
                while(rest.IndexOf("</row>"u8) is int end && end>=0)
                {
                    token.ThrowIfCancellationRequested();
                    var row=rest[..(end+6)];
                    if(row.IndexOf("<!"u8)>=0||row.IndexOf("<?"u8)>=0||row.IndexOf("</sheetData>"u8)>=0)throw new Unsupported();
                    written+=Row(row,output,cols,store.Strings,token);
                    rest=rest[(end+6)..];
                }
                if(previous!=written)progress(written-previous);
                rest.CopyTo(buffer);
                n=rest.Length;
            }
        }
        finally{ArrayPool<byte>.Shared.Return(buffer);}
    }

    private static int Row(ReadOnlySpan<byte> xml,Stream to,ColumnData?[] columns,StringPool strings,CancellationToken token)
    {
        int count=0,from=0,pos=0;
        Span<byte> number=stackalloc byte[32];
        while(true)
        {
            int offset=xml[pos..].IndexOf("<c r=\""u8);
            if(offset<0)break;
            int start=pos+offset;
            int gt=xml[start..].IndexOf((byte)'>');
            if(gt<0)throw new Unsupported();
            gt+=start;
            pos=gt+1;
            if(!xml[pos..].StartsWith("<f"u8)||xml[gt-1]=='/')continue;
            if((count++&511)==0)token.ThrowIfCancellationRequested();
            int k=start+6,col=0,row=0;
            while(k<gt && xml[k] is >=65 and <=90)col=col*26+xml[k++]-64;
            while(k<gt && xml[k] is >=48 and <=57)row=row*10+xml[k++]-48;
            if(k>=gt||xml[k]!='"'||col<=0||col>=columns.Length||columns[col] is not { } data||row<=0||row>data.UsedRowCount)
                throw new Unsupported();
            int i=row-1;
            var tag=(CellTag)data.Tags[i];
            var header=xml[start..gt];
            if(header.IndexOfAny((byte)'\'',(byte)'\n',(byte)'\t')>=0)throw new Unsupported();
            int type=header.IndexOf(" t=\""u8);
            to.Write(xml[from..start]);
            if(type<0)to.Write(header);
            else
            {
                to.Write(header[..type]);
                var tail=header[(type+4)..];
                int quote=tail.IndexOf((byte)'"');
                if(quote<0)throw new Unsupported();
                to.Write(tail[(quote+1)..]);
            }
            switch(tag)
            {
                case CellTag.String:to.Write(" t=\"str\""u8);break;
                case CellTag.Error:to.Write(" t=\"e\""u8);break;
                case CellTag.Bool:to.Write(" t=\"b\""u8);break;
                case CellTag.Number:to.Write(" t=\"n\""u8);break;
                default:throw new InvalidDataException("存在未计算的公式缓存");
            }
            int close=xml[pos..].IndexOf((byte)'>');
            if(close<0)throw new Unsupported();
            pos+=close+1;
            if(xml[pos-2]!='/')
            {
                int f=xml[pos..].IndexOf("</f>"u8);
                if(f<0)throw new Unsupported();
                pos+=f+4;
            }
            to.Write(xml[gt..pos]);
 
            if(tag is CellTag.String or CellTag.Error)
            {
                string text=strings[data.StringOrErrorIds[i]];
                if(text.Length>0&&(char.IsWhiteSpace(text[0])||char.IsWhiteSpace(text[^1])))to.Write("<v xml:space=\"preserve\">"u8);
                else to.Write("<v>"u8);
                if(text.AsSpan().IndexOfAny("&<>\r")>=0)
                    text=text.Replace("&","&amp;").Replace("<","&lt;").Replace(">","&gt;").Replace("\r","&#xD;");
                var bytes=ArrayPool<byte>.Shared.Rent(Encoding.UTF8.GetMaxByteCount(text.Length));
                try{to.Write(bytes.AsSpan(0,Encoding.UTF8.GetBytes(text,bytes)));}
                finally{ArrayPool<byte>.Shared.Return(bytes);}
            }
            else
            {
                to.Write("<v>"u8);
                if(!Utf8Formatter.TryFormat(data.Numbers[i],number,out int len))throw new Unsupported();
                to.Write(number[..len]);
            }
            to.Write("</v>"u8);
            if(xml[pos..].StartsWith("<v>"u8)||xml[pos..].StartsWith("<v xml:space=\"preserve\">"u8))
            {
                int end=xml[pos..].IndexOf("</v>"u8);
                if(end<0)throw new Unsupported();
                pos+=end+4;
            }
            else if(xml[pos..].StartsWith("<v/>"u8))pos+=4;
            else if(xml[pos..].StartsWith("<v />"u8))pos+=5;
            if(!xml[pos..].StartsWith("</c>"u8))throw new Unsupported();
            from=pos;
        }
        to.Write(xml[from..]);
        return count;
    }
}
