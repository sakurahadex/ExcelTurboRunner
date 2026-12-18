using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace ExcelTurboRunner.Core.Columnar;

internal static class StreamingXlsxWriter
{
    internal static int Write(string source,string path,ColumnStore store,CancellationToken token,Action<long> progress)
    {
        if(File.Exists(path))throw new IOException("输出临时路径已存在");
        try{return ParallelPackage.Write(source,path,store,token,progress);}
        catch(ParallelPackage.CompatibilityRequired){File.Delete(path);token.ThrowIfCancellationRequested();}
        using var input=new FileStream(source,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
        using var archive=new ZipArchive(input,ZipArchiveMode.Read);
        using var stream=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None);
        using var output=new ZipArchive(stream,ZipArchiveMode.Create);
        var parts=new Dictionary<string,int>(StringComparer.Ordinal);
        var blocks=new Dictionary<ColumnKey,Queue<FormulaBlock>>();
        foreach(var b in store.Blocks)
        {
            token.ThrowIfCancellationRequested();
            parts[store.Parts[b.SheetId]]=b.SheetId;
            var key=new ColumnKey(b.SheetId,b.ColIndex);
            if(!blocks.TryGetValue(key,out var list))blocks.Add(key,list=new());
            list.Enqueue(b);
        }
        long written=0;
        var buffer=new byte[131072];
        foreach(var entry in archive.Entries)
        {
            token.ThrowIfCancellationRequested();
            var copy=output.CreateEntry(entry.FullName,CompressionLevel.Fastest);
            copy.LastWriteTime=entry.LastWriteTime;
            copy.ExternalAttributes=entry.ExternalAttributes;
            using var from=entry.Open();
            using var to=copy.Open();
            if(!parts.TryGetValue(entry.FullName,out int sheet))
            {
                int n;
                while((n=from.Read(buffer))!=0){token.ThrowIfCancellationRequested();to.Write(buffer,0,n);}
                continue;
            }
            using var reader=XmlReader.Create(from,new XmlReaderSettings{XmlResolver=null,DtdProcessing=DtdProcessing.Prohibit});
            using var writer=XmlWriter.Create(to,new XmlWriterSettings{Encoding=new UTF8Encoding(false),NewLineHandling=NewLineHandling.None});
            int row=0,col=0,depth=-1;
            while(reader.Read())
            {
                token.ThrowIfCancellationRequested();
                switch(reader.NodeType)
                {
                    case XmlNodeType.Element:
                        string name=reader.LocalName;
                        if(name=="sheetData"&&!reader.IsEmptyElement)depth=reader.Depth;
                        if(depth>=0 && name=="row" && reader.Depth==depth+1)
                        {
                            row=int.TryParse(reader.GetAttribute("r"),out var index)?index:row+1;
                            col=0;
                        }
                        ColumnData? data=null;
                        if(depth>=0 && name=="c" && reader.Depth==depth+2)
                        {
                            if(reader.GetAttribute("r") is string address)
                            {
                                int len=0;
                                while(len<address.Length && char.IsAsciiLetter(address[len]))len++;
                                col=FormulaLexer.Column(address.AsSpan(0,len));
                            }
                            else col++;
                            var key=new ColumnKey(sheet,col);
                            if(blocks.TryGetValue(key,out var q))
                            {
                                while(q.Count>0 && q.Peek().EndRow<row)q.Dequeue();
                                if(q.Count>0 && q.Peek().StartRow<=row)data=store.Columns[key];
                            }
                        }
                        if(data!=null)
                        {
                            WriteCell(reader,writer,data,row-1,store.Strings,token);
                            if((++written&1023)==0)progress(written);
                            break;
                        }
                        writer.WriteStartElement(reader.Prefix,name,reader.NamespaceURI);
                        writer.WriteAttributes(reader,true);
                        if(reader.IsEmptyElement)writer.WriteEndElement();
                        break;
                    case XmlNodeType.EndElement:
                        if(reader.Depth==depth)depth=-1;
                        writer.WriteFullEndElement();break;
                    case XmlNodeType.Whitespace:case XmlNodeType.SignificantWhitespace:writer.WriteWhitespace(reader.Value);break;
                    case XmlNodeType.Text:writer.WriteString(reader.Value);break;
                    case XmlNodeType.CDATA:writer.WriteCData(reader.Value);break;
                    case XmlNodeType.Comment:writer.WriteComment(reader.Value);break;
                    case XmlNodeType.ProcessingInstruction:writer.WriteProcessingInstruction(reader.Name,reader.Value);break;
                }
            }
        }
        if(written!=store.FormulaCount)throw new InvalidDataException($"公式缓存写入数量不符 {written}/{store.FormulaCount}");
        return parts.Count;
    }

    private static void WriteCell(XmlReader x,XmlWriter w,ColumnData data,int i,StringPool pool,CancellationToken token)
    {
        int depth=x.Depth;
        var tag=(CellTag)data.Tags[i];
        string ns=x.NamespaceURI,prefix=x.Prefix;
        w.WriteStartElement(prefix,x.LocalName,ns);
        while(x.MoveToNextAttribute())
        {
            if(x.Name!="t")w.WriteAttributeString(x.Prefix,x.LocalName,x.NamespaceURI,x.Value);
        }
        x.MoveToElement();
        w.WriteAttributeString("t",tag switch
        {
            CellTag.String=>"str",CellTag.Number=>"n",CellTag.Bool=>"b",CellTag.Error=>"e",
            _=>throw new InvalidDataException("公式缓存仍未计算")
        });
        bool found=false;
        x.Read();
        while(x.Depth>depth)
        {
            token.ThrowIfCancellationRequested();
            if(x.NodeType==XmlNodeType.Element && x.NamespaceURI==ns)
            {
                if(x.LocalName is "v" or "is"){x.Skip();continue;}
                if(x.LocalName=="f")
                {
                    w.WriteNode(x,true);
                    w.WriteElementString(prefix,"v",ns,tag is CellTag.String or CellTag.Error?
                        pool[data.StringOrErrorIds[i]]:data.Numbers[i].ToString("R",CultureInfo.InvariantCulture));
                    found=true;
                    continue;
                }
            }
            w.WriteNode(x,true);
        }
        if(!found)throw new InvalidDataException("工作表中的公式与扫描记录不一致");
        w.WriteEndElement();
    }
}
