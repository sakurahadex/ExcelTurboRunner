using System.Buffers;
using System.Buffers.Binary;
using System.IO;
using System.IO.Compression;

namespace ExcelTurboRunner.Core.Columnar;

// Only classic, unencrypted ZIP packages take the raw-copy path. The BCL
// creates the replacement members (including CRC and data descriptors).
internal static class ParallelPackage
{
    internal sealed class CompatibilityRequired : Exception;
    private sealed record Member(byte[] Header,long Offset,long Size);
    private static ushort Short(ReadOnlySpan<byte> bytes,int i)=>BinaryPrimitives.ReadUInt16LittleEndian(bytes[i..]);
    private static uint Word(ReadOnlySpan<byte> bytes,int i)=>BinaryPrimitives.ReadUInt32LittleEndian(bytes[i..]);
    private static void Put(Span<byte> bytes,int i,long value)
    {
        if(value>=uint.MaxValue)throw new CompatibilityRequired();
        BinaryPrimitives.WriteUInt32LittleEndian(bytes[i..],checked((uint)value));
    }

    private static (Member[] Items,byte[] End) DirectoryOf(FileStream input,int count,CancellationToken token)
    {
        if(input.Length>=uint.MaxValue||input.Length<22||count>=65535)throw new CompatibilityRequired();
        input.Position=input.Length-22;
        var end=new byte[22];
        input.ReadExactly(end);
        long directory=Word(end,16);
        if(Word(end,0)!=0x06054b50||Word(end,4)!=0||Short(end,8)!=count||Short(end,10)!=count||
            Short(end,20)!=0||directory+Word(end,12)!=input.Length-22)throw new CompatibilityRequired();
        input.Position=directory;
        var entries=new Member[count];
        Span<byte> fixedPart=stackalloc byte[46];
        for(int i=0;i<count;i++)
        {
            token.ThrowIfCancellationRequested();
            input.ReadExactly(fixedPart);
            if(Word(fixedPart,0)!=0x02014b50||(fixedPart[8]&1)!=0||Word(fixedPart,24)==uint.MaxValue)
                throw new CompatibilityRequired();
            var header=new byte[46+Short(fixedPart,28)+Short(fixedPart,30)+Short(fixedPart,32)];
            fixedPart.CopyTo(header);
            input.ReadExactly(header.AsSpan(46));
            entries[i]=new(header,Word(header,42),0);
        }
        if(input.Position!=input.Length-22)throw new CompatibilityRequired();
        foreach(int i in Enumerable.Range(0,count).OrderByDescending(i=>entries[i].Offset))
        {
            var item=entries[i];
            long size=directory-item.Offset;
            if(size<30L+Word(item.Header,20))throw new CompatibilityRequired();
            entries[i]=item with{Size=size};
            directory=item.Offset;
        }
        if(directory!=0)throw new CompatibilityRequired();
        return (entries,end);
    }

    internal static int Write(string source,string path,ColumnStore store,CancellationToken token,Action<long> progress)
    {
        using var input=ColumnarIo.Read(source);
        using var archive=new ZipArchive(input,ZipArchiveMode.Read,true);
        var names=archive.Entries.Select(e=>e.FullName).ToArray();
        var (entries,end)=DirectoryOf(input,names.Length,token);
        var sheets=store.Blocks.GroupBy(b=>b.SheetId).ToDictionary(g=>store.Parts[g.Key],
            g=>(Sheet:g.Key,Count:g.Sum(b=>(long)b.Length),Temp:path+"."+g.Key+".part"));
        long written=0;
        try
        {
            ColumnarIo.ForEach(sheets.OrderByDescending(p=>archive.GetEntry(p.Key)!.Length).ToArray(),token,(pair,ct)=>
            {
                using var file=ColumnarIo.Read(source);
                using var zip=new ZipArchive(file,ZipArchiveMode.Read);
                var original=zip.GetEntry(pair.Key)!;
                using var from=original.Open();
                using var part=new FileStream(pair.Value.Temp,FileMode.CreateNew,FileAccess.Write,FileShare.None);
                using var output=new ZipArchive(part,ZipArchiveMode.Create);
                var entry=output.CreateEntry(pair.Key,CompressionLevel.Fastest);
                entry.LastWriteTime=original.LastWriteTime;
                entry.ExternalAttributes=original.ExternalAttributes;
                using var to=new BufferedStream(entry.Open(),131072);
                var n=Utf8SheetWriter.Write(from,to,store,pair.Value.Sheet,ct,
                    delta=>progress(Interlocked.Add(ref written,delta)));
                if(n!=pair.Value.Count)throw new CompatibilityRequired();
            });
            if(written!=store.FormulaCount)throw new CompatibilityRequired();
            using var target=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None,131072);
            var buffer=ArrayPool<byte>.Shared.Rent(131072);
            try
            {
                for(int i=0;i<entries.Length;i++)
                {
                    token.ThrowIfCancellationRequested();
                    using var part=sheets.TryGetValue(names[i],out var p)?ColumnarIo.Read(p.Temp):null;
                    var stream=part??input;
                    if(part!=null)entries[i]=DirectoryOf(part,1,token).Items[0];
                    var item=entries[i];
                    Put(item.Header,42,target.Position);
                    stream.Position=item.Offset;
                    for(long left=item.Size;left>0;)
                    {
                        token.ThrowIfCancellationRequested();
                        int len=(int)Math.Min(buffer.Length,left);
                        stream.ReadExactly(buffer.AsSpan(0,len));
                        target.Write(buffer,0,len);
                        left-=len;
                    }
                }
                long start=target.Position;
                foreach(var e in entries){token.ThrowIfCancellationRequested();target.Write(e.Header);}
                Put(end,12,target.Position-start);
                Put(end,16,start);
                target.Write(end);
            }
            finally{ArrayPool<byte>.Shared.Return(buffer);}
            return sheets.Count;
        }
        finally { Cleanup(sheets.Values.Select(p => p.Temp)); }
    }

    internal static void Cleanup(IEnumerable<string> parts)
    {
        foreach (string part in parts)
        {
            try { File.Delete(part); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                System.Diagnostics.Trace.TraceWarning($"[临时文件] {part} {ex.Message}");
            }
        }
    }
}
