using System.Buffers;
using System.Buffers.Text;
using System.IO;

namespace ExcelTurboRunner.Core.Columnar;

// A streaming filter in front of XmlReader. A run is interchangeable only
// when every byte matches except the verified row digits in r attributes.
// Styles, shared ids, order, optional cached values and all other bytes must
// match. Noncanonical rows and chunk boundaries pass through unmodified.
internal sealed class SharedRowStream(Stream source, CancellationToken token, Action pulse) : Stream
{
    private readonly byte[] _buffer = ArrayPool<byte>.Shared.Rent(2*1024*1024);
    private readonly Dictionary<int,int> _ends=[];
    private readonly List<int> _positions=[];
    private int _start,_length;
    private bool _disabled, _angle;
    internal int EndRow(int row) => _ends.Remove(row,out int end) ? end : row;

    public override int Read(byte[] data,int offset,int count) => Read(data.AsSpan(offset,count));
    public override int Read(Span<byte> destination)
    {
        token.ThrowIfCancellationRequested();
        if(_start==_length)
        {
            _start=0;
            int n=0;
            while(n<_buffer.Length)
            {
                token.ThrowIfCancellationRequested();
                int got=source.Read(_buffer.AsSpan(n,Math.Min(131072,_buffer.Length-n)));
                if(got==0)break;
                n+=got;
            }
            if(n==0){_length=0;return 0;}
            var bytes=_buffer.AsSpan(0,n);
            _disabled |= (_angle && bytes[0]=='!') || bytes.IndexOf("<!"u8)>=0;
            _angle=bytes[^1]=='<';
            _length=_disabled ? n : Compact(bytes);
            pulse();
        }
        int available=Math.Min(destination.Length,_length-_start);
        _buffer.AsSpan(_start,available).CopyTo(destination);
        _start+=available;
        return available;
    }

    private int Compact(Span<byte> data)
    {
        int scan=0, copyFrom=0, written=0;
        while(scan<data.Length)
        {
            int next=data[scan..].IndexOf("<row r=\""u8);
            if(next<0)break;
            int pos=scan+next;
            int end=data[pos..].IndexOf("</row>"u8);
            if(end<0)break;
            int length=end+6;
            scan=pos+length;
            var row=data.Slice(pos,length);
            if(!Pattern(row,out int first,out int digits)) continue;
            int last=first;
            while(scan<=data.Length-length && last<FormulaLexer.MaxRow &&
                  Matches(row,data.Slice(scan,length),last+1,digits))
            {
                ++last;
                scan+=length;
            }
            if(last==first)continue;
            _ends.Add(first,last);
            int bytes=pos+length-copyFrom;
            data.Slice(copyFrom,bytes).CopyTo(data[written..]);
            written+=bytes;
            copyFrom=scan;
        }
        data[copyFrom..].CopyTo(data[written..]);
        return written+data.Length-copyFrom;
    }

    private bool Pattern(ReadOnlySpan<byte> row,out int first,out int digits)
    {
        _positions.Clear();
        if(!Utf8Parser.TryParse(row[8..],out first,out digits) || first<1 || digits>7 ||
            row[8]=='0' || !row[(8+digits)..].StartsWith("\">"u8)) return false;
        var number=row.Slice(8,digits);
        _positions.Add(8);
        int at=10+digits;
        while(at<row.Length-6)
        {
            if(!row[at..].StartsWith("<c r=\""u8))return false;
            at+=6;
            int col=at;
            while(at<row.Length && row[at] is >=65 and <=90)at++;
            if(at-col is <1 or >3 || !row[at..].StartsWith(number))return false;
            _positions.Add(at);
            at+=digits;
            ReadOnlySpan<byte> prefix="\"><f t=\"shared\" si=\""u8;
            if(!row[at..].StartsWith(prefix)) return false;
            at+=prefix.Length;
            if(!Utf8Parser.TryParse(row[at..],out uint _,out int len))return false;
            at+=len;
            if(!row[at..].StartsWith("\"/>"u8))return false;
            at+=3;
            if(row[at..].StartsWith("<v>"u8))
            {
                int value=row[(at+3)..].IndexOf((byte)'<');
                if(value<0)return false;
                at+=3+value;
                if(!row[at..].StartsWith("</v>"u8))return false;
                at+=4;
            }
            if(!row[at..].StartsWith("</c>"u8))return false;
            at+=4;
        }
        return _positions.Count>1 && at==row.Length-6;
    }

    private bool Matches(ReadOnlySpan<byte> first,ReadOnlySpan<byte> other,int expected,int digits)
    {
        Span<byte> number=stackalloc byte[8];
        if(!expected.TryFormat(number,out int length) || length!=digits)return false;
        int from=0;
        foreach(int at in _positions)
        {
            if(!first[from..at].SequenceEqual(other[from..at]) ||
               !other.Slice(at,digits).SequenceEqual(number[..digits]))return false;
            from=at+digits;
        }
        return first[from..].SequenceEqual(other[from..]);
    }

    private bool _returned;
    protected override void Dispose(bool disposing)
    {
        if(disposing && !_returned){_returned=true; ArrayPool<byte>.Shared.Return(_buffer);}
        base.Dispose(disposing);
    }
    public override bool CanRead=>true;
    public override bool CanSeek=>false;
    public override bool CanWrite=>false;
    public override long Length=>throw new NotSupportedException();
    public override long Position {get=>throw new NotSupportedException(); set=>throw new NotSupportedException();}
    public override void Flush(){}
    public override long Seek(long offset, SeekOrigin origin)=>throw new NotSupportedException();
    public override void SetLength(long value)=>throw new NotSupportedException();
    public override void Write(byte[] data,int offset,int count)=>throw new NotSupportedException();
}
