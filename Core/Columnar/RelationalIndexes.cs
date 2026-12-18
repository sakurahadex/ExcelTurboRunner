using System.Collections.Concurrent;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace ExcelTurboRunner.Core.Columnar;

internal sealed partial class VectorizedExecutor
{
    // Join keys never parse numeric text. Group keys do. The dictionaries cannot
    // accidentally accept a key produced for the other family of operators.
    private readonly record struct JoinKey(CellTag Kind,double Number,string? Text)
    {
        public JoinKey(Scalar s):this(s.Tag,s.Number,s.Text){}
        public bool Equals(JoinKey other)=>Kind==other.Kind && Number==other.Number &&
            string.Equals(Text,other.Text,StringComparison.OrdinalIgnoreCase);
        public override int GetHashCode()=>HashCode.Combine(Kind,Number,Text?.GetHashCode(StringComparison.OrdinalIgnoreCase)??0);
    }
    private readonly record struct WeakKey(CellTag Kind,double Number,string? Text)
    {
        public static WeakKey From(Scalar s)
        {
            if(s.Tag==CellTag.String)
            {
                if(s.Text=="")return default;
                if(double.TryParse(s.Text,NumberStyles.Float,Inv,out var n)&&double.IsFinite(n))
                    return new(CellTag.Number,n,null);
            }
            return new(s.Tag,s.Number,s.Text);
        }
        public bool Equals(WeakKey other)=>Kind==other.Kind && Number==other.Number &&
            string.Equals(Text,other.Text,StringComparison.OrdinalIgnoreCase);
        public override int GetHashCode()=>HashCode.Combine(Kind,Number,Text?.GetHashCode(StringComparison.OrdinalIgnoreCase)??0);
    }

    // Common small tuples stay inline. Only very wide conditions need overflow storage.
    [InlineArray(6)] private struct Slots<T> { private T _first; }
    private struct TupleKey<T> : IEquatable<TupleKey<T>> where T:struct,IEquatable<T>
    {
        private Slots<T> _items;
        private T[]? _extra;
        public int Count;
        public T this[int i]
        {
            get=>i<6?_items[i]:_extra![i-6];
            set { if(i<6)_items[i]=value;else (_extra??=new T[Count-6])[i-6]=value; }
        }
        public bool Equals(TupleKey<T> other)
        {
            if(Count!=other.Count)return false;
            for(int i=0;i<Count;i++)if(!this[i].Equals(other[i]))return false;
            return true;
        }
        public override int GetHashCode()
        {
            var hash=new HashCode();
            for(int i=0;i<Count;i++)hash.Add(this[i]);
            return hash.ToHashCode();
        }
    }

    private readonly record struct Shape(Region Values,TupleKey<Region> Criteria);
    private readonly record struct Bin(double Sum,long Count,string? Error=null);
    private readonly ConcurrentDictionary<Shape,Lazy<Dictionary<TupleKey<WeakKey>,Bin>>> _groups=new();
    private readonly ConcurrentDictionary<Region,Lazy<Dictionary<JoinKey,int>>> _joins=new();

    private static V Get<K,V>(ConcurrentDictionary<K,Lazy<V>> map,K key,Func<K,V> build) where K:notnull
    {
        if(!map.TryGetValue(key,out var entry))
            entry=map.GetOrAdd(key,static (k,make)=>new Lazy<V>(()=>make(k)),build);
        try { return entry.Value; }
        catch(Deferred){map.TryRemove(new KeyValuePair<K,Lazy<V>>(key,entry));throw;}
    }

    private Dictionary<JoinKey,int> BuildJoin(Region area)
    {
        var index=new Dictionary<JoinKey,int>();
        int rows=Rows(area);
        for(int i=0;i<rows;i++)
        for(int j=0;j<area.Width;j++)
        {
            if(((i+j)&255)==0)token.ThrowIfCancellationRequested();
            var item=Read(area.Sheet,area.Left+j,area.Top+i);
            if(!item.Failed&&item.Tag!=CellTag.Empty)index.TryAdd(new(item),i+j+1);
        }
        return index;
    }
    private Scalar Lookup(string op,Expr[] args,Frame f)
    {
        if(args.Length<2)return ValueError;
        Scalar Arg(int i)=>One(Eval(args[i],f));
        bool index=op=="INDEX",match=op=="MATCH";
        var source=Eval(args[index?0:1],f);
        if(!source.Range)return source.Failed?source:RefError;
        var a=source.Area;
        int row=1,col=1;
        if(index)
        {
            var pos=Numeric(Arg(1));if(pos.Failed)return pos;
            var offset=args.Length>2?Numeric(Arg(2)):Scalar.Num(1);
            if(offset.Failed)return offset;
            row=(int)pos.Number;col=(int)offset.Number;
            if(a.Height==1 && args.Length==2){col=row;row=1;}
            if(row<0||col<0||row>a.Height||col>a.Width)return RefError;
            if(row==0||col==0)return Scalar.Ref(new(a.Sheet,col==0?a.Left:a.Left+col-1,row==0?a.Top:a.Top+row-1,
                col==0?a.Right:a.Left+col-1,row==0?a.Bottom:a.Top+row-1));
        }
        else
        {
            var sought=Arg(0);if(sought.Failed)return sought;
            if(sought.Tag==CellTag.Empty)sought=Scalar.Num(0);
            int mode=match?2:3;
            if(args.Length<=mode)throw new MicroFallbackEvaluator.Required(op);
            var exact=Numeric(Arg(mode));if(exact.Failed)return exact;
            if(exact.Number!=0)throw new MicroFallbackEvaluator.Required(op);
            if(match && a.Height>1 && a.Width>1)return Na;
            if(!match)
            {
                var offset=Numeric(Arg(2));if(offset.Failed)return offset;
                col=(int)offset.Number;
                if(col<1)return ValueError;
                if(col>a.Width)return RefError;
            }
            var target=match?a:a with {Right=a.Left};
            var lookup=_joins.TryGetValue(target,out var lazy)&&lazy.IsValueCreated?lazy.Value:Get(_joins,target,BuildJoin);
            _counters.Value!.Data.Joins++;
            if(sought.Text is string pattern && Wild(pattern))
            {
                row=0;
                foreach(var (k,pos) in lookup)
                {
                    token.ThrowIfCancellationRequested();
                    if(k.Text!=null && Like(k.Text,pattern) && (row==0||pos<row))row=pos;
                }
            }
            else lookup.TryGetValue(new(sought),out row);
            if(row==0)return Na;
            _counters.Value!.Data.JoinHits++;
            if(match)return Scalar.Num(row);
        }
        return Read(a.Sheet,a.Left+col-1,a.Top+row-1);
    }

    private Dictionary<TupleKey<WeakKey>,Bin> BuildGroup(Shape shape)
    {
        var ranges=shape.Criteria;
        var first=ranges[0];
        bool count=shape.Values==default;
        int rows=count?0:Rows(shape.Values);
        for(int k=0;k<ranges.Count;k++)rows=Math.Max(rows,Rows(ranges[k]));
        var bins=new Dictionary<TupleKey<WeakKey>,Bin>();
        for(int i=0;i<rows;i++)
        for(int j=0;j<first.Width;j++)
        {
            if(((i+j)&255)==0)token.ThrowIfCancellationRequested();
            var key=new TupleKey<WeakKey>{Count=ranges.Count};
            for(int k=0;k<ranges.Count;k++)
            {
                var a=ranges[k];
                key[k]=WeakKey.From(Read(a.Sheet,a.Left+j,a.Top+i));
            }
            var val=count?Scalar.Num(1):Read(shape.Values.Sheet,shape.Values.Left+j,shape.Values.Top+i);
            var prior=bins.GetValueOrDefault(key);
            if(val.Failed)bins[key]=prior with {Error=val.Text};
            if(val.Tag==CellTag.Number)bins[key]=new(prior.Sum+val.Number,prior.Count+1,prior.Error);
        }
        if(count && rows<first.Height)
        {
            var empty=new TupleKey<WeakKey>{Count=ranges.Count};
            for(int k=6;k<ranges.Count;k++)empty[k]=default;
            var prior=bins.GetValueOrDefault(empty);
            bins[empty]=prior with {Count=prior.Count+(long)(first.Height-rows)*first.Width};
        }
        return bins;
    }

    private Scalar Group(string op,Expr[] args,Frame f)
    {
        bool count=op=="COUNTIFS";
        int start=count?0:1,n=(args.Length-start)/2;
        if(n<1||args.Length!=start+2*n)return ValueError;
        var values=count?default:Eval(args[0],f);
        if(!count && !values.Range)return values.Failed?values:ValueError;
        var cols=new TupleKey<Region>{Count=n};
        var key=new TupleKey<WeakKey>{Count=n};
        string[]? tests=null;
        for(int k=0;k<n;k++)
        {
            int pos=start+k*2;
            var col=Eval(args[pos],f);
            if(!col.Range)return col.Failed?col:ValueError;
            cols[k]=col.Area;
            var first=count?cols[0]:values.Area;
            if(first.Height!=col.Area.Height||first.Width!=col.Area.Width)return ValueError;
            var expected=One(Eval(args[pos+1],f));
            // Excel matches error-valued criteria against the same error in the
            // criteria range. Errors in the range argument itself still propagate.
            if(expected.Tag==CellTag.Empty)expected=Scalar.Num(0);
            if(expected.Text is {Length:>0} text && (text[0] is '=' or '<' or '>' || Wild(text)))
            {
                int prefix=text.StartsWith("<>")||text.StartsWith("<=")||text.StartsWith(">=")?2:text[0] is '=' or '<' or '>'?1:0;
                var rest=text[prefix..];
                expected=Scalar.Str(rest);
                if(prefix!=1||text[0]!='='||Wild(rest))
                    (tests??=new string[n])[k]=prefix==0?"=":text[..prefix];
            }
            key[k]=WeakKey.From(expected);
        }
        var shape=new Shape(values.Area,cols);
        var bins=_groups.TryGetValue(shape,out var cached)&&cached.IsValueCreated?cached.Value:Get(_groups,shape,BuildGroup);
        _counters.Value!.Data.Groups++;
        Bin total=default;
        if(tests==null)bins.TryGetValue(key,out total);
        else foreach(var (actual,bin) in bins)
        {
            token.ThrowIfCancellationRequested();
            bool ok=true;
            for(int k=0;k<n && ok;k++)
            {
                var a=actual[k];var b=key[k];
                if(tests[k]==null)ok=a.Equals(b);
                else if(b.Text is string pattern && Wild(pattern))
                    ok=(a.Text!=null && Like(a.Text,pattern))!=(tests[k]=="<>");
                else if(a.Kind!=b.Kind)ok=tests[k]=="<>";
                else ok=Test(Compare(new(a.Kind,a.Number,a.Text),new(b.Kind,b.Number,b.Text)),tests[k]);
            }
            if(ok)total=new(total.Sum+bin.Sum,total.Count+bin.Count,total.Error??bin.Error);
        }
        if(total.Count>0)_counters.Value!.Data.GroupHits++;
        if(total.Error!=null)return Scalar.Error(total.Error);
        if(count)return Scalar.Num(total.Count);
        return op=="SUMIFS"?Scalar.Num(total.Sum):total.Count==0?DivZero:Scalar.Num(total.Sum/total.Count);
    }
    private static bool Wild(string pattern)=>pattern.AsSpan().IndexOfAny('*','?','~')>=0;
    private bool Like(string input,string pattern)
    {
        int i=0,p=0,star=-1,mark=0;
        while(i<input.Length)
        {
            if((i&255)==0)token.ThrowIfCancellationRequested();
            if(p<pattern.Length && pattern[p]=='*'){star=p++;mark=i;continue;}
            bool escape=p+1<pattern.Length && pattern[p]=='~' && pattern[p+1] is '*' or '?' or '~';
            int pos=escape?p+1:p;
            if(pos<pattern.Length && (!escape && pattern[pos]=='?' ||
                char.ToUpperInvariant(pattern[pos])==char.ToUpperInvariant(input[i])))
            {p=pos+1;i++;continue;}
            if(star<0)return false;
            p=star+1;i=++mark;
        }
        while(p<pattern.Length && pattern[p]=='*')p++;
        return p==pattern.Length;
    }
}
