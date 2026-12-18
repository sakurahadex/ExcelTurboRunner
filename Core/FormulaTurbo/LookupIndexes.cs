using System.Collections.Concurrent;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal sealed partial class MemoryCalculator
{
    private readonly ConcurrentDictionary<Area,Lazy<Dictionary<object,int>>> indices=new();
    private sealed record GroupKey(Area? Sum,string Columns);
    private readonly record struct Bucket(double Sum,int Count,ExcelError? Error=null);
    private readonly ConcurrentDictionary<GroupKey,Lazy<Dictionary<string,Bucket>>> groups=new();
    // An upstream formula may still be pending. Do not poison the cache with a
    // faulted Lazy or remove another reader's newly completed replacement.
    private static V Cached<K,V>(ConcurrentDictionary<K,Lazy<V>> cache,K key,Func<K,V> build) where K:notnull
    {
        var lazy=cache.GetOrAdd(key,k=>new Lazy<V>(()=>build(k)));
        try{return lazy.Value;}
        catch(Pending){cache.TryRemove(new KeyValuePair<K,Lazy<V>>(key,lazy));throw;}
    }
    private static object Key(object? o)=>o switch
    {
        null=>0d,
        string s when s.Length<=255 && s.IndexOfAny(['*','?','~'])<0=>s.ToUpperInvariant(),
        double or bool=>o,_=>throw new NeedsExcelFallback()
    };
    private int Rows(Area a)
    {
        int rows=Math.Clamp(book.Last[a.Sheet]-a.Row+1,0,a.Height);
        if(a.Height==1048576 && rows<a.Height)calls.Clips++;
        return rows;
    }
    private IEnumerable<object?> Values(Area a)
    {
        int rows=Rows(a);
        for(int i=0;i<rows;i++)for(int j=0;j<a.Width;j++) yield return Read(a.At(i,j));
    }
    private double Match(object? lookup,Area a,int mode)
    {
        object key=Key(Scalar(lookup));
        if(a.Height>1&&a.Width>1) throw new NeedsExcelFallback();
        if(mode==0)
        {
            var index=Cached(indices,a,area=>
            {
                Dictionary<object,int> dict=[];
                int pos=0;
                foreach(var item in Values(area))
                {
                    pos++;
                    if(item==null) continue;
                    if(item is ExcelError)continue;
                    dict.TryAdd(item is string s?s.ToUpperInvariant():item,pos);
                }
                return dict;
            });
            return index.TryGetValue(key,out var location)?location:throw new Fault(NA);
        }
        if(key is not double number || mode is not (1 or -1))throw new NeedsExcelFallback();
        int n=0,found=0;
        double last=double.NegativeInfinity;
        foreach(var v in Values(a))
        {
            if(v is not double d || mode*d<last)throw new NeedsExcelFallback();
            last=mode*d;
            n++;
            if(last<=mode*number)found=n;
        }
        return found==0?throw new Fault(NA):found;
    }
    // Equality criteria coerce numeric text. MATCH/VLOOKUP use boxed typed keys above.
    private static string Component(object? x,bool criterion=false)
    {
        if(x is null or "")return "B;";
        if(x is ExcelError e)return "E"+e.Code+";";
        if(x is string s)
        {
            if(criterion && (s.Length is 0 or >255 || s[0] is '=' or '>' or '<' || s.IndexOfAny(['*','?','~'])>=0))
                throw new NeedsExcelFallback();
            if(double.TryParse(s, System.Globalization.NumberStyles.Float,Inv,out var num) && double.IsFinite(num))x=num;
            else return "T"+s.Length+":"+s.ToUpperInvariant();
        }
        return x switch{double d=>"N"+(d==0?0:d).ToString("R",Inv)+";",bool b=>b?"B1":"B0",_=>throw new NeedsExcelFallback()};
    }
    private double Conditional(string fn,List<Expr> args)
    {
        int start=fn=="COUNTIFS"?0:1;
        if(args.Count<start+2||(args.Count-start)%2!=0)throw new NeedsExcelFallback();
        Area? values=start==1?Range(args[0]()):null;
        List<Area> ranges=[];
        string key="";
        for(int k=start;k<args.Count;k+=2)
        {
            ranges.Add(Range(args[k]()));
            try {key+=Component(Scalar(args[k+1]())??0d,true);}
            catch(Fault error){key+=Component(error.Error);}
        }
        var first=ranges[0];
        if(ranges.Any(a=>a.Height!=first.Height||a.Width!=first.Width)||
           values is Area v && (v.Height!=first.Height||v.Width!=first.Width))throw new Fault(Value);
        var group=new GroupKey(values,string.Join("|",ranges.Select(a=>$"{a.Sheet.Length}:{a.Sheet}:{a.Row}:{a.Col}:{a.Height}:{a.Width}")));
        var bins=Cached(groups,group,_=>
        {
            Dictionary<string,Bucket> totals=[];
            int rows=ranges.Max(Rows);
            if(values is Area aggregate && aggregate.Height==1048576 && rows<aggregate.Height)calls.Clips++;
            for(int i=0;i<rows;i++)
            for(int j=0;j<first.Width;j++)
            {
                string bucket="";
                foreach(var col in ranges)
                {
                    var item=Read(col.At(i,j));
                    bucket+=Component(item);
                }
                object? amount=values.HasValue?Read(values.Value.At(i,j)):1d;
                var prev=totals.GetValueOrDefault(bucket);
                if(prev.Error!=null)continue;
                if(amount is ExcelError error){totals[bucket]=prev with {Error=error};continue;}
                if(amount is not double d)continue;
                totals[bucket]=new(prev.Sum+d,prev.Count+1);
            }
            if(values==null && rows<first.Height)
            {
                var blank=string.Concat(Enumerable.Repeat("B;",ranges.Count));
                var previous=totals.GetValueOrDefault(blank);
                totals[blank]=new(previous.Sum+(double)(first.Height-rows)*first.Width,0);
            }
            return totals;
        });
        var hit=bins.GetValueOrDefault(key);
        if(hit.Error!=null)throw new Fault(hit.Error.Code);
        return fn=="AVERAGEIFS" ? hit.Count>0?hit.Sum/hit.Count:throw new Fault(Div) : hit.Sum;
    }
    private double Aggregate(string fn,List<Expr> args)
    {
        bool ignore=fn=="AGGREGATE";
        if(ignore)
        {
            if(args.Count<3||D(args[1]())!=6)throw new NeedsExcelFallback();
            fn=D(args[0]()) switch{1=>"AVERAGE",2=>"COUNT",3=>"COUNTA",4=>"MAX",5=>"MIN",9=>"SUM",_=>throw new NeedsExcelFallback()};
        }
        double total=0,low=double.PositiveInfinity,high=double.NegativeInfinity;
        int count=0;
        foreach(var expr in args.Skip(ignore?2:0))
        {
            object? v;
            try {v=expr();}
            catch(Fault) when(ignore){continue;}
            bool range=v is Area;
            IEnumerable<object?> items=v is Area a?Values(a):[v];
            foreach(var item in items)
            {
                if(item==null || ignore && item is ExcelError) continue;
                if(fn=="COUNTA"){count++;continue;}
                if(item is ExcelError err){if(fn=="COUNT")continue;throw new Fault(err.Code);}
                if(range && item is not double)continue;
                double n=item is string text && fn is "MIN" or "MAX" ? NumericText(text) : D(item);
                count++; total+=n; low=Math.Min(low,n); high=Math.Max(high,n);
            }
        }
        return fn switch{"COUNT" or "COUNTA"=>count,"AVERAGE"=>count==0?throw new Fault(Div):total/count,
            "MAX"=>count==0?0:high,"MIN"=>count==0?0:low,_=>total};
    }
    private double Product(List<Expr> args)
    {
        var ranges=args.Select(f=>Range(f())).ToArray();
        if(ranges.Length==0 || ranges.Any(a=>a.Width!=ranges[0].Width||a.Height!=ranges[0].Height))throw new NeedsExcelFallback();
        double sum=0;
        int rows=ranges.Max(Rows);
        for(int i=0;i<rows;i++)for(int j=0;j<ranges[0].Width;j++)
        {
            double mult=1;
            foreach(var a in ranges) mult*=Read(a.At(i,j)) switch{double n=>n,ExcelError e=>throw new Fault(e.Code),_=>0};
            sum+=mult;
        }
        return sum;
    }
}
