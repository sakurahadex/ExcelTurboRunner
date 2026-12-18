using System.Globalization;

namespace ExcelTurboRunner.Core.Columnar;

internal sealed partial class VectorizedExecutor
{
    private static readonly Scalar ValueError=Scalar.Error("#VALUE!"), RefError=Scalar.Error("#REF!"),
        DivZero=Scalar.Error("#DIV/0!"), Na=Scalar.Error("#N/A"), NumError=Scalar.Error("#NUM!");
    private static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
    private static readonly string[] Dates=["yyyy-MM-dd","yyyy/MM/dd"];

    private Scalar Numeric(Scalar value)
    {
        if(value.Failed)return value;
        if(value.Tag!=CellTag.String)return Scalar.Num(value.Number);
        var s=value.Text!.AsSpan().Trim();
        bool percent=s.EndsWith("%");
        if(percent)s=s[..^1];
        if(double.TryParse(s,NumberStyles.Float|NumberStyles.AllowThousands,Inv,out double d))
            return Scalar.Num(percent?d/100:d);
        if(!_store.Date1904 && (s.SequenceEqual("1900-02-29")||s.SequenceEqual("1900/02/29")))return Scalar.Num(60);
        if(DateTime.TryParseExact(s,Dates,Inv,DateTimeStyles.None,out var date)&&date.Year>=1900)
            return Scalar.Num(date.ToOADate()-(_store.Date1904?1462:date<new DateTime(1900,3,1)?1:0));
        return ValueError;
    }
    private static int Compare(Scalar a,Scalar b)
    {
        static int Rank(CellTag t)=>t switch { CellTag.String=>1,CellTag.Bool=>2,_=>0 };
        if(a.Tag!=CellTag.Empty && b.Tag!=CellTag.Empty && a.Tag!=b.Tag)return Rank(a.Tag)-Rank(b.Tag);
        if(a.Tag==CellTag.String||b.Tag==CellTag.String)return string.Compare(a.Text??"",b.Text??"",StringComparison.OrdinalIgnoreCase);
        return a.Number.CompareTo(b.Number);
    }
    private static bool Test(int cmp,string op)=>op switch
    {
        "="=>cmp==0,"<>"=>cmp!=0,">"=>cmp>0,"<"=>cmp<0,">="=>cmp>=0,"<="=>cmp<=0,_=>false
    };
    private Scalar Eval(Expr e,Frame f)
    {
        if(_serial||e.Shared is not { } shared)return EvalCore(e,f);
        int i=f.Row-shared.Start;
        int page=i>>8;
        lock(shared.Stripes[page&15])
        {
            var slot=shared.Data[page]??=new();
            i&=255;
            if(slot.Ready[i])
            {
                Interlocked.Increment(ref CseSaved);
                shared.Reused=true;
                Mark(_reuseMask,f.Id,f.Row);
                return slot.Values[i];
            }
            var value=EvalCore(e,f);
            slot.Values[i]=value;
            slot.Ready[i]=true;
            return value;
        }
    }

    private Scalar EvalCore(Expr e,Frame f)
    {
        var args=e.Args;
        int n=args.Length;
        Scalar Raw(int i)=>i<n?Eval(args[i],f):ValueError;
        Scalar Arg(int i)=>One(Raw(i));
        Scalar Num(int i)=>Numeric(Arg(i));
        string op=e.Op;
        switch(op)
        {
            case "literal":return e.Literal;
            case "ref":return Reference(e.Address,f.Sheet,f.Col,f.Row);
            case "TRUE":case "FALSE":return Scalar.Bool(op=="TRUE");
            case "IF":
                var test=Num(0);
                if(test.Failed)return test;
                return test.Number!=0?Raw(1):n<3?Scalar.Bool(false):Raw(2);
            case "IFERROR":case "IFNA":
                var tried=Arg(0);
                return tried.Failed && (op=="IFERROR"||tried==Na)?Raw(1):tried;
            case "ISERROR":return Scalar.Bool(Arg(0).Failed);
            case "ISNA":return Scalar.Bool(Arg(0)==Na);
            case "ISNUMBER":return Scalar.Bool(Arg(0).Tag==CellTag.Number);
            case "SUMIFS":case "AVERAGEIFS":case "COUNTIFS":return Group(op,args,f);
            case "INDEX":case "MATCH":case "VLOOKUP":return Lookup(op,args,f);
            case "SUM":case "COUNT":case "AVERAGE":case "MAX":case "MIN":case "AGGREGATE":
            case "AND":case "OR":return Reduce(op,args,f);
            case "INDIRECT":
                var address=Arg(0);
                if(address.Failed)return address;
                if(n>1 && Num(1).Number==0)throw new MicroFallbackEvaluator.Required(op);
                return Resolve(address.Display(),f.Sheet);
            case "OFFSET":
                var origin=Raw(0);
                if(!origin.Range)return origin.Failed?origin:ValueError;
                var dy=Num(1);if(dy.Failed)return dy;
                var dx=Num(2);if(dx.Failed)return dx;
                var r=origin.Area;
                var h=n>3?Num(3):Scalar.Num(r.Height);if(h.Failed)return h;
                var w=n>4?Num(4):Scalar.Num(r.Width);if(w.Failed)return w;
                if(h.Number<1 || w.Number<1)return RefError;
                int top=r.Top+(int)dy.Number,left=r.Left+(int)dx.Number;
                if((int)dy.Number==0)_counters.Value!.Data.Offsets++;
                return Scalar.Ref(new(r.Sheet,left,top,left+(int)w.Number-1,top+(int)h.Number-1));
        }
        // Unknown calls can accept ranges. Never coerce their arguments to
        // scalars first, or an artificial #VALUE! would hide the fallback.
        if(n==0 || op is not ("&" or "=" or "<>" or ">" or ">=" or "<" or "<=" or "LEN" or
            "LEFT" or "RIGHT" or "MID" or "N" or "TEXT" or "VALUE" or "NOT" or "neg" or "%" or
            "+" or "-" or "*" or "/" or "^" or "ABS" or "INT" or "ROUND" or "YEAR" or "MONTH" or "DAY" or "DATEDIF"))
            throw new MicroFallbackEvaluator.Required(op);
        var a=Arg(0);
        if(a.Failed)return a;
        var b=n>1?Arg(1):default;
        if(b.Failed)return b;
        var c=n>2?Arg(2):default;
        if(c.Failed)return c;
        switch(op)
        {
            case "&":return Scalar.Str(a.Display()+b.Display());
            case "=":case "<>":case ">":case ">=":case "<":case "<=":return Scalar.Bool(Test(Compare(a,b),op));
            case "LEN":return Scalar.Num(a.Display().Length);
            case "LEFT":case "RIGHT":case "MID":
                string s=a.Display();
                var length=Numeric(op=="MID"?c:n>1?b:Scalar.Num(1));
                if(length.Failed||length.Number<0)return ValueError;
                int size=(int)Math.Min(length.Number,s.Length);
                var start=op=="MID"?Numeric(b):Scalar.Num(1);
                if(start.Failed||start.Number<1)return ValueError;
                int index=op=="RIGHT"?s.Length-size:(int)Math.Min(start.Number-1,s.Length);
                return Scalar.Str(s.Substring(index,Math.Min(size,s.Length-index)));
            case "N":return Scalar.Num(a.Number);
            case "TEXT":return Format(a,b.Display());
        }
        var av=Numeric(a);if(av.Failed)return av;
        var bv=Numeric(b);if(bv.Failed)return bv;
        double x=av.Number,y=bv.Number;
        switch(op)
        {
            case "VALUE":return av;
            case "NOT":return Scalar.Bool(x==0);
            case "neg":return Scalar.Num(-x);
            case "%":return Scalar.Num(x/100);
            case "+":return Scalar.Num(x+y);
            case "-":return Scalar.Num(x-y);
            case "*":return Scalar.Num(x*y);
            case "/":return y==0?DivZero:Scalar.Num(x/y);
            case "^":return x==0 && y==0?NumError:Scalar.Num(Math.Pow(x,y));
            case "ABS":return Scalar.Num(Math.Abs(x));
            case "INT":return Scalar.Num(Math.Floor(x));
            case "ROUND":
                if(y>308)return av;
                if(y< -308)return Scalar.Num(0);
                if(y is >=0 and <=15 && Math.Abs(x) is >=1e-16 and <1e15)
                    return Scalar.Num((double)Math.Round((decimal)x,(int)y,MidpointRounding.AwayFromZero));
                double factor=Math.Pow(10,(int)y);
                if(!double.IsFinite(x*factor))return av;
                return Scalar.Num(Math.Round(x*factor,MidpointRounding.AwayFromZero)/factor);
            case "YEAR":case "MONTH":case "DAY":case "DATEDIF":return DateFunction(op,x,y,c.Display());
            default:throw new MicroFallbackEvaluator.Required(op);
        }
    }

    private DateTime Date(double serial)
    {
        double day=Math.Floor(serial);
        return DateTime.FromOADate(day+(_store.Date1904?1462:day<60?1:0));
    }
    private Scalar DateFunction(string fn,double x,double y,string unit)
    {
        if(x<0 || x>=2958466 || _store.Date1904 && x>=2957004)return NumError;
        var start=Date(x);
        if(fn!="DATEDIF")
        {
            if(!_store.Date1904 && x<1)return Scalar.Num(fn=="YEAR"?1900:fn=="MONTH"?1:0);
            if(!_store.Date1904 && (int)x==60)return Scalar.Num(fn=="YEAR"?1900:fn=="MONTH"?2:29);
            return Scalar.Num(fn=="YEAR"?start.Year:fn=="MONTH"?start.Month:start.Day);
        }
        if(y<x || y>=2958466 || _store.Date1904 && y>=2957004)return NumError;
        var end=Date(y);
        int months=(end.Year-start.Year)*12+end.Month-start.Month-(end.Day<start.Day?1:0);
        return unit.ToUpperInvariant() switch
        {
            "Y"=>Scalar.Num(months/12),"M"=>Scalar.Num(months),"D"=>Scalar.Num(Math.Floor(y)-Math.Floor(x)),
            "YM"=>Scalar.Num(months%12),"YD"=>Scalar.Num((end-start.AddYears(months/12)).Days),
            "MD"=>Scalar.Num(end.Day-start.Day+(end.Day<start.Day?end.AddDays(-end.Day).Day:0)),_=>NumError
        };
    }
    // Excel uses the same letter for months and minutes. Only examine adjacent
    // time tokens, skipping separators but respecting escaped and quoted literals.
    internal static string FormatDateTime(DateTime date, string pattern)
    {
        bool twelve = pattern.Contains("AM/PM",StringComparison.OrdinalIgnoreCase);
        var output = new System.Text.StringBuilder();
        char previous = '\0';
        for (int i = 0; i < pattern.Length;)
        {
            char token = char.ToLowerInvariant(pattern[i]);
            if (pattern.AsSpan(i).StartsWith("AM/PM",StringComparison.OrdinalIgnoreCase))
            {
                output.Append("tt"); i+=5; previous='\0'; continue;
            }
            if (token == '"' || token == '\\')
            {
                int end = token == '"' ? pattern.IndexOf('"', i+1) : i+1;
                if (end < 0 || end >= pattern.Length) throw new FormatException();
                output.Append(pattern,i,end-i+1); i=end+1; previous='\0'; continue;
            }
            if ("ymdhs".Contains(token))
            {
                int j=i+1;
                while(j<pattern.Length && char.ToLowerInvariant(pattern[j])==token) j++;
                int next=j;
                while(next<pattern.Length && (pattern[next]==':' || char.IsWhiteSpace(pattern[next]))) next++;
                bool minutes = j-i<=2 && (previous=='h' || next<pattern.Length && char.ToLowerInvariant(pattern[next])=='s');
                output.Append(token switch { 'm' when !minutes=>'M', 'h' when !twelve=>'H', _=>token },j-i);
                previous=token; i=j; continue;
            }
            if (!char.IsWhiteSpace(token) && token!=':') previous='\0';
            output.Append(pattern[i++]);
        }
        return date.ToString((output.Length==1?"%":"")+output,Inv);
    }

    private Scalar Format(Scalar v,string pattern)
    {
        var n=Numeric(v);
        if(n.Failed)return v;
        if(pattern.Length==0)return Scalar.Str("");
        if(pattern.Length>255)return ValueError;
        string fmt=pattern.ToLowerInvariant();
        try
        {
            if(fmt.IndexOfAny(['y','m','d','h','s'])>=0)
            {
                if(n.Number<0||n.Number>=2958466)return ValueError;
                return Scalar.Str(FormatDateTime(Date(n.Number).AddDays(n.Number-Math.Floor(n.Number)),pattern));
            }
            if(fmt=="general")return Scalar.Str(n.Display());
            return Scalar.Str(n.Number.ToString(pattern,Inv));
        }
        catch(FormatException){return ValueError;}
    }

    private Scalar Reduce(string op,Expr[] args,Frame f)
    {
        bool aggregate=op=="AGGREGATE",ignore=false;
        int from=0;
        if(aggregate)
        {
            if(args.Length<3)return ValueError;
            var code=One(Eval(args[0],f));if(code.Failed)return code;
            var opt=One(Eval(args[1],f));if(opt.Failed)return opt;
            ignore=opt.Number is 2 or 3 or 6 or 7;
            op=code.Number switch {1=>"AVERAGE",2=>"COUNT",4=>"MAX",5=>"MIN",9=>"SUM",_=>""};
            if(op==""||opt.Number!=6)throw new MicroFallbackEvaluator.Required("AGGREGATE");
            from=2;
        }
        double result=0;
        int count=0;
        for(int i=from;i<args.Length;i++)
        {
            var v=Eval(args[i],f);
            var area=v.Area;
            int rows=v.Range?Rows(area):1,cols=v.Range?area.Width:1;
            for(int row=0;row<rows;row++)
            for(int col=0;col<cols;col++)
            {
                if((col&255)==0)token.ThrowIfCancellationRequested();
                var item=v.Range?Read(area.Sheet,area.Left+col,area.Top+row):v;
                if(item.Failed){if(ignore||op=="COUNT")continue;return item;}
                if(v.Range && item.Tag!=CellTag.Number && !(item.Tag==CellTag.Bool && op is "AND" or "OR"))continue;
                var num=Numeric(item);
                if(num.Failed){if(ignore||op=="COUNT")continue;return num;}
                double d=num.Number;
                result=op switch
                {
                    "MAX"=>count==0?d:Math.Max(d,result),"MIN"=>count==0?d:Math.Min(d,result),
                    "AND"=>(count==0||result!=0)&&d!=0?1:0,"OR"=>result!=0||d!=0?1:0,_=>result+d
                };
                count++;
            }
        }
        return op switch
        {
            "COUNT"=>Scalar.Num(count),"AVERAGE"=>count==0?DivZero:Scalar.Num(result/count),
            "AND" or "OR"=>count==0?ValueError:Scalar.Bool(result!=0),_=>Scalar.Num(result)
        };
    }
}
