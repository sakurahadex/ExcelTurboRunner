using System.Globalization;
using System.Text.RegularExpressions;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal sealed partial class MemoryCalculator
{
    private object? Function(string sheet,string fn,List<Expr> args)
    {
        int n=args.Count;
        object? A(int i=0)=>i<n?args[i]():throw new NeedsExcelFallback();
        double N(int i=0)=>D(A(i));
        int I(int i=0)=>checked((int)N(i));
        string T(int i=0)=>S(A(i));
        switch(fn)
        {
            case "TRUE":return true;
            case "FALSE":return false;
            case "NA":throw new Fault(NA);
            case "IF":return Truth(A())?A(1):n>2?A(2):false;
            case "CHOOSE":int choice=I();return choice>=1&&choice<n?A(choice):throw new Fault(Value);
            case "IFERROR":case "IFNA":
                try {return Scalar(A());}
                catch(Fault f) when(fn=="IFERROR"||f.Error.Code==NA){return A(1);}
            case "ISNUMBER":case "ISTEXT":case "ISBLANK":case "ISNA":case "ISERROR":
                try
                {
                    var value=Scalar(A());
                    return fn switch{"ISNUMBER"=>value is double,"ISTEXT"=>value is string,"ISBLANK"=>value==null,_=>false};
                }
                catch(Fault f){return fn=="ISERROR"||fn=="ISNA"&&f.Error.Code==NA;}
            case "NOT":return !Truth(A());
            case "AND":case "OR":
                bool result=fn=="AND",any=false;
                foreach(var arg in args)
                {
                    var v=arg();
                    IEnumerable<object?> items=v is Area area?Values(area):[v];
                    foreach(var item in items)
                    {
                        if(v is Area && item is null or string)continue;
                        any=true;
                        if(fn=="AND")result&=Truth(item);else result|=Truth(item);
                    }
                }
                return any?result:throw new Fault(Value);
            case "INDEX":
                var r=Range(A());
                int row=I(1),col=n==3?I(2):1;
                if(n==2&&r.Height==1){col=row;row=1;}
                if(col<1||row<1)throw new NeedsExcelFallback();
                if(row>r.Height||col>r.Width)throw new Fault(Ref);
                return r.Slice(row-1,col-1,1,1);
            case "MATCH":return Match(A(),Range(A(1)),n==3?I(2):1);
            case "VLOOKUP":
                object? key=Scalar(A());
                var table=Range(A(1));
                int target=I(2);
                if(target<1)throw new Fault(Value);
                if(target>table.Width)throw new Fault(Ref);
                int at=(int)Match(key,table.Slice(0,0,table.Height,1),n==3||Truth(A(3))?1:0);
                return Read(table.At(at-1,target-1))??0d;
            case "INDIRECT":
                if(n>1&&!Truth(A(1)))throw new NeedsExcelFallback();
                string location=T();
                calls.Indirect++;
                return Address(sheet,location);
            case "OFFSET":
                var source=Range(A());
                var shifted=source.Slice(I(1),I(2),n>3?I(3):source.Height,n>4?I(4):source.Width);
                if(shifted.Width<1||shifted.Height<1)throw new NeedsExcelFallback();
                if(shifted.Row<1||shifted.Col<1||(long)shifted.Row+shifted.Height>1048577||(long)shifted.Col+shifted.Width>16385)throw new Fault(Ref);
                calls.Offset++;
                return shifted;
            case "SUMIFS":case "COUNTIFS":case "AVERAGEIFS":return Conditional(fn,args);
            case "SUMPRODUCT":return Product(args);
            case "SUM":case "AVERAGE":case "MAX":case "MIN":case "COUNT":case "COUNTA":case "AGGREGATE":return Aggregate(fn,args);
            case "INT":return Math.Floor(N());
            case "ABS":return Math.Abs(N());
            case "MOD":
                double x=N(),y=N(1);
                if(y==0)throw new Fault(Div);
                if(x!=Math.Truncate(x)||y!=Math.Truncate(y))throw new NeedsExcelFallback();
                return x-y*Math.Floor(x/y);
            case "ROUND":case "ROUNDUP":case "ROUNDDOWN":
                decimal number=(decimal)N();
                int digits=I(1);
                if(digits is < -14 or >14)throw new NeedsExcelFallback();
                decimal factor=(decimal)Math.Pow(10,digits);
                return (double)(Math.Round(number*factor,0,fn switch{"ROUND"=>MidpointRounding.AwayFromZero,
                    "ROUNDUP" when number<0=>MidpointRounding.ToNegativeInfinity,"ROUNDUP"=>MidpointRounding.ToPositiveInfinity,
                    _=>MidpointRounding.ToZero})/factor);
            case "LEFT":case "RIGHT":case "MID":
                string s=T();
                int count=fn=="MID"?I(2):n==1?1:I(1);
                int start=fn=="MID"?I(1)-1:fn=="LEFT"?0:Math.Max(0,s.Length-count);
                if(count<0||start<0)throw new Fault(Value);
                return start>=s.Length?"":s.Substring(start,Math.Min(count,s.Length-start));
            case "LEN":return (double)T().Length;
            case "TRIM":return string.Join(" ",T().Split(' ',StringSplitOptions.RemoveEmptyEntries));
            case "LOWER":return T().ToLowerInvariant();
            case "UPPER":return T().ToUpperInvariant();
            case "SEARCH":
                string sought=T(),haystack=T(1);
                if(sought.IndexOfAny(['*','?','~'])>=0)throw new NeedsExcelFallback();
                int offset=n>2?I(2)-1:0;
                if(offset<0||offset>haystack.Length)throw new Fault(Value);
                int hit=haystack.IndexOf(sought,offset,StringComparison.OrdinalIgnoreCase);
                return hit<0?throw new Fault(Value):(double)(hit+1);
            case "N":return Scalar(A()) switch{double v=>v,bool v=>v?1d:0d,_=>0d};
            case "VALUE":return Numeric(Scalar(A()));
            case "TEXT":
                string fmt=T(1).ToLowerInvariant();
                if(fmt.Length is 0 or >100)throw new NeedsExcelFallback();
                var input=Scalar(A());
                if(input is string str && !TryNumericText(str,out _))return str;
                var numeric=Numeric(input);
                if(Regex.IsMatch(fmt,@"^(?:#,##)?0+(?:\.0+)?%?$",RegexOptions.NonBacktracking))
                    return numeric.ToString(fmt,Inv);
                if(Regex.IsMatch(fmt,@"^(?:y{2,4}|m{1,2}|d{1,2})(?:[-/ .]?(?:y{2,4}|m{1,2}|d{1,2})){0,2}$",RegexOptions.NonBacktracking))
                    return Date(numeric).ToString((fmt.Length==1?"%":"")+fmt.Replace('m','M'),Inv);
                throw new NeedsExcelFallback();
            case "DAY":case "MONTH":case "YEAR":
                double serial=Numeric(Scalar(A()));
                if(!book.Date1904 && serial is >=0 and <1)return fn=="DAY"?0d:fn=="MONTH"?1d:1900d;
                var day=Date(serial);
                return (double)(fn=="DAY"?day.Day:fn=="MONTH"?day.Month:day.Year);
            case "DATE":
                int year=I();
                var date=new DateTime(year<1900?year+1900:year,1,1).AddMonths(I(1)-1).AddDays(I(2)-1);
                if(date.Year<1901)throw new NeedsExcelFallback();
                return date.ToOADate()-(book.Date1904?1462:0);
            case "DATEDIF":
                var a=Date(Numeric(Scalar(A())));var b=Date(Numeric(Scalar(A(1))));
                if(a>b)throw new Fault(Num);
                int months=(b.Year-a.Year)*12+b.Month-a.Month-(a.Day>b.Day?1:0);
                return T(2).ToUpperInvariant() switch{"D"=>(b-a).TotalDays,"Y"=>(double)(months/12),"M"=>(double)months,
                    "YM"=>(double)(months%12),_=>throw new NeedsExcelFallback()};
            default:throw new NeedsExcelFallback();
        }
    }
    private double Numeric(object? value) => value switch
    {
        double d=>d,string s=>NumericText(s),null=>0,_=>throw new NeedsExcelFallback()
    };
    private double NumericText(string s)
    {
        if(TryNumericText(s,out var number))return number;
        // Local currency, date and thousands conventions must be resolved by the host.
        if(s.Length==0 || s.All(char.IsLetter))throw new Fault(Value);
        throw new NeedsExcelFallback();
    }
    private bool TryNumericText(string text,out double number)
    {
        string s=text.Trim();
        if(double.TryParse(s,NumberStyles.Float,Inv,out number)&&double.IsFinite(number))return true;
        if(DateTime.TryParseExact(s,["yyyy-MM-dd","yyyy/MM/dd"],Inv,DateTimeStyles.None,out var date) && date.Year>=1901)
        {
            number=date.ToOADate()-(book.Date1904?1462:0);
            return number>=0;
        }
        if(s.EndsWith('%')&&double.TryParse(s.AsSpan(0,s.Length-1),NumberStyles.Float,Inv,out number)&&double.IsFinite(number))
        {number/=100;return true;}
        return false;
    }
    private DateTime Date(double value)
    {
        double day=Math.Floor(value)+(book.Date1904?1462:0);
        return day is >=61 and <=2958465?DateTime.FromOADate(day):throw new NeedsExcelFallback();
    }
}
