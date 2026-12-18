using System.Collections.Concurrent;
using System.Globalization;
using static ExcelTurboRunner.Core.Solver.FormulaLexer;
using ExcelTurboRunner.Core.Solver;
using static ExcelTurboRunner.Core.Solver.FormulaReferenceParser;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal sealed class NeedsExcelFallback : Exception;
internal sealed partial class MemoryCalculator(FormulaBook book)
{
    private readonly Dictionary<CellId,object> solved=[];
    private static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
    private const string Value="#VALUE!", Ref="#REF!", NA="#N/A", Div="#DIV/0!", Num="#NUM!";
    private sealed class Fault(string code):Exception { public ExcelError Error=>new(code); }
    private sealed class Pending(CellId id):Exception { internal CellId Dependency => id; }
    private struct Counters { internal int Indirect, Offset, Clips; }
    [ThreadStatic] private static Counters calls;
    private delegate object? Expr();
    private readonly record struct Area(string Sheet,int Row,int Col,int Height,int Width)
    {
        public CellId At(int i,int j=0)=>new(Sheet,Row+i,Col+j);
        public int Size=>checked(Height*Width);
        public Area Slice(int i,int j,int h,int w)=>new(Sheet,Row+i,Col+j,h,w);
    }
    internal Dictionary<CellId,object> Compute(int cores,FormulaStats stats,CancellationToken token)
    {
        var reverse=new Dictionary<CellId,List<CellId>>();
        var counts=new Dictionary<CellId,int>();
        List<CellId> level=[];
        // A large INDEX rectangle can include the caller without reading it.
        // For SCC members demand only the actual cells touched by evaluation.
        var cyclic=book.Graph.Cycles.SelectMany(c=>c).Select(c=>c.Cell).ToHashSet();
        foreach(var (id,deps) in book.Graph.Edges)
        {
            if(cyclic.Contains(id)){counts[id]=0;level.Add(id);continue;}
            counts[id]=deps.Count;
            if(deps.Count==0) level.Add(id);
            foreach(var d in deps)
            {
                if(!reverse.TryGetValue(d,out var list)) reverse[d]=list=[];
                list.Add(id);
            }
        }
        var opts=new ParallelOptions { MaxDegreeOfParallelism=cores,CancellationToken=token };
        while(level.Count>0)
        {
            // Only ready cells enter a slice. A recurrence in one row or column
            // never holds back unrelated rows of another block in the same sheet.
            var ordered=level.OrderBy(c=>c.Sheet,StringComparer.Ordinal).ThenBy(c=>c.Column).ThenBy(c=>c.Row).ToArray();
            var slices=new List<(int Start,int End)>();
            for(int start=0;start<ordered.Length;)
            {
                int end=start+1;
                while(end<ordered.Length && end-start<256 && ordered[end].Sheet==ordered[start].Sheet &&
                    ordered[end].Column==ordered[start].Column)end++;
                slices.Add((start,end));
                start=end;
            }
            object?[] results=new object?[ordered.Length];
            Counters[] metrics=new Counters[ordered.Length];
            void Evaluate(int i)
            {
                var id=ordered[i];
                if(id.Column==0){results[i]=true;return;}
                calls=default;
                try
                {
                    var result=Scalar(new Parser(this,id.Sheet,book.Formulas[id]).Parse()());
                    if(result is not double number || double.IsFinite(number)) results[i]=result??0d;
                }
                catch(Fault error){ results[i]=error.Error; }
                catch(Pending p){results[i]=p.Dependency;}
                catch(NeedsExcelFallback) {}
                catch(Exception e) when(e is ArithmeticException or ArgumentException or FormatException)
                {
                    lock(book.Diagnostics)book.Diagnostics.Add($"内存求值 · 表索引 {Array.IndexOf(book.Sheets.Keys.ToArray(),id.Sheet)+1} · {id.Address} · 公式长度 {book.Formulas[id].Length} · {e.GetType().Name}");
                }
                metrics[i]=calls;
            }
            if(slices.Count==1)for(int i=0;i<ordered.Length;i++)Evaluate(i);
            else Parallel.ForEach(slices,opts,slice=>{for(int i=slice.Start;i<slice.End;i++)Evaluate(i);});
            token.ThrowIfCancellationRequested();
            // INDIRECT/OFFSET may discover a real dependency after static scheduling.
            // Register waits before committing this level, including same-level targets.
            for(int i=0;i<ordered.Length;i++)
                if(results[i] is CellId dependency)
                {
                    if(!reverse.TryGetValue(dependency,out var users))reverse[dependency]=users=[];
                    users.Add(ordered[i]);
                    counts[ordered[i]]=1;
                }
            List<CellId> next=[];
            for(int i=0;i<ordered.Length;i++)
            {
                var id=ordered[i];
                if(results[i] is not {} result || result is CellId) continue;
                if(id.Column!=0)solved.Add(id,result);
                stats.Indirect+=metrics[i].Indirect;
                stats.Offset+=metrics[i].Offset;
                stats.Clips+=metrics[i].Clips;
                if(reverse.TryGetValue(id,out var users)) foreach(var user in users) if(--counts[user]==0) next.Add(user);
            }
            level=next;
        }
        stats.Direct=solved.Count;
        stats.Indexes=indices.Count+groups.Count;
        return solved;
    }
    private object? Read(CellId id)
    {
        if(solved.TryGetValue(id,out var result)) return result;
        if(book.Formulas.ContainsKey(id)) throw new Pending(id);
        return book.Values.GetValueOrDefault(id);
    }
    private object? Scalar(object? v)
    {
        if(v is Area a) v=a.Size==1?Read(a.At(0)):throw new NeedsExcelFallback();
        return v is ExcelError e?throw new Fault(e.Code):v;
    }
    private double D(object? o)=>Scalar(o) switch
    {
        null=>0d,double n=>n,bool b=>b?1d:0d,_=>throw new NeedsExcelFallback()
    };
    private bool Truth(object? o)=>D(o)!=0;
    private string S(object? o)=>Scalar(o) switch
    {
        null=>"",string s=>s,bool b=>b?"TRUE":"FALSE",double n when n==0 || Math.Abs(n) is >=1E-4 and <1E11=>n.ToString("G15",Inv),
        _=>throw new NeedsExcelFallback()
    };
    private static Area Range(object? obj)=>obj is Area a?a:throw new NeedsExcelFallback();
    private Area Address(string sheet,string text)
    {
        int pos=0;
        var token=Next(text,ref pos);
        if(token.Type!=Kind.Reference || pos!=text.Length) throw new NeedsExcelFallback();
        if(token.Sheet is string name)
            sheet=book.Sheets.TryGetValue(name,out var canonical)?canonical:throw new Fault(Ref);
        var parts=token.Value(text).Split(':',StringSplitOptions.TrimEntries);
        var (r,c)=Coordinates(parts[0]);
        var (end,last)=Coordinates(parts[^1]);
        if(c<1||last<c||r<0||end<r||(r==0)!=(end==0)) throw new NeedsExcelFallback();
        return new(sheet,Math.Max(r,1),c,r==0?1048576:end-r+1,last-c+1);
    }
    private object Resolve(string sheet,string name)
    {

        name=name.ToUpperInvariant();
        if(name is "TRUE" or "FALSE") return name=="TRUE";
        if(!book.Names.TryGetValue((sheet,name),out var text)&&!book.Names.TryGetValue(("",name),out text))throw new NeedsExcelFallback();
        int pos=0;
        var reference=Next(text,ref pos);
        if(reference.Sheet==null || reference.Type!=Kind.Reference || pos!=text.Length ||
            reference.Value(text).Split(':').Any(part=>!part.StartsWith('$') || part.Any(char.IsAsciiDigit) && part.LastIndexOf('$')<1))
            throw new NeedsExcelFallback();
        return Address(sheet,text);
    }
    private object Binary(string op,object? a,object? b)
    {
        if(op=="&")return S(a)+S(b);
        if(op is "=" or "<>" or ">" or "<" or ">=" or "<=")
        {
            a=Scalar(a); b=Scalar(b);
            int c;
            if(a==null)a=b is string?"":b is bool?false:0d;
            if(b==null)b=a is string?"":a is bool?false:0d;
            if(a is string x && b is string y && op is "=" or "<>") c=StringComparer.OrdinalIgnoreCase.Compare(x,y);
            else if(a is double && b is double) c=D(a).CompareTo(D(b));
            else if(a is bool aa && b is bool bb)c=aa.CompareTo(bb);
            else if(op is "=" or "<>")c=1;
            else throw new NeedsExcelFallback();
            return op switch{"="=>c==0,"<>"=>c!=0,">"=>c>0,"<"=>c<0,">="=>c>=0,_=>c<=0};
        }
        double l=D(a),r=D(b);
        double value=op switch{"+"=>l+r,"-"=>l-r,"*"=>l*r,"/"=>r==0?throw new Fault(Div):l/r,
            "^" when l!=0||r>0=>Math.Pow(l,r),_=>throw new NeedsExcelFallback()};
        return double.IsFinite(value)?value:throw new NeedsExcelFallback();
    }

    private sealed class Parser(MemoryCalculator calc,string sheet,string text)
    {
        private int pos,depth,nodes;
        private string current="";
        private Kind kind;
        private void Advance()
        {
            var token=Next(text,ref pos);
            if(token.Type is Kind.Invalid or Kind.Opaque || ++nodes>1024) throw new NeedsExcelFallback();
            current=token.Text(text);
            kind=token.Type;
        }
        public Expr Parse()
        {
            Advance();
            var expr=ReadExpr(0);
            if(current!="") throw new NeedsExcelFallback();
            return expr;
        }
        private Expr ReadExpr(int minimum)
        {
            if(++depth>64 || current=="")throw new NeedsExcelFallback();
            string word=current; var type=kind;
            Advance();
            Expr lhs;
            if(word=="("){lhs=ReadExpr(0);Close();}
            else if(word is "+" or "-"){var x=ReadExpr(6);lhs=()=>word=="-"?-calc.D(x()):calc.D(x());}
            else if(word[0]=='"') lhs=()=>word[1..^1].Replace("\"\"","\"");
            else if(word[0]=='#') lhs=()=>throw new Fault(word);
            else if(double.TryParse(word,NumberStyles.Float,Inv,out var n)) lhs=()=>n;
            else if(type==Kind.Reference)lhs=()=>calc.Address(sheet,word);
            else if(type==Kind.Function && current=="(")
            {
                Advance();
                List<Expr> args=[];
                if(current!=")") while(true)
                {
                    args.Add(current is "," or ")" ? ()=>throw new NeedsExcelFallback() : ReadExpr(0));
                    if(current!=",")break;
                    Advance();
                }
                Close();
                string fn=word.ToUpperInvariant().Replace("_XLFN.","");
                lhs=()=>calc.Function(sheet,fn,args);
            }
            else if(type==Kind.Name)lhs=()=>calc.Resolve(sheet,word);
            else throw new NeedsExcelFallback();
            while(true)
            {
                int rank=current switch{"=" or "<>" or "<" or ">" or "<=" or ">="=>1,"&"=>2,"+" or "-"=>3,"*" or "/"=>4,"^"=>5,"%"=>6,_=>-1};
                if(rank<minimum) break;
                string op=current;
                Advance();
                var prev=lhs;
                if(op=="%"){lhs=()=>calc.D(prev())/100;continue;}
                var rhs=ReadExpr(rank+1);
                lhs=()=>calc.Binary(op,calc.Scalar(prev()),rhs());
            }
            depth--;
            return lhs;
        }
        private void Close(){if(current!=")")throw new NeedsExcelFallback();Advance();}
    }
}
