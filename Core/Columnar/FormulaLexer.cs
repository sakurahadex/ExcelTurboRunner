using System.Text;

namespace ExcelTurboRunner.Core.Columnar;

// A relative coordinate is stored as a displacement from the formula, never
// as a cell object. A null row represents an unbounded column reference.
internal readonly record struct Coordinate(int Value, bool Absolute)
{
    public int At(int origin) => Absolute ? Value : origin + Value;
    public override string ToString() => Absolute ? Value.ToString() : $"[{Value}]";
}

internal readonly record struct Address(Coordinate? Column, Coordinate? Row)
{
    public override string ToString() => $"R{Row}C{Column}";
}

internal readonly record struct Area(string? Sheet, Address First, Address Last, bool Conditional,int Start,int End);
internal sealed record FormulaTemplate(string Signature, Area[] References, bool Dynamic,
    bool Aggregate, bool Lookup, bool Fallback, bool Range, bool Heavy,string Original);

internal static class FormulaLexer
{
    internal const int MaxColumn=16384, MaxRow=1048576;
    private static readonly HashSet<string> Simple = new(StringComparer.OrdinalIgnoreCase)
    {
        "SUM","AVERAGE","COUNT","COUNTA","MIN","MAX","ABS","INT","MOD","ROUND","ROUNDUP","ROUNDDOWN",
        "IF","IFERROR","IFNA","CHOOSE","AND","OR","NOT","TRUE","FALSE","ISNA","ISERROR","ISNUMBER",
        "SUMPRODUCT","AGGREGATE","VALUE","TEXT","N","YEAR","MONTH","DAY","DATE","DATEDIF",
        "LEFT","RIGHT","MID","LEN","TRIM","CONCATENATE","ROW","COLUMN","ROWS","COLUMNS"
    };

    internal static int Column(ReadOnlySpan<char> letters)
    {
        if (letters.Length is 0 or > 3) return 0;
        int c=0;
        foreach (char ch in letters)
        {
            if(!char.IsAsciiLetter(ch)) return 0;
            c=26*c+(ch & 31);
        }
        return c<=MaxColumn ? c : 0;
    }

    private static bool ParseAddress(ReadOnlySpan<char> word,int row,int col,out Address address)
    {
        address=default;
        int i=0;
        bool absolute=word.StartsWith("$");
        if(absolute)i++;
        int start=i;
        while(i<word.Length && char.IsAsciiLetter(word[i]))i++;
        Coordinate? c=null,r=null;
        if(i>start)
        {
            int column=Column(word[start..i]);
            if(column==0)return false;
            c=new(absolute ? column : column-col,absolute);
            absolute=i<word.Length && word[i]=='$';
            if(absolute && ++i==word.Length)return false;
        }
        if(i<word.Length)
        {
            if(!char.IsAsciiDigit(word[i]) || !int.TryParse(word[i..],out int value) || value is <1 or >MaxRow)return false;
            r=new(absolute ? value : value-row,absolute);
        }
        address=new(c,r);
        return c!=null || r!=null;
    }

    private static bool Word(char ch) => char.IsLetterOrDigit(ch) || ch is '_' or '$' or '.' or '\\';
    private static int End(string text,int i) { while(i<text.Length && Word(text[i])) i++; return i; }
    private static int Space(string text,int i) { while(i<text.Length && char.IsWhiteSpace(text[i])) i++; return i; }

    internal static FormulaTemplate Scan(string text,int row,int col)
    {
        if(text.Length>32768) throw new ColumnarLimitException("单条公式长度超出安全预算");
        bool dynamic=false,agg=false,lookup=false,unsupported=false,range=false,heavy=false;
        List<Area> refs=[];
        var signature=new StringBuilder(text.Length);
        var calls=new Stack<(bool Branch,bool Guarded)>();
        int guarded=0;
        int mark=0,i=0;
        while(i<text.Length)
        {
            int start=i;
            char ch=text[i];
            if(ch=='('){calls.Push(default);i++;continue;}
            if(ch==')')
            {
                if(!calls.TryPop(out var call))unsupported=true;
                else if(call.Guarded)guarded--;
                i++;continue;
            }
            if(ch is ',' or ';')
            {
                if(calls.TryPeek(out var call) && call.Branch && !call.Guarded)
                {
                    calls.Pop();calls.Push((true,true));guarded++;
                }
                i++;continue;
            }
            if(ch=='"')
            {
                i++;
                while(i<text.Length)
                {
                    if(text[i++]!='"')continue;
                    if(i==text.Length || text[i]!='"')break;
                    i++;
                }
                continue;
            }
            if(ch=='[')
            {
                unsupported=true;
                int depth=1;
                while(++i<text.Length && depth!=0)
                {
                    if(text[i]=='[')depth++;
                    if(text[i]==']')depth--;
                }
                // Do not treat external workbook sheet names as local.
                if(i<text.Length && Word(text[i]))
                {
                    int j=End(text,i);
                    if(j<text.Length && text[j]=='!')i=End(text,j+1);
                }
                continue;
            }
            string? sheet=null;
            if(ch=='\'')
            {
                i++;
                while(i<text.Length)
                {
                    if(text[i++]!='\'')continue;
                    if(i==text.Length || text[i]!='\'')break;
                    i++;
                }
                if(i>=text.Length || text[i]!='!') {unsupported=true;continue;}
                sheet=text[(start+1)..(i-1)].Replace("''","'");
                i++;
            }
            else if(Word(ch))
            {
                int j=End(text,i);
                if(j<text.Length && text[j]=='!')
                {
                    sheet=text[i..j]; i=j+1;
                }
                else
                {
                    int next=Space(text,j);
                    if(next<text.Length && text[next]=='(')
                    {
                        string function=text[i..j].ToUpperInvariant();
                        if(function.StartsWith("_XLFN.",StringComparison.Ordinal))function=function[6..];
                        switch(function)
                        {
                            case "INDIRECT": case "OFFSET": dynamic=heavy=true;break;
                            case "SUMIFS":case "COUNTIFS":case "AVERAGEIFS":case "SUMIF":case "COUNTIF":agg=true;break;
                            case "MATCH":case "VLOOKUP":case "XLOOKUP":case "XMATCH":lookup=range=true;break;
                            case "INDEX":case "SUMPRODUCT":range=true;break;
                            case "IRR":case "XIRR":case "NOW":case "RAND":case "TODAY":heavy=unsupported=true;break;
                            default: if(!Simple.Contains(function))unsupported=true;break;
                        }
                        calls.Push((function is "IF" or "IFERROR" or "IFNA" or "CHOOSE",false));
                        i=next+1;continue;
                    }
                }
            }
            else { if(ch is '#' or '{' or ':' or '!')unsupported=true; i++;continue; }

            int body=i;
            i=End(text,body);
            var word=text.AsSpan(body,i-body);
            if(!ParseAddress(word,row,col,out var first))
            {
                if(sheet!=null || word.Length==0 || (!char.IsAsciiDigit(word[0]) && word[0]!='.' &&
                    !word.Equals("TRUE",StringComparison.OrdinalIgnoreCase) && !word.Equals("FALSE",StringComparison.OrdinalIgnoreCase)))
                    unsupported=true;
                continue;
            }
            var last=first;
            int sep=Space(text,i);
            if(sep<text.Length && text[sep]==':')
            {
                range=true;
                int from=Space(text,sep+1),until=End(text,from);
                if(!ParseAddress(text.AsSpan(from,until-from),row,col,out last) ||
                    first.Column.HasValue!=last.Column.HasValue || first.Row.HasValue!=last.Row.HasValue ||
                    until<text.Length && text[until]=='!')
                {
                    unsupported=true;continue;
                }
                i=until;
            }
            else if(first.Row==null || first.Column==null)
            {
                if(first.Row==null || sheet!=null)unsupported=true;
                continue;
            }
            if(sheet?.Contains('[')==true || sheet?.Contains(':')==true) {unsupported=true;continue;}
            refs.Add(new(sheet,first,last,guarded>0,start,i));
            signature.Append(text,mark,body-mark).Append('\u001f').Append(first);
            if(first!=last) signature.Append(':').Append(last);
            signature.Append('\u001e');
            mark=i;
        }
        signature.Append(text,mark,text.Length-mark);
        return new(signature.ToString(),refs.ToArray(),dynamic,agg,lookup,unsupported || calls.Count!=0,range,heavy,text);
    }
}
