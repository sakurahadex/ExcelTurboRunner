using System.Globalization;
using System.Text;
using static ExcelTurboRunner.Core.Solver.FormulaLexer;

namespace ExcelTurboRunner.Core.Solver;

public readonly record struct CellId(string Sheet, int Row, int Column)
{
    public string Address => FormulaReferenceParser.ColumnName(Column) + Row.ToString(CultureInfo.InvariantCulture);
    public override string ToString() => FormulaReferenceParser.Prefix(Sheet) + Address;
}

public static partial class FormulaReferenceParser
{
    private static readonly HashSet<string> UnsafeFunction = new(StringComparer.OrdinalIgnoreCase)
    { "INDIRECT","CELL","SHEET","SHEETS","ROW","COLUMN","FORMULATEXT","ISFORMULA","SUBTOTAL","AGGREGATE","LET","LAMBDA" };

    internal static string Prefix(string sheet) => "'" + sheet.Replace("'", "''") + "'!";
    internal static string ColumnName(int col)
    {
        string s = "";
        for (; col > 0; col = (col - 1) / 26) s = (char)('A' + (col - 1) % 26) + s;
        return s;
    }

    internal static (int Row, int Col) Coordinates(string address)
    {
        int col = 0, row = 0;
        foreach (char c in address)
        {
            if (c == '$') continue;
            if (char.IsAsciiDigit(c)) row = row * 10 + c - '0';
            else if (char.IsAsciiLetter(c)) col = col * 26 + char.ToUpperInvariant(c) - 'A' + 1;
            else return (-1, -1);
        }
        return row > 1048576 || col > 16384 ? (-1, -1) : (row, col);
    }

    // Only these functions are known to read ranges through their arguments.
    // OFFSET changes coordinates but stays on its base sheet. INDIRECT, UDFs
    // and future functions may read other sheets without any visible A1 token.
    private static readonly HashSet<string> ExplicitInputs = new(StringComparer.OrdinalIgnoreCase)
    {
        "ABS","ACOS","ASIN","ATAN","COS","SIN","TAN","EXP","LN","LOG","LOG10","PI","POWER","PRODUCT","SQRT",
        "INT","SIGN","MOD","TRUNC","ROUND","ROUNDDOWN","ROUNDUP","MROUND","FLOOR","CEILING","QUOTIENT",
        "SUM","SUMIF","SUMIFS","SUMPRODUCT","SUMSQ","MAX","MIN","MAXIFS","MINIFS","LARGE","SMALL","MEDIAN",
        "COUNT","COUNTA","COUNTBLANK","COUNTIF","COUNTIFS","AVERAGE","AVERAGEIF","AVERAGEIFS","SUBTOTAL","AGGREGATE",
        "IF","IFS","IFERROR","IFNA","AND","OR","NOT","TRUE","FALSE","CHOOSE","SWITCH","NA","ISNA","ISERR","ISERROR",
        "ISNUMBER","ISLOGICAL","ISTEXT","ISBLANK","ISREF","N","MATCH","VLOOKUP","HLOOKUP","LOOKUP","INDEX","OFFSET",
        "ROW","ROWS","COLUMN","COLUMNS","TRANSPOSE","LEFT","MID","RIGHT","LEN","UPPER","LOWER","SEARCH","FIND",
        "CONCATENATE","REPLACE","SUBSTITUTE","TRIM","TEXT","VALUE","EXACT","DATE","TIME","DAY","MONTH","YEAR",
        "EDATE","EOMONTH","WEEKDAY","YEARFRAC","NOW","TODAY","IRR","XIRR","NPV","XNPV","PV","FV","PMT","RATE","NPER"
    };

    internal sealed record Template(string Text, Token[] Tokens)
    {
        internal Template(string text) : this(text,Scan(text).ToArray()) {}
    }

    internal static IEnumerable<(string? Sheet, string Area, string Name, bool Dynamic)> References(string text,
        Action? uncertainSheet = null, Template? shared = null, int dr=0,int dc=0,
        Action? sensitive=null,Action? invalid=null,Action? opaque=null)
    {
        if (text.Length == 0) uncertainSheet?.Invoke();
        string raw=shared?.Text??text;
        foreach (var t in shared?.Tokens ?? Scan(text))
        {
            // A sheet-qualified #REF! is a static Excel error, not an expression
            // capable of resolving to a different sheet. Keep graph inference
            // conservative but permit the macro's explicit calculation switches.
            if (t.Type == Kind.Invalid && t.End>t.Start && raw[t.End-1]=='!' &&
                raw.AsSpan(t.End).StartsWith("#REF!", StringComparison.OrdinalIgnoreCase))
            {
                uncertainSheet?.Invoke();
                continue;
            }
            if(t.Type==Kind.Invalid)invalid?.Invoke();
            if(t.Type is Kind.Invalid or Kind.Opaque) opaque?.Invoke();
            if(t.Type is Kind.Invalid or Kind.Opaque || t.Sheet!=null && t.Start>0 && raw[t.Start-1]==':')
                uncertainSheet?.Invoke();
            if(t.Type==Kind.Function)
            {
                string name=t.Value(raw);
                if(t.Sheet!=null || !ExplicitInputs.Contains(name))
                {
                    uncertainSheet?.Invoke();
                    // MMULT only consumes explicit arrays. It cannot redirect a reference.
                    if(t.Sheet!=null || !name.Equals("MMULT",StringComparison.OrdinalIgnoreCase)) opaque?.Invoke();
                }
                var shortName=name.AsSpan(name.LastIndexOf('.')+1);
                if(shortName.Equals("FORMULATEXT",StringComparison.OrdinalIgnoreCase) ||
                   shortName.Equals("ISFORMULA",StringComparison.OrdinalIgnoreCase) ||
                   shortName.Equals("CELL",StringComparison.OrdinalIgnoreCase))sensitive?.Invoke();
                if(shortName.Equals("OFFSET",StringComparison.OrdinalIgnoreCase) || shortName.Equals("INDIRECT",StringComparison.OrdinalIgnoreCase))
                    yield return (null,"","",true);
            }
            else if(t.Type==Kind.Reference)
            {
                var area=t.Value(raw);
                if(dr!=0 || dc!=0)area=Shift(area,dr,dc);
                if(area.Contains('#')){uncertainSheet?.Invoke();continue;}
                yield return (t.Sheet,area,"",false);
            }
            else if(t.Type==Kind.Name)yield return (t.Sheet,"",t.Value(raw),false);
        }
    }

    private static string Shift(string area,int rowDelta,int columnDelta)
    {
        string Move(string address)
        {
            address = address.Trim();
            var (r, c) = Coordinates(address);
            bool absCol = c != 0 && address.StartsWith('$');
            bool absRow = r != 0 && address.LastIndexOf('$') >= (c == 0 ? 0 : 1);
            int x = absCol ? c : c + columnDelta, y = absRow ? r : r + rowDelta;
            if ((c != 0 && x is < 1 or > 16384) || (r != 0 && y is < 1 or > 1048576)) return "#REF!";
            return (c == 0 ? "" : (absCol ? "$" : "") + ColumnName(x)) +
                   (r == 0 ? "" : (absRow ? "$" : "") + y.ToString(CultureInfo.InvariantCulture));
        }
        int colon=area.IndexOf(':');
        return colon<0 ? Move(area) : Move(area[..colon])+":"+Move(area[(colon+1)..]);
    }

    public static string TranslateShared(string formula,int rowDelta,int columnDelta) =>
        TranslateTemplate(new Template(formula), rowDelta,columnDelta);

    internal static string TranslateTemplate(Template template,int dr,int dc)
    {
        string text=template.Text;
        var result=new StringBuilder(text.Length);
        int from=0;
        foreach(var t in template.Tokens)
        {
            if(t.Type!=Kind.Reference)continue;
            result.Append(text,from,t.Body-from).Append(Shift(t.Value(text),dr,dc));
            from=t.End;
        }
        return result.Append(text,from,text.Length-from).ToString();
    }

    public static string QualifyLocalReferences(string formula, string sheet, ISet<string>? localNames = null)
    {
        var result=new StringBuilder(formula.Length);
        int from=0;
        foreach(var t in Scan(formula))
        {
            if(t.Type==Kind.Function)
            {
                string name=t.Value(formula).Split('.').Last();
                if(UnsafeFunction.Contains(name) && (!(name.ToUpperInvariant() is "ROW" or "COLUMN") ||
                    formula.AsSpan(t.End).TrimStart()[1..].TrimStart().StartsWith(")")))
                    throw new NotSupportedException($"公式依赖原单元格上下文，无法安全迁移到影子表。{name}");
            }
            if(t.Type is Kind.Opaque or Kind.Invalid || t.Sheet!=null && t.Start>0 && formula[t.Start-1]==':')
                throw new NotSupportedException("结构化、外部、三维或不完整引用需要原生计算。");
            if(t.Sheet==null && (t.Type==Kind.Reference || t.Type==Kind.Name && localNames?.Contains(t.Value(formula))==true))
            {
                result.Append(formula,from,t.Start-from).Append(Prefix(sheet));
                from=t.Start;
            }
        }
        return result.Append(formula,from,formula.Length-from).ToString();
    }
}
