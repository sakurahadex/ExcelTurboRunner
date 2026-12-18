using System.Text;
using ExcelTurboRunner.Core.Solver;
using static ExcelTurboRunner.Core.Solver.FormulaReferenceParser;
using static ExcelTurboRunner.Core.Solver.FormulaLexer;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal sealed partial class MemoryCalculator
{
    internal string Rewrite(CellId id,bool macro,FormulaStats stats)
    {
        string original=book.Formulas[id];
        if(book.Special.Contains(id))return original;
        var tokens=Scan(original).ToArray();
        if(tokens.Any(t=>t.Type is Kind.Invalid or Kind.Opaque or Kind.Error || original[t.Start]=='@'))return original;
        var opened=new Stack<int>();
        var output=new StringBuilder();
        int from=0;
        for(int i=0;i<tokens.Length;i++)
        {
            if(tokens[i].Type!=Kind.Symbol)continue;
            char ch=original[tokens[i].Start];
            if(ch=='('){opened.Push(i);continue;}
            if(ch!=')'||!opened.TryPop(out var open)||open==0)continue;
            var f=tokens[open-1];
            if(f.Type!=Kind.Function||f.Sheet!=null||f.Start<from)continue;
            string fn=f.Value(original).ToUpperInvariant();
            bool offset=fn=="OFFSET", indirect=fn=="INDIRECT";
            bool aggregate=fn is "SUM" or "COUNT" or "COUNTA" or "MAX" or "MIN" or "AVERAGE";
            if(!offset&&!indirect&&!aggregate)continue;
            if(aggregate && (macro || i-open!=2 || tokens[open+1].Type!=Kind.Reference)) continue;
            if(macro && !(indirect && i-open==2 && tokens[open+1].Type==Kind.StringLiteral ||
                offset && tokens[open+1].Type==Kind.Reference && tokens[(open+2)..i].All(t=>
                    t.Type==Kind.Number || t.Type==Kind.Symbol && t.Text(original) is "," or "+" or "-")))continue;
            string edit;
            try
            {
                var area=aggregate ? Address(id.Sheet,tokens[open+1].Text(original))
                    : Range(new Parser(this,id.Sheet,original[f.Start..tokens[i].End]).Parse()());
                string prefix=Prefix(area.Sheet);
                string left="$"+ColumnName(area.Col),right="$"+ColumnName(area.Col+area.Width-1);
                string start=left+"$"+area.Row,end=right+"$"+(area.Row+area.Height-1);
                if(aggregate)
                {
                    if(area.Height!=1048576 || book.Last[area.Sheet]>=area.Height)continue;
                    stats.Clips++;
                    edit=$"{fn}({prefix}{start}:{right}${book.Last[area.Sheet]})";
                }
                else if(offset)
                {
                    stats.Offset++;
                    edit=$"INDEX({prefix}{start},1,1)"+(end==start?"":$":INDEX({prefix}{end},1,1)");
                }
                else
                {
                    stats.Indirect++;
                    edit=prefix+(area.Height==1048576?left+":"+right:start+(end==start?"":":"+end));
                }
            }
            catch(Fault e) when(indirect && e.Error.Code==Ref && !macro)
            {
                stats.Indirect++;
                edit=Ref;
            }
            catch(Exception e) when(e is Fault or NeedsExcelFallback or Pending or ArithmeticException or FormatException){continue;}
            output.Append(original,from,f.Start-from).Append(edit);
            from=tokens[i].End;
        }
        return from==0?original:output.Append(original,from,original.Length-from).ToString();
    }
}
