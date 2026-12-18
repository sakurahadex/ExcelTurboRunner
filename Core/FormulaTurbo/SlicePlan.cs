using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Solver;
using static ExcelTurboRunner.Core.Solver.FormulaReferenceParser;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal sealed class SlicePlan
{
    private readonly List<CellId> cells=[];
    private readonly List<(CellId Head,string Area,(string? Row,string Col) Driver,int Start,int End)> tables=[];
    internal static List<SlicePlan> Create(FormulaBook model,Dictionary<CellId,object> solved,int cores,CancellationToken token)
    {
        if(model.Sensitive||model.Graph.Cycles.Count!=0)return [];
        var jobs=Enumerable.Range(0,cores).Select(_=>new SlicePlan()).ToList();
        foreach(var (head,driver) in model.Inputs)
        {
            if(!model.TableRefs.TryGetValue(head,out string? area)||Coordinates(driver.Col).Row<1||head.Row<=1||head.Column<=1)continue;
            var (last,_)=Coordinates(area.Split(':')[^1]);
            int length=last-head.Row+1;
            if(length<cores)continue;
            for(int i=0;i<cores;i++)jobs[i].tables.Add((head,area,driver,head.Row+i*length/cores,head.Row+(i+1)*length/cores-1));
        }
        if(!model.HasArrays)
        foreach(var band in model.Bands.Values.Where(b=>b.Count>5000))
        foreach(int col in band.Columns)
        {
            var first=new CellId(band.Sheet,band.First,col);
            if(solved.ContainsKey(first))continue;
            var text=model.Formulas[first];
            if(text.Contains('[')||text.Contains('!')||text.Contains('"')||
               FormulaLexer.Scan(text).Any(t=>t.Type==FormulaLexer.Kind.Function && !Pure.Contains(t.Value(text))))continue;
            bool safe=true;
            for(int r=band.First;r<=band.Last&&safe;r++)
            {
                token.ThrowIfCancellationRequested();
                var id=new CellId(band.Sheet,r,col);
                safe=model.Graph.Edges[id].Count==0 && References(model.Formulas[id]).All(t=>
                    t.Area!=""&&t.Area.Split(':').All(a=>Coordinates(a).Row==r));
            }
            if(!safe)continue;
            for(int r=band.First;r<=band.Last;r++)
            {
                var id=new CellId(band.Sheet,r,col);
                if(!solved.ContainsKey(id))jobs[(int)((long)(r-band.First)*cores/band.Count)].cells.Add(id);
            }
        }
        return jobs.Any(j=>j.cells.Count>0||j.tables.Count>0)?jobs:[];
    }
    private static readonly HashSet<string> Pure=new(StringComparer.OrdinalIgnoreCase)
        {"SIN","COS","TAN","SQRT","LN","EXP","POWER","LOG","LOG10","SUM","PRODUCT","IF","MAX","MIN","ABS","ROUND",
         "ROUNDUP","ROUNDDOWN","INT","MOD","AVERAGE","NORM.DIST","_xlfn.NORM.DIST","SUMPRODUCT","SIGN","PI"};
    internal static void ApplyTables(object workbook,FormulaBook model,Dictionary<CellId,object> solved,CancellationToken token)
    {
        using var com=new ComScope();
        foreach(var (id,rect) in model.TableRefs)
        {
            if(!model.Inputs.ContainsKey(id)||!solved.ContainsKey(id))continue;
            dynamic sheet=com.Keep(com.Keep(((dynamic)workbook).Worksheets).Item[id.Sheet]);
            var (end,right)=Coordinates(rect.Split(':')[^1]);
            var values=new object?[end-id.Row+1,right-id.Column+1];
            for(int row=id.Row;row<=end;row++)
            for(int col=id.Column;col<=right;col++)
            {
                token.ThrowIfCancellationRequested();
                var value=solved[new(id.Sheet,row,col)];
                if(value is not (double or bool))throw new NotSupportedException("模拟运算表包含文本或错误值，整表原生补算。");
                values[row-id.Row,col-id.Column]=value;
            }
            dynamic block=com.Keep(sheet.Range[rect]);
            block.ClearContents();
            block.Value2=values;
        }
    }
    internal Dictionary<CellId,object> Calculate(object workbook,CancellationToken token)
    {
        var result=NativeBlocks.Fetch(workbook,cells,token,true);
        foreach(var (head,area,driver,start,end) in tables)
        {
            using var com=new ComScope();
            dynamic sheet=com.Keep(com.Keep(((dynamic)workbook).Worksheets).Item[head.Sheet]);
            var (_,right)=Coordinates(area.Split(':')[^1]);
            object inputs=com.Keep(sheet.Range[$"{new Position(start,head.Column-1)}:{new Position(end,head.Column-1)}"]).Value2;
            com.Keep(sheet.Range[area]).ClearContents();
            int bottom=head.Row+end-start;
            com.Keep(sheet.Range[$"{new Position(head.Row,head.Column-1)}:{new Position(bottom,head.Column-1)}"]).Value2=inputs;
            dynamic table=com.Keep(sheet.Range[$"{new Position(head.Row-1,head.Column-1)}:{new Position(bottom,right)}"]);
            if(driver.Row!=null)table.Table(RowInput:com.Keep(sheet.Range[driver.Row]),ColumnInput:com.Keep(sheet.Range[driver.Col]));
            else table.Table(ColumnInput:com.Keep(sheet.Range[driver.Col]));
            com.Keep(((dynamic)workbook).Application).CalculateFull();
            var ids=Enumerable.Range(head.Row,bottom-head.Row+1).SelectMany(r=>
                Enumerable.Range(head.Column,right-head.Column+1).Select(c=>new CellId(head.Sheet,r,c)));
            foreach(var (cell,v) in NativeBlocks.Fetch(workbook,ids,token))
                result[cell with {Row=cell.Row+start-head.Row}]=v;
        }
        return result;
    }
}
