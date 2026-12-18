using System.IO;
using System.Runtime.InteropServices;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal static class NativeBlocks
{
    private static object? At(object? data,int r,int c)=>data is object[,] matrix
        ? matrix[r+matrix.GetLowerBound(0),c+matrix.GetLowerBound(1)] : data;
    private static object Decode(object? v)=>v switch
    {
        int error=>new ExcelError((error&65535) switch
        {
            2000=>"#NULL!",2007=>"#DIV/0!",2015=>"#VALUE!",2023=>"#REF!",2029=>"#NAME?",2036=>"#NUM!",2042=>"#N/A",
            2043=>"#GETTING_DATA",2045=>"#SPILL!",2046=>"#CONNECT!",2047=>"#BLOCKED!",2048=>"#UNKNOWN!",2049=>"#FIELD!",
            2050=>"#CALC!",_=>throw new InvalidDataException($"未知 Excel 错误码 {error}")
        }),
        string or double or bool=>v,
        null=>0d,_=>throw new InvalidDataException("无法读取 Excel 原生结果类型。")
    };
    internal static FormulaBook ReadBinary(object workbook,CancellationToken token)
    {
        var model=new FormulaBook();
        using var com=new ComScope();
        dynamic book=workbook;
        model.Date1904=book.Date1904;
        dynamic sheets=com.Keep(book.Worksheets);
        int count=sheets.Count;
        for(int i=1;i<=count;i++)
        {
            dynamic sheet=com.Keep(sheets.Item[i]);
            string name=sheet.Name;
            model.Register(name,name);
            dynamic used=com.Keep(sheet.UsedRange);
            int top=used.Row,left=used.Column,h=com.Keep(used.Rows).Count,w=com.Keep(used.Columns).Count;
            int step=Math.Min(20000,Math.Max(1,262144/w));
            for(int r=top;r<top+h;r+=step)
            {
                token.ThrowIfCancellationRequested();
                int rows=Math.Min(step,top+h-r);
                using var tile=new ComScope();
                dynamic block=tile.Keep(sheet.Range[$"{new Position(r,left)}:{new Position(r+rows-1,left+w-1)}"]);
                object? data=block.Value2,formulas=block.Formula;
                if(block.HasArray is not false){model.HasArrays=true;model.Sensitive=true;}
                for(int y=0;y<rows;y++)for(int x=0;x<w;x++)
                {
                    var id=new CellId(name,r+y,left+x);
                    var v=At(data,y,x);
                    if(At(formulas,y,x) is string f && f.StartsWith('=')&&!Equals(v,f))model.Formulas[id]=f[1..];
                    else if(v!=null)model.Values[id]=Decode(v);
                    else continue;
                    model.Record(id);
                }
            }
        }
        model.Analyze(token);
        return model;
    }
    internal static void Optimize(object workbook,FormulaBook model,MemoryCalculator calculator,FormulaStats stats,
        bool macro,Dictionary<CellId,object>? solved,CancellationToken token)
    {
        if(model.Sensitive||model.HasArrays)return;
        Dictionary<CellId,object> edits=[];
        foreach(var (id,text) in model.Formulas)
        {
            token.ThrowIfCancellationRequested();
            if(solved?.ContainsKey(id)==true || !(text.Contains(':')||model.Graph.DynamicCells.Contains(id)))continue;
            string updated=calculator.Rewrite(id,macro,stats);
            if(text!=updated)edits[id]="="+updated;
        }
        Transfer(workbook,edits,token,true);
    }
    internal static int Transfer(object workbook,Dictionary<CellId,object> values,CancellationToken token,bool formulas=false)
    {
        int written=0;
        foreach(var group in values.GroupBy(p=>p.Key.Sheet))
        {
            using var com=new ComScope();
            dynamic sheet=com.Keep(com.Keep(((dynamic)workbook).Worksheets).Item[group.Key]);
            if((bool)sheet.ProtectContents)continue;
            var entries=group.ToDictionary(p=>new Position(p.Key.Row,p.Key.Column),p=>(object?)p.Value);
            foreach(var block in DirtySheetOverlay.Blocks(entries))
            {
                token.ThrowIfCancellationRequested();
                using var tile=new ComScope();
                dynamic range=tile.Keep(sheet.Range[$"{block.Start}:{block.End}"]);
                if(range.HasArray is not false || range.MergeCells is not false)continue;
                if(formulas)
                {
                    for(int i=0;i<block.Values.GetLength(0);i++)
                    for(int j=0;j<block.Values.GetLength(1);j++)block.Values[i,j]=((string)block.Values[i,j]!)[1..];
                    range.Formula=block.Values;
                }
                else range.Value2=block.Values;
                written+=block.Values.Length;
            }
        }
        return written;
    }
    internal static Dictionary<CellId,object> Fetch(object workbook,IEnumerable<CellId> ids,CancellationToken token,bool calculate=false)
    {
        Dictionary<CellId,object> results=[];
        foreach(var group in ids.GroupBy(id=>id.Sheet))
        {
            using var com=new ComScope();
            dynamic sheet=com.Keep(com.Keep(((dynamic)workbook).Worksheets).Item[group.Key]);
            var entries=group.Distinct().ToDictionary(c=>new Position(c.Row,c.Column),_=> (object?)null);
            foreach(var block in DirtySheetOverlay.Blocks(entries))
            {
                token.ThrowIfCancellationRequested();
                using var tile=new ComScope();
                dynamic range=tile.Keep(sheet.Range[$"{block.Start}:{block.End}"]);
                if(calculate)range.Calculate();
                object? raw=range.Value2;
                for(int i=0;i<block.Values.GetLength(0);i++)
                for(int j=0;j<block.Values.GetLength(1);j++)
                    results[new(group.Key,block.Start.Row+i,block.Start.Column+j)]=Decode(At(raw,i,j));
            }
        }
        return results;
    }
    internal static IEnumerable<CellId> AllResults(FormulaBook model)
    {
        foreach(var c in model.Formulas.Keys) yield return c;
        foreach(var (cell,rect) in model.TableRefs)
        {
            var (row,col)=FormulaReferenceParser.Coordinates(rect.Split(':')[^1]);
            for(int i=cell.Row;i<=row;i++)for(int j=cell.Column;j<=col;j++)yield return new(cell.Sheet,i,j);
        }
    }
    internal static void SeedCycles(object workbook,FormulaBook model,Dictionary<CellId,object> results,CancellationToken token)
    {
        var cells=model.Graph.Cycles.SelectMany(c=>c).Select(x=>x.Cell)
            .Where(id=>results.GetValueOrDefault(id) is double).ToArray();
        if(cells.Length==0||model.HasArrays)return;
        Transfer(workbook,cells.ToDictionary(id=>id,id=>results[id]),token);
        Transfer(workbook,cells.ToDictionary(id=>id,id=>(object)("="+model.Formulas[id])),token,true);
    }

    internal static void Thin(object workbook,FormulaBook model,FormulaStats stats,CancellationToken token)
    {
        using var com=new ComScope();
        dynamic sheets=com.Keep(((dynamic)workbook).Worksheets);
        foreach(var band in model.Bands.Values)
        {
            dynamic sheet=com.Keep(sheets.Item[band.Sheet]);
            foreach(int column in band.Columns)
            for(int row=band.KeepThrough+1;row<=band.Last;row+=20000)
            {
                token.ThrowIfCancellationRequested();
                using var tile=new ComScope();
                int end=Math.Min(row+19999,band.Last);
                dynamic area=tile.Keep(sheet.Range[$"{new Position(row,column)}:{new Position(end,column)}"]);
                if(area.HasFormula is false||area.HasArray is not false)continue;
                if(area.HasFormula is true)
                {
                    area.Value2=area.Value2;
                    stats.Stripped+=end-row+1;
                }
                else
                {
                    dynamic formulas=tile.Keep(area.SpecialCells(-4123));
                    dynamic areas=tile.Keep(formulas.Areas);
                    int count=areas.Count;
                    for(int part=1;part<=count;part++)
                    {
                        using var chunk=new ComScope();
                        dynamic sub=chunk.Keep(areas.Item[part]);
                        sub.Value2=sub.Value2;
                        stats.Stripped+=(int)sub.Count;
                    }
                }
            }
        }
    }
}
