using System.Reflection;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;

namespace ExcelTurboRunner.Core.Columnar;

// Separate process from the measured run. Read output XML before opening only
// the source in Excel so Excel cannot repair an incorrect output cache.
internal static class FullNativeAudit
{
    public static void Compare(string assembly,string source,string result)
    {
        var store=StreamingColumnarLoader.Inspect(result).Store;
        var excel=Assembly.LoadFrom(Path.GetFullPath(assembly)).GetType("FormulaSmoke")!
            .GetMethod("Excel",BindingFlags.Static|BindingFlags.NonPublic)!;
        using var sta=new StaComThread();
        Action<object,ComScope> compare=(obj,com)=>
        {
            dynamic app=obj;
            dynamic book=com.Keep(com.Keep(app.Workbooks).Open(Path.GetFullPath(source),UpdateLinks:0,ReadOnly:true,AddToMru:false));
            try
            {
                app.CalculateFullRebuild();
                if(app.CalculationState!=0)throw new Exception("unfinished Excel calculation");
                dynamic sheets=com.Keep(book.Worksheets);
                if(sheets.Count!=store.SheetIds.Count)throw new Exception("worksheet count");
                long cells=0,nonempty=0,errors=0;
                double max=0;
                foreach(var (name,sheet) in store.SheetIds)
                {
                    dynamic used=com.Keep(com.Keep(sheets.Item[name]).UsedRange);
                    int top=used.Row,left=used.Column,h=com.Keep(used.Rows).Count,w=com.Keep(used.Columns).Count;
                    long mismatch=0;
                    object? data=used.Value2;
                    for(int c=0;c<w;c++)
                    {
                        store.Columns.TryGetValue(new(sheet,left+c),out var column);
                        for(int r=0;r<h;r++)
                        {
                            int i=top+r-1;
                            var value=data is object[,] m?m[r+m.GetLowerBound(0),c+m.GetLowerBound(1)]:data;
                            var tag=column!=null && i<column.UsedRowCount?(CellTag)column.Tags[i]:CellTag.Empty;
                            cells++;
                            if(value!=null)nonempty++;
                            string? text=tag is CellTag.Error or CellTag.String?store.Strings[column!.StringOrErrorIds[i]]:null;
                            if(value is double number && tag==CellTag.Number)max=Math.Max(max,Math.Abs(column!.Numbers[i]-number));
                            bool equal=value switch
                            {
                                double n=>tag==CellTag.Number && Math.Abs(column!.Numbers[i]-n)<=1e-9,
                                bool b=>tag==CellTag.Bool && column!.Numbers[i]==(b?1:0),
                                int code=>tag==CellTag.Error && text==((code&65535) switch
                                {
                                    2000=>"#NULL!",2007=>"#DIV/0!",2015=>"#VALUE!",2023=>"#REF!",2029=>"#NAME?",2036=>"#NUM!",2042=>"#N/A",
                                    _=>throw new Exception("unknown native error "+code)
                                }),
                                null=>tag==CellTag.Empty,
                                string s=>tag==CellTag.String && text==s,
                                _=>throw new InvalidDataException("unknown native type")
                            };
                            if(equal)continue;
                            if(++mismatch<=3)Console.WriteLine($"difference {name}!{VectorizedExecutor.Letters(left+c)}{top+r} {value?.GetType()} vs {tag}");
                        }
                    }
                    Console.WriteLine($"{name}: {h}x{w} cells={h*w}, differences={mismatch}");
                    errors+=mismatch;
                }
                Console.WriteLine($"Full UsedRange cells={cells}, nonblank={nonempty}, errors={errors}, maxAbs={max:R}");
                if(errors!=0)throw new Exception("native comparison");
            }
            finally {book.Close(false);}
        };
        sta.InvokeAsync(()=>{excel.Invoke(null,[compare]);}).GetAwaiter().GetResult();
    }
}
