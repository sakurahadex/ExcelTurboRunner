using System.Reflection;
using ExcelTurboRunner.Core.Adapters;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Columnar;

// Independent compatibility probe. Use the unchanged test assembly's actual
// fixture generator and check the workbook identity, not the worksheet ordinal.
internal static class LegacyAuditProbe
{
    public static async Task Run(string legacy,int[] cases)
    {
        var create=Assembly.LoadFrom(Path.GetFullPath(legacy)).GetType("EngineSmoke")!
            .GetMethod("CreateFixture",BindingFlags.NonPublic|BindingFlags.Static)!;
        using var sta=new StaComThread();
        using var job=new JobObjectManager();
        var folder=Directory.CreateTempSubdirectory("M2-audit");
        try
        {
            foreach(int n in cases)
            {
                var path=Path.Combine(folder.FullName,$"matrix{n}.xlsm");
                await sta.InvokeAsync(()=>{create.Invoke(null,[path,n,""]);});
                var original=StreamingColumnarLoader.Inspect(path).Store;
                await using var engine=new MacroEngineAdapter(job);
                var target=new MacroTarget("Model","Compute",true,FoldCalculate:true,
                    Iteration:new IterationSettings(true,n==3?501:500,1e-10));
                var result=await engine.ExecuteAsync(new(path,1,target),default);
                var book=StreamingColumnarLoader.Inspect(result.Output).Store;
                var names=book.SheetIds.Keys.Except(original.SheetIds.Keys).ToArray();
                var scenes=engine.Audit.Scenes.ToArray();
                bool originalFormula=book.Blocks.Any(b=>b.SheetId==0&&b.ColIndex==1&&b.StartRow==1);
                bool noShadow=!book.SheetIds.ContainsKey(HybridCycleDetector.ShadowName);
                bool register=names.Length==1 && names[0]=="计算审计" && book.Columns[new(1,1)].UsedRowCount>=2;
                bool restored=book.Columns[new(0,4)].Numbers[0]==0;
                bool correct=engine.Audit.Errors.IsEmpty && originalFormula && noShadow && register && restored &&
                    scenes.Length==(n==20?2:1) && scenes[0].Degraded;
                if(n==20)correct&=scenes[0].Native && scenes[1].Residual==0 && !scenes[1].Native;
                if(n is 3 or 13 or 16)correct&=scenes[0].Period==2 && scenes[0].Steps<=15 &&
                    book.Columns[new(0,5)].Numbers[0]==book.Columns[new(0,3)].Numbers[0]*3+7;
                Console.WriteLine($"case={n} added={string.Join(',',names)} originalFormula={originalFormula} noShadow={noShadow} restored={restored} scenes={scenes.Length} period={scenes[0].Period} result={(correct?"PASS":"FAIL")}");
                if(!correct)Environment.ExitCode=1;
            }
        }
        finally {folder.Delete(true);}
    }
}
