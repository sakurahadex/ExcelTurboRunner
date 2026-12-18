using System.IO;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

internal sealed partial class ExcelWorker
{
    // No code is ever installed in a user workbook in formula-only mode.
    internal Task<T> WithFormulaCopy<T>(string path,int workers,IterationSettings settings,CancellationToken token,
        Func<object,object,object,T> action)=>_sta.InvokeAsync(()=>
    {
        using var abort=InterruptOnCancel(token);
        using var com=new ComScope();
        dynamic app=_application!;
        Configure(com,true,workers);
        dynamic books=com.Keep(app.Workbooks);
        int security=app.AutomationSecurity;
        app.AutomationSecurity=3;
        dynamic blank=com.Keep(books.Add(-4167));
        try
        {
            app.Calculation=Manual;
            app.CalculateBeforeSave=false;
            dynamic book=com.Keep(books.Open(path,UpdateLinks:0,ReadOnly:false,IgnoreReadOnlyRecommended:true,
                Notify:false,AddToMru:false));
            try
            {
                if((bool)book.ReadOnly)throw new IOException("后台计算副本只读。");
                ApplyIteration((object)app,settings,false);
                return action((object)app,(object)book,(object)blank);
            }
            finally{book.Close(false);}
        }
        finally{blank.Close(false);app.AutomationSecurity=security;}
    },token);

    internal void SolveCopy(object application,object workbook,object helper,FormulaBook model,IterationSettings settings,RunAudit audit)
    {
        dynamic app=application,book=workbook,blank=helper;
        var detector=new HybridCycleDetector(model.Graph,_log);
        var tears=detector.DetectAndTearCycles(application,workbook);
        if(tears.Count==0)
        {
            ApplyIteration(application,settings,false);
            app.CalculateFull();
            return;
        }
        using var com=new ComScope();
        string name=book.Name;
        var code=FixedPointAccelerator.GenerateModule(tears,settings.MaxIterations,settings.MaxChange,model.OriginalMaxIterations,
                originalMaxChange: model.OriginalMaxChange)
            .Replace("ThisWorkbook",$"Application.Workbooks(\"{name}\")");
        using(new VbomRegistryScope())
        {
            dynamic components=com.Keep(com.Keep(blank.VBProject).VBComponents);
            dynamic module=com.Keep(components.Add(1));
            module.Name=FixedPointAccelerator.ModuleName;
            com.Keep(module.CodeModule).AddFromString(code);
        }
        string prefix=$"'{blank.Name}'!ModTurboSolver.";
        var monitor=new RuntimeProbeBridge(_log);
        monitor.Record=(local,scene,residual,cell,steps,period,native)=>audit.Scenes.Enqueue(
            new SceneResult(1,local,local,settings.MaxChange,residual,cell,steps,period,native,monitor.TakeDivergence(local),
                monitor.Metrics(local).Relative, monitor.Metrics(local).Ratio));
        app.Run(prefix+"TurboInit",monitor);
        app.Run(prefix+"TurboCalculate");
        if(monitor.Failure!=null)throw new InvalidOperationException(monitor.Failure);
        _log($"[全表外推求解] 循环锚点 {tears.Count} 个，完成 {audit.Scenes.Count} 次。");
    }
    internal static void SaveManual(object application,object workbook)
    {
        dynamic app=application;
        app.Calculation=Manual;
        app.CalculateBeforeSave=false;
        ((dynamic)workbook).Save();
    }
}
