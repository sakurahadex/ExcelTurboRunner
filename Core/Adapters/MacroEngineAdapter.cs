using System.IO;
using ExcelTurboRunner.Core.Columnar;
using ExcelTurboRunner.Core.Contracts;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Interop;

namespace ExcelTurboRunner.Core.Adapters;

internal static class WorkbookEngines
{
    public static EngineKind Select(string path,bool pure)=>pure && Path.GetExtension(path).ToLowerInvariant() is ".xlsx" or ".xlsm"
        ? EngineKind.Columnar : EngineKind.MacroIteration;

    internal static WorkerAdvice RecommendColumnar(WorkbookWorkload profile,SystemCapacity capacity) =>
        ColumnarInspection.Recommend(profile,capacity);

    public static IWorkbookEngine Create(EngineKind kind,JobObjectManager job)=>kind==EngineKind.Columnar?
        new ColumnarWorkbookEngine():new MacroEngineAdapter(job);
}

internal sealed class MacroEngineAdapter(JobObjectManager job) : IWorkbookEngine
{
    private ExcelWorkerPool? _pool;
    public EngineKind EngineKind=>EngineKind.MacroIteration;
    public RunAudit Audit=>_pool?.Audit??new();
    public int ReadyCount=>_pool?.ReadyCount??0;
    public event Action? CapacityChanged;
    public event Action<EngineProgress>? Progress;
    public event Action<string>? Log;

    public Task<InspectionReport> InspectAsync(InspectRequest request,CancellationToken token)=>Task.Run(()=>
    {
        WorkbookWorkload? profile=null;
        var items=request.Macros??[];
        var estimates=new MacroWorkload[items.Count];
        var gate=new ProgressGate(p=>Progress?.Invoke(p));
        var summary=FormulaBook.Inspect(request.Path,token,s=>gate.Report(s),book=>
        {
            profile=WorkbookWorkload.Count(book,request.Project?.UncompressedXmlMB??0,token);
            gate.Report("",profile:profile);
        },book=>
        {
            var anchors=book.Graph.Cycles.SelectMany(c=>c).Select(n=>n.Cell.Sheet).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            profile=profile! with
            {
                HasCircularIteration=book.Iterate || anchors.Length>0,
                ThinCandidates=book.Bands.Values.Sum(b=>Math.Max(0,b.Last-b.KeepThrough)*b.Columns.Length)
            };
            for(int i=0;i<items.Count;i++)
            {
                token.ThrowIfCancellationRequested();
                estimates[i]=items[i].Workload.WithTiers(book,request.Project!,items[i].Sub,anchors);
            }
        });
        return new InspectionReport(summary,profile,estimates);
    },token);

    public async Task<EngineResult> ExecuteAsync(ExecutionRequest request,CancellationToken token)
    {
        var target=request.Target??throw new ArgumentException("缺少执行目标");
        var gate=new ProgressGate(p=>Progress?.Invoke(p));
        _pool=new ExcelWorkerPool(request.Workers,message=>Log?.Invoke(message),job);
        _pool.CapacityChanged+=()=>CapacityChanged?.Invoke();
        double? latest=null;
        _pool.Progress+=(phase,percent,speedup)=>
        {
            if(speedup.HasValue)latest=speedup;
            gate.Report(phase,target.FormulaOnly?percent:(_pool.DisplayPercent??-1),latest);
        };
        var path=await _pool.RunAsync(request.Path,target,request.Version,token).ConfigureAwait(false);
        gate.Report("运行完成",100,latest);
        return new(path,_pool.LastWrittenSheetCount,EngineKind,EngineAudit.Capture(Audit));
    }

    public ValueTask DisposeAsync()=>_pool?.DisposeAsync()??ValueTask.CompletedTask;
}
