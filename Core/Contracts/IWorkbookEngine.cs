using System.Diagnostics;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Parser;

[assembly:System.Runtime.CompilerServices.InternalsVisibleTo("M2")]

namespace ExcelTurboRunner.Core.Contracts;

internal enum EngineKind { MacroIteration, Columnar }
internal sealed record InspectRequest(string Path,VbaProject? Project=null,
    IReadOnlyList<(VbaSub Sub,MacroWorkload Workload)>? Macros=null);
internal sealed record InspectionReport(string Summary,WorkbookWorkload? Profile,IReadOnlyList<MacroWorkload>? Estimates=null);
internal sealed record ExecutionRequest(string Path,int Workers,MacroTarget? Target=null,WorkbookVersion? Version=null,string? Output=null,bool NativeAudit=false);
internal sealed record EngineProgress(string Phase,double Percent,double? Speedup=null,WorkbookWorkload? Profile=null);
internal sealed record EngineTelemetry(long LoadMs,long CheckMs,long ComputeMs,long WriteMs,long ElapsedMs,long PeakBytes,
    long Formulas,int Blocks,int Templates,int Chunks,int Indexes,long GroupQueries,long GroupHits,long JoinQueries,long JoinHits,
    long Resolved,long Missing,long Offsets,int FallbackBlocks,long FallbackCells,int ExcelProcesses)
{
    internal int CseBlocks {get;init;}
    internal long CseSaved {get;init;}
    internal int DictionaryBlocks {get;init;}
    internal long DictionarySaved {get;init;}
    internal long VerifyMs {get;init;}
    internal int Samples {get;init;}
    internal int NativeSamples {get;init;}
}
internal sealed record EngineAudit(int Workers,int Finished,int Errors,int Incomplete,int Divergent,int Degraded)
{
    internal static EngineAudit Capture(RunAudit audit)=>new(audit.Workers,audit.Finished,audit.Errors.Count,
        audit.IncompleteShards.Count,audit.Scenes.Count(s=>s.Divergence!=null),audit.Scenes.Count(s=>s.Degraded));
}
internal sealed record EngineResult(string Output,int WrittenSheets,EngineKind Kind,EngineAudit Outcome,EngineTelemetry? Metrics=null);

internal interface IWorkbookEngine : IAsyncDisposable
{
    EngineKind EngineKind { get; }
    RunAudit Audit { get; }
    int ReadyCount { get; }
    event Action? CapacityChanged;
    event Action<EngineProgress>? Progress;
    event Action<string>? Log;
    Task<InspectionReport> InspectAsync(InspectRequest request,CancellationToken token);
    Task<EngineResult> ExecuteAsync(ExecutionRequest request,CancellationToken token);
}

internal sealed class ProgressGate(Action<EngineProgress> send)
{
    private long _next;
    public void Report(string phase,double percent=0,double? speedup=null,WorkbookWorkload? profile=null)
    {
        long now=Stopwatch.GetTimestamp(),expected=Volatile.Read(ref _next);
        if(percent<100 && profile==null && now<expected)return;
        if(Interlocked.CompareExchange(ref _next,now+Stopwatch.Frequency/5,expected)==expected)
            send(new(phase,percent,speedup,profile));
    }
}
