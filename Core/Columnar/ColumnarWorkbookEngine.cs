using System.Diagnostics;
using System.IO;
using ExcelTurboRunner.Core.Contracts;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Parser;

namespace ExcelTurboRunner.Core.Columnar;

internal sealed class ColumnarWorkbookEngine : IWorkbookEngine
{
    private Task? _work;
    public EngineKind EngineKind=>EngineKind.Columnar;
    public RunAudit Audit { get; }=new();
    public int ReadyCount=>0;
    public event Action? CapacityChanged { add {} remove {} }
    public event Action<EngineProgress>? Progress;
    public event Action<string>? Log;

    public Task<InspectionReport> InspectAsync(InspectRequest request,CancellationToken token)
    {
        var task=Task.Run(()=>ColumnarInspection.Describe(StreamingColumnarLoader.Inspect(request.Path,token,
            p=>Progress?.Invoke(new(p.ToString(),0)))),token);
        _work=task;
        return task;
    }

    public Task<EngineResult> ExecuteAsync(ExecutionRequest request,CancellationToken token)
    {
        var task=Task.Run(()=>Execute(request,token),token);
        _work=task;
        return task;
    }

    private EngineResult Execute(ExecutionRequest request,CancellationToken token)
    {
        var timer=Stopwatch.StartNew();
        var gate=new ProgressGate(p=>Progress?.Invoke(p));
        void Write(string text)=>Log?.Invoke(text);
        var source=Path.GetFullPath(request.Path);
        string folder=Path.GetDirectoryName(source)!,extension=Path.GetExtension(source);
        var output=Path.GetFullPath(request.Output??Path.Combine(folder,
            $"{Path.GetFileNameWithoutExtension(source)}_极速结果_{DateTime.Now:yyyyMMdd_HHmmss_fffffff}{extension}"));
        if(!extension.Equals(Path.GetExtension(output),StringComparison.OrdinalIgnoreCase)||File.Exists(output))
            throw new IOException("结果文件必须为同格式的新文件");
        string temp=Path.Combine(Path.GetDirectoryName(output)!,Guid.NewGuid().ToString("N")+extension);
        string snapshot=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N")+extension);
        try
        {
            gate.Report("读取工作簿",1);
            using(var input=new FileStream(source,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
            using(var to=new FileStream(snapshot,FileMode.CreateNew,FileAccess.Write,FileShare.None))
            {
                var version=request.Version??WorkbookVersion.From(input);
                version.Check(input);
                var buffer=new byte[131072];
                int n;
                while((n=input.Read(buffer))!=0){token.ThrowIfCancellationRequested();to.Write(buffer,0,n);}
                version.Check(input);
            }
            long copied=timer.ElapsedMilliseconds;
            var scan=StreamingColumnarLoader.Inspect(snapshot,token,p=>gate.Report(p.ToString(),5+14d*p.Sheet/p.Sheets));
            var store=scan.Store;
            Write($"[列块归并] {store.OriginalBlockCount:N0} → {store.Blocks.Count:N0} · 调度边 {scan.Graph.EdgeCount:N0} · 列枢纽 {scan.Graph.HubCount:N0} · 枢纽边 {scan.Graph.HubEdges:N0} · 复核候选环 {scan.Graph.RefinedComponents:N0}");
            long begin=timer.ElapsedMilliseconds;
            long total=Math.Max(1,store.FormulaCount);
            var runner=new VectorizedExecutor(scan,snapshot,token,Write);
            List<TruthSample> samples;
            long calculated;
            using(runner)
            {
                runner.Run(request.Workers,n=>gate.Report("列块求值",20+55d*n/total));
                calculated=timer.ElapsedMilliseconds;
                samples=SamplingTruthVerifier.Verify(scan,runner,token,Write);
            }
            long verified=timer.ElapsedMilliseconds;
            int written=StreamingXlsxWriter.Write(snapshot,temp,store,token,n=>gate.Report("流式写入公式缓存",75+24d*n/total));
            long done=timer.ElapsedMilliseconds;
            int native=0;
            if(request.NativeAudit)
            {
                Progress?.Invoke(new("Excel 原生抽样复核",99));
                using var audit=new MicroFallbackEvaluator(store,temp,token,Write);
                native=Math.Min(samples.Count,120);
                audit.Verify(samples.Take(native).ToArray());
            }
            using var process=Process.GetCurrentProcess();
            var metrics=new EngineTelemetry(copied+scan.LoadMs,begin-copied-scan.LoadMs,calculated-begin,done-verified,timer.ElapsedMilliseconds,
                process.PeakWorkingSet64,store.FormulaCount,store.Blocks.Count,runner.Templates,runner.Chunks,runner.IndexCount,
                runner.Groups,runner.GroupHits,runner.Joins,runner.JoinHits,runner.Indirect,runner.Missing,runner.Offsets,
                runner.FallbackBlocks,runner.FallbackCells,runner.Processes+(request.NativeAudit?1:0))
            {
                CseBlocks=runner.CseBlocks,CseSaved=runner.CseSaved,DictionaryBlocks=runner.Compressed.Count,
                DictionarySaved=runner.DictionarySaved,VerifyMs=verified-calculated,Samples=samples.Count,NativeSamples=native
            };
            Audit.Workers=Audit.Finished=request.Workers;
            var stats=Audit.Formula;
            stats.Scenario="列式直算 M3";
            stats.Total=(int)store.FormulaCount;
            stats.Direct=stats.Total-(int)runner.FallbackCells;
            stats.Fallback=(int)runner.FallbackCells;
            stats.Indexes=runner.IndexCount;
            stats.Indirect=(int)runner.Indirect;
            stats.Offset=(int)runner.Offsets;
            stats.Clips=runner.TrimmedRanges;
            stats.Slices=Math.Min(request.Workers,runner.Chunks);
            stats.OutputCalculation=store.Mode;
            stats.RefreshedSheets=written;
            stats.Times["加载"]=metrics.LoadMs;
            stats.Times["检查"]=metrics.CheckMs;
            stats.Times["计算"]=metrics.ComputeMs;
            stats.Times["写回"]=metrics.WriteMs;
            Write($"[列式直算] {metrics.Blocks} 块 · 编译 {metrics.Templates} 个模板 · {metrics.Chunks} 个任务 · {metrics.Indexes} 个索引");
            stats.Times["独立自检"]=metrics.VerifyMs;
            Write($"[优化] CSE 提取 {runner.CseBlocks} 块 · 命中 {runner.CseHits} 块 · 复用 {runner.CseSaved} 格 · 字典压缩 {runner.Compressed.Count} 块 · 免算 {runner.DictionarySaved} 格");
            Write($"[哈希算子] GroupBy 调用 {runner.Groups} · 非空键命中 {runner.GroupHits} · Join 调用 {runner.Joins} · 非空键命中 {runner.JoinHits} · INDIRECT 有效 {runner.Indirect} / 缺表 {runner.Missing} / 无效 {runner.Invalid} · 同行 OFFSET {runner.Offsets}");
            Write($"[微兜底] {runner.FallbackBlocks} 块 / {runner.FallbackCells} 格 · Excel {runner.Processes} 个进程");
            Write($"[耗时 ms] 加载 {metrics.LoadMs} · 检查 {metrics.CheckMs} · 计算 {metrics.ComputeMs} · 写回 {metrics.WriteMs} · 自检 {metrics.VerifyMs} · 总计 {metrics.ElapsedMs}");
            token.ThrowIfCancellationRequested();
            File.Move(temp,output);
            return new(output,written,EngineKind,EngineAudit.Capture(Audit),metrics);
        }
        catch(Exception) when(token.IsCancellationRequested){throw new OperationCanceledException(token);}
        finally
        {
            try { File.Delete(snapshot); } finally { File.Delete(temp); }
        }
    }

    public async ValueTask DisposeAsync()
    {
        if(_work!=null)await _work.ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
    }
}
