using System.Collections.Concurrent;
using System.IO;
using System.Runtime.InteropServices;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

internal sealed record Handoff(int Shard, int Attempt, int Pid, bool Reused, int Resume, string Reason);
internal sealed record PoisonScene(int Shard, int Scene, string Reason);

internal sealed class IncompleteShardException(string message) : Exception(message);

internal sealed class ShardVerification(int size)
{
    private readonly TaskCompletionSource[] _visits = Enumerable.Range(0,size)
        .Select(_ => new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously)).ToArray();
    private int _total;
    internal int Total => Volatile.Read(ref _total);
    internal int[] Completed { get; } = new int[size];
    internal void Release(int shard) => _visits[shard].TrySetResult();
    internal async Task<int> ExpectedTotalAsync(int shard, int visited, CancellationToken token)
    {
        // A retry may reveal a longer loop than this shard's first (short) return.
        lock (_visits) _total = Math.Max(_total, visited);
        Release(shard);
        await Task.WhenAll(_visits.Select(x => x.Task)).WaitAsync(token).ConfigureAwait(false);
        return Total;
    }

    internal static int Expected(int total, int size, int shard, IEnumerable<int> poison) =>
        (total <= shard ? 0 : 1 + (total - 1 - shard) / size) -
        poison.Count(i => i > 0 && i <= total && (i-1) % size == shard);

    // Static short loops have their worker count capped at planning time. A
    // launched shard with no completed work must be replayed, never published.
    internal string? Check(int shard, int visited, int actual, int total, IEnumerable<int> poison, int flight = 0)
    {
        if (visited <= 0 || total <= 0) return "全局循环遍历 0 步，宏提前返回";
        int expected = Expected(total, Completed.Length, shard, poison);
        if (actual == 0) return $"异常零步，遍历 {visited}/{total}，完成 0/{expected} 步";
        if (visited != total || actual != expected || flight != 0)
            return $"遍历 {visited}/{total}，完成 {actual}/{expected} 步，在途步号 {flight}";
        return null;
    }
}

public sealed partial class ExcelWorkerPool
{
    private const int MaxHandoffs = 4, MaxPoison = 5;

    // Each shard has a single consumer. Worker ownership passes through the idle queue only
    // after the workbook is closed and every COM reference has been released on its STA.
    private async Task<WorkerResult> RunShardAsync(int shard, ExcelWorker first, ConcurrentQueue<ExcelWorker> idle,
        string masterPath, PreparedMaster master, MacroTarget macro, ShardPlan plan, Func<string,string> temp,
        Action<ShardAttempt,int> progressFile, Action<bool> active, ShardVerification verification, CancellationToken token)
    {
        var audit = Audit;
        var parts = new List<WorkbookDelta>();
        var retained = new SortedDictionary<int, SceneResult[]>();
        var poison = new HashSet<int>();
        int resume = 0, previousFault = 0, priorSteps = 0;
        ShardAttempt? previous = null;
        RunAudit? previousEvents = null;
        string reason = "";
        ExcelWorker? worker = first;
        SolverStatistics lastStats = default;
        bool finished = false, shortReturn = false;
        int number = 0;

        void SaveEvents(RunAudit events, int through)
        {
            foreach (var group in events.Scenes.Where(x => x.Scene <= through && !poison.Contains(x.Scene)).GroupBy(x => x.Scene))
                retained[group.Key] = group.ToArray();
        }

        async Task ReadSavedAsync(ExcelWorker reader)
        {
            if (previous == null) return;
            var state = previous.ReadCommitted();
            int dirty = 0;
            bool incremental = false;
            try
            {
                var disk = await reader.RecoverAsync(previous.PathName, master, token);
                parts.Add(disk);
                // Diff visits every UsedRange, ignores original formula cells and keeps numeric zero.
                // Inputs alone are not proof that a local output array has been flushed.
                foreach (var sheet in disk.Values)
                {
                    var coords = sheet.Where(x=>x.Value != null).Select(x=>x.Key).ToArray();
                    dirty += coords.Length;
                    if (state.SavedCount > 0 && (coords.Select(c=>c.Row).Distinct().Count() >= state.SavedCount ||
                        coords.Select(c=>c.Column).Distinct().Count() >= state.SavedCount)) incremental = true;
                }
                disk.Spill(temp,token);
                incremental &= !plan.Buffered && state.LastSavedStep > resume;
            }
            catch (Exception ex) when (!token.IsCancellationRequested)
            {
                Log($"[断点读取失败] Shard {shard} · {ExceptionDetails.Describe(ex)}，从头重放。");
                incremental = false;
            }
            if (incremental)
            {
                resume = state.LastSavedStep;
                priorSteps += state.SavedCount;
                SaveEvents(previousEvents!,resume);
            }
            else if (plan.Buffered || state.SavedCount > 0)
            {
                resume = priorSteps = 0;
                retained.Clear();
            }
            Log($"[断点核验] Shard {shard} · UsedRange 非空变化 {dirty} 格 · 确认 {state.SavedCount} 步 · 数组缓冲 {plan.Buffered} · 续算下界 {resume}");
            previous = null;
        }

        async Task RetireAsync(ExcelWorker retired, bool failed = true)
        {
            Interlocked.Decrement(ref _ready);
            if (failed) retired.AbortFault();
            try
            {
                await retired.DisposeAsync();
                lock (_workers) _workers.Remove(retired);
            }
            catch (Exception ex) { Log($"[故障进程清理] PID {retired.ProcessId} · {ExceptionDetails.Describe(ex)}"); }
            CapacityChanged?.Invoke();
        }

        for (; number <= MaxHandoffs; ++number)
        {
            token.ThrowIfCancellationRequested();
            bool reused = false;
            int assignedPid = 0;
            ShardAttempt? attempt = null;
            var events = new RunAudit();
            WorkbookDelta? memory = null;
            try
            {
                if (worker == null)
                {
                    while (idle.TryDequeue(out var candidate))
                    {
                        if (candidate.TryGetCpu(out _)) { worker = candidate; reused = true; break; }
                        await RetireAsync(candidate);
                    }
                    if (worker == null)
                    {
                        var fresh = new ExcelWorker(_job, _dialogs, Log);
                        try { await StartWorkerAsync(fresh, token); }
                        catch { await fresh.DisposeAsync(); throw; }
                        lock (_workers) _workers.Add(fresh);
                        worker = fresh;
                    }
                }
                if (number > 0)
                {
                    await ReadSavedAsync(worker);
                    audit.Handoffs.Enqueue(new(shard,number,worker.ProcessId,reused,resume,reason));
                    Log($"[分片接力] Shard {shard} · Attempt {number} · {(reused ? "空闲补位" : "重启")} PID {worker.ProcessId} · 从全局步 {resume} 之后续算");
                }
                string stem = $"shard_{shard}_attempt_{number}";
                assignedPid = worker.ProcessId;
                string relative = Path.Combine(stem,stem);
                string path = temp(relative + ".xlsb");
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                foreach (string ext in new[]{".progress",".events",".checkpoint",".checkpoint.new"}) temp(relative + ext);
                File.Copy(masterPath,path,false);
                attempt = new ShardAttempt(path,shard,number,resume,poison,Log);
                progressFile(attempt,priorSteps);
                Log($"[分片启动] Shard {shard} · Attempt {number} · PID {worker.ProcessId} · {attempt.Checkpoint}");
                using var cancelWatch = CancellationTokenSource.CreateLinkedTokenSource(token);
                var watching = attempt.WatchAsync(worker,cancelWatch.Token);
                WorkerResult result;
                try
                {
                    result = await worker.RunAsync(path,macro,plan,shard,master,token,active,events,d=>memory=d,attempt);
                }
                finally { cancelWatch.Cancel(); await watching; }
                if (attempt.Fault != null) throw new IOException(attempt.Fault);
                int visited = attempt.Visited, actual = priorSteps + attempt.Executed;
                // Do not return a zero-step worker to the idle queue for its own retry.
                if (verification.Check(shard,visited,actual,visited,poison,attempt.InFlightStep) is string localError)
                    throw new IncompleteShardException(localError);
                // Return the physical worker before waiting for peer totals. A peer can use it
                // to recover while this logical shard is waiting for verification.
                idle.Enqueue(worker);
                worker = null;
                int total = await verification.ExpectedTotalAsync(shard,visited,token);
                if (verification.Check(shard,visited,actual,total,poison,attempt.InFlightStep) is string peerError)
                    throw new IncompleteShardException(peerError);
                verification.Completed[shard] = actual;
                audit.LoopCounts[shard+1] = visited;
                Log($"[分片对账] Shard {shard} · 全局遍历 {visited} · 完成 {actual}/{ShardVerification.Expected(total, plan.Workers, shard, poison)} 步");
                parts.Add(result.Changes);
                lastStats = result.Statistics;
                audit.Outputs.Accept(events.Outputs);
                SaveEvents(events,int.MaxValue);
                finished = true;
                break;
            }
            catch (Exception ex) when (!token.IsCancellationRequested)
            {
                int pid = worker?.ProcessId ?? assignedPid;
                int flight = attempt?.ReadCommitted().InFlightStep ?? 0;
                reason = attempt?.Fault ?? ExceptionDetails.Describe(ex);
                bool incomplete = ex is IncompleteShardException;
                string error = incomplete
                    ? $"[异常静默早退] Shard {shard} · Worker {shard+1} (PID {pid}) · Attempt {number} · {reason}"
                    : $"[Worker 报错] Worker {shard+1} (PID {pid}) · Attempt {number} · Scene {flight}: {ExceptionDetails.Describe(ex)}\n{ex}";
                audit.Failures.Enqueue(error);
                Log(error);
                if (incomplete)
                {
                    shortReturn = true;
                    // A normal return with a short traversal is not a confirmed prefix.
                    previous = null;
                    parts.Clear();
                    retained.Clear();
                    resume = priorSteps = 0;
                }
                else
                {
                    if (memory != null) { memory.Spill(temp,token); parts.Add(memory); }
                    if (attempt != null) { previous = attempt; previousEvents = events; }
                }
                bool fatal = attempt?.Fault != null || ex.GetBaseException() is COMException ||
                    (worker != null && !worker.TryGetCpu(out _));
                if (worker != null) await RetireAsync(worker, fatal);
                worker = null;
                if (fatal && flight > 0 && previousFault == flight && poison.Count < MaxPoison && poison.Add(flight))
                {
                    retained.Remove(flight);
                    audit.Poison.Enqueue(new(shard,flight,reason));
                    Log($"[毒丸场景跳过] Shard {shard} · Scene {flight} 连续 2 次触发进程级致命异常 ({reason})，已自动隔离跳过该单点，继续抢救后续场景！");
                }
                previousFault = fatal ? flight : 0;
                if (number == MaxHandoffs || poison.Count >= MaxPoison || (!incomplete && !fatal && attempt != null))
                {
                    audit.Errors[shard+1] = error;
                    if (shortReturn)
                    {
                        string message = $"[存在漏算分片，结果不完整] Shard {shard} · Worker {shard+1} · {number} 次接力后仍未通过对账。{reason}";
                        audit.IncompleteShards[shard+1] = message;
                        Log(message);
                    }
                    if (previous != null)
                    {
                        SaveEvents(previousEvents!,previous.ReadCommitted().LastSavedStep);
                        audit.LastCopies[shard+1] = previous.PathName;
                    }
                    break;
                }
            }
        }
        if (finished && poison.Count == 0 && verification.Completed[shard] > 0) Interlocked.Increment(ref audit.Finished);
        if (poison.Count > 0) audit.Errors.TryAdd(shard+1,$"Shard {shard} 跳过全局步 {string.Join(", ",poison.Order())}");
        var unique = retained.Values.SelectMany(group => group).ToArray();
        foreach (var scene in unique) audit.Scenes.Enqueue(scene);
        if (number > 0 || !finished)
        {
            if (master.Solver != null) lastStats = SolverStatistics.FromScenes(unique,lastStats.TearCount);
            // Never apply a clear from an incomplete segment to the clean workbook.
            parts.Add(new WorkbookDelta());
        }
        return new WorkerResult(parts.Count == 1 ? parts[0] : DirtySheetOverlay.Merge(parts,token),lastStats);
    }
}
