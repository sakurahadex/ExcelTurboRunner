using System.Diagnostics;
using System.IO;
using System.Text.Json;

namespace ExcelTurboRunner.Core.Engine;

internal sealed record ShardCheckpoint(int LastSavedStep, int InFlightStep, int ExecutedInRun, int SavedCount,
    int TotalVisitedSteps = 0);

internal sealed class ShardAttempt(string path, int shard, int number, int resume, HashSet<int> poison, Action<string> log)
{
    internal readonly string PathName = path;
    internal readonly string Progress = Path.ChangeExtension(path, ".progress");
    internal readonly string Checkpoint = Path.ChangeExtension(path, ".checkpoint");
    internal int Resume => resume;
    internal string Blocked => poison.Count == 0 ? "0" : string.Join(", ", poison.Order());
    private volatile ShardCheckpoint _state = new(resume, 0, 0, 0);
    internal ShardCheckpoint State { get => _state; private set => _state = value; }
    // A workbook save and even a successful replacement of the sidecar file
    // are not prerequisites for observing a completed gate. Only State can
    // advance a durable restart boundary.
    private volatile ShardCheckpoint? _live;
    internal int CompletedSteps => _live?.ExecutedInRun ?? 0;
    internal int InFlightStep => _live?.InFlightStep ?? 0;
    internal bool HadPulse => _live != null;
    internal string? Fault { get; private set; }

    // Called synchronously by the VBA gate, including when acceleration is disabled.
    internal void Commit(int saved, int flight, int executed, int savedCount)
        => Publish(new(saved, flight, executed, savedCount));

    internal int Visited { get; private set; }
    internal int Executed { get; private set; }
    internal void Finish(Array counters)
    {
        int first = counters.GetLowerBound(0);
        Visited = Convert.ToInt32(counters.GetValue(first));
        Executed = Convert.ToInt32(counters.GetValue(first + 1));
        Publish((_live ?? State) with { TotalVisitedSteps = Visited, ExecutedInRun = Executed });
    }

    private void Publish(ShardCheckpoint next)
    {
        _live = next;
        try
        {
            var temp = Checkpoint + ".new";
            using (var stream = new FileStream(temp, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                JsonSerializer.Serialize(stream, next, JsonOptions);
                // In-flight markers only protect against an Excel crash. Force
                // the disk cache only for an actual workbook save boundary.
                if (next.LastSavedStep > State.LastSavedStep) stream.Flush(true);
            }
            // A concurrent status reader can briefly delay NTFS replacement even
            // with delete sharing. Retry the rename, never truncate the old file.
            for (int retry = 0; ; retry++)
            {
                try { File.Move(temp, Checkpoint, true); break; }
                catch (Exception ex) when (retry < 5 && ex is IOException or UnauthorizedAccessException)
                {
                    Thread.Sleep(5 << retry);
                }
            }
            if (next.LastSavedStep > State.LastSavedStep)
                log($"[检查点] Shard {shard} · Attempt {number} · 已保存全局步 {next.LastSavedStep}，本段完成 {next.SavedCount} 步。");
            State = next;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Do not advance the durable boundary or blame a stale in-flight step.
            State = State with { InFlightStep = 0 };
            log($"[检查点写入失败] Shard {shard} · {ExceptionDetails.Describe(ex)}");
        }
    }

    internal ShardCheckpoint ReadCommitted()
    {
        try
        {
            if (!File.Exists(Checkpoint)) return new(Resume,0,0,0);
            using var input = File.Open(Checkpoint, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            var saved = JsonSerializer.Deserialize<ShardCheckpoint>(input, JsonOptions);
            if (saved == State) return saved;
        }
        catch (Exception ex) when (ex is IOException or JsonException or UnauthorizedAccessException)
        {
            log($"[检查点异常] Shard {shard} · {ExceptionDetails.Describe(ex)}");
        }
        log($"[检查点异常] Shard {shard} 未确认本段状态，保留上一段已确认下界。");
        return new(Resume,0,0,0);
    }

    private static readonly JsonSerializerOptions JsonOptions = new() { PropertyNamingPolicy = JsonNamingPolicy.CamelCase };

    internal async Task WatchAsync(ExcelWorker worker, CancellationToken stop)
    {
        var clock = Stopwatch.StartNew();
        var watch = new WorkerHealth();
        ShardCheckpoint? previous = null;
        long stamp = 0, lastFile = 0;
        int misses = 0;
        using var timer = new PeriodicTimer(TimeSpan.FromSeconds(5));
        try
        {
            while (await timer.WaitForNextTickAsync(stop))
            {
                if (!worker.TryGetCpu(out var cpu))
                {
                    Fault = "Excel 进程已退出";
                    return;
                }
                // Heartbeats from the STA and the solver file are independent.
                // A locked sidecar cannot turn a progressing worker into a timeout.
                var pulse = _live;
                if (!ReferenceEquals(previous, pulse)) { previous = pulse; stamp++; }
                var file = await WorkerHealth.ReadPulseAsync(() => File.GetLastWriteTimeUtc(Progress).Ticks, stop);
                if (file is null)
                {
                    if (++misses == 1) log($"[心跳] Shard {shard} 文件暂不可读，下一轮复核。");
                    if (misses <= 2) continue;
                }
                else
                {
                    if (file.Value != lastFile) { lastFile = file.Value; stamp++; }
                    misses = 0;
                }
                if (!watch.Stalled(clock.Elapsed, stamp, cpu)) continue;
                stop.ThrowIfCancellationRequested();
                Fault = "90 秒无心跳且 CPU 时间未增长";
                log($"[看门狗] Shard {shard} · PID {worker.ProcessId} · {Fault}");
                worker.AbortFault();
                return;
            }
        }
        catch (OperationCanceledException) when (stop.IsCancellationRequested) { }
    }
}

internal sealed class WorkerHealth
{
    internal static async Task<long?> ReadPulseAsync(Func<long> read, CancellationToken token)
    {
        for (int attempt=0; ; attempt++)
        {
            token.ThrowIfCancellationRequested();
            try { return read(); }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException)
            {
                if (attempt == 2) return null;
                await Task.Delay(50 << attempt, token).ConfigureAwait(false);
            }
        }
    }

    private long _stamp;
    private TimeSpan _cpu, _lastActivity;
    // Any positive sample extends the idle deadline, including growth below 200 ms / 30 s.
    internal bool Stalled(TimeSpan now, long stamp, TimeSpan cpu)
    {
        if (_stamp != stamp || cpu > _cpu) _lastActivity = now;
        (_stamp, _cpu) = (stamp, cpu);
        return now - _lastActivity >= TimeSpan.FromSeconds(90);
    }
}
