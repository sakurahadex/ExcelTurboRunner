using ExcelTurboRunner.Core.FormulaTurbo;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

/// <summary>
/// 仅对受信任的本地工作簿使用。宏拥有当前用户权限，临时副本不是代码沙箱。
/// 一个池串行接收作业，每个作业内并发分片。中止时回收独占的后台进程。
/// </summary>
public sealed partial class ExcelWorkerPool : IAsyncDisposable
{
    internal RunAudit Audit { get; private set; } = new();
    private int _count;
    private int _ready;
    public int ReadyCount => Volatile.Read(ref _ready);
    internal int LastWrittenSheetCount { get; private set; }
    public event Action? CapacityChanged;
    internal double? DisplayPercent {get;private set;}
    public event Action<string, double, double?>? Progress;
    private readonly List<ExcelWorker> _workers = [];
    private readonly JobObjectManager _job;
    private readonly bool _ownsJob;
    private readonly DialogInterceptor _dialogs;
    private readonly Action<string>? _logger;
    private readonly SemaphoreSlim _gate = new(1, 1);
    private bool _disposed;

    public ExcelWorkerPool(int workerCount, Action<string>? log = null, JobObjectManager? job = null)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(workerCount);
        _count = workerCount;
        _logger = log;
        _ownsJob = job == null;
        _job = job ?? new JobObjectManager();
        _dialogs = new DialogInterceptor(Log);
    }

    private void Log(string message)
    {
        try { _logger?.Invoke(message); }
        catch (Exception error) { Trace.TraceError(error.ToString()); }
    }

    // Configuration only. Offline inspection and resizing never activate Excel.
    public Task ResizeAsync(int count, CancellationToken token = default) =>
        ExclusiveAsync(() =>
        {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(count);
            _count = count;
            return Task.FromResult(true);
        }, token);

    private async Task StartWorkerAsync(ExcelWorker worker, CancellationToken token, ExcelActivationBatch? batch = null)
    {
        await worker.StartAsync(token,batch);
        Interlocked.Increment(ref _ready);
        CapacityChanged?.Invoke();
    }

    public Task<string> RunSingleAsync(string sourcePath, MacroTarget macro, CancellationToken token = default) =>
        ExclusiveAsync(() => ExecuteAsync(sourcePath, macro, 1, null, token), token);

    public Task<string> RunAsync(string sourcePath, MacroTarget macro, CancellationToken token = default) =>
        RunAsync(sourcePath, macro, null, token);

    internal Task<string> RunAsync(string sourcePath, MacroTarget macro, WorkbookVersion? expected, CancellationToken token) =>
        ExclusiveAsync(() => ExecuteAsync(sourcePath, macro, _count, expected, token), token);

    private async Task<T> ExclusiveAsync<T>(Func<Task<T>> work, CancellationToken token)
    {
        await _gate.WaitAsync(token).ConfigureAwait(false);
        try
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            return await Task.Run(work, token).ConfigureAwait(false);
        }
        finally { _gate.Release(); }
    }

    private async Task EnsureWorkersAsync(int n, CancellationToken token)
    {
        if (_workers.Count >= n) return;
        try
        {
            var cold = Stopwatch.StartNew();
            var pending = new List<ExcelWorker>();
            while (_workers.Count < n)
            {
                var worker = new ExcelWorker(_job, _dialogs, Log);
                _workers.Add(worker);
                pending.Add(worker);
            }
            await using var batch = new ExcelActivationBatch(_job, Log);
            await batch.LaunchAsync(pending.Count, token);
            await Task.WhenAll(pending.Select(worker => StartWorkerAsync(worker, token, batch)));
            Log($"[按需启动] {pending.Count} 个 Excel 实例已就绪，用时 {cold.Elapsed.TotalSeconds:F2} 秒。");
            token.ThrowIfCancellationRequested();
            if (_workers.Select(w => w.ProcessId).Distinct().Count() != n)
                throw new InvalidOperationException("Excel 未提供独立的进程。");
        }
        catch
        {
            await StopWorkersAsync();
            token.ThrowIfCancellationRequested();
            throw;
        }
    }

    private async Task<string> ExecuteAsync(string path, MacroTarget macro, int requested,
        WorkbookVersion? expected, CancellationToken token)
    {
        var audit = Audit = new RunAudit();
        DisplayPercent=null;
        LastWrittenSheetCount = 0;
        string source = Path.GetFullPath(path);
        bool binary = Path.GetExtension(source).Equals(".xlsb", StringComparison.OrdinalIgnoreCase);
        string ext=Path.GetExtension(source);
        if (!binary && !ext.Equals(".xlsm", StringComparison.OrdinalIgnoreCase) &&
            !(macro.FormulaOnly&&ext.Equals(".xlsx",StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("请选择 .xlsm、.xlsb 或用于纯算的 .xlsx 文件。", nameof(path));
        var id = Guid.NewGuid();
        var folder = Path.Combine(Path.GetTempPath(), "ExcelTurboRunner", id.ToString("N"));
        var files = new List<string>();
        bool preserveAttempts = false;
        string? savedWorkbook = null;
        string Temp(string name)
        {
            var file = Path.Combine(folder, name);
            lock (files) files.Add(file);
            return file;
        }
        try
        {
            Directory.CreateDirectory(folder);
            Progress?.Invoke("读取已保存的工作簿", 2, null);
            string input = Temp("source_copy"+ext);
            WorkbookSource.CreateSnapshot(source, input, expected, token);
            var metrics=audit.Formula;
            metrics.Scenario=$"{(macro.FormulaOnly?"全表公式重算（不运行宏）":"宏 "+macro.Module+"."+macro.Procedure)} · 迭代 {macro.Iteration?.Enabled} · 外推 {macro.Accelerate} · 折叠 {macro.FoldCalculate} · 副本提速 {macro.Optimize} · 瘦身 {macro.Thin} · 事件 {macro.EnableEvents} · 脱水 {macro.SlimWorkbook} · 锁屏 {macro.LockRedraw}";
            if(macro.FormulaOnly)return await RunFormulasAsync(source,input,binary,macro,requested,Temp,token);
            var stage=Stopwatch.StartNew();
            var project = VbaProjectInspector.Inspect(input);
            var plan = BlindShardExecutor.PlanForRun(project, macro, requested, Log, out long? estimate);
            int n = plan.Workers;
            if (n > 1 && plan.SkipWorkbookSave)
                Log("[检查点] 局部数组在循环后整块写入，运行中仅记录进度，跳过周期性工作簿保存。");
            Progress?.Invoke($"正在启动 {n} 个 Excel 实例", 5, null);
            await EnsureWorkersAsync(n, token);
            audit.Workers = ReadyCount;
            Log($"实际计算进程 {audit.Workers}，公式线程 " + (n == 1 ? "自动" : $"每进程 {Math.Max(1, Environment.ProcessorCount / n)} 条"));
            string template = input;
            if (binary)
            {
                template = Temp("source_copy.xlsm");
                await _workers[0].ConvertBinaryCopyAsync(input, template, token);
            }
            Progress?.Invoke("分析循环与建立二进制母本", 8, null);
            macro = macro with { Iteration = macro.Iteration ?? project.Iteration };
            var formulas=FormulaBook.Read(template,token);
            metrics.Total=metrics.Fallback=formulas.Formulas.Count;
            metrics.Times["启动与解析"]=stage.ElapsedMilliseconds;
            stage.Restart();
            FormulaGraph? graph = null;
            if (macro.Accelerate && !plan.HasCalculate) Log("目标宏及直接调用的过程中未找到可接管的 Calculate，跳过寻环。");
            if (macro.Accelerate && plan.HasCalculate)
            {
                graph = formulas.Graph;
                Log($"[静态寻环] Tarjan SCC {graph.Cycles.Count} 个，候选环节点 {graph.Cycles.Sum(c => c.Count)} 个，动态引用 {graph.DynamicCells.Count} 格。");
            }
            string work = template;
            if (macro.SlimWorkbook)
            {
                work = WorkbookSlimmer.CreateWorkerCopy(template, id, 0);
                files.Add(work);
            }
            var frozen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (graph != null && !macro.EnableEvents && macro.SlimWorkbook)
            {
                var candidate = Temp("frozen.xlsm");
                try
                {
                    var access = MacroSheetAccess.Analyze(project, macro, formulas, formulas.ActiveSheet);
                    var eligible = FrozenSheets.Select(graph, access, VbaHotPatcher.CalculationSwitches(project, macro));
                    if (eligible.Count > 0)
                    {
                        int removed = FrozenSheets.Copy(work, candidate, eligible, token);
                        Log($"[副本剪枝] 仅在计算副本冻结 {eligible.Count} 张表，移除 {removed} 个公式，保留原缓存。");
                        frozen = eligible;
                        work = candidate;
                    }
                    else Log("[副本剪枝] 没有可确认全程静音的候选表，保留公式。");
                }
                catch (Exception ex) when (ex is IOException or InvalidDataException or System.Xml.XmlException or NotSupportedException)
                {
                    Log($"[副本剪枝] 保留完整副本，{ex.Message}");
                }
            }
            string masterPath = Temp("master.xlsb");
            var master = await _workers[0].PrepareAsync(work, masterPath, macro, n, graph, token, project,formulas,metrics);
            if (frozen.Count != 0 && (!frozen.IsSubsetOf(master.Mute.Keys) || frozen.Overlaps(master.Access.Accessed)))
            {
                Log("[副本剪枝] 运行期依赖与静态计划不符，重新制备完整母本。");
                frozen.Clear();
                File.Delete(masterPath);
                master = await _workers[0].PrepareAsync(template, masterPath, macro, n, graph, token, project, formulas, metrics);
            }
            string[] paths = new string[n];
            var reports = new string[n];
            var initial = _workers.Take(n).ToArray();
            var idle = new System.Collections.Concurrent.ConcurrentQueue<ExcelWorker>(_workers.Skip(n));
            var offsets = new int[n];
            if (n == 1)
            {
                token.ThrowIfCancellationRequested();
                Temp("worker_0.events");
                paths[0] = Temp("worker_0.xlsb");
                reports[0] = Temp("worker_0.progress");
                File.Copy(masterPath, paths[0]);
            }
            var meter = new CalculationProgress(n,estimate);
            var attempts = new ShardAttempt?[n];
            DisplayPercent=estimate.HasValue?0:null;
            Progress?.Invoke(meter.Display(0,0,TimeSpan.Zero).Text,20,null);
            var wall = Stopwatch.StartNew();
            var sync = new object();
            var active = new int[n];
            var steps = new long[n];
            // A macro can spend a long time between Calculate and writing the row.
            // Solver pulses describe calculation activity only, never durable output.
            var calculations = new long[n];
            var recent = new int[n];
            int done = 0;
            double total = 0;
            void ReadSteps(int i)
            {
                if (reports[i] != null && TryReadProgress(reports[i], out long count, out int last))
                {
                    recent[i] = last;
                    calculations[i] = Math.Max(calculations[i],count);
                    if (n == 1) steps[i] = Math.Max(count, steps[i]);
                }
                // Solver callbacks can occur more than once in a loop. Count completed gates.
                if (attempts[i] is { } attempt) steps[i] = Math.Max(steps[i], offsets[i] + (long)attempt.CompletedSteps);
                else if (n == 1 && !plan.TrackSerial) steps[i] = Math.Max(steps[i], audit.Scenes.Count);
            }
            using var monitor = new CancellationTokenSource();
            async Task TrackAsync()
            {
                if (!plan.HasCalculate) return;
                using var timer = new PeriodicTimer(TimeSpan.FromMilliseconds(500));
                try
                {
                    while (await timer.WaitForNextTickAsync(monitor.Token))
                    {
                        lock (sync)
                        {
                            int running = 0, ended = 0;
                            for (int i = 0; i < n; ++i)
                            {
                                int state = Volatile.Read(ref active[i]);
                                if (state == 1) running++;
                                if (state == 2) ended++;
                                ReadSteps(i);
                            }
                            if (running == 0 && ended < n) continue;
                            long count = steps.Sum();
                            var display=meter.Display(count,running,wall.Elapsed);
                            DisplayPercent=display.Percent;
                            Progress?.Invoke(display.Text,meter.Update(count,ended==n,calculations.Sum()>0),null);
                        }
                    }
                }
                catch (OperationCanceledException) when (monitor.IsCancellationRequested) { }
            }
            var snapshots = new WorkbookDelta?[n];
            var verification = new ShardVerification(n);
            async Task<WorkerResult> RunWorker(int index)
            {
                var timer = Stopwatch.StartNew();
                WorkerResult delta;
                try
                {
                    if (n > 1)
                    {
                        delta = await RunShardAsync(index,initial[index],idle,masterPath,master,macro,plan,Temp,
                            (attempt,offset) =>
                            {
                                lock (sync)
                                {
                                    attempts[index] = attempt;
                                    reports[index] = attempt.Progress;
                                    offsets[index] = offset;
                                    steps[index] = offset;
                                    calculations[index] = 0;
                                    Volatile.Write(ref active[index], 0);
                                }
                            }, running => Volatile.Write(ref active[index],running ? 1 : 2),verification,token);
                    }
                    else
                    {
                        delta = await initial[index].RunAsync(paths[index], macro, plan, index, master, token,
                            running => Volatile.Write(ref active[index], running ? 1 : 2), audit, d => snapshots[index] = d);
                        Interlocked.Increment(ref audit.Finished);
                    }
                }
                catch (Exception ex) when (!token.IsCancellationRequested)
                {
                    string error = $"[Worker 报错] Worker {index+1} (PID {initial[index].ProcessId}): {ex}";
                    audit.Errors[index+1] = error;
                    Log(error);
                    delta = new WorkerResult(snapshots[index] ?? new WorkbookDelta(), default);
                }
                finally { verification.Release(index); }
                timer.Stop();
                lock (sync)
                {
                    total += timer.Elapsed.TotalSeconds;
                    done++;
                    if (plan.HasCalculate)
                    {
                        ReadSteps(index);
                        if (n > 1 && audit.LoopCounts.ContainsKey(index+1)) steps[index] = verification.Completed[index];
                        Log($"Worker {index + 1:D2}  ·  {steps[index]} 个计算步  ·  最近收敛步数 {(recent[index] == 0 ? "—" : recent[index])}");
                    }
                    Log($"Worker {index + 1:D2}  ·  {delta.Changes.Count} 张表发生变化  ·  {timer.Elapsed.TotalSeconds:F3} s");
                    var display=meter.Display(steps.Sum(),active.Count(v=>v==1),wall.Elapsed);
                    DisplayPercent=display.Percent;
                    Progress?.Invoke(display.Text,meter.Update(steps.Sum(), done == n),
                        done == n ? total / wall.Elapsed.TotalSeconds : null);
                }
                delta.Changes.Spill(Temp,token);
                return delta;
            }
            var tracking = TrackAsync();
            WorkerResult[] changes;
            try { changes = await Task.WhenAll(Enumerable.Range(0, n).Select(RunWorker)); }
            finally { monitor.Cancel(); await tracking; }
            if (n > 1)
            {
                token.ThrowIfCancellationRequested();
                int visited = verification.Total;
                int[] blocked = audit.Poison.Select(p => p.Scene).Distinct().ToArray();
                for (int i = 0; i < n; ++i)
                {
                    string? problem = verification.Check(i, audit.LoopCounts.GetValueOrDefault(i+1),
                        verification.Completed[i], visited, blocked);
                    if (problem != null) audit.IncompleteShards.TryAdd(i+1, problem);
                }
                if (!audit.IncompleteShards.IsEmpty || verification.Completed.Sum() + blocked.Length != visited)
                {
                    preserveAttempts = true;
                    audit.Progress = steps;
                    if (audit.IncompleteShards.IsEmpty)
                        foreach (int key in Enumerable.Range(1,n)) audit.IncompleteShards[key] = "全局步数与已完成、隔离步数之和不一致";
                    string message = $"[分片对账失败] 存在漏算分片，结果不完整。Worker {string.Join(", ",audit.IncompleteShards.Keys.Order())}，已停止合并。保留计算副本 {folder}";
                    Log(message);
                    throw new InvalidDataException(message);
                }
                for (int i=0;i<n;i++) steps[i] = verification.Completed[i];
                Log($"[全局步数对账] 遍历 {visited} · 完成 {steps.Sum()} · 隔离 {blocked.Length} · {n}/{n} 分片一致");
            }
            audit.Progress = steps;
            if (plan.HasCalculate) Log($"计算步汇总 {steps.Sum()}，各 Worker 完成步数 [{string.Join(", ", steps)}]");
            token.ThrowIfCancellationRequested();
            DisplayPercent=null;
            Progress?.Invoke("按坐标合并变更", 91, null);
            bool partial = !audit.Errors.IsEmpty;
            var writer = _workers.FirstOrDefault(w => w.TryGetCpu(out _));
            if (writer == null)
            {
                await StopWorkersAsync();
                await EnsureWorkersAsync(1, token);
                writer = _workers[0];
            }
            foreach (int w in audit.Errors.Keys.Order())
            {
                string? disk = n == 1 && snapshots[w-1] == null ? paths[w-1] : audit.LastCopies.GetValueOrDefault(w);
                if (disk != null)
                {
                    try
                    {
                        var saved = await writer.RecoverAsync(disk, master, token);
                        changes[w-1] = changes[w-1] with { Changes = DirtySheetOverlay.Merge([saved,changes[w-1].Changes],token) };
                    }
                    catch (Exception ex) when (!token.IsCancellationRequested) { Log($"Worker {w} 磁盘副本回收失败 {ex}"); }
                }
                Log($"[部分异常] Worker {w} 已完成 {steps[w-1]} 步，回收 {changes[w-1].Changes.Count} 张表，后续分片结果可能缺失。");
            }
            // Recovered writes have lower priority. An interrupted macro must not clear the template.
            var deltas = changes.Select((x,i) => (x.Changes, Failed:audit.Errors.ContainsKey(i+1)))
                .OrderByDescending(x => x.Failed).Select(x => x.Changes).ToList();
            if (partial) deltas.Add(new WorkbookDelta());
            var merged = DirtySheetOverlay.Merge(deltas, token);
            if(n>1 && plan.OutputCount>0)
            {
                try{audit.Outputs.Replay(merged,plan.OutputCount,verification.Total,n,token,Log);}
                catch(InvalidDataException){preserveAttempts=true;Log($"[变距输出] 无法验证行距，保留副本 {folder}");throw;}
            }
            if (master.Access.Transient.Count > 0)
            {
                int excluded = master.Access.ExcludeInputs(merged);
                Log($"[临时输入保护] 识别 {master.Access.Transient.Count} 格，跳过 {excluded} 格变更，保留模板输入。{string.Join("、",master.Access.Transient)}");
            }
            foreach (string sheet in frozen) merged.Remove(sheet);
            if (merged.Count == 0)
                Log("未检测到可回写的单元格变化。请核对宏是否提前退出、弹窗选择及原有结果。");
            foreach (var (sheet, data) in merged) Log($"回写 {sheet}  ·  {data.Count} 个单元格");
            if (master.Solver != null)
            {
                var stats = SolverStatistics.Combine(changes.Select(x => x.Statistics));
                Log(stats.Summary());
                if (stats.Rounds > 0)
                {
                    audit.Timing = stats;
                    Log(stats.Timing());
                    Log(WorkerRecommendation.Observe(n, stats));
                }
                Log($"[精度汇总] 已记录 {audit.Scenes.Count} 次，降级保留 {audit.Scenes.Count(x => x.Degraded)} 次，Worker 报错 {audit.Errors.Count} 个。");
                if (!partial)
                {
                    double? relative = audit.Scenes.Where(s=>s.Residual>=0).Max(s=>s.RelativeResidual);
                    Log(stats.Verification(master.Settings.MaxChange) + (relative.HasValue ? $" | 最大相对残差 {relative:E3}" : ""));
                }
                else Log("[部分异常] 回收的场景可能不完整。请核对 Run Log。");
                if (stats.Calls == 0) Log("未取得完整的 Calculate 统计，请核对回写情况。");
                if (changes.Select(x => x.Statistics.TearCount).Distinct().Count() > 1)
                    Log($"各 Worker 循环锚点数量 [{string.Join(", ", changes.Select(x => x.Statistics.TearCount))}]，汇总取最大值。");
            }
            metrics.Times["母本与宏计算"]=stage.ElapsedMilliseconds;
            stage.Restart();
            Progress?.Invoke("正在写入结果副本", 93, null);
            string completed = Temp("result"+ext);
            File.Copy(input, completed);
            try { await writer.MergeAsync(completed, merged, token,macro.Thin?formulas:null,metrics,project.Iteration,formulas,audit); }
            catch (Exception ex) when (!token.IsCancellationRequested)
            {
                Log($"[合并重试] {ex}");
                await StopWorkersAsync();
                await EnsureWorkersAsync(1, token);
                File.Copy(input, completed, true);
                await _workers[0].MergeAsync(completed, merged, token,macro.Thin?formulas:null,metrics,project.Iteration,formulas,audit);
            }
            savedWorkbook = completed;
            Progress?.Invoke("正在关闭后台 Excel", 96, null);
            await StopWorkersAsync();
            token.ThrowIfCancellationRequested();
            Progress?.Invoke("校验并保存", 98, null);
            RestoreOriginalProject(input, completed, input);
            UnifiedResultWriter.RestoreCalculation(input, completed, metrics, audit);
            if (metrics.AuditLocation.Length > 0) Log($"[结果审计] {metrics.AuditLocation}");
            Log(metrics.OutputCalculation);
            Progress?.Invoke("正在发布结果", 99, null);
            string output = Publish(source, completed, token, partial);
            savedWorkbook = null;
            metrics.Times["合并与保存"]=stage.ElapsedMilliseconds;
            LastWrittenSheetCount = merged.Count;
            Log($"已输出 {output}");
            return output;
        }
        catch (Exception) when (token.IsCancellationRequested)
        {
            token.ThrowIfCancellationRequested();
            throw;
        }
        finally
        {
            if(savedWorkbook!=null && !token.IsCancellationRequested && File.Exists(savedWorkbook))
            {
                preserveAttempts=true;
                Log($"[发布未完成] 已保留回写副本 {savedWorkbook}。请核对文件完整性与计算设置后再使用。");
            }
            await StopWorkersAsync();
            if (!preserveAttempts) foreach (string file in files)
            {
                TryCleanup(() => File.Delete(file));
                if (token.IsCancellationRequested)
                    TryCleanup(() => File.Delete(Path.Combine(folder, "~$" + Path.GetFileName(file))));
            }
            if (!preserveAttempts && Directory.Exists(folder))
            {
                foreach (string dir in files.Select(Path.GetDirectoryName).OfType<string>().Distinct()
                    .Where(d => Path.GetDirectoryName(d) == folder && Directory.Exists(d)))
                    TryCleanup(() => Directory.Delete(dir));
                TryCleanup(() => Directory.Delete(folder));
            }
        }
    }

    internal static bool TryReadProgress(string path, out long steps, out int last)
    {
        steps = last = 0;
        try
        {
            using var input = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            Span<byte> buffer = stackalloc byte[64];
            int size = input.Read(buffer);
            if (size == 0 || buffer[size - 1] != '\n') return false;
            var parts = System.Text.Encoding.ASCII.GetString(buffer[..size]).TrimEnd().Split(',');
            return parts.Length == 2 && long.TryParse(parts[0], out steps) && steps >= 0 &&
                int.TryParse(parts[1], out last) && last is >= 0 and <= FixedPointAccelerator.StepLimit;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { return false; }
    }

    private static void RestoreOriginalProject(string original, string copy, string template)
    {
        const string vba = "xl/vbaProject.bin";
        using var input = ZipFile.OpenRead(original);
        var project = input.GetEntry(vba) ?? throw new InvalidDataException("源 VBA 工程不存在。");
        using (var output = ZipFile.Open(copy, ZipArchiveMode.Update))
        {
            // 除了内存回滚，恢复二进制工程以保留原有隐藏属性、窗体和编译缓存。
            var destination = output.GetEntry(vba) ?? throw new InvalidDataException("结果 VBA 工程丢失。");
            using var source = project.Open();
            using var stream = destination.Open();
            stream.SetLength(0);
            source.CopyTo(stream);
        }
        using var saved = ZipFile.OpenRead(copy);
        using var expected = project.Open();
        using var actual = saved.GetEntry(vba)!.Open();
        if (!SHA256.HashData(expected).SequenceEqual(SHA256.HashData(actual)))
            throw new InvalidDataException("输出 VBA 工程与原文件不一致。");
        string[] prefixes = ["xl/activeX/", "xl/ctrlProps/", "xl/pivotTables/", "xl/pivotCache/", "xl/embeddings/", "xl/drawings/"];
        using var converted = original == template ? null : ZipFile.OpenRead(template);
        foreach (var part in (converted ?? input).Entries)
        {
            if (prefixes.Any(p => part.FullName.StartsWith(p, StringComparison.OrdinalIgnoreCase)) &&
                saved.GetEntry(part.FullName) == null)
                throw new InvalidDataException($"Excel 保存时丢失原有结构，已停止输出：{part.FullName}");
        }
    }

    private static string Publish(string source, string completed, CancellationToken token, bool partial)
    {
        string directory = Path.GetDirectoryName(source)!;
        string name = Path.GetFileNameWithoutExtension(source);
        string result = Path.Combine(directory, $"{name}_极速结果_{DateTime.Now:yyyyMMdd_HHmmss_fffffff}{(partial ? "_含部分异常" : "")}{Path.GetExtension(source)}");
        string staging = Path.Combine(directory, $".{Guid.NewGuid():N}.tmp");
        using var input = File.OpenRead(completed);
        var output = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        try
        {
            using (output) input.CopyTo(output);
            token.ThrowIfCancellationRequested();
            File.Move(staging, result, overwrite: false);
            return result;
        }
        catch
        {
            File.Delete(staging);
            throw;
        }
    }

    private void TryCleanup(Action action)
    {
        try { action(); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { Log(ExceptionDetails.Describe(ex)); }
    }

    private async Task StopWorkersAsync()
    {
        var workers = _workers.ToArray();
        if (workers.Length == 0) return;
        await ExcelWorker.ShutdownAsync(workers);
        _workers.Clear();
        Interlocked.Exchange(ref _ready, 0);
        CapacityChanged?.Invoke();
    }

    public async ValueTask DisposeAsync()
    {
        await _gate.WaitAsync().ConfigureAwait(false);
        try
        {
            if (_disposed) return;
            _disposed = true;
            try { await StopWorkersAsync().ConfigureAwait(false); }
            finally
            {
                _dialogs.Dispose();
                if (_ownsJob) _job.Dispose();
            }
        }
        finally { _gate.Release(); }
    }
}
