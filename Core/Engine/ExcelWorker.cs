using ExcelTurboRunner.Core.FormulaTurbo;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

internal sealed record PreparedMaster(IReadOnlyDictionary<string, SheetValues> Baseline, IterationSettings Settings, string? Solver)
{
    internal bool ExplicitMute {get;init;}
    internal MacroSheetAccess Access { get; init; } = new();
    internal IReadOnlyDictionary<string,int> Mute { get; init; } = new Dictionary<string,int>();
}
internal sealed record WorkerResult(WorkbookDelta Changes, SolverStatistics Statistics);

/// <summary>一个隐藏 Excel 实例。所有 COM 引用仅在本实例的 STA 创建、使用和释放。</summary>
internal sealed partial class ExcelWorker : IAsyncDisposable
{
    private readonly StaComThread _sta = new();
    private readonly DialogInterceptor _dialogs;
    private readonly JobObjectManager _job;
    private readonly Action<string> _log;
    private object? _application;
    private readonly CancellationTokenSource _quitDeadline = new();
    private bool _originalMultiThreaded;
    private int _originalMode, _originalThreads;
    private bool _ownsInstance;
    private Process? _process;
    private bool _aborted;
    private const int Manual = -4135;

    public int ProcessId { get; private set; }

    internal bool TryGetCpu(out TimeSpan cpu)
    {
        cpu = default;
        try
        {
            if (!_ownsInstance || _process == null || _process.HasExited) return false;
            cpu = _process.TotalProcessorTime;
            return true;
        }
        catch (InvalidOperationException) { return false; }
        catch (System.ComponentModel.Win32Exception) { return _process is { HasExited: false }; }
    }

    internal void AbortFault()
    {
        if (!_ownsInstance || _process == null || _process.Id != ProcessId) return;
        try
        {
            if (!_process.HasExited) _process.Kill();
            _aborted = true;
        }
        catch (InvalidOperationException) { _aborted = true; }
        catch (System.ComponentModel.Win32Exception ex) { _log($"故障 PID {ProcessId} 清理失败 {ExceptionDetails.Describe(ex)}"); }
    }

    public ExcelWorker(JobObjectManager job, DialogInterceptor dialogs, Action<string> log)
    {
        _job = job;
        _dialogs = dialogs;
        _log = log;
    }

    public Task StartAsync(CancellationToken token, ExcelActivationBatch? batch = null) => _sta.InvokeAsync(() =>
    {
        if (_application != null) throw new InvalidOperationException("Worker already started.");
        var excelType = Type.GetTypeFromProgID("Excel.Application", throwOnError: true)!;
        var started = DateTime.UtcNow;
        _application = Activator.CreateInstance(excelType) ?? throw new InvalidOperationException("无法启动 Excel。");
        dynamic app = _application;
        nint window = (nint)(int)app.Hwnd;
        int pid = JobObjectManager.GetProcessIdFromWindow(window);
        var launched = batch?.Claim(pid);
        var process = _process = launched ?? Process.GetProcessById(pid);
        // 固定此实例的进程句柄，中止时绝不按进程名或重新按 PID 查找。
        _ = process.SafeHandle;
        if (launched == null && (process.StartTime.ToUniversalTime() < started.AddMilliseconds(-100) ||
            (bool)app.Visible || (bool)app.UserControl))
            throw new InvalidOperationException("Excel 返回已有实例，拒绝接管。");

        _ownsInstance = true;
        ProcessId = process.Id;
        if ((launched == null ? _job.AssignWindow(window) : JobObjectManager.GetProcessIdFromWindow(window)) != ProcessId)
            throw new InvalidOperationException("Excel 窗口已变更。");
        using var abort = InterruptOnCancel(token);
        _dialogs.AddProcess(ProcessId);
        using var com = new ComScope();
        dynamic calculation = com.Keep(app.MultiThreadedCalculation);
        _originalMultiThreaded = calculation.Enabled;
        _originalMode = (int)calculation.ThreadMode;
        _originalThreads = (int)calculation.ThreadCount;
        Configure(com);
        _log($"Excel PID {ProcessId} 已就绪");
    }, token);

    // Excel.Run 会阻塞 STA。仅当此 Worker 正在使用作业副本时才允许跨线程中止。
    private CancellationTokenRegistration InterruptOnCancel(CancellationToken token) =>
        token.Register(() =>
        {
            if (!_ownsInstance || _process == null || ProcessId != _process.Id) return;
            try
            {
                _process.Kill();
                _aborted = true;
            }
            catch (InvalidOperationException) { /* 进程已经退出 */ }
            catch (System.ComponentModel.Win32Exception ex) { _log($"中止 Worker {ProcessId} 失败。{ExceptionDetails.Describe(ex)}"); }
        });

    private void Configure(ComScope com, bool lockRedraw = true, int activeWorkers = 1)
    {
        dynamic app = _application!;
        app.Visible = false;
        app.ScreenUpdating = !lockRedraw;
        app.EnableEvents = false;
        app.DisplayAlerts = false;
        try { app.PrintCommunication = false; }
        catch (COMException ex) { _log($"PID {ProcessId} 无法暂停打印通信，继续运行。{ExceptionDetails.Describe(ex)}"); }
        dynamic calculation = com.Keep(app.MultiThreadedCalculation);
        calculation.Enabled = true;
        calculation.ThreadMode = activeWorkers == 1 ? 0 : 1;
        if (activeWorkers > 1) calculation.ThreadCount = Math.Max(1, Environment.ProcessorCount / activeWorkers);
    }

    private static void ApplyIteration(object application, IterationSettings settings, bool torn)
    {
        dynamic app = application;
        app.MaxIterations = settings.MaxIterations;
        app.MaxChange = settings.MaxChange;
        app.Iteration = !torn && settings.Enabled;
    }

    internal Task<PreparedMaster> PrepareAsync(string path, string destination, MacroTarget target,
        int workers, FormulaGraph? graph, CancellationToken token, VbaProject project, FormulaBook? formulas=null,FormulaStats? stats=null) => _sta.InvokeAsync(() =>
    {
        using var abort = InterruptOnCancel(token);
        using var com = new ComScope();
        dynamic app = _application!;
        Configure(com, true, workers);
        dynamic books = com.Keep(app.Workbooks);
        int security = app.AutomationSecurity;
        try
        {
            app.AutomationSecurity = 3;
            dynamic book = com.Keep(books.Open(path, UpdateLinks: 0, ReadOnly: false,
                IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false));
            try
            {
                var settings = target.Iteration ?? new IterationSettings((bool)app.Iteration, (int)app.MaxIterations, (double)app.MaxChange);
                ApplyIteration((object)app, settings, false);
                if(target.Optimize && formulas!=null)
                    NativeBlocks.Optimize((object)book,formulas,new MemoryCalculator(formulas),stats!,true,null,token);
                IReadOnlyList<TearCellInfo> tears = [];
                if (graph != null)
                {
                    app.Calculation = Manual;
                    foreach (var (name, enabled) in VbaHotPatcher.CalculationSwitches(project, target))
                    {
                        dynamic page = com.Keep(com.Keep(book.Worksheets).Item[name]);
                        page.EnableCalculation = enabled;
                        _log($"[母本预检] 按宏的重算前设置，{name}.EnableCalculation={enabled}");
                    }
                    var detector = new HybridCycleDetector(graph, _log);
                    tears = detector.DetectAndTearCycles((object)app, (object)book);
                    _log($"动态探针保留 {tears.Count} 个循环锚点，含动态引用的候选环 {graph.Cycles.Count(c => c.Any(n => n.HasDynamicReference))} 个。");
                    foreach (var cell in detector.AttemptedCells)
                    {
                        var cycle = graph.Cycles.FirstOrDefault(c => c.Any(n => n.Cell == cell.Cell));
                        string kind = graph.DynamicCells.Contains(cell.Cell) || cycle?.Any(n => n.HasDynamicReference) == true
                            ? "含 OFFSET / INDIRECT" : "未检出动态引用";
                        _log($"{(tears.Count > 0 ? "循环锚点" : "已还原")} {cell.Coordinate}  ·  {kind}  ·  {(cell.HasSmoothFlag ? "外层取整平滑  ·  " : "")}{cell.OriginalFormula}");
                    }
                    if (tears.Count > 0)
                        _log($"{(tears.Count == 1 ? "Aitken" : "Anderson")}  ·  混合容差 {settings.MaxChange:G} + {FixedPointAccelerator.RelativeTolerance:G} × max(1, |x|)，每点最多 {FixedPointAccelerator.StepLimit} 步，" +
                             $"连续 {FixedPointAccelerator.StagnationLimit} 步停滞转为最多 {FixedPointAccelerator.OrbitLimit} 步周期检测，未达标时保留最优结果并记录精度。");
                    if (tears.Count == 0) _log("[动态寻环] 母本无活动环，等待 VBA 首次填入场景参数后复查。");
                }
                token.ThrowIfCancellationRequested();
                book.SaveAs(destination, FileFormat: 50, AddToMru: false);
                var baseline = DirtySheetOverlay.Baseline((object)book, tears, token);
                var master = new PreparedMaster(baseline, settings, null);
                IReadOnlyList<string> deferred = [];
                if (formulas != null) try
                {
                    string active = com.Keep(book.ActiveSheet).Name;
                    var access = MacroSheetAccess.Analyze(project, target, formulas, active);
                    master = master with { Access = access };
                    if(access.ButtonHost!=null)_log($"[活动表绑定] 唯一按钮宿主 {access.ButtonHost}");
                    _log($"[读写分析] 读取 {string.Join("、",access.Reads)} · 写入 {string.Join("、",access.Writes)}");
                    var tiers = RequiredSheets.Split(formulas.Graph, access, tears);
                    if (tiers.SkipReason != null)
                    {
                        // Opaque formulas forbid inferring additional downstream sheets.
                        // Only mirror the macro's own explicit initial switches.
                        var confirmed=VbaHotPatcher.CalculationSwitches(project,target)
                            .Where(p=>!p.Value && formulas.Graph.InputsBySheet.ContainsKey(p.Key)
                                && !access.Accessed.Contains(p.Key)&&!tears.Any(t=>StringComparer.OrdinalIgnoreCase.Equals(t.Cell.Sheet,p.Key)))
                            .ToDictionary(p=>p.Key,p=>formulas.Graph.InputsBySheet[p.Key].FormulaCount,StringComparer.OrdinalIgnoreCase);
                        if(access.SkipReason==null && graph!=null && confirmed.Count>0)
                        {
                            master=master with {Mute=confirmed,ExplicitMute=true};
                            _log($"[副本静音] {tiers.SkipReason}，仅复用宏在首次计算前明确关闭的 {confirmed.Count} 张表，不额外裁剪。");
                        }
                        else _log($"[副本静音] 已跳过，{tiers.SkipReason}。");
                    }
                    else
                    {
                        deferred = tiers.Tier2;
                        master = master with { Mute = tiers.Tier0 };
                        _log($"[公式分层] Tier 0 静音 {tiers.Tier0.Count} 张 · Tier 1 核心 {tiers.Tier1.Count} 张 · Tier 2 延后 {deferred.Count} 张 {string.Join("、",deferred)}");
                    }
                }
                catch (System.Text.RegularExpressions.RegexMatchTimeoutException)
                {
                    _log("[副本静音] 宏引用分析超时，保留全表重算。");
                }
                if (graph == null) return master;
                // Use the same canonical seed for independent sweeps even when the caller selects one worker.
                bool independent = workers > 1 || BlindShardExecutor.Plan(project, target, 2).Workers > 1;
                return master with { Solver = FixedPointAccelerator.GenerateModule(tears, settings.MaxIterations, settings.MaxChange,
                    project.Iteration?.MaxIterations ?? formulas?.OriginalMaxIterations ?? 100,
                    project.Iteration?.MaxChange ?? formulas?.OriginalMaxChange, deferred, independent) };
            }
            finally { book.Close(SaveChanges: false); }
        }
        finally { app.AutomationSecurity = security; }
    }, token);

    internal Task<WorkerResult> RunAsync(string path, MacroTarget macro, ShardPlan plan, int index,
        PreparedMaster master, CancellationToken token, Action<bool> running, RunAudit audit, Action<WorkbookDelta> salvage, ShardAttempt? attempt = null) => _sta.InvokeAsync(() =>
    {
        using var abort = InterruptOnCancel(token);
        using var session = new ComScope(finalRelease: true);
        dynamic app = _application!;
        Configure(session, macro.LockRedraw, plan.Workers);
        dynamic books = session.Keep(app.Workbooks);
        bool patch = plan.Workers > 1 || plan.HasCalculate;
        // 启动、母本转换、快照和执行阶段不申请 VBA 工程访问。
        using var access = patch ? new VbomRegistryScope() : null;
        dynamic book = session.Keep(books.Open(path, UpdateLinks: 0, ReadOnly: false,
            IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false));
        try
        {
            if ((bool)book.ReadOnly) throw new IOException("临时工作簿以只读方式打开。");
            Configure(session, macro.LockRedraw, plan.Workers);
            ApplyIteration((object)app, master.Settings, master.Solver != null);
            if (master.Mute.Count > 0)
            {
                using var pages = new ComScope();
                dynamic sheets = pages.Keep(book.Worksheets);
                int muted = 0, count = 0;
                foreach (var (sheet, formulas) in master.Mute)
                {
                    token.ThrowIfCancellationRequested();
                    try
                    {
                        dynamic page = pages.Keep(sheets.Item[sheet]);
                        page.EnableCalculation = false;
                        if ((bool)page.EnableCalculation) continue;
                        muted++;
                        count += formulas;
                    }
                    catch (COMException e) { _log($"[副本静音] Worker {index+1} 无法静音 {sheet}，{ExceptionDetails.Describe(e)}"); }
                }
                if (index == 0 || muted != master.Mute.Count)
                    _log(master.ExplicitMute
                        ? $"[副本静音] 已静默 {muted} 张表（涉及 {count} 个公式，沿用宏设置） · Worker {index+1}"
                        : $"[副本静音] 已静默 {muted} 张无关表（免除 {count} 个陪跑公式） · Worker {index+1}");
            }
            if (patch)
            {
                using var edits = new ComScope();
                VbaHotPatcher.Apply((object)book, edits, macro, plan, index, master.Solver, attempt);
                access!.Dispose();
            }
            token.ThrowIfCancellationRequested();
            if((plan.Host??master.Access.ButtonHost) is string host)
            {
                if(master.Access.ButtonHost==null)_log($"[活动表绑定] 唯一按钮宿主 {host}");
                dynamic pages=session.Keep(book.Worksheets);
                session.Keep(pages.Item[host]).Activate();
            }
            string name = book.Name;
            string qualified = $"'{name.Replace("'", "''")}'!{macro.Module}.{macro.Procedure}";
            var bridge = new RuntimeProbeBridge(message => _log($"Worker {index + 1} {message}"))
            {
                Baseline = master.Baseline,
                Outputs=audit.Outputs,
                Commit = attempt == null ? null : attempt.Commit
            };
            bridge.Record = (local, scene, residual, cell, steps, period, native) =>
                audit.Capture(new SceneResult(index+1, local, scene > 0 ? scene : local, master.Settings.MaxChange,
                    residual, cell, steps, period, native, bridge.TakeDivergence(local),
                    bridge.Metrics(local).Relative, bridge.Metrics(local).Ratio), Path.ChangeExtension(path, ".events"), _log);
            if (plan.Workers > 1)
                app.Run($"'{name.Replace("'", "''")}'!ModTurboShard.InitShard", bridge);
            if (master.Solver != null)
                app.Run($"'{name.Replace("'", "''")}'!ModTurboSolver.TurboInit", bridge);
            _log($"PID {ProcessId}  运行 {macro.Module}.{macro.Procedure}  Worker {index + 1}/{plan.Workers}");
            object? result;
            try
            {
                app.EnableEvents = macro.EnableEvents;
                running(true);
                result = _dialogs.RunMacro(ProcessId, token, () => app.Run(qualified), macro.AutoConfirm);
            }
            catch (Exception error) when (bridge.Failure != null)
            {
                throw new InvalidOperationException(bridge.Failure, error);
            }
            finally { running(false); app.EnableEvents = false; }
            if (bridge.Failure != null) throw new InvalidOperationException(bridge.Failure);
            if (result != null && Marshal.IsComObject(result)) Marshal.ReleaseComObject(result);
            Configure(session, true, plan.Workers);
            token.ThrowIfCancellationRequested();
            SolverStatistics stats = default;
            if (master.Solver != null)
            {
                var report = (Array)app.Run($"'{name.Replace("'", "''")}'!ModTurboSolver.TurboReport");
                stats = SolverStatistics.Read(report);
                if (stats.Calls != audit.Scenes.Count(x => x.Worker == index+1))
                    throw new InvalidOperationException("求解统计与场景记录不一致。");
                if (stats.NoCycle != 0) _log($"Worker {index + 1} 有 {stats.NoCycle} 次重算未激活环，不计入外推求解收敛。");
            }
            if (attempt != null)
                attempt.Finish((Array)app.Run($"'{name.Replace("'", "''")}'!ModTurboShard.FinishShard"));
            var delta = DirtySheetOverlay.Diff((object)book, master.Baseline, token);
            salvage(delta);
            return new WorkerResult(delta, stats);
        }
        catch (Exception) when (!token.IsCancellationRequested)
        {
            // Capture unsaved macro writes before Excel discards this workbook.
            try { salvage(DirtySheetOverlay.Diff((object)book, master.Baseline, token)); }
            catch (Exception ex) { _log($"Worker {index+1} 内存回收失败 {ex}"); }
            throw;
        }
        finally
        {
            // The macro may have restored prompts or left its disposable copy dirty.
            try { app.DisplayAlerts = false; book.Saved = true; }
            finally { book.Close(SaveChanges: false); }
        }
    }, token);

    internal Task<WorkbookDelta> RecoverAsync(string path, PreparedMaster master, CancellationToken token) =>
        _sta.InvokeAsync(() =>
        {
            using var abort = InterruptOnCancel(token);
            using var com = new ComScope();
            dynamic app = _application!;
            Configure(com);
            dynamic books = com.Keep(app.Workbooks);
            int security = app.AutomationSecurity;
            try
            {
                app.AutomationSecurity = 3;
                dynamic book = com.Keep(books.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false));
                try { return DirtySheetOverlay.Diff((object)book, master.Baseline, token); }
                finally { book.Close(SaveChanges: false); }
            }
            finally { app.AutomationSecurity = security; }
        }, token);

    public Task ConvertBinaryCopyAsync(string path, string destination, CancellationToken token, int format = 52)
        => _sta.InvokeAsync(() =>
    {
        using var abort = InterruptOnCancel(token);
        using var com = new ComScope();
        dynamic app = _application!;
        Configure(com);
        dynamic books = com.Keep(app.Workbooks);
        int security = app.AutomationSecurity;
        dynamic blank=com.Keep(books.Add(-4167));
        app.Calculation=Manual;
        app.CalculateBeforeSave=false;
        try
        {
            app.AutomationSecurity = 3;
            dynamic book = com.Keep(books.Open(path, UpdateLinks: 0, ReadOnly: true,
                IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false));
            try
            {
                token.ThrowIfCancellationRequested();
                book.SaveAs(destination, FileFormat: format, AddToMru: false);
            }
            finally { book.Close(SaveChanges: false); }
        }
        finally { blank.Close(false); app.AutomationSecurity = security; }
    }, token);

    public Task MergeAsync(string path, WorkbookDelta merged, CancellationToken token, FormulaBook? thin=null, FormulaStats? stats=null,
        IterationSettings? original=null, FormulaBook? source=null, RunAudit? audit=null)
        => _sta.InvokeAsync(() =>
    {
        using var abort = InterruptOnCancel(token);
        // Release the writer's ranges, sheets and books on their STA before Quit.
        using var com = new ComScope(finalRelease: true);
        dynamic app = _application!;
        Configure(com);
        dynamic books = com.Keep(app.Workbooks);
        // 首个工作簿可设置 Excel 全局计算模式，先创建空簿锁住手动模式。
        dynamic blank = com.Keep(books.Add(-4167)); // xlWBATWorksheet
        int security = app.AutomationSecurity;
        int mode = app.Calculation;
        bool beforeSave = app.CalculateBeforeSave;
        try
        {
            app.Calculation = Manual;
            app.CalculateBeforeSave = false;
            app.AutomationSecurity = 3; // msoAutomationSecurityForceDisable：干净模板无需运行宏。
            dynamic book = com.Keep(books.Open(path, UpdateLinks: 0, ReadOnly: false,
                IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false));
            try
            {
                if ((bool)book.ReadOnly) throw new IOException("汇总模板以只读方式打开。");
                app.Calculation = Manual;
                app.CalculateBeforeSave = false;
                if (original != null) ApplyIteration((object)app, original, false);
                DirtySheetOverlay.Write((object)book, merged, token, com);
                if(thin!=null)
                {
                    app.CalculateFull();
                    NativeBlocks.Thin((object)book,thin,stats!,token);
                }
                else if (source != null && merged.Count > 0)
                {
                    // Never reactivate a source-disabled worksheet or recalculate an unverified cycle.
                    var ordered = RequiredSheets.Downstream(source.Graph, merged.Keys);
                    dynamic pages = com.Keep(book.Worksheets);
                    int refreshed = 0;
                    foreach (string name in ordered)
                    {
                        token.ThrowIfCancellationRequested();
                        dynamic page = com.Keep(pages.Item[name]);
                        if (!(bool)page.EnableCalculation)
                        {
                            _log($"[缓存刷新] {name} 已停算，停止刷新依赖链。");
                            break;
                        }
                        page.Calculate();
                        refreshed++;
                    }
                    if (stats != null) stats.RefreshedSheets = refreshed;
                    _log($"[缓存刷新] 已按依赖顺序刷新 {refreshed} 张无环工作表。");
                }
                if (audit != null && Path.GetExtension(path).Equals(".xlsb", StringComparison.OrdinalIgnoreCase))
                    ResultAudit.AddBinarySheet((object)book, audit, token);
                SaveManual((object)app,(object)book);
            }
            finally { book.Close(SaveChanges: false); }
        }
        finally
        {
            try
            {
                app.AutomationSecurity = security;
                app.CalculateBeforeSave = beforeSave;
                app.Calculation = mode;
            }
            finally { blank.Close(SaveChanges: false); }
        }
    }, token);

    private void CloseRemainingBooks(object application)
    {
        // Only called on the STA of a verified, privately owned Excel process.
        // Workbooks created by the macro can outlive its computation copy.
        dynamic app = application;
        using var scope = new ComScope(finalRelease: true);
        dynamic books = scope.Keep(app.Workbooks);
        for (int i = (int)books.Count; i > 0; --i)
        {
            try
            {
                using var item = new ComScope(finalRelease: true);
                dynamic book = item.Keep(books.Item[i]);
                try { book.Saved = true; }
                finally { book.Close(SaveChanges: false); }
            }
            catch (Exception ex) { _log($"[进程清理] PID {ProcessId} 关闭第 {i} 个工作簿失败。{ExceptionDetails.Describe(ex)}"); }
        }
    }

    private void QuitOnSta()
    {
        if (_application == null) return;
        try
        {
            if (!_ownsInstance || _aborted || _process!.HasExited) return;
            dynamic app = _application;
            // A partially disconnected COM server may reject an individual
            // property write. Still attempt every independent cleanup action.
            void Attempt(string operation, Action action)
            {
                try { action(); }
                catch (Exception ex) { _log($"[进程清理] PID {ProcessId} {operation}失败。{ExceptionDetails.Describe(ex)}"); }
            }
            try
            {
                Attempt("禁用弹窗", () => app.DisplayAlerts = false);
                Attempt("禁用事件", () => app.EnableEvents = false);
                Attempt("关闭副本", () => CloseRemainingBooks((object)app));
                Attempt("恢复交互", () => app.Interactive = true);
                using var com = new ComScope(finalRelease: true);
                dynamic calculation = com.Keep(app.MultiThreadedCalculation);
                calculation.ThreadMode = _originalMode;
                if (_originalMode == 1) calculation.ThreadCount = _originalThreads;
                calculation.Enabled = _originalMultiThreaded;
            }
            finally
            {
                // A blocked Quit must not prevent the timeout running on another thread.
                _quitDeadline.CancelAfter(TimeSpan.FromSeconds(2));
                app.Quit();
            }
        }
        catch (Exception ex) { _log($"PID {ProcessId} 退出时 COM 调用失败。{ExceptionDetails.Describe(ex)}"); }
        finally
        {
            if (ProcessId != 0) _dialogs.RemoveProcess(ProcessId);
            object application = _application;
            _application = null;
            if (_ownsInstance) Marshal.FinalReleaseComObject(application);
            else Marshal.ReleaseComObject(application);
        }
    }

    private void EnforceExit()
    {
        if (!_ownsInstance || _process == null || ProcessId != _process.Id) return;
        try
        {
            if (_process.HasExited) return;
            _log($"[进程清理] PID {ProcessId} 退出超时，正在终止该 Worker。");
            AbortFault();
        }
        catch (System.ComponentModel.Win32Exception ex) { _log($"PID {ProcessId} 退出检查失败。{ExceptionDetails.Describe(ex)}"); }
    }

    private async Task QuitAsync()
    {
        // Also bound the restoration calls that precede Quit.
        _quitDeadline.CancelAfter(TimeSpan.FromSeconds(2));
        try { await _sta.InvokeAsync(QuitOnSta).ConfigureAwait(false); }
        catch (Exception ex) { _log($"PID {ProcessId} 释放 COM 引用失败。{ExceptionDetails.Describe(ex)}"); }
        finally
        {
            // Excel can return from Quit immediately and spend another 2–4 s unloading
            // Office components. This single concurrent deadline includes GC and PID wait.
            _quitDeadline.CancelAfter(TimeSpan.FromSeconds(5));
        }
    }

    private async Task ConfirmExitAsync()
    {
        if (!_ownsInstance || _process == null || ProcessId != _process.Id) return;
        if (!_process.HasExited)
        {
            try { await _process.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(7)).ConfigureAwait(false); }
            catch (TimeoutException) when (_process.HasExited) { /* Exit notification was delayed during GC. */ }
        }
        if (!_process.HasExited) throw new InvalidOperationException($"后台 Excel PID {ProcessId} 尚未退出。");
    }

    internal static async Task ShutdownAsync(IReadOnlyList<ExcelWorker> workers)
    {
        if (workers.Count == 0) return;
        var clock = Stopwatch.StartNew();
        var timers = workers.Select(w => w._quitDeadline.Token.Register(w.EnforceExit)).ToArray();
        try
        {
            await Task.WhenAll(workers.Select(w => w.QuitAsync())).ConfigureAwait(false);
            long quit = clock.ElapsedMilliseconds;
            // Observe the whole batch now. A fast GC must not shorten the grace period.
            var exits = Task.WhenAll(workers.Select(w => w.ConfirmExitAsync()));
            var release = workers.Select(w => Task.Run(w._sta.Dispose)).Append(Task.Run(() =>
            {
                for (int i = 0; i < 2; i++)
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }));
            // Both groups must finish even if a dispatcher throws during
            // shutdown. A failure cannot unregister the other PID deadlines.
            long released = quit;
            async Task ReleaseAsync()
            {
                // The process deadline is enforced above. A large formula graph may
                // take longer to collect even after all Excel processes have exited.
                await Task.WhenAll(release).ConfigureAwait(false);
                released = clock.ElapsedMilliseconds;
            }
            await Task.WhenAll(exits, ReleaseAsync()).ConfigureAwait(false);
            workers[0]._log($"[进程清理] {workers.Count} 个后台 Worker 已并行退出，合计 {clock.Elapsed.TotalSeconds:F2} s（Quit {quit} ms，释放 {released-quit} ms，确认退出 {clock.ElapsedMilliseconds-released} ms）。");
        }
        finally
        {
            foreach (var registration in timers) registration.Dispose();
        }
        foreach (var worker in workers)
        {
            worker._quitDeadline.Dispose();
            worker._process?.Dispose();
        }
    }

    public ValueTask DisposeAsync() => new(ShutdownAsync([this]));
}

// Only the final output session owns its complete set of RCWs. Nested analysis
// scopes can share RCWs and must balance just the references they acquired.
internal sealed class ComScope(bool finalRelease = false) : IDisposable
{
    private readonly List<object> _references = [];
    public dynamic Keep(object value)
    {
        if (Marshal.IsComObject(value)) _references.Add(value);
        return value;
    }

    public void Dispose()
    {
        HashSet<object>? released = finalRelease ? new(ReferenceEqualityComparer.Instance) : null;
        for (int i = _references.Count - 1; i >= 0; i--)
        {
            object value = _references[i];
            if (released == null) Marshal.ReleaseComObject(value);
            else if (released.Add(value)) Marshal.FinalReleaseComObject(value);
        }
        _references.Clear();
    }
}
