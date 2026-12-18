using ExcelTurboRunner.Core.Contracts;
using ExcelTurboRunner.Core.Adapters;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Globalization;
using System.Windows.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using Microsoft.Win32;

namespace ExcelTurboRunner.UI;

// WPF selection keys must stay stable when the profiler updates Workload or Feedback.
public sealed class MacroItem(VbaSub sub, string source, string[]? directSources = null)
{
    public VbaSub Sub { get; } = sub;
    public string Source { get; } = source;
    public bool HasWarning => Sub.MissingSheets.Count > 0;
    public string Warning => HasWarning ? $"[预警: 缺少表 {string.Join("、", Sub.MissingSheets)}]" : "";
    public int[] Repeats { get; } = new[] { source }.Concat(directSources ?? [])
        .SelectMany(VbaHotPatcher.CalculateRuns).ToArray();
    public bool HasLoop { get; init; } = sub.OuterLoops.Count != 0;
    public bool IsFormula { get; init; }
    internal MacroWorkload Workload { get; set; }
    internal int? Feedback { get; set; }
    public string Caption => IsFormula ? Sub.Name : $"{Sub.ModuleName}.{Sub.Name}";
}

public sealed record LogItem(string Time, string Type, string Message);

public sealed partial class MainViewModel : ObservableObject, IAsyncDisposable
{
    private readonly Dispatcher _ui = Dispatcher.CurrentDispatcher;
    private readonly JobObjectManager _job;
    private IWorkbookEngine? _engine;
    private Task _reader = Task.CompletedTask;
    private readonly CancellationTokenSource _lifetime = new();
    private CancellationTokenSource? _run;
    private readonly Stopwatch _clock = new();
    private DispatcherTimer? _timer;
    private IReadOnlyList<MacroItem> _all = [];
    private int _sessionVersion;
    private WorkbookVersion _version;
    private Task? _cleanup;
    private RunReport? _activeReport;
    private string _reportName = "";
    internal string? LastReport { get; private set; }

    private bool CanDownloadLog() => LastReport != null && !IsRunning;

    [RelayCommand(CanExecute = nameof(CanDownloadLog))]
    private void DownloadLog()
    {
        if (LastReport == null) return;
        var dialog = new SaveFileDialog
        {
            Title = LocalizationService.Get("Export"), FileName = _reportName,
            Filter = LocalizationService.Get("ReportFilter"), AddExtension = true, DefaultExt = ".md"
        };
        if (dialog.ShowDialog() != true) return;
        try
        {
            File.WriteAllText(dialog.FileName, LastReport, new System.Text.UTF8Encoding(true));
            Write($"已保存运行日志 {dialog.FileName}", "完成");
        }
        catch (Exception ex) { Write($"日志保存失败 {ExceptionDetails.Describe(ex)}", "错误"); }
    }

    private readonly Func<SystemCapacity> _readCapacity;

    public MainViewModel(JobObjectManager job) : this(job, SystemCapacity.Read) { }

    internal MainViewModel(JobObjectManager job, Func<SystemCapacity> readCapacity)
    {
        _readCapacity = readCapacity;
        _capacity = readCapacity();
        _job = job;
        Write("工作台已就绪。请选择本地工作簿，仅运行可信来源的宏。", "系统");
    }

    private IWorkbookEngine CreateEngine(int version)
    {
        IWorkbookEngine? pool = null;
        void Dispatch(Action update) => Post(() =>
        {
            if (version == _sessionVersion && ReferenceEquals(_engine, pool)) update();
        });
        pool = WorkbookEngines.Create(SelectedEngine,_job);
        pool.Log += message => Dispatch(() =>
        {
            string category = message.Contains("WM_") ? "弹窗" :
                message.Contains("[异常静默早退]") || message.Contains("[分片对账失败]") || message.Contains("存在漏算分片") ||
                message.Contains("[毒丸场景跳过]") || message.Contains("[Worker 报错]") || message.Contains("[寻环失败]") || message.Contains("[外推未达标]") ? "错误" :
                message.Contains("[发散/无有限解]") ? "错误" :
                message.Contains("[精度降级保留]") || message.Contains("[部分异常]") ? "预警" :
                message.StartsWith("[核武器收敛验真]") ? (message.Contains("未通过") ? "预警" : "验真") : "引擎";
            Write(message, category);
        });
        pool.CapacityChanged += () => Dispatch(() => OnPropertyChanged(nameof(PoolStatus)));
        pool.Progress += update => Dispatch(() =>
        {
            if (!IsRunning || IsStopping) return;
            Phase = update.Phase;
            Indeterminate=update.Percent<0;
            Progress=Indeterminate?0:update.Percent;
            if (update.Speedup.HasValue) Speedup = $"{update.Speedup.Value:F2}×";
        });
        return pool;
    }

    public string FoldSummary => ActiveMacro == null ? "选择宏后显示检测结果" : ActiveMacro.IsFormula ? "全表重算不执行源工作簿宏" :
        ActiveMacro.Repeats.Length == 0 ? "未检测到相邻重复调用" :
        $"{ActiveMacro.Repeats.Length} 处连续调用 · " + string.Join("、", ActiveMacro.Repeats.Select(x => $"{x} 次")) +
        $" → 每处 1 次";
    public string HealthSummary => _all.Count == 0 ? "宏体检" :
        $"{_all.Count(m => m.Sub.ButtonBound)} 个按钮绑定    {_all.Count(m => m.HasWarning)} 个预警";
    public bool IsOne => Cores == 1;
    public bool IsTwo => Cores == 2;
    public bool IsFour => Cores == 4;
    public bool IsEight => Cores == 8;
    private bool SerialLocked=>ActiveMacro is { IsFormula:false } m &&
        (!m.Workload.CanShard || (EnableEvents && m.Workload.RequiresEventsOff));
    public bool CanSelectCores=>Editable&&!SerialLocked;
    private bool CanChoose(string? value) => CanSelectCores && int.TryParse(value, out int n) && n >= 1 && n <= MaxCores;
    [RelayCommand(CanExecute = nameof(CanChoose))]
    private void Choose(string value) => Cores = int.Parse(value, CultureInfo.InvariantCulture);

    public int MaxCores => Environment.ProcessorCount;
    private SystemCapacity _capacity;
    private WorkbookWorkload? _profile;
    private WorkerAdvice _advice = new(WorkerRecommendation.Default, int.MaxValue, "载入后按公式负载、可用内存与宏结构推荐");
    private int? _manualCores;
    private WorkerSelection Selection => SerialLocked?new(1,1):_advice.Select(_manualCores);
    public int RecommendedCores => Selection.RecommendedWorkers;
    public int Cores
    {
        get => Selection.RequestedWorkers;
        set
        {
            if (!CanSelectCores || value < 1 || value > MaxCores || _manualCores == value) return;
            _manualCores = value;
            NotifySelection();
        }
    }
    public string RecommendationLabel => SerialLocked?"串行锁定 1 核":!_manualCores.HasValue ? $"推荐 {RecommendedCores} 核" :
        Cores == RecommendedCores ? $"手动指定 {Cores} 核 · 符合建议" : $"手动指定 {Cores} 核 · 建议 {RecommendedCores} 核";
    private string AvailableMemory => _capacity.AvailablePhysicalMB < 0 ? "未知" : $"{_capacity.AvailablePhysicalMB:N0} MB";
    private bool TightMemory => SelectedEngine!=EngineKind.Columnar && _capacity.AvailablePhysicalMB >= 0 && Cores > _advice.MemoryLimit;
    public string RecommendationReason
    {
        get
        {
            if (SerialLocked)
            {
                string reason = ActiveMacro!.Workload.Blocker ?? $"第 {ActiveMacro.Workload.OutputLine} 行多区域输出分片需关闭工作表事件";
                return "不可分片 · " + reason;
            }
            if (!_manualCores.HasValue) return _advice.Reason;
            if (ActiveMacro is { IsFormula: false } item && Cores > 1)
            {
                if (item.Workload.Steps is > 0 and var steps && steps < Cores)
                    return $"仅 {steps} 步，将按 {steps} 核执行";
            }
            string hint = TightMemory ? "内存估算偏紧，" : "";
            return ActiveMacro?.IsFormula == true ? $"{hint}直算并发设为 {Cores} 核" : $"{hint}将按指定的 {Cores} 核执行";
        }
    }
    public string WorkerHint => $"物理核心 {_capacity.Physical} · 逻辑线程 {_capacity.Logical} · 可用物理内存 {AvailableMemory}" +
        (_profile is { } p ? $"\n解压数据 {p.UncompressedXmlMB:N1} MB" +
        (SelectedEngine==EngineKind.Columnar ? " · 线程共享列数据与哈希索引" : $" · 单进程预计 {p.EstExcelMB:N1} MB" +
        (_capacity.AvailablePhysicalMB >= 0 ? $" · 内存预算约容纳 {_advice.MemoryLimit} 个进程" : "")) +
        (p.TotalFormulaCount >= 0 ? $"\n公式 {p.TotalFormulaCount:N0} · 区间/查找 {p.RangeAndLookupFormulaCount:N0} · 易失/重函数 {p.VolatileOrHeavyFuncCount:N0}" : "") : "") +
        $"\n{_advice.Reason}。内存估算仅供参考。\n{RecommendationLabel}" +
        (_manualCores.HasValue || SerialLocked ? $" · {RecommendationReason}" : "");

    private void UpdateRecommendation()
    {
        if (_profile == null || ActiveMacro == null || IsRunning) return;
        _advice = SelectedEngine==EngineKind.Columnar ? WorkbookEngines.RecommendColumnar(_profile,_capacity) :
            WorkerRecommendation.Evaluate(_profile, _capacity, ActiveMacro.IsFormula ? null : ActiveMacro.Workload,
            Accelerate && Iteration, EnableEvents, Thin, ActiveMacro.Feedback);
        NotifySelection();
    }

    private void NotifySelection()
    {
        OnPropertyChanged(nameof(CanSelectCores));
        ChooseCommand.NotifyCanExecuteChanged();
        OnPropertyChanged(nameof(Cores));
        OnPropertyChanged(nameof(IsOne));
        OnPropertyChanged(nameof(IsTwo));
        OnPropertyChanged(nameof(IsFour));
        OnPropertyChanged(nameof(IsEight));
        OnPropertyChanged(nameof(RunText));
        OnPropertyChanged(nameof(RecommendedCores));
        OnPropertyChanged(nameof(RecommendationLabel));
        OnPropertyChanged(nameof(RecommendationReason));
        OnPropertyChanged(nameof(WorkerHint));
    }
    public ObservableCollection<LogItem> Logs { get; } = [];
    public string PoolStatus => WorkerCount == 0
        ? "待命 · 0 个后台进程" : $"运行中 · {WorkerCount} 个后台进程";
    internal int WorkerCount => _engine?.ReadyCount ?? 0;
    public bool Editable => !IsRunning && !_lifetime.IsCancellationRequested;
    public bool HasResult => !string.IsNullOrEmpty(Output);
    public bool HasFile => FilePath.Length != 0;
    public string FileName => HasFile ? Path.GetFileName(FilePath) : "拖入 Excel 工作簿";
    public string FileDetail => HasFile ? FilePath : "支持 .xlsm / .xlsb / .xlsx 文件，原文件只读";
    public string RunText => IsRunning ? "正在运行" : ActiveMacro?.IsFormula==true ? "全表重算" : Cores > 1 ? "并行运行" : "运行宏";
    public string EmptyMessage => IsLoading ? "正在解析 VBA…" : Phase == "解析失败" ? "读取失败，请查看运行控制台" :
        !HasFile ? "加载工作簿后显示可运行宏" :
        _all.Count == 0 ? "未找到公开无参宏" : "没有匹配的宏";

    [ObservableProperty, NotifyPropertyChangedFor(nameof(FileName), nameof(FileDetail), nameof(HasFile), nameof(EmptyMessage))]
    [NotifyCanExecuteChangedFor(nameof(ReloadCommand), nameof(ReleaseFileCommand))]
    private string _filePath = "";
    [ObservableProperty] private string _search = "";
    [ObservableProperty, NotifyPropertyChangedFor(nameof(EmptyMessage))]
    private IReadOnlyList<MacroItem> _macros = [];
    private MacroItem? _activeMacro;
    public MacroItem? ActiveMacro
    {
        get => _activeMacro;
        set
        {
            if (IsRunning || ReferenceEquals(value, _activeMacro) ||
                (value != null && !Macros.Contains(value))) return;
            bool enteringMacro = _activeMacro == null || _activeMacro.IsFormula;
            _activeMacro = value;
            try
            {
                if (value is { IsFormula:false } && !MixedPreset && (PurePreset || enteringMacro && _preset == null))
                    ConfigurePreset("macro");
                OnPropertyChanged(nameof(ActiveMacro));
                OnPropertyChanged(nameof(PreviewTitle));
                OnPropertyChanged(nameof(Preview));
                OnPropertyChanged(nameof(FoldSummary));
                OnPropertyChanged(nameof(RunText));
                RunCommand.NotifyCanExecuteChanged();
            }
            catch (Exception ex)
            {
                Write($"切换宏失败。{ExceptionDetails.Describe(ex)}", "错误");
                throw;
            }
        }
    }
    [ObservableProperty, NotifyPropertyChangedFor(nameof(EmptyMessage)), NotifyCanExecuteChangedFor(nameof(RunCommand))]
    private bool _isLoading;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(Editable), nameof(RunText),nameof(CanSelectCores)),
     NotifyCanExecuteChangedFor(nameof(RunCommand), nameof(BrowseCommand), nameof(StopCommand), nameof(DownloadLogCommand), nameof(OpenResultCommand))]
    [NotifyCanExecuteChangedFor(nameof(ReloadCommand), nameof(ReleaseFileCommand))]
    private bool _isRunning;
    [ObservableProperty, NotifyCanExecuteChangedFor(nameof(StopCommand))]
    private bool _isStopping;
    [ObservableProperty] private bool _slim = true;
    [ObservableProperty] private bool _lockRedraw = true;
    [ObservableProperty] private bool _iteration;
    private const string DefaultMaxIterations = "100";
    private const string DefaultMaxChange = "1E-10";
    [ObservableProperty] private string _maxIterations = DefaultMaxIterations;
    [ObservableProperty] private string _maxChange = DefaultMaxChange;
    [ObservableProperty] private bool _accelerate = true;
    [ObservableProperty] private bool _foldCalculate = true;
    [ObservableProperty] private bool _autoConfirm;
    [ObservableProperty] private bool _enableEvents;
    [ObservableProperty] private bool _nativeAudit;
    [ObservableProperty,NotifyPropertyChangedFor(nameof(PercentText))] private bool _indeterminate;
    [ObservableProperty,NotifyPropertyChangedFor(nameof(PercentText))] private double _progress;
    public string PercentText=>Indeterminate?"":$"{Progress:F0}%";
    [ObservableProperty] private string _phase = "等待运行";
    [ObservableProperty] private string _elapsed = "00:00.0";
    [ObservableProperty] private string _speedup = "—";
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasResult)), NotifyCanExecuteChangedFor(nameof(OpenFolderCommand), nameof(OpenResultCommand))]
    private string _output = "";

    [ObservableProperty] private bool _optimize;
    [ObservableProperty] private bool _thin;
    private string _inspection="";
    private CancellationTokenSource? _scan;
    public string PreviewTitle => ActiveMacro?.IsFormula==true ? "公式体检" : "源码预览";
    public string Preview => ActiveMacro?.IsFormula==true ? _inspection : ActiveMacro?.Source ?? "";
    private string? _preset;
    public bool MacroPreset => _preset=="macro";
    public bool PurePreset => _preset=="pure";
    public bool MixedPreset => _preset=="mixed";
    private void Highlight(string? value)
    {
        _preset=value;
        UpdateRecommendation();
        OnPropertyChanged(nameof(MacroPreset));
        OnPropertyChanged(nameof(PurePreset));
        OnPropertyChanged(nameof(MixedPreset));
    }
    protected override void OnPropertyChanged(System.ComponentModel.PropertyChangedEventArgs e)
    {
        base.OnPropertyChanged(e);
        if (e.PropertyName is nameof(ActiveMacro) or nameof(Iteration) or nameof(Accelerate) or nameof(EnableEvents) or nameof(Thin))
            UpdateRecommendation();
        if(_preset!=null && e.PropertyName is nameof(Iteration) or nameof(Accelerate) or nameof(FoldCalculate) or
           nameof(Thin) or nameof(Optimize) or nameof(Slim) or nameof(LockRedraw) or nameof(EnableEvents))
            Highlight(null);
    }
    [RelayCommand]
    private void Preset(string name)
    {
        if(name=="pure" || name=="macro" && ActiveMacro?.IsFormula==true)
        {
            Search="";
            ActiveMacro=name=="pure"?_all.FirstOrDefault():_all.FirstOrDefault(m=>!m.IsFormula)??_all.FirstOrDefault();
        }
        ConfigurePreset(name);
        if (SelectedEngine==EngineKind.Columnar)
        {
            var prior=_scan;
            prior?.Cancel();
            _scan=CancellationTokenSource.CreateLinkedTokenSource(_lifetime.Token);
            _reader=ScanAsync(FilePath,_sessionVersion,_scan.Token,null,[],_reader,prior);
        }
    }
    private EngineKind SelectedEngine=>WorkbookEngines.Select(FilePath,PurePreset && ActiveMacro?.IsFormula==true);
    private void ConfigurePreset(string name)
    {
        Iteration=Accelerate=FoldCalculate=name!="pure";
        Optimize=name!="macro";
        Thin=false;
        Highlight(name);
    }
    private async Task ScanAsync(string path,int id,CancellationToken token,VbaProject? project,List<MacroItem> items,
        Task? previous=null,CancellationTokenSource? prior=null)
    {
        bool done=false;
        var kind=SelectedEngine;
        try
        {
            if(previous!=null)await FinishReadingAsync(previous,prior);
            token.ThrowIfCancellationRequested();
            await using var engine=WorkbookEngines.Create(kind,_job);
            engine.Progress+=p=>Post(()=>
            {
                if(done || id!=_sessionVersion || token.IsCancellationRequested)return;
                if(p.Profile!=null){_profile=p.Profile;UpdateRecommendation();}
                if(p.Phase.Length==0)return;
                _inspection=p.Phase;
                if(ActiveMacro?.IsFormula==true)OnPropertyChanged(nameof(Preview));
            });
            var request=new InspectRequest(path,project,items.Select(m=>(m.Sub,m.Workload)).ToArray());
            var report=await engine.InspectAsync(request,token);
            done=true;
            if(id!=_sessionVersion || token.IsCancellationRequested)return;
            _inspection=report.Summary;
            if(report.Estimates!=null)
                for(int i=0;i<items.Count;i++)items[i].Workload=report.Estimates[i];
            if(report.Profile!=null && (project!=null||_all.Count==1))
            {
                _profile=report.Profile;
                UpdateRecommendation();
            }
        }
        catch(OperationCanceledException){return;}
        catch(Exception e)
        {
            if (id == _sessionVersion)
            {
                _inspection="离线体检未完成。"+ExceptionDetails.Describe(e);
                Write(_inspection, "错误");
                if (_profile is { TotalFormulaCount: < 0 }) Write("公式统计不可用，按解压大小和宏结构估算并发。","预警");
            }
        }
        if(id==_sessionVersion && ActiveMacro?.IsFormula==true)OnPropertyChanged(nameof(Preview));
    }

    private void Post(Action action)
    {
        if (!_ui.HasShutdownStarted && !_lifetime.IsCancellationRequested)
            _ui.BeginInvoke(() => { if (!_lifetime.IsCancellationRequested) action(); });
    }

    internal void Write(string message, string type = "信息")
    {
        if (Logs.Count >= 10000) Logs.RemoveAt(0);
        string timestamp = DateTime.Now.ToString("HH:mm:ss.fff");
        _activeReport?.Append($"{timestamp} [{type}] {message}");
        Logs.Add(new LogItem(timestamp, type, message));
    }

    [RelayCommand] private void ClearLog() => Logs.Clear();

    [RelayCommand(CanExecute = nameof(HasResult))]
    private void OpenFolder()
    {
        try
        {
            string directory = Path.GetDirectoryName(Output)!;
            if (!Directory.Exists(directory)) throw new DirectoryNotFoundException("结果目录不存在。");
            Process.Start(new ProcessStartInfo(directory) { UseShellExecute = true })?.Dispose();
        }
        catch (Exception ex) { Write(ExceptionDetails.Describe(ex), "错误"); }
    }

    private bool CanOpenResult() => HasResult && !IsRunning;

    [RelayCommand(CanExecute = nameof(CanOpenResult))]
    private void OpenResult()
    {
        if (!CanOpenResult()) return;
        try
        {
            if (!File.Exists(Output)) throw new FileNotFoundException("结果文件不存在，可能已移动或删除。");
            bool select = System.Windows.Input.Keyboard.Modifiers.HasFlag(System.Windows.Input.ModifierKeys.Shift);
            Process.Start(ResultStartInfo(Output, select))?.Dispose();
        }
        catch (Exception ex) { Write($"打开结果失败。{ExceptionDetails.Describe(ex)}", "错误"); }
    }

    internal static ProcessStartInfo ResultStartInfo(string file, bool select)
    {
        string path = Path.GetFullPath(file);
        if (select)
            return new ProcessStartInfo(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),
                "explorer.exe"), $"/select,\"{path}\"") { UseShellExecute = false };
        return ExcelActivationBatch.FindExecutable() is string exe
            ? new ProcessStartInfo(exe, $"/x \"{path}\"") { UseShellExecute = false }
            : new ProcessStartInfo(path) { UseShellExecute = true };
    }

    private bool CanManageFile() => Editable && HasFile;

    [RelayCommand(CanExecute = nameof(CanManageFile), AllowConcurrentExecutions = true)]
    private Task ReloadAsync() => CanManageFile() ? LoadAsync(FilePath) : Task.CompletedTask;

    [RelayCommand(CanExecute = nameof(CanManageFile))]
    private async Task ReleaseFileAsync()
    {
        if (!CanManageFile()) return;
        var pending = ResetWorkbookSession();
        int version = _sessionVersion;
        await pending;
        if (version == _sessionVersion) Write("已释放工作簿。", "系统");
    }

    // Invalidate posted callbacks synchronously. Do not dispose the cancellation
    // token's wait handle until the last shared file reader has unwound.
    private Task ResetWorkbookSession()
    {
        ++_sessionVersion;
        var scan = _scan;
        _scan = null;
        scan?.Cancel();
        _reader = FinishReadingAsync(_reader, scan);
        StopTimer();
        _clock.Reset();
        AutoConfirm = false;
        _manualCores = null;
        _profile = null;
        _advice = new(WorkerRecommendation.Default, int.MaxValue, "载入后按公式负载、可用内存与宏结构推荐");
        _version = default;
        _inspection = "";
        _all = [];
        ActiveMacro = null;
        Macros = [];
        Search = "";
        FilePath = "";
        IsLoading = false;
        Output = "";
        LastReport = null;
        _reportName = "";
        DownloadLogCommand.NotifyCanExecuteChanged();
        Highlight(null);
        OnPropertyChanged(nameof(HealthSummary));
        NotifySelection();
        Progress = 0;
        Speedup = "—";
        Elapsed = "00:00.0";
        Phase = "等待运行";
        return _reader;
    }

    private static async Task FinishReadingAsync(Task reader, CancellationTokenSource? source)
    {
        try { await reader.ConfigureAwait(false); }
        catch (OperationCanceledException) when (source?.IsCancellationRequested == true) { }
        catch (Exception ex) { Trace.TraceError(ex.ToString()); } // LoadAsync reports current-session failures.
        finally { source?.Dispose(); }
    }

    [RelayCommand(CanExecute = nameof(Editable), AllowConcurrentExecutions = true)]
    private async Task BrowseAsync()
    {
        var dialog = new OpenFileDialog { Title = LocalizationService.Get("ChooseFile"), Filter = LocalizationService.Get("WorkbookFilter") };
        if (dialog.ShowDialog() == true) await LoadAsync(dialog.FileName);
    }

    public static bool Accepts(string path) =>
        Path.GetExtension(path).ToLowerInvariant() is ".xlsm" or ".xlsb" or ".xlsx";

    public async Task LoadAsync(string path)
    {
        if (!Editable) return;
        if (!Accepts(path)) { Write("请拖入一个 .xlsm、.xlsb 或 .xlsx 工作簿。", "错误"); return; }
        var pending = ResetWorkbookSession();
        int id = _sessionVersion;
        _scan = CancellationTokenSource.CreateLinkedTokenSource(_lifetime.Token);
        var token = _scan.Token;
        IsLoading = true;
        Phase = "解析宏";
        try
        {
            string fullPath = Path.GetFullPath(path);
            FilePath = fullPath;
            _inspection="工作簿离线公式体检摘要\n\n正在扫描公式和跨表引用…";
            var timer = Stopwatch.StartNew();
            await pending;
            if (id != _sessionVersion || token.IsCancellationRequested) return;
            var read = Task.Run(() => Inspect(fullPath, token), token);
            _reader = read;
            var (items, version, project) = await read;
            if (id != _sessionVersion || !Editable) return;
            _version = version;
            Iteration = project.Iteration?.Enabled ?? false;
            MaxIterations = DefaultMaxIterations;
            MaxChange = DefaultMaxChange;
            EnableEvents = false;
            _all = [new MacroItem(new VbaSub("内置计算","⚡ [全表公式重算] (不运行宏)",1,1,false,false,[]),""){IsFormula=true},..items];
            OnPropertyChanged(nameof(HealthSummary));
            Filter();
            Preset(items.Count>0?"macro":Iteration?"mixed":"pure");
            _capacity = _readCapacity();
            _profile = new(project.UncompressedXmlMB,-1,project.Iteration?.Enabled == true,0,0);
            UpdateRecommendation();
            if (SelectedEngine!=EngineKind.Columnar)
                _reader = ScanAsync(fullPath,id,token,project,items);
            Phase = "等待运行";
            Write($"{FileName}  ·  {items.Count} 个可运行宏  ·  离线解析 {timer.Elapsed.TotalMilliseconds:F1} ms");
            Write(HealthSummary + "。预警仅检查源码中的固定工作表名。");
            Write("已读取磁盘上的保存版本。若在 Excel 中修改了工作簿，请保存后重新拖入。");
        }
        catch (Exception ex) when (id == _sessionVersion && Editable)
        {
            _all = [];
            ActiveMacro = null;
            Macros = [];
            OnPropertyChanged(nameof(HealthSummary));
            Phase = "解析失败";
            Write($"无法读取工作簿。{ExceptionDetails.Describe(ex)}", "错误");
        }
        catch (OperationCanceledException) when (token.IsCancellationRequested) { }
        catch (Exception ex) when (id != _sessionVersion || !Editable) { Trace.TraceError(ex.ToString()); }
        finally { if (id == _sessionVersion) IsLoading = false; }
    }

    private static (List<MacroItem>, WorkbookVersion, VbaProject) Inspect(string path, CancellationToken token)
    {
        var (project, version) = VbaProjectInspector.InspectSaved(path, token);
        var items = new List<MacroItem>();
        var sources = new Dictionary<VbaSub, string>();
        foreach (var module in project.Modules)
        {
            var lines = module.Source.ReplaceLineEndings("\n").Split('\n');
            foreach (var sub in module.Procedures)
                sources[sub] = string.Join("\n", lines, sub.StartLine - 1, sub.EndLine - sub.StartLine + 1);
        }
        foreach (var sub in project.RunnableMacros)
        {
            token.ThrowIfCancellationRequested();
            var children = VbaProjectInspector.DirectCalculations(project, sub)
                .Select(x => x.Procedure).Where(p => p != sub).Distinct().ToArray();
            items.Add(new MacroItem(sub, sources[sub], children.Select(p => sources[p]).ToArray())
                { Workload = MacroWorkload.Inspect(project,sub), HasLoop = sub.OuterLoops.Count != 0 || children.Any(p => p.OuterLoops.Count != 0) });
        }
        return (items.OrderBy(m => m.HasWarning)
            .ThenByDescending(m => m.HasLoop && m.Workload.CanShard)
            .ThenByDescending(m => m.Sub.ButtonBound).ToList(), version, project);
    }

    partial void OnSearchChanged(string value) => Filter();
    private void Filter()
    {
        var keep = ActiveMacro;
        Macros = _all.Where(m => m.IsFormula || m.Caption.Contains(Search.Trim(), StringComparison.OrdinalIgnoreCase)).ToArray();
        ActiveMacro = keep != null && Macros.Contains(keep) ? keep : Macros.FirstOrDefault(m=>!m.IsFormula)??Macros.FirstOrDefault();
    }

    private bool CanRun() => Editable && ActiveMacro != null && !IsLoading;
    private bool CanStop() => IsRunning && !IsStopping && _run is { IsCancellationRequested: false };

    [RelayCommand(CanExecute = nameof(CanStop))]
    private void Stop()
    {
        if (!CanStop()) return;
        IsStopping = true;
        Phase = "正在中止";
        Write("已请求中止，正在清理本次计算副本。", "中止");
        _run!.Cancel();
    }

    private void UpdateElapsed() => Elapsed = $"{(int)_clock.Elapsed.TotalMinutes:00}:{_clock.Elapsed.Seconds:00}.{_clock.Elapsed.Milliseconds / 100}";

    [RelayCommand(CanExecute = nameof(CanRun))]
    private async Task RunAsync()
    {
        if (!CanRun()) return;
        var active = ActiveMacro!;
        var sub = active.Sub;
        int session = _sessionVersion;
        var started = DateTime.Now;
        _clock.Reset();
        try
        {
            if (File.GetLastWriteTimeUtc(FilePath) != _version.LastWriteUtc)
                throw new IOException("文件已发生变化，请重新加载后再运行。");
            if (!int.TryParse(MaxIterations, NumberStyles.Integer, CultureInfo.InvariantCulture, out int limit) ||
                limit is < 100 or > 10000)
                throw new ArgumentException("最大迭代次数请输入 100 至 10000 之间的整数。");
            if (!double.TryParse(MaxChange, NumberStyles.Float, CultureInfo.InvariantCulture, out double tolerance) ||
                !double.IsFinite(tolerance) || tolerance <= 0)
                throw new ArgumentException("收敛误差需为正数，例如 1E-10 或 0.000001。");
            var macro = new MacroTarget(sub.ModuleName, sub.Name, Accelerate && Iteration, Slim, LockRedraw, FoldCalculate,
                new IterationSettings(Iteration, limit, tolerance), EnableEvents && !active.IsFormula, active.IsFormula, Optimize, Thin, AutoConfirm && !active.IsFormula);
            _capacity = _readCapacity();
            UpdateRecommendation();
            var selection = Selection;
            _activeReport = new RunReport(FileName, active.Caption, started, selection.RequestedWorkers, tolerance, selection.RecommendedWorkers);
            Write($"[并发推荐] {RecommendationLabel} · {_advice.Reason} · 可用物理内存 {AvailableMemory}");
            if (TightMemory)
                Write($"[内存提示] 内存预算约容纳 {_advice.MemoryLimit} 个进程，内存压力可能增大。保留请求 {selection.RequestedWorkers} 核。", "预警");
            if (SelectedEngine==EngineKind.Columnar) Write($"模型 {FileName} · 列式直算 · 请求 {Cores} 条计算线程");
            else Write($"模型 {FileName} · 最大迭代次数 {limit} · 目标 {tolerance:G}");
            if (Optimize && !macro.FormulaOnly) Write("宏模式保留公式可重算，仅对后台副本执行安全的静态替换。");
            if (macro.FormulaOnly && EnableEvents) Write("全表重算期间保持源工作簿的事件关闭。");
            if (Accelerate && !Iteration) Write("未启用迭代，超线性外推不参与本次计算。");
            if (macro.Accelerate)
                Write($"超线性外推加速已开启。逐锚点混合容差 {tolerance:G} + {Core.Solver.FixedPointAccelerator.RelativeTolerance:G} × max(1, |x|)，未达标记录实际档位。");
            else if (!macro.FormulaOnly) Write("未启用外推求解，按当前 Excel 迭代参数计算。", "预警");
            if (active.HasWarning) Write(active.Warning, "预警");
            if (FoldCalculate && active.Repeats.Length > 0)
                Write($"{FoldSummary}。每个计算点预计减少 {active.Repeats.Sum(n => n - 1)} 次重复调用（各处均执行一次时）。");
            _run = CancellationTokenSource.CreateLinkedTokenSource(_lifetime.Token);
            IsRunning = true;
            Indeterminate=!active.IsFormula;
            Output = "";
            Phase = "准备计算副本";
            Progress = 0;
            Speedup = "—";
            _clock.Restart();
            _timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
            _timer.Tick += TimerTick;
            _timer.Start();
            Write($"{active.Caption}  ·  请求 {selection.RequestedWorkers} 核");
            var token = _run.Token;
            _engine = CreateEngine(session);
            var result = await _engine.ExecuteAsync(new(FilePath,selection.RequestedWorkers,macro,_version,NativeAudit:NativeAudit && SelectedEngine==EngineKind.Columnar),token);
            if (session != _sessionVersion) return;
            Output = result.Output;
            if (!macro.FormulaOnly)
                active.Feedback = WorkerRecommendation.Feedback(_engine.Audit.Workers,_engine.Audit.Timing);
            int written = result.WrittenSheets;
            Phase = result.Outcome.Errors > 0 ? "含部分异常 · 请核对日志" :
                result.Outcome.Divergent > 0 ? "完成 · 含发散点" :
                written == 0 ? "完成 · 无数据变化" : result.Outcome.Degraded > 0 ? "完成 · 含精度降级" : "运行完成";
            Progress = 100;
            if(result.Metrics is {NativeSamples:>0} metrics)Phase=$"完成 · 原生抽样通过 {metrics.NativeSamples}/{metrics.NativeSamples}";
            Write($"本次回写 {written} 张表，用时 {_clock.Elapsed.TotalSeconds:F2} s。", Phase == "运行完成" || result.Metrics?.NativeSamples>0 ? "完成" : "预警");
        }
        catch (OperationCanceledException) when (_run?.IsCancellationRequested == true)
        {
            Progress = 0;
            Speedup = "—";
            Phase = "已中止";
            Write($"运行已中止，用时 {_clock.Elapsed.TotalSeconds:F2} s。未生成结果文件。", "中止");
        }
        catch (Exception ex)
        {
            Progress = 0;
            Phase = !IsRunning ? "检查配置" : _engine?.Audit.IncompleteShards.IsEmpty == false ? "存在漏算分片，结果不完整" : "运行失败";
            if (_activeReport == null)
            {
                double.TryParse(MaxChange, NumberStyles.Float, CultureInfo.InvariantCulture, out var target);
                _activeReport = new RunReport(FileName, active.Caption, started, Cores, target, RecommendedCores);
                Output = "";
            }
            Write(ExceptionDetails.Describe(ex), "错误");
        }
        finally
        {
            StopTimer();
            _clock.Stop();
            try
            {
                if (_engine != null) await _engine.DisposeAsync();
            }
            catch (Exception ex) { Write($"清理后台进程失败。{ExceptionDetails.Describe(ex)}", "错误"); }
            finally
            {
                var audit = _engine?.Audit ?? new RunAudit();
                _engine = null;
                _run?.Dispose();
                _run = null;
                try
                {
                    if (_activeReport != null)
                    {
                        _reportName = _activeReport.DefaultName;
                        LastReport = _activeReport.Render(audit, DateTime.Now, Output, Phase)
                            .Replace("# ExcelTurboRunner 运行审计", "# ExcelTurboRunner v1.0.0 运行审计", StringComparison.Ordinal);
                    }
                    UpdateElapsed();
                }
                finally
                {
                    _activeReport = null;
                    IsStopping = false;
                    Indeterminate=false;
                    IsRunning = false;
                    OnPropertyChanged(nameof(PoolStatus));
                    UpdateRecommendation();
                }
            }
        }
    }

    private void TimerTick(object? sender, EventArgs e)
    {
        if (ReferenceEquals(sender, _timer)) UpdateElapsed();
    }

    private void StopTimer()
    {
        if (_timer == null) return;
        _timer.Stop();
        _timer.Tick -= TimerTick;
        _timer = null;
    }

    public ValueTask DisposeAsync()
    {
        if (_cleanup != null) return new ValueTask(_cleanup);
        ++_sessionVersion;
        StopTimer();
        _lifetime.Cancel();
        var pending = FinishReadingAsync(_reader, _scan);
        _scan = null;
        OnPropertyChanged(nameof(Editable));
        Phase = "正在关闭";
        _cleanup = _engine == null ? pending : Task.WhenAll(pending, _engine.DisposeAsync().AsTask());
        return new ValueTask(_cleanup);
    }
}
