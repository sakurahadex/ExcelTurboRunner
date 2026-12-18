using System.Diagnostics;
using System.IO;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;

namespace ExcelTurboRunner.Core.Columnar;

// Created lazily, only for unsupported expressions. COM is confined to its own
// STA and a read-only copy. Never run a workbook macro or Application.Calculate.
internal sealed class MicroFallbackEvaluator(ColumnStore store,string path,CancellationToken token,Action<string> log) : IDisposable
{
    internal sealed class Required(string name):Exception(name);
    public int Blocks { get; private set; }
    public long Cells { get; private set; }
    public int Processes { get; private set; }
    private readonly HashSet<int> _synced=[];
    private StaComThread? _sta;
    private JobObjectManager? _job;
    private DialogInterceptor? _dialogs;
    private readonly ComScope _com=new(true);
    private dynamic? _app,_book,_sheets;
    private Process? _process;
    private bool _owned;
    private CancellationTokenRegistration _abort;

    private int _dialogsSeen;
    internal void Verify(IReadOnlyList<TruthSample> samples)
    {
        _sta=new();
        _sta.InvokeAsync(()=>
        {
            Start(true);
            if(!(bool)_book!.ReadOnly||!string.Equals((string)_book.FullName,Path.GetFullPath(path),StringComparison.OrdinalIgnoreCase)
                ||Volatile.Read(ref _dialogsSeen)!=0)
                throw new InvalidDataException("Excel 未按预期只读打开目标文件或出现弹窗，无法通过原生复核");
            log("[原生打开] 正常模式只读加载 · CorruptLoad=0 · 路径一致 · 弹窗 0");
            foreach(var sample in samples)
            {
                token.ThrowIfCancellationRequested();
                using var refs=new ComScope();
                dynamic ws=refs.Keep(_sheets!.Item[sample.Sheet]);
                dynamic range=refs.Keep(ws.Range[sample.Address]);
                if(!(bool)range.HasFormula)throw new InvalidDataException($"公式缺失 {sample.Sheet}!{sample.Address}");
                range.Calculate();
                object? value=range.Value2;
                var actual=value switch
                {
                    double n=>Scalar.Num(n),string s=>Scalar.Str(s),bool b=>Scalar.Bool(b),
                    int code=>Scalar.Error(ErrorText(code&65535)),null=>default,
                    _=>throw new InvalidDataException("未知抽样值类型")
                };
                sample.Check(actual,"原生 Excel 抽样",log);
            }
            if(Volatile.Read(ref _dialogsSeen)!=0)throw new InvalidDataException("原生抽样时发生弹窗，请检查运行记录");
            log("[原生 Excel 抽样] "+SamplingTruthVerifier.Describe(samples));
        },token).GetAwaiter().GetResult();
    }

    private void Start(bool audit=false)
    {
        _job=new();
        _dialogs=new(message=>{Interlocked.Increment(ref _dialogsSeen);log(message);});
        var started=DateTime.UtcNow;
        _app=_com.Keep(Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application",true)!)!);
        nint hwnd=(nint)(int)_app.Hwnd;
        _process=Process.GetProcessById(JobObjectManager.GetProcessIdFromWindow(hwnd));
        _=_process.SafeHandle;
        if(_process.StartTime.ToUniversalTime()<started.AddMilliseconds(-100) || (bool)_app.Visible || (bool)_app.UserControl)
            throw new InvalidOperationException("拒绝接管已有 Excel 实例");
        _owned=true;
        if(_job.AssignWindow(hwnd)!=_process.Id)throw new InvalidOperationException("后台实例身份变化");
        Processes++;
        _abort=token.Register(()=>_job.Dispose());
        _dialogs.AddProcess(_process.Id);
        _app.AutomationSecurity=3;
        _app.DisplayAlerts=false;
        _app.EnableEvents=false;
        _app.ScreenUpdating=false;
        dynamic books=_com.Keep(_app.Workbooks);
        dynamic blank=_com.Keep(books.Add(-4167));
        _app.Calculation=-4135;
        _app.DisplayAlerts=audit;
        _book=_com.Keep(books.Open(path,CorruptLoad:0,UpdateLinks:0,ReadOnly:true,AddToMru:false,IgnoreReadOnlyRecommended:true));
        _app.DisplayAlerts=false;
        blank.Close(false);
        _sheets=_com.Keep(_book.Worksheets);
        log($"[{(audit?"原生抽样":"列块微兜底")}] 独立 Excel PID {_process.Id}，只重算指定区域");
    }

    public void Fill(int id,string op,IReadOnlyList<int> inputs)
    {
        _sta??=new();
        _sta.InvokeAsync(()=>
        {
            if(_book==null)Start();
            // Keep the temporary Excel image in sync with completed input blocks.
            // Each completed block is transferred at most once. No source writes.
            foreach(int i in inputs)
            {
                token.ThrowIfCancellationRequested();
                if(i==id || _synced.Contains(i))continue;
                var b=store.Blocks[i];
                var d=store.Columns[new(b.SheetId,b.ColIndex)];
                if(d.Tags.AsSpan(b.StartRow-1,b.Length).IndexOfAny((byte)CellTag.Pending,(byte)CellTag.Visiting)>=0)
                    throw new InvalidDataException("微兜底的前置区域尚未完成计算，无法使用原缓存");
                if(b.Length>0)
                {
                    using var refs=new ComScope();
                    dynamic input=BlockRange(refs,b);
                    var values=new object[b.Length,1];
                    for(int j=0;j<b.Length;j++)
                    {
                        if((j&255)==0)token.ThrowIfCancellationRequested();
                        int p=b.StartRow-1+j;
                        values[j,0]=(CellTag)d.Tags[p] switch
                        {
                            CellTag.Bool=>d.Numbers[p]!=0,
                            CellTag.String=>"'"+store.Strings[d.StringOrErrorIds[p]],
                            CellTag.Error=>new System.Runtime.InteropServices.ErrorWrapper(unchecked((int)0x800A0000)|ErrorCode(store.Strings[d.StringOrErrorIds[p]])),
                            _=>d.Numbers[p]
                        };
                    }
                    input.Value2=values;
                }
                _synced.Add(i);
            }
            using var scope=new ComScope();
            var block=store.Blocks[id];
            dynamic target=BlockRange(scope,block);
            target.Calculate();
            object? raw=target.Value2;
            var data=store.Columns[new(block.SheetId,block.ColIndex)];
            for(int j=0;j<block.Length;j++)
            {
                if((j&255)==0)token.ThrowIfCancellationRequested();
                var v=raw is object[,] m?m[j+m.GetLowerBound(0),m.GetLowerBound(1)]:raw;
                int row=block.StartRow+j;
                Scalar result=v switch
                {
                    double n=>Scalar.Num(n),string s=>Scalar.Str(s),bool b=>Scalar.Bool(b),null=>Scalar.Num(0),
                    int code=>Scalar.Error(ErrorText(code&65535)),_=>throw new InvalidDataException("未知 Excel 值类型")
                };
                data.Write(row,row,result.Tag,result.Number,result.Text==null?0:store.Strings.Intern(result.Text));
            }
            _synced.Add(id);
            Blocks++;Cells+=block.Length;
            log($"[列块微兜底] {op} · 工作表 {block.SheetId+1} 列 {block.ColIndex} 行 {block.StartRow}–{block.EndRow}");
        },token).GetAwaiter().GetResult();
    }
    private object BlockRange(ComScope refs,FormulaBlock b)
    {
        var col=VectorizedExecutor.Letters(b.ColIndex);
        string name=store.SheetIds.First(p=>p.Value==b.SheetId).Key;
        dynamic ws=refs.Keep(_sheets!.Item[name]);
        return refs.Keep(ws.Range[$"{col}{b.StartRow}:{col}{b.EndRow}"]);
    }
    private static readonly Dictionary<int,string> Errors=new()
    {
        [2000]="#NULL!",[2007]="#DIV/0!",[2015]="#VALUE!",[2023]="#REF!",[2029]="#NAME?",[2036]="#NUM!",[2042]="#N/A",
        [2043]="#GETTING_DATA",[2045]="#SPILL!",[2050]="#CALC!"
    };
    private static int ErrorCode(string error)=>Errors.First(p=>p.Value==error).Key;
    private static string ErrorText(int code)=>Errors.TryGetValue(code,out var s)?s:throw new InvalidDataException($"未知 Excel 错误 {code}");
    internal static bool AwaitShutdown(Task close, int timeout, Action terminate)
    {
        if (Task.WhenAny(close, Task.Delay(timeout)).GetAwaiter().GetResult() != close)
        {
            terminate();
            return false;
        }
        close.GetAwaiter().GetResult();
        return true;
    }

    public void Dispose()
    {
        if (_sta is not { } sta) return;
        _sta = null;
        var clock = Stopwatch.StartNew();
        void Terminate()
        {
            if (!_owned || _process is not { HasExited:false } worker) return;
            try { worker.Kill(); }
            catch (InvalidOperationException) when (worker.HasExited) { return; }
            log($"[列式退出] PID {worker.Id} 关闭超时，已终止独立实例");
        }
        Task shutdown = sta.InvokeAsync(() =>
        {
            try
            {
                if (_owned && _process?.HasExited == false)
                {
                    try { _book?.Close(false); } finally { _app?.Quit(); }
                }
            }
            finally { _com.Dispose(); }
        });
        try
        {
            if (!AwaitShutdown(shutdown, 2000, Terminate))
                log("[列式退出] COM 关闭超时，延后释放 STA");
        }
        finally
        {
            _abort.Dispose();
            _dialogs?.Dispose();
            _job?.Dispose();
            if (_owned && _process is { } worker &&
                !worker.WaitForExit(Math.Max(0, 2000-(int)clock.ElapsedMilliseconds)))
            {
                Terminate();
                if (!worker.WaitForExit(1000)) log($"[列式退出] PID {worker.Id} 尚未确认退出");
            }
            void Release(Task task)
            {
                try
                {
                    if (task.Exception != null) Trace.TraceWarning(task.Exception.ToString());
                    sta.Dispose();
                }
                catch (Exception ex) { Trace.TraceError(ex.ToString()); }
                finally { _process?.Dispose(); }
            }
            if (shutdown.IsCompleted) Release(shutdown);
            else _ = shutdown.ContinueWith(Release,TaskScheduler.Default);
        }
    }
}
