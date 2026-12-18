using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Windows.Threading;

namespace ExcelTurboRunner.Core.Interop;

/// <summary>
/// 每个 Excel 实例独占一个 STA。创建、调用和释放 COM 对象都应在此线程的同步委托中完成。
/// </summary>
public sealed class StaComThread : IDisposable
{
    private readonly object _gate = new();
    private readonly Queue<Action<Exception?>> _queue = new();
    private readonly Thread _thread;
    private readonly Dispatcher _dispatcher;
    private readonly TaskCompletionSource<Dispatcher> _ready =
        new(TaskCreationOptions.RunContinuationsAsynchronously);
    private ExceptionDispatchInfo? _threadError;
    private bool _stopping;

    public StaComThread()
    {
        _thread = new Thread(ThreadMain)
        {
            Name = "ExcelTurboRunner COM STA",
            IsBackground = true
        };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
        _dispatcher = _ready.Task.GetAwaiter().GetResult();
    }

    /// <summary>排队执行同步操作。取消只影响尚未开始的操作。</summary>
    public Task InvokeAsync(Action action, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(action);
        return InvokeAsync(() =>
        {
            action();
            return 0;
        }, cancellationToken);
    }

    /// <summary>按提交顺序执行并返回结果。避免在此 STA 内同步等待自身队列。</summary>
    public Task<T> InvokeAsync<T>(Func<T> function, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(function);
        lock (_gate)
        {
            ObjectDisposedException.ThrowIf(_stopping, this);
            if (cancellationToken.IsCancellationRequested)
                return Task.FromCanceled<T>(cancellationToken);

            var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            var registration = cancellationToken.Register(() => completion.TrySetCanceled(cancellationToken));
            _queue.Enqueue(shutdownError =>
            {
                // 与可能已在执行的取消回调同步。开始调用后，不再允许取消其结果。
                registration.Dispose();
                if (completion.Task.IsCanceled)
                    return;
                if (shutdownError != null)
                {
                    completion.TrySetException(shutdownError);
                    return;
                }

                try { completion.SetResult(function()); }
                catch (OperationCanceledException ex) { completion.SetCanceled(ex.CancellationToken); }
                catch (Exception ex) { completion.SetException(ex); }
            });
            if (_queue.Count == 1)
                _dispatcher.BeginInvoke(RunNext);
            return completion.Task;
        }
    }

    private void RunNext()
    {
        // Excel 模态对话框和 COM 调用可能进入嵌套消息循环。执行期间保留队首，
        // 当前委托返回后才向 Dispatcher 投递下一项，防止重入同一个 Excel 实例。
        Action<Exception?> current;
        lock (_gate)
            current = _queue.Peek();

        current(null);

        lock (_gate)
        {
            _queue.Dequeue();
            if (_queue.Count != 0)
                _dispatcher.BeginInvoke(RunNext);
            else if (_stopping)
                _dispatcher.BeginInvokeShutdown(DispatcherPriority.Normal);
        }
    }

    /// <summary>停止接收新任务，等待已排队的工作完成。在 STA 自身调用时仅安排退出。</summary>
    public void Dispose()
    {
        lock (_gate)
        {
            if (!_stopping)
            {
                _stopping = true;
                if (_queue.Count == 0)
                    _dispatcher.BeginInvokeShutdown(DispatcherPriority.Normal);
            }
        }

        if (Thread.CurrentThread != _thread)
        {
            _thread.Join();
            _threadError?.Throw();
        }
    }

    private void ThreadMain()
    {
        try
        {
            Marshal.ThrowExceptionForHR(OleInitialize(0));
            try
            {
                RunMessageLoop();
            }
            finally
            {
                OleUninitialize();
            }
        }
        catch (Exception error)
        {
            // 普通委托异常由任务传给调用方，这里只处理线程基础设施错误。
            _threadError = ExceptionDispatchInfo.Capture(error);
            _ready.TrySetException(error);
        }
        finally
        {
            lock (_gate)
            {
                _stopping = true;
                // STA 消息泵意外退出时，不能让等待队列的调用方永久挂起。
                while (_queue.TryDequeue(out var pending))
                    pending(_threadError?.SourceException ?? new InvalidOperationException("STA 消息循环已退出。"));
            }
        }
    }

    private void RunMessageLoop()
    {
        var dispatcher = Dispatcher.CurrentDispatcher;
        nint filter = Marshal.GetComInterfaceForObject<OleMessageFilter, IOleMessageFilter>(
            new OleMessageFilter());
        nint previous;
        try
        {
            previous = ExchangeFilter(filter);
        }
        finally
        {
            // CoRegisterMessageFilter 成功时持有自己的引用。
            Marshal.Release(filter);
        }

        try
        {
            _ready.SetResult(dispatcher);
            Dispatcher.Run();
        }
        finally
        {
            try
            {
                nint removed = ExchangeFilter(previous);
                if (removed != 0)
                    Marshal.Release(removed);
            }
            finally
            {
                if (previous != 0)
                    Marshal.Release(previous);
            }
        }
    }

    private static nint ExchangeFilter(nint filter)
    {
        int hr = CoRegisterMessageFilter(filter, out nint previous);
        // 此 API 的 S_FALSE 也表示注册失败，ThrowExceptionForHR 会忽略它。
        if (hr != 0)
            throw new COMException($"CoRegisterMessageFilter failed (0x{hr:X8}).", hr);
        return previous;
    }

    [DllImport("ole32.dll", ExactSpelling = true)]
    private static extern int OleInitialize(nint reserved);

    [DllImport("ole32.dll", ExactSpelling = true)]
    private static extern void OleUninitialize();

    [DllImport("ole32.dll", ExactSpelling = true)]
    private static extern int CoRegisterMessageFilter(nint filter, out nint previous);

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    private sealed class OleMessageFilter : IOleMessageFilter
    {
        private const uint ServerCallIsHandled = 0;
        private const uint ServerCallRejected = 1;
        private const uint ServerCallRetryLater = 2;
        private const uint PendingMsgWaitDefProcess = 2;
        private const uint CancelCall = uint.MaxValue;
        private const uint RetryDelayMs = 150;
        private const uint RetryTimeoutMs = 30_000;

        public uint HandleInComingCall(uint callType, nint caller, uint elapsedMs, nint interfaceInfo)
            => ServerCallIsHandled;

        public uint RetryRejectedCall(nint callee, uint elapsedMs, uint rejectType)
        {
            // 只让 COM 重试这一条被拒绝的调用，避免重放整个宏或之前的写入。
            // OLE 将小于 100 的返回值视为立即重试。
            if (rejectType is ServerCallRejected or ServerCallRetryLater &&
                elapsedMs <= RetryTimeoutMs - RetryDelayMs)
                return RetryDelayMs;

            return CancelCall;
        }

        public uint MessagePending(nint callee, uint elapsedMs, uint pendingType)
            => PendingMsgWaitDefProcess;
    }
}

/// <summary>OLE IMessageFilter 的原生 vtable 顺序。三个返回值都是 DWORD。</summary>
[ComVisible(true)]
[Guid("00000016-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter
{
    [PreserveSig]
    uint HandleInComingCall(uint callType, nint caller, uint elapsedMs, nint interfaceInfo);

    [PreserveSig]
    uint RetryRejectedCall(nint callee, uint elapsedMs, uint rejectType);

    [PreserveSig]
    uint MessagePending(nint callee, uint elapsedMs, uint pendingType);
}
