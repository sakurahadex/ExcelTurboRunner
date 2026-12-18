using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace ExcelTurboRunner.Core.Interop;

/// <summary>
/// Watches only registered worker processes on this desktop. Log callbacks run on the
/// thread pool; UI subscribers should use Dispatcher.BeginInvoke.
/// </summary>
public sealed class DialogInterceptor : IDisposable
{
    private const uint Synchronize = 0x00100000, WaitTimeout = 258;
    private const uint WmGetText = 0x000D, WmClose = 0x0010, WmCommand = 0x0111;
    private const uint SmtoAbortIfHung = 0x0002, SmtoErrorOnExit = 0x0020;
    private const int IdOk = 1, IdCancel = 2, IdAbort = 3, IdRetry = 4, IdIgnore = 5, IdYes = 6, IdNo = 7;
    private readonly object _gate = new();
    private readonly Dictionary<int, SafeProcessHandle> _workers = new();
    private readonly Dictionary<int, (CancellationToken Token, bool Trusted)> _macroStarts = new();
    private readonly Action<string> _log;
    private readonly Thread _thread;
    private bool _disposed;

    public DialogInterceptor(Action<string> log)
    {
        ArgumentNullException.ThrowIfNull(log);
        _log = log;
        _thread = new Thread(Poll) { IsBackground = true, Name = "Excel dialog interceptor" };
        _thread.Start();
    }

    /// <summary>Register the PID obtained from the worker's own Excel.Application.Hwnd.</summary>
    public void AddProcess(int processId)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(processId);
        lock (_gate)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (_workers.TryGetValue(processId, out var existing))
            {
                if (IsRunning(existing))
                    return;
                RemoveProcess(processId);
            }

            // Retain the process object: PID reuse must never enroll a different application.
            var process = OpenProcess(Synchronize, false, processId);
            if (process.IsInvalid)
            {
                int error = Marshal.GetLastWin32Error();
                process.Dispose();
                throw new Win32Exception(error);
            }

            _workers.Add(processId, process);
            Monitor.Pulse(_gate);
        }
    }

    public void RemoveProcess(int processId)
    {
        lock (_gate)
        {
            _macroStarts.Remove(processId);
            if (_workers.Remove(processId, out var process))
                process.Dispose();
        }
    }

    // Auto-confirm simple questions only within the selected macro on a worker copy.
    internal object? RunMacro(int pid, CancellationToken token, Func<object?> run, bool trusted = false)
    {
        token.ThrowIfCancellationRequested();
        lock (_gate)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (!_workers.ContainsKey(pid)) throw new InvalidOperationException("未注册的 Excel Worker。");
            _macroStarts.Add(pid, (token, trusted));
        }
        try { return run(); }
        finally { lock (_gate) _macroStarts.Remove(pid); }
    }

    private static bool FilePrompt(string text) =>
        System.Text.RegularExpressions.Regex.IsMatch(text,
            @"保存|儲存|覆盖|覆蓋|取代|替换文件|已存在|另存|删除|刪除|格式化|抹除|清空文件|清空目录|移除文件|清除磁盘|擦除|永久移除|清空磁盘|清空文件夹|清空資料夾|删除目录|清空資料|外部链接|清空硬盘|清空磁碟|移至回收站|删除工作簿|上传|发送邮件|\b(delete|erase|format|wipe|remove|purge|destroy|truncate|rmdir|del|send|upload|empty folder)\b|\b(save|overwrite|replace|already exists|delete file)\b",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.NonBacktracking);

    internal static bool WaitForRender(string title, string? body, int retries) =>
        retries < 3 && (string.IsNullOrWhiteSpace(title) || string.IsNullOrWhiteSpace(body));

    // No affirmative response without a rendered prompt and explicit permission.
    // Unknown custom forms must not be submitted automatically.
    internal static int? YesNoAnswer(bool runningMacro, bool simpleQuestion, string title, string? body, bool trusted = false)
    {
        if (FilePrompt(title + " | " + body)) return IdNo;
        if (string.IsNullOrWhiteSpace(title) || string.IsNullOrWhiteSpace(body)) return runningMacro && simpleQuestion ? IdNo : null;
        return runningMacro && trusted && simpleQuestion ? IdYes : IdNo;
    }

    public void Dispose()
    {
        lock (_gate)
        {
            if (_disposed)
                return;
            _disposed = true;
            foreach (var process in _workers.Values)
                process.Dispose();
            _workers.Clear();
            _macroStarts.Clear();
            Monitor.Pulse(_gate);
        }
        _thread.Join();
    }

    private static bool IsRunning(SafeProcessHandle process) =>
        WaitForSingleObject(process, 0) == WaitTimeout;

    private void Poll()
    {
        var retryAfter = new Dictionary<nint, long>();
        var blankReads = new Dictionary<(nint,int),int>();
        var candidates = new List<(nint Window, int Pid, SafeProcessHandle Process)>();
        while (true)
        {
            lock (_gate)
            {
                if (!_disposed)
                    Monitor.Wait(_gate, _workers.Count == 0 ? Timeout.Infinite : 100);
                if (_disposed)
                    return;
                foreach (var (pid, process) in _workers)
                {
                    if (!IsRunning(process))
                        RemoveProcess(pid);
                }
                if (_workers.Count == 0)
                {
                    retryAfter.Clear();
                    blankReads.Clear();
                    continue;
                }
            }

            candidates.Clear();
            EnumWindows((window, _) =>
            {
                GetWindowThreadProcessId(window, out int pid);
                lock (_gate)
                {
                    if (_workers.TryGetValue(pid, out var process))
                        candidates.Add((window, pid, process));
                    return !_disposed;
                }
            }, 0);

            foreach (var key in blankReads.Keys.ToArray())
                if (!IsDialog(key.Item1,key.Item2)) blankReads.Remove(key);
            long now = Environment.TickCount64;
            foreach (var (window, deadline) in retryAfter)
            {
                if (now >= deadline)
                    retryAfter.Remove(window);
            }

            foreach (var (window, pid, process) in candidates)
            {
                if (retryAfter.ContainsKey(window) || !IsDialog(window, pid))
                    continue;

                lock (_gate)
                {
                    if (!IsRegistered(pid, process))
                        continue;
                }

                Dismiss(window, pid, process, blankReads);
                // A hung dialog may accept posted messages without processing them.
                retryAfter[window] = Environment.TickCount64 + (blankReads.ContainsKey((window,pid)) ? 180 : 1_000);
            }
        }
    }

    // Called only under _gate, so disposal or unregistration cannot race the final post.
    private bool IsRegistered(int pid, SafeProcessHandle process) =>
        _workers.TryGetValue(pid, out var current) && current == process && IsRunning(process);

    private static bool IsDialog(nint window, int pid)
    {
        if (GetWindowThreadProcessId(window, out int owner) == 0 || owner != pid ||
            !IsWindowVisible(window) || !IsWindowEnabled(window))
            return false;

        string name = ClassName(window);
        return name == "#32770" || name.StartsWith("bosa_sdm_XL", StringComparison.OrdinalIgnoreCase);
    }

    private void Dismiss(nint window, int pid, SafeProcessHandle process, Dictionary<(nint,int),int> blankReads)
    {
        var children = new List<nint>();
        EnumChildWindows(window, (child, _) => { children.Add(child); return true; }, 0);
        string title = ReadText(window);
        var text = new StringBuilder();
        var buttons = new Dictionary<int, nint>();
        bool simplePrompt = true;
        bool yesNoOnly = ClassName(window) == "#32770";
        bool okCancelOnly = yesNoOnly;
        long deadline = Environment.TickCount64 + 100;
        foreach (var child in children)
        {
            if (GetWindowThreadProcessId(child, out int owner) == 0 || owner != pid || !IsWindowVisible(child))
                continue;

            switch (ClassName(child))
            {
                case "Static":
                    if (Environment.TickCount64 >= deadline || text.Length >= 8192)
                        okCancelOnly = yesNoOnly = false;
                    else
                    {
                        string line = ReadText(child);
                        if (!string.IsNullOrWhiteSpace(line))
                        {
                            if (text.Length != 0) text.Append(" | ");
                            text.Append(line);
                        }
                    }
                    break;
                case "Button" when IsWindowEnabled(child):
                    int id = GetDlgCtrlID(child);
                    if (GetDlgItem(window, id) == child)
                        buttons[id] = child;
                    simplePrompt &= id == IdOk;
                    yesNoOnly &= id is IdYes or IdNo;
                    okCancelOnly &= id is IdOk or IdCancel;
                    break;
                default:
                    // Do not submit input forms or read the contents of edit controls.
                    simplePrompt = false;
                    okCancelOnly = yesNoOnly = false;
                    break;
            }
        }

        // Retry on subsequent polls so an unpainted dialog never blocks other PIDs.
        string body = text.ToString();
        if (WaitForRender(title, body, blankReads.GetValueOrDefault((window,pid))))
        {
            blankReads[(window,pid)] = blankReads.GetValueOrDefault((window,pid)) + 1;
            return;
        }
        if (!string.IsNullOrWhiteSpace(title) && !string.IsNullOrWhiteSpace(body))
            blankReads.Remove((window,pid));
        // WM_CLOSE alone cannot dismiss Yes/No or Abort/Retry/Ignore. Recognize the
        // complete button sets first, since custom dialogs may reuse individual IDs.
        int command = buttons.ContainsKey(IdCancel) ? IdCancel
            : buttons.ContainsKey(IdYes) && buttons.ContainsKey(IdNo) ? IdNo
            : buttons.ContainsKey(IdAbort) && buttons.ContainsKey(IdRetry) && buttons.ContainsKey(IdIgnore) ? IdAbort
            : simplePrompt && buttons.ContainsKey(IdOk) ? IdOk : 0;
        string action;
        lock (_gate)
        {
            if (!IsRegistered(pid, process) || !IsDialog(window, pid))
                return;
            bool inMacro = _macroStarts.TryGetValue(pid, out var scope) && !scope.Token.IsCancellationRequested;
            bool dangerous = FilePrompt(title + " | " + body);
            bool trusted = inMacro && scope.Trusted;
            if (command == IdCancel && trusted && !dangerous && okCancelOnly && buttons.Count == 2 &&
                buttons.ContainsKey(IdOk) && !string.IsNullOrWhiteSpace(title) && !string.IsNullOrWhiteSpace(body))
                command = IdOk;
            if (command == IdNo)
            {
                int? answer = YesNoAnswer(inMacro, yesNoOnly && buttons.Count == 2, title, body, trusted);
                if (answer == null) return;
                command = answer.Value;
            }
            if (command == 0 && (title.Length == 0 || body.Length == 0)) return;
            blankReads.Remove((window,pid));
            action = command switch
            {
                IdYes => "WM_COMMAND(6) 自动选择“是”，在计算副本中开始运行",
                IdNo => "WM_COMMAND(7) 自动选择“否”",
                0 => "WM_CLOSE",
                _ => $"WM_COMMAND({command})"
            };
            if (dangerous && command is IdNo or IdCancel) action = "[安全拦截] " + action;
            nint button = command == 0 ? 0 : buttons[command];
            if (command != 0 && (GetDlgItem(window, command) != button || !IsWindowEnabled(button)))
                return;
            if (!PostMessageW(window, command == 0 ? WmClose : WmCommand, (nuint)command, button))
                action += $" 发送失败 (Win32 {Marshal.GetLastWin32Error()})";
        }

        // A slow or throwing subscriber must not block dialog handling or worker shutdown.
        string message = $"[PID {pid}] {action} {title} | {body}";
        ThreadPool.QueueUserWorkItem(_ =>
        {
            try { _log(message); }
            catch (Exception ex) { System.Diagnostics.Trace.TraceError(ex.ToString()); }
        });
    }

    private static string ClassName(nint window)
    {
        var buffer = new StringBuilder(256);
        return GetClassNameW(window, buffer, buffer.Capacity) > 0 ? buffer.ToString() : "";
    }

    private static string ReadText(nint window)
    {
        // GetWindowText cannot retrieve child control text across processes.
        var buffer = new StringBuilder(4096);
        return SendMessageTimeoutW(window, WmGetText, (nuint)buffer.Capacity, buffer,
            SmtoAbortIfHung | SmtoErrorOnExit, 40, out nuint length) != 0 && length != 0
            ? buffer.ToString().Trim() : "";
    }

    private delegate bool EnumWindowProc(nint window, nint parameter);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern SafeProcessHandle OpenProcess(uint access, bool inherit, int processId);

    [DllImport("kernel32.dll")]
    private static extern uint WaitForSingleObject(SafeProcessHandle handle, uint milliseconds);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowProc callback, nint parameter);

    [DllImport("user32.dll")]
    private static extern bool EnumChildWindows(nint parent, EnumWindowProc callback, nint parameter);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(nint window, out int processId);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(nint window);

    [DllImport("user32.dll")]
    private static extern bool IsWindowEnabled(nint window);

    [DllImport("user32.dll")]
    private static extern int GetDlgCtrlID(nint control);

    [DllImport("user32.dll")]
    private static extern nint GetDlgItem(nint dialog, int id);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern int GetClassNameW(nint window, StringBuilder buffer, int size);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern nint SendMessageTimeoutW(nint window, uint message, nuint wParam,
        [Out] StringBuilder lParam, uint flags, uint milliseconds, out nuint result);

    [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
    private static extern bool PostMessageW(nint window, uint message, nuint wParam, nint lParam);
}
