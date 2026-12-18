using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO;
using ExcelTurboRunner.Core.Interop;
using Microsoft.Win32;

namespace ExcelTurboRunner.Core.Engine;

// Excel's single-use COM server can serialize cold activations. Launch the
// additional servers together, but bind them only by their own application HWND.
internal sealed class ExcelActivationBatch(JobObjectManager job, Action<string> log) : IAsyncDisposable
{
    private readonly ConcurrentDictionary<int,Process> _pending = new();

    internal static string? FindExecutable()
    {
        foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
        {
            using var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine,view);
            using var key = machine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe");
            if (key?.GetValue(null) is not string value) continue;
            string exe = value.Trim().Trim('"');
            if (Path.IsPathFullyQualified(exe) && File.Exists(exe) &&
                Path.GetFileName(exe).Equals("excel.exe", StringComparison.OrdinalIgnoreCase)) return exe;
        }
        return null;
    }

    internal async Task LaunchAsync(int count, CancellationToken token)
    {
        if (count <= 1 || FindExecutable() is not string exe) return;
        for (int i=0; i<count; i++)
        {
            token.ThrowIfCancellationRequested();
            var process = Process.Start(new ProcessStartInfo(exe,"/x /automation -Embedding")
            {
                UseShellExecute = false, WindowStyle = ProcessWindowStyle.Hidden
            }) ?? throw new InvalidOperationException("无法启动 Excel 自动化实例。");
            _pending.TryAdd(process.Id, process);
            try { job.AssignProcess(process.Id); }
            catch (System.ComponentModel.Win32Exception e) when(e.NativeErrorCode==5)
            {
                // Hosts with nested jobs can deny assignment of a direct child after
                // a COM server has already joined the pool. Bind new COM instances
                // through AssignWindow instead. Never run an unassigned process.
                await DisposeAsync();
                _pending.Clear();
                log("[按需启动] 当前宿主限制子进程加入作业，改用并发 COM 激活并逐个校验窗口归属。");
                return;
            }
        }
        await WaitForServersAsync(_pending.Values.ToArray(),token);
    }

    // WaitForInputIdle can return when the splash thread becomes idle, before
    // Excel has registered its class factory. Let the startup CPU burst subside
    // before activating COM, or Office can spawn duplicate servers sequentially.
    private static async Task WaitForServersAsync(Process[] processes, CancellationToken token)
    {
        var clock = Stopwatch.StartNew();
        await Task.WhenAll(processes.Select(p => Task.Run(() =>
        {
            try { p.WaitForInputIdle(8000); }
            catch (InvalidOperationException) when (p.HasExited) { }
        },token)));
        // Recheck the entire batch. A worker can become busy again while its
        // peers are still loading Office components.
        long Activity()
        {
            long ticks = 0;
            foreach (var process in processes)
            {
                try { if (!process.HasExited) ticks += process.TotalProcessorTime.Ticks; }
                catch (InvalidOperationException) when (process.HasExited) { }
            }
            return ticks;
        }
        var last = Activity();
        long busy = clock.ElapsedMilliseconds;
        while (clock.ElapsedMilliseconds < 12000)
        {
            await Task.Delay(100,token);
            var cpu = Activity();
            if (cpu != last) busy = clock.ElapsedMilliseconds;
            if (clock.ElapsedMilliseconds - busy >= 300) return;
            last = cpu;
        }
    }

    internal Process? Claim(int pid)
    {
        if (!_pending.TryRemove(pid, out var process)) return null;
        if (!process.HasExited) return process;
        process.Dispose();
        return null;
    }

    // Cancellation or Office redirection may leave an unclaimed startup handle.
    public async ValueTask DisposeAsync()
    {
        await Task.WhenAll(_pending.Values.Select(async process =>
        {
            using (process)
            {
                if (process.HasExited) return;
                log($"[进程清理] 回收未绑定的启动实例 PID {process.Id}。");
                try { process.Kill(); }
                catch (InvalidOperationException) when (process.HasExited) { }
                await process.WaitForExitAsync();
            }
        }));
    }
}
