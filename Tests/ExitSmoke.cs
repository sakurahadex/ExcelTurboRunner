using System.Collections.Concurrent;
using System.Diagnostics;
using System.Reflection;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;

internal static class ExitSmoke
{
    // Simulate a macro which created unsaved workbooks and re-enabled prompts.
    // Access the private STA in the test only. Production workers expose no COM handle.
    private static Task LeaveDirtyBooks(ExcelWorker worker)
    {
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var sta = (StaComThread)typeof(ExcelWorker).GetField("_sta", flags)!.GetValue(worker)!;
        return sta.InvokeAsync(() =>
        {
            using var com = new ComScope();
            dynamic app = typeof(ExcelWorker).GetField("_application", flags)!.GetValue(worker)!;
            dynamic books = com.Keep(app.Workbooks);
            for (int i = 0; i < 2; i++)
            {
                dynamic book = com.Keep(books.Add(-4167));
                com.Keep(com.Keep(book.ActiveSheet).Range["A1"]).Value2 = i + 1;
                if ((bool)book.Saved) throw new InvalidOperationException("Fixture was not dirty");
            }
            app.DisplayAlerts = true;
        });
    }

    internal static async Task Run()
    {
        var trace = new ConcurrentQueue<string>();
        using var job = new JobObjectManager();
        using var dialogs = new DialogInterceptor(trace.Enqueue);
        var workers = Enumerable.Range(0, 3).Select(_ => new ExcelWorker(job, dialogs, trace.Enqueue)).ToArray();
        var handles = new List<Process>();
        var timer = new Stopwatch();
        try
        {
            try
            {
                await Task.WhenAll(workers.Select(w => w.StartAsync(default)));
                foreach (var w in workers)
                {
                    var process = Process.GetProcessById(w.ProcessId);
                    handles.Add(process);
                    _ = process.SafeHandle;
                }
                await Task.WhenAll(workers.Select(LeaveDirtyBooks));
            }
            finally
            {
                timer.Start();
                await ExcelWorker.ShutdownAsync(workers);
                timer.Stop();
                foreach (var line in trace.Where(s => s.Contains("进程清理"))) Console.WriteLine(line);
            }
            if (handles.Any(process => !process.HasExited) ||
                trace.Any(s => s.Contains("正在终止") || s.Contains("失败") || s.Contains("WM_")))
                throw new InvalidOperationException("Excel shutdown failed: " + string.Join(Environment.NewLine, trace));
            Console.WriteLine($"PASS {handles.Count} workers, dirty books, no prompts, no forced exit, {timer.ElapsedMilliseconds} ms");
        }
        finally { foreach (var handle in handles) handle.Dispose(); }
    }
}
