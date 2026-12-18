using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Threading;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Engine;
using Microsoft.Win32;
using Microsoft.Win32.SafeHandles;

// Run the apphost, not "dotnet InteropSmoke.dll": tests start copies of this executable.
// dotnet run --project Tests/InteropSmoke.csproj -- --dialogs
internal static class Program
{
    private const string Security = @"Software\Microsoft\Office\16.0\Excel\Security";
    private const string Value = "AccessVBOM";

    private static async Task<int> Main(string[] args)
    {
        if(args is ["--dual"]) { await FlowSmoke.CompareLive();return 0; }
        if(args is ["--flow-test"]) { FlowSmoke.Run();return 0; }
        if(args is ["--flow",var fileName,var moduleName,var macroName])
        {
            FlowSmoke.Diagnose(fileName,moduleName,macroName);
            return 0;
        }
        if(args is ["--formula-audit",var path,var auditMode,var dest])
        {
            try {await FormulaAudit.Run(path,auditMode,dest);return 0;}
            catch(Exception ex){Console.Error.WriteLine(ex);return 1;}
        }
        if (args is ["--profile-benchmark"]) { RecommendationSmoke.Measure(); return 0; }
        if (args is ["--ui-profile"]) return UiSmoke.Run(false,profileOnly:true);
        if (args is ["--ui-workers"]) return UiSmoke.Run(true,manualWorkers:true);
        if (args is ["--ui-session"]) return UiSmoke.Run(true);
        if (args is ["--divergence"]) { await DivergenceSmoke.Run(); return 0; }
        if (args is ["--coupled",var folder,var validation,var counts])
        { await CoupledBenchmark.Run(folder,validation=="verify",counts); return 0; }
        if (args is ["--binary-preview"]) { await FormulaSmoke.BinaryPreview(); return 0; }
        if (args is ["--sheet-access"]) { await SheetAccessLive.Run(); return 0; }
        if (args is ["--exit-check"]) { await ExitSmoke.Run(); return 0; }
        if (args is ["--cursor"]) { await CursorSmoke.Run(); return 0; }
        if (args is ["--formula-extra"]) { await FormulaSmoke.Extra(); return 0; }
        if (args is ["--formula"]) { await FormulaSmoke.Run(); return 0; }
        if (args is ["--single-file"]) { SingleFileSmoke.Run(); return 0; }
        if (args is ["--single-light"]) { SingleFileSmoke.Run(lightOnly: true); return 0; }
        if (args is ["--folder-zip", var archive]) { SingleFileSmoke.Run(archive); return 0; }
        if (args is ["--recovery"]) { await RecoverySmoke.Run(); return 0; }
        if (args is ["--verify-shards"]) { await RecoverySmoke.Run(true); return 0; }
        if (args is ["--lifecycle", var cores]) { await EngineSmoke.LifecycleAsync(int.Parse(cores)); return 0; }
        if (args is ["--solver-excel", .. var cases]) { await SolverSmoke.Live(cases.Select(int.Parse).ToArray()); return 0; }
        if (args is ["--audit-report", var raw, var json, var name, var title, var threads, var threshold])
        {
            var lines = File.ReadAllLines(raw);
            var date = File.GetLastWriteTime(raw).Date;
            DateTime Stamp(string line) => date + TimeSpan.Parse(line[..12],System.Globalization.CultureInfo.InvariantCulture);
            var report = new RunReport(name, title, Stamp(lines[0]), int.Parse(threads),
                double.Parse(threshold, System.Globalization.CultureInfo.InvariantCulture));
            var audit = new RunAudit { Workers=int.Parse(threads), Finished=int.Parse(threads) };
            foreach(var scene in System.Text.Json.JsonSerializer.Deserialize<SceneResult[]>(File.ReadAllText(json))!)
                audit.Scenes.Enqueue(scene);
            foreach (string line in lines) report.Append(line);
            string saved = Path.ChangeExtension(json, ".xlsm");
            if (lines.Any(l=>l.Contains("[Worker 报错]")) || !lines.Any(l=>l.Contains("已输出 " + saved)) ||
                !File.Exists(saved)) throw new InvalidDataException("Incomplete run");
            File.WriteAllText(Path.Combine(Path.GetDirectoryName(json)!,report.DefaultName),
                report.Render(audit,Stamp(lines[^1]),saved,audit.Scenes.Any(x=>x.Degraded)?"完成 · 含精度降级":"运行完成"));
            return 0;
        }
        if (args is ["--audit-run", var modelPath, var component, var entry, var count])
        {
            var report = new RunReport(modelPath, component+"."+entry, DateTime.Now, int.Parse(count), 1E-10);
            await using var pool = new ExcelWorkerPool(int.Parse(count), msg =>
            {
                lock (report)
                {
                    string line = $"{DateTime.Now:HH:mm:ss.fff} {msg}";
                    Console.WriteLine(line);
                    report.Append(line);
                }
            });
            var output = await pool.RunAsync(modelPath, new MacroTarget(component, entry, true, FoldCalculate:true,
                Iteration:new ExcelTurboRunner.Core.Parser.IterationSettings(true,100,1E-10)));
            File.WriteAllText(Path.ChangeExtension(output, ".json"), System.Text.Json.JsonSerializer.Serialize(pool.Audit.Scenes.OrderBy(x=>x.Scene)));
            lock (report) File.WriteAllText(Path.Combine(Path.GetDirectoryName(output)!,report.DefaultName),
                report.Render(pool.Audit,DateTime.Now,output,!pool.Audit.Errors.IsEmpty?"部分异常":
                    pool.Audit.Scenes.Any(x=>x.Degraded)?"完成 · 含精度降级":"运行完成"));
            return pool.Audit.Errors.IsEmpty ? 0 : 2;
        }
        if (args is ["--probe", var source, var module, var procedure])
        {
            await SolverSmoke.Probe(source, module, procedure);
            return 0;
        }
        if (args is ["--ui"]) return UiSmoke.Run(false);
        if (args is ["--ui-excel"])
        {
            if (UiSmoke.Run(true) != 0) return 1;
            await VerifyUnexpectedExit();
            return 0;
        }
        if (args is ["--exit-with-worker"])
        {
            // 模拟宿主异常退出，刻意不调用 Excel.Quit、Dispose 或 WPF 退出处理器。
            var job = new JobObjectManager();
            var worker = new ExcelWorker(job, new DialogInterceptor(Console.WriteLine), Console.WriteLine);
            await worker.StartAsync(CancellationToken.None);
            await Console.In.ReadLineAsync().WaitAsync(TimeSpan.FromSeconds(15));
            GC.KeepAlive(worker);
            Environment.Exit(17);
        }
        if (args is ["--engine"] or ["--engine-excel"] or ["--init"])
        {
            try
            {
                InitializationSmoke.Run();
                if (args[0]=="--init") return 0;
                RecommendationSmoke.Offline();
                FormulaLexerSmoke.Offline();
                EngineSmoke.Offline();
                FlowSmoke.Run();
                if (args[0] == "--engine-excel") await EngineSmoke.ExcelAsync();
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex);
                return 1;
            }
        }
        if (args is ["--parser"])
        {
            ParserSmoke.Run();
            return 0;
        }
        if (args is ["--worker"])
        {
            Thread.Sleep(15_000);
            return 1;
        }
        if (args is ["--prompt"])
        {
            if (MessageBox.Show("测试文本 123", "Worker", MessageBoxButton.OK) != MessageBoxResult.OK)
                return 1;
            return MessageBox.Show("Cancel this prompt", "Worker", MessageBoxButton.OKCancel) ==
                   MessageBoxResult.Cancel ? 0 : 1;
        }
        if (args is ["--start-prompt", var mode])
        {
            const string question = "可能要跑很久，确定清空现有结果并开始？";
            static MessageBoxResult Ask(string body) => MessageBox.Show(body, "Worker", MessageBoxButton.YesNo);
            if (Ask("是否覆盖文件并开始计算？") != MessageBoxResult.No) return 1;
            if (Ask(question) != (mode == "run" ? MessageBoxResult.Yes : MessageBoxResult.No)) return 2;
            if (Ask("是否继续下一批？") != (mode == "run" ? MessageBoxResult.Yes : MessageBoxResult.No)) return 3;
            if (Ask("Delete external files?") != MessageBoxResult.No) return 4;
            if (Ask("确认格式化磁盘？") != MessageBoxResult.No) return 5;
            return mode != "run" || Ask("") == MessageBoxResult.No ? 0 : 6;
        }
        if (args is ["--registry", var file])
        {
            TestRegistry(file);
            return 0;
        }

        Console.WriteLine($"{RuntimeInformation.FrameworkDescription} {RuntimeInformation.ProcessArchitecture}");
        await TestSta().WaitAsync(TimeSpan.FromSeconds(15));
        Console.WriteLine("PASS STA, queue order, COM filter, cancellation, fault isolation, shutdown");
        TestJob();
        Console.WriteLine("PASS Job Object and PID isolation");
        TestRegistryWorker();
        Console.WriteLine("PASS temporary registry hive, policy, nesting, disposal and process exit");
        if (args.Contains("--dialogs"))
        {
            TestDialogs();
            Console.WriteLine("PASS worker dialogs, text, OK and Cancel");
        }
        return 0;
    }

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    private static Process Child(params string[] args)
    {
        var start = new ProcessStartInfo(Environment.ProcessPath!)
        {
            UseShellExecute = false, CreateNoWindow = true
        };
        foreach (string arg in args) start.ArgumentList.Add(arg);
        return Process.Start(start) ?? throw new InvalidOperationException("Test worker did not start.");
    }

    private static async Task VerifyUnexpectedExit()
    {
        using var child = Process.Start(new ProcessStartInfo(Environment.ProcessPath!, "--exit-with-worker")
        {
            UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardInput = true
        })!;
        while (await child.StandardOutput.ReadLineAsync() is string line)
        {
            if (!line.StartsWith("Excel PID ")) continue;
            int pid = int.Parse(line.Split(' ')[2]);
            using var excel = Process.GetProcessById(pid);
            Check(!excel.HasExited, "Worker did not start");
            await child.StandardInput.WriteLineAsync("exit");
            Check(child.WaitForExit(10000) && child.ExitCode == 17, "Unexpected test host status");
            Check(excel.WaitForExit(10000), "Excel survived host exit.");
            Console.WriteLine($"PASS Windows cleaned PID {pid} after host exit without Dispose.");
            return;
        }
        throw new InvalidOperationException("No worker reported");
    }

    private static void TestJob()
    {
        using var job = new JobObjectManager();
        try
        {
            job.AssignProcess(Environment.ProcessId);
            throw new InvalidOperationException("Host accepted into its own job.");
        }
        catch (ArgumentException) { }

        using var worker = Child("--worker");
        job.AssignProcess(worker.Id);
        Check(!worker.HasExited, "Worker exited before job disposal.");
        job.Dispose();
        Check(worker.WaitForExit(5000), "Worker survived job disposal.");
    }

    private static async Task TestSta()
    {
        using var sta = new StaComThread();
        int id = await sta.InvokeAsync(() =>
        {
            Check(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "Wrong apartment.");
            Check(CoRegisterMessageFilter(0, out var filter) == 0 && filter != 0, "No COM filter.");
            try
            {
                var ole = (IOleMessageFilter)Marshal.GetObjectForIUnknown(filter);
                Check(ole.RetryRejectedCall(0, 0, 1) == 150 && ole.RetryRejectedCall(0, 0, 2) == 150,
                    "Rejected calls were not retried.");
                Check(ole.RetryRejectedCall(0, 30000, 2) == uint.MaxValue, "Retry unbounded.");
                Check(CoRegisterMessageFilter(filter, out _) == 0, "Re-registration failed.");
            }
            finally { Marshal.Release(filter); }
            return Environment.CurrentManagedThreadId;
        });

        var order = new List<int>();
        var tasks = Enumerable.Range(0, 30).Select(i => sta.InvokeAsync(() =>
        {
            Check(Environment.CurrentManagedThreadId == id, "Changed threads.");
            order.Add(i);
        })).ToArray();
        await Task.WhenAll(tasks);
        Check(order.SequenceEqual(Enumerable.Range(0, tasks.Length)), "Queue order changed.");

        // A modal dialog can pump a nested message loop while a COM operation is still active.
        using var queued = new ManualResetEventSlim();
        bool firstFinished = false;
        Task first = sta.InvokeAsync(() =>
        {
            Check(queued.Wait(3000), "Missing second operation.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background,
                new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame);
            firstFinished = true;
        });
        using var cancellation = new CancellationTokenSource();
        Task skipped = sta.InvokeAsync(() => order.Clear(), cancellation.Token);
        cancellation.Cancel();
        Task second = sta.InvokeAsync(() => Check(firstFinished, "Reentrant STA operation."));
        queued.Set();
        await Task.WhenAll(first, second);
        Check(skipped.IsCanceled && order.Count == 30, "Pending task was not canceled.");
        try
        {
            await sta.InvokeAsync(() => throw new InvalidDataException());
            throw new InvalidOperationException("Swallowed delegate exception.");
        }
        catch (InvalidDataException) { }

        Task canceled = sta.InvokeAsync(() => order.Clear(), new CancellationToken(true));
        Check(canceled.IsCanceled && order.Count == 30, "Cancellation failed.");
        Task<int> last = sta.InvokeAsync(() => 42);
        sta.Dispose();
        Check(await last == 42, "Queue did not drain on shutdown.");
        try
        {
            await sta.InvokeAsync(() => 0);
            throw new InvalidOperationException("Accepted work after shutdown.");
        }
        catch (ObjectDisposedException) { }
    }

    private static void TestDialogs()
    {
        var messages = new System.Collections.Concurrent.ConcurrentQueue<string>();
        using var watcher = new DialogInterceptor(messages.Enqueue);
        using var worker = Child("--prompt");
        using var job = new JobObjectManager();
        job.AssignProcess(worker.Id);
        Check(SpinWait.SpinUntil(() =>
        {
            worker.Refresh();
            return worker.MainWindowHandle != 0;
        }, 5000), "Missing test dialog.");
        Check(JobObjectManager.GetProcessIdFromWindow(worker.MainWindowHandle) == worker.Id, "HWND mismatch.");
        Check(!worker.WaitForExit(300) && messages.IsEmpty, "Unregistered dialog was touched.");
        watcher.AddProcess(worker.Id);
        Check(worker.WaitForExit(5000) && worker.ExitCode == 0, "Wrong dialog result or timeout.");
        watcher.RemoveProcess(worker.Id);
        Check(SpinWait.SpinUntil(() => messages.Count >= 2, 2000), "Missing log callback.");
        foreach (string entry in messages) Console.WriteLine(entry);
        Check(messages.Any(m => m.Contains("测试文本 123")) &&
              messages.Any(m => m.Contains("Cancel this prompt")), "Missing static text.");
        foreach (string mode in new[] { "run", "outside" })
        {
            using var prompt = Child("--start-prompt", mode);
            job.AssignProcess(prompt.Id);
            watcher.AddProcess(prompt.Id);
            object? WaitForDialogs()
            {
                Check(prompt.WaitForExit(10000) && prompt.ExitCode == 0, $"Start confirmation failed ({mode}).");
                return null;
            }
            if (mode == "run") watcher.RunMacro(prompt.Id, CancellationToken.None, WaitForDialogs, trusted:true);
            else WaitForDialogs();
            watcher.RemoveProcess(prompt.Id);
        }
        Check(messages.Count(m => m.Contains("WM_COMMAND(6)")) == 2 && messages.Any(m=>m.Contains("[安全拦截]")), "Unexpected automatic Yes.");
    }

    private static void TestRegistryWorker()
    {
        var temp = Directory.CreateTempSubdirectory("ExcelTurboRunner-");
        string file = Path.Combine(temp.FullName, "test.hiv");
        try
        {
            using var worker = Child("--registry", file);
            Check(worker.WaitForExit(15000) && worker.ExitCode == 0, "Registry worker failed.");
            using var hive = OpenHive(file);
            using var key = hive.OpenSubKey(Security);
            Check(!File.Exists(file+".json") && key?.GetValue(Value) is 0, "ProcessExit did not restore the setting.");
        }
        finally { temp.Delete(recursive: true); }
    }

    private static RegistryKey OpenHive(string path)
    {
        int result = RegLoadAppKeyW(path, out var handle, 0x2001f, 1, 0);
        if (result != 0) throw new Win32Exception(result);
        return RegistryKey.FromHandle(handle);
    }

    private static void TestRegistry(string file)
    {
        // Keep the mappings in place through ProcessExit in this disposable child only.
        using var hive = OpenHive(file);
        foreach (var root in new[] { RegistryHive.CurrentUser, RegistryHive.ClassesRoot, RegistryHive.LocalMachine })
        {
            int result = RegOverridePredefKey((nint)(int)root, hive.Handle);
            if (result != 0) throw new Win32Exception(result);
        }
        string marker = Guid.NewGuid().ToString();
        hive.SetValue("Isolation", marker);
        Check(Registry.CurrentUser.GetValue("Isolation") as string == marker, "HKCU redirection failed.");
        using var curVer = hive.CreateSubKey(@"Excel.Application\CurVer");
        foreach (string version in new[] { "14", "15", "16" })
        {
            curVer.SetValue("", $"Excel.Application.{version}");
            Check(VbomRegistryScope.DetectOfficeVersion() == version + ".0", "Wrong Office version.");
        }

        VbomRegistryScope.RestoreFile = file + ".json";
        using var key = hive.CreateSubKey(Security);
        key.SetValue(Value,0);
        using (new VbomRegistryScope())
        {
            var prior = System.Text.Json.Nodes.JsonNode.Parse(File.ReadAllText(VbomRegistryScope.RestoreFile))!;
            prior["Pid"] = int.MaxValue;
            File.WriteAllText(file+".stale",prior.ToJsonString());
        }
        File.Move(file+".stale",VbomRegistryScope.RestoreFile);
        key.SetValue(Value,1);
        VbomRegistryScope.Recover();
        Check(key.GetValue(Value) is 0 && !File.Exists(VbomRegistryScope.RestoreFile),"Stale marker recovery");
        key.DeleteValue(Value);
        using (var outer = new VbomRegistryScope())
        using (var inner = new VbomRegistryScope())
        {
            outer.Dispose();
            Check(key.GetValue(Value) is 1, "Premature restore.");
        }
        Check(key.GetValue(Value) is null, "Originally absent value left behind.");
        key.SetValue(Value, "%TEMP%", RegistryValueKind.ExpandString);
        using (new VbomRegistryScope()) Check(key.GetValue(Value) is 1, "Setting unchanged.");
        Check(key.GetValueKind(Value) == RegistryValueKind.ExpandString &&
              key.GetValue(Value, null, RegistryValueOptions.DoNotExpandEnvironmentNames) is "%TEMP%",
              "Original registry type or value lost.");
        using (new VbomRegistryScope()) key.SetValue(Value, 0);
        Check(key.GetValue(Value) is 0, "External change overwritten.");
        using var policy = hive.CreateSubKey(@"Software\Policies\Microsoft\Office\16.0\Excel\Security");
        policy.SetValue(Value, 0);
        try
        {
            using var denied = new VbomRegistryScope();
            throw new InvalidOperationException("Policy was not respected.");
        }
        catch (UnauthorizedAccessException) { }
        policy.DeleteValue(Value);
        _ = new VbomRegistryScope(); // Intentionally rely on ProcessExit.
        Check(key.GetValue(Value) is 1, "Missing temporary value.");
    }

    [DllImport("ole32.dll")]
    private static extern int CoRegisterMessageFilter(nint filter, out nint previous);

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern int RegLoadAppKeyW(string path, out SafeRegistryHandle result, uint access, uint options, uint reserved);

    [DllImport("advapi32.dll")]
    private static extern int RegOverridePredefKey(nint root, SafeRegistryHandle replacement);
}
