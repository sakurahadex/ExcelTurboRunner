using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Windows;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.UI;

internal static class UiSmoke
{
    private static void Check(bool condition, string reason)
    {
        if (!condition) throw new InvalidOperationException(reason);
    }

    public static int Run(bool live, bool profileOnly=false, bool manualWorkers=false)
    {
        int status = 1;
        var thread = new Thread(() =>
        {
            try
            {
                var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
                var trace = new TextWriterTraceListener(Console.Error);
                PresentationTraceSources.DataBindingSource.Listeners.Add(trace);
                PresentationTraceSources.DataBindingSource.Switch.Level = SourceLevels.Error;
                using var job = new JobObjectManager();
                var vm = manualWorkers ? new MainViewModel(job, () => new SystemCapacity(8,14,800)) : new MainViewModel(job);
                Check(vm.Cores == WorkerRecommendation.Default && vm.Cores >= 1 && vm.Cores <= vm.MaxCores &&
                    vm.WorkerHint.Contains((manualWorkers ? 8 : WorkerRecommendation.PhysicalCores).ToString()), "Worker recommendation");

                var tracked = new List<Process>();
                bool publishedWithWorkers = false;
                vm.Logs.CollectionChanged += (_, ev) =>
                {
                    if (ev.NewItems?[0] is not LogItem entry) return;
                    if (entry.Message.StartsWith("Excel PID "))
                    {
                        var process = Process.GetProcessById(int.Parse(entry.Message.Split(' ')[2]));
                        _ = process.SafeHandle;
                        tracked.Add(process);
                    }
                    if (entry.Message.StartsWith("已输出 ") && tracked.Any(p => !p.HasExited))
                        publishedWithWorkers = true;
                };
                async Task CheckIdle(string phase, int expected, bool result)
                {
                    Check(vm.WorkerCount == 0 && tracked.All(p => p.HasExited), $"Live Worker at {phase}");
                    await Task.Delay(1000);
                    Check(tracked.Count == expected && vm.WorkerCount == 0 && tracked.All(p => p.HasExited)
                        && !publishedWithWorkers, $"Unexpected Worker after {phase}");
                    Check(vm.OpenResultCommand.CanExecute(null) == result, "Open result command state");
                    if (result)
                    {
                        using var exclusive = File.Open(vm.Output, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                        var open = MainViewModel.ResultStartInfo(vm.Output,false);
                        Check(open.UseShellExecute ? open.FileName == vm.Output : open.Arguments == $"/x \"{vm.Output}\"", "Excel /x");
                        Check(MainViewModel.ResultStartInfo(vm.Output,true).Arguments == $"/select,\"{vm.Output}\"", "Explorer selection");
                        Console.WriteLine($"PASS exclusive file access, launcher {open.FileName}");
                    }
                    Console.WriteLine($"PASS {phase} +1s, tracked [{string.Join(",",tracked.Select(p=>p.Id))}], alive 0");
                    foreach (var p in tracked) p.Dispose();
                    tracked.Clear();
                }
                var window = new MainWindow(vm) { ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.Manual, Left = -5000 };
                window.Loaded += async (_, _) =>
                {
                    var folder = Directory.CreateTempSubdirectory("TurboUiTest-");
                    try
                    {
                        string path = Path.Combine(folder.FullName, live ? "测试模型.xlsb" : "利润测试模型.xlsm");
                        if (live)
                        {
                            using var sta = new StaComThread();
                            const string extra = """
                                Public Sub IndependentSteps()
                                    Dim i As Long
                                    For i = 1 To 32
                                        Worksheets("Data").Range("A1") = i
                                        Calculate
                                        Worksheets("Result").Cells(i, 4) = Worksheets("Data").Range("B1")
                                    Next i
                                End Sub
                                """;
                            await sta.InvokeAsync(() => EngineSmoke.CreateFixture(path,extra:manualWorkers ? extra : ""));
                        }
                        else
                        {
                            Capture(window, "empty");
                            Sample(path);
                        }
                        Check(vm.MaxIterations == "100" && vm.MaxChange == "1E-10", "Startup defaults");
                        vm.MaxIterations = "500";
                        vm.MaxChange = "1E-8";
                        // 模拟桌面编辑器持有读写句柄，贯穿预览和后续执行。
                        using var editor = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
                        await vm.LoadAsync(path);
                        await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
                        Check(!vm.DownloadLogCommand.CanExecute(null), "Log before first run");
                        Check(vm.ActiveMacro?.HasLoop == true && (live || vm.ActiveMacro.Sub.HasGoalSeek), "First macro selection");
                        if (!manualWorkers) { vm.ChooseCommand.Execute("2"); Check(vm.Cores == 2, "Worker selection"); }
                        var stop = (System.Windows.Controls.Button)window.FindName("StopButton");
                        var run = (System.Windows.Controls.Button)window.FindName("RunButton");
                        var list = (System.Windows.Controls.ListBox)window.FindName("MacroList");
                        var preview = (System.Windows.Controls.RichTextBox)window.FindName("SourceBox");
                        var reload = (System.Windows.Controls.Button)window.FindName("ReloadButton");
                        var release = (System.Windows.Controls.Button)window.FindName("ReleaseFileButton");
                        async Task SelectMacro(string name)
                        {
                            var item = vm.Macros.Single(m=>m.Sub.Name==name);
                            list.SelectedItem = item;
                            await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
                            var displayed = new System.Windows.Documents.TextRange(preview.Document.ContentStart,preview.Document.ContentEnd).Text;
                            Check(ReferenceEquals(list.SelectedItem,item) && ReferenceEquals(vm.ActiveMacro,item) &&
                                vm.Preview==item.Source && displayed.Contains($"Sub {name}(") &&
                                vm.FoldSummary.Contains(item.Repeats.Length==0 ? "未检测" : $"{item.Repeats.Length} 处") &&
                                vm.Editable && !vm.IsLoading && run.IsEnabled && list.IsEnabled && reload.IsEnabled && release.IsEnabled,
                                $"Selection mismatch {name} / {vm.ActiveMacro?.Caption} / {vm.FoldSummary}");
                            Console.WriteLine($"PASS selection and rendered source {vm.FileName} {item.Caption}, {vm.RecommendationLabel}");
                        }
                        Check(!stop.IsEnabled && run.IsEnabled && run.ActualHeight == stop.ActualHeight &&
                            stop.TranslatePoint(new Point(), window).X >= run.TranslatePoint(new Point(), window).X + run.ActualWidth + 8,
                            "Run/Stop layout and initial state");
                        Check(vm.FoldCalculate && !vm.EnableEvents && vm.Accelerate, "Default switches");
                        Check(vm.ActiveMacro!.Sub.ButtonBound && vm.ActiveMacro.Repeats.SequenceEqual([live ? 2 : 5]), "Button or run length");
                        Check(vm.MaxIterations == "100" && vm.Iteration && vm.MaxChange == "1E-10", "Workbook defaults");
                        if (!live)
                        {
                            Check(vm.Macros.Count(m => m.HasWarning) == 1 && vm.Macros.Last().Warning.Contains("旧版输出"), "Warning");
                            Capture(window, "single");
                        }
                        await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
                        if (manualWorkers)
                        {
                            vm.ActiveMacro=vm.Macros.Single(m=>m.Sub.Name=="IndependentSteps");
                            await CheckIdle("before manual run",0,false);
                            Check(vm.Cores==3 && vm.RecommendedCores==3 && vm.WorkerHint.Contains("容纳 3 个进程"),vm.WorkerHint);
                            vm.Cores=4;
                            Check(vm.RecommendationLabel.Contains("手动指定 4 核") && vm.RecommendationReason.Contains("偏紧"),vm.WorkerHint);
                            vm.Cores=2;
                            vm.ChooseCommand.Execute("4");
                            Check(vm.Cores==4 && vm.RecommendationLabel.Contains("建议 3 核"),vm.WorkerHint);
                            await vm.RunCommand.ExecuteAsync(null);
                            await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
                            Console.WriteLine(vm.LastReport?.Split('\n').FirstOrDefault(l=>l.Contains("实际 Worker")));
                            Check(vm.HasResult && vm.LastReport!.Contains("推荐 / 请求 / 实际 Worker | 3 / 4 / 4") &&
                                tracked.Select(p=>p.Id).Distinct().Count()==4,
                                string.Join("\n",vm.Logs.Select(l=>l.Message)));
                            await CheckIdle("manual override",4,true);
                        }
                        else if (live)
                        {
                            vm.Cores = 1;
                            vm.Cores = 2;
                            await CheckIdle("offline load and resize",0,false);
                            vm.Logs.CollectionChanged += (_, ev) =>
                            {
                                if (ev.NewItems?[0] is LogItem item) Console.WriteLine(item.Message);
                            };
                            vm.Search = "SlowTest";
                            await SelectMacro("SlowTest");
                            var pending = vm.RunCommand.ExecuteAsync(null);
                            var deadline = Stopwatch.StartNew();
                            while (vm.Logs.Count(item => item.Message.Contains("运行 Model.SlowTest")) < 2 &&
                                   !pending.IsCompleted && deadline.Elapsed < TimeSpan.FromSeconds(40))
                                await Task.Delay(100);
                            await Task.Delay(600);
                            Check(!list.IsEnabled && !reload.IsEnabled && !release.IsEnabled &&
                                stop.IsEnabled && !run.IsEnabled && vm.Phase.Contains("计算") &&
                                vm.Logs.Count(item => item.Message.Contains("运行 Model.SlowTest")) == 2, "Running state");
                            for (int i = 0; i < 25 && !vm.Phase.Contains("已完成 0 / 2 步"); i++) await Task.Delay(100);
                            Check(vm.Phase.Contains("已完成 0 / 2 步") && vm.Phase.Contains("2/2") && vm.PercentText=="0%", vm.Phase);
                            Console.WriteLine("PASS " + vm.Phase);
                            Capture(window, "running");
                            var elapsed = Stopwatch.StartNew();
                            var peer = new System.Windows.Automation.Peers.ButtonAutomationPeer(stop);
                            ((System.Windows.Automation.Provider.IInvokeProvider)peer).Invoke();
                            await pending.WaitAsync(TimeSpan.FromSeconds(12));
                            await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
                            Check(vm.Phase == "已中止" && vm.Editable && !vm.HasResult && !stop.IsEnabled && run.IsEnabled &&
                                !folder.GetFiles("*极速结果*").Any(), "Cancel and discard partial output");
                            Console.WriteLine($"PASS interrupted long VBA in {elapsed.Elapsed.TotalSeconds:F2}s");
                            await CheckIdle("cancel",2,false);
                            vm.Search = "";
                            await SelectMacro("Compute");
                            await vm.RunCommand.ExecuteAsync(null);
                            Check(vm.HasResult && vm.Progress == 100 && vm.Speedup != "—" &&
                                vm.LastReport!.Contains("| 宏 | Model.Compute |"), "XLSB run");
                            await CheckIdle("parallel merge",2,true);
                            Check(!vm.Logs.Any(item => item.Type == "弹窗" && item.Message.Contains("批次验算 42")),
                                "Standalone MsgBox not suppressed");
                            Check(vm.DownloadLogCommand.CanExecute(null) && vm.LastReport!.Contains(vm.Output) &&
                                vm.LastReport.Contains("[全局步数对账]") && vm.LastReport.Contains("精度阶梯分布"), "Run log");
                            vm.ClearLogCommand.Execute(null);
                            Check(vm.LastReport!.Contains("[全局步数对账]"), "Clear lost audit");
                            EngineSmoke.Verify(vm.Output, true);
                            vm.ChooseCommand.Execute("1");
                            Check(vm.Cores == 1, "One core shortcut");
                            await SelectMacro("Controlled");
                            vm.EnableEvents = true;
                            vm.LockRedraw = vm.Accelerate = vm.Slim = false;
                            await vm.RunCommand.ExecuteAsync(null);
                            Check(vm.HasResult && vm.WorkerCount == 0 && vm.Cores == 1, "Resize and disable acceleration");
                            await CheckIdle("serial merge",1,true);
                            EngineSmoke.Verify(vm.Output, true, 1);
                            string other = Path.Combine(folder.FullName,"Second.xlsm");
                            using (var sta = new StaComThread())
                                await sta.InvokeAsync(()=>EngineSmoke.CreateFixture(other, extra:"""
                                    Public Sub AnotherBatch()
                                        Dim r As Long
                                        For r = 1 To 32
                                            Range("A1") = r
                                            Calculate
                                            Cells(r, 5) = Range("B1")
                                        Next r
                                    End Sub
                                    """));
                            var late = vm.LoadAsync(path);
                            await vm.LoadAsync(other);
                            await late;
                            Check(vm.FilePath==other && vm.ActiveMacro?.Sub.Name=="Compute" && vm.ActiveMacro.Sub.ButtonBound &&
                                !vm.HasResult && vm.LastReport==null && vm.RecommendationLabel.StartsWith("推荐"),"new selection default");
                            vm.PresetCommand.Execute("pure");
                            await SelectMacro("AnotherBatch");
                            Check(vm.MacroPreset && vm.Iteration && vm.RecommendedCores==4 && vm.Cores==4,vm.WorkerHint);
                            await vm.RunCommand.ExecuteAsync(null);
                            Check(vm.HasResult && vm.LastReport!.Contains("| 宏 | Model.AnotherBatch |"),"second workbook target");
                            await CheckIdle("second workbook",4,true);
                            vm.PresetCommand.Execute("mixed");
                            await SelectMacro("Accumulate");
                            Check(vm.MixedPreset && vm.RecommendedCores==1 && vm.Cores==1, "mixed preset and serial selection");
                            vm.ChooseCommand.Execute("2");
                            Check(!vm.CanSelectCores && !vm.ChooseCommand.CanExecute("2") && vm.Cores==1 &&
                                vm.RecommendationReason.Contains("行") && !vm.RecommendationLabel.Contains("手动"),vm.WorkerHint);
                            File.SetLastWriteTimeUtc(other,DateTime.UtcNow.AddMinutes(-5));
                            await vm.RunCommand.ExecuteAsync(null);
                            Check(vm.Editable && vm.Phase=="检查配置" && vm.Logs.Last().Message.Contains("System.IO.IOException") &&
                                vm.LastReport!.Contains("System.IO.IOException") && !vm.HasResult, "failure re-enable and report");
                            await SelectMacro("AnotherBatch");
                            var prior = vm.ActiveMacro;
                            await vm.ReloadCommand.ExecuteAsync(null);
                            await SelectMacro("AnotherBatch");
                            Check(!ReferenceEquals(prior,vm.ActiveMacro) && vm.Cores==4,"reload must reparse and clear override");
                            await vm.ReleaseFileCommand.ExecuteAsync(null);
                            await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
                            using var exclusive = File.Open(other,FileMode.Open,FileAccess.ReadWrite,FileShare.None);
                            Check(!vm.IsLoading && vm.Editable && !vm.HasFile && vm.Macros.Count==0 && vm.ActiveMacro==null &&
                                vm.Preview=="" && list.SelectedItem==null && !vm.RunCommand.CanExecute(null) &&
                                !reload.IsEnabled && !release.IsEnabled, "release handles and reset");
                            await CheckIdle("released",0,false);
                            Console.WriteLine("PASS cancel, run, switch, replacement, error, reload and release in one window");
                        }
                        else
                        {
                            Capture(window, "parallel");
                            window.Height = 695;
                            window.Width = 1010;
                            vm.Cores = 1;
                            await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
                            Capture(window, "small");
                            vm.Search = "续期";
                            Check(vm.Macros.Count == 2 && vm.Macros[0].IsFormula, "Filter with pinned entry");
                            vm.Search = "无此宏";
                            Check(vm.ActiveMacro?.IsFormula==true && vm.RunCommand.CanExecute(null),"Pinned item removed");
                            vm.PresetCommand.Execute("macro");
                            Check(vm.MacroPreset && vm.ActiveMacro?.IsFormula==false && !vm.Optimize && vm.Iteration,"Macro preset");
                            vm.PresetCommand.Execute("pure");
                            Check(vm.PurePreset&&vm.ActiveMacro?.IsFormula==true&&vm.Optimize&&!vm.Iteration&&!vm.FoldCalculate,"Pure preset");
                            vm.PresetCommand.Execute("mixed");
                            Check(vm.MixedPreset&&vm.ActiveMacro?.IsFormula==true&&vm.Optimize&&vm.Iteration&&vm.Accelerate,"Mixed preset");
                            vm.Thin=true;
                            Check(!vm.MixedPreset && vm.Optimize && vm.ActiveMacro?.IsFormula==true,"Custom settings");
                            vm.PresetCommand.Execute("pure");
                            if (!profileOnly)
                            {
                                await vm.RunCommand.ExecuteAsync(null);
                                await CheckIdle("xlsm pure selection",0,true);
                                Check(vm.LastReport!.Contains("公式提速与纯算统计"),"missing formula audit");
                            }
                            else
                            {
                                await vm.LoadAsync(path);
                                var t=Stopwatch.StartNew();
                                vm.ActiveMacro=vm.Macros.First(item=>!item.IsFormula && !item.HasLoop);
                                Check(vm.Cores==1 && vm.RecommendedCores==1 && vm.RecommendationReason.Contains("分片"),"serial macro selection");
                                vm.ActiveMacro=vm.Macros[0];
                                Check(vm.Cores==vm.RecommendedCores && vm.Cores>1,"restore high concurrency tier");
                                Console.WriteLine($"PASS cached selection changes {t.Elapsed.TotalMilliseconds:F2} ms");
                                vm.Cores=2;
                                vm.ActiveMacro=vm.Macros.First(item=>!item.IsFormula && !item.HasLoop);
                                await CheckIdle("recommendation",0,false);
                                Check(vm.RecommendedCores==1 && vm.Cores==1 && !vm.CanSelectCores,"serial lock after late scan");
                            }
                            string xlsx=Path.ChangeExtension(path,".xlsx");
                            Sample(xlsx);
                            await vm.LoadAsync(xlsx);
                            for(int i=0;i<50&&!vm.Preview.Contains("静态候选环路");i++)await Task.Delay(40);
                            Check(vm.PurePreset&&vm.ActiveMacro?.IsFormula==true&&vm.Preview.Contains("静态候选环路"),"pure xlsx preview");
                            Check(vm.Cores==vm.RecommendedCores && vm.WorkerHint.Contains("公式 1 "),"fresh profile defaults");
                            window.Width=1300;window.Height=908;
                            await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
                            Capture(window,"formulas");
                            vm.PresetCommand.Execute("macro");
                            Check(vm.ActiveMacro?.IsFormula==true && vm.Iteration && vm.Accelerate,"iteration without macro");
                        }
                        var closed = new TaskCompletionSource();
                        window.Closed += (_, _) => closed.TrySetResult();
                        window.Close();
                        await closed.Task.WaitAsync(TimeSpan.FromSeconds(10));
                        Console.WriteLine("PASS UI load, macro, loop, search or live run, close");
                        status = 0;
                    }
                    catch (Exception ex) { Console.Error.WriteLine(ex); }
                    finally
                    {
                        try { await vm.DisposeAsync(); }
                        finally
                        {
                            folder.Delete(true);
                            app.Shutdown();
                        }
                    }
                };
                app.Run(window);
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        return status;
    }

    private static void Sample(string path)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        const string source = """
            Sub 旧版报表()
                Worksheets("旧版输出").Range("B2") = 0
            End Sub
            Public Sub 批量利润测试()
                Dim i As Long
                ' 按保单年度计算目标收益率
                For i = 2 To 500
                    Worksheets("费用").Range("B2") = i
                    Application.Calculate
                    Application.Calculate
                    Application.Calculate: Application.Calculate
                    Call Application.Calculate()
                    Cells(i, 6).GoalSeek Goal:=0.05, ChangingCell:=Cells(i, 3)
                Next i
            End Sub
            Sub 更新现金流()
              ' Worksheets("已删除")
              s = "Sheets(""忽略"")"
              For i = 1 To 80
              Next i
            End Sub
            Sub 续期保费测算()
              Range("C2").GoalSeek 1, Range("A1")
            End Sub
            Sub 生成汇总表()
            End Sub
            Sub 测算退保成本()
            End Sub
            Sub 清空计算结果()
            End Sub
            """;
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Part(string name, string xml)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(xml);
        }
        bool pure=path.EndsWith(".xlsx");
        Part("xl/workbook.xml", $"<workbook><sheets><sheet name='费用' id='r1'/></sheets><calcPr iterate='{(pure?0:1)}' iterateCount='3000' iterateDelta='1E-7'/></workbook>");
        Part("xl/_rels/workbook.xml.rels","<Relationships><Relationship Id='r1' Type='test/worksheet' Target='worksheets/sheet1.xml'/></Relationships>");
        Part("xl/worksheets/sheet1.xml","<worksheet><sheetData><row r='1'><c r='A1'><f>1+1</f><v>5</v></c></row></sheetData></worksheet>");
        if(pure)return;
        Part("xl/drawings/vmlDrawing1.vml", "<root><FmlaMacro>[0]!批量利润测试</FmlaMacro></root>");
        Part("xl/drawings/drawing1.xml", "<root><shape macro='[0]!更新现金流'/></root>");
        using var dest = zip.CreateEntry("xl/vbaProject.bin").Open();
        dest.Write(ParserSmoke.Project(Encoding.GetEncoding(936), source));
    }

    private static void Capture(Window window, string name)
    {
        window.UpdateLayout();
        var root = (FrameworkElement)window.Content;
        var bitmap = new RenderTargetBitmap((int)root.ActualWidth + 40, (int)root.ActualHeight, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(window);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(bitmap));
        using var stream = File.Create(Path.Combine(AppContext.BaseDirectory, name + ".png"));
        png.Save(stream);
    }
}
