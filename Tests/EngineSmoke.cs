using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using Microsoft.Win32;

internal static class EngineSmoke
{
    private static readonly MacroTarget Target = new("Model", "Compute");
    private const string Code = """
        Option Explicit
        Public Sub Compute()
            Dim i As Long, n As Long
            Application.ScreenUpdating = True
            Range("A1").Value2 = 6
            Range("G1").Value2 = Abs(CInt(Application.EnableEvents))
            Dim buffer() As Variant
            ReDim buffer(1 To 7, 1 To 2) As Variant
            n = 1
            For i = 2 To 8
                Calculate
                Call Application.Calculate()
                Cells(i, 3).Value2 = i * 3
                Cells(i, 4).Value2 = Round(Range("A1").Value2, 6)
                Cells(i, 5).Value2 = n
                Cells(i, 6).Value2 = IIf(i = 3, "'=2+2", "'00" & i)
                buffer(n, 1) = i - 3
                buffer(n, 2) = ThisWorkbook.Name
                n = n + 1
            Next i
            Worksheets("Result").Range("M9:N15").Value2 = buffer
            Worksheets("Result").Range("P22").ClearContents
        End Sub
        Public Sub PartialRun()
            Dim i As Long
            For i = 1 To 6
                Calculate
                Cells(i, 8).Value2 = i
                If i = 1 Then AbortFixture
            Next i
        End Sub
        Private Sub AbortFixture()
            End
        End Sub
        Public Sub Controlled()
            Compute
        End Sub
        Public Sub Accumulate()
            Dim i As Long, total As Long
            For i = 1 To 7
                Application.Calculate
                total = total + i
            Next i
            Range("C1").Value2 = total
        End Sub
        """;

    private static void Check(bool ok, string message)
    {
        if (!ok) throw new InvalidOperationException(message);
    }

    public static void Offline()
    {
        RequiredSheetsSmoke.Offline();
        OutputPolicySmoke.Run();
        BufferedCheckpointSmoke.Offline();
        ZeroShardSmoke.Offline();
        SafetySmoke.Offline();
        SolverSmoke.Offline();
        CursorSmoke.Offline();
        static ShardPlan Plan(string source, string sub = "Compute")
        {
            var (_, subs) = VbaProjectInspector.Analyze(source, "Model", true, false);
            var project = new VbaProject(936, [new VbaModule("Model", "Model", 0, true, false, source, subs)]);
            return BlindShardExecutor.Plan(project, new MacroTarget("Model", sub), 2);
        }
        var plan = Plan(Code);
        Check(plan.Workers == 2, plan.Reason ?? "Shard plan");
        string code = VbaHotPatcher.Rewrite(Code, "Model", Target, plan);
        Check(code.Contains("For i = 2 To 8") && code.Contains("ReDim buffer(1 To 7, 1 To 2) As Variant") &&
              code.Contains("If ModTurboShard.OwnsStep() Then") &&
              code.IndexOf("End If", StringComparison.Ordinal) < code.IndexOf("n = n + 1", StringComparison.Ordinal), code);
        Check(!VbaHotPatcher.RewriteModule(Code, Target).Contains("OwnsStep"), "Serial gate");
        Check(Plan(Code, "Controlled").Workers == 2 && Plan(Code, "Accumulate").Workers == 1, "Call/state");
        const string lexical = """
            Sub Compute()
                Calculate
                Call Calculate()
                Application.Calculate
                Call Application.Calculate
                If ready Then Calculate: Call Calculate Else Calculate
                s = "a"" : Calculate" : Calculate ' Calculate
                Rem Calculate: Calculate
                ' Calculate
                CalculateBatch: Call CalculateEntry: x = Calculate
                sheet.Calculate: Calculate(1): CalculateFull: Calculate = 3
            End Sub
            """;
        string rewritten = VbaHotPatcher.RewriteModule(lexical, Target with { Accelerate = true });
        foreach (var (from,to) in new[] {
            ("If MsgBox(\"A, (B)\", vbYesNo + vbQuestion) = vbNo Then Exit Sub","If MsgBox(\"A, (B)\", vbYesNo + vbQuestion) = vbNo Then Exit Sub"),
            ("ans = VBA.MsgBox(Trim$(\"?\"), vbOKCancel) ' MsgBox(\"?\")","ans = VBA.MsgBox(Trim$(\"?\"), vbOKCancel) ' MsgBox(\"?\")"),
            ("ans = MsgBox(Buttons:=vbYesNo, Prompt:=\"vbOKCancel\")","ans = MsgBox(Buttons:=vbYesNo, Prompt:=\"vbOKCancel\")"),
            ("If x Then MsgBox \"hello\" Else x = 1","If x Then Debug.Assert True Else x = 1"),
            ("MsgBox \"hello\"","' suppressed MsgBox"),
            ("s = \"MsgBox(123)\" : Rem MsgBox \"hi\"","s = \"MsgBox(123)\" : Rem MsgBox \"hi\""),
            ("obj.MsgBox(\"X\")","obj.MsgBox(\"X\")")
        }) Check(VbaHotPatcher.SilencePrompts(from)==to,VbaHotPatcher.SilencePrompts(from));
        Check(Enumerable.Range(0,12).Select(i=>ShardVerification.Expected(476,12,i,[]))
            .SequenceEqual([40,40,40,40,40,40,40,40,39,39,39,39]),"Expected counts");
        Check(rewritten.Split("ModTurboSolver.TurboCalculate").Length - 1 == 8 &&
            rewritten.Contains("CalculateBatch: Call CalculateEntry: x = Calculate") &&
            rewritten.Contains("sheet.Calculate: Calculate(1): CalculateFull: Calculate = 3") &&
            rewritten.Contains("Rem Calculate: Calculate") && VbaHotPatcher.CalculateRuns(lexical).SequenceEqual([4, 2]), rewritten);
        foreach (string invoke in new[] { "Call Part()", "Part", "If flag Then Call Model.Part" })
        {
            string direct = $"Sub Compute()\n{invoke}\nEnd Sub\nPrivate Sub Part()\nFor i = 1 To 17\nCalculate\nCalculate\nNext\nEnd Sub";
            var child = Plan(direct);
            var edited = VbaHotPatcher.Rewrite(direct, "Model", Target with { Accelerate = true, FoldCalculate = true }, child);
            Check(child.Workers == 2 && child.LoopOwners.SetEquals(["Model.Part"]) &&
                edited.Contains("OwnsStep()") && edited.Split("TurboCalculate").Length == 2, edited);
        }
        Check(!Plan("Sub Compute()\nCalculateBatch\nCall CalculateEntry\n' Calculate\nEnd Sub").HasCalculate, "Prefix");
        const string caller = "Sub CalculateBatch()\n Call Runner.Batch\nEnd Sub";
        const string batch = """
            Sub Batch()
                Dim inputs(10) As String, other As Double
                Dim result(2,3) As Variant
                For i = 1 To 2
                    For j = 1 To 8
                        Calculate
                        result(i, 2) = inputs(j)
                        Cells(n, 1) = j
                        n = n + 1
                        processed = processed + 1
                        Call GetProgress(processed, total)
                        Application.StatusBar = processed
                    Next j
                Next i
            End Sub
            Private Sub GetProgress(ByVal done As Long, ByVal size As Long)
                Application.StatusBar = done & "/" & size
            End Sub
            """;
        static VbaModule Parse(string module, string text) => new(module, module, 0, true, false, text,
            VbaProjectInspector.Analyze(text, module, true, false).Item2);
        var graph = new VbaProject(936, [Parse("Model", caller), Parse("Runner", batch)]);
        var root = new MacroTarget("Model", "CalculateBatch", true);
        var chain = BlindShardExecutor.Plan(graph, root, 8);
        Check(chain.Workers == 8, chain.Reason ?? "No gate");
        string patched = VbaHotPatcher.Rewrite(batch, "Runner", root, chain);
        Check(patched.Split(".OwnsStep()").Length == 2 && patched.Contains(".CurrentStepOwned()") &&
            patched.IndexOf("processed = processed", StringComparison.Ordinal) < patched.IndexOf(".CurrentStepOwned()", StringComparison.Ordinal) &&
            patched.IndexOf(".CurrentStepOwned()", StringComparison.Ordinal) < patched.IndexOf("Call GetProgress", StringComparison.Ordinal), patched);
        Check(chain.Workers == 8 && patched.Contains("ModTurboSolver.TurboCalculate") &&
            patched.Contains("result(i, 2) = Empty") && patched.IndexOf("End If", StringComparison.Ordinal)
            < patched.IndexOf("n = n + 1", StringComparison.Ordinal), patched);
        var renamed = batch.Replace("GetProgress", "TickMeter");
        var tick = BlindShardExecutor.Plan(new VbaProject(936, [Parse("Model", caller), Parse("Runner", renamed)]), root, 8);
        Check(tick.Workers == 8 && tick.StatusCallbacks.Contains("TickMeter"), "Status callback relied on procedure name");
        var writes = batch.Replace("Application.StatusBar = done", "Cells(3, 4) = done");
        var unsafeCall = BlindShardExecutor.Plan(new VbaProject(936, [Parse("Model", caller), Parse("Runner", writes)]), root, 8);
        Check(unsafeCall.Workers == 1, "Non-status callback removed from skipped steps");
        var path = Path.GetTempFileName();
        try
        {
            File.WriteAllText(path, "23,4\r\n");
            Check(ExcelWorkerPool.TryReadProgress(path, out var steps, out var last) && steps == 23 && last == 4, "Progress");
            File.WriteAllText(path, "24,1");
            Check(!ExcelWorkerPool.TryReadProgress(path, out _, out _), "Partial progress");
        }
        finally { File.Delete(path); }
        Check(Plan("Sub Compute()\n Application.Calculate\nEnd Sub").Workers == 1, "No loop");
        Check(Plan("Sub Compute()\n For i = 1 To n: Application.Calculate: Next i\nEnd Sub").Workers == 1, "Inline loop");
        Check(Plan(Code.Replace("As Variant", "As Double")).Workers == 1, "Typed holes");
        const string nested = """
            Sub Compute()
            For i = 1 To 2
                For j = 1 To 9
                    Application.Calculate
                    For k = 1 To 20
                        output(j, k) = Cells(k, i).Value2
                    Next k
                Next j
            Next i
            End Sub
            """;
        var nestedPlan = Plan(nested);
        var guarded = VbaHotPatcher.Rewrite(nested, "Model", Target, nestedPlan).ReplaceLineEndings("\n");
        Check(nestedPlan.Workers == 2 && guarded.Contains("For j = 1 To 9\nIf ModTurboShard.OwnsStep() Then") &&
            guarded.Contains("Next k\nModTurboShard.CompleteStep\nEnd If\n    Next j"), guarded);
        Check(Plan(nested.Replace("For j", "Application.Calculate\nFor j")).Workers == 1, "Overlapping gates");
        Check(Plan("Sub Compute()\nFor i = 1 To 8\nCall CalcPart(i)\nNext i\nEnd Sub\nPrivate Sub CalcPart(i)\nApplication.Calculate\nEnd Sub").Workers == 2, "Child");
        var a = new Position(9, 13);
        var b = new Position(10, 13);
        var c = new Position(11, 13);
        var d = new Position(12, 13);
        var merged = DirtySheetOverlay.Merge([
            new() { ["X"] = new() { [a] = 0.0, [b] = null, [c] = null, [d] = false } },
            new() { ["X"] = new() { [a] = null, [b] = 0.0, [c] = null } }
        ]);
        Check(merged["X"][a] is 0.0 && merged["X"][b] is 0.0 && merged["X"][c] == null &&
            merged["X"][d] is false && DirtySheetOverlay.Blocks(merged["X"]).Single().Values.Length == 4, "Merge");
        Console.WriteLine("PASS loop gates, direct calls, fallback, sparse coordinates, zero and Empty");
    }

    public static async Task ExcelAsync()
    {
        var folder = Directory.CreateTempSubdirectory("ExcelTurboEngineTest-");
        string source = Path.Combine(folder.FullName, "测试.xlsm");
        string version = VbomRegistryScope.DetectOfficeVersion();
        string security = $@"HKEY_CURRENT_USER\Software\Microsoft\Office\{version}\Excel\Security";
        object? original = Registry.GetValue(security, "AccessVBOM", null);
        try
        {
            using (var sta = new StaComThread()) await sta.InvokeAsync(() => CreateFixture(source));
            var hash = SHA256.HashData(File.ReadAllBytes(source));
            await using (var pool = new ExcelWorkerPool(2, Console.WriteLine))
            {
                using var editor = File.Open(source, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
                await pool.ResizeAsync(2);
                Check(pool.ReadyCount == 0, "Resize started Excel");
                Verify(await pool.RunSingleAsync(source, Target), false);
                Verify(await pool.RunAsync(source, Target), true);
                Verify(await pool.RunAsync(source, new MacroTarget("Model", "Controlled")), true);
                string singleCell = await pool.RunAsync(source, new MacroTarget("Model", "Accumulate"));
                using var zip = ZipFile.OpenRead(singleCell);
                using var stream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
                var worksheet = XElement.Load(stream);
                XNamespace ns = worksheet.Name.Namespace;
                Check(worksheet.Descendants(ns + "c").Single(c => (string?)c.Attribute("r") == "C1")
                    .Element(ns + "v")?.Value == "28", "Stateful serial fallback failed");
                Console.WriteLine("PASS stateful fallback");
                string partial = await pool.RunAsync(source, new MacroTarget("Model", "PartialRun", true,
                    Iteration:new IterationSettings(true,100,1E-10)));
                Check(pool.Audit.Errors.ContainsKey(1) && pool.Audit.Finished == 1 && partial.Contains("_含部分异常"), "Isolation");
                using var recovered = ZipFile.OpenRead(partial);
                using var values = recovered.GetEntry("xl/worksheets/sheet1.xml")!.Open();
                var map = XElement.Load(values).Descendants(ns+"c").ToDictionary(c=>(string)c.Attribute("r")!,c=>c.Element(ns+"v")?.Value);
                Check(map["H1"]=="1" && map["H2"]=="2" && map["H4"]=="4" && map["H6"]=="6" &&
                    map.GetValueOrDefault("H3")=="3" && map.GetValueOrDefault("H5")=="5", "Partial writes not salvaged");
                Console.WriteLine("PASS failed worker recovered H1, peer finished H2 H4 H6");
            }
            Check(hash.SequenceEqual(SHA256.HashData(File.ReadAllBytes(source))), "Source changed");
            Console.WriteLine("PASS live Excel single, blind shards, nested calls, clean output and source hash");
        }
        finally
        {
            folder.Delete(true);
            Check(Equals(original, Registry.GetValue(security, "AccessVBOM", null)), "AccessVBOM changed");
            Console.WriteLine("PASS AccessVBOM restored");
        }
    }

    internal static async Task LifecycleAsync(int count)
    {
        var folder = Directory.CreateTempSubdirectory("TurboLifecycle-");
        var handles = new System.Collections.Concurrent.ConcurrentBag<System.Diagnostics.Process>();
        try
        {
            string source = Path.Combine(folder.FullName,"Cold.xlsm");
            using (var sta = new StaComThread()) await sta.InvokeAsync(()=>CreateFixture(source));
            bool publishedEarly = false, forced = false;
            var phases = new System.Collections.Concurrent.ConcurrentQueue<double>();
            await using var pool = new ExcelWorkerPool(count,line =>
            {
                Console.WriteLine($"{DateTime.Now:HH:mm:ss.fff} {line}");
                if (line.StartsWith("Excel PID "))
                {
                    var p = System.Diagnostics.Process.GetProcessById(int.Parse(line.Split(' ')[2]));
                    _ = p.SafeHandle;
                    handles.Add(p);
                }
                if (line.Contains("正在终止该 Worker")) forced = true;
                if (line.StartsWith("已输出 ") && handles.Any(p=>!p.HasExited)) publishedEarly = true;
            });
            await pool.ResizeAsync(count);
            Check(pool.ReadyCount == 0 && handles.IsEmpty,"Idle Excel");
            pool.Progress += (_,percent,_) => phases.Enqueue(percent);
            string output = await pool.RunAsync(source, Target);
            await Task.Delay(1000);
            Check(!publishedEarly && handles.Count == count && handles.All(p=>p.HasExited) && pool.ReadyCount == 0,"Orphan after completion");
            using (File.Open(output,FileMode.Open,FileAccess.ReadWrite,FileShare.None)) { }
            Check(!forced,"At least one Worker required a forced exit");
            Check(phases.SequenceEqual(phases.Order()) && phases.Contains(90) && phases.Last()==99,
                "Progress did not advance through finalization: " + string.Join(", ",phases));
            Verify(output, true, count);
            Console.WriteLine($"PASS {count} workers exited before publication, exclusive access +1s");
            pool.Progress += (_,percent,_) => { if(percent == 8) throw new InvalidOperationException("Injected failure"); };
            try { await pool.RunSingleAsync(source,Target); throw new InvalidOperationException("Fault not injected"); }
            catch (InvalidOperationException ex) when (ex.Message == "Injected failure") { }
            await Task.Delay(1000);
            Check(pool.ReadyCount == 0 && handles.Count == count+1 && handles.All(p=>p.HasExited), "Orphan after failure");
            Console.WriteLine("PASS fault +1s, alive 0");
        }
        finally
        {
            foreach(var handle in handles) handle.Dispose();
            folder.Delete(true);
        }
    }

    internal static void CreateFixture(string path, int solverCase = 0, string extra = "")
    {
        using var job = new JobObjectManager();
        using var dialogs = new DialogInterceptor(Console.WriteLine);
        using var access = new VbomRegistryScope();
        using var com = new ComScope();
        var start = DateTime.UtcNow;
        dynamic app = com.Keep(Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application", true)!)!);
        nint hwnd = (nint)(int)app.Hwnd;
        using var excel = System.Diagnostics.Process.GetProcessById(JobObjectManager.GetProcessIdFromWindow(hwnd));
        Check(!(bool)app.Visible && !(bool)app.UserControl && excel.StartTime.ToUniversalTime() >= start.AddMilliseconds(-100),
            "Not a fresh Excel instance.");
        dialogs.AddProcess(job.AssignWindow(hwnd));
        try
        {
            app.DisplayAlerts = false;
            app.EnableEvents = false;
            dynamic books = com.Keep(app.Workbooks);
            dynamic book = com.Keep(books.Add(-4167));
            dynamic sheet = com.Keep(book.ActiveSheet);
            sheet.Name = "Data";
            if (solverCase != 0)
            {
                SolverSmoke.Create((object)app, (object)book, (object)sheet, com, solverCase);
                book.SaveAs(path, 52);
                book.Close(false);
                return;
            }
            app.Calculation = -4105;
            app.Iteration = true;
            app.MaxIterations = 3000;
            app.MaxChange = 1E-7;
            com.Keep(sheet.Range["A1"]).Value2 = 1;
            com.Keep(sheet.Range["B1"]).Formula = "=A1^2";
            com.Keep(sheet.Range["C2"]).NumberFormat = "0.00";
            dynamic shapes = com.Keep(sheet.Shapes);
            com.Keep(shapes.AddShape(1, 300, 50, 30, 20));
            dynamic button = com.Keep(shapes.AddFormControl(0, 300, 90, 60, 20));
            button.Name = "RunButton";
            button.OnAction = "Compute";
            com.Keep(sheet.Range["J1:K4"]).Value2 = new object[,]
            {
                { "Category", "Amount" }, { "A", 1 }, { "B", 2 }, { "B", 3 }
            };
            dynamic caches = com.Keep(book.PivotCaches());
            dynamic cache = com.Keep(caches.Create(1, "Data!R1C10:R4C11"));
            dynamic pivot = com.Keep(cache.CreatePivotTable("Data!R10C10", "ResultPivot"));
            dynamic category = com.Keep(pivot.PivotFields("Category"));
            category.Orientation = 1;
            dynamic pages = com.Keep(book.Worksheets);
            dynamic second = com.Keep(pages.Add(After: sheet));
            second.Name = "Result";
            com.Keep(second.Range["B2"]).Formula = "=SUM(Data!C2:C8)";
            com.Keep(second.Range["M9:N15"]).Value2 = 93;
            com.Keep(second.Range["P22"]).Value2 = 9;
            sheet.Activate();
            dynamic project = com.Keep(book.VBProject);
            dynamic components = com.Keep(project.VBComponents);
            dynamic component = com.Keep(components.Add(1));
            component.Name = "Model";
            string code = path.EndsWith(".xlsb") ? Code.Replace("Application.ScreenUpdating = True",
                "Application.ScreenUpdating = True\n    MsgBox \"批次验算 42\"") : Code;
            if (path.EndsWith(".xlsb"))
                code += "\nPublic Sub SlowTest()\n    Dim i As Long\n    For i = 1 To 2\n" +
                    "        Application.Calculate\n        Application.Wait Now + TimeSerial(0, 0, 30)\n" +
                    "        Cells(i, 3).Value2 = i\n    Next i\nEnd Sub\n";
            com.Keep(component.CodeModule).AddFromString((code+"\n"+extra).ReplaceLineEndings("\r\n"));
            book.SaveAs(path, path.EndsWith(".xlsb") ? 50 : 52);
            book.Close(false);
            Console.WriteLine("PASS disposable xlsm created");
        }
        finally { app.Quit(); }
    }

    internal static void Verify(string path, bool parallel, int workers = 2)
    {
        if(Path.GetExtension(path)==".xlsb")
        {
            using var sta=new StaComThread();
            sta.InvokeAsync(()=>FormulaSmoke.VerifyBinary(path,workers)).GetAwaiter().GetResult();
            return;
        }
        var project = VbaProjectInspector.Inspect(path);
        Check(project.Modules.All(m => m.Name != VbaHotPatcher.ModuleName) &&
            project.Modules.Single(m => m.Name == "Model").Source.Contains("ScreenUpdating = True"), "Patch leaked");
        using var zip = ZipFile.OpenRead(path);
        using var stream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var sheet = XElement.Load(stream);
        XNamespace ns = sheet.Name.Namespace;
        var cells = sheet.Descendants(ns + "c").ToDictionary(c => (string)c.Attribute("r")!);
        double Number(string address) => double.Parse(cells[address].Element(ns + "v")!.Value, CultureInfo.InvariantCulture);
        Check(cells["B1"].Element(ns + "f")!.Value == "A1^2" && cells["C2"].Attribute("s") != null &&
              sheet.Element(ns + "drawing") != null, "Formula, format or shape lost");
        using var pivot = zip.GetEntry("xl/pivotTables/pivotTable1.xml")!.Open();
        using var vml = zip.Entries.First(e => e.FullName.EndsWith(".vml")).Open();
        Check((string?)XElement.Load(pivot).Attribute("name") == "ResultPivot" &&
              XElement.Load(vml).Descendants().Any(e => e.Name.LocalName == "FmlaMacro" &&
              e.Value.Contains("Compute")), "Pivot or form button lost");
        using var strings = zip.GetEntry("xl/sharedStrings.xml")!.Open();
        var texts = XElement.Load(strings).Elements(ns + "si").Select(si => si.Value).ToArray();
        if (parallel)
        {
            using var workbookXml = zip.GetEntry("xl/workbook.xml")!.Open();
            var calc = XElement.Load(workbookXml).Element(ns + "calcPr")!;
            Check(((string?)calc.Attribute("calcMode") ?? "auto") == "auto"
                && (bool?)calc.Attribute("iterate") == true && (int?)calc.Attribute("iterateCount") == 3000
                && (double?)calc.Attribute("iterateDelta") == 1E-7, "Original calculation options lost");
            Check(Number("A1") == 6, "Shared input not propagated");
        }
        Check(Number("G1") == (parallel && workers == 1 ? 1 : 0), "Event switch");
        for (int i = 2; i <= 8; i++)
        {
            Check(Number($"C{i}") == i * 3 && Number($"D{i}") == 6 &&
                Number($"E{i}") == (i - 1), $"Incorrect result at row {i}");
            var text = cells[$"F{i}"];
            Check(text.Element(ns + "f") == null && (string?)text.Attribute("t") == "s" &&
                texts[(int)Number($"F{i}")] == (i == 3 ? "=2+2" : $"00{i}"), $"Text converted: {text}");
        }
        using var second = zip.GetEntry("xl/worksheets/sheet2.xml")!.Open();
        var output = XElement.Load(second).Descendants(ns + "c").ToDictionary(c => (string)c.Attribute("r")!);
        Check((double)output["B2"].Element(ns + "v")! == 105 && Number("B1") == 36, "Stale result formula caches");
        for (int row = 9; row <= 15; row++)
        {
            Check((double)output[$"M{row}"].Element(ns + "v")! == row - 10, $"Array slot M{row}");
            var owner = texts[(int)output[$"N{row}"].Element(ns + "v")!];
            Check(owner == (parallel && workers > 1 ? $"shard_{(row-9)%workers}_attempt_0.xlsb" : "worker_0.xlsb"), owner);
        }
        Check(!output.ContainsKey("P22") || output["P22"].Element(ns + "v") == null, "ClearContents lost");
        Console.WriteLine($"PASS row-level check, parallel={parallel}");
    }
}
