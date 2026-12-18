using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;
using static ExcelTurboRunner.Core.Solver.FormulaReferenceParser;

internal static class SolverSmoke
{
    private static void Check(bool condition, string text)
    {
        if (!condition) throw new InvalidOperationException(text);
    }

    public static void Offline()
    {
        Check(HybridCycleDetector.SmoothOuterRound("""=roundup(IF(A1=",)",'A,''B'!C1,SUM(2,3)),1+1)""")
            == """=IF(A1=",)",'A,''B'!C1,SUM(2,3))""", "Escaped ROUND arguments");
        Check(HybridCycleDetector.SmoothOuterRound("=ROUNDDOWN(SUM({1,2},ROUND(B2,1)),0)") ==
            "=SUM({1,2},ROUND(B2,1))", "Peel only one layer");
        foreach (string invalid in new[] { "=ROUND(A1,0)+SUM(B1)", "=ROUND(A1,2)+1", "=ROUND(A1)", "=ROUND(,0)",
                     "=ROUND(B1,)", "=ROUND((A1,0)", "=ROUND(A1,1,2)", "=ROUND(A1,2))", "=MROUND(A1,2)", "=1+ROUND(A1,2)" })
            Check(HybridCycleDetector.SmoothOuterRound(invalid) == null, invalid);
        foreach (var (residual, tier) in new[] { (1.164E-10, "1E-9"), (2.328E-10, "1E-9"), (4.5E-9, "1E-8"),
            (1E-9,"1E-9"), (Math.BitIncrement(1E-9),"1E-8"), (1E-10,"≤ 1E-10") })
            Check(new SceneResult(1,1,1,1E-10,residual,"A1",1,0,false).Tier == tier, "Tier boundary");
        var weighted = SolverStatistics.Combine([
            SolverStatistics.Read(new object[] { 3, 3, 15, 8, 0, 0, 0, 0, 0, 0, 0, 65, 1E-12, 0 }),
            SolverStatistics.Read(new object[] { 4, 1, 45, 45, 1, 1, 9, 0, 0, 0, 0, 65, 2E-11, 0 })]);
        Check(weighted.MaxFinalResidual == 2E-11 && weighted.Verification().Contains("未通过"), "Maximum residual");
        Check(weighted.Summary().Contains("平均 15.0 步收敛 | 峰值 45 步") &&
            weighted.Summary().Contains("原生尝试 1 次 | 降级保留 3 次"), "Weighted solver summary");
        string moved = QualifyLocalReferences("""=SUM(A1:$B$5,D:D,1:4,'A B'!C5,E$2,$F5,LOG10(G1),"A1",'O''X'!A1)""", "O'X");
        Check(moved == """=SUM('O''X'!A1:$B$5,'O''X'!D:D,'O''X'!1:4,'A B'!C5,'O''X'!E$2,'O''X'!$F5,LOG10('O''X'!G1),"A1",'O''X'!A1)""", moved);
        string shifted = TranslateShared("=$A1+B$2+$C$3+'A B'!D1:E4+LOG10(F7)", 2, 1);
        Check(shifted == "=$A3+C$2+$C$3+'A B'!E3:F6+LOG10(G9)", shifted);
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            string path = Path.Combine(folder.FullName, "graph.xlsm");
            using (var archive = ZipFile.Open(path, ZipArchiveMode.Create))
            {
                void Add(string part, string xml)
                {
                    using var writer = new StreamWriter(archive.CreateEntry("xl/" + part).Open());
                    writer.Write(xml);
                }
                Add("workbook.xml", """
                  <workbook xmlns:r="urn:rel"><sheets><sheet name="A B" r:id="a"/><sheet name="成本" r:id="b"/></sheets>
                  <definedNames><definedName name="link">成本!$A$1</definedName>
                  <definedName name="via" localSheetId="0">link</definedName></definedNames></workbook>
                  """);
                Add("_rels/workbook.xml.rels", """
                  <Relationships><Relationship Id="a" Type="x/worksheet" Target="worksheets/s.xml"/>
                  <Relationship Id="b" Type="x/worksheet" Target="/xl/worksheets/t.xml"/></Relationships>
                  """);
                Add("worksheets/s.xml", """
                  <worksheet><row r="1"><c r="A1"><f>via+B1</f></c>
                  <c r="B1"><f t="shared" si="1">OFFSET(A1,0,0)</f></c></row>
                  <row r="2"><c r="A2"><f>INDIRECT("B2")+A2</f></c><c r="B2"><f t="shared" si="1"/></c></row></worksheet>
                  """);
                Add("worksheets/t.xml","<worksheet><row><c r='A1'><f>SUM('A B'!A1:B1)</f></c></row></worksheet>");
            }
            using var writerLock = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
            var graph = HybridCycleDetector.Analyze(path);
            Check(graph.Formulas[new CellId("A B", 2, 2)] == "OFFSET(A2,0,0)", "Shared formula translation");
            Check(graph.Cycles.Count == 2 && graph.Cycles.Single(c => c.Count == 3).First().Weight == 4 &&
                graph.DynamicCells.Count == 3, "SCC, scoped names, ranges, dynamic references");
        }
        finally { folder.Delete(true); }
        const string sample = """
            Sub Compute()
                Application.Calculate
                Call Application.Calculate()
                Application. _
                    Calculate
                If ok Then Application.Calculate: Application.Calculate Else Application.Calculate
                ' Application.Calculate
                s = "Application.Calculate"
                Rem Application.Calculate
                Application.CalculateFull
                Range("A1").GoalSeek 0, Range("B1")
            End Sub
            Sub Other()
                Application.Calculate
            End Sub
            """;
        var target = new MacroTarget("Model", "Compute", true, FoldCalculate: true);
        string code = VbaHotPatcher.RewriteModule(sample, target);
        Check(code.Split("ModTurboSolver.TurboCalculate").Length == 4 &&
            code.Contains("Else ModTurboSolver.TurboCalculate") && code.Contains("Application.CalculateFull") &&
            code.Contains("' Application.Calculate") && code.Contains("\"Application.Calculate\"") &&
            code.Contains(".GoalSeek 0,") && code.Contains("Sub Other()\n    Application.Calculate"), code);
        Console.WriteLine("PASS A1 qualification, shared formulas, names, Tarjan, Calculate replacement");
    }

    internal static void Create(object application, object workbook, object worksheet, ComScope com, int scenario)
    {
        dynamic app = application, sheet = worksheet, book = workbook;
        app.Iteration = true;
        app.MaxIterations = 500;
        app.MaxChange = 1E-10;
        sheet.Name = "O'X";
        com.Keep(sheet.Range["B1"]).Value2 = 2;
        com.Keep(sheet.Range["A1"]).Formula = scenario switch
        {
            17 => "=IF(B1>5,(A1+B1)/2,0)",
            3 => "=IF(A1<0.5,1,0)",
            4 => "=A2/2",
            // Aitken predicts zero. Reject that jump, take two plain steps and cross the branch after 35 steps.
            6 => "=IF(B1=2,1+0*A1,IF(A1<1E-6,1,IF(A1<0.1,0.08,0.9*A1)))",
            7 => "=IF(B1=2,1+0*A1,IF(A1<1E-6,1,0.9*A1))",
            8 or 20 => "=IF(A1<500000,1000000,A1+IF(B1=2,0,0.00005))",
            9 => "=IF(A1<500000,1000000,A1+IF(B1=2,0,5E-9))",
            13 => "=ROUND(0.8-A1,0)",
            14 => "=IF(A1<500,1000,A1+IF(B1=2,0,1E-9))",
            15 => "=ROUND(0.2+A1/2,0)",
            16 => "=ROUNDUP(MAX(0,0.8-A1),0)",
            10 => "=IF(B1=2,0*A1,A1+1E-9)",
            11 => "=IF(B1=2,0*A1,A1*0.999999+1.001E-10)",
            12 => "=IF(B1=2,0*A1,A1*0.999999+1.0001015E-10)",
            _ => "=(A1+$B$1)/2"
        };
        com.Keep(sheet.Range["B2"]).Formula = "=3*A1+7";
        if (scenario == 2) com.Keep(sheet.Range["A2"]).Formula = "=(A2+A1+B1)/2";
        if (scenario == 9) com.Keep(sheet.Range["A2"]).Formula = "=IF(B1=2,0*A2,(A2+4E-9)/2)";
        if (scenario == 12) com.Keep(sheet.Range["A2"]).Formula = "=IF(B1=2,0*A2,A2*0.999999+1.0001015E-10)";
        if (scenario == 4)
        {
            com.Keep(sheet.Range["A2"]).Formula = "=(A1+A3+B1)/2";
            com.Keep(sheet.Range["A3"]).Formula = "=A2/2";
        }
        if (scenario == 21)
        {
            var constants = new object[5,4];
            for (int r = 0; r < 5; r++)
            for (int c = 0; c < 4; c++) constants[r,c] = 12+r+c;
            com.Keep(sheet.Range["L5:O9"]).Value2 = constants;
            com.Keep(sheet.Range["G5:J9"]).FormulaR1C1 = "=(RC+RC[5])/2";
        }
        if (scenario == 5) com.Keep(sheet.Range["A2:A65"]).FormulaR1C1 = "=(RC+1)/2";
        if (scenario is 18 or 19) com.Keep(sheet.Range[scenario == 18 ? "A2:A300" : "A2:A301"]).FormulaR1C1 = "=(RC+1)/2";
        dynamic project = com.Keep(book.VBProject);
        dynamic modules = com.Keep(project.VBComponents);
        dynamic module = com.Keep(modules.Add(1));
        module.Name = "Model";
        com.Keep(module.CodeModule).AddFromString("""
            Public Sub Compute()
                Range("B1").Value2 = 10
                Application.Calculate
                Application.Calculate
                Range("C1").Value2 = Range("A1").Value2
                Range("F1").Value2 = Range("J9").Value2
                Range("E1").Value2 = Range("B2").Value2
                Range("C2").Value2 = Range("A2").Value2
                Range("D1").Value2 = Abs(CInt(Range("A1").HasFormula))
                Range("D2").Value2 = Abs(CInt(Range("A2").HasFormula))
            End Sub
            """.ReplaceLineEndings("\n").Replace("Application.Calculate\n    Application.Calculate",
                scenario == 20 ? "Application.Calculate\n    Range(\"B1\").Value2 = 2\n    Application.Calculate" :
                    "Application.Calculate\n    Application.Calculate").ReplaceLineEndings("\r\n"));
    }

    internal static async Task Probe(string source, string module, string procedure)
    {
        var folder = Directory.CreateTempSubdirectory("TurboProbe-");
        using var limit = new CancellationTokenSource(TimeSpan.FromMinutes(25));
        using var job = new JobObjectManager();
        using var dialogs = new DialogInterceptor(Console.WriteLine);
        try
        {
            string copy = Path.Combine(folder.FullName, "input.xlsm");
            WorkbookSource.CreateSnapshot(source, copy, null, limit.Token);
            var project = VbaProjectInspector.Inspect(copy);
            var graph = FormulaGraph.Read(copy, limit.Token);
            Console.WriteLine($"Tarjan SCC={graph.Cycles.Count} nodes={graph.Cycles.Sum(c => c.Count)} dynamic={graph.DynamicCells.Count}");
            var target = new MacroTarget(module, procedure, true, FoldCalculate: true,
                Iteration: new IterationSettings(true, 3000, 1E-10));
            var plan = BlindShardExecutor.Plan(project, target, 8);
            Check(plan.HasCalculate, "Missing Calculate");
            await using var worker = new ExcelWorker(job, dialogs, Console.WriteLine);
            await worker.StartAsync(limit.Token);
            string path = Path.Combine(folder.FullName, "master.xlsb");
            var master = await worker.PrepareAsync(copy, path, target, plan.Workers, graph, limit.Token, project);
            using var zip = ZipFile.OpenRead(path);
            using var stream = zip.GetEntry("xl/workbook.bin")!.Open();
            using var bytes = new MemoryStream();
            stream.CopyTo(bytes);
            byte[] data = bytes.ToArray();
            bool shadow = data.AsSpan().IndexOf(System.Text.Encoding.Unicode.GetBytes(HybridCycleDetector.ShadowName)) >= 0;
            Console.WriteLine($"MASTER __TurboShadow={shadow} module={master.Solver != null}");
            Check(shadow, "No shadow in saved master");
        }
        finally { folder.Delete(true); }
    }

    public static async Task Live(params int[] selection)
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            using var sta = new StaComThread();
            var log = new System.Collections.Concurrent.ConcurrentQueue<string>();
            await using var pool = new ExcelWorkerPool(1, line => { log.Enqueue(line); Console.WriteLine(line); });
            foreach (int test in selection.Length > 0 ? selection : new[] { 20, 21, 17, 1, 2, 5, 13, 16, 15, 3, 8, 9, 10, 14, 4, 6, 7, 11, 12, 18, 19 })
            {
                log.Clear();
                string path = Path.Combine(folder.FullName, $"matrix{test}.xlsm");
                await sta.InvokeAsync(() => EngineSmoke.CreateFixture(path, test));
                string result;
                try
                {
                    result = await pool.RunSingleAsync(path, new MacroTarget("Model", "Compute", true,
                        FoldCalculate: test != 6, Iteration: new IterationSettings(true, test == 3 ? 501 : 500, 1E-10)));
                }
                catch (NotSupportedException e) when (test == 19 && e.Message.Contains("超过 300"))
                {
                    Check(!folder.GetFiles("matrix19_*.xlsm").Any(), "Published a partial tear set");
                    Console.WriteLine("PASS strict stop at 301");
                    continue;
                }
                Check(pool.Audit.Errors.IsEmpty, "Unexpected Worker failure");
                if (test is 7 or 8 or 10 or 14)
                {
                    var scene = pool.Audit.Scenes.Single();
                    Check(scene.Degraded && scene.Steps <= 100 && scene.Native == (scene.Residual > 1E-6), $"Retention {test}");
                    Check(File.Exists(result), "Lost degraded result");
                    Console.WriteLine($"PASS retained {test} {scene.Tier}");
                }
                if (test == 9)
                {
                    var mixed = pool.Audit.Scenes.Single();
                    Check(!mixed.Degraded && mixed.Residual > 1E-10 && mixed.ToleranceRatio <= 1, "Mixed-scale tolerance");
                }
                using var zip = ZipFile.OpenRead(result);
                using var input = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
                var sheet = XElement.Load(input);
                XNamespace ns = sheet.Name.Namespace;
                var cells = sheet.Descendants(ns + "c").ToDictionary(c => (string)c.Attribute("r")!);
                double Value(string id) => double.Parse(cells[id].Element(ns + "v")!.Value, CultureInfo.InvariantCulture);
                using var index=zip.GetEntry("xl/workbook.xml")!.Open();
                var titles=XElement.Load(index).Descendants(ns+"sheet").Select(el=>(string)el.Attribute("name")!).ToArray();
                bool issues=pool.Audit.Scenes.Any(x=>x.Degraded);
                Check(cells["A1"].Element(ns+"f")!=null &&
                    titles.SequenceEqual(issues?new[]{"O'X","计算审计"}:new[]{"O'X"}) &&
                    zip.Entries.Count(p=>p.FullName.StartsWith("xl/worksheets/sheet")&&p.FullName.EndsWith(".xml"))==titles.Length,
                    "Unexpected sheets or lost formula: "+string.Join(",",titles));
                Console.WriteLine($"Case {test} value={Value("C1")} native={Value("D1")}");
                Check(Value("D1") == (test == 4 ? 1 : 0), $"Incorrect fallback {test}");
                if (test == 17) Check(log.Any(x => x.Contains("-> __TurboShadow!A1")) && Math.Abs(Value("C1")-10) <= 1E-9, "Lazy cycle");
                if (test == 5) Check(log.Any(x => x.Contains("循环锚点数量: 65")), "65 drivers");
                if (test == 18) Check(log.Any(x => x.Contains("循环锚点数量: 300") && x.Contains("全部调用通过逐锚点混合容差验证")), "300 drivers");
                Check(test != 19, "Exceeded 300 drivers");
                string summary = log.SingleOrDefault(line => line.StartsWith("[外推求解统计]")) ?? "";
                Check(summary.Contains($"共求解 {(test is 6 or 20 ? 2 : 1)} 次"), $"Call count {test}");
                if (test == 20)
                {
                    var records = pool.Audit.Scenes.ToArray();
                    Check(records.Length == 2 && records[0].Native && records[0].Degraded &&
                        !records[1].Native && records[1].Residual == 0, "Native recovery leaked to later scene");
                }
                if (test == 21) Check(Math.Abs(Value("F1") - 19) <= 1E-10, "Rectangular block alignment");
                if (test == 4) Check(Value("D2") == 0 && Math.Abs(Value("C2") - 10) < 1E-7, "SCC hub");
                if (test is 3 or 13 or 16)
                {
                    Check(summary.Contains("周期裁决 1 次（最长周期 2") && summary.Contains("原生尝试 1 次") &&
                        summary.Contains("降级保留 1 次") && summary.Contains("收敛 0 次"), "Orbit statistics");
                    var match = System.Text.RegularExpressions.Regex.Match(summary, @"最多 (\d+) 步");
                    Check(match.Success && int.Parse(match.Groups[1].Value) <= 15, "Orbit step budget");
                    Check(Value("E1") == 3 * Value("C1") + 7, "Downstream not synchronized");
                    if (test is 13 or 16) Check(pool.Audit.Scenes.Single().Degraded && log.Any(l => l.Contains("外层取整平滑")), "Smooth tie");
                }
                if (test == 15) Check(summary.Contains("收敛 1 次") && Value("C1") == 0, "Snap closure");
                if (test == 5) Check(Enumerable.Range(1, 65).All(i => cells[$"A{i}"].Element(ns + "f") != null),
                    "Lost formulas on cap");
                if (test < 3) Check(Math.Abs(Value("C1") - 10) < 1E-7, "incorrect fixed point");
                if (test == 2) Check(Value("D2") == 0 && Math.Abs(Value("C2") - 20) < 1E-7, "Anderson");
                if (test == 6) Check((summary.Contains("峰值 46 步") || summary.Contains("峰值 47 步")) &&
                    Math.Abs(Value("C1") - 0.08) < 1E-10, "Late convergence");
                if (test is 11 or 12) Check(summary.Contains("峰值 3 步") && Value("C1") > 1E-8,
                    $"Tiny {(test == 11 ? "Aitken denominator" : "Anderson pivot")}");
            }
        }
        finally { folder.Delete(true); }
        Console.WriteLine("PASS live xlsb solver, lazy probe, residuals and retention");
    }
}
