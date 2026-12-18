using System.IO;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

internal static class CursorSmoke
{
    static void Check(bool valid, string error)
    {
        if (!valid) throw new InvalidDataException(error);
    }

    static void Inject(ComScope com, dynamic book, string name, string code)
    {
        dynamic component = com.Keep(com.Keep(com.Keep(book.VBProject).VBComponents).Add(1));
        component.Name = name;
        com.Keep(component.CodeModule).AddFromString(code.ReplaceLineEndings("\r\n"));
    }

    // Force only the fallback path so Aitken cannot solve this affine example first.
    static void Native(string path) => FormulaSmoke.Excel((instance, com) =>
    {
        dynamic app = instance;
        dynamic book = com.Keep(com.Keep(app.Workbooks).Add(-4167));
        app.Calculation = -4135;
        app.MaxIterations = 100;
        app.MaxChange = 0.0001;
        app.Iteration = false;
        dynamic sheets = com.Keep(book.Worksheets);
        dynamic driver = com.Keep(sheets.Item[1]);
        driver.Name = "Driver";
        dynamic shadow = com.Keep(sheets.Add());
        shadow.Name = "__TurboShadow";
        dynamic x = com.Keep(driver.Range["A1"]);
        x.Value2 = 1;
        const string formula = "=A1*0.98+1", qualified = "='Driver'!A1*0.98+1";
        dynamic truth = com.Keep(shadow.Range["A1"]), backup = com.Keep(shadow.Range["D1"]);
        truth.Formula = qualified;
        backup.NumberFormat = "@";
        backup.Value2 = formula;
        const int replay = 17;
        var module = FixedPointAccelerator.GenerateModule([new TearCellInfo(new("Driver",1,1), formula, qualified, 1, 1, 1, false)],
            100,1E-10,originalMaxIterations:replay);
        Inject(com, book, FixedPointAccelerator.ModuleName, module + "\n" + """
            Public Function ForceNative() As Double
                IndexBlocks
                bestRaw = 1E+308
                bestRatio = 1E+308
                Application.Calculate
                ForceNative = TrueResidual()
                TryNative
                Transfer bestX, True
                Application.Calculate
                ForceNative = TrueResidual()
            End Function
            Public Sub AddSecondAnchor()
                n = 2
                Set driver(2) = driver(1).Offset(1, 0)
                ' The two-component fixture starts a new model with a different first seed.
                templateX(1) = driver(1).Value2
                templateX(2) = driver(2).Value2
                IndexBlocks
            End Sub
            Public Function CheckSpans() As Boolean
                Dim a(1 To capacity) As Double, k As Long, length As Variant
                n = 8
                For k = 2 To n
                    Set driver(k) = driver(1).Offset((k - 1) Mod 4, (k - 1) \ 4)
                Next k
                IndexBlocks
                Transfer a, True
                For Each length In Array(3, 3, 2, 1, 2, 4)
                    For k = 1 To length
                        a(k) = a(k) + k
                    Next k
                    a(6) = a(6) - 2
                    a(7) = a(7) + 2
                    a(8) = 1E-16
                    Transfer a, True, False, True
                    If a(8) <> 0 Then Exit Function
                    For k = 1 To n
                        If driver(k).Value2 <> a(k) Then Exit Function
                    Next k
                Next length
                CheckSpans = True
            End Function
            """);
        book.SaveAs(path,52);
        var log = new List<string>();
        string prefix = "'" + book.Name + "'!ModTurboSolver.";
        var observer = new RuntimeProbeBridge(s => { log.Add(s); Console.WriteLine(s); });
        app.Run(prefix + "TurboInit",observer);
        double residual = app.Run(prefix + "ForceNative");
        Check(residual <= 1E-10 && Math.Abs((double)x.Value2 - 50) < 5.1E-9, $"Native residual {residual:R} x={x.Value2}");
        Check(log.Count == 1 && log[0].Contains("budget=") && !log[0].Contains("budget=2000"), "did not stop early");
        foreach (double poisoned in new[] { -10d, 20000d })
        {
            log.Clear();
            x.Value2 = poisoned;
            residual = app.Run(prefix + "ForceNative");
            Check(log.Any(m => m.Contains("Native reset")) && residual <= 1E-10, $"unsafe seed {poisoned}");
        }

        // A growing iterate with a shrinking residual must NOT trigger the divergence alarm.
        log.Clear();
        x.Value2 = 1;
        truth.Formula = "='Driver'!A1*0.995+1";
        backup.Value2 = "=A1*0.995+1";
        residual = app.Run(prefix + "ForceNative");
        Check(log.Count == 1 && log[0].Contains("budget=2000") && residual is > 1E-10 and < 0.001,
            $"slow contraction budget or best lost {residual:R}");

        // Obtain a control value directly from Excel with the original workbook's limit.
        x.Value2 = 1;
        truth.Formula = "='Driver'!A1+1";
        backup.Value2 = "=A1+1";
        app.Calculate();
        app.MaxIterations = replay;
        app.Iteration = true;
        x.Formula = "=A1+1";
        app.Calculate();
        double expected = x.Value2;
        app.Iteration = false;
        app.MaxIterations = 100;

        // Force the actual solver through stagnation, two growing 200-step batches and one clean replay.
        log.Clear();
        x.Value2 = 1E10;
        app.Run(prefix + "TurboCalculate");
        var diagnostic = observer.TakeDivergence(1);
        var report = SolverStatistics.Read((Array)app.Run(prefix + "TurboReport"));
        Check(log.Any(m => m.Contains("Native reset")) && log.Any(m => m.Contains("[发散/无有限解]"))
            && diagnostic != null && diagnostic.Contains("budget=400,") && diagnostic.Contains($"replay MaxIterations={replay}")
            && report.Converged == 0 && report.Calls == 1 && observer.Failure == null && x.Value2 == expected,
            $"native replay {x.Value2} expected {expected}, diagnostic={diagnostic}, error={observer.Failure}");
        Check(!app.Iteration && app.MaxIterations == 100 && Math.Abs((double)app.MaxChange - 0.0001) < 1E-15 && !x.HasFormula, "native state leaked");
        truth.Formula = "='Driver'!A1";
        backup.Value2 = "=A1";
        app.Run(prefix + "TurboCalculate");
        report = SolverStatistics.Read((Array)app.Run(prefix + "TurboReport"));
        Check(observer.TakeDivergence(2) == null && report.Calls == 2 && report.Converged == 1 && x.Value2 == 1,
            "divergent scene leaked into next calculation");
        Console.WriteLine("PASS native reset, 2000-step cap, divergence after 400 steps, clean replay and next scene");

        // The first representable value above 1,000,000 differs by more than 1E-10.
        // It must pass on the first evaluation, with both metrics reported before Capture.
        double raw = 0;
        var beforeConfirmation = report;
        int extrapolations = -1;
        double? maxRelative = null, maxRatio = null;
        observer.Record = (local, _, absolute, _, steps, _, _) =>
        {
            raw = absolute;
            extrapolations = steps;
            var metrics = observer.Metrics(local);
            maxRelative = metrics.Relative;
            maxRatio = metrics.Ratio;
        };
        x.Value2 = 1E6;
        truth.Formula = "='Driver'!A1+2^(-33)";
        backup.Value2 = "=A1+2^(-33)";
        app.Run(prefix + "TurboCalculate");
        report = SolverStatistics.Read((Array)app.Run(prefix + "TurboReport"));
        double ulp = Math.BitIncrement(1E6) - 1E6;
        Check(raw == ulp && extrapolations == 0 &&
              report.Rounds == beforeConfirmation.Rounds + 1 &&
              report.WriteSeconds == beforeConfirmation.WriteSeconds &&
              report.Converged == 2 && maxRelative == ulp / 1E6 &&
              maxRatio is > 0 and < 1 && Math.Abs(maxRatio.Value - ulp / (1E-10 + 1E-14 * 1E6)) < 1E-14,
              $"one ULP: abs={raw:R} rel={maxRelative} ratio={maxRatio} extrapolations={extrapolations} rounds={report.Rounds - beforeConfirmation.Rounds}");

        // Different anchors determine the absolute and relative maxima. Large cash
        // amounts must never relax the precision threshold for the small component.
        x.Value2 = -1E6;
        com.Keep(driver.Range["A2"]).Value2 = 0;
        truth.Formula = "='Driver'!A1+2^(-30)";
        backup.Value2 = "=A1+2^(-30)";
        com.Keep(shadow.Range["A2"]).Formula = "='Driver'!A2+2^(-32)";
        com.Keep(shadow.Range["D2"]).NumberFormat = "@";
        com.Keep(shadow.Range["D2"]).Value2 = "=A2+2^(-32)";
        app.Run(prefix + "AddSecondAnchor");
        app.Run(prefix + "TurboCalculate");
        report = SolverStatistics.Read((Array)app.Run(prefix + "TurboReport"));
        Check(report.Calls == 4 && report.Converged == 2 && observer.Failure == null &&
              raw == 8 * ulp && maxRelative == 2 * ulp && maxRatio is > 1 &&
              Math.Abs(maxRatio.Value - 2 * ulp / (1E-10 + 1E-14)) < 1E-12,
              $"mixed anchors: abs={raw:R} rel={maxRelative} ratio={maxRatio} failure={observer.Failure}");
        Console.WriteLine("PASS mixed tolerance, one-ULP first-step exit and independent component scaling");
        Check((bool)app.Run(prefix + "CheckSpans"), "cached sparse spans changed unrelated coordinates");
        Console.WriteLine("PASS sparse span reuse, resizing, isolated coordinates and tiny deltas");
        book.Close(false);
    });

    public static async Task Run()
    {
        Offline();
        using var sta = new StaComThread();
        var folder = Directory.CreateTempSubdirectory("TurboCursor-");
        try
        {
            string source = Path.Combine(folder.FullName,"Cursor.xlsm");
            await sta.InvokeAsync(() =>
            {
                using var access = new VbomRegistryScope();
                Native(Path.Combine(folder.FullName,"Native.xlsm"));
                Create(source);
            });
            var trace = new System.Collections.Concurrent.ConcurrentQueue<string>();
            await using var pool = new ExcelWorkerPool(10, s =>
            {
                trace.Enqueue(s);
                if (s.Contains("进程清理") || s.Contains("失败") || s.Contains("报错") || s.Contains("核") || s.Contains("对账")) Console.WriteLine(s);
            });
            string single = await pool.RunSingleAsync(source, Target);
            var progress = new System.Collections.Concurrent.ConcurrentQueue<double>();
            pool.Progress += (_, percent, _) => progress.Enqueue(percent);
            string parallel = await pool.RunAsync(source, Target);
            Check(progress.SequenceEqual(progress.Order()) && progress.Contains(90) && progress.Last()==99 &&
                progress.Any(p=>p>20 && p<90), "Calculation progress: " + string.Join(",",progress));
            Check(!trace.Any(s=>s.Contains("正在终止该 Worker")), "Unexpected worker kill");
            Console.WriteLine($"PASS live progress, {progress.Count} updates and no forced exit");
            Check(pool.ReadyCount == 0 && pool.Audit.Workers == 10 && pool.Audit.Finished == 10 &&
                pool.Audit.Errors.IsEmpty && pool.Audit.Progress.SequenceEqual([34L,34,34,34,34,34,34,34,34,33]) && pool.Audit.LoopCounts.Count == 10 && pool.Audit.LoopCounts.Values.All(x => x == 339),
                "worker count or incomplete run");
            await sta.InvokeAsync(() => Compare(single,parallel));
        }
        finally
        {
            for (int retry = 0; ; retry++)
            {
                try { folder.Delete(true); break; }
                catch (IOException) when (retry < 20) { await Task.Delay(100); }
            }
        }
    }
    static readonly MacroTarget Target = new("EmitBatch","EmitBatch",true,FoldCalculate:true,Iteration:new(true,100,1E-10));
    static readonly string[] Names = ["buffera","BufferB","BufferC","BufferD","BufferE","BufferF"];
    static readonly int[] Widths = [116,107,319,117,117,117];
    const string Code = """
        Option Explicit
        Sub EmitBatch()
            Dim grp As Long, age As Long, j As Long, year As Long
            Dim price As Double, last As Long, n As Long
            Const shift As Long = 9
            n = 339
            ReDim arr_output(n + 1, 9) As Variant
            ReDim arr1(n + 1, 107) As Variant
            ReDim arr2(n + 1, 107) As Variant
            ReDim arr3(n + 1, 319) As Variant
            ReDim arr4(n + 1, 117) As Variant
            ReDim arr5(n + 1, 117) As Variant
            ReDim arr6(n + 1, 117) As Variant
            arr_output(0, 0) = "Group"
            arr1(0, 0) = "BUFFERA"
            arr2(0, 0) = "BufferB"
            arr3(0, 0) = "BufferC"
            arr4(0, 0) = "BufferD"
            arr5(0, 0) = "BufferE"
            arr6(0, 0) = "BufferF"
            j = 1
            For grp = 1 To 4
                last = 85
                If grp = 3 Then last = 80
                For age = 0 To last
                    Worksheets("Inputs").Range("A1").Value2 = grp * 1000 + age
                    If age = 0 Then
                        Application.Calculate
                        Application.Calculate
                    Else
                        Calculate
                    End If
                    price = Worksheets("Inputs").Range("B1").Value2
                    arr_output(j, 0) = grp
                    arr_output(j, 1) = age
                    arr1(j, 0) = 0
                    arr2(j, 0) = False
                    For year = 1 To 106 - age
                        arr1(j, year) = price + year
                        arr2(j, year) = price - year
                        arr3(j, year) = price + year
                        arr3(j, 106 + year) = price + 106 + year
                        arr3(j, 212 + year) = price + 212 + year
                        arr4(j, 9 + year) = price + 9 + year
                        arr5(j, year + shift) = price + 9 + year
                        arr6(j, (year + 9)) = price + 9 + year
                    Next year
                    j = j + 1
                Next age
            Next grp
            Worksheets("BUFFERA").Range("C1").Resize(n + 1, 9).Value = arr_output
            Worksheets("buffera").Range("L1").Resize(n + 1, 107).Value = arr1
            Worksheets("BufferB").Range("C1").Resize(n + 1, 107).Value = arr2
            Worksheets("BufferC").Range("C1").Resize(n + 1, 319).Value = arr3
            Worksheets("BufferD").Range("C1").Resize(n + 1, 117).Value = arr4
            Worksheets("BufferE").Range("C1").Resize(n + 1, 117).Value = arr5
            Worksheets("BufferF").Range("C1").Resize(n + 1, 117).Value = arr6
        End Sub
        """;

    public static void Offline()
    {
        static ShardPlan Plan(string text)
        {
            var (_,subs) = VbaProjectInspector.Analyze(text, Target.Module, true, false);
            return BlindShardExecutor.Plan(new VbaProject(936,[new VbaModule(Target.Module,Target.Module,0,true,false,text,subs)]),Target,10);
        }
        var plan = Plan(Code);
        Check(plan.Workers == 10 && plan.Buffered, plan.Reason ?? "plan");
        var rewrite = VbaHotPatcher.Rewrite(Code,Target.Module,Target,plan).ReplaceLineEndings("\n");
        string[] lines = rewrite.Split('\n',StringSplitOptions.TrimEntries);
        int gate = Array.IndexOf(lines,"If ModTurboShard.OwnsStep() Then");
        int done = Array.IndexOf(lines,"ModTurboShard.CompleteStep");
        Check(gate > 0 && gate == Array.LastIndexOf(lines,lines[gate]) && done > gate &&
            lines[gate-1] == "For age = 0 To last" && lines[done-1] == "Next year" &&
            lines[done+1] == "End If" && lines[done+2] == "j = j + 1" && lines[done+3] == "Next age" &&
            lines[gate..done].Count(l=>l.Contains("TurboCalculate")) == 2 && !rewrite.Contains("= Empty"), rewrite);
        foreach (string unsafeCode in new[]{
            Code.Replace("j = 1","If n > 0 Then j = 1"),
            Code.Replace("Next age","Next age\nj = 1"),
            Code.Replace("j = j + 1","If Mutate(j) Then price = 0\nj = j + 1"),
            Code.Replace("last = 85","j = 1\nlast = 85"),
            Code.Replace("j = j + 1","If age > 0 Then j = j + 1"),
            Code.Replace("j = j + 1","j = j + 1\nj = j + 1"),
            Code.Replace("j = j + 1","Call Mutate(j)\nj = j + 1"),
            Code.Replace("j As Long","j As Double"),
            Code.Replace("106 + year","price + year"),
            Code.Replace("For year = 1 To 106 - age","For year = 1 To 106 - age\nyear = price"),
            Code.Replace("212 + year","f(year)"),
            Code.Replace("price + 106","arr3(j - 1, year) + 106"),
            Code.Replace("107) As Variant","107) As Double")
        }) Check(Plan(unsafeCode).Workers == 1, "unsafe: " + unsafeCode);
        Check(Plan(Code.Replace(" As Variant","")).Workers == 10, "implicit Variant");
        Check(Plan(Code.Replace("j = j + 1","j = j + 2")).Workers == 10, "fixed stride");
        Check(Plan("Sub EmitBatch()\nDim buf(4,20) As Variant\nFor i = 1 To 4\nCalculate\nFor y = 1 To 10\nbuf(i,y+10)=1\nNext y\nNext i\nEnd Sub").Workers == 10,"loop variable");
        var changes = Enumerable.Range(0,10).Select(w =>
        {
            var sheet = new Dictionary<Position,object?> { [new(1,1)] = "header" };
            for (int r = 0; r < 339; r++)
                sheet[new(r+2,1)] = r % 10 == w ? (r == 1 ? false : (object)(double)r) : null;
            return new WorkbookDelta { [w%2 == 0 ? "BUFFERA" : "buffera"] = sheet };
        }).ToArray();
        var result = DirtySheetOverlay.Merge(changes);
        Check(result.Count == 1 && result["BufferA"].Count == 340 && Equals(result["BUFFERA"][new(1,1)],"header"),"case/header");
        for (int r = 0; r < 339; r++) Check(Equals(result["buffera"][new(r+2,1)], r == 1 ? false : (object)(double)r),"overlay " + r);
    }
    static void Create(string path) => FormulaSmoke.Excel((instance,com) =>
    {
        dynamic app = instance;
        dynamic book = com.Keep(com.Keep(app.Workbooks).Add(-4167));
        dynamic sheets = com.Keep(book.Worksheets);
        dynamic input = com.Keep(sheets.Item[1]);
        input.Name = "Inputs";
        com.Keep(input.Range["A1"]).Value2 = 0;
        com.Keep(input.Range["B1"]).Formula = "=A1*10";
        foreach (var name in Names)
        {
            dynamic sheet = com.Keep(sheets.Add());
            sheet.Name = name;
            com.Keep(sheet.Range["C1:O340"]).Value2 = -99;
        }
        Inject(com,book,Target.Module,Code);
        book.SaveAs(path,52);
        book.Close(false);
    });

    static void Compare(string first, string second) => FormulaSmoke.Excel((instance,com) =>
    {
        dynamic app = instance;
        dynamic books = com.Keep(app.Workbooks);
        dynamic a = com.Keep(books.Open(first,0,true)), b = com.Keep(books.Open(second,0,true));
        int count = 0;
        for (int i = 0; i < Names.Length; i++)
        {
            object[,] Read(object obj)
            {
                dynamic book = obj;
                dynamic sheet = com.Keep(com.Keep(book.Worksheets).Item[Names[i]]);
                return (object[,])com.Keep(com.Keep(sheet.Range["C1"]).Resize[340,Widths[i]]).Value2;
            }
            object[,] x = Read(a), y = Read(b);
            int row = 1;
            void Verify(int col,object? wanted)
            {
                count++;
                if (!Equals(x[row,col],y[row,col]) || !Equals(x[row,col],wanted))
                    throw new InvalidDataException($"{Names[i]} r{row} c{col+2} expected [{wanted}], single [{x[row,col]}], parallel [{y[row,col]}]");
            }
            for (int c=1; c<=Widths[i]; c++)
                Verify(c, c == 1 ? (i == 0 ? "Group" : Names[i]) : i == 0 && c == 10 ? "BUFFERA" : null);
            for (int group=1; group<=4; group++)
                for (int age=0; age<=(group == 3 ? 80 : 85); age++)
                {
                    row++;
                    double price = (group*1000+age)*10;
                    for (int c=1; c<=Widths[i]; c++)
                    {
                        int col = c-1;
                        object? expected = i switch
                        {
                            0 when col == 0 => (double)group,
                            0 when col == 1 => (double)age,
                            0 when col == 9 => 0d,
                            0 when col >= 10 && col <= 115-age => price+col-9,
                            1 when col == 0 => false,
                            1 when col >= 1 && col <= 106-age => price-col,
                            2 when col >= 1 && (col-1)%106 < 106-age => price+col,
                            >=3 when col >= 10 && col <= 115-age => price+col,
                            _ => null
                        };
                        Verify(c,expected);
                    }
                }
            Check(row == 340, Names[i]);
        }
        a.Close(false);
        b.Close(false);
        Console.WriteLine($"PASS 1 vs 10 workers vs independent values: {count} cells, 6 headers, 339 rows/sheet");
    });
}
