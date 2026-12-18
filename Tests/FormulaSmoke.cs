using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;

internal static class FormulaSmoke
{
    private static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static void Check(bool ok, string message) { if (!ok) throw new InvalidDataException(message); }
    internal static void Excel(Action<object, ComScope> work)
    {
        using var job = new JobObjectManager();
        var warnings = new List<string>();
        using var dialogs = new DialogInterceptor(warnings.Add);
        using var com = new ComScope();
        var start = DateTime.UtcNow;
        dynamic app = com.Keep(Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application", true)!)!);
        nint hwnd = (nint)(int)app.Hwnd;
        using var excel = Process.GetProcessById(JobObjectManager.GetProcessIdFromWindow(hwnd));
        Check(!(bool)app.Visible && !(bool)app.UserControl && excel.StartTime.ToUniversalTime() >= start.AddMilliseconds(-100), "not isolated");
        dialogs.AddProcess(job.AssignWindow(hwnd));
        try
        {
            app.DisplayAlerts = false; app.EnableEvents = false; app.AutomationSecurity = 3;
            work((object)app, com);
            Check(warnings.Count == 0, string.Join("\n", warnings));
        }
        finally { app.Quit(); }
    }
    private static void Create(string file, bool shared = false, bool rows = false)
    {
        Excel((appObj, com) =>
        {
            dynamic app = appObj;
            dynamic book = com.Keep(com.Keep(app.Workbooks).Add(-4167));
            app.Calculation = -4135;
            dynamic page = com.Keep(book.ActiveSheet);
            page.Name = "Base";
            if (shared || rows)
            {
                int n = rows ? 5100 : 1200;
                com.Keep(page.Range["A1"]).Value2 = "Input";
                com.Keep(page.Range["B1"]).Value2 = "Output";
                var data = new object[n, 1];
                for (int i = 0; i < n; i++) data[i, 0] = i + 1;
                com.Keep(page.Range[$"A2:A{n + 1}"]).Value2 = data;
                com.Keep(page.Range[$"B2:B{n + 1}"]).FormulaR1C1 = rows ? "=SQRT(RC[-1])" : "=RC[-1]*2";
            }
            else
            {
                com.Keep(page.Range["A1:C5"]).Value2 = new object[,] { { "Key", "Bucket", "Value" }, { "abc", "West", 4 }, { "ABC", "West", 7 }, { "qq", "East", 2 }, { 1, "West", 16 } };
                com.Keep(page.Range["D2"]).Formula = "=1/0";
                com.Keep(page.Range["D3"]).Value2 = 11;
                dynamic sheets = com.Keep(book.Worksheets);
                dynamic detail = com.Keep(sheets.Add(After: page));
                detail.Name = "Lines";
                var keys = new object[1200, 1];
                for (int i = 0; i < keys.GetLength(0); i++) keys[i, 0] = (i % 4) switch { 0 => "abc", 1 => "QQ", 2 => "missing", _ => 1 };
                com.Keep(detail.Range["A2:A1201"]).Value2 = keys;
                string[] formulas ={"=INDEX(Base!C:C,MATCH(A2,Base!A:A,0))","=VLOOKUP(A2,Base!A:C,3,FALSE)",
                    "=SUMIFS(Base!C:C,Base!A:A,A2,Base!B:B,\"West\")","=COUNTIFS(Base!A:A,A2,Base!B:B,\"West\")",
                    "=OFFSET(Base!$A$1,2,2)","=AGGREGATE(9,6,Base!$D$2:$D$3)","=B2+1","=IFNA(B2,42)",
                    "=IF(ISNA(B2),\"none\",\"found\")","=ISNUMBER(C2)","=IF(TRUE,3,1/0)"};
                for (int j = 0; j < formulas.Length; j++)
                {
                    string col = ((char)('B' + j)).ToString();
                    com.Keep(detail.Range[col + "2"]).Formula = formulas[j];
                    com.Keep(detail.Range[col + "2:" + col + "1201"]).FillDown();
                }
                dynamic totals = com.Keep(sheets.Add(After: detail));
                totals.Name = "Report";
                com.Keep(totals.Range["A1"]).Formula = "=SUM(Lines!D2:D1201)";
                com.Keep(totals.Range["A2"]).Formula = "=IFERROR(SUMIFS(INDIRECT(\"Base!C:C\"),Base!A:A,\"abc\"),0)";
                com.Keep(totals.Range["A3"]).Formula = "=IFERROR(SUMIFS(INDIRECT(\"Absent!C:C\"),Base!A:A,\"abc\"),0)";
                com.Keep(totals.Range["A4"]).Formula = "=TEXT(DATE(2024,3,7),\"yyyy-mm-dd\")";
                string[] extra ={"=VALUE(\"12\")+INT(1.5)","=NOT(OR(1=2,FALSE))","=IFERROR(1/0,88)",
                    "=ROUND(2.675,2)","=ROUNDUP(-3.504,2)","=ROUNDDOWN(1.864,2)","=MATCH(2,Base!C4:C5,1)",
                    "=VLOOKUP(2,Base!C4:C5,1,TRUE)","=UPPER(TRIM(\" a  b \"))&LOWER(LEFT(\"CD\",2))","=LEN(MID(\"ABC\",2,2))",
                    "=SUMPRODUCT(Base!C2:C5,Base!C2:C5)","=MAX(Base!C:C)-MIN(Base!C:C)","=COUNT(Base!C:C)+COUNTA(Base!A:A)",
                    "=YEAR(DATE(2024,2,29))+MONTH(DATE(2024,2,29))+DAY(DATE(2024,2,29))","=DATEDIF(DATE(2000,1,1),DATE(2025,2,1),\"Y\")",
                    "=CHOOSE(1,22,1/0)","=ISBLANK(Base!Z1)","=AVERAGE(Base!C:C)","=TEXT(1234.25,\"#,##0.00\")",
                    "=IF(ISERROR(1/0),MOD(15,4),0)","=IFNA(NA(),33)","=RIGHT(\"abc\",2)","=ABS(-4)"};
                for (int i = 0; i < extra.Length; i++) com.Keep(totals.Range["B" + (i + 1)]).Formula = extra[i];
                com.Keep(totals.Range["A5"]).Formula = "=SQRT(SUM(Base!C:C)+OFFSET(Base!A1,1,2)+INDIRECT(\"Base!C3\"))";
            }
            app.CalculateFull();
            book.SaveAs(file, file.EndsWith(".xlsb") ? 50 : 51);
            book.Close(false);
        });
    }
    private static void Modify(string file, Action<XElement> edit)
    {
        using var zip = ZipFile.Open(file, ZipArchiveMode.Update);
        var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
        XElement sheet;
        using (var s = entry.Open()) sheet = XElement.Load(s);
        edit(sheet);
        using var stream = entry.Open();
        stream.SetLength(0); sheet.Save(stream, SaveOptions.DisableFormatting);
    }
    private static XElement Load(ZipArchive zip, string part)
    {
        using var stream = zip.GetEntry(part)!.Open();
        return XElement.Load(stream);
    }
    private static void Compare(string file, string output, bool thin = false)
    {
        using var before = ZipFile.OpenRead(file);
        using var after = ZipFile.OpenRead(output);
        var calc = Load(after, "xl/workbook.xml").Element(Ns + "calcPr")!;
        Check(XNode.DeepEquals(Load(before, "xl/workbook.xml").Element(Ns + "calcPr"), calc)
            && after.GetEntry("xl/calcChain.xml") == null, "original calculation settings");
        double max = 0;
        int count = 0;
        foreach (var entry in before.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/sheet") && e.Name.EndsWith(".xml")))
        {
            var sheet = Load(before, entry.FullName);
            var actual = Load(after, entry.FullName).Descendants(Ns + "c").ToDictionary(c => (string)c.Attribute("r")!);
            foreach (var c in sheet.Descendants(Ns + "c"))
            {
                string address = (string)c.Attribute("r")!;
                var other = actual[address];
                var f = c.Element(Ns + "f");
                var g = other.Element(Ns + "f");
                if (thin && f != null)
                {
                    int row = int.Parse(address[1..]);
                    if (row > 11) Check(g == null, "not stripped");
                    else Check(g != null && (row != 2 || (string?)g.Attribute("ref") == "B2:B11"), "invalid boundary");
                }
                else Check(XNode.DeepEquals(f, g), "formula " + address);
                string type = (string?)c.Attribute("t") ?? "n";
                string expected = (string?)c.Element(Ns + "v") ?? "", value = (string?)other.Element(Ns + "v") ?? "";
                string label = $"{entry.Name}!{address} expected {type} {expected}, got {other}";
                Check(type == ((string?)other.Attribute("t") ?? "n") && (string?)c.Attribute("s") == (string?)other.Attribute("s"), label);
                if (type == "n" && expected != "")
                {
                    double delta = Math.Abs(double.Parse(expected, CultureInfo.InvariantCulture) - double.Parse(value, CultureInfo.InvariantCulture));
                    max = Math.Max(max, delta); Check(delta <= 1E-12, label);
                }
                else Check(value == expected, label);
                if (f != null) count++;
            }
        }
        Console.WriteLine($"PASS {count} formula caches, max abs {max:E3}, preserved calcPr, styles and formula check");
    }
    internal static void VerifyBinary(string path, int workers)
    {
        Check(VbaProjectInspector.Inspect(path).Modules.Any(m => m.Name == "Model" && m.Source.Contains("ScreenUpdating = True")), "binary macro project");
        Excel((app, com) =>
        {
            dynamic book = com.Keep(com.Keep(((dynamic)app).Workbooks).Open(path, UpdateLinks: 0, ReadOnly: true));
            dynamic sheets = com.Keep(book.Worksheets);
            dynamic page = com.Keep(sheets.Item["Data"]), other = com.Keep(sheets.Item["Result"]);
            Check((int)book.FileFormat == 50 && (int)((dynamic)app).Calculation == -4105, "binary format or calculation mode");
            Check((string)com.Keep(page.Range["B1"]).Formula == "=A1^2" && (int)com.Keep(page.Shapes).Count >= 2 &&
                (int)com.Keep(page.PivotTables()).Count == 1, "binary structure");
            if (workers > 0)
            {
                Check((double)com.Keep(page.Range["A1"]).Value2 == 6 && (double)com.Keep(page.Range["G1"]).Value2 == (workers == 1 ? 1 : 0), "event or input");
                for (int i = 2; i <= 8; i++)
                {
                    Check((double)com.Keep(page.Range["C" + i]).Value2 == i * 3 && (double)com.Keep(page.Range["D" + i]).Value2 == 6 &&
                        (double)com.Keep(page.Range["E" + i]).Value2 == i - 1 && (string)com.Keep(page.Range["F" + i]).Value2 == (i == 3 ? "=2+2" : $"00{i}"), "binary row " + i);
                    Check((double)com.Keep(other.Range["M" + (i + 7)]).Value2 == i - 3 && (string)com.Keep(other.Range["N" + (i + 7)]).Value2 ==
                        (workers > 1 ? $"shard_{(i - 2) % workers}_attempt_0.xlsb" : "worker_0.xlsb"), "binary slot");
                }
                Check(com.Keep(other.Range["P22"]).Value2 == null, "clear");
            }
            else Check((double)com.Keep(page.Range["A1"]).Value2 == 1 && (double)com.Keep(page.Range["B1"]).Value2 == 1, "pure binary");
            book.Close(false);
        });
        Console.WriteLine("PASS binary output, original calculation, structures, values and macros");
    }

    internal static async Task BinaryPreview()
    {
        using var sta = new StaComThread();
        var root = Directory.CreateTempSubdirectory("TurboXlsb-");
        string binary = Path.Combine(root.FullName, "Summary.xlsb");
        try
        {
            await sta.InvokeAsync(() => Excel((appObj, com) =>
            {
                dynamic app = appObj;
                dynamic book = com.Keep(com.Keep(app.Workbooks).Add(-4167));
                app.Calculation = -4135;
                app.Iteration = true;
                dynamic sheet = com.Keep(book.ActiveSheet);
                sheet.Name = "Lines";
                com.Keep(sheet.Range["A2:A1201"]).Value2 = 1;
                com.Keep(sheet.Range["B2:B1201"]).FormulaR1C1 = "=RC[-1]*2";
                dynamic other = com.Keep(com.Keep(book.Worksheets).Add(After: sheet));
                other.Name = "Checks";
                com.Keep(other.Range["A1"]).Formula = "=SUM(Lines!A:A)";
                com.Keep(other.Range["B1"]).Formula = "=INDIRECT(\"A1\")";
                com.Keep(other.Range["C1"]).Formula = "=OFFSET(A1,0,0)";
                com.Keep(other.Range["D1"]).Formula = "=(D1+1)/2";
                app.CalculateFull();
                book.SaveAs(binary, 50);
                book.Close(false);
            }));
            Console.WriteLine(FormulaBook.Inspect(binary, default));
            var model = BinaryInspection.Scan(binary, default, out _);
            foreach (var pair in model.Formulas.Where(p => p.Key.Row < 4)) Console.WriteLine(pair);
            Check(model.Formulas.Count == 1204 && model.Graph.DynamicCells.Count == 2 && model.Graph.Cycles.Count == 1 &&
                model.Bands.Count == 1 && model.WholeColumns == 1 && model.Iterate && model.Mode == "manual", "binary preview");
        }
        finally { root.Delete(true); }
    }

    internal static async Task Extra()
    {
        using var sta = new StaComThread();
        var root = Directory.CreateTempSubdirectory("TurboFormulaExtra-");
        string FileName(string name) => Path.Combine(root.FullName, name);
        try
        {
            var delta = new WorkbookDelta
            {
                ["Sheet"] = Enumerable.Range(1, 45000).ToDictionary(
                r => new Position(r, 1), r => (object?)(double)r)
            };
            delta.Spill(FileName, default);
            var overlay = DirtySheetOverlay.Merge([delta, new WorkbookDelta { ["Sheet"] = new() { [new(20001, 1)] = 0d } }]);
            Check(overlay["Sheet"].Count == 45000 && (double)overlay["Sheet"][new(20001, 1)]! == 0 &&
                DirtySheetOverlay.Blocks(overlay["Sheet"]).Select(b => b.Values.Length).SequenceEqual([20000, 20000, 5000]), "stream overlay");
            Console.WriteLine("PASS 45000 rows, streamed 20000/20000/5000, zero retained");
            await using var pool = new ExcelWorkerPool(2, Console.WriteLine);
            var target = new MacroTarget("", "", FormulaOnly: true, Optimize: true);
            string details = FileName("Detail.xlsb");
            await sta.InvokeAsync(() => Create(details, true));
            string small = await pool.RunAsync(details, target with { Thin = true });
            Check(pool.Audit.Formula.Stripped == 1190 && pool.Audit.Formula.Direct == 1190, "binary thin");
            await sta.InvokeAsync(() => Excel((app, com) =>
            {
                dynamic book = com.Keep(com.Keep(((dynamic)app).Workbooks).Open(small, UpdateLinks: 0, ReadOnly: true));
                dynamic page = com.Keep(book.ActiveSheet);
                Check((bool)com.Keep(page.Range["B2:B11"]).HasFormula && !(bool)com.Keep(page.Range["B12:B1201"]).HasFormula &&
                    (double)com.Keep(page.Range["B1201"]).Value2 == 2400, "binary thin values");
                book.Close(false);
            }));
            string bin = FileName("B.xlsb");
            await sta.InvokeAsync(() => EngineSmoke.CreateFixture(bin));
            Console.WriteLine(FormulaBook.Inspect(bin, default));
            var output = await pool.RunAsync(bin, target);
            await sta.InvokeAsync(() => VerifyBinary(output, 0));
            string cycle = FileName("Cycle.xlsx"), table = FileName("Table.xlsx");
            await sta.InvokeAsync(() => Excel((appObj, com) =>
            {
                dynamic app = appObj;
                dynamic books = com.Keep(app.Workbooks);
                dynamic b = com.Keep(books.Add(-4167));
                dynamic page = com.Keep(b.ActiveSheet);
                app.Iteration = true;
                app.MaxChange = 1E-10;
                com.Keep(page.Range["A1"]).Formula = "=(A1+4)/2";
                com.Keep(page.Range["A2"]).Formula = "=A1*2";
                app.CalculateFull();
                b.SaveAs(cycle, 51);
                b.Close(false);
                b = com.Keep(books.Add(-4167));
                page = com.Keep(b.ActiveSheet);
                app.Iteration = false;
                com.Keep(page.Range["A1"]).Value2 = 10;
                com.Keep(page.Range["D1"]).Formula = "=A1^2";
                com.Keep(page.Range["C2:C7"]).Value2 = new object[,] { { 1 }, { 2 }, { 3 }, { 4 }, { 5 }, { 6 } };
                com.Keep(page.Range["C1:D7"]).Table(ColumnInput: com.Keep(page.Range["A1"]));
                com.Keep(page.Range["F1"]).Formula = "=SUM(D2:D7)";
                app.CalculateFull();
                b.SaveAs(table, 51);
                b.Close(false);
            }));
            var solved = await pool.RunAsync(cycle, target with { Accelerate = true, Iteration = new(true, 100, 1E-10) });
            using (var zip = ZipFile.OpenRead(solved))
            {
                var cells = Load(zip, "xl/worksheets/sheet1.xml").Descendants(Ns + "c").ToArray();
                Check(Math.Abs((double)cells[1].Element(Ns + "v")! - 8) < 1E-9 && pool.Audit.Scenes.Any(), "cycle not solved");
            }
            Compare(table, await pool.RunAsync(table, target));
            Check(pool.Audit.Formula.Slices == 2, "table not split");
        }
        finally { root.Delete(true); }
    }

    internal static async Task Run()
    {
        var root = Directory.CreateTempSubdirectory("TurboFormula-");
        using var sta = new StaComThread();
        List<Process> pids = [];
        await using var pool = new ExcelWorkerPool(2, line =>
        {
            Console.WriteLine(line);
            if (!line.StartsWith("Excel PID ")) return;
            var p = Process.GetProcessById(int.Parse(line.Split(' ')[2]));
            _ = p.SafeHandle;
            lock (pids) pids.Add(p);
        });
        async Task<string> Run(string source, bool thin = false)
        {
            byte[] hash = SHA256.HashData(File.ReadAllBytes(source));
            string result = await pool.RunAsync(source, new MacroTarget("", "", FormulaOnly: true, Optimize: true, Thin: thin));
            Check(hash.SequenceEqual(SHA256.HashData(File.ReadAllBytes(source))), "source changed");
            Check(pool.ReadyCount == 0 && pids.All(p => p.HasExited), "worker leak");
            using var file = File.Open(result, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            Check(Path.GetExtension(result) == Path.GetExtension(source), "extension");
            Console.WriteLine("PASS source hash, exclusive write and all tracked PIDs exited");
            return result;
        }
        try
        {
            string full = Path.Combine(root.FullName, "Cross.xlsx"), shared = Path.Combine(root.FullName, "Series.xlsx"),
                macro = Path.Combine(root.FullName, "WithCode.xlsm"), rows = Path.Combine(root.FullName, "Segments.xlsx");
            await sta.InvokeAsync(() => Create(full));
            var clock = Stopwatch.StartNew();
            Console.WriteLine(FormulaBook.Inspect(full, default, _ => Console.WriteLine($"first summary {clock.ElapsedMilliseconds} ms")));
            Console.WriteLine(FormulaBook.Inspect(full, default));
            string refreshed = await Run(full);
            Compare(full, refreshed);
            var report = new RunReport(full, "全表重算", DateTime.Now, 2, 1E-10).Render(pool.Audit, DateTime.Now, refreshed, "完成");
            Check(report.Contains("公式提速与纯算统计") && report.Contains("内存哈希直算") && report.Contains("已保留母本计算设置"), "Run Log");
            var stats = pool.Audit.Formula;
            Check(stats.Indexes >= 3 && stats.Direct >= 13200 && stats.Fallback >= 1 && stats.Offset > 0 && stats.Indirect > 0 && stats.Clips > 0,
                $"metrics {stats.Summary}, {stats.Offset}/{stats.Indirect}/{stats.Clips}");
            await sta.InvokeAsync(() => Create(shared, true));
            Modify(shared, sheet =>
            {
                int i = 0;
                foreach (var f in sheet.Descendants(Ns + "f"))
                {
                    f.RemoveAttributes();
                    f.SetAttributeValue("t", "shared"); f.SetAttributeValue("si", "0");
                    if (i++ == 0) { f.SetAttributeValue("ref", "B2:B1201"); f.Value = "A2*2"; }
                    else f.RemoveNodes();
                }
            });
            string slim = await Run(shared, true);
            Compare(shared, slim, true);
            Check(pool.Audit.Formula.Stripped == 1190 && pool.Audit.Workers == 0, "thin count");
            await sta.InvokeAsync(() => Excel((app, com) =>
            {
                ((dynamic)app).DisplayAlerts = true;
                dynamic book = com.Keep(com.Keep(((dynamic)app).Workbooks).Open(slim, UpdateLinks: 0, ReadOnly: true, CorruptLoad: 0));
                dynamic page = com.Keep(book.ActiveSheet);
                Check((bool)book.Saved && (bool)com.Keep(page.Range["B2:B11"]).HasFormula &&
                    !(bool)com.Keep(page.Range["B12:B1201"]).HasFormula && (double)com.Keep(page.Range["B1201"]).Value2 == 2400, "reopen");
                book.Close(false);
                Console.WriteLine("PASS Excel reopen, no repair");
            }));
            await sta.InvokeAsync(() => EngineSmoke.CreateFixture(macro));
            Modify(macro, sheet => sheet.Descendants(Ns + "c").Single(c => (string?)c.Attribute("r") == "B1").SetElementValue(Ns + "v", 777));
            string output = await Run(macro);
            using (var a = ZipFile.OpenRead(macro))
            using (var b = ZipFile.OpenRead(output))
            {
                using var p = a.GetEntry("xl/vbaProject.bin")!.Open();
                using var q = b.GetEntry("xl/vbaProject.bin")!.Open();
                Check(SHA256.HashData(p).SequenceEqual(SHA256.HashData(q)), "VBA changed");
                var page = Load(b, "xl/worksheets/sheet1.xml");
                Check(page.Descendants(Ns + "c").Single(c => (string?)c.Attribute("r") == "B1").Element(Ns + "v")!.Value == "1" &&
                    pool.Audit.Workers == 0 && XNode.DeepEquals(Load(a, "xl/workbook.xml").Element(Ns + "calcPr"),
                        Load(b, "xl/workbook.xml").Element(Ns + "calcPr")), "macro mode");
                Console.WriteLine("PASS xlsm stale cache refreshed offline without VBA");
            }
            await sta.InvokeAsync(() => Create(rows, rows: true));
            Compare(rows, await Run(rows));
            Check(pool.Audit.Formula.Slices == 2, "slicing");
        }
        finally { foreach (var p in pids) p.Dispose(); root.Delete(true); }
    }
}
