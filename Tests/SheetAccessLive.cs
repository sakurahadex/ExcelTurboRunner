using System.Collections.Concurrent;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;

internal static class SheetAccessLive
{
    static void Create(string path) => FormulaSmoke.Excel((instance, com) =>
    {
        dynamic app = instance;
        dynamic book = com.Keep(com.Keep(app.Workbooks).Add(-4167));
        app.Calculation = -4135;
        dynamic sheets = com.Keep(book.Worksheets);
        dynamic driver = com.Keep(sheets.Item[1]);
        driver.Name = "Lever";
        dynamic upstream = com.Keep(sheets.Add(After: driver));
        upstream.Name = "Origin";
        dynamic results = com.Keep(sheets.Add(After: upstream));
        results.Name = "Results";
        dynamic unused = com.Keep(sheets.Add(After: results));
        unused.Name = "Auxiliary";
        driver.Activate();
        com.Keep(driver.Range["B2"]).Value2 = 7;
        com.Keep(driver.Range["B3"]).Value2 = 11;
        com.Keep(com.Keep(book.Names).Add("NamedDriver", "=Lever!$B$3"));
        com.Keep(driver.Range["C2"]).Formula = "=B2+B3";
        com.Keep(upstream.Range["A1"]).Formula = "=Lever!C2*3";
        com.Keep(results.Range["B1"]).Formula = "=Origin!A1+1";
        com.Keep(unused.Range["A1"]).Formula = "=Results!B1*2";
        com.Keep(unused.Range["B1"]).Formula = "=Lever!C2+3";
        dynamic component = com.Keep(com.Keep(com.Keep(book.VBProject).VBComponents).Add(1));
        component.Name = "Probe";
        com.Keep(component.CodeModule).AddFromString("""
            Option Explicit
            Public Sub FillCases()
                Dim i As Long
                For i = 1 To 6
                    Worksheets("Lever").Range("B2").Value2 = i
                    Range("NamedDriver").Value2 = 10 * i
                    Calculate
                    Worksheets("Results").Cells(i + 2, 3).Value2 = Worksheets("Results").Range("B1").Value2
                Next i
            End Sub
            """.ReplaceLineEndings("\r\n"));
        app.CalculateFull();
        book.SaveAs(path, 52);
        book.Close(false);
    });

    // Read saved caches directly. Opening the result in Excel could recalculate and hide a stale value.
    static void Verify(string path, bool output)
    {
        using var zip = ZipFile.OpenRead(path);
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        for (int n = 1; n <= 4; n++)
        {
            using var stream = zip.GetEntry($"xl/worksheets/sheet{n}.xml")!.Open();
            var cells = XDocument.Load(stream).Descendants(ns+"c").ToDictionary(c => (string)c.Attribute("r")!);
            void Check(string address, double value, bool formula = true)
            {
                if (!cells.TryGetValue(address, out var cell) || (double?)cell.Element(ns+"v") != value ||
                    (cell.Element(ns+"f") != null) != formula)
                    throw new InvalidDataException($"{Path.GetFileName(path)} sheet{n}!{address} expected {value}, got {cell}");
            }
            switch (n)
            {
                case 1: Check("B2",7,false); Check("B3",11,false); Check("C2",18); break;
                case 2: Check("A1",54); break;
                case 3:
                    Check("B1",55);
                    for (int i = 1; i <= 6; i++)
                    {
                        if (output) Check($"C{i+2}",33*i+1,false);
                        else if (cells.ContainsKey($"C{i+2}")) throw new InvalidDataException("Source output area changed");
                    }
                    break;
                case 4: Check("A1",110); Check("B1",21); break;
            }
        }
    }

    public static async Task Run()
    {
        var directory = Directory.CreateTempSubdirectory("TurboAccess-");
        try
        {
            string source = Path.Combine(directory.FullName,"Access.xlsm");
            using (var sta = new StaComThread())
                await sta.InvokeAsync(() => { using var access = new VbomRegistryScope(); Create(source); });
            var log = new ConcurrentQueue<string>();
            await using var pool = new ExcelWorkerPool(2, log.Enqueue);
            string output = await pool.RunAsync(source, new MacroTarget("Probe","FillCases"));
            if (pool.ReadyCount != 0 || pool.Audit.Workers != 2 || pool.Audit.Finished != 2 ||
                !pool.Audit.Errors.IsEmpty || !pool.Audit.Progress.SequenceEqual([3L,3]) ||
                !log.Any(s => s.Contains("[副本静音] 已静默 1 张无关表（免除 2 个陪跑公式）")) ||
                !log.Any(s => s.Contains("[临时输入保护] 识别 2 格，跳过 2 格变更")))
                throw new InvalidDataException(string.Join(Environment.NewLine,log));
            Verify(source, false);
            Verify(output, true);
            Console.WriteLine("PASS 2 workers, 6 outputs, fixed and named inputs, saved caches and downstream muting");
        }
        finally { directory.Delete(true); }
    }
}
