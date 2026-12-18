using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;

internal static class CoupledBenchmark
{
    private const int Samples = 96;
    // The active block is a ring with spectral radius .995. Its unique solution
    // is the same scalar in every row. A second, constant block exercises sparse writes.
    private static void Create(string path) => FormulaSmoke.Excel((instance, com) =>
    {
        dynamic app = instance;
        dynamic book = com.Keep(com.Keep(app.Workbooks).Add(-4167));
        app.Calculation = -4135;
        app.Iteration = true;
        app.MaxIterations = 177;
        app.MaxChange = 0.0000003;
        dynamic sheets = com.Keep(book.Worksheets);
        dynamic input = com.Keep(sheets.Item[1]);
        input.Name = "Signal";
        dynamic core = com.Keep(sheets.Add(After:input)); core.Name = "Network";
        dynamic view = com.Keep(sheets.Add(After:core)); view.Name = "Observer";
        dynamic sink = com.Keep(sheets.Add(After:view)); sink.Name = "Sampled";
        dynamic cache = com.Keep(sheets.Add(After:sink)); cache.Name = "Consumer";
        dynamic idle = com.Keep(sheets.Add(After:cache)); idle.Name = "Idle";
        input.Activate();
        com.Keep(input.Range["B2"]).Value2 = 0;
        for (int row=2;row<=13;row++)
            com.Keep(core.Cells[row,2]).Formula = $"=0.985*B{row}+0.01*B{(row==13?2:row+1)}+0.005*Signal!$B$2";
        com.Keep(core.Range["B14:B25"]).FormulaR1C1 = "=RC*0.5";
        com.Keep(view.Range["C1:V500"]).FormulaR1C1 =
            "=SUMPRODUCT(Network!R2C2:R13C2,Network!R2C2:R13C2)/12";
        com.Keep(cache.Range["G6"]).Formula = $"=SUM(Sampled!B2:B{Samples+1})";
        com.Keep(idle.Range["A1"]).Formula = "=Signal!B2*10";
        dynamic component = com.Keep(com.Keep(com.Keep(book.VBProject).VBComponents).Add(1));
        component.Name = "Experiment";
        com.Keep(component.CodeModule).AddFromString($$"""
            Option Explicit
            Public Sub Sweep()
                Dim trial As Long
                Dim collected(1 To {{Samples}}, 1 To 3) As Variant
                For trial = 1 To {{Samples}}
                    Worksheets("Signal").Range("B2").Value2 = trial
                    Application.Calculate
                    collected(trial, 1) = trial
                    collected(trial, 2) = Worksheets("Network").Range("B2").Value2
                    collected(trial, 3) = Worksheets("Observer").Range("V500").Value2
                Next trial
                Worksheets("Sampled").Range("A2").Resize({{Samples}}, 3).Value2 = collected
            End Sub
            """.ReplaceLineEndings("\r\n"));
        app.CalculateFull();
        book.SaveAs(path,52);
        book.Close(false);
    });

    private static XElement Xml(ZipArchive zip, string part)
    {
        using var stream=zip.GetEntry(part)!.Open();
        return XElement.Load(stream);
    }
    private static double[] Read(string output, string source, bool verify)
    {
        using var zip=ZipFile.OpenRead(output);
        using var original=ZipFile.OpenRead(source);
        XNamespace ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XElement Settings(ZipArchive z) => Xml(z,"xl/workbook.xml").Element(ns+"calcPr")!;
        Dictionary<string, double> Cells(int sheet) => Xml(zip,$"xl/worksheets/sheet{sheet}.xml")
            .Descendants(ns+"c").Where(e=> e.Element(ns+"v")!=null)
            .ToDictionary(c=>(string)c.Attribute("r")!, c=>(double)c.Element(ns+"v")!);
        var rows=Cells(4);
        var values=new List<double>();
        for(int i=1;i<=Samples;i++)
        {
            double a=rows[$"A{i+1}"],b=rows[$"B{i+1}"],c=rows[$"C{i+1}"];
            if (a!=i || Math.Abs(b-i)>1E-6 || Math.Abs(c-i*i)>1E-4)
                throw new InvalidDataException($"Wrong sample {i}: {a}, {b:G17}, {c:G17}");
            values.AddRange([a,b,c]);
        }
        if(verify && (Cells(1)["B2"] != 0 || Math.Abs(Cells(5)["G6"]-Samples*(Samples+1)/2)>1E-4 ||
            !XNode.DeepEquals(Settings(zip),Settings(original))))
            throw new InvalidDataException($"Cache/input/settings mismatch: {Cells(1)["B2"]} {Cells(5)["G6"]} {Settings(zip)} vs {Settings(original)}");
        return values.ToArray();
    }

    internal static async Task Run(string folder, bool verify, string counts)
    {
        var dir=Directory.CreateDirectory(Path.GetFullPath(folder));
        string source=Path.Combine(dir.FullName,"Coupled.xlsm");
        if(!File.Exists(source))
        {
            using var sta = new StaComThread();
            await sta.InvokeAsync(()=>{using var access=new VbomRegistryScope(); Create(source);});
        }
        double[]? reference=null;
        foreach(int workers in counts.Split(',').Select(int.Parse))
        {
            var stream=new ConcurrentQueue<string>();
            void Log(string msg) {stream.Enqueue($"{DateTime.Now:HH:mm:ss.fff} {msg}");}
            await using var pool=new ExcelWorkerPool(workers,Log);
            var seen=new ConcurrentQueue<int>();
            pool.Progress+=(message,percent,_)=>{
                Log($"progress {percent:F1} {message}");
                var m=Regex.Match(message,@"已完成\s*(\d+)");
                if (message.Contains("活跃") && m.Success) seen.Enqueue(int.Parse(m.Groups[1].Value));
            };
            var sw=Stopwatch.StartNew();
            string output;
            try
            {
                output=await pool.RunAsync(source,new MacroTarget("Experiment","Sweep",true,
                    FoldCalculate:true, Iteration:new IterationSettings(true,100,1E-10)));
            }
            finally { File.WriteAllLines(Path.Combine(dir.FullName,$"{workers}w.log"),stream); }
            var audit=pool.Audit;
            int intermediate=seen.Where(x=>x>0 && x<Samples).Distinct().Count();
            var timing=stream.FirstOrDefault(s=>s.Contains("[单轮计时]"));
            var failed=audit.Scenes.Where(s=>s.Degraded || s.Residual<0).ToArray();
            Console.WriteLine($"W={workers} seconds={sw.Elapsed.TotalSeconds:F3} scenes={audit.Scenes.Count} failed={failed.Length} liveUpdates={intermediate} {timing}");
            if (pool.ReadyCount!=0 || audit.Workers!=workers || !audit.Errors.IsEmpty ||
                audit.Scenes.Count!=Samples || !audit.Progress.Any() || audit.Progress.Sum()!=Samples || timing==null ||
                (verify && (failed.Length!=0 || intermediate==0 || !stream.Any(s=>s.Contains("Tier 2")&&s.Contains("Observer")))))
                throw new InvalidDataException($"See {workers}w.log for run details");
            var values=Read(output,source,verify);
            reference??=values;
            int changed=reference.Zip(values).Count(pair=>pair.First!=pair.Second);
            Console.WriteLine($"W={workers} verified cells={values.Length} differences={changed}");
            if(verify && changed!=0)throw new InvalidDataException("Non-deterministic outputs");
        }
    }
}
