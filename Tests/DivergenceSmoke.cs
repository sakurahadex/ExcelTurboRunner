using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using System.Collections.Concurrent;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;

internal static class DivergenceSmoke
{
    internal static async Task Run()
    {
        var folder = Directory.CreateTempSubdirectory("Divergence-");
        try
        {
            string file = Path.Combine(folder.FullName,"Nonlinear.xlsm");
            using (var sta = new StaComThread())
                await sta.InvokeAsync(() =>
                {
                    using var permission = new VbomRegistryScope();
                    FormulaSmoke.Excel((instance,com) =>
                    {
                        dynamic app = instance, book = com.Keep(com.Keep(app.Workbooks).Add(-4167));
                        app.Calculation = -4135;
                        app.Iteration = true;
                        app.MaxIterations = 37;
                        app.MaxChange = 0.00023;
                        dynamic sheet = com.Keep(book.ActiveSheet);
                        sheet.Name = "Node";
                        com.Keep(sheet.Range["A1"]).Value2 = 0;
                        // Positive branch has rho > 1. The clamp also precludes a negative root.
                        com.Keep(sheet.Range["B1"]).Formula = "=IF(A1=1,MAX(0,1.001*B1)+1,0.5*B1+1)";
                        dynamic component = com.Keep(com.Keep(com.Keep(book.VBProject).VBComponents).Add(1));
                        component.Name="Fixture";
                        com.Keep(component.CodeModule).AddFromString("""
                            Public Sub EvaluatePoints()
                                Dim i As Long
                                For i = 1 To 2
                                    Worksheets("Node").Range("A1").Value2 = i
                                    Calculate
                                    Worksheets("Node").Cells(i, 3).Value2 = Worksheets("Node").Range("B1").Value2
                                Next i
                            End Sub
                            """.ReplaceLineEndings("\r\n"));
                        app.CalculateFull();
                        book.SaveAs(file,52);
                        book.Close(false);
                    });
                });
            var log = new ConcurrentQueue<string>();
            await using var pool = new ExcelWorkerPool(1,log.Enqueue);
            string output = await pool.RunAsync(file,new MacroTarget("Fixture","EvaluatePoints",true,Iteration:new(true,100,1E-10)));
            var scenes = pool.Audit.Scenes.OrderBy(x=>x.Scene).ToArray();
            if(scenes.Length!=2 || scenes[0].Divergence is not { } reason ||
               !reason.Contains("budget=400,") || !reason.Contains("replay MaxIterations=37") ||
               !scenes[0].Native || !scenes[0].Degraded || scenes[1].Degraded || scenes[1].Native ||
               !log.Any(x=>x.Contains("cold=1")) || pool.ReadyCount!=0)
                throw new InvalidDataException(string.Join("\n", log));
            using var zip=ZipFile.OpenRead(output);
            XNamespace ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XElement Read(string path)
            {
                using var raw=zip.GetEntry(path)!.Open();
                return XElement.Load(raw);
            }
            var cells=Read("xl/worksheets/sheet1.xml").Descendants(ns+"c").ToDictionary(e=>(string)e.Attribute("r")!);
            if ((double?)cells["A1"].Element(ns+"v") != 0 ||
                Math.Abs((double)cells["C2"].Element(ns+"v")! - 2) > 1E-8 ||
                !zip.Entries.Where(e=>e.FullName.StartsWith("xl/worksheets/")&&e.FullName.EndsWith(".xml"))
                    .Any(e=>Read(e.FullName).Value.Contains("[发散/无有限解]")))
                throw new InvalidDataException("Input, recovered scene or divergence audit missing.");
            Console.WriteLine("PASS rho=1.001, one cold retry, 2 x 200 early exit, template replay, next scene, audit and input protection");
        }
        finally { folder.Delete(true); }
    }
}
