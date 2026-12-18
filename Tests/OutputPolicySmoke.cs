using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Solver;

internal static class OutputPolicySmoke
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Properties = """<calcPr calcId="171234" calcMode="autoNoTable" iterate="1" iterateCount="929" iterateDelta="0.00005" fullCalcOnLoad="1" fullPrecision="0" calcOnSave="1"/>""";
    private static void Check(bool ok, string note)
    {
        if (!ok) throw new InvalidDataException(note);
    }

    private static void XmlFixture(string file, string calc, bool locked = false)
    {
        using var package = ZipFile.Open(file, ZipArchiveMode.Create);
        void Write(string path, string content)
        {
            using var output = new StreamWriter(package.CreateEntry(path).Open());
            output.Write(content);
        }
        string protection = locked ? """<workbookProtection lockStructure="1"/>""" : "";
        Write("xl/workbook.xml", $"""
            <workbook xmlns="{Main}" xmlns:r="{Rel}">
              {protection}<sheets><sheet name="计算审计" sheetId="1" r:id="rId1"/></sheets>
              {calc}<extLst/>
            </workbook>
            """);
        Write("[Content_Types].xml", "<Types/>");
        Write("_rels/.rels", "<Relationships/>");
        Write("xl/_rels/workbook.xml.rels", $"""<Relationships><Relationship Id="rId1" Type="{Rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>""");
        Write("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}"><sheetData/></worksheet>""");
    }

    private static void BinaryFixture(string file, bool manual)
    {
        using var zip = ZipFile.Open(file, ZipArchiveMode.Create);
        using var writer = new BinaryWriter(zip.CreateEntry("xl/workbook.bin").Open());
        writer.Write((byte)1);
        writer.Write7BitEncodedInt(257);
        writer.Write(new byte[257]);
        writer.Write7BitEncodedInt(157);
        writer.Write7BitEncodedInt(manual ? 28 : 26);
        writer.Write(171234);
        writer.Write(manual ? 0 : 2);
        writer.Write(manual ? 100 : 929);
        writer.Write(manual ? 1E-10 : 0.00005);
        writer.Write(0);
        writer.Write((ushort)4);
        if (manual) writer.Write((ushort)42);
        writer.Write((byte)2);
        writer.Write((byte)1);
        writer.Write((byte)19);
    }

    internal static void Run()
    {
        var graph = FormulaGraph.Build(new()
        {
            [new("Delta", 1, 1)] = "Inputs!D10",
            [new("Total", 5, 1)] = "2*Delta!A1",
            [new("Ignored", 1, 1)] = "42",
            [new("Cycle", 1, 1)] = "Inputs!D10+A1",
            [new("Child", 1, 1)] = "Cycle!A1+Total!A5"
        }, ["Inputs", "Total", "Ignored", "Child", "Delta", "Cycle"], new(), default);
        Check(RequiredSheets.Downstream(graph, ["INPUTS"]).SequenceEqual(["Delta", "Total"]),
            "Downstream refresh order or cycle isolation");

        var dir = Directory.CreateTempSubdirectory("OutputPolicy-");
        string Name(string leaf) => Path.Combine(dir.FullName, leaf);
        var ns = (XNamespace)Main;
        try
        {
            foreach (bool locked in new[] {false, true})
            {
                var audit = new RunAudit();
                audit.Scenes.Enqueue(new(2, 5, 9, 1E-10, 17, "=untrusted()", 81, 0, true, "increasing"));
                audit.Scenes.Enqueue(new(1, 5, 8, 1E-10, 0.02, "cell", 50, 0, false));
                string source = Name($"source{locked}.xlsm"), copy = Name($"copy{locked}.xlsm");
                XmlFixture(source, locked ? "" : Properties, locked);
                XmlFixture(copy, """<calcPr calcMode="manual"/>""", locked);
                UnifiedResultWriter.RestoreCalculation(source, copy, audit.Formula, audit);
                using var a = ZipFile.OpenRead(source);
                using var b = ZipFile.OpenRead(copy);
                XElement original = UnifiedResultWriter.LoadXml(a, "xl/workbook.xml");
                XElement actual = UnifiedResultWriter.LoadXml(b, "xl/workbook.xml");
                Check(XNode.DeepEquals(original.Element(ns + "calcPr"), actual.Element(ns + "calcPr")), "calcPr changed");
                var titles = actual.Descendants(ns + "sheet").Select(e => (string)e.Attribute("name")!).ToArray();
                Check(titles[0] == "计算审计" && (locked ? titles.Length == 1 : titles.Length == 2 && titles[1] != titles[0]),
                    "Audit must not overwrite a user worksheet or change protected structure");
                var mark = UnifiedResultWriter.LoadXml(b, locked ? "docProps/custom.xml" : "xl/worksheets/sheet2.xml");
                Check(mark.Value.Contains("[发散/无有限解]") && !mark.Descendants(ns + "f").Any(), "Audit missing or executable");
                if (!locked)
                {
                    var lines = mark.Descendants(ns + "row").ToArray();
                    Check(lines.Length == 3 && lines[1].Value.Contains("降级保留") && lines[2].Value.Contains("=untrusted()"), "Audit sort");
                }
            }

            var stats = new RunAudit();
            var oldPath = Name("source.xlsb");
            var newPath = Name("copy.xlsb");
            BinaryFixture(oldPath, false);
            BinaryFixture(newPath, true);
            UnifiedResultWriter.RestoreCalculation(oldPath, newPath, stats.Formula, stats);
            byte[] Part(string path)
            {
                using var file = ZipFile.OpenRead(path);
                using var r = file.GetEntry("xl/workbook.bin")!.Open();
                using var data = new MemoryStream();
                r.CopyTo(data);
                return data.ToArray();
            }
            Check(Part(oldPath).SequenceEqual(Part(newPath)) && stats.Formula.OutputCalculation.Contains("autoNoTable"),
                "Original BrtCalcProp not preserved");
            Console.WriteLine("PASS acyclic cache order, XML and binary calculation metadata, independent audit and protected fallback");
        }
        finally { dir.Delete(true); }
    }
}
