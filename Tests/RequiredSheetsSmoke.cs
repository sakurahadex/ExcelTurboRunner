using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

internal static class RequiredSheetsSmoke
{
    internal static void Offline()
    {
        static void Check(bool value, string reason)
        {
            if (!value) throw new InvalidOperationException(reason);
        }
        Dictionary<CellId, string> formulas = new()
        {
            [new("Entry", 1, 1)] = "SUM(Rates)+OFFSET('Base tab'!A1,ExitData!A2,0)+IF(TRUE,1,0)",
            [new("ExitData", 5, 1)] = "12",
            [new("Base tab", 4, 1)] = "'O''Brien'!A2",
            [new("O'Brien", 2, 1)] = "1",
            [new("Local", 3, 1)] = "Entry!A1",
            [new("Global", 3, 1)] = "2",
            [new("Driver", 3, 1)] = "Origin!A1",
            [new("Origin", 1, 1)] = "Driver!A3",
            [new("Consolidated", 1, 1)] = "Entry!A1",
            [new("Consolidated", 2, 1)] = "A1+1",
            [new("Unrelated", 9, 1)] = "1"
        };
        var sheets = formulas.Keys.Select(c => c.Sheet).Distinct().Append("Blank");
        Dictionary<(string, string), string> names = new()
        {
            [("", "Rates")] = "Global!$A$3",
            [("Entry", "rates")] = "ThroughName",
            [("", "ThroughName")] = "Local!$A$1:$A$5"
        };
        FormulaGraph MakeGraph() => FormulaGraph.Build(formulas, sheets, names, default);
        TearCellInfo[] anchors = [new(new("Driver", 3, 1), "=Origin!A1", "=Origin!A1", 1, 1, 1, false)];
        var graph = MakeGraph();
        var access = new MacroSheetAccess();
        access.Accessed.UnionWith(["eNtRy","Blank"]);
        access.BeforeCalculate.UnionWith(access.Accessed);
        var muted = RequiredSheets.Split(graph, access, anchors).Tier0;
        Check(muted.Count == 3 && muted["consolidated"] == 2 && muted["Global"] == 1 &&
              muted["Unrelated"] == 1, "Upstream closure, scoped names, OFFSET base or anchor");
        Check(RequiredSheets.Split(graph, new(), anchors).SkipReason != null, "No known entry");
        Check(RequiredSheets.Split(graph, new() { Accessed = { "Missing" } }, anchors).SkipReason != null, "Unknown entry");
        formulas[new("Consolidated", 2, 1)] = "INDIRECT(A1)";
        Check(RequiredSheets.Split(MakeGraph(), access, anchors).SkipReason != null,"Unknown cross-sheet reference");
        formulas[new("Consolidated", 2, 1)] = "A1+1";
        foreach (var unknown in new[] { "INDIRECT(A1)", "'[1]External'!A1", "MyFunction(A1)", "MissingName", "TableX[Cost]",
                     "SUM('ExitData:Global'!A1)", "SUM(ExitData:Global!A1)", "" })
        {
            formulas[new("O'Brien", 2, 1)] = unknown;
            Check(RequiredSheets.Split(MakeGraph(), access, anchors).SkipReason != null, "Opaque upstream " + unknown);
        }
        Console.WriteLine("PASS sheet closure, offsets, scoped names, anchors and opaque dependencies");
        Stages();
    }

    internal static void Stages()
    {
        var book = new FormulaBook();
        foreach (string tab in new[] { "S", "Param", "X", "Y", "In", "Out", "Z", "Mirror" }) book.Register(tab,tab);
        book.Names[("", "FIELD")] = "='Param'!$C$3";
        book.Formulas.Add(new("S",2,2),"Param!C3 + 0.97*S!B2");
        book.Formulas.Add(new("Y",1,1),"X!A1+1");
        book.Formulas.Add(new("X",1,1),"S!B2*2");
        book.Formulas.Add(new("In",1,1),"3");
        book.Formulas.Add(new("Z",1,1),"Out!C9*2");
        book.Formulas.Add(new("Mirror",1,1),"Z!A1+1");
        var graph = FormulaGraph.Build(book.Formulas,book.Sheets.Keys,book.Names,default);
        TearCellInfo[] anchors = [new(new("S",2,2),"=Param!C3+0.97*B2","=Param!C3+0.97*S!B2",1,1,1,false)];
        const string macro = """
            Public Sub Main()
              Call Batch
            End Sub
            Private Sub Batch()
              For t = 1 To 4
                Range("Field").Value = t + Worksheets("In").Range("A1").Value
                If t > 2 Then
                  Call Calculate
                Else
                  Application.Calculate
                End If
                Worksheets("OUT").Cells(t + 5, 3) = Worksheets("Y").Range("A1")
              Next t
            End Sub
            """;
        MacroSheetAccess Parse(string source)
        {
            var (_,procs) = VbaProjectInspector.Analyze(source,"TestModule",true,false);
            var project = new VbaProject(936,[new VbaModule("TestModule","TestModule",0,true,false,source,procs)]);
            return MacroSheetAccess.Analyze(project,new("TestModule","Main"),book,"In");
        }
        var access = Parse(macro);
        var plan = RequiredSheets.Split(graph,access,anchors);
        if (plan.SkipReason != null || !plan.Tier1.SetEquals(["S","Param","In","Out"]) ||
            !plan.Tier2.SequenceEqual(["X","Y"]) || plan.Tier0.Count != 2 ||
            !plan.Tier0.ContainsKey("mirror") || !plan.Tier0.ContainsKey("Z") ||
            !access.Transient.SetEquals([new("Param",3,3)]) ||
            !access.Writes.SetEquals(["Out","Param"]) || !access.Reads.SetEquals(["Y","In"]))
            throw new InvalidOperationException("Tier split, read/write AST or transient input failure " + plan.SkipReason);
        if (!RequiredSheets.Downstream(graph,["out"]).SequenceEqual(["Z","Mirror"]) ||
            RequiredSheets.Downstream(graph,["Param"]).Count > 0)
            throw new InvalidOperationException("Topological refresh must not enter SCCs or their dependents");
        var invalid = Parse(macro.Replace("\"Y\"","dynamicTitle"));
        if (RequiredSheets.Split(graph,invalid,anchors).SkipReason == null || invalid.Transient.Count != 0)
            throw new InvalidOperationException("Unresolved sheet must bypass all muting");
        if (Parse(macro.Replace("Next t","Next t\nRange(\"Field\") = 42")).Transient.Count != 0)
            throw new InvalidOperationException("Post-loop output incorrectly identified as transient");
        string shared = macro.Replace("\"OUT\"","\"Param\"");
        if (Parse(shared).Transient.Count != 0 ||
            !Parse(shared.Replace("t + 5, 3", "t + 5, 7")).Transient.SetEquals([new("Param",3,3)]))
            throw new InvalidOperationException("Possible same-column writes must protect outputs, disjoint columns must not");
        Console.WriteLine("PASS sheet tiers, dynamic fallback, named input isolation and acyclic downstream order");
    }
}
