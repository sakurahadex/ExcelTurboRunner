using System.IO;
using System.Runtime.CompilerServices;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

internal static class InitializationSmoke
{
    internal static void Run()
    {
        var types = typeof(MacroSheetAccess).Assembly.GetTypes()
            .Where(t => !t.ContainsGenericParameters && t.TypeInitializer != null)
            .OrderBy(t => t == typeof(MacroSheetAccess) ? 0 : 1).ToArray();
        var failures = new List<Exception>();
        foreach (var type in types)
        {
            try { RuntimeHelpers.RunClassConstructor(type.TypeHandle); }
            catch (Exception ex) { failures.Add(ex); }
        }
        if (failures.Count > 0) throw new AggregateException(failures);
        var book = new FormulaBook();
        book.Register("Tab", "Tab");
        book.Formulas[new("Tab",1,2)] = "A1*2";
        book.Analyze(default);
        foreach (var (line,unsafeAccess) in new[] {
            ("Cells(i, 3) = Range(\"B1\")", false), ("s = \"Application.Run\"", false),
            ("Application.Run proc", true), ("Application.Goto dest",true),
            ("Range(\"B2\").FormulaR1C1 = expression",true) })
        {
            string code = $"Public Sub Iterate()\nFor i = 1 To 8\nRange(\"A1\") = i\nCalculate\n{line}\nNext i\nEnd Sub";
            var (_,subs)=VbaProjectInspector.Analyze(code,"Test",true,false);
            VbaProject p = new(936,[new VbaModule("Test","Test",0,true,false,code,subs)]);
            var access=MacroSheetAccess.Analyze(p,new("Test","Iterate"),book,"Tab");
            if ((access.SkipReason!=null)!=unsafeAccess || (!unsafeAccess && !access.Transient.Contains(new("Tab",1,1))))
                throw new InvalidDataException($"{line} · {access.SkipReason}");
        }
        if (HybridCycleDetector.SmoothOuterRound("=ROUND(A1,2)")==null ||
            !FixedPointAccelerator.GenerateModule([],100,1e-10).Contains("TurboCalculate"))
            throw new InvalidDataException("Solver initialization");
        var exChain = new TypeInitializationException("Example",new InvalidOperationException("middle",new FormatException("bad data")));
        var report = new RunReport("a","b",DateTime.Now,1,1e-10);
        report.Append(ExceptionDetails.Describe(exChain));
        var rendered=report.Render(new RunAudit(),DateTime.Now,"","error");
        foreach (string text in new[]{"System.TypeInitializationException", "System.InvalidOperationException: middle", "根异常 System.FormatException: bad data"})
            if (!rendered.Contains(text)) throw new InvalidDataException("Lost exception chain");
        Console.WriteLine($"PASS .NET {Environment.Version} initialized {types.Length} types, macro access, solver and nested errors");
    }
}
