using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Parser;

internal static class BufferedCheckpointSmoke
{
    internal static void Offline()
    {
        static void Check(string source, bool deferred)
        {
            var (_, procedures) = VbaProjectInspector.Analyze(source, "Batch", true, false);
            var project = new VbaProject(936, [new VbaModule("Batch", "Batch", 0, true, false, source, procedures)]);
            var plan = BlindShardExecutor.Plan(project, new MacroTarget("Batch", "RunCases"), 3);
            if (plan.Workers != 3 || plan.SkipWorkbookSave != deferred || (deferred && !plan.Buffered))
                throw new InvalidOperationException($"Unexpected checkpoint plan {plan.Reason}\n{source}");

            var vba = BlindShardExecutor.Counter(plan, 1);
            if (vba.Contains("ThisWorkbook.Save") == deferred || vba.Contains("DateAdd(\"s\", 30") == deferred ||
                vba.Contains("lastSavedStep = turboStep") == deferred ||
                !vba.Contains("If OwnsStep Then observer.Checkpoint lastSavedStep, turboStep") ||
                !vba.Contains("executedInRun = executedInRun + 1") ||
                !vba.Contains("observer.Checkpoint lastSavedStep, 0, executedInRun, savedCount") ||
                !vba.Contains("FinishShard = Array(turboStep, executedInRun)"))
                throw new InvalidOperationException("Checkpoint/progress generation failed\n" + vba);
        }

        const string batch = """
            Sub RunCases()
                Dim pos As Long
                ReDim amounts(7, 10) As Variant
                Dim tags(7, 1) As Variant
                pos = 1
                For grp = 1 To 2
                    For sample = 1 To 3
                        Range("Parameter").Value2 = sample
                        Application.Calculate
                        tags(pos, 1) = grp
                        For col = 1 To 5
                            amounts(pos, col + 4) = Cells(col, 2).Value
                        Next col
                        pos = pos + 1
                    Next sample
                Next grp
                Worksheets("Preview").Range("G8").Resize(7, 1).Value = tags
                Range("ResultArea").Value2 = _
                    AMOUNTS ' case-insensitive
            End Sub
            """;
        Check(batch, true);
        Check(batch.Replace("Sub RunCases()", "Sub RunCases()\nCall MakeRows\nEnd Sub\nSub MakeRows()"), true);
        Check(batch.Replace("tags(pos, 1) = grp", "Cells(sample, 5).Value2 = grp"), false);
        const string direct = """
            Sub RunCases()
                Dim scratch(5, 2) As Variant
                For idx = 1 To 5
                    Calculate
                    scratch(idx, 1) = idx
                Next idx
                Range("ExportArea").Value = scratch
            End Sub
            """;
        Check(direct, true);
        Check(direct.Replace("scratch(idx, 1)", "Cells(idx, 2).Value2"), false);
        Check(direct.Replace(".Value = scratch", ".Value = \"scratch\""), false);
        Check(direct.Replace("Range(\"ExportArea\")", "' Range(\"ExportArea\")"), false);
        Check(direct.Replace("Range(\"ExportArea\").Value = scratch", "other = scratch"), false);
        Console.WriteLine("PASS deferred array writes skip workbook saves and retain step verification");
    }
}
