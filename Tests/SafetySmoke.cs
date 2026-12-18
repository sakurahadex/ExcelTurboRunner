using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

internal static class SafetySmoke
{
    internal static void Offline()
    {
        static void Check(bool ok, string detail)
        {
            if (!ok) throw new InvalidOperationException(detail);
        }
        var book = new FormulaBook();
        book.Register("Control","a");
        book.Register("Values","b");
        book.Register("Output","c");
        book.Names[("", "DRIVER")] = "='Values'!$A$3";
        var target = new MacroTarget("Batch","Compute");
        static VbaProject Project(string source)
        {
            var (_,procs) = VbaProjectInspector.Analyze(source,"Batch",true,false);
            return new VbaProject(936,[new VbaModule("Batch","Batch",0,true,false,source,procs)]);
        }
        const string source = """
            Sub Compute()
              Worksheets("CONTROL").Range("A1") = 0
              For k = 1 To 339
                Worksheets("control").Range("A1").Value2 = k
                Worksheets("control").Cells(4, "C") = k
                ThisWorkbook.Names("Driver").RefersToRange.Value2 = k
                Worksheets("control").Range("F3") = k
                Calculate
                Worksheets("Output").Cells(k,3) = Worksheets("Values").Range("B4")
                Worksheets("Output").Range("G3") = k
              Next k
              Worksheets("control").Range("F3") = 1
            End Sub
            """;
        var project = Project(source);
        var access = MacroSheetAccess.Analyze(project,target,book,"Output");
        Check(access.SkipReason == null && access.Accessed.SetEquals(book.Sheets.Keys),
            "Read/write discovery " + access.SkipReason);
        Check(access.Transient.SetEquals([new("Control",1,1),new("Control",4,3),new("Values",3,1)]),
            "Invalid input set " + string.Join(",",access.Transient));
        var changes = new WorkbookDelta
        {
            ["control"] = new() { [new(1,1)] = 2, [new(4,3)] = null, [new(3,6)] = 1 },
            ["VALUES"] = new() { [new(3,1)] = 3 },
            ["Output"] = new() { [new(5,3)] = 0, [new(3,7)] = 9 }
        };
        Check(access.ExcludeInputs(changes) == 3 && changes.Count == 2 &&
            changes["CONTROL"].Count == 1 && changes["Output"].Count == 2, "Transient write filter");
        Check(MacroSheetAccess.Analyze(Project(source.Replace("\"control\"","tabName")),target,book,"Output")
            .SkipReason != null,"Dynamic sheet must disable muting");
        const string loop = "Sub Compute()\nFor k = 1 To 339\nCalculate\nNext k\nEnd Sub";
        long? Estimate(string macro)
        {
            var p = Project(macro);
            return BlindShardExecutor.EstimateSteps(p,target,BlindShardExecutor.Plan(p,target,10));
        }
        Check(Estimate(loop) == 339 && Estimate(loop.Replace("1 To 339","17 To 3 Step -2")) == 8 &&
              Estimate(loop.Replace("339","limit")) == null &&
              Estimate(loop.Replace("For k","For t = 1 To 2\nFor k").Replace("Next k","Next k\nNext t")) == 678, "Loop estimates");
        var meter = new CalculationProgress(10,339);
        double p = meter.Update(325,false);
        Check(p > 84 && p < 90 && meter.Update(5,false) == p && meter.Update(339,true) == 90, "Progress or retry");
        var dynamicMeter = new CalculationProgress(10,null);
        Check(dynamicMeter.Update(1,false) > 20 && dynamicMeter.Update(325,false) > 75 &&
              dynamicMeter.Update(90000,false) < 90 && dynamicMeter.Update(0,true) == 90, "Dynamic progress");
        double ulp = Math.BitIncrement(1E6) - 1E6;
        var bridge = new RuntimeProbeBridge(_=>{});
        var template = new SheetValues();
        template.Formulas[new(5,3)] = 42.25;
        var lazy = new RuntimeProbeBridge(_=>{}) { Baseline = new Dictionary<string,SheetValues>(StringComparer.OrdinalIgnoreCase) { ["Node"]=template } };
        Check(lazy.TemplateValue("NODE",5,3,9) == 42.25 && lazy.TemplateValue("Node",5,3,-120) == 42.25 &&
            lazy.TemplateValue("Node",6,3,123) == 0, "Worker-specific lazy seed");
        Check(WorkerRecommendation.Choose(8,8,0.8)==4 && WorkerRecommendation.Choose(8,4,0.45)==4 &&
            WorkerRecommendation.Choose(8,4,0.2)==8 && WorkerRecommendation.Choose(1,1,0.9)==1, "Worker feedback");
        bridge.ResidualMetrics(1,ulp/1E6,ulp/(1E-10 + FixedPointAccelerator.RelativeTolerance*1E6));
        var m = bridge.Metrics(1);
        var scene = new SceneResult(1,1,1,1E-10,ulp,"A1",1,0,false,null,m.Relative,m.Ratio);
        Check(bridge.Metrics(2).Ratio == null && !scene.Degraded && scene.Steps == 1 &&
              (scene with { ToleranceRatio = 1.01 }).Degraded && (scene with { ToleranceRatio = null }).Degraded,
              "Per-anchor acceptance / backward compatibility");
        Check(!SolverStatistics.FromScenes([scene],1).Verification().Contains("未通过"), "Absolute residual veto");
        var audit = new RunAudit { Workers = 2, Finished = 1 };
        audit.Scenes.Enqueue(scene);
        audit.Scenes.Enqueue(scene with { Scene=2, Divergence="replay", Native=true });
        audit.IncompleteShards[2] = "0/4";
        var report = new RunReport("t","m",DateTime.Now,2,1E-10).Render(audit,DateTime.Now,"","失败");
        Check(report.Contains("存在漏算分片，结果不完整") && report.Contains("0/4") &&
              report.Contains("混合容差（精确达标） | 1") && report.Contains("最大相对残差") &&
              report.Contains("[发散/无有限解]") && !report.Contains("1E-9 档位"),"Run Log categories");
        Console.WriteLine("PASS transient inputs, dynamic references, progress, ULP, divergence and incomplete report");
    }
}
