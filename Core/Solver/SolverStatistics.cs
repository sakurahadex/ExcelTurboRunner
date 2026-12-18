namespace ExcelTurboRunner.Core.Solver;

// 与 ModTurboSolver.TurboReport 的数组顺序一致。无活动环及周期裁决单独计数。
internal readonly record struct SolverStatistics(long Calls, long Converged, long SuccessSteps,
    long PeakSteps, long Fallbacks, long Stalls, long FallbackSteps,
    long Orbits, long MaxPeriod, long PeakOrbitSteps, double WorstOrbitResidual,
    long TearCount, double MaxFinalResidual, long NoCycle)
{
    internal long Rounds { get; init; }
    internal double WriteSeconds { get; init; }
    internal double CalcSeconds { get; init; }
    internal long Skipped { get; init; }
    internal long ColdRetries { get; init; }

    internal string Timing() => FormattableString.Invariant(
        $"[单轮计时] rounds={Rounds} write_s={WriteSeconds:F8} calculate_s={CalcSeconds:F8} skipped={Skipped} cold={ColdRetries}");

    internal static SolverStatistics Read(Array report)
    {
        if (report.Rank != 1 || report.Length is not (14 or 19))
            throw new InvalidOperationException("外推求解统计格式不匹配。");
        double Number(int index)
        {
            object? raw = report.GetValue(report.GetLowerBound(0) + index);
            if (raw is not (double or float or decimal or int or long or short or byte) ||
                !double.IsFinite(Convert.ToDouble(raw)))
                throw new InvalidOperationException($"[统计无效] 外推报告第 {index+1} 项缺失或非有限数。");
            return Convert.ToDouble(raw);
        }
        long Value(int index) => checked((long)Number(index));
        var stats = new SolverStatistics(Value(0), Value(1), Value(2), Value(3), Value(4), Value(5), Value(6),
            Value(7), Value(8), Value(9), Number(10),
            Value(11), Number(12), Value(13));
        return report.Length == 14 ? stats : stats with
        {
            Rounds = Value(14), WriteSeconds = Number(15), CalcSeconds = Number(16),
            Skipped = Value(17), ColdRetries = Value(18)
        };
    }

    internal static SolverStatistics FromScenes(IReadOnlyList<Engine.SceneResult> scenes, long anchors)
    {
        var exact = scenes.Where(x=>x.Residual >= 0 && !x.Degraded).ToArray();
        var cycles = scenes.Where(x=>x.Period > 0).ToArray();
        return new(scenes.Count,exact.Length,exact.Sum(x=>(long)x.Steps),exact.Select(x=>x.Steps).DefaultIfEmpty().Max(),
            scenes.Count(x=>x.Native),0,0,cycles.Length,cycles.Select(x=>x.Period).DefaultIfEmpty().Max(),
            cycles.Select(x=>x.Steps).DefaultIfEmpty().Max(),cycles.Select(x=>x.Residual).DefaultIfEmpty().Max(),
            anchors,exact.Select(x=>x.Residual).DefaultIfEmpty().Max(),scenes.Count(x=>x.Residual < 0));
    }

    internal static SolverStatistics Combine(IEnumerable<SolverStatistics> reports) =>
        reports.Aggregate(default(SolverStatistics), (a, b) =>
            new SolverStatistics(a.Calls + b.Calls, a.Converged + b.Converged, a.SuccessSteps + b.SuccessSteps,
                Math.Max(a.PeakSteps, b.PeakSteps), a.Fallbacks + b.Fallbacks, a.Stalls + b.Stalls,
                a.FallbackSteps + b.FallbackSteps, a.Orbits + b.Orbits, Math.Max(a.MaxPeriod, b.MaxPeriod),
                Math.Max(a.PeakOrbitSteps, b.PeakOrbitSteps), Math.Max(a.WorstOrbitResidual, b.WorstOrbitResidual),
                Math.Max(a.TearCount,b.TearCount), Math.Max(a.MaxFinalResidual,b.MaxFinalResidual), a.NoCycle + b.NoCycle)
            {
                Rounds = a.Rounds + b.Rounds, WriteSeconds = a.WriteSeconds + b.WriteSeconds,
                CalcSeconds = a.CalcSeconds + b.CalcSeconds, Skipped = a.Skipped + b.Skipped,
                ColdRetries = a.ColdRetries + b.ColdRetries
            });

    internal string Verification(double target = 1E-10)
    {
        string average = Converged == 0 ? "—" : $"{(double)SuccessSteps / Converged:F1}";
        string worst = Converged == 0 ? "无收敛样本" : MaxFinalResidual.ToString("E3", System.Globalization.CultureInfo.InvariantCulture);
        string status = Calls > 0 && Calls == Converged
            ? "全部调用通过逐锚点混合容差验证" : "未通过全部调用混合容差验证";
        status += $"（绝对 {target:G}，相对 {FixedPointAccelerator.RelativeTolerance:G}）";
        return $"[核武器收敛验真] 循环锚点数量: {TearCount} | 总场景: {Calls} | 核武器精确收敛: {Converged} | ROUND周期裁决: {Orbits} | 原生尝试: {Fallbacks} | 无活动环: {NoCycle} | 平均步数: {average} | 达标场景最大真值残差: {worst} | {status}";
    }

    internal string Summary()
    {
        string timing = Converged == 0 ? "平均 — | 峰值 —" :
            FormattableString.Invariant($"平均 {(double)SuccessSteps / Converged:F1} 步收敛 | 峰值 {PeakSteps} 步");
        string orbits = Orbits == 0 ? "周期裁决 0 次" :
            $"周期裁决 {Orbits} 次（最长周期 {MaxPeriod}，最多 {PeakOrbitSteps} 步，最大真残差 {WorstOrbitResidual:G8}）";
        return $"[外推求解统计] 共求解 {Calls} 次 | 收敛 {Converged} 次 | {timing} | {orbits} | 原生尝试 {Fallbacks} 次" +
               $" | 降级保留 {Calls - Converged - NoCycle} 次";
    }
}
