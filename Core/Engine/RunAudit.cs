using System.Collections.Concurrent;
using System.Globalization;
using System.IO;
using System.Text.Json;

namespace ExcelTurboRunner.Core.Engine;

internal sealed record SceneResult(int Worker, int Local, int Scene, double Target, double Residual,
    string Cell, int Steps, int Period, bool Native, string? Divergence = null,
    double? RelativeResidual = null, double? ToleranceRatio = null)
{
    // Older event streams contain no per-anchor metrics. Never infer a scale from a different anchor.
    public bool Degraded => Divergence != null || (ToleranceRatio is double ratio ? ratio > 1 : Residual > Target);
    internal static string Number(double v) => v.ToString("0.################E+0", CultureInfo.InvariantCulture);
    public string Tier
    {
        get
        {
            if (Divergence != null) return "[发散/无有限解]";
            if (Residual < 0) return "无活动环";
            if (!Degraded) return ToleranceRatio.HasValue ? "混合容差达标" : "≤ " + Number(Target);
            int exponent = (int)Math.Floor(Math.Log10(Residual));
            // Compare to the representable decimal boundary, including values one ULP above it.
            double boundary = double.Parse($"1E{exponent}", CultureInfo.InvariantCulture);
            if (Residual > boundary) exponent++;
            return $"1E{exponent}";
        }
    }
}

internal sealed class RunAudit
{
    internal readonly OffsetOutputs Outputs=new();
    internal readonly ConcurrentQueue<SceneResult> Scenes = new();
    internal readonly ConcurrentDictionary<int,string> Errors = new();
    internal readonly ConcurrentDictionary<int,string> IncompleteShards = new();
    internal readonly ConcurrentDictionary<int,int> UnassignedShards = new();
    internal readonly ConcurrentQueue<Handoff> Handoffs = new();
    internal readonly ConcurrentQueue<PoisonScene> Poison = new();
    internal readonly ConcurrentQueue<string> Failures = new();
    internal readonly ConcurrentDictionary<int,string> LastCopies = new();
    internal long[] Progress = [];
    internal readonly ConcurrentDictionary<int,int> LoopCounts = new();
    internal readonly FormulaTurbo.FormulaStats Formula=new();
    internal Solver.SolverStatistics Timing;
    internal int Workers;
    internal int Finished;
    internal void Capture(SceneResult entry, string file, Action<string> log)
    {
        Scenes.Enqueue(entry);
        try { File.AppendAllText(file, JsonSerializer.Serialize(entry) + Environment.NewLine); }
        catch (Exception ex) { log($"[事件流写入失败] 已保留内存记录。{ExceptionDetails.Describe(ex)}"); }
        if (entry.Degraded && entry.Divergence == null)
            log($"[精度降级保留] Worker {entry.Worker} · Scene {entry.Scene} | 目标 {SceneResult.Number(entry.Target)} -> 保留至 {entry.Tier} (实测真残差 {entry.Residual:E3}, 最差格 {entry.Cell}, 步数 {entry.Steps}) | 已保留结果继续运行");
    }
}
