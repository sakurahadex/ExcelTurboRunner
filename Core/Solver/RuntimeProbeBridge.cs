using System.Runtime.InteropServices;

namespace ExcelTurboRunner.Core.Solver;

// Expose only formula translation and diagnostics. The probe and all numerical
// iterations run in Excel. No registration, COM server or file access is required.
[ComVisible(true), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IRuntimeProbeBridge
{
    [DispId(1)] string Qualify(string formula, string sheet, string localNames);
    [DispId(2)] string Smooth(string qualified);
    [DispId(3)] void TraceProbe(string message);
    [DispId(5)] void Capture(int callIndex, int stepIndex, double residual, string address, int iterations, int period, bool native);
    [DispId(6)] void Checkpoint(int saved, int flight, int completed, int savedCount);
    [DispId(7)] void Diverged(int callIndex, int stepIndex, string detail);
    [DispId(8)] void ResidualMetrics(int callIndex, double maxRelative, double maxRatio);
    [DispId(9)] double TemplateValue(string sheet, int row, int column, double current);
    [DispId(10)] void OutputBlock(int step,int slot,string sheet,int row,int col,int from,int to,object values);
    [DispId(4)] void Fail(string message);
}

[ComVisible(true), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRuntimeProbeBridge))]
public sealed class RuntimeProbeBridge(Action<string> log) : IRuntimeProbeBridge
{
    internal IReadOnlyDictionary<string,Engine.SheetValues>? Baseline { get; init; }
    public double TemplateValue(string sheet, int row, int column, double current)
    {
        if (Baseline == null) return current; // A single pure-formula calculation has no prior scene.
        var key = new Engine.Position(row,column);
        if (Baseline.TryGetValue(sheet, out var values))
        {
            if (values.Formulas.TryGetValue(key, out double value) && double.IsFinite(value)) return value;
            if (values.Data.TryGetValue(key, out var input) && input is double seed && double.IsFinite(seed)) return seed;
        }
        // Excel's starting value for an uncached numeric circular formula is zero.
        // The solver will still verify the original formula at the selected state.
        log($"[初值] {sheet}!{key} 无母本数值缓存，使用统一零初值并按原公式验真。");
        return 0;
    }
    internal Action<int,int,double,string,int,int,bool>? Record { get; set; }
    private (int Index, double Relative, double Ratio)? _metrics;
    public void ResidualMetrics(int callIndex, double maxRelative, double maxRatio) =>
        _metrics = (callIndex, maxRelative, maxRatio);
    internal (double? Relative, double? Ratio) Metrics(int callIndex) =>
        _metrics is { } m && m.Index == callIndex ? (m.Relative, m.Ratio) : (null, null);
    private readonly Dictionary<int,string> _divergence = [];
    public void Diverged(int callIndex, int stepIndex, string detail)
    {
        _divergence[callIndex] = detail;
        log($"[发散/无有限解] Scene {(stepIndex > 0 ? stepIndex : callIndex)} · 检测到连续发散，单独标记。{detail}");
    }
    internal string? TakeDivergence(int callIndex) =>
        _divergence.Remove(callIndex, out string? detail) ? detail : null;
    public void Capture(int callIndex, int stepIndex, double residual, string address, int iterations, int period, bool native) =>
        Record?.Invoke(callIndex, stepIndex, residual, address, iterations, period, native);
    internal Engine.OffsetOutputs? Outputs {get;init;}
    public void OutputBlock(int step,int slot,string sheet,int row,int col,int from,int to,object values)=>
        Outputs!.Capture(step,slot,sheet,row,col,from,to,values);
    internal Action<int,int,int,int>? Commit { get; init; }
    public void Checkpoint(int saved, int flight, int completed, int savedCount) =>
        Commit?.Invoke(saved, flight, completed, savedCount);
    internal string? Failure { get; private set; }
    public string Qualify(string formula, string sheet, string localNames) =>
        FormulaReferenceParser.QualifyLocalReferences(formula, sheet,
            (localNames ?? "").Split('\n', StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.OrdinalIgnoreCase));
    public string Smooth(string qualified) => HybridCycleDetector.SmoothOuterRound(qualified) ?? "";
    public void TraceProbe(string message) => log("[运行期寻环] " + message);
    public void Fail(string message)
    {
        Failure ??= message;
        log("[外推未达标] " + message + "。该分片将尝试回收已有结果。");
    }
}
