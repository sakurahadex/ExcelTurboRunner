using System.Text.RegularExpressions;
using ExcelTurboRunner.Core.Parser;

namespace ExcelTurboRunner.Core.Engine;

// The progress estimate never substitutes for verified traversal.
internal sealed class CalculationProgress(int workers, long? estimate)
{
    // Phase weights remain part of the legacy pool event for existing callers.
    // Only measured step fractions are exposed as percentages in the UI.
    internal (string Text,double? Percent) Display(long completed,int active,TimeSpan elapsed)
    {
        var suffix=$"（活跃 Worker: {active}/{workers}）";
        if(estimate is >0 && completed<=estimate)
            return ($"正在计算 · 已完成 {completed} / {estimate} 步{suffix}",100d*completed/estimate.Value);
        string average=completed>0?$"{elapsed.TotalSeconds/completed:F1} s/步":"等待首步";
        return ($"正在计算 · 已完成 {completed} 步 · 均摊 {average} {suffix}",null);
    }

    private double _percent = 20;
    internal double Update(long completed, bool closing, bool hasCalculation = false)
    {
        double fraction = estimate is > 0
            ? Math.Min(1, (double)completed / estimate.Value)
            : completed / (completed + Math.Max(12.0, 4.0 * workers));
        _percent = Math.Max(_percent, closing ? 90 : Math.Max(hasCalculation ? 21 : 20,20 + 68 * fraction));
        return _percent;
    }
}

internal static partial class BlindShardExecutor
{
    private static readonly Regex ConstantLoop = Pattern(
        @"^For\s+\w+[%&^!]?\s*=\s*([+-]?\d+)&?\s+To\s+([+-]?\d+)&?(?:\s+Step\s+([+-]?\d+)&?)?\s*$");

    internal static long? EstimateSteps(VbaProject project, MacroTarget target, ShardPlan plan)
    {
        // A procedure called multiple times may have different bounds each time.
        string root = ShardPlan.Key(target.Module, target.Procedure);
        if (!plan.HasCalculate || !plan.LoopOwners.SetEquals([root])) return null;
        var module = project.Modules.First(m => Names.Equals(m.Name, target.Module) && m.IsStandard);
        var proc = module.Procedures.First(p => Names.Equals(p.Name,target.Procedure));
        try
        {
            var gates = FindGates(module.Source, proc, plan.CalculateCalls, plan.StatusCallbacks);
            var stack = new Stack<long?>();
            long? product = 1;
            long total = 0;
            foreach (var s in Body(module.Source, proc))
            {
                if (For.IsMatch(s.Code))
                {
                    stack.Push(product);
                    var m = ConstantLoop.Match(s.Code);
                    int step = 1;
                    if (!m.Success || !int.TryParse(m.Groups[1].Value,out int start) ||
                        !int.TryParse(m.Groups[2].Value,out int end) ||
                        (m.Groups[3].Success && !int.TryParse(m.Groups[3].Value,out step)) ||
                        step == 0 || (end - (long)start) * step < 0) product = null;
                    else product = checked(product * (1 + (end - (long)start) / step));
                }
                else if (Regex.IsMatch(s.Code, @"(?i)^Next\b", RegexOptions.NonBacktracking)) product = stack.Pop();
                if (!gates.Any(g => g.After == s.Last)) continue;
                if (!product.HasValue) return null;
                total = checked(total + product.Value);
            }
            return total > 0 ? total : null;
        }
        catch (Exception ex) when (ex is NotSupportedException or OverflowException or RegexMatchTimeoutException)
        {
            return null;
        }
    }
}
