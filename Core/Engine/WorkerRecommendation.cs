using System.Runtime.InteropServices;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

internal readonly record struct SystemCapacity(int Physical, int Logical, long AvailablePhysicalMB)
{
    [StructLayout(LayoutKind.Sequential)]
    private struct MemoryStatus
    {
        internal uint Length, Load;
        internal ulong TotalPhysical, ullAvailPhys, TotalPage, AvailablePage, TotalVirtual, AvailableVirtual, Extended;
    }

    [DllImport("kernel32.dll")]
    private static extern bool GlobalMemoryStatusEx(ref MemoryStatus status);

    internal static SystemCapacity Read()
    {
        MemoryStatus status = new() { Length = (uint)Marshal.SizeOf<MemoryStatus>() };
        // MEMORYSTATUSEX.ullAvailPhys includes reclaimable standby pages.
        long available = OperatingSystem.IsWindows() && GlobalMemoryStatusEx(ref status)
            ? (long)(status.ullAvailPhys >> 20) : -1;
        return new(WorkerRecommendation.PhysicalCores, Environment.ProcessorCount, available);
    }
}

internal readonly record struct WorkerAdvice(int Cores, int MemoryLimit, string Reason)
{
    internal WorkerSelection Select(int? manual) => new(Cores, manual ?? Cores);
}

internal readonly record struct WorkerSelection(int RecommendedWorkers, int RequestedWorkers);

// Recommendations are per selection. Only hardware topology is shared between loads.
internal static class WorkerRecommendation
{
    internal static int PhysicalCores { get; } = CountCores();
    internal static int Default => PhysicalCores;

    internal static WorkerAdvice Evaluate(WorkbookWorkload load, SystemCapacity machine,
        MacroWorkload? macro = null, bool accelerate = false, bool events = false, bool thin = false,
        int? feedback = null)
    {
        int high = Math.Clamp(machine.Physical, 1, machine.Logical);
        int medium = Math.Min(high, Math.Clamp((int)Math.Ceiling(high * .75), 6, 8));
        int limit = machine.AvailablePhysicalMB < 0 ? 1 : load.MemCap(machine.AvailablePhysicalMB);
        if (limit == 0) return new(1,0,"单进程预计用量已超出内存预算，建议先释放内存");
        int total = load.TotalFormulaCount;
        bool dense = total > 0 && load.RangeAndLookupFormulaCount >= .3 * total;
        bool volatileHeavy = total > 0 && load.VolatileOrHeavyFuncCount >= .05 * total;
        bool highCost = total >= 250_000 || load.UncompressedXmlMB >= 100 ||
            (total >= 50_000 || load.UncompressedXmlMB >= 25) && (dense || volatileHeavy);
        bool moderate = total >= 25_000 || load.UncompressedXmlMB >= 15 ||
            total >= 5_000 && (dense || volatileHeavy);
        int tier = !load.HasCircularIteration ? 2 : highCost ? 0 : moderate ? 1 : 2;
        string count = total < 0 ? $"按解压大小 {load.UncompressedXmlMB:N1} MB 预估" :
            total >= 10000 ? $"{total / 10000d:0.#} 万公式" : $"{total:N0} 个公式";
        string label = !load.HasCircularIteration ? "无迭代标记" : tier switch
        {
            0 when volatileHeavy => "高易失或重函数迭代",
            0 when dense => "高区间依赖迭代",
            0 => "大型迭代",
            1 => "中型迭代",
            _ => "轻量迭代"
        };
        string reason = $"{label} · {count}";
        int saved = macro is { } m ? events ? 0 : m.Muted + (accelerate ? m.Deferred : 0)
            : thin ? load.ThinCandidates : 0;
        if (tier < 2 && total > 0 && saved >= .5 * total)
        {
            tier++;
            reason += $" · 预计{(macro == null ? "瘦身" : "静音")} {saved / (double)total:P0}，上浮一档";
        }
        else if (tier == 0) reason += " · 减少缓存争抢";
        int cores = tier switch { 0 => Math.Min(high,4), 1 => medium, _ => high };
        if (macro is { CanShard:false })
        {
            cores = 1;
            reason = macro.Value.Blocker ?? "没有可独立调度的计算循环";
        }
        else if (macro?.Steps is long steps && steps is > 0 and < 60)
        {
            cores = Math.Min(cores,(int)((steps + 7) / 8));
            reason = $"预计 {steps} 步 · 分摊进程启动开销";
        }
        if (feedback is int cap && cap < cores)
        {
            cores = cap;
            reason += " · 上次写入占比较高";
        }
        if (machine.AvailablePhysicalMB < 0) reason = "未读取到可用物理内存 · 建议串行";
        else if (limit < cores) reason = $"按内存预算建议 {limit} 核 · {reason}";
        return new(Math.Min(cores,limit),limit,reason);
    }

    internal static int Choose(int cores, int active, double share)
    {
        // At high fan-out leave more memory bandwidth and scheduler time per process.
        // Hysteresis avoids oscillating immediately back to full load.
        if (share >= 0.55) return Math.Max(1, cores / 2);
        if (share >= 0.35) return Math.Clamp(active, Math.Max(1,cores/2), cores);
        return cores;
    }

    internal static int? Feedback(int workers, SolverStatistics stats)
    {
        double combined = stats.WriteSeconds + stats.CalcSeconds;
        return stats.Rounds >= 8 && combined >= 0.010
            ? Choose(PhysicalCores,workers,stats.WriteSeconds / combined) : null;
    }

    internal static string Observe(int workers, SolverStatistics stats)
    {
        double combined = stats.WriteSeconds + stats.CalcSeconds;
        double share = combined > 0 ? stats.WriteSeconds / combined : 0;
        string hint = Feedback(workers,stats) is int cap ? $"写入负载建议上限 {cap} 个 Worker" : "样本不足，保留静态推荐";
        double factor = 1000d / Math.Max(1,stats.Rounds);
        return $"[并发建议] 物理核心 {PhysicalCores} · 每轮锚点写入 {stats.WriteSeconds * factor:F3} ms（{share:P1}） · 重算 {stats.CalcSeconds * factor:F3} ms · {hint}";
    }

    [DllImport("kernel32", SetLastError = true)]
    private static extern bool GetLogicalProcessorInformationEx(int relation, [Out] byte[]? data, ref uint length);

    private static int CountCores()
    {
        const int processorCore = 0;
        int logical = Environment.ProcessorCount;
        int fallback = Math.Max(1, logical / 2);
        if (!OperatingSystem.IsWindows()) return fallback;
        uint length = 0;
        GetLogicalProcessorInformationEx(processorCore, null, ref length);
        if (length is < 8 or > 16_777_216) return fallback;
        var data = new byte[length];
        if (!GetLogicalProcessorInformationEx(processorCore, data, ref length)) return fallback;
        int count = 0;
        for (int offset = 0; offset + 8 <= length;)
        {
            int bytes = BitConverter.ToInt32(data, offset + 4);
            if (bytes < 8 || bytes > length - offset) return fallback;
            if (BitConverter.ToInt32(data, offset) == processorCore) count++;
            offset += bytes;
        }
        return count > 0 ? Math.Min(logical, count) : fallback;
    }
}
