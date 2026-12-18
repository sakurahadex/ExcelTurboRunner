using ExcelTurboRunner.Core.Contracts;
using ExcelTurboRunner.Core.Engine;

namespace ExcelTurboRunner.Core.Columnar;

internal static class ColumnarInspection
{
    // One shared SoA store and shared lookup tables. Budget scratch space per
    // managed thread, independently of the Excel instance estimator.
    internal static WorkerAdvice Recommend(WorkbookWorkload profile,SystemCapacity capacity)
    {
        int logical=Math.Max(1,capacity.Logical);
        int physical=Math.Clamp(capacity.Physical,1,logical);
        long formulas=Math.Max(0,profile.TotalFormulaCount);
        // Fixed process overhead plus an allowance for column arrays, text and indexes.
        double sharedMB=96+Math.Max(formulas*64d/(1024*1024),profile.UncompressedXmlMB*0.6);
        const int scratchMB=32;
        double remaining=capacity.AvailablePhysicalMB*0.7-sharedMB;
        int limit=capacity.AvailablePhysicalMB<0?logical:(int)Math.Clamp(remaining/scratchMB,1,logical);
        int chunks=profile.TotalFormulaCount<0?physical:(int)Math.Max(1,(formulas+4095)/4096);
        int threads=Math.Min(Math.Min(physical,chunks),limit);
        string reason=$"列式直算 · 共享数据预计 {sharedMB:N0} MB · 建议 {threads} 条计算线程";
        if(capacity.AvailablePhysicalMB>=0 && remaining<scratchMB)reason+=" · 可用内存偏紧";
        return new(threads,limit,reason);
    }

    internal static InspectionReport Describe(ColumnarResult scan)
    {
        var store=scan.Store;
        var graph=scan.Graph;
        int Count(long n)=>(int)Math.Min(n,int.MaxValue);
        var profile=new WorkbookWorkload(store.UncompressedXmlMB,Count(store.FormulaCount),store.Iterate || !graph.IsDag,
            Count(graph.RangeCount),Count(graph.HeavyCount));
        string text=$"列式检查引用完成    {scan.Milliseconds:N0} ms\n\n"+
            $"工作表 {store.SheetIds.Count}    公式格 {store.FormulaCount:N0}    共享公式格 {store.SharedFormulaCount:N0}\n"+
            $"已归并 {store.Blocks.Count:N0} 个列块    独立模板 {store.DistinctFormulaTemplateCount:N0}（原始 {store.OriginalBlockCount:N0} 块）\n"+
            $"调度边 {graph.EdgeCount:N0}    列枢纽 {graph.HubCount:N0}    枢纽边 {graph.HubEdges:N0}    复核候选环 {graph.RefinedComponents:N0}\n"+
            $"拓扑分层 {graph.Layers.Count:N0} 层    静态候选环路 {graph.Cycles.Count:N0}    其中依赖条件分支 {graph.ConditionalCycles:N0}\n"+
            $"可哈希聚合 {graph.AggregateBlocks:N0} 块    可哈希查表 {graph.LookupBlocks:N0} 块\n"+
            $"动态引用 {graph.DynamicBlocks:N0} 块    需兜底 {graph.FallbackBlocks:N0} 块    未解析表名 {graph.MissingSheets.Count:N0}\n"+
            $"calcMode  {store.Mode}    iterate  {(store.Iterate?1:0)}";
        return new(text,profile);
    }
}
