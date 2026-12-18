using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

internal sealed record SheetTiers(IReadOnlyDictionary<string, int> Tier0, IReadOnlySet<string> Tier1,
    IReadOnlyList<string> Tier2, string? SkipReason);

internal static class RequiredSheets
{
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;

    // Worksheet.EnableCalculation is all-or-nothing. Retain the complete upstream
    // closure of each protected sheet, including references to non-formula cells.
    internal static SheetTiers Split(FormulaGraph graph, MacroSheetAccess access, IReadOnlyList<TearCellInfo> anchors) =>
        SplitBySheet(graph, access, anchors.Select(a => a.Cell.Sheet).Distinct(Names).ToArray());

    internal static SheetTiers SplitBySheet(FormulaGraph graph, MacroSheetAccess access, IReadOnlyCollection<string> anchors)
    {
        static SheetTiers Skip(string reason) => new(new Dictionary<string,int>(Names), new HashSet<string>(Names), [], reason);
        if (access.SkipReason != null) return Skip(access.SkipReason);
        if (access.Accessed.Count == 0) return Skip("没有可确认的工作表访问");
        var inputs = graph.InputsBySheet;
        if (inputs.Any(pair => pair.Value.Unknown)) return Skip("公式依赖无法静态闭合");
        if (access.Accessed.Concat(anchors).Any(s => !inputs.ContainsKey(s)))
            return Skip("工作表依赖不在当前工作簿中");

        HashSet<string> Upstream(IEnumerable<string> roots)
        {
            var reached = roots.ToHashSet(Names);
            var pending = new Stack<string>(reached);
            while (pending.TryPop(out var page))
                foreach (var parent in inputs[page].Parents)
                    if (reached.Add(parent)) pending.Push(parent);
            return reached;
        }

        // Neither writes nor reads that can precede Calculate qualify for deferral.
        // Without a known anchor set there may only be a runtime probe. In that
        // case keep every accessed sheet live, as well as every possible SCC.
        var needed = Upstream(access.Accessed.Concat(anchors));
        var core = anchors.Count == 0 ? needed : Upstream(anchors
            .Concat(access.Writes).Concat(access.BeforeCalculate));
        var later = needed.Where(s => !core.Contains(s) && inputs[s].FormulaCount > 0).ToHashSet(Names);
        var cyclic = CyclicSheets(graph);
        if (cyclic.Any(s => !core.Contains(s))) return Skip("检测到核心层以外的潜在循环依赖");
        var ordered = Order(graph, later, cyclic);
        if (ordered.Count != later.Count) return Skip("下游工作表无法安全地按依赖排序");

        var muted = new Dictionary<string, int>(Names);
        foreach (var (sheet, info) in inputs)
            if (!needed.Contains(sheet) && info.FormulaCount > 0) muted.Add(sheet, info.FormulaCount);
        core.UnionWith(needed.Where(s => inputs[s].FormulaCount == 0));
        return new(muted, core, ordered, null);
    }

    // A sheet-level edge A -> B is retained even when B only contains the
    // output values changed by the macro. Include safe same-sheet formulas.
    internal static IReadOnlyList<string> Downstream(FormulaGraph graph, IEnumerable<string> changedSheets)
    {
        var changed = changedSheets.ToHashSet(Names);
        var result = new List<string>();
        foreach (string page in Order(graph, graph.InputsBySheet.Keys.ToHashSet(Names), CyclicSheets(graph)))
        {
            var inputs = graph.InputsBySheet[page];
            if (inputs.FormulaCount == 0 || !changed.Contains(page) && !inputs.Parents.Overlaps(changed)) continue;
            changed.Add(page);
            result.Add(page);
        }
        return result;
    }

    private static HashSet<string> CyclicSheets(FormulaGraph graph) =>
        graph.Cycles.SelectMany(group => group).Select(n => n.Cell.Sheet).ToHashSet(Names);

    // An opaque sheet, an unresolved SCC or a cross-sheet ordering ambiguity
    // never enters the queue. All dependent sheets then also remain blocked.
    private static List<string> Order(FormulaGraph graph, HashSet<string> candidates, HashSet<string> cyclic)
    {
        var count = new Dictionary<string,int>(Names);
        var consumers = new Dictionary<string,List<string>>(Names);
        var ready = new Queue<string>();
        foreach (var (page, inputs) in graph.InputsBySheet)
        {
            if (!candidates.Contains(page) || inputs.Unknown || cyclic.Contains(page)) continue;
            int degree = 0;
            foreach (string parent in inputs.Parents)
            {
                if (!candidates.Contains(parent)) continue;
                if (!consumers.TryGetValue(parent, out var list)) consumers[parent] = list = [];
                list.Add(page);
                degree++;
            }
            count.Add(page, degree);
            if (degree == 0) ready.Enqueue(page);
        }
        var result = new List<string>();
        while (ready.TryDequeue(out string? page))
        {
            result.Add(page);
            if (consumers.TryGetValue(page, out var children))
                foreach (var child in children)
                    if (--count[child] == 0) ready.Enqueue(child);
        }
        return result;
    }
}
