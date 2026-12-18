using System.Runtime.InteropServices;
using ExcelTurboRunner.Core.Engine;

namespace ExcelTurboRunner.Core.Solver;

public sealed record TearCellInfo(CellId Cell, string OriginalFormula, string ShadowFormula,
    double CachedValue, int ShadowRow, int Weight, bool UseFormula2)
{
    public string Coordinate => Cell.ToString();
    public string? SmoothFormula { get; init; }
    public bool HasSmoothFlag => SmoothFormula != null;
    public string Summary => OriginalFormula.Length <= 96 ? OriginalFormula : OriginalFormula[..95] + "…";
}

/// <summary>每个 Worker 独立创建探针，只能对其临时副本调用。返回值不持有 COM 引用。</summary>
public sealed class HybridCycleDetector
{
    public const int MaxTearCells = 300;
    private readonly Action<string> _log;
    public const string ShadowName = "__TurboShadow";
    private readonly Dictionary<CellId, int> _weights;
    private readonly Dictionary<CellId, IReadOnlyList<CycleNode>> _components = [];
    private readonly FormulaGraph? _graph;
    public string? FallbackReason { get; private set; }
    public IReadOnlyList<TearCellInfo> AttemptedCells { get; private set; } = [];
    public static FormulaGraph Analyze(string path) => FormulaGraph.Read(path);

    // 只剥离完整的最外层调用。忽略名称、字符串、数组常量及嵌套函数里的逗号。
    internal static string? SmoothOuterRound(string formula)
    {
        if (!(formula.StartsWith("=ROUND(", StringComparison.OrdinalIgnoreCase) ||
              formula.StartsWith("=ROUNDUP(", StringComparison.OrdinalIgnoreCase) ||
              formula.StartsWith("=ROUNDDOWN(", StringComparison.OrdinalIgnoreCase)) ||
            !formula.EndsWith(')')) return null;

        int start = formula.IndexOf('(') + 1, separator = -1;
        var closing = new Stack<char>();
        char quote = '\0';
        for (int i = start; i < formula.Length - 1; i++)
        {
            char c = formula[i];
            if (quote != 0)
            {
                if (c == quote)
                {
                    if (formula[i + 1] == quote) i++;
                    else quote = '\0';
                }
                continue;
            }
            switch (c)
            {
                case '"': case '\'': quote = c; break;
                case '(': closing.Push(')'); break;
                case '[': closing.Push(']'); break;
                case '{': closing.Push('}'); break;
                case ')': case ']': case '}':
                    if (!closing.TryPop(out char expected) || c != expected) return null;
                    break;
                case ',' when closing.Count == 0:
                    if (separator >= 0) return null;
                    separator = i;
                    break;
            }
        }
        if (quote != 0 || closing.Count > 0 || separator < 0 ||
            formula.AsSpan(separator + 1, formula.Length - separator - 2).Trim().IsEmpty) return null;
        string expression = formula[start..separator].Trim();
        return expression.Length == 0 ? null : "=" + expression;
    }

    public HybridCycleDetector(FormulaGraph? graph = null, Action<string>? log = null)
    {
        _log = log ?? (line => System.Diagnostics.Trace.WriteLine(line));
        _graph = graph;
        _weights = graph?.Cycles.SelectMany(c => c).ToDictionary(n => n.Cell, n => n.Weight) ?? [];
        if (graph == null) return;
        // Excel 每张表只报告一个点。在同一静态环内优先选度数最大的点。
        foreach (var cycle in graph.Cycles)
        {
            if (cycle.Any(n => n.HasDynamicReference)) continue;
            foreach (var member in cycle)
                _components[member.Cell] = cycle;
        }
    }

    public IReadOnlyList<TearCellInfo> DetectAndTearCycles(dynamic excelApp, dynamic workbook)
    {
        using var com = new ComScope();
        dynamic sheets = com.Keep(workbook.Worksheets);
        dynamic all = com.Keep(workbook.Sheets);
        dynamic originalSheet = com.Keep(workbook.ActiveSheet);
        bool previous = excelApp.Iteration;
        int mode = excelApp.Calculation;
        var torn = new List<TearCellInfo>();
        AttemptedCells = torn.AsReadOnly();
        dynamic? shadow = null;
        var seeds = new Dictionary<CellId, double>();
        var shapes = new Dictionary<CellId, string>();
        var extension = new Queue<CellId>();
        bool expanded = false;
        var locals = new Dictionary<string, HashSet<string>>();
        var dynamicallySelected = new List<CellId>();
        FallbackReason = null;
        try
        {
            for (int i = 1; i <= (int)all.Count; i++)
            {
                dynamic sheet = com.Keep(all.Item[i]);
                if (StringComparer.OrdinalIgnoreCase.Equals((string)sheet.Name, ShadowName))
                    throw new NotSupportedException("工作簿已包含同名影子表，保留原表。");
            }
            excelApp.Calculation = -4135;
            // 禁用迭代后 Excel 可能清零循环格。对优先候选先保存当前初值。
            foreach (var id in _weights.OrderByDescending(p => p.Value).Take(MaxTearCells).Select(p => p.Key))
            {
                using var seed = new ComScope();
                dynamic page = seed.Keep(sheets.Item[id.Sheet]);
                dynamic point = seed.Keep(page.Range[id.Address]);
                if (point.Value2 is double cached && double.IsFinite(cached)) seeds[id] = cached;
            }
            excelApp.Iteration = false;
            // 已计算过的二进制母本可能没有脏格，仅切换 Iteration 不会刷新循环标记。
            excelApp.Calculation = -4135;
            _log("[动态寻环] Iteration=False，Calculation=Manual，正在执行 CalculateFull。");
            excelApp.CalculateFull();
            int count = sheets.Count;
            while (true)
            {
                using var pass = new ComScope();
                var choices = new List<(CellId Id, object Sheet, object Range)>();
                var hits = new List<string>();
                for (int i = 1; i <= count; i++)
                {
                    dynamic sheet = pass.Keep(sheets.Item[i]);
                    object? reference = sheet.CircularReference;
                    if (torn.Count == 0)
                        _log($"[动态寻环] {sheet.Name} Visible={sheet.Visible} EnableCalculation={sheet.EnableCalculation} CircularReference={ (reference == null ? "null" : "有环") }");
                    if (reference == null) continue;
                    dynamic cell = pass.Keep(reference);
                    var id = new CellId((string)sheet.Name, (int)cell.Row, (int)cell.Column);
                    hits.Add(id.ToString());
                    choices.Add((id, (object)sheet, reference));
                    if (_components.TryGetValue(id, out var component))
                    {
                        // Cutting one hub can leave several smaller cycles. Re-rank only the
                        // affected component instead of tearing every leaf reported by Excel.
                        var hub = component[0].Cell;
                        if (torn.Any(t => t.Cell == hub))
                        {
                            var remaining = component.Select(node => node.Cell).ToHashSet();
                            remaining.ExceptWith(torn.Select(t => t.Cell));
                            var residual = _graph!.Tarjan(default, remaining)
                                .FirstOrDefault(c => c.Any(node => node.Cell == id));
                            if (residual == null) continue;
                            hub = residual[0].Cell;
                        }
                        if (hub == id) continue;
                        dynamic page = pass.Keep(sheets.Item[hub.Sheet]);
                        dynamic point = pass.Keep(page.Range[hub.Address]);
                        if (point.Value2 is double && (bool)point.HasFormula)
                            choices[^1] = (hub, (object)page, (object)point);
                    }
                }
                _log($"[动态寻环] 已接管 {torn.Count} 个循环锚点，遍历 {count} 张表，CircularReference = {(hits.Count == 0 ? "null" : string.Join("、", hits))}");
                // A scenario may extend an already verified annual vector beyond its
                // currently active rows. Only include contiguous numeric SCC candidates
                // with the identical relative formula, never a whole guessed range.
                if (choices.Count == 0 && !expanded)
                {
                    expanded = true;
                    var extra = new HashSet<CellId>();
                    foreach (var (id, shape) in shapes)
                    foreach (int direction in new[] { -1, 1 })
                    {
                        CellId Offset(int k) => id with { Row = id.Row + direction * k };
                        if (shapes.ContainsKey(Offset(1)) || shapes.GetValueOrDefault(Offset(-1)) != shape ||
                            shapes.GetValueOrDefault(Offset(-2)) != shape) continue;
                        dynamic page = pass.Keep(sheets.Item[id.Sheet]);
                        for (int k = 1; k <= MaxTearCells; k++)
                        {
                            var candidate = Offset(k);
                            if (!_weights.ContainsKey(candidate) || shapes.ContainsKey(candidate)) break;
                            dynamic point = pass.Keep(page.Range[candidate.Address]);
                            if (point.Value2 is not double || !(bool)point.HasFormula || (string)point.FormulaR1C1 != shape ||
                                (bool)point.HasArray || (bool)point.MergeCells) break;
                            extra.Add(candidate);
                        }
                    }
                    // Do not cut two alternative drivers of the same row in advance.
                    // Overlapping column families can make an otherwise contractive
                    // map stall. Leave such sheets to the actual runtime probe.
                    var competing = extra.GroupBy(c => (c.Sheet, c.Row))
                        .Where(group => group.Select(c => c.Column).Distinct().Count() > 1)
                        .Select(group => group.Key.Sheet).ToHashSet(StringComparer.OrdinalIgnoreCase);
                    if (competing.Count > 0)
                    {
                        int deferred = extra.RemoveWhere(c => competing.Contains(c.Sheet));
                        _log($"[年度向量] {string.Join("、", competing)} 存在相同行的多个候选列，{deferred} 格留待运行期按需探测。");
                    }
                    if (extra.Count + torn.Count <= MaxTearCells)
                    {
                        foreach (var id in extra) extension.Enqueue(id);
                        if (extra.Count > 0) _log($"[年度向量] 同构连续候选 {extra.Count} 格，预防场景切换激活后续行。");
                    }
                    else _log("[年度向量] 补齐后超过上限，改由运行期按激活状态逐格抓取。");
                }
                if (extension.TryDequeue(out var more))
                {
                    dynamic page = pass.Keep(sheets.Item[more.Sheet]);
                    choices.Clear();
                    choices.Add((more, (object)page, (object)pass.Keep(page.Range[more.Address])));
                }
                if (choices.Count == 0)
                {
                    if (torn.Count == 0) excelApp.Iteration = previous;
                    _log($"[外推锚点集] 共 {torn.Count} 格 " + string.Join("、", torn.Select(t => t.Coordinate)));
                    return AttemptedCells;
                }
                if (torn.Count >= MaxTearCells)
                    throw new NotSupportedException($"循环锚点数量超过 {MaxTearCells} 个。");

                var best = choices.OrderByDescending(c => _weights.GetValueOrDefault(c.Id)).First();
                dynamic driver = best.Range;
                if (torn.Any(t => t.Cell == best.Id) || !(bool)driver.HasFormula || (bool)driver.HasArray ||
                    (bool)driver.MergeCells || driver.Value2 is not double value || !double.IsFinite(value))
                    throw new NotSupportedException($"无法安全接管循环锚点 {best.Id}。");
                if (seeds.TryGetValue(best.Id, out double seedValue)) value = seedValue;
                object? table = driver.ListObject;
                if (table != null)
                {
                    pass.Keep(table);
                    throw new NotSupportedException($"表格计算列 {best.Id} 无法安全设为循环锚点，停止任务。");
                }
                string formula = driver.Formula;
                shapes[best.Id] = driver.FormulaR1C1;
                bool modern = false;
                static bool Spills(object cell) => cell.GetType().InvokeMember("HasSpill",
                    System.Reflection.BindingFlags.GetProperty, null, cell, null) is true;
                try
                {
                    if (Spills((object)driver)) throw new NotSupportedException($"溢出数组 {best.Id} 无法安全设为循环锚点，停止任务。");
                    formula = driver.Formula2;
                    modern = true;
                }
                catch (Exception error) when (error is COMException or MissingMemberException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException ||
                    error is System.Reflection.TargetInvocationException { InnerException: COMException })
                {
                    // Older Excel versions expose neither HasSpill nor Formula2. Keep Formula.
                }
                if (!locals.TryGetValue(best.Id.Sheet, out var local))
                    locals[best.Id.Sheet] = local = LocalNames(best.Sheet);
                string moved = FormulaReferenceParser.QualifyLocalReferences(formula, best.Id.Sheet, local);
                if (shadow == null)
                {
                    dynamic last = com.Keep(all.Item[(int)all.Count]);
                    shadow = com.Keep(sheets.Add(After: last));
                    shadow.Name = ShadowName;
                    originalSheet.Activate();
                    shadow.Visible = 2;
                    _log("[动态寻环] 已建立 VeryHidden 工作表 __TurboShadow。");
                }
                int row = torn.Count + 1;
                var info = new TearCellInfo(best.Id, formula, moved, value, row, _weights.GetValueOrDefault(best.Id), modern)
                    { SmoothFormula = SmoothOuterRound(moved) };
                // D 列保存未经改写的原始文本，A 列真值和 B 列平滑分支始终各自计算。
                dynamic backup = pass.Keep(shadow.Range["D" + row]);
                backup.NumberFormat = "@";
                backup.Value2 = formula;
                if ((string)backup.Value2 != formula || (bool)backup.HasFormula)
                    throw new NotSupportedException("原公式备份校验失败。");
                dynamic truth = pass.Keep(shadow.Range["A" + row]);
                torn.Add(info);
                driver.Value2 = value;
                if (modern) truth.Formula2 = moved;
                else truth.Formula = moved;
                if (info.SmoothFormula is string continuous)
                {
                    dynamic smooth = pass.Keep(shadow.Range["B" + row]);
                    if (modern) smooth.Formula2 = continuous;
                    else smooth.Formula = continuous;
                }
                pass.Keep(shadow.Range["C" + row]).Value2 = info.HasSmoothFlag ? 1 : 0;
                _log($"[循环锚点 {row}] {info.Coordinate} → __TurboShadow!A{row}  {info.Summary}");
                if (!expanded)
                {
                    dynamicallySelected.Add(best.Id);
                    if (dynamicallySelected.Count >= 3)
                    {
                        var id = best.Id;
                        int step = id.Row - dynamicallySelected[^2].Row;
                        if (Math.Abs(step) == 1 && dynamicallySelected[^2] == (id with { Row = id.Row - step }) &&
                            dynamicallySelected[^3] == (id with { Row = id.Row - 2 * step }) &&
                            shapes[dynamicallySelected[^2]] == shapes[id] && shapes[dynamicallySelected[^3]] == shapes[id])
                        {
                            var group = new List<TearCellInfo>();
                            foreach (int direction in new[] { step, -step })
                            {
                                var edge = direction == step ? id : dynamicallySelected[^3];
                                for (int k = 1; k <= MaxTearCells; k++)
                                {
                                    var next = edge with { Row = edge.Row + direction * k };
                                    if (!_weights.ContainsKey(next) || shapes.ContainsKey(next)) break;
                                    dynamic cell = pass.Keep(((dynamic)best.Sheet).Range[next.Address]);
                                    if (cell.Value2 is not double current || !(bool)cell.HasFormula ||
                                        (string)cell.FormulaR1C1 != shapes[id] || (bool)cell.HasArray ||
                                        (bool)cell.MergeCells || (modern && Spills((object)cell))) break;
                                    object? list = cell.ListObject;
                                    if (list != null) { pass.Keep(list); break; }
                                    string source = modern ? cell.Formula2 : cell.Formula;
                                    string qualified = FormulaReferenceParser.QualifyLocalReferences(source, id.Sheet, local);
                                    group.Add(new(next, source, qualified, seeds.GetValueOrDefault(next, current),
                                        torn.Count + group.Count + 1, _weights[next], modern)
                                        { SmoothFormula = SmoothOuterRound(qualified) });
                                }
                            }
                            if (group.Count > 0 && group.Count + torn.Count <= MaxTearCells)
                            {
                                foreach (var segment in group.GroupBy(t => t.Cell.Row < id.Row))
                                {
                                    var ordered = segment.OrderBy(t => t.Cell.Row).ToArray();
                                    var range = $"{ordered[0].Cell.Address}:{ordered[^1].Cell.Address}";
                                    var values = new object[ordered.Length,1];
                                    for (int k = 0; k < ordered.Length; ++k) values[k,0] = ordered[k].CachedValue;
                                    foreach (var t in segment) { torn.Add(t); shapes[t.Cell] = shapes[id]; }
                                    pass.Keep(((dynamic)best.Sheet).Range[range]).Value2 = values;
                                }
                                var formulas = new object?[group.Count,2];
                                var metadata = new object[group.Count,2];
                                for (int k = 0; k < group.Count; k++)
                                {
                                    var t = group[k];
                                    formulas[k,0] = t.ShadowFormula;
                                    formulas[k,1] = t.SmoothFormula;
                                    metadata[k,0] = t.HasSmoothFlag ? 1 : 0;
                                    metadata[k,1] = t.OriginalFormula;
                                    _log($"[循环锚点 {t.ShadowRow}] {t.Coordinate} → __TurboShadow!A{t.ShadowRow}  {t.Summary}");
                                }
                                pass.Keep(shadow.Range[$"D{row+1}:D{torn.Count}"]).NumberFormat = "@";
                                pass.Keep(shadow.Range[$"C{row+1}:D{torn.Count}"]).Value2 = metadata;
                                dynamic area = pass.Keep(shadow.Range[$"A{row+1}:B{torn.Count}"]);
                                if (modern) area.Formula2 = formulas; else area.Formula = formulas;
                                _log($"[同构列] {id.Sheet} 连续 3 格命中，批量剥离 {group.Count} 格，统一复算。");
                            }
                        }
                    }
                }
                if (extension.Count == 0) excelApp.CalculateFull();
            }
        }
        catch (Exception e)
        {
            FallbackReason = e.Message;
            _log($"[寻环失败] 尝试 {torn.Count} 格，停止加速任务并恢复副本。{e}");
            RestoreCore((object)sheets, (object?)shadow, torn);
            excelApp.Iteration = previous;
            throw;
        }
        finally { excelApp.Calculation = mode; }
    }

    private static HashSet<string> LocalNames(object sheet)
    {
        using var scope = new ComScope();
        dynamic names = scope.Keep(((dynamic)sheet).Names);
        var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int count = names.Count;
        for (int i = 1; i <= count; i++)
        {
            using var entry = new ComScope();
            dynamic name = entry.Keep(names.Item(i));
            string text = name.Name;
            result.Add(text[(text.LastIndexOf('!') + 1)..]);
        }
        return result;
    }

    public static void Restore(dynamic excelApp, dynamic workbook, IReadOnlyList<TearCellInfo> cells)
    {
        if (cells.Count == 0) return;
        using var scope = new ComScope();
        dynamic sheets = scope.Keep(workbook.Worksheets);
        dynamic shadow = scope.Keep(sheets.Item[ShadowName]);
        int mode = excelApp.Calculation;
        try
        {
            excelApp.Calculation = -4135;
            RestoreCore((object)sheets, (object)shadow, cells);
            excelApp.Iteration = true;
        }
        finally { excelApp.Calculation = mode; }
    }

    private static void RestoreCore(object worksheets, object? shadow, IReadOnlyList<TearCellInfo> cells)
    {
        using var scope = new ComScope();
        foreach (var info in cells)
        {
            dynamic sheet = scope.Keep(((dynamic)worksheets).Item[info.Cell.Sheet]);
            dynamic cell = scope.Keep(sheet.Range[info.Cell.Address]);
            if ((bool)cell.HasFormula && (string)cell.Formula == info.OriginalFormula) continue;
            if (info.UseFormula2) cell.Formula2 = info.OriginalFormula;
            else cell.Formula = info.OriginalFormula;
        }
        if (shadow != null)
        {
            ((dynamic)shadow).Visible = -1;
            ((dynamic)shadow).Delete();
        }
    }
}
