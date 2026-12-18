using System.IO;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

internal readonly record struct Position(int Row, int Column)
{
    public override string ToString() => FormulaReferenceParser.ColumnName(Column) + Row;
}

internal sealed class SheetValues
{
    internal Dictionary<Position, object> Data { get; } = [];
    // Keep the value in the same index used to protect formulas from writeback.
    // A reference first activated by the macro must not borrow a worker-specific seed.
    internal Dictionary<Position,double> Formulas { get; } = [];
    internal int Hash { get; private set; }

    internal void Add(Position key, object? value)
    {
        if (value is null or DBNull or "") return;
        Data.Add(key, value);
        Hash ^= HashCode.Combine(key, value);
    }

    internal Dictionary<Position, object?> Changes(SheetValues baseline)
    {
        var delta = new Dictionary<Position, object?>();
        if (Hash == baseline.Hash && Data.Count == baseline.Data.Count &&
            Data.All(x => Equals(x.Value, baseline.Data.GetValueOrDefault(x.Key)))) return delta;
        foreach (var (key, value) in Data)
            if (!Equals(value, baseline.Data.GetValueOrDefault(key))) delta.Add(key, value);
        foreach (var key in baseline.Data.Keys)
            if (!Data.ContainsKey(key)) delta.Add(key, null);
        return delta;
    }
}

internal sealed class WorkbookDelta : Dictionary<string, Dictionary<Position, object?>>
{
    internal WorkbookDelta() : base(StringComparer.OrdinalIgnoreCase) { }
    private string? _spill;
    // Release completed workers before the slowest shard finishes. Preserve type,
    // position, clear votes and original overlay order across the disk boundary.
    internal void Spill(Func<string, string> temp, CancellationToken token)
    {
        if (_spill != null || !Values.Any(sheet => sheet.Count > 10000 &&
           sheet.Keys.Max(p => p.Row) - sheet.Keys.Min(p => p.Row) >= 10000)) return;
        string path = temp($"delta_{Guid.NewGuid():N}.bin");
        using (var writer = new BinaryWriter(File.Create(path)))
            foreach (var (sheet, data) in this)
            {
                writer.Write(sheet);
                writer.Write(data.Count);
                foreach (var (pos, value) in data)
                {
                    token.ThrowIfCancellationRequested();
                    writer.Write(pos.Row); writer.Write(pos.Column);
                    switch (value)
                    {
                        case null or DBNull: writer.Write((byte)0); break;
                        case double n: writer.Write((byte)1); writer.Write(n); break;
                        case string text: writer.Write((byte)2); writer.Write(text); break;
                        case bool flag: writer.Write((byte)3); writer.Write(flag); break;
                        case int error: writer.Write((byte)4); writer.Write(error); break;
                        default: throw new InvalidDataException($"不支持的 Value2 类型 {value.GetType()}");
                    }
                }
            }
        _spill = path;
        foreach (var sheet in Values) { sheet.Clear(); sheet.TrimExcess(); }
    }
    internal IEnumerable<(string Sheet, Position Pos, object? Value)> Stream()
    {
        if (_spill == null)
        {
            foreach (var (sheet, data) in this)
                foreach (var (pos, v) in data) yield return (sheet, pos, v);
            yield break;
        }
        using var r = new BinaryReader(File.OpenRead(_spill));
        while (r.BaseStream.Position < r.BaseStream.Length)
        {
            string name = r.ReadString();
            int count = r.ReadInt32();
            for (int i = 0; i < count; i++)
            {
                var pos = new Position(r.ReadInt32(), r.ReadInt32());
                object? v = r.ReadByte() switch
                {
                    0 => null,
                    1 => r.ReadDouble(),
                    2 => r.ReadString(),
                    3 => r.ReadBoolean(),
                    4 => r.ReadInt32(),
                    _ => throw new InvalidDataException("临时合并数据损坏")
                };
                yield return (name, pos, v);
            }
        }
    }
}

internal sealed record WriteBlock(Position Start, Position End, object?[,] Values);

/// <summary>只把托管值带出 STA。对齐绝对坐标，支持 UsedRange 从任意单元格开始、扩展或缩小。</summary>
internal static class DirtySheetOverlay
{
    private const int TileSize = 262144;

    internal static Dictionary<string, SheetValues> Baseline(object workbook, IReadOnlyList<TearCellInfo> tears,
        CancellationToken token)
    {
        var result = new Dictionary<string, SheetValues>(StringComparer.OrdinalIgnoreCase);
        Visit(workbook, (sheet, name) =>
        {
            var baseline = result[name] = new SheetValues();
            foreach (var t in tears.Where(t => t.Cell.Sheet == name))
                baseline.Formulas[new(t.Cell.Row, t.Cell.Column)] = t.CachedValue;
            Capture(sheet, baseline, baseline, token);
        });
        return result;
    }

    internal static WorkbookDelta Diff(object workbook, IReadOnlyDictionary<string, SheetValues> baseline,
        CancellationToken token)
    {
        var result = new WorkbookDelta();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        Visit(workbook, (sheet, name) =>
        {
            seen.Add(name);
            var before = baseline.GetValueOrDefault(name) ?? new SheetValues();
            var current = new SheetValues();
            Capture(sheet, current, before, token);
            var delta = current.Changes(before);
            if (delta.Count > 0) result.Add(name, delta);
        });
        if (baseline.Keys.Any(k => !seen.Contains(k)))
            throw new InvalidDataException("宏删除或重命名了工作表，无法按原表坐标安全回写。");
        return result;
    }

    private static void Visit(object workbook, Action<object, string> visit)
    {
        using var com = new ComScope();
        dynamic sheets = com.Keep(((dynamic)workbook).Worksheets);
        int count = sheets.Count;
        for (int i = 1; i <= count; i++)
        {
            dynamic sheet = com.Keep(sheets.Item[i]);
            string name = sheet.Name;
            if (!name.Equals(HybridCycleDetector.ShadowName, StringComparison.OrdinalIgnoreCase))
                visit((object)sheet, name);
        }
    }

    private static object? At(object? data, int row, int col) => data is object[,] matrix
        ? matrix[row + matrix.GetLowerBound(0), col + matrix.GetLowerBound(1)] : data;

    private static void Capture(object worksheet, SheetValues result, SheetValues baseline, CancellationToken token)
    {
        using var com = new ComScope();
        dynamic sheet = worksheet;
        dynamic used = com.Keep(sheet.UsedRange);
        int top = used.Row, left = used.Column;
        int height = com.Keep(used.Rows).Count, width = com.Keep(used.Columns).Count;
        int stride = Math.Clamp(TileSize / width, 1, 20000);
        for (int r = top; r < top + height; r += stride)
        {
            token.ThrowIfCancellationRequested();
            int rows = Math.Min(stride, top + height - r);
            using var tile = new ComScope();
            string address = $"{new Position(r, left)}:{new Position(r + rows - 1, left + width - 1)}";
            dynamic area = tile.Keep(sheet.Range[address]);
            object? values = area.Value2;
            bool initial = ReferenceEquals(result, baseline);
            object? hasFormula = initial ? area.HasFormula : false;
            object? formulas = initial && hasFormula is not bool ? area.Formula : null;
            for (int y = 0; y < rows; y++)
                for (int x = 0; x < width; x++)
                {
                    var pos = new Position(r + y, left + x);
                    var value = At(values, y, x);
                    if (hasFormula is true || At(formulas, y, x) is string { Length: > 0 } f && f[0] == '=' && !Equals(value, f))
                        baseline.Formulas[pos] = value is double d ? d : double.NaN;
                    if (!baseline.Formulas.ContainsKey(pos)) result.Add(pos, value);
                }
        }
    }

    internal static WorkbookDelta Merge(IReadOnlyList<WorkbookDelta> changes, CancellationToken token = default)
    {
        var result = new WorkbookDelta();
        // 省略的坐标仍为基准值。只有所有副本都清空同一格时才清空原值。
        // 跳过的 Variant 槽为空，0、False、负数都是实际结果。
        var clears = new Dictionary<string, Dictionary<Position, int>>(StringComparer.OrdinalIgnoreCase);
        foreach (var worker in changes)
            foreach (var (sheet, pos, value) in worker.Stream())
            {
                token.ThrowIfCancellationRequested();
                if (value is null or DBNull or "")
                {
                    if (!clears.TryGetValue(sheet, out var votes)) clears[sheet] = votes = [];
                    if ((votes[pos] = votes.GetValueOrDefault(pos) + 1) != changes.Count) continue;
                }
                if (!result.TryGetValue(sheet, out var values)) result[sheet] = values = [];
                values[pos] = value is null or DBNull or "" ? null : value;
            }
        return result;
    }

    // 聚合连续的行段。密集输出一次写入，稀疏区域不跨越未修改的公式格。
    internal static IEnumerable<WriteBlock> Blocks(Dictionary<Position, object?> values)
    {
        var pending = values.Keys.ToHashSet();
        foreach (var start in values.Keys.OrderBy(p => p.Row).ThenBy(p => p.Column))
        {
            if (!pending.Contains(start)) continue;
            int width = 1, height = 1;
            while (pending.Contains(new(start.Row, start.Column + width))) width++;
            while (height < Math.Clamp(TileSize / width, 1, 20000))
            {
                int x = 0;
                while (x < width && pending.Contains(new(start.Row + height, start.Column + x))) x++;
                if (x < width) break;
                height++;
            }
            var block = new object?[height, width];
            for (int r = 0; r < height; ++r)
                for (int c = 0; c < width; ++c)
                {
                    var pos = new Position(start.Row + r, start.Column + c);
                    pending.Remove(pos);
                    object? v = values[pos];
                    block[r, c] = v is string s ? "'" + s : v;
                }
            yield return new(start, new(start.Row + height - 1, start.Column + width - 1), block);
        }
    }

    internal static void Write(object workbook, WorkbookDelta merged, CancellationToken token, ComScope com)
    {
        dynamic sheets = com.Keep(((dynamic)workbook).Worksheets);
        var existing = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        Visit(workbook, (sheet, name) => existing[name] = (object)com.Keep(sheets.Item[name]));
        foreach (var (name, values) in merged)
        {
            dynamic sheet;
            if (!existing.TryGetValue(name, out var found))
            {
                dynamic last = com.Keep(sheets.Item[(int)sheets.Count]);
                sheet = com.Keep(sheets.Add(After: last));
                sheet.Name = name;
            }
            else sheet = found;
            foreach (var block in Blocks(values))
            {
                token.ThrowIfCancellationRequested();
                dynamic area = com.Keep(sheet.Range[$"{block.Start}:{block.End}"]);
                if (area.HasFormula is not false) throw new InvalidDataException($"写入区域包含原有公式 {name}!{block.Start}");
                area.Value2 = block.Values;
            }
        }
    }
}
