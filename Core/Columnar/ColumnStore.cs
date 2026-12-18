using System.IO;

namespace ExcelTurboRunner.Core.Columnar;

internal enum CellTag : byte { Empty, Number, String, Bool, Error, Reference, Pending, Visiting }

internal sealed class StringPool
{
    private readonly Dictionary<string,int> _exact = new(StringComparer.Ordinal);
    private readonly Dictionary<string,int> _folded = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<string> _values = [];
    public int Count => _values.Count;
    public string this[int id] { get { lock (_values) return _values[id]; } }
    public int Intern(string value)
    {
        lock (_values) return Add(value);
    }
    private int Add(string value)
    {
        if (_exact.TryGetValue(value, out int id)) return id;
        id = _values.Count;
        _values.Add(value);
        _exact.Add(value,id);
        _folded.TryAdd(value,id);
        return id;
    }
    public int FoldedId(int id) => _folded[_values[id]];
}

// Row numbers in the file are one-based. Array offsets are zero-based.
// Empty results (including formulas without a cache) are not numeric zeroes.
internal sealed class ColumnData
{
    public byte[] Tags = [];
    public double[] Numbers = [];
    public int[] StringOrErrorIds = [];
    public int UsedRowCount { get; private set; }

    internal void Write(int start, int end, CellTag tag, double number, int id)
    {
        if (start < 1 || end < start || end > 1048576) throw new InvalidDataException("行坐标超出范围");
        UsedRowCount = Math.Max(UsedRowCount,end);
        if (tag == CellTag.Empty) return;
        if (Tags.Length < end) Resize(Math.Max(end, Math.Max(16, Tags.Length*2)));
        int n = end-start+1;
        Tags.AsSpan(start-1,n).Fill((byte)tag);
        if (tag is CellTag.Number or CellTag.Bool) Numbers.AsSpan(start-1,n).Fill(number);
        else StringOrErrorIds.AsSpan(start-1,n).Fill(id);
    }

    private void Resize(int length)
    {
        Array.Resize(ref Tags,length);
        Array.Resize(ref Numbers,length);
        Array.Resize(ref StringOrErrorIds,length);
    }
    internal void Seal() => Resize(UsedRowCount);
}

internal readonly record struct ColumnKey(int SheetId, int ColIndex);

internal readonly record struct Origin(int Row,int MasterRow,int MasterColumn,string Text,bool Boundary);

internal sealed record FormulaBlock(int SheetId, int ColIndex, int StartRow, int EndRow,
    int MasterRow, string MasterFormula, int MasterColumn, FormulaTemplate Template)
{
    internal List<Origin> Samples { get; }=[];
    public bool IsDynamicBlock => Template.Dynamic;
    public int Length => EndRow-StartRow+1;
    internal bool Unsupported { get; set; }
}

internal sealed class ColumnStore
{
    public StringPool Strings { get; init; } = new();
    public List<string> Parts { get; } = [];
    public bool Date1904 { get; internal set; }
    public Dictionary<string,int> SheetIds { get; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<ColumnKey,ColumnData> Columns { get; } = [];
    public List<FormulaBlock> Blocks { get; } = [];
    public int OriginalBlockCount { get; internal set; }
    public int DistinctFormulaTemplateCount { get; internal set; }
    public long FormulaCount { get; internal set; }
    public long SharedFormulaCount { get; internal set; }
    public double UncompressedXmlMB { get; internal set; }
    public bool Iterate { get; internal set; }
    public string Mode { get; internal set; } = "auto";
}

internal sealed class ColumnarLimitException(string detail)
    : Exception($"列式检查已安全降级，{detail}。已停止建图，不使用不完整的依赖结果。");
