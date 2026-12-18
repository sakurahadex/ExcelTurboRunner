using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Parser;
using static ExcelTurboRunner.Core.Solver.FormulaReferenceParser;

namespace ExcelTurboRunner.Core.Solver;

public sealed record CycleNode(CellId Cell, int InDegree, int OutDegree, bool HasDynamicReference)
{
    public int Weight => InDegree + OutDegree;
}

public sealed class FormulaGraph
{
    public Dictionary<CellId, string> Formulas { get; } = [];
    // 只有公式格能参与环。大区域引用按公式格索引展开，不枚举千万个空白格。
    public Dictionary<CellId, HashSet<CellId>> Edges { get; } = [];
    internal int WholeColumns { get; private set; }
    public HashSet<CellId> DynamicCells { get; } = [];
    internal bool Sensitive { get; private set; }
    internal List<string> Diagnostics { get; } = [];
    private readonly Dictionary<CellId,(Template Template,int Rows,int Columns)> _shared = [];
    public List<IReadOnlyList<CycleNode>> Cycles { get; } = [];
    private readonly Dictionary<string, string> _sheets = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _names = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, CellId[]> _index = [];
    // Preserve sheet dependencies before cell edges are narrowed to formula
    // cells or collapsed into synthetic range nodes for Tarjan.
    internal sealed class SheetInputs(int count)
    {
        internal int FormulaCount { get; } = count;
        internal HashSet<string> Parents { get; } = new(StringComparer.OrdinalIgnoreCase);
        internal bool Opaque { get; set; }
        internal bool Unknown { get; private set; }
        internal void MarkUnknown() => Unknown = true;
    }
    internal Dictionary<string, SheetInputs> InputsBySheet { get; } = new(StringComparer.OrdinalIgnoreCase);
    private static string Key(string sheet, string name) => sheet + "\0" + name;

    public static FormulaGraph Read(string path, CancellationToken token = default) => WorkbookSource.Read(path, stream =>
    {
        var version = WorkbookVersion.From(stream);
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, true);
        var graph = new FormulaGraph();
        graph.Load(zip, token);
        version.Check(stream);
        graph.BuildEdges(token);
        graph.Cycles.AddRange(graph.Tarjan(token));
        return graph;
    }, token);

    internal static FormulaGraph Build(Dictionary<CellId, string> formulas, IEnumerable<string> sheets,
        Dictionary<(string Sheet, string Name), string> names, CancellationToken token,
        Dictionary<CellId,string>? shared=null, Dictionary<string,(CellId Cell,string Text)>? masters=null,
        Dictionary<string,Template>? templates=null)
    {
        var graph = new FormulaGraph();
        foreach (string sheet in sheets) graph._sheets[sheet] = sheet;
        graph.Formulas.EnsureCapacity(formulas.Count);
        graph.Edges.EnsureCapacity(formulas.Count);
        if(shared!=null)graph._shared.EnsureCapacity(shared.Count);
        foreach (var (n, text) in names) graph._names[Key(n.Sheet, n.Name)] = text;
        foreach (var (cell, text) in formulas) graph.Formulas[cell] = text;
        if(shared!=null && templates!=null && masters!=null)
            foreach(var (cell,key) in shared)
                if(templates.TryGetValue(key,out var template) && masters.TryGetValue(key,out var master))
                    graph._shared[cell]=(template,cell.Row-master.Cell.Row,cell.Column-master.Cell.Column);
        graph.BuildEdges(token, compact: true);
        graph.Cycles.AddRange(graph.Tarjan(token));
        return graph;
    }

    private void Load(ZipArchive zip, CancellationToken token)
    {
        Stream Open(string name) => zip.GetEntry(name)?.Open() ?? throw new InvalidDataException($"缺少 {name}");
        using var meta = Open("xl/workbook.xml");
        using var rels = Open("xl/_rels/workbook.xml.rels");
        var book = XElement.Load(meta);
        var ns = book.Name.Namespace;
        var sheets = book.Element(ns + "sheets")!.Elements(ns + "sheet").ToArray();
        var targets = XElement.Load(rels).Elements()
            .Where(r => ((string?)r.Attribute("Type"))?.EndsWith("/worksheet", StringComparison.Ordinal) == true)
            .ToDictionary(r => (string)r.Attribute("Id")!, r => (string)r.Attribute("Target")!);
        foreach (var name in book.Descendants(ns + "definedName"))
        {
            string scope = name.Attribute("localSheetId") is XAttribute a ? (string)sheets[(int)a].Attribute("name")! : "";
            _names[Key(scope, (string)name.Attribute("name")!)] = name.Value;
        }
        foreach (var sheet in sheets)
        {
            string title = (string)sheet.Attribute("name")!;
            string id = sheet.Attributes().Single(a => a.Name.LocalName == "id").Value;
            if (!targets.TryGetValue(id, out var target)) continue;
            _sheets.Add(title, title);
            var part = new Uri(new Uri("http://package/xl/workbook.xml"), target).AbsolutePath.TrimStart('/');
            using var input = Open(Uri.UnescapeDataString(part));
            using var reader = XmlReader.Create(input);
            var masters = new Dictionary<string, (CellId Cell, Template Pattern)>();
            var deferred = new List<(CellId Cell, string Id)>();
            string? address = null;
            int row = 0, col = 0;
            while (reader.Read())
            {
                token.ThrowIfCancellationRequested();
                if (reader.NodeType != XmlNodeType.Element) continue;
                switch (reader.LocalName)
                {
                    case "row":
                        row = int.TryParse(reader.GetAttribute("r"), out int actual) ? actual : row + 1;
                        col = 0;
                        break;
                    case "c":
                        address = reader.GetAttribute("r");
                        if (address != null) (row, col) = Coordinates(address);
                        else ++col;
                        break;
                    case "f" when reader.NamespaceURI == ns.NamespaceName && row > 0 && col > 0:
                        var key = new CellId(title, row, col);
                        string? si = reader.GetAttribute("t") == "shared" ? reader.GetAttribute("si") : null;
                        string text = reader.ReadString();
                        if (si != null && text.Length == 0) deferred.Add((key, si));
                        else
                        {
                            if (si != null) masters[si] = (key, new Template(text));
                            Formulas.Add(key, text);
                        }
                        break;
                }
            }
            foreach (var (cell, si) in deferred)
            {
                token.ThrowIfCancellationRequested();
                if (!masters.TryGetValue(si, out var master))
                {
                    Diagnostics.Add($"共享公式缺少主格 · 表索引 {_sheets.Count} · {cell.Address} · 公式长度 0");
                    Formulas[cell]="";
                    continue;
                }
                _shared[cell]=(master.Pattern,cell.Row-master.Cell.Row,cell.Column-master.Cell.Column);
                Formulas.Add(cell, TranslateTemplate(master.Pattern, cell.Row - master.Cell.Row, cell.Column - master.Cell.Column));
            }
        }
    }

    private void BuildEdges(CancellationToken token, bool compact = false)
    {
        foreach (var sheet in Formulas.Keys.GroupBy(k => k.Sheet))
            _index[sheet.Key] = sheet.OrderBy(k => k.Row).ToArray();
        foreach (string sheet in _sheets.Values)
            InputsBySheet.Add(sheet, new SheetInputs(_index.GetValueOrDefault(sheet)?.Length ?? 0));
        var ranges = new Dictionary<(string, string), CellId[]>();
        var columns = new Dictionary<string,ILookup<int,CellId>>();
        // Tokenize once per formula in bounded batches. Mutate edges only on
        // the owner thread so names and range barriers have stable identities.
        var options = new ParallelOptions { CancellationToken = token, MaxDegreeOfParallelism = Math.Min(12, Environment.ProcessorCount) };
        foreach (var batch in Formulas.Chunk(16384))
        {
            var parsed = new (string? Sheet, string Area, string Name, bool Dynamic)[batch.Length][];
            var unknown = new bool[batch.Length];
            var opaque = new bool[batch.Length];
            var sensitive = new bool[batch.Length];
            var invalid = new bool[batch.Length];
            Parallel.For(0, batch.Length, options, i =>
            {
                var (cell,text)=batch[i];
                var info=_shared.GetValueOrDefault(cell);
                try
                {
                    parsed[i]=References(text,()=>unknown[i]=true,info.Template,info.Rows,info.Columns,
                        ()=>sensitive[i]=true,()=>invalid[i]=true,()=>opaque[i]=true).ToArray();
                }
                catch(Exception e) when(e is FormatException or ArgumentException or ArithmeticException or InvalidDataException)
                {
                    invalid[i]=unknown[i]=true;
                    parsed[i]=[];
                }
            });
            for (int ix = 0; ix < batch.Length; ix++)
            {
                var (cell, text) = batch[ix];
                token.ThrowIfCancellationRequested();
                var inputs = InputsBySheet[cell.Sheet];
                if (unknown[ix]) inputs.MarkUnknown();
                inputs.Opaque |= opaque[ix] || invalid[ix];
                Sensitive |= sensitive[ix];
                if(invalid[ix]) Diagnostics.Add($"依赖解析 · 表索引 {Array.IndexOf(_sheets.Values.ToArray(),cell.Sheet)+1} · {cell.Address} · 公式长度 {text.Length}");
                var edges = Edges[cell] = [];
                var pending = new Stack<(string Sheet, string Text)>();
                pending.Push((cell.Sheet, text));
                HashSet<string>? seen = null;
                while (pending.TryPop(out var expression))
                {
                    var refs = ReferenceEquals(expression.Text, text) ? parsed[ix] : References(expression.Text, inputs.MarkUnknown, sensitive:()=>Sensitive=true, opaque:()=>inputs.Opaque=true);
                    foreach (var (sheet, area, name, dynamicRef) in refs)
                    {
                        if (ReferenceEquals(expression.Text, text) && area.Contains(':') && !area.Any(char.IsAsciiDigit)) WholeColumns++;
                        if (dynamicRef) { DynamicCells.Add(cell); continue; }
                        if (!_sheets.TryGetValue(sheet ?? expression.Sheet, out var scope))
                        {
                            inputs.MarkUnknown();
                            continue;
                        }
                        if (scope != cell.Sheet) inputs.Parents.Add(scope);
                        if (name.Length != 0)
                        {
                            if (!_names.TryGetValue(Key(scope, name), out var definition) &&
                                !_names.TryGetValue(Key("", name), out definition))
                            {
                                if (!name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) &&
                                    !name.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) inputs.MarkUnknown();
                                continue;
                            }
                            seen ??= new(StringComparer.OrdinalIgnoreCase);
                            if (seen.Add(Key(scope, name))) pending.Push((scope, definition));
                            continue;
                        }
                        var ends = area.Split(':');
                        var (r, c) = Coordinates(ends[0].Trim());
                        if (ends.Length == 1)
                        {
                            var dep = new CellId(scope, r, c);
                            if (Formulas.ContainsKey(dep)) edges.Add(dep);
                            continue;
                        }
                        if (!_index.TryGetValue(scope, out var cells)) continue;
                        var (r2, c2) = Coordinates(ends[1].Trim());
                        if (ranges.TryGetValue((scope, area), out var known)) { edges.UnionWith(known); continue; }
                        if (r==0 && c==c2)
                        {
                            // Reuse one barrier per actual column, also for alternate $ spellings.
                            string canonical=ColumnName(c);
                            if(!ranges.TryGetValue((scope,canonical),out var column))
                            {
                                if(!columns.TryGetValue(scope,out var lookup))
                                    columns[scope]=lookup=cells.ToLookup(x=>x.Column);
                                column=lookup[c].ToArray();
                                if(compact && column.Length>32)
                                {
                                    var group=new CellId("",ranges.Count+1,0);
                                    Edges[group]=column.ToHashSet();
                                    column=[group];
                                }
                                ranges[(scope,canonical)]=column;
                            }
                            edges.UnionWith(column);
                            continue;
                        }
                        int min = Math.Min(r, r2), max = r == 0 ? 1048576 : Math.Max(r, r2);
                        int low = 0, high = cells.Length;
                        while (low < high)
                        {
                            int mid = (low + high) / 2;
                            if (cells[mid].Row < min) low = mid + 1;
                            else high = mid;
                        }
                        List<CellId>? hits = max - min > 512 && ranges.Count < 4096 ? [] : null;
                        for (int i = low; i < cells.Length && cells[i].Row <= max; ++i)
                            if (c == 0 || (cells[i].Column >= Math.Min(c, c2) && cells[i].Column <= Math.Max(c, c2)))
                            { edges.Add(cells[i]); hits?.Add(cells[i]); }
                        if (hits != null)
                        {
                            // Intern large repeated ranges once. A synthetic node is a
                            // dependency barrier only and cannot be a worksheet anchor.
                            if (compact && hits.Count > 32)
                            {
                                var group = new CellId("", ranges.Count + 1, 0);
                                Edges[group] = hits.ToHashSet();
                                edges.ExceptWith(hits);
                                edges.Add(group);
                                ranges[(scope, area)] = [group];
                            }
                            else ranges[(scope, area)] = hits.ToArray();
                        }
                    }
                }
            }
        }
    }

    // 显式 DFS 栈，避免长公式链造成 CLR 栈溢出。
    internal IEnumerable<IReadOnlyList<CycleNode>> Tarjan(CancellationToken token, HashSet<CellId>? remaining = null)
    {
        int countHint = remaining?.Count ?? Edges.Count;
        var index = new Dictionary<CellId, int>(countHint);
        var low = new Dictionary<CellId, int>(countHint);
        var active = new HashSet<CellId>();
        var stack = new Stack<CellId>();
        var frames = new Stack<(CellId Cell, HashSet<CellId>.Enumerator Children)>();
        void Enter(CellId v)
        {
            low[v] = index[v] = index.Count;
            active.Add(v);
            stack.Push(v);
            frames.Push((v, Edges[v].GetEnumerator()));
        }
        foreach (var start in remaining as IEnumerable<CellId> ?? Edges.Keys)
        {
            if (index.ContainsKey(start)) continue;
            Enter(start);
            while (frames.TryPop(out var frame))
            {
                token.ThrowIfCancellationRequested();
                var v = frame.Cell;
                if (frame.Children.MoveNext())
                {
                    var w = frame.Children.Current;
                    frames.Push(frame);
                    if (remaining != null && !remaining.Contains(w)) continue;
                    if (!index.ContainsKey(w)) Enter(w);
                    else if (active.Contains(w)) low[v] = Math.Min(low[v], index[w]);
                    continue;
                }
                if (frames.TryPeek(out var parent)) low[parent.Cell] = Math.Min(low[parent.Cell], low[v]);
                if (low[v] != index[v]) continue;
                if (stack.Peek() == v && !Edges[v].Contains(v))
                {
                    active.Remove(stack.Pop());
                    continue;
                }
                var incoming = new Dictionary<CellId, int>();
                CellId member;
                do
                {
                    member = stack.Pop();
                    active.Remove(member);
                    incoming[member] = 0;
                } while (member != v);
                var outgoing = new Dictionary<CellId, int>();
                foreach (var cell in incoming.Keys)
                {
                    int count = 0;
                    foreach (var dep in Edges[cell])
                        if (incoming.ContainsKey(dep)) { incoming[dep]++; count++; }
                    outgoing[cell] = count;
                }
                yield return incoming.Where(pair => pair.Key.Column > 0).Select(pair => new CycleNode(pair.Key, pair.Value, outgoing[pair.Key],
                    DynamicCells.Contains(pair.Key))).OrderByDescending(n => n.Weight).ToArray();
            }
        }
    }
}
