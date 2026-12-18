using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;
using static ExcelTurboRunner.Core.FormulaTurbo.UnifiedResultWriter;

namespace ExcelTurboRunner.Core.FormulaTurbo;

// Never infer business output rows from scene numbers. The independent register
// is appended at the end, preserving sheet indexes and all existing names.
internal static class ResultAudit
{
    private static readonly string[] Headers =
        ["状态（未达标）", "场景", "Worker", "分片内序号", "绝对容差", "最大绝对残差", "最大相对残差", "最差循环锚点", "诊断"];
    private static readonly int[] Widths = [23, 13, 11, 14, 17, 25, 25, 48, 84];

    private static string Title(IEnumerable<string> existing)
    {
        var used = existing.ToHashSet(StringComparer.OrdinalIgnoreCase);
        string name = "计算审计";
        for (int i = 2; used.Contains(name); i++) name = $"计算审计 ({i})";
        return name;
    }

    private static SceneResult[] Issues(RunAudit audit) => audit.Scenes.Where(x => x.Degraded)
        .OrderBy(x => x.Scene).ThenBy(x => x.Worker).ThenBy(x => x.Local).ToArray();

    private static string[] Fields(SceneResult s) =>
    [
        s.Divergence != null ? s.Tier : $"降级保留 {s.Tier}", s.Scene.ToString(), s.Worker.ToString(),
        s.Local.ToString(), SceneResult.Number(s.Target), s.Residual.ToString("R", CultureInfo.InvariantCulture),
        s.RelativeResidual?.ToString("R", CultureInfo.InvariantCulture) ?? "—", s.Cell,
        s.Divergence ?? "未通过收敛校验，保留值仅供复核"
    ];

    private static string LinkPart(ZipArchive output, string relPath, string target, string type, string contentType)
    {
        var links = LoadXml(output, relPath);
        var ids = links.Elements().Select(e => (string?)e.Attribute("Id")).ToHashSet();
        int i = 1;
        while (ids.Contains($"rId{i}")) i++;
        string id = $"rId{i}";
        links.Add(new XElement(links.Name.Namespace + "Relationship", new XAttribute("Id", id),
            new XAttribute("Type", type), new XAttribute("Target", target)));
        WriteXml(output, relPath, links);
        var types = LoadXml(output, "[Content_Types].xml");
        string path = relPath.StartsWith("xl/", StringComparison.Ordinal) ? "/xl/" + target : "/" + target;
        types.Add(new XElement(types.Name.Namespace + "Override", new XAttribute("PartName", path),
            new XAttribute("ContentType", contentType)));
        WriteXml(output, "[Content_Types].xml", types);
        return id;
    }

    internal static bool AddXmlSheet(ZipArchive output, XElement workbook, RunAudit audit)
    {
        var rows = Issues(audit);
        if (rows.Length == 0) return false;
        var ns = workbook.Name.Namespace;
        var sheets = workbook.Element(ns + "sheets") ?? throw new InvalidDataException("缺少工作表列表。");
        if (rows.Length >= 1048576 || (bool?)workbook.Element(ns + "workbookProtection")?.Attribute("lockStructure") == true)
        {
            AddProperties(output, audit);
            return false;
        }
        XNamespace rels = sheets.Elements(ns + "sheet").First().Attributes().Single(a => a.Name.LocalName == "id").Name.Namespace;
        string title = Title(sheets.Elements(ns + "sheet").Select(s => (string)s.Attribute("name")!));
        var assigned = sheets.Elements(ns + "sheet").Select(s => (uint)s.Attribute("sheetId")!).ToHashSet();
        uint sheetId = 1;
        while (assigned.Contains(sheetId)) sheetId++;
        string target = $"worksheets/sheet{sheetId}.xml";
        int n = 1;
        while (output.GetEntry("xl/" + target) != null) target = $"worksheets/sheet{n++}.xml";
        string id = LinkPart(output, "xl/_rels/workbook.xml.rels", target, rels.NamespaceName + "/worksheet",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
        sheets.Add(new XElement(ns + "sheet", new XAttribute("name", title), new XAttribute("sheetId", sheetId),
            new XAttribute(rels + "id", id)));

        // Inline string cells cannot introduce formulas, names or shared-string indexes.
        XElement Line(string[] values, int r) => new(ns + "row", new XAttribute("r", r),
            values.Select((value, column) => new XElement(ns + "c",
                new XAttribute("r", new Position(r, column + 1)), new XAttribute("t", "inlineStr"),
                new XElement(ns + "is", new XElement(ns + "t", value)))));
        var sheet = new XElement(ns + "worksheet",
            new XElement(ns + "sheetPr", new XElement(ns + "tabColor", new XAttribute("rgb", "FFB3261E"))),
            new XElement(ns + "cols", Widths.Select((width, i) => new XElement(ns + "col",
                new XAttribute("min", i + 1), new XAttribute("max", i + 1),
                new XAttribute("width", width), new XAttribute("customWidth", 1)))),
            new XElement(ns + "sheetData", Line(Headers, 1), rows.Select((s, i) => Line(Fields(s), i + 2))));
        WriteXml(output, "xl/" + target, sheet);
        audit.Formula.AuditLocation = $"工作表 {title}";
        return true;
    }

    internal static void AddBinarySheet(object workbook, RunAudit audit, CancellationToken token)
    {
        var rows = Issues(audit);
        if (rows.Length == 0) return;
        audit.Formula.AuditLocation = "";
        dynamic book = workbook;
        if (rows.Length >= 1048576 || (bool)book.ProtectStructure) return;
        using var com = new ComScope();
        dynamic all = com.Keep(book.Sheets);
        dynamic pages = com.Keep(book.Worksheets);
        dynamic active = com.Keep(book.ActiveSheet);
        var names = new List<string>();
        int count = all.Count;
        for (int i = 1; i <= count; i++) names.Add((string)com.Keep(all.Item[i]).Name);
        string title = Title(names);
        dynamic last = com.Keep(all.Item[count]);
        dynamic page = com.Keep(pages.Add(After: last));
        page.Name = title;
        com.Keep(page.Tab).Color = 0x1E26B3;
        for (int first = 0; first <= rows.Length; first += 20000)
        {
            token.ThrowIfCancellationRequested();
            int size = Math.Min(rows.Length + 1 - first, 20000);
            var data = new object[size, Headers.Length];
            for (int j = 0; j < size; j++)
            {
                string[] values = first + j == 0 ? Headers : Fields(rows[first + j - 1]);
                for (int c = 0; c < values.Length; c++) data[j,c] = "'" + values[c];
            }
            com.Keep(page.Range[$"{new Position(first + 1, 1)}:{new Position(first + size, Headers.Length)}"]).Value2 = data;
        }
        dynamic columns = com.Keep(page.Columns);
        for (int i = 0; i < Widths.Length; i++) com.Keep(columns.Item[i + 1]).ColumnWidth = Widths[i];
        active.Activate();
        audit.Formula.AuditLocation = $"工作表 {title}";
    }

    // Do not add a worksheet when the workbook structure is protected. Use
    // Excel's File > Info > Advanced Properties > Custom instead.
    internal static void AddProperties(ZipArchive output, RunAudit audit)
    {
        const string part = "docProps/custom.xml";
        XNamespace vt = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
        XElement props;
        if (output.GetEntry(part) != null) props = LoadXml(output, part);
        else
        {
            LinkPart(output, "_rels/.rels", part,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
                "application/vnd.openxmlformats-officedocument.custom-properties+xml");
            props = new XElement(XName.Get("Properties", "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"),
                new XAttribute(XNamespace.Xmlns + "vt", vt));
        }
        int pid = props.Elements().Select(e => (int?)e.Attribute("pid") ?? 1).DefaultIfEmpty(1).Max();
        var names = props.Elements().Select(e => (string?)e.Attribute("name")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        int n = 0;
        foreach (var s in Issues(audit))
        {
            string name;
            do name = $"ExcelTurboRunner 计算审计 {++n}"; while (!names.Add(name));
            props.Add(new XElement(props.Name.Namespace + "property",
                new XAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"), new XAttribute("pid", ++pid),
                new XAttribute("name", name), new XElement(vt + "lpwstr",
                    $"{s.Tier} · Scene {s.Scene} · Worker {s.Worker} · 残差 {s.Residual:R} · {s.Cell}")));
        }
        WriteXml(output, part, props);
        audit.Formula.AuditLocation = "文件 → 信息 → 高级属性 → 自定义";
    }
}
