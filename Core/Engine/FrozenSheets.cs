using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

// Only the disposable calculation copy may lose formulas. Never prune deferred
// sheets: their transitive parents are needed even if VBA doesn't read them.
internal static class FrozenSheets
{
    internal static HashSet<string> Select(FormulaGraph graph, MacroSheetAccess access,
        IReadOnlyDictionary<string, bool> switches)
    {
        var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (access.SkipReason != null || access.ChangesCalculationLater || access.Accessed.Count == 0)
            return result;
        // Consumers of formula identity can observe a frozen sheet even via
        // dynamic references. Keep such workbooks intact. An explicit macro
        // freeze already fixes the values read by ordinary downstream formulas.
        if (graph.Sensitive || graph.Diagnostics.Count != 0) return result;
        var tiers = RequiredSheets.SplitBySheet(graph, access,
            graph.Cycles.SelectMany(c => c).Select(n => n.Cell.Sheet).Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
        if (tiers.SkipReason == null)
            result.UnionWith(tiers.Tier0.Keys);
        foreach (var (name, enabled) in switches)
        {
            if (enabled) result.Remove(name);
            else if (!access.Accessed.Contains(name) && graph.InputsBySheet.TryGetValue(name, out var info)
                && !info.Opaque && info.FormulaCount > 0) result.Add(name);
        }
        return result;
    }

    internal static int Copy(string source, string destination, HashSet<string> sheets, CancellationToken token)
    {
        using var input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var zip = new ZipArchive(input, ZipArchiveMode.Read);
        XDocument Read(string part)
        {
            using var stream = (zip.GetEntry(part) ?? throw new InvalidDataException(part)).Open();
            return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        }
        const string rels = "xl/_rels/workbook.xml.rels", types = "[Content_Types].xml";
        var links = Read(rels);
        var content = Read(types);
        var book = Read("xl/workbook.xml");
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var omit = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var ids = book.Descendants().Where(x => x.Name.LocalName == "sheet" && sheets.Contains((string?)x.Attribute("name") ?? ""))
            .SelectMany(x => x.Attributes().Where(a => a.Name.LocalName == "id").Select(a => a.Value)).ToHashSet();
        foreach (var link in links.Root!.Elements().ToArray())
        {
            string type = (string?)link.Attribute("Type") ?? "";
            if (link.Attribute("TargetMode")?.Value == "External") continue;
            string target = (string?)link.Attribute("Target") ?? "";
            string path = Uri.UnescapeDataString(new Uri(new Uri("https://package/xl/workbook.xml"), target).AbsolutePath.TrimStart('/'));
            if (type.EndsWith("/calcChain", StringComparison.Ordinal))
            {
                omit.Add(path);
                link.Remove();
            }
            else if (ids.Contains((string?)link.Attribute("Id") ?? "") && type.EndsWith("/worksheet", StringComparison.Ordinal))
                paths.Add(path);
        }
        content.Root!.Elements().Where(x => omit.Contains(((string?)x.Attribute("PartName") ?? "").TrimStart('/'))).Remove();
        if (paths.Count != sheets.Count) throw new InvalidDataException("工作表关系不完整");
        using var file = new FileStream(destination, FileMode.CreateNew, FileAccess.Write);
        using var output = new ZipArchive(file, ZipArchiveMode.Create);
        int total = 0;
        byte[] buffer = new byte[131072];
        foreach (var part in zip.Entries)
        {
            token.ThrowIfCancellationRequested();
            string name = part.FullName;
            if (omit.Contains(name)) continue;
            using var dst = output.CreateEntry(name, CompressionLevel.Fastest).Open();
            if (name == types || name == rels)
            {
                (name == types ? content : links).Save(dst, SaveOptions.DisableFormatting);
                continue;
            }
            using var src = part.Open();
            if (paths.Remove(name)) total += Freeze(src, dst, token);
            else
                for (int read; (read = src.Read(buffer)) != 0;)
                {
                    token.ThrowIfCancellationRequested();
                    dst.Write(buffer, 0, read);
                }
        }
        if (paths.Count != 0) throw new InvalidDataException("未找到候选表");
        return total;
    }

    internal static int Freeze(Stream source, Stream target, CancellationToken token)
    {
        using var reader = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        using var writer = XmlWriter.Create(target, new XmlWriterSettings { Encoding = new System.Text.UTF8Encoding(false) });
        reader.MoveToContent();
        string ns = reader.NamespaceURI;
        int count = 0, depth = -1;
        bool needsCache = false;
        while (!reader.EOF)
        {
            token.ThrowIfCancellationRequested();
            if (reader.NodeType == XmlNodeType.Element)
            {
                if (reader.NamespaceURI == ns)
                {
                    if (reader.LocalName == "c" && !reader.IsEmptyElement) depth = reader.Depth;
                    else if (depth >= 0 && reader.Depth == depth + 1)
                    {
                        if (reader.LocalName == "f")
                        {
                            if (reader.GetAttribute("t") == "dataTable") throw new InvalidDataException("保留模拟运算表");
                            needsCache = true;
                            count++;
                            reader.Skip();
                            continue;
                        }
                        if (reader.LocalName == "v") needsCache = false;
                    }
                }
                writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                writer.WriteAttributes(reader, true);
                if (reader.IsEmptyElement) writer.WriteEndElement();
            }
            else if (reader.NodeType == XmlNodeType.EndElement)
            {
                if (reader.Depth == depth)
                {
                    if (needsCache) throw new InvalidDataException("公式缺少已保存缓存");
                    depth = -1;
                }
                writer.WriteFullEndElement();
            }
            else
            {
                writer.WriteNode(reader, true);
                continue;
            }
            reader.Read();
        }
        return count;
    }
}
