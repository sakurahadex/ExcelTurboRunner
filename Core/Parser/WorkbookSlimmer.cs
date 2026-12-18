using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace ExcelTurboRunner.Core.Parser;

/// <summary>源文件始终只读。由调用方在整个 Job 结束后删除工作目录。</summary>
public static class WorkbookSlimmer
{
    private const string Workbook = "xl/workbook.xml";
    private const string Printers = "xl/printerSettings/";
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;

    /// <summary>分片计算在分发任务前一次创建所有副本，大表只解析和压缩一次。</summary>
    public static IReadOnlyList<string> CreateWorkerCopies(string sourcePath, Guid jobId, int workerCount)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(workerCount);
        var paths = new List<string> { CreateWorkerCopy(sourcePath, jobId, 0) };
        try
        {
            for (int i = 1; i < workerCount; i++)
            {
                string next = Path.Combine(Path.GetDirectoryName(paths[0])!, $"worker_{i}.xlsm");
                File.Copy(paths[0], next, overwrite: false);
                paths.Add(next);
            }
            return paths.AsReadOnly();
        }
        catch
        {
            foreach (string path in paths) File.Delete(path);
            throw;
        }
    }

    public static string CreateWorkerCopy(string sourcePath, Guid jobId, int workerIndex) =>
        WorkbookSource.Read(sourcePath, original => CreateWorkerCopy(original, jobId, workerIndex));

    private static string CreateWorkerCopy(FileStream original, Guid jobId, int workerIndex)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(workerIndex);
        string folder = Path.Combine(Path.GetTempPath(), "ExcelTurboRunner", jobId.ToString("N"));
        string path = Path.Combine(folder, $"worker_{workerIndex}{Path.GetExtension(original.Name)}");
        var version = WorkbookVersion.From(original);
        using var source = new ZipArchive(original, ZipArchiveMode.Read, leaveOpen: true);
        if (!source.Entries.Any(e => Names.Equals(e.FullName, Workbook)))
            throw new InvalidDataException("Missing xl/workbook.xml.");

        Directory.CreateDirectory(folder);
        // CreateNew 防止同名任务覆盖已存在的副本，失败时仅清理本次创建的文件。
        var output = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None,
            128 * 1024, FileOptions.SequentialScan);
        try
        {
            using (output)
                CopyPackage(source, output, original);
            version.Check(original);
            return path;
        }
        catch
        {
            File.Delete(path);
            throw;
        }
    }

    private static void CopyPackage(ZipArchive source, FileStream output, Stream original)
    {
        var rewritten = new Dictionary<string, XDocument?>(Names);
        var printerIds = new Dictionary<string, HashSet<string>>(Names);
        foreach (var entry in source.Entries)
        {
            string name = entry.FullName;
            if (Names.Equals(name, Workbook))
            {
                var xml = Load(entry);
                var root = xml.Root!;
                var ns = root.Name.Namespace;
                root.Elements(ns + "fileSharing").Remove();
                var properties = root.Element(ns + "workbookPr");
                if (properties == null)
                {
                    properties = new XElement(ns + "workbookPr");
                    // CT_Workbook 中 workbookPr 位于 fileVersion 之后、workbookProtection 之前。
                    if (root.Element(ns + "fileVersion") is XElement version)
                        version.AddAfterSelf(properties);
                    else
                        root.AddFirst(properties);
                }
                properties.SetAttributeValue("updateLinks", "never");
                rewritten.Add(name, xml);
            }
            else if (Names.Equals(name, "[Content_Types].xml"))
            {
                var xml = Load(entry);
                xml.Root!.Elements().Where(e => e.Name.LocalName == "Override" &&
                    IsPrinter(((string?)e.Attribute("PartName") ?? "").TrimStart('/'))).Remove();
                rewritten.Add(name, xml);
            }
            else if (name.StartsWith("xl/", StringComparison.OrdinalIgnoreCase) &&
                     name.EndsWith(".xml.rels", StringComparison.OrdinalIgnoreCase))
            {
                var xml = Load(entry);
                var links = xml.Root!.Elements().Where(e =>
                    (string?)e.Attribute("TargetMode") != "External" &&
                    (((string?)e.Attribute("Type"))?.EndsWith("/printerSettings", StringComparison.OrdinalIgnoreCase) == true ||
                     ((string?)e.Attribute("Target"))?.Contains("/printerSettings/", StringComparison.OrdinalIgnoreCase) == true)).ToArray();
                if (links.Length == 0) continue;

                string owner = name[..^5].Replace("/_rels/", "/", StringComparison.OrdinalIgnoreCase);
                printerIds.Add(owner, links.Attributes("Id").Select(a => a.Value).ToHashSet());
                links.Remove();
                rewritten.Add(name, xml.Root.HasElements ? xml : null);
            }
        }

        // 未关联打印配置时直接复制压缩包，仅更新小型元数据，避免解压和重压所有工作表。
        if (printerIds.Count == 0)
        {
            original.Position = 0;
            original.CopyTo(output);
            output.Position = 0;
            using var update = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true);
            foreach (var entry in update.Entries.Where(e => IsPrinter(e.FullName)).ToArray())
                entry.Delete();
            foreach (var (name, doc) in rewritten)
            {
                using var part = update.GetEntry(name)!.Open();
                part.SetLength(0);
                doc!.Save(part, SaveOptions.DisableFormatting);
            }
            return;
        }

        // 按条目流式复制。Update 模式会一直持有打开过的工作表解压数据，多个大表并发时内存过高。
        using var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
        foreach (var entry in source.Entries)
        {
            string name = entry.FullName;
            if (IsPrinter(name)) continue;
            bool changed = rewritten.TryGetValue(name, out var xml);
            if (changed && xml == null) continue;
            var copy = target.CreateEntry(name, CompressionLevel.Fastest);
            copy.LastWriteTime = entry.LastWriteTime;
            using var dest = copy.Open();
            if (changed)
            {
                xml!.Save(dest, SaveOptions.DisableFormatting);
                continue;
            }
            using var input = entry.Open();
            if (printerIds.TryGetValue(name, out var ids))
                CopySheet(input, dest, ids);
            else
                input.CopyTo(dest);
        }
    }

    private static bool IsPrinter(string name) => name.StartsWith(Printers, StringComparison.OrdinalIgnoreCase);

    private static XDocument Load(ZipArchiveEntry entry)
    {
        using var input = entry.Open();
        using var reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    private static void CopySheet(Stream input, Stream output, HashSet<string> ids)
    {
        using var reader = XmlReader.Create(input);
        using var writer = XmlWriter.Create(output, new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize
        });
        reader.MoveToContent();
        writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
        writer.WriteAttributes(reader, true);
        reader.MoveToElement();
        if (!reader.IsEmptyElement)
        {
            reader.Read();
            while (!reader.EOF && reader.Depth > 0)
            {
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "pageSetup")
                {
                    var page = (XElement)XNode.ReadFrom(reader);
                    page.Attributes().Where(a => a.Name.LocalName == "id" &&
                        a.Name.NamespaceName.EndsWith("/relationships", StringComparison.Ordinal) &&
                        ids.Contains(a.Value)).Remove();
                    page.WriteTo(writer);
                }
                else
                    writer.WriteNode(reader, true);
            }
        }
        writer.WriteEndElement();
    }
}
