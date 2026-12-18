using System.Buffers.Binary;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal static partial class UnifiedResultWriter
{
    // Apply only to the unpublished output after Excel has saved and closed it.
    // Switching the live writer to automatic would trigger another workbook-wide calculation.
    internal static void RestoreCalculation(string source, string destination, FormulaStats stats, RunAudit audit)
    {
        using var file = File.Open(source, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var original = new ZipArchive(file, ZipArchiveMode.Read);
        using var output = ZipFile.Open(destination, ZipArchiveMode.Update);
        string mode;
        if (original.GetEntry("xl/workbook.bin") is { } binary)
        {
            mode = RestoreBinary(binary, Required(output, binary.FullName));
            if (audit.Scenes.Any(s => s.Degraded) && stats.AuditLocation.Length == 0)
                ResultAudit.AddProperties(output, audit);
        }
        else
        {
            const string part = "xl/workbook.xml";
            XElement template = LoadXml(original, part);
            XElement workbook = LoadXml(output, part);
            XElement? saved = workbook.Element(workbook.Name.Namespace + "calcPr");
            XElement? sourceCalc = template.Element(template.Name.Namespace + "calcPr");
            mode = (string?)sourceCalc?.Attribute("calcMode") ?? "auto";
            bool changed = !XNode.DeepEquals(sourceCalc, saved);
            if (changed)
            {
                if (sourceCalc == null) saved?.Remove();
                else
                {
                    var copy = new XElement(sourceCalc) { Name = workbook.Name.Namespace + "calcPr" };
                    if (saved != null) saved.ReplaceWith(copy);
                    else if (workbook.Elements().FirstOrDefault(e => e.Name.LocalName is "oleSize" or
                        "customWorkbookViews" or "pivotCaches" or "smartTagPr" or "smartTagTypes" or
                        "webPublishing" or "fileRecoveryPr" or "webPublishObjects" or "extLst") is { } next)
                        next.AddBeforeSelf(copy);
                    else workbook.Add(copy);
                }
            }
            if (ResultAudit.AddXmlSheet(output, workbook, audit) || changed)
                WriteXml(output, part, workbook);
        }
        stats.OutputCalculation = $"已保留母本计算设置（{mode}）";
    }

    private static ZipArchiveEntry Required(ZipArchive archive, string path) =>
        archive.GetEntry(path) ?? throw new InvalidDataException($"缺少工作簿部件 {path}");

    internal static XElement LoadXml(ZipArchive archive, string path)
    {
        using var input = Required(archive, path).Open();
        return XElement.Load(input, LoadOptions.PreserveWhitespace);
    }

    internal static void WriteXml(ZipArchive archive, string path, XElement root)
    {
        using var output = (archive.GetEntry(path) ?? archive.CreateEntry(path)).Open();
        output.SetLength(0);
        root.Save(output, SaveOptions.DisableFormatting);
    }

    // Preserve the complete BrtCalcProp record, including the original flags,
    // counts and binary64 tolerance. Other BIFF12 records stay byte-for-byte intact.
    private static string RestoreBinary(ZipArchiveEntry source, ZipArchiveEntry target)
    {
        static (int Offset, int Size, int Payload) Locate(Stream input)
        {
            using var reader = new BinaryReader(input, System.Text.Encoding.UTF8, leaveOpen: true);
            while (input.Position < input.Length)
            {
                int offset = checked((int)input.Position);
                int id = reader.ReadByte();
                if (id >= 128) id = (id & 127) | reader.ReadByte() << 7;
                int size = reader.Read7BitEncodedInt();
                if (size is < 0 or > 0x0FFFFFFF || size > input.Length - input.Position)
                    throw new InvalidDataException("XLSB 工作簿记录损坏。");
                int payload = (int)input.Position;
                if (id == 157)
                {
                    if (size < 26) throw new InvalidDataException("XLSB 计算属性记录不完整。");
                    return (offset, payload + size - offset, payload);
                }
                input.Position += size;
            }
            return default;
        }

        using var original = new MemoryStream();
        using (var input = source.Open()) input.CopyTo(original);
        original.Position = 0;
        var a = Locate(original);
        using var stream = target.Open();
        var b = Locate(stream);
        if (a.Size > 0 && b.Size == 0)
            throw new InvalidDataException("Excel 保存时丢失了原始计算属性记录，无法安全还原。");
        var span = original.GetBuffer().AsSpan();
        if (b.Size > 0)
        {
            byte[] tail = a.Size == b.Size ? [] : new byte[checked((int)stream.Length - b.Offset - b.Size)];
            stream.Position = b.Offset + b.Size;
            stream.ReadExactly(tail);
            stream.Position = b.Offset;
            stream.Write(span.Slice(a.Offset, a.Size));
            if (a.Size != b.Size)
            {
                stream.Write(tail);
                stream.SetLength(stream.Position);
            }
        }
        if (a.Size == 0) return "auto";
        return BinaryPrimitives.ReadUInt32LittleEndian(span[(a.Payload + 4)..]) switch
        {
            0 => "manual", 2 => "autoNoTable", _ => "auto"
        };
    }
}
