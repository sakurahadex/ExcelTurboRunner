using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ExcelTurboRunner.Core.Parser;

internal sealed class WorkbookInspection
{
    private readonly HashSet<string> _sheets = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _bindings = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string,HashSet<string>> _hosts=new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string,HashSet<string>> _owners=new(StringComparer.OrdinalIgnoreCase);
    private static IEnumerable<(string Id,string Path)> Relationships(ZipArchive zip,string source)
    {
        int split=source.LastIndexOf('/')+1;
        var part=zip.GetEntry(source[..split]+"_rels/"+source[split..]+".rels");
        if(part==null)yield break;
        using var stream=part.Open();
        var root=XElement.Load(stream);
        foreach(var r in root.Elements())
            if(r.Attribute("Id")?.Value is string id && r.Attribute("Target")?.Value is string target &&
                (string?)r.Attribute("TargetMode")!="External")
                yield return (id,Uri.UnescapeDataString(new Uri(new Uri("https://package.invalid/"+source),target).AbsolutePath[1..]));
    }

    private void MapButtonHosts(ZipArchive zip,Dictionary<string,string> parts,string? id,string title)
    {
        if(id==null||!parts.TryGetValue(id,out var page))return;
        foreach(var link in Relationships(zip,page))
        {
            if(!_owners.TryGetValue(link.Path,out var hosts))_owners[link.Path]=hosts=new(StringComparer.OrdinalIgnoreCase);
            hosts.Add(title);
        }
    }

    internal IterationSettings? Settings { get; private set; }
    private static readonly Regex SheetRef = new(
        @"\b(?:WorkSheets|Sheets)\s*(?:\.\s*Item\s*)?\(\s*(?<name>~+)\s*\)",
        RegexOptions.NonBacktracking | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    internal static WorkbookInspection Read(ZipArchive package)
    {
        var info = new WorkbookInspection();
        if (package.GetEntry("xl/workbook.xml") is { } xml)
        {
            using var input = xml.Open();
            var root = XElement.Load(input);
            var ns = root.Name.Namespace;
            var parts=Relationships(package,xml.FullName).ToDictionary(p=>p.Id,p=>p.Path);
            foreach (var sheet in root.Element(ns + "sheets")?.Elements(ns + "sheet") ?? [])
            {
                if(sheet.Attribute("name") is not XAttribute title)continue;
                info._sheets.Add(title.Value);
                var id=sheet.Attributes().FirstOrDefault(a=>a.Name.LocalName=="id")?.Value;
                info.MapButtonHosts(package,parts,id,title.Value);
            }
            var calc = root.Element(ns + "calcPr");
            info.Settings = new IterationSettings((bool?)calc?.Attribute("iterate") ?? false,
                (int?)calc?.Attribute("iterateCount") ?? 100, (double?)calc?.Attribute("iterateDelta") ?? 0.001);
        }
        else if (package.GetEntry("xl/workbook.bin") is { } binary)
            info.ReadBinary(package,binary);
        foreach (var part in package.Entries)
        {
            if (!(part.FullName.StartsWith("xl/drawings/", StringComparison.OrdinalIgnoreCase) ||
                  part.FullName.StartsWith("xl/ctrlProps/", StringComparison.OrdinalIgnoreCase)) ||
                !(part.Name.EndsWith(".vml", StringComparison.OrdinalIgnoreCase) ||
                  part.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))) continue;
            using var stream = part.Open();
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            try
            {
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element) continue;
                    if (reader.GetAttribute("macro") is string macro) info.Bind(macro,part.FullName);
                    if (reader.LocalName == "FmlaMacro") info.Bind(reader.ReadString(),part.FullName);
                }
            }
            catch (XmlException) { /* 旧版 VML 可能含非 XML 的扩展标记，不影响 VBA 源码提取。 */ }
        }
        return info;
    }

    private void Bind(string value,string part)
    {
        string action = value.Trim().TrimStart('=');
        int separator = action.LastIndexOf('!');
        if (separator >= 0) action = action[(separator + 1)..].Trim();
        if (action.EndsWith("()", StringComparison.Ordinal)) action = action[..^2].TrimEnd();
        if(action.Length==0)return;
        _bindings.Add(action);
        if(!_hosts.TryGetValue(action,out var hosts))_hosts[action]=hosts=new(StringComparer.OrdinalIgnoreCase);
        if(_owners.TryGetValue(part,out var pages))hosts.UnionWith(pages);
        else hosts.Add("");
    }

    internal void Annotate(IReadOnlyList<VbaModule> modules)
    {
        var runnable = modules.SelectMany(m => m.Procedures).Where(p => p.IsRunnable).ToArray();
        var unique = runnable.GroupBy(p => p.Name, StringComparer.OrdinalIgnoreCase).Where(g => g.Count() == 1)
            .Select(g => g.Key).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var module in modules)
        {
            var lines = module.Source.ReplaceLineEndings("\n").Split('\n');
            foreach (var sub in module.Procedures.Where(p => p.IsRunnable))
            {
                sub.ButtonBound = _bindings.Contains(sub.ModuleName + "." + sub.Name) ||
                    (unique.Contains(sub.Name) && _bindings.Contains(sub.Name));
                var hosts=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if(_hosts.TryGetValue(sub.ModuleName+"."+sub.Name,out var qualified))hosts.UnionWith(qualified);
                if(unique.Contains(sub.Name)&&_hosts.TryGetValue(sub.Name,out var simple))hosts.UnionWith(simple);
                sub.ButtonHost=hosts.Count==1&&!hosts.Contains("")?hosts.Single():null;
                if (_sheets.Count == 0) continue;
                var missing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                string body = string.Join("\n", lines, sub.StartLine - 1, sub.EndLine - sub.StartLine + 1);
                foreach (var statement in VbaProjectInspector.Statements(body))
                foreach (Match hit in SheetRef.Matches(statement.Code))
                {
                    // 仅检查明确属于本工作簿的字符串常量，忽略注释、动态下标和外部工作簿。
                    string owner = statement.Code[..hit.Index].TrimEnd();
                    if (owner.EndsWith('.') && !owner.EndsWith("ThisWorkbook.", StringComparison.OrdinalIgnoreCase) &&
                        !owner.EndsWith("ActiveWorkbook.", StringComparison.OrdinalIgnoreCase) && owner != ".") continue;
                    var g = hit.Groups["name"];
                    if (g.Length < 2 || statement.Text[g.Index] != '"') continue;
                    string title = statement.Text.Substring(g.Index + 1, g.Length - 2).Replace("\"\"", "\"");
                    if (!_sheets.Contains(title)) missing.Add(title);
                }
                sub.MissingSheets = missing.ToArray();
            }
        }
    }

    // [MS-XLSB] BrtBundleSh (156) 与 BrtCalcProp (157)，其他记录流式跳过。
    private void ReadBinary(ZipArchive zip,ZipArchiveEntry part)
    {
        var parts=Relationships(zip,part.FullName).ToDictionary(p=>p.Id,p=>p.Path);
        using var stream = part.Open();
        using var reader = new BinaryReader(stream);
        var scratch = new byte[8192];
        void Skip(int count)
        {
            while (count > 0)
            {
                int size = Math.Min(count, scratch.Length);
                stream.ReadExactly(scratch.AsSpan(0, size));
                count -= size;
            }
        }
        while (stream.ReadByte() is int first && first >= 0)
        {
            int id = first < 128 ? first : (first & 127) | (reader.ReadByte() << 7);
            int size = reader.Read7BitEncodedInt();
            if (size is < 0 or > 0x0FFFFFFF) throw new InvalidDataException("工作簿记录长度无效。");
            if (id == 156 && size >= 16)
            {
                Skip(8);
                uint length = reader.ReadUInt32();
                int bytes = length == uint.MaxValue ? 0 : checked((int)length * 2);
                if (bytes > size - 16) throw new InvalidDataException("工作表关系长度无效。");
                string? link=null;
                if(bytes is >0 and <=2048)link=Encoding.Unicode.GetString(reader.ReadBytes(bytes));
                else Skip(bytes);
                int title = checked(reader.ReadInt32() * 2);
                if (title < 0 || title > size - 16 - bytes || title > 1024) throw new InvalidDataException("工作表名称长度无效。");
                string sheet=Encoding.Unicode.GetString(reader.ReadBytes(title));
                _sheets.Add(sheet);
                MapButtonHosts(zip,parts,link,sheet);
                size -= 16 + bytes + title;
            }
            else if (id == 157 && size >= 26)
            {
                Skip(8);
                int count = reader.ReadInt32();
                double delta = reader.ReadDouble();
                Skip(4);
                Settings = new IterationSettings((reader.ReadUInt16() & 4) != 0, count, delta);
                size -= 26;
            }
            Skip(size);
        }
        Settings ??= new IterationSettings(false, 100, 0.001);
    }
}
