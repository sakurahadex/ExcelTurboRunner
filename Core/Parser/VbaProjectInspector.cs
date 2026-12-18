using System.Buffers.Binary;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using OpenMcdf;

namespace ExcelTurboRunner.Core.Parser;

public sealed record IterationSettings(bool Enabled, int MaxIterations, double MaxChange);

public sealed record VbaProject(int? CodePage, IReadOnlyList<VbaModule> Modules)
{
    internal double UncompressedXmlMB { get; init; }
    public IterationSettings? Iteration { get; init; }
    public IReadOnlyList<VbaSub> RunnableMacros { get; } =
        Modules.SelectMany(m => m.Procedures).Where(p => p.IsRunnable).ToArray();
}

public sealed record VbaModule(string Name, string StreamName, int TextOffset, bool IsStandard,
    bool IsPrivate, string Source, IReadOnlyList<VbaSub> Procedures);

/// <summary>行号从 1 开始，对应提取出的原始源码（包括 Attribute 行）。</summary>
public sealed record VbaSub(string ModuleName, string Name, int StartLine, int EndLine,
    bool IsRunnable, bool HasGoalSeek, IReadOnlyList<VbaForLoop> OuterLoops)
{
    public string? ButtonHost { get; internal set; }
    public bool ButtonBound { get; internal set; }
    public IReadOnlyList<string> MissingSheets { get; internal set; } = [];
    public bool HasCalculate { get; internal set; }
    internal string[] Calls { get; set; } = [];
}

public sealed record VbaForLoop(string Variable, string Start, string End, string? Step, int Line);

/// <summary>只读取 ZIP 和 CFB，不加载 Office、执行 VBA 或访问工作簿的外部链接。</summary>
public static class VbaProjectInspector
{
    private const int MaxProjectBytes = 256 * 1024 * 1024;
    private static readonly Encoding Unicode = new UnicodeEncoding(false, false, true);

    static VbaProjectInspector() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static VbaProject Inspect(string workbookPath) => InspectSaved(workbookPath).Project;

    internal static (VbaProject Project, WorkbookVersion Version) InspectSaved(string workbookPath,
        CancellationToken token = default) => WorkbookSource.Read(workbookPath, source =>
    {
        var version = WorkbookVersion.From(source);
        var result = Inspect(source);
        version.Check(source);
        return (result, version);
    }, token);

    private static VbaProject Inspect(Stream sourceStream)
    {
        using var archive = new ZipArchive(sourceStream, ZipArchiveMode.Read, leaveOpen: true);
        var inspection = WorkbookInspection.Read(archive);
        var settings = inspection.Settings;
        // BIFF12 stores the worksheet data in binary parts instead of XML.
        bool binaryBook = archive.GetEntry("xl/workbook.bin") != null;
        double size = archive.Entries.Where(e => e.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
            || binaryBook && e.Name.EndsWith(".bin", StringComparison.OrdinalIgnoreCase))
            .Sum(e => e.Length) / 1048576d;
        var entry = archive.GetEntry("xl/vbaProject.bin") ?? archive.Entries.FirstOrDefault(e =>
            e.FullName.Equals("xl/vbaProject.bin", StringComparison.OrdinalIgnoreCase));
        if (entry == null)
            return new VbaProject(null, []) { Iteration = settings, UncompressedXmlMB = size };

        using var input = entry.Open();
        using var binary = new MemoryStream(ReadBytes(input, entry.Length), writable: false);
        using var root = RootStorage.Open(binary);
        var storage = root.OpenStorage("VBA");
        using var directory = storage.OpenStream("dir");
        var records = new DirectoryReader(MsOvbaDecompressor.DecompressOffice(
            ReadBytes(directory, directory.Length), 16 * 1024 * 1024));
        (Encoding encoding, int count) = records.ReadProject();
        var modules = new List<VbaModule>(count);
        int remaining = MaxProjectBytes;
        for (int i = 0; i < count; i++)
        {
            var info = records.ReadModule(encoding);
            using var stream = storage.OpenStream(info.Stream);
            if (info.Offset > stream.Length)
                throw new InvalidDataException($"Invalid MODULEOFFSET for {info.Name}.");
            stream.Position = info.Offset;
            byte[] bytes = stream.Position == stream.Length ? [] : MsOvbaDecompressor.DecompressOffice(
                ReadBytes(stream, stream.Length - info.Offset), remaining);
            remaining -= bytes.Length;
            string source = Decode(encoding, bytes);
            var (isPrivate, procedures) = Analyze(source, info.Name, info.Standard, info.Private);
            modules.Add(new VbaModule(info.Name, info.Stream, info.Offset, info.Standard,
                isPrivate, source, procedures));
        }
        inspection.Annotate(modules);
        return new VbaProject(encoding.CodePage, modules.AsReadOnly()) { Iteration = settings, UncompressedXmlMB = size };
    }

    private static byte[] ReadBytes(Stream stream, long length)
    {
        if (length is < 0 or > MaxProjectBytes)
            throw new InvalidDataException($"Invalid VBA stream size: {length}.");
        var bytes = GC.AllocateUninitializedArray<byte>((int)length);
        stream.ReadExactly(bytes);
        return bytes;
    }

    private static string Decode(Encoding encoding, ReadOnlySpan<byte> bytes)
    {
        try { return encoding.GetString(bytes); }
        catch (DecoderFallbackException) when (encoding.CodePage == 936)
        {
            // 部分工程标为 GBK，实际嵌有 GB18030 四字节字符。
            return StrictEncoding(54936).GetString(bytes);
        }
    }

    private static Encoding StrictEncoding(int codePage) => Encoding.GetEncoding(codePage,
        EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);

    // [MS-OVBA] §2.3.4.2。按字节长度推进，不能在 MBCS 文本中搜索记录 ID。
    private sealed class DirectoryReader(byte[] data)
    {
        private int _position;

        private ReadOnlySpan<byte> Take(int size)
        {
            if (size < 0 || size > data.Length - _position)
                throw new InvalidDataException($"Truncated VBA/dir record at {_position}.");
            var value = data.AsSpan(_position, size);
            _position += size;
            return value;
        }

        private int Id() => BinaryPrimitives.ReadUInt16LittleEndian(Take(2));
        private int Size() => BinaryPrimitives.ReadInt32LittleEndian(Take(4));
        private ReadOnlySpan<byte> Field() => Take(Size());

        public (Encoding Encoding, int Count) ReadProject()
        {
            int codePage = 0;
            while (true)
            {
                int id = Id();
                switch (id)
                {
                    case 0x03: // PROJECTCODEPAGE
                        if (Size() != 2) throw new InvalidDataException("Invalid PROJECTCODEPAGE.");
                        codePage = Id();
                        break;
                    case 0x09: // PROJECTVERSION: Reserved + Major + Minor
                        Take(10);
                        break;
                    case 0x0D: // REFERENCEREGISTERED
                    case 0x2F: // REFERENCECONTROL: Twiddled
                    case 0x30: // REFERENCECONTROL: Extended (optional name may precede it)
                    case 0x0E: // REFERENCEPROJECT
                        Take(4); // 规范要求忽略外层 Size，使用各内部字段实际长度。
                        Field();
                        if (id == 0x0E) Field();
                        Take(id == 0x30 ? 26 : 6);
                        break;
                    case 0x0F: // PROJECTMODULES
                        if (Size() != 2 || codePage == 0)
                            throw new InvalidDataException("Missing PROJECTCODEPAGE or invalid PROJECTMODULES.");
                        int count = Id();
                        if (Id() != 0x13 || Size() != 2)
                            throw new InvalidDataException("Missing PROJECTCOOKIE.");
                        Take(2);
                        return (StrictEncoding(codePage), count);
                    default:
                        // 含 Unicode 配对字段的记录按两个独立的 ID / 长度 / 数据读取。
                        Field();
                        break;
                }
            }
        }

        public (string Name, string Stream, int Offset, bool Standard, bool Private) ReadModule(Encoding encoding)
        {
            if (Id() != 0x19) throw new InvalidDataException("Missing MODULENAME.");
            string name = Decode(encoding, Field());
            string stream = "";
            int offset = -1;
            bool? standard = null;
            bool isPrivate = false;
            while (true)
            {
                int id = Id();
                var value = Field();
                switch (id)
                {
                    case 0x47 when !value.IsEmpty: name = Unicode.GetString(value); break;
                    case 0x1A: stream = Decode(encoding, value); break;
                    case 0x32 when !value.IsEmpty: stream = Unicode.GetString(value); break;
                    case 0x31:
                        if (value.Length != 4) throw new InvalidDataException("Invalid MODULEOFFSET size.");
                        offset = BinaryPrimitives.ReadInt32LittleEndian(value);
                        break;
                    case 0x21: standard = true; break;
                    case 0x22: standard = false; break;
                    case 0x28: isPrivate = true; break;
                    case 0x2B:
                        if (name.Length == 0 || stream.Length == 0 || offset < 0 || standard == null)
                            throw new InvalidDataException($"Incomplete VBA module: {name}.");
                        return (name, stream, offset, standard.Value, isPrivate);
                }
            }
        }
    }

    private static Regex Pattern(string pattern, bool extended = false) => new(pattern,
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | (extended ? RegexOptions.None : RegexOptions.NonBacktracking),
        TimeSpan.FromSeconds(1));

    // .NET 正则按 UTF-16 码元匹配。GB18030 的扩展汉字也可能占两个码元。
    private const string Identifier = @"(?:[\p{L}_]|[\uD800-\uDBFF][\uDC00-\uDFFF])(?:\w|[\uD800-\uDBFF][\uDC00-\uDFFF])*";
    private static readonly Regex SubHeader = Pattern(
        @"^(?:(?<scope>Public|Private|Friend)\s+)?(?:Static\s+)?Sub\s+(?<name>" + Identifier + @")\s*(?:\((?<args>.*)\))?\s*$");
    private static readonly Regex SubEnd = Pattern(@"^End\s+Sub\b");
    private static readonly Regex OptionPrivate = Pattern(@"^Option\s+Private\s+Module\b");
    private static readonly Regex GoalSeek = Pattern(@"\.\s*GoalSeek\b");
    private static readonly Regex ForStart = Pattern(@"^For\s+");
    private static readonly Regex Counter = Pattern(@"^For\s+(?<var>" + Identifier + @"[%&^!#@]?)\s*=\s*");
    private static readonly Regex ToKeyword = Pattern(@"\bTo\b");
    private static readonly Regex StepKeyword = Pattern(@"\bStep\b");
    private static readonly Regex Next = Pattern(@"^Next\b");
    private static readonly Regex LineNumber = Pattern(@"^\s*\d+\s+");
    private static readonly Regex Rem = Pattern(@"^\s*Rem(?:\s|$)");

    // Shared by the inspector, sharder and rewriter. Input must already have literals masked.
    private const string Boundary = @"(?:^|:|\bThen\b|\bElse\b)";
    internal const string Calc = @"(?:Call\s+)?(?:Application\s*\.\s*)?Calculate(?:\s*\(\s*\))?";
    internal static readonly Regex Calculation = Pattern(
        @"(?<start>" + Boundary + @")\s*(?<one>" + Calc +
        @")(?<more>(?:\s*:\s*" + Calc + @")*)(?=\s*(?:$|:|\bElse\b))", extended: true);
    private static readonly Regex Invocation = Pattern(Boundary + @"\s*(?:Call\s+)?(?<name>" + Identifier +
        @"(?:\s*\.\s*" + Identifier + @")?)(?=\s*(?:\(|$|\bElse\b)|\s+[^=\s])", extended: true);
    private static readonly Regex InlineRem = Pattern(@"\b(?:Then|Else)\s+Rem\b");
    internal static IEnumerable<string> CallsIn(string code) =>
        Invocation.Matches(code).Select(m => Regex.Replace(m.Groups["name"].Value, @"\s+", "", RegexOptions.NonBacktracking));

    internal static IEnumerable<(string Call, VbaModule Module, VbaSub Procedure)> DirectCalculations(
        VbaProject project, VbaSub entry)
    {
        var standards = project.Modules.Where(m => m.IsStandard).ToArray();
        foreach (string call in entry.Calls)
        {
            var choices = (from module in standards
                           from sub in module.Procedures
                           where call.Equals(call.Contains('.') ? module.Name + "." + sub.Name : sub.Name,
                               StringComparison.OrdinalIgnoreCase)
                           select (module, sub)).ToArray();
            var local = choices.Where(x => x.module.Name.Equals(entry.ModuleName, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (local.Length != 0) choices = local;
            if (choices.Length == 1 && choices[0].sub.HasCalculate)
                yield return (call, choices[0].module, choices[0].sub);
        }
    }

    internal static (bool, IReadOnlyList<VbaSub>) Analyze(string source, string module, bool standard, bool isPrivate)
    {
        var procedures = new List<VbaSub>();
        var loops = new List<VbaForLoop>();
        string? name = null;
        int start = 0, depth = 0;
        bool runnable = false, hasGoalSeek = false;
        bool calculates = false;
        var calls = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (text, code, line, lastLine) in Statements(source))
        {
            if (name == null)
            {
                if (OptionPrivate.IsMatch(code)) isPrivate = true;
                Match header = SubHeader.Match(code);
                if (!header.Success) continue;
                name = header.Groups["name"].Value;
                start = line;
                string scope = header.Groups["scope"].Value;
                runnable = standard && !isPrivate &&
                    (scope.Length == 0 || scope.Equals("Public", StringComparison.OrdinalIgnoreCase)) &&
                    string.IsNullOrWhiteSpace(header.Groups["args"].Value);
                loops.Clear();
                depth = 0;
                hasGoalSeek = false;
                calculates = false;
                calls.Clear();
                continue;
            }
            if (SubEnd.IsMatch(code))
            {
                procedures.Add(new VbaSub(module, name, start, lastLine, runnable, hasGoalSeek, loops.ToArray())
                    { HasCalculate = calculates, Calls = calls.ToArray() });
                name = null;
                continue;
            }

            hasGoalSeek |= GoalSeek.IsMatch(code);
            calculates |= Calculation.IsMatch(code);
            calls.UnionWith(CallsIn(code));
            if (Next.IsMatch(code))
            {
                // Next j, i 可同时结束多层 For。
                depth = Math.Max(0, depth - 1 - code.Count(c => c == ','));
            }
            else if (ForStart.IsMatch(code))
            {
                // For Each 也占用嵌套层级，但不是可按数字上下界分片的循环。
                depth++;
                if (depth > 1) continue;
                Match counter = Counter.Match(code);
                if (!counter.Success) continue;
                Match to = ToKeyword.Match(code, counter.Length);
                if (!to.Success) continue;
                int afterTo = to.Index + to.Length;
                Match step = StepKeyword.Match(code, afterTo);
                string lower = text[counter.Length..to.Index].Trim();
                string upper = text[afterTo..(step.Success ? step.Index : text.Length)].Trim();
                string? increment = step.Success ? text[(step.Index + step.Length)..].Trim() : null;
                if (lower.Length > 0 && upper.Length > 0)
                    loops.Add(new VbaForLoop(counter.Groups["var"].Value, lower, upper, increment, line));
            }
        }
        return (isPrivate, procedures.AsReadOnly());
    }

    // 保留表达式原文。等长掩码只用于匹配，避免引号内的关键字、冒号和单引号干扰分析。
    internal static IEnumerable<(string Text, string Code, int First, int Last)> Statements(string source)
    {
        using var reader = new StringReader(source);
        var text = new StringBuilder();
        var mask = new StringBuilder();
        int line = 0, first = 1;
        while (reader.ReadLine() is string raw)
        {
            line++;
            if (text.Length == 0) first = line;
            string part = raw.TrimEnd();
            bool quoted = false;
            for (int i = 0; i < part.Length; i++)
            {
                char c = part[i];
                if (c == '\'' && !quoted) break;
                if (c == '"') quoted = !quoted;
                text.Append(c);
                mask.Append(quoted || c == '"' ? '~' : c);
            }
            if (mask.Length >= 2 && mask[^1] == '_' && char.IsWhiteSpace(mask[^2]))
            {
                text.Length--;
                mask.Length--;
                continue;
            }

            string original = text.ToString(), masked = mask.ToString();
            text.Clear();
            mask.Clear();
            for (int pos = 0; pos < masked.Length;)
            {
                int end = pos;
                while (end < masked.Length && (masked[end] != ':' ||
                       (end + 1 < masked.Length && masked[end + 1] == '='))) end++;
                string code = masked[pos..end];
                int skip = LineNumber.Match(code).Length;
                code = code[skip..].Trim();
                if (Rem.IsMatch(code)) break;
                var remark = InlineRem.Match(code);
                if (remark.Success) code = code[..remark.Index].TrimEnd();
                if (code.Length > 0)
                    yield return (original[(pos + skip)..end].Trim(), code, first, line);
                if (remark.Success) break;
                pos = end + 1;
            }
        }
    }
}
