using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

public sealed record MacroTarget(string Module, string Procedure, bool Accelerate = false,
    bool SlimWorkbook = true, bool LockRedraw = true, bool FoldCalculate = false, IterationSettings? Iteration = null,
    bool EnableEvents = false, bool FormulaOnly = false, bool Optimize = false, bool Thin = false, bool AutoConfirm = false);
/// <summary>所有 VBIDE 操作均在工作实例的 STA 上进行。仅向池内的临时副本注入。</summary>
public static class VbaHotPatcher
{
    public const string ModuleName = FixedPointAccelerator.ModuleName;
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
    private static Regex Pattern(string pattern, bool extended = false) => new(pattern,
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | (extended ? RegexOptions.None : RegexOptions.NonBacktracking),
        TimeSpan.FromSeconds(1));

    private static readonly Regex Refresh = Pattern(
        @"(?:^|\bThen\s+|\bElse\s+)\s*(?:Let\s+)?(?:[\w.]*\.\s*)?ScreenUpdating\s*=\s*(?<flag>True)(?=\s*(?:$|Else\b))", extended: true);
    private static readonly Regex Number = Pattern(@"^\s*\d+\s+");
    private static readonly Regex Remark = Pattern(@"^\s*Rem(?:\s|$)");

    // Only mirror direct, literal sheet switches before the first calculation.
    // Do not execute VBA, evaluate parameters or infer any business sheet names.
    internal static Dictionary<string, bool> CalculationSwitches(VbaProject project, MacroTarget target)
    {
        var result = new Dictionary<string, bool>(Names);
        var modules = project.Modules.Where(m => m.IsStandard).ToArray();
        var module = modules.Single(m => Names.Equals(m.Name, target.Module));
        var entry = module.Procedures.Single(p => Names.Equals(p.Name, target.Procedure));
        var setter = Pattern(@"^(?:ThisWorkbook\s*\.\s*)?(?:Work)?Sheets\s*\(\s*""(?<sheet>(?:[^""]|"""")+)""\s*\)\s*\.\s*EnableCalculation\s*=\s*(?<flag>True|False)$");
        var direct = Pattern(@"^(?:Call\s+)?(?<name>\w+(?:\.\w+)?)\s*(?:\(\s*\))?$");
        foreach (var line in VbaProjectInspector.Statements(module.Source))
        {
            if (line.First <= entry.StartLine) continue;
            if (line.First >= entry.EndLine || VbaProjectInspector.Calculation.IsMatch(line.Code) ||
                Regex.IsMatch(line.Code, @"(?i)^(?:For|Do|While|Else|GoTo|Select Case)\b", RegexOptions.NonBacktracking)) break;
            var call = direct.Match(line.Code);
            if (!call.Success) continue;
            string name = call.Groups["name"].Value;
            var methods = (from m in modules from p in m.Procedures
                           where Names.Equals(p.Name, name) || Names.Equals(m.Name + "." + p.Name, name)
                           select (m, p)).ToArray();
            if (methods.Length != 1) continue;
            var (owner, proc) = methods[0];
            if (proc.HasCalculate) break;
            var changes = VbaProjectInspector.Statements(owner.Source)
                .Where(s => s.First > proc.StartLine && s.Last < proc.EndLine)
                .Select(s => setter.Match(s.Text)).ToArray();
            if (changes.Any(m => !m.Success)) continue;
            foreach (var change in changes)
                result[change.Groups["sheet"].Value.Replace("\"\"", "\"")] = bool.Parse(change.Groups["flag"].Value);
        }
        return result;
    }


    public static string RewriteModule(string source, MacroTarget target) =>
        Rewrite(source, target.Module, target, null);

    internal static string Rewrite(string source, string module, MacroTarget target, ShardPlan? plan)
    {
        var (_, procedures) = VbaProjectInspector.Analyze(source, module, true, false);
        var selected = procedures.Where(p => plan?.Includes(module, p.Name) ??
            (Names.Equals(module, target.Module) && Names.Equals(p.Name, target.Procedure))).ToArray();
        var lines = source.ReplaceLineEndings("\n").Split('\n');
        var gates = new List<BlindShardExecutor.Gate>();
        if (plan is { Workers: > 1 } or { TrackSerial: true })
            foreach (var proc in selected.Where(p => plan.LoopOwners.Contains(ShardPlan.Key(module, p.Name))))
                gates.AddRange(BlindShardExecutor.FindGates(source, proc, plan.CalculateCalls, plan.StatusCallbacks));

        bool previous = false;
        for (int i = 0; i < lines.Length; ++i)
        {
            int first = i;
            string line = LogicalLine(lines, ref i);
            string replacement = target.LockRedraw ? RewriteLine(line, true) : line;
            if (selected.Any(p => first + 1 >= p.StartLine && i + 1 <= p.EndLine))
            {
                if (plan is { Workers: > 1 }) replacement = SilencePrompts(replacement);
                replacement = RewriteCalculate(replacement, target.Accelerate, target.FoldCalculate, ref previous);
            }
            else previous = false;
            if (replacement == line) continue;
            if (replacement.Length > 1023) throw new NotSupportedException($"VBA 第 {first + 1} 行过长。");
            lines[first] = replacement;
            for (int k = first + 1; k <= i; k++) lines[k] = "";
        }
        foreach (var gate in gates)
        {
            if(plan!.TrackSerial)
            {
                lines[gate.Before-1]=ModuleName+".CompletedIteration\r\n"+lines[gate.Before-1];
                continue;
            }
            for(int j=0;j<gate.Outputs.Count;j++)
            {
                var site=gate.Outputs[j];
                var prefix=BlindShardExecutor.ModuleName;
                lines[site.Line-1]=$"{prefix}.PreviousOffset = {site.Cursor}\r\n{lines[site.Line-1]}\r\n{prefix}.TrackOutput {j+1}, {site.Destination}, {site.Cursor}";
            }
            lines[gate.After - 1] += "\r\nIf " + BlindShardExecutor.ModuleName + ".OwnsStep() Then";
            if (gate.ProgressStart > 0)
            {
                lines[gate.ProgressStart - 1] = "If " + BlindShardExecutor.ModuleName + ".CurrentStepOwned() Then\r\n" + lines[gate.ProgressStart - 1];
                lines[gate.ProgressEnd - 1] = "End If\r\n" + lines[gate.ProgressEnd - 1];
            }
            lines[gate.Before - 1] = BlindShardExecutor.ModuleName + ".CompleteStep\r\n" + gate.Skip + "End If\r\n" + lines[gate.Before - 1];
        }
        return string.Join(source.Contains("\r\n") ? "\r\n" : "\n", lines);
    }

    // 等长遮蔽字符串、日期、方括号和嵌套参数。只在语句最外层识别分隔符和参数逗号。
    private static string Mask(string text, bool hideArguments = true)
    {
        char[] mask = text.ToCharArray();
        int depth = 0;
        char quote = '\0';
        for (int i = 0; i < mask.Length; i++)
        {
            char c = mask[i];
            if (quote != 0)
            {
                if (c == quote) quote = '\0';
                mask[i] = '~';
            }
            else if (c == '\'') break;
            else if (c is '"' or '[' || (c == '#' && text.IndexOf('#', i + 1) >= 0 &&
                     (i == 0 || !char.IsLetterOrDigit(text[i - 1]))))
            {
                quote = c == '[' ? ']' : c;
                mask[i] = '~';
            }
            else if (hideArguments && c == '(')
            {
                if (depth++ > 0) mask[i] = ' ';
            }
            else if (hideArguments && c == ')')
            {
                if (--depth > 0) mask[i] = ' ';
            }
            else if (depth > 0)
                mask[i] = ' ';
        }
        return new string(mask);
    }

    private static string RewriteLine(string line, bool lockRedraw)
    {
        string mask = Mask(line);
        var result = new StringBuilder();
        for (int pos = 0; pos < line.Length;)
        {
            int end = pos;
            while (end < mask.Length && mask[end] != '\'' &&
                   (mask[end] != ':' || (end + 1 < mask.Length && mask[end + 1] == '='))) end++;
            string raw = mask[pos..end];
            int start = pos + Number.Match(raw).Length;
            while (start < end && char.IsWhiteSpace(mask[start])) start++;
            if (Remark.IsMatch(mask[start..end]))
                return result.Append(line.AsSpan(pos)).ToString();

            int stop = end;
            while (stop > start && char.IsWhiteSpace(line[stop - 1])) stop--;
            string code = mask[start..stop], body = line[start..stop];
            if (lockRedraw)
            {
                    foreach (Match match in Refresh.Matches(code).Reverse())
                    {
                        Group flag = match.Groups["flag"];
                        body = body.Remove(flag.Index, flag.Length).Insert(flag.Index, "False");
                    }
            }
            result.Append(line.AsSpan(pos, start - pos)).Append(body).Append(line.AsSpan(stop, end - stop));
            if (end == line.Length || mask[end] == '\'')
                return result.Append(line.AsSpan(end)).ToString();
            result.Append(':');
            pos = end + 1;
        }
        return result.ToString();
    }

    private static readonly Regex Message = Pattern(@"(?<![\w.])(?:VBA\s*\.\s*(?:Interaction\s*\.\s*)?)?MsgBox\b", extended: true);
    private static readonly Regex StatementStart = Pattern(@"(?:^\s*(?:\d+\s+)?|:(?!=)|\bThen\b|\bElse\b)\s*(?:Call\s+)?$", extended: true);

    internal static string SilencePrompts(string line)
    {
        if (!line.Contains("MsgBox", StringComparison.OrdinalIgnoreCase)) return line;
        var mask = Mask(line, false);
        var comment = Regex.Match(mask, @"(?i)'|(?:^|:(?!=)|\bThen\b|\bElse\b)\s*Rem\b", RegexOptions.None, TimeSpan.FromSeconds(1));
        if (comment.Success) mask = mask[..comment.Index];
        var output = new StringBuilder();
        int copied = 0;
        foreach (Match call in Message.Matches(mask))
        {
            int start = call.Index, end = start + call.Length;
            if (start < copied || mask[..start].TrimEnd().EndsWith('.')) continue;
            var prefix = StatementStart.Match(mask[..start]);
            if (prefix.Success)
            {
                var keyword = Regex.Match(prefix.Value, @"(?i)\bCall\s+$", RegexOptions.NonBacktracking);
                if (keyword.Success) start = prefix.Index + keyword.Index;
                var boundary = Regex.Match(mask[end..], @"(?i):(?!=)|\bElse\b", RegexOptions.None, TimeSpan.FromSeconds(1));
                end = boundary.Success ? end + boundary.Index : mask.Length;
                if (line[..start].Trim().Length == 0 && end == mask.Length)
                    return "' suppressed MsgBox";
                // Inline If/Else and colon-separated statements must keep a legal body.
                output.Append(line,copied,start-copied).Append("Debug.Assert True ");
                copied = end;
                continue;
            }
            // Leave expressions intact. Only the runtime interceptor can see
            // dynamic prompt text and apply the per-run approval policy.

        }
        return output.Append(line.AsSpan(copied)).ToString();
    }

    private static readonly Regex SingleCalculate = Pattern(VbaProjectInspector.Calc);

    private static string LogicalLine(string[] lines, ref int i)
    {
        string line = lines[i];
        while (line.TrimEnd().EndsWith(" _", StringComparison.Ordinal) && i + 1 < lines.Length &&
               !Mask(line).Contains('\'') && !Remark.IsMatch(line))
            line = line.TrimEnd()[..^1] + lines[++i].TrimStart();
        return line;
    }

    internal static int[] CalculateRuns(string source)
    {
        var lines = source.ReplaceLineEndings("\n").Split('\n');
        var runs = new List<int>();
        bool previous = false;
        for (int i = 0; i < lines.Length; i++)
        {
            CalculationCode(LogicalLine(lines, ref i), out var matches, out bool standalone);
            foreach (Match m in matches)
            {
                int count = 1 + m.Groups["more"].Value.Count(c => c == ':');
                if (previous && standalone) runs[^1] += count;
                else runs.Add(count);
            }
            previous = standalone;
        }
        return runs.Where(n => n > 1).ToArray();
    }

    private static string CalculationCode(string line, out MatchCollection matches, out bool standalone)
    {
        var masked = Mask(line, hideArguments: false);
        int label = Number.Match(masked).Length;
        if (label != 0) masked = new string(' ', label) + masked[label..];
        int comment = masked.IndexOf('\'');
        if (comment >= 0) masked = masked[..comment];
        if (Remark.IsMatch(masked)) masked = "";
        var remark = Regex.Match(masked, @"(?i)(?:^|:|\bThen\b|\bElse\b)\s*Rem\b", RegexOptions.NonBacktracking);
        if (remark.Success) masked = masked[..remark.Index];
        matches = VbaProjectInspector.Calculation.Matches(masked);
        standalone = label == 0 && matches.Count == 1 && matches[0].Index == 0 &&
            matches[0].Groups["start"].Length == 0 && masked[matches[0].Length..].Trim().Length == 0;
        return masked;
    }

    private static string RewriteCalculate(string line, bool solve, bool fold, ref bool previous)
    {
        if (!solve && !fold) return line;
        string masked = CalculationCode(line, out var matches, out bool standalone);
        bool skip = fold && standalone && previous;
        previous = standalone;
        if (skip) return "' folded Calculate";
        foreach (Match m in matches.Reverse())
        {
            var one = m.Groups["one"];
            string replacement = solve ? ModuleName + ".TurboCalculate" : line.Substring(one.Index, one.Length);
            if (!fold && solve)
                replacement = SingleCalculate.Replace(masked[one.Index..(m.Index + m.Length)], replacement);
            line = line.Remove(one.Index, m.Index + m.Length - one.Index).Insert(one.Index, replacement);
        }
        return line;
    }

    // 仅改写用完即弃的 worker.xlsb，绝不把修改过的工程复制到结果工作簿。
    internal static void Apply(object workbook, ComScope com, MacroTarget target, ShardPlan plan, int index, string? solver, ShardAttempt? attempt = null)
    {
        dynamic project = com.Keep(((dynamic)workbook).VBProject);
        if ((int)project.Protection != 0) throw new InvalidOperationException("VBA 工程已锁定。");
        dynamic components = com.Keep(project.VBComponents);
        var remaining = new HashSet<string>(plan.Procedures, Names);
        var edits = new List<(object Module, int Count, string Source)>();
        int count = components.Count;
        for (int i = 1; i <= count; i++)
        {
            dynamic component = com.Keep(components.Item(i));
            string name = component.Name;
            if ((plan.HasCalculate && Names.Equals(name, ModuleName)) ||
                (plan.Workers > 1 && Names.Equals(name, BlindShardExecutor.ModuleName)))
                throw new InvalidOperationException($"模块 {name} 已存在，拒绝覆盖。");
            if (!plan.Procedures.Any(p => p.StartsWith(name + ".", StringComparison.OrdinalIgnoreCase))) continue;
            dynamic code = com.Keep(component.CodeModule);
            int n = code.CountOfLines;
            string source = (string)code.Lines[1, n];
            var (_, procedures) = VbaProjectInspector.Analyze(source, name, true, false);
            foreach (var proc in procedures) remaining.Remove(ShardPlan.Key(name, proc.Name));
            string rewritten = Rewrite(source, name, target with { Accelerate = plan.HasCalculate }, plan);
            if (source != rewritten) edits.Add(((object)code, n, rewritten));
        }
        if (remaining.Count != 0) throw new InvalidOperationException("副本中的目标过程与预检不符。");
        void Add(string name, string source)
        {
            dynamic component = com.Keep(components.Add(1));
            component.Name = name;
            dynamic code = com.Keep(component.CodeModule);
            code.AddFromString(source.ReplaceLineEndings("\r\n"));
        }
        if (plan.Workers > 1 && solver != null)
            solver = solver.Replace("SceneNumber = CLng(totalCalls)", "SceneNumber = ModTurboShard.StepNumber()");
        if (plan.HasCalculate)
        {
            string code=solver ?? FixedPointAccelerator.NativeProgressModule;
            Add(ModuleName,plan.TrackSerial?FixedPointAccelerator.IterationProgress(code):code);
        }
        if (plan.Workers > 1) Add(BlindShardExecutor.ModuleName, BlindShardExecutor.Counter(plan, index, attempt));
        foreach (var edit in edits)
        {
            dynamic code = edit.Module;
            code.DeleteLines(1, edit.Count);
            code.InsertLines(1, edit.Source.ReplaceLineEndings("\r\n"));
        }
    }
}
