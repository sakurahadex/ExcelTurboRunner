using System.Text.RegularExpressions;
using ExcelTurboRunner.Core.Parser;

namespace ExcelTurboRunner.Core.Engine;

internal sealed record ShardPlan(int Workers, HashSet<string> Procedures, HashSet<string> LoopOwners,
    HashSet<string> CalculateCalls, bool HasCalculate, string? Reason)
{
    internal bool TrackSerial {get;init;}
    internal string? Host {get;init;}
    internal int OutputCount {get;init;}
    internal int OutputLine {get;init;}
    internal bool Buffered { get; init; }
    internal bool SkipWorkbookSave { get; init; }
    internal IReadOnlySet<string> StatusCallbacks { get; init; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    public static string Key(string module, string procedure) => module + "." + procedure;
    public bool Includes(string module, string procedure) => Procedures.Contains(Key(module, procedure));
    public ShardPlan Serial(string reason) => this with { Workers = 1, Reason = reason };
}

/// <summary>从逻辑语句构建循环树。无法证明入口、出口和收集位置安全时不生成分片代码。</summary>
internal static partial class BlindShardExecutor
{
    internal const string ModuleName = "ModTurboShard";
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
    private static Regex Pattern(string pattern, bool extended = false) => new(pattern,
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | (extended ? RegexOptions.None : RegexOptions.NonBacktracking),
        TimeSpan.FromSeconds(1));
    private static readonly Regex Calculate = VbaProjectInspector.Calculation;
    private static readonly Regex For = Pattern(@"^For\s+(?:Each\s+\w+\s+In\b|\w+[%&^!]?\s*=.+\bTo\b)");
    private static readonly Regex Hazard = Pattern(@"(?:^|\s)(?:GoTo|GoSub|Resume|Exit|Return|End\s*$|Stop|ReDim|Erase|DoEvents|On\s+Error|Randomize|Rnd|Static|While|Do|Loop|Wend|Dim)\b|^#");
    private static readonly Regex Increment = Pattern(@"^(?<var>\w+)\s*=\s*\k<var>\s*[+-]\s*1&?$", extended: true);
    private static readonly Regex Accumulate = Pattern(@"(?:^|\bThen\s+|\bElse\s+)(?:Let\s+)?(?<var>\w+)\s*=.*\b\k<var>\b", extended: true);
    private static readonly Regex Declaration = Pattern(@"^(?:Dim|ReDim|Static|Private|Public)\b");
    private static readonly Regex ArrayDeclaration = Pattern(@"\b(?<name>\w+)(?<suffix>[%&^!#$]?)\s*\((?:[^()]|\((?<nest>)|\)(?<-nest>))*(?(nest)(?!))\)(?:\s+As\s+(?<type>\w+))?(?=\s*(?:,|$))", extended: true);
    private static readonly Regex ArrayWrite = Pattern(@"(?:^|\bThen\s+|\bElse\s+)(?:Let\s+)?(?<slot>(?<name>\w+)\s*\((?<indices>(?:[^()]|\((?<nest>)|\)(?<-nest>))+(?(nest)(?!)))\))\s*=", extended: true);
    private static readonly Regex Assigned = Pattern(@"^(?:(?:For|Let)\s+)?(?<name>\w+)\s*=");
    private sealed record Statement(string Code, int First, int Last);
    private sealed class Loop(int open)
    {
        internal readonly int Open = open;
        internal bool HasComputingChild;
        internal bool Computes;
    }
    private static readonly Regex StatusAssignment = Pattern(@"^(?:Application\s*\.\s*)?StatusBar\s*=\s*(?<value>.+)$");
    private static readonly Regex StatusCall = Pattern(
        @"^(?:Call\s+(?<name>[\w.]+)\s*\(\s*[\w~]+(?:\s*,\s*[\w~]+)*\s*\)|(?<name>[\w.]+)\s+[\w~]+(?:\s*,\s*[\w~]+)*)$");
    private static readonly Regex SheetWrite = Pattern(
        @"(?:\b(?:Range|Cells|Resize|Offset)\s*\([^=]*\)|\.\s*Value2?)\s*=\s*(?<rhs>.+)$");
    internal readonly record struct Gate(int After, int Before, string Skip, int ProgressStart, int ProgressEnd,
        bool DeferredOutput)
    {
        internal IReadOnlyList<OutputSite> Outputs {get;init;}=[];
    }

    private static List<Statement> Body(string source, VbaSub sub) =>
        VbaProjectInspector.Statements(source).Where(s => s.First >= sub.StartLine && s.Last <= sub.EndLine)
            .Select(s => new Statement(s.Code, s.First, s.Last)).ToList();

    // A name alone proves nothing about a helper's side effects. Only admit
    // unambiguous Subs with a single status assignment, no nested calls or
    // object access, and only parameters, literals and arithmetic on the RHS.
    internal static bool IsStatusCall(string code,IReadOnlySet<string> status)=>
        status.Contains(StatusCall.Match(code).Groups["name"].Value);

    // Accept a display-only callback by its body, never by the procedure name.
    private static readonly Regex ViewFunction=Pattern(@"^(?:Public\s+|Private\s+)?Function\s+(\w+)\s*\(([\w,\s]*)\)$");
    private static readonly Regex ViewLine=Pattern(@"^(?:DoEvents|\w+\.Repaint|(?:\w+|\w+\.\w+(?:\.Width)?)\s*=\s*[\w~\s+*/&.,()-]+)$");
    internal static HashSet<string> StatusCallbacks(VbaProject project)
    {
        var candidates = project.Modules.Where(m => m.IsStandard)
            .SelectMany(m => m.Procedures.Select(p => (m, p))).ToArray();
        var result = new HashSet<string>(Names);
        foreach(var mod in project.Modules.Where(m=>m.IsStandard))
        {
            var lines=VbaProjectInspector.Statements(mod.Source).ToArray();
            for(int i=0;i<lines.Length;i++)
            {
                var fn=ViewFunction.Match(lines[i].Code);
                if(!fn.Success)continue;
                var args=fn.Groups[2].Value.Split(',',StringSplitOptions.TrimEntries);
                var body=lines.Skip(i+1).TakeWhile(s=>!Names.Equals(s.Code,"End Function")).ToArray();
                if(body.Length==0||i+body.Length+1>=lines.Length||!body.Any(s=>StatusAssignment.IsMatch(s.Code)))continue;
                var repaints=body.Select(s=>s.Code.Split('.')).Where(p=>p.Length==2&&Names.Equals(p[1],"Repaint"))
                    .Select(p=>p[0]).ToHashSet(Names);
                var allowed=args.Concat(new[]{"Application","StatusBar","Format","Repaint","DoEvents","Width"}).ToHashSet(Names);
                bool valid=true;
                foreach(var s in body)
                {
                    if(!ViewLine.IsMatch(s.Code)){valid=false;break;}
                    var lhs=s.Code.Split('=')[0].Trim();
                    if(args.Contains(lhs,Names)){valid=false;break;}
                    // Only the repainted form's own controls may be written. Reject
                    // callbacks mutating arbitrary objects or accepting aliased arguments.
                    if(lhs.Contains('.')&&!StatusAssignment.IsMatch(s.Code)&&!repaints.Contains(lhs.Split('.')[0]))
                    {valid=false;break;}
                    if(!lhs.Contains('.'))allowed.Add(lhs);
                    if(Regex.IsMatch(s.Code,@"(?i)\b(?:Range|Cells|Names|Sheets|Worksheets|Calculate|ActiveSheet|Run|Call|Evaluate)\b",RegexOptions.NonBacktracking)||
                       Regex.Matches(s.Code,@"(\w+)\s*\(",RegexOptions.NonBacktracking).Any(m=>!Names.Equals(m.Groups[1].Value,"Format"))||
                       Regex.Matches(s.Code,@"\b\w+\b",RegexOptions.NonBacktracking).Any(m=>!allowed.Contains(m.Value)&&
                        !(m.Index>0 && s.Code[m.Index-1]=='.') && !s.Code.AsSpan(m.Index+m.Length).StartsWith(".")))
                       {valid=false;break;}
                }
                if(valid)
                {
                    string name=fn.Groups[1].Value;
                    result.Add(ShardPlan.Key(mod.Name,name));
                    if(!candidates.Any(p=>Names.Equals(p.p.Name,name)) &&
                        project.Modules.Where(x=>x.IsStandard).SelectMany(x=>VbaProjectInspector.Statements(x.Source))
                        .Count(x=>Names.Equals(ViewFunction.Match(x.Code).Groups[1].Value,name))==1)
                        result.Add(name);
                }
            }
        }
        foreach (var (m, p) in candidates)
        {
            if (p.HasCalculate || !m.Source.Contains("StatusBar", StringComparison.OrdinalIgnoreCase)) continue;
            var body = Body(m.Source, p);
            if (body.Count != 3 || !StatusAssignment.Match(body[1].Code).Success) continue;
            string rhs = StatusAssignment.Match(body[1].Code).Groups["value"].Value;
            if (!Regex.IsMatch(rhs, @"^[\w~\s+*/&-]+$", RegexOptions.NonBacktracking)) continue;
            var args = Regex.Matches(body[0].Code, @"(?i)[(,]\s*(?:By(?:Val|Ref)\s+)?(?<arg>\w+)", RegexOptions.NonBacktracking)
                .Select(x => x.Groups["arg"].Value).ToHashSet(Names);
            if (Regex.Matches(rhs, @"\w+", RegexOptions.NonBacktracking).Any(x => !int.TryParse(x.Value, out _) && !args.Contains(x.Value))) continue;
            result.Add(ShardPlan.Key(m.Name, p.Name));
            if (candidates.Count(other => Names.Equals(other.p.Name, p.Name)) == 1) result.Add(p.Name);
        }
        return result;
    }

    internal static ShardPlan PlanForRun(VbaProject project, MacroTarget target, int requested,
        Action<string> log, out long? estimate)
    {
        var plan = Plan(project, target, requested);
        // Serial execution has no ownership filter. Count only completed iterations
        // if the same loop boundary can also be proved for parallel execution.
        if(requested==1 && plan.HasCalculate)
        {
            var candidate=Plan(project,target,2);
            if(candidate.Workers==2)plan=plan with {TrackSerial=true,StatusCallbacks=candidate.StatusCallbacks,Host=candidate.Host};
        }
        estimate = plan.Workers>1||plan.TrackSerial ? EstimateSteps(project, target, plan):null;
        if (estimate is > 0 && estimate < plan.Workers)
        {
            log($"[并发调度] 请求 {requested} 核，静态循环仅 {estimate} 步，按 {estimate} 核执行。");
            plan = plan with { Workers=(int)estimate.Value,TrackSerial=estimate==1 };
        }
        if (plan.Workers > 1)
        {
            try
            {
                foreach (var m in project.Modules.Where(m => m.IsStandard))
                    if (m.Procedures.Any(p => plan.Includes(m.Name, p.Name)))
                        VbaHotPatcher.Rewrite(m.Source, m.Name, target, plan);
            }
            catch (NotSupportedException error) { plan = plan.Serial(error.Message); }
        }
        if(plan.Reason!=null)estimate=null;
        if (plan.Reason != null)
            log($"[并发调度] 请求 {requested} 核，宏无法安全分片，自动降为 1 核，保留全部循环步。{plan.Reason}");
        return plan;
    }

    internal static ShardPlan Plan(VbaProject project, MacroTarget target, int count)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(count);
        var available = project.Modules.Where(m => m.IsStandard)
            .SelectMany(m => m.Procedures.Select(p => (Module: m, Sub: p, Key: ShardPlan.Key(m.Name, p.Name)))).ToArray();
        string root = ShardPlan.Key(target.Module, target.Procedure);
        var matches = available.Where(x => Names.Equals(x.Key, root) && x.Sub.IsRunnable).ToArray();
        if (matches.Length != 1) throw new InvalidOperationException($"未找到唯一的可运行宏 {root}。");
        var entry = matches[0];
        var selected = new HashSet<string>(Names) { root };
        var owners = new HashSet<string>(Names);
        var calls = new HashSet<string>(Names);
        var main = Body(entry.Module.Source, entry.Sub);
        string? issue = null;
        foreach (var (name, module, proc) in VbaProjectInspector.DirectCalculations(project, entry.Sub))
        {
            string key = ShardPlan.Key(module.Name, proc.Name);
            if (Names.Equals(key, root)) { issue = "递归过程"; continue; }
            selected.Add(key);
            int depth = 0;
            bool ownLoop = false;
            foreach (var line in Body(module.Source, proc))
            {
                if (For.IsMatch(line.Code)) depth++;
                else if (Regex.IsMatch(line.Code, @"(?i)^Next\b", RegexOptions.NonBacktracking)) depth--;
                else if (depth > 0 && Calculate.IsMatch(line.Code)) ownLoop = true;
            }
            if (ownLoop) owners.Add(key);
            else calls.Add(name);
        }
        bool hasCalculate = selected.Count > 1 || entry.Sub.HasCalculate;
        if (entry.Sub.HasCalculate || main.Any(s => CallsCalculate(s.Code, calls))) owners.Add(root);
        var plan = new ShardPlan(count, selected, owners, calls, hasCalculate, null);
        if (count == 1) return plan;
        if (issue != null || owners.Count == 0) return plan.Serial(issue ?? $"第 {entry.Sub.StartLine} 行过程未找到含 Calculate 的循环");
        if (project.Modules.Any(m => Names.Equals(m.Name, ModuleName) ||
            Regex.IsMatch(m.Source, @"(?i)\bModTurboShard\b", RegexOptions.NonBacktracking))) return plan.Serial("分片模块名冲突");
        bool skipWorkbookSave = true;
        try
        {
            plan = plan with { StatusCallbacks = StatusCallbacks(project) };
            foreach (var proc in available.Where(p => selected.Contains(p.Key)))
            {
                var body = Body(proc.Module.Source, proc.Sub);
                var flow=ProcedureFlow.Analyze(proc.Module,proc.Sub,proc.Key==root?proc.Sub.ButtonHost:null);
                if(flow.Reason!=null)return plan.Serial(flow.Reason);
                if(flow.Host!=null)plan=plan with {Host=flow.Host};
                if (owners.Contains(proc.Key))
                {
                    var gates = FindGates(proc.Module.Source, proc.Sub, calls, plan.StatusCallbacks);
                    if(gates.Any(g=>g.Outputs.Count>0))
                    {
                        if(gates.Count!=1||owners.Count!=1||target.EnableEvents)
                            return plan.Serial($"第 {gates[0].After} 行多输出游标要求唯一计算循环并关闭事件");
                        plan=plan with {OutputCount=gates[0].Outputs.Count,OutputLine=gates[0].After,Buffered=true};
                    }
                    skipWorkbookSave &= gates.All(g => g.DeferredOutput);
                    if (gates.Any(g => g.Skip.Length != 0))
                        plan = plan with { Buffered = true };
                }
                else if (body.FirstOrDefault(s=>Accumulate.IsMatch(s.Code) ||
                    Regex.IsMatch(s.Code,@"(?i)^(Static|Do|While|ReDim)\b", RegexOptions.NonBacktracking)) is {} conflict)
                    return plan.Serial($"第 {conflict.First} 行被调用过程存在跨步状态或动态控制流");
            }
        }
        catch (NotSupportedException ex) { return plan.Serial(ex.Message); }
        catch (RegexMatchTimeoutException) { return plan.Serial("分片语法分析超时"); }
        if (available.Where(p => selected.Contains(p.Key)).Any(p => Body(p.Module.Source,p.Sub)
            .Any(s => Regex.IsMatch(s.Code, @"(?i)^ReDim\b|^(?:Dim|Private|Public)\s+(?!Sub\b|Function\b|Property\b).*\w+\s*\(", RegexOptions.None, TimeSpan.FromSeconds(1)))))
            plan = plan with { Buffered = true };
        return plan with { SkipWorkbookSave = plan.Buffered && skipWorkbookSave };
    }

    private static bool CallsCalculate(string code, HashSet<string> calls) =>
        calls.Count != 0 && VbaProjectInspector.CallsIn(code).Any(calls.Contains);

    internal static List<Gate> FindGates(string source, VbaSub sub, HashSet<string> calls,
        IReadOnlySet<string> statusCallbacks)
    {
        var body = Body(source, sub);
        string[] lines = source.ReplaceLineEndings("\n").Split('\n');
        var arrays = new Dictionary<string, bool>(Names);
        var localArrays = new HashSet<string>(Names);
        var arraysFromModule = new HashSet<string>(Names);
        bool moduleHeader = true;
        bool defaultVariant = !Regex.IsMatch(source, @"(?im)^\s*Def(?:Bool|Byte|Int|Lng|LngLng|LngPtr|Cur|Sng|Dbl|Dec|Date|Str|Obj)\b", RegexOptions.NonBacktracking);
        foreach (var statement in VbaProjectInspector.Statements(source))
        {
            if (statement.First > sub.EndLine) break;
            if (Regex.IsMatch(statement.Code, @"(?i)^(?:(?:Public|Private|Static|Friend)\s+)*(?:Sub|Function|Property)\b", RegexOptions.NonBacktracking))
                moduleHeader = false;
            if ((!moduleHeader && statement.First < sub.StartLine) || !Declaration.IsMatch(statement.Code)) continue;
            foreach (Match declaration in ArrayDeclaration.Matches(statement.Code))
            {
                string name = declaration.Groups["name"].Value;
                bool variant = !declaration.Groups["suffix"].Value.Any() && (declaration.Groups["type"].Success
                    ? Names.Equals(declaration.Groups["type"].Value, "Variant")
                    : arrays.GetValueOrDefault(name, defaultVariant));
                arrays[name] = variant;
                if (!variant || moduleHeader) localArrays.Remove(name);
                else if (!arraysFromModule.Contains(name)) localArrays.Add(name);
                if (moduleHeader) arraysFromModule.Add(name);
                if (statement.Code.StartsWith("Static ", StringComparison.OrdinalIgnoreCase))
                {
                    arraysFromModule.Add(name);
                    localArrays.Remove(name);
                }
            }
        }
        // Buffered also covers scratch/input arrays for conservative crash recovery.
        // Suppress disk saves only for actual local outputs flushed after the loops.
        var finalArrays = new HashSet<string>(Names);
        for (int i = body.Count - 1; i >= 0; --i)
        {
            if (Regex.IsMatch(body[i].Code, @"(?i)^Next\b", RegexOptions.NonBacktracking)) break;
            var flush = SheetWrite.Match(body[i].Code);
            if (!flush.Success) continue;
            string rhs = flush.Groups["rhs"].Value;
            if (localArrays.Contains(rhs)) finalArrays.Add(rhs);
        }
        var stack = new Stack<Loop>();
        var result = new List<Gate>();
        foreach (var (s, i) in body.Select((s, i) => (s, i)))
        {
            if (s.Code.StartsWith('#') || (!ProcedureFlow.IsView(s.Code) && Regex.IsMatch(s.Code, @"(?i)\b(GoTo|GoSub|Resume|Return)\b", RegexOptions.NonBacktracking)))
                throw new NotSupportedException($"第 {s.First} 行过程含条件编译或跳转");
            if (For.IsMatch(s.Code))
            {
                stack.Push(new Loop(i));
            }
            else if (Regex.IsMatch(s.Code, @"(?i)^Next\b", RegexOptions.NonBacktracking))
            {
                if (!stack.TryPop(out var loop) || s.Code.Contains(','))
                    throw new NotSupportedException($"第 {s.First} 行无法唯一配对 For 和 Next");
                // 仅收集结果的内层 For 应随同计算步执行。两个层级都重算时不可重复计步。
                if ((loop.Computes || loop.HasComputingChild) && stack.TryPeek(out var parent))
                    parent.HasComputingChild = true;
                if (!loop.Computes) continue;
                if (loop.HasComputingChild || body[loop.Open].Last >= body[loop.Open + 1].First || body[i - 1].Last >= s.First)
                    throw new NotSupportedException($"第 {s.First} 行计算块不是可独立包裹的多行最内层循环");
                int start = loop.Open + 1, end = i;
                // 数组/行索引每一份副本都必须递增，否则有效行会紧缩错位。
                bool Cursor(int k)
                {
                    var match = Increment.Match(body[k].Code);
                    if (!match.Success) match = CursorAdvance.Match(body[k].Code);
                    if (!match.Success) return false;
                    string key = Regex.Escape(match.Groups["var"].Value);
                    return body.Skip(loop.Open + 1).Take(i - loop.Open - 1)
                        .Any(item => Regex.IsMatch(item.Code, $@"(?i)\(\s*{key}\s*[,)]", RegexOptions.NonBacktracking)) ||
                        body.Skip(i + 1).Any(item => Regex.IsMatch(item.Code, $@"(?i)\.Resize\s*\(\s*{key}\b", RegexOptions.NonBacktracking));
                }
                while (start < end && Cursor(start)) start++;
                // Leave the increments unconditional, then reuse the current ownership
                // decision for the progress UI. Never call OwnsStep twice.
                while (end > start)
                {
                    string line = body[end - 1].Code;
                    if (!StatusAssignment.IsMatch(line) &&
                        !statusCallbacks.Contains(StatusCall.Match(line).Groups["name"].Value)) break;
                    end--;
                }
                int progressStart = end;
                var sites=OutputSites(body,stack.Count==0?loop.Open:stack.Last().Open,start,end,lines);
                if(sites.Count<2)sites.Clear();
                while (end > start && !sites.Any(x=>x.Line==body[end-1].First) && (Cursor(end - 1) ||
                    (progressStart < i && Increment.Match(body[end - 1].Code) is { Success: true } inc &&
                     body.Skip(progressStart).Take(i - progressStart).Any(line =>
                         Regex.IsMatch(line.Code, $@"(?i)\b{Regex.Escape(inc.Groups["var"].Value)}\b", RegexOptions.NonBacktracking))))) end--;
                if (progressStart < i && body[progressStart - 1].Last >= body[progressStart].First)
                    throw new NotSupportedException($"第 {s.First} 行刷新语句与计数器无法独立包裹");
                var clear = new HashSet<string>(Names);
                if (start >= end || body[start - 1].Last >= body[start].First || body[end - 1].Last >= body[end].First)
                    throw new NotSupportedException($"第 {s.First} 行行索引与计算语句无法分离");
                var eligibility = new RowEligibility(body, loop.Open, i, start, end, stack.Count == 0 ? loop.Open : stack.Last().Open, localArrays);
                var localIndices = body.Skip(start).Take(end - start).Select(line => Assigned.Match(line.Code))
                    .Where(m => m.Success).Select(m => m.Groups["name"].Value).ToHashSet(Names);
                bool calculated = false, directOutput = false, deferredOutput = false;
                for (int k = start; k < end; k++)
                {
                    var item = body[k];
                    if (finalArrays.Count != 0)
                    {
                        // Fixed input writes before the calculation do not flush results.
                        calculated |= Calculate.IsMatch(item.Code) || CallsCalculate(item.Code, calls);
                        if (calculated && SheetWrite.IsMatch(item.Code)) directOutput = true;
                    }
                    eligibility.Enter(item.Code);
                    var write = ArrayWrite.Match(item.Code);
                    if (write.Success && arrays.TryGetValue(write.Groups["name"].Value, out bool variant))
                    {
                        if (!variant) throw new NotSupportedException($"第 {item.First} 行强类型输出数组的默认值无法区分空槽");
                        deferredOutput |= finalArrays.Contains(write.Groups["name"].Value);
                        if (!eligibility.UniqueRow(write))
                        {
                            // A later iteration may overwrite the same slot. Discard this worker's
                            // earlier value on a skipped pass so only the last writer survives.
                            string slot = write.Groups["slot"].Value;
                            if (write.Groups["indices"].Value.Split(',').Select(x => x.Trim())
                                .Any(x => !Regex.IsMatch(x, @"^\w+$", RegexOptions.NonBacktracking) || localIndices.Contains(x)))
                                throw new NotSupportedException($"第 {item.First} 行数组下标依赖分片内赋值或复杂表达式");
                            clear.Add(slot + " = Empty");
                        }
                    }
                    if(Accumulate.Match(item.Code) is {Success:true} acc&&!sites.Any(x=>x.Line==item.First))
                        throw new NotSupportedException($"第 {item.First} 行存在跨步累加变量 {acc.Groups["var"].Value}");
                    if ((!ProcedureFlow.IsView(item.Code) && Hazard.IsMatch(item.Code)) ||
                        Regex.IsMatch(lines[item.First - 1], @"^\s*(?:\d+\s+|\w+\s*:(?!=))", RegexOptions.None, TimeSpan.FromSeconds(1)))
                        throw new NotSupportedException($"第 {item.First} 行含跳转、声明或跨步状态");
                }
                result.Add(new Gate(body[start - 1].Last, body[end].First,
                    clear.Count == 0 ? "" : "Else\r\n" + string.Join("\r\n", clear) + "\r\n",
                    progressStart < i ? body[progressStart].First : 0, s.First, deferredOutput && !directOutput){Outputs=sites});
            }
            else if (stack.TryPeek(out var current) && (Calculate.IsMatch(s.Code) || CallsCalculate(s.Code, calls)))
                current.Computes = true;
        }
        if (stack.Count != 0 || result.Count == 0)
            throw new NotSupportedException($"第 {sub.StartLine} 行过程未找到可安全分片的计算循环");
        return result;
    }

    // VBA 标识符必须以字母开头。模块私有计数器跨直接调用共享，每个副本只运行一次。
    internal static string Counter(ShardPlan plan, int index, ShardAttempt? attempt = null) => $$"""
        Option Explicit
        Option Private Module
        Private Const resumeAfterStep As Long = {{attempt?.Resume ?? 0}}
        Private turboStep As Long, executedInRun As Long, lastSavedStep As Long
        Private savedCount As Long, lastSave As Date, observer As Object

        Public PreviousOffset As Long
        Public Sub TrackOutput(ByVal lane As Long, ByVal dest As Object, ByVal nextOffset As Long)
            Dim values As Variant
            values = dest.Offset(PreviousOffset, 0).Value2
            observer.OutputBlock turboStep, lane, dest.Parent.Name, dest.Row, dest.Column, PreviousOffset, nextOffset, values
        End Sub

        Public Sub InitShard(ByVal host As Object)
            Set observer = host
            lastSavedStep = resumeAfterStep
            lastSave = Now
        End Sub

        Private Function IsPoisonStep(ByVal stepId As Long) As Boolean
            Select Case stepId
                Case {{attempt?.Blocked ?? "0"}}
                    IsPoisonStep = True
            End Select
        End Function

        Public Function StepNumber() As Long
            StepNumber = turboStep
        End Function

        Public Function FinishShard() As Variant
            FinishShard = Array(turboStep, executedInRun)
        End Function

        Public Function OwnsStep() As Boolean
            turboStep = turboStep + 1
            OwnsStep = CurrentStepOwned()
            If OwnsStep Then observer.Checkpoint lastSavedStep, turboStep, executedInRun, savedCount
        End Function

        Public Function CurrentStepOwned() As Boolean
            CurrentStepOwned = (((turboStep - 1) Mod {{plan.Workers}}) = {{index}}) And _
                               (turboStep > resumeAfterStep) And Not IsPoisonStep(turboStep)
        End Function

        {{(plan.SkipWorkbookSave ? ProgressOnly : SavePeriodically)}}
        """;

    private const string ProgressOnly = """
        Public Sub CompleteStep()
            executedInRun = executedInRun + 1
            observer.Checkpoint lastSavedStep, 0, executedInRun, savedCount
        End Sub
        """;

    private const string SavePeriodically = """
        Public Sub CompleteStep()
            Dim events As Boolean, beforeSave As Boolean, note As String
            executedInRun = executedInRun + 1
            If Now >= DateAdd("s", 30, lastSave) Then
                ' A failure in Save is not evidence of a bad scenario.
                observer.Checkpoint lastSavedStep, 0, executedInRun, savedCount
                events = Application.EnableEvents
                beforeSave = Application.CalculateBeforeSave
                On Error GoTo SaveFailed
                Application.EnableEvents = False
                Application.CalculateBeforeSave = False
                ThisWorkbook.Save
                lastSavedStep = turboStep
                savedCount = executedInRun
        Restore:
                lastSave = Now
                On Error GoTo 0
                Application.CalculateBeforeSave = beforeSave
                Application.EnableEvents = events
                If Len(note) > 0 Then observer.TraceProbe "Checkpoint save failed: " & note
            End If
            observer.Checkpoint lastSavedStep, 0, executedInRun, savedCount
            Exit Sub
        SaveFailed:
            note = Err.Description
            Resume Restore
        End Sub
        """;
}
