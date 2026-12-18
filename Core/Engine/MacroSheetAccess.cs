using System.Text.RegularExpressions;
using static ExcelTurboRunner.Core.Engine.MacroAccessTree;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

/// <summary>按宏实际引用收集表名。只有循环内重算前的固定单格赋值可作为临时输入。</summary>
internal sealed class MacroSheetAccess
{
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
    private static Regex R(string pattern) => new(pattern,
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.NonBacktracking,
        TimeSpan.FromSeconds(1));
    // Statements masks string literals without changing offsets. Never match text inside literals.
    private static readonly Regex Sheet = R(@"\b(?:Work)?Sheets\b(?:\s*\.\s*Item)?\s*(?:\(\s*(?<literal>~+)\s*\))?");
    private static readonly Regex Reference = R(@"\b(?<kind>Range|Cells|Names)\b\s*(?:\.\s*Item\s*)?\(\s*(?:(?<literal>~+)|(?<row>\d+)\s*,\s*(?<col>\d+|~+))\s*\)");
    private static readonly Regex AnyRange = R(@"\b(?:Range|Names|Cells|Rows|Columns)\b");
    // Keep identifiers out of the symbolic regex automaton (.NET 8 has a 1000 node budget).
    private static readonly HashSet<string> UnsafeIdentifiers = new(Names)
    {
        "Evaluate", "Run", "CallByName", "ExecuteExcel4Macro", "Workbooks", "ActiveSheet",
        "Selection", "Select", "Activate", "EnableCalculation", "ListObjects", "PivotTables",
        "OnTime", "CodeName", "Execute", "GoSub", "Resume"
    };
    private static readonly Regex UnsafeStatement = R(@"\bApplication\s*\.\s*Goto\b|\[|^\s*(?:With|Set|GoTo|On\s+Error)\b");
    private static readonly Regex UnsafeMember = R(@"\.\s*(?:(?:Formula\w*|Name|RefersTo\w*|Calculation|EnableEvents)\s*=|(?:Copy|Delete|Insert|Add|Move|Cut)\b)");
    private static readonly Regex Area = R(@"^(?:\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)$");
    private static readonly Regex Lhs = R(@"^(?:Let\s+)?(?:(?:ThisWorkbook|ActiveWorkbook|Application)\s*\.\s*)?$");
    private static readonly Regex Assign = R(@"^\s*(?:\.\s*RefersToRange\s*)?(?:\.\s*Value2?\s*)?=");
    private static readonly Regex Function = R(@"(?im)^\s*(?:(?:Public|Private|Static|Friend)\s+)*Function\s+(\w+)");
    private static readonly Regex Id = R(@"\b[\p{L}_]\w*\b");

    private static readonly Regex BlockWrite = R(@"^\s*\.\s*(?:Resize|Offset|ClearContents|Clear|Item)\b");
    private static readonly Regex FixedColumn = R(@"^Cells\s*(?:\.\s*Item\s*)?\([^(),]+,\s*(?<col>\d+|~+)\s*\)\s*(?:\.\s*Value2?\s*)?=");
    private static readonly Regex WorldName = R(@"(?<workbook>\b(?:ThisWorkbook|ActiveWorkbook))$");

    private static readonly Regex Chained=R(@"\bRange\s*\(\s*~+\s*\)\s*\.\s*$");
    private static readonly Regex FormView=R(@"^(?:\w+\.Show\s+(?:False|0)|Unload\s+\w+)$");
    internal bool ChangesCalculationLater { get; private set; }
    internal string? ButtonHost {get;private set;}
    internal HashSet<string> Accessed { get; } = new(Names);
    internal HashSet<string> Reads { get; } = new(Names);
    internal HashSet<string> Writes { get; } = new(Names);
    internal HashSet<string> BeforeCalculate { get; } = new(Names);
    internal HashSet<CellId> Transient { get; } = [];
    internal string? SkipReason { get; private set; }

    internal static MacroSheetAccess Analyze(VbaProject project, MacroTarget target, FormulaBook book, string active)
    {
        var result = new MacroSheetAccess();
        if (target.EnableEvents) { result.SkipReason = "宏启用了事件"; return result; }
        var procedures = project.Modules.SelectMany(m => m.Procedures.Select(p => (Module:m, Sub:p))).ToArray();
        var functions = project.Modules.SelectMany(m => Function.Matches(m.Source).Select(f => f.Groups[1].Value)).ToHashSet(Names);
        var status=BlindShardExecutor.StatusCallbacks(project);
        int lineNumber=0;
        var stack = new HashSet<VbaSub>();
        var cache = new Dictionary<VbaSub,List<Node>>();
        var protectedCells = new HashSet<CellId>();
        var ambiguousWrites = new HashSet<(string Sheet,int Column)>();
        bool sawLoop = false;
        int budget = 100_000;

        bool Inspect(VbaModule module, VbaSub proc, bool computed, bool inLoop, bool conditional)
        {
            if (stack.Count >= 32 || !stack.Add(proc)) throw new NotSupportedException("宏递归调用或调用层级过深");
            if (!cache.TryGetValue(proc,out var body))
            {
                var flow=ProcedureFlow.Analyze(module,proc,stack.Count==1?proc.ButtonHost:null);
                if(flow.Reason!=null)throw new NotSupportedException(flow.Reason);
                if(flow.Host!=null)result.ButtonHost=active=flow.Host;
                cache[proc]=body=flow.Body;
            }
            bool found = Visit(body,computed,inLoop,conditional);
            stack.Remove(proc);
            return found;
        }

        // Track writes within the block that owns them. A conditional Calculate
        // must appear in both branches to dominate the next statement.
        bool Visit(List<Node> body, bool computed, bool inLoop, bool conditional)
        {
            var pending = new HashSet<CellId>();
            bool hasCalculation = false;
            foreach (var node in body)
            {
                if (--budget < 0) throw new NotSupportedException("宏调用图超过安全展开上限");
                bool calculates = false;
                switch (node)
                {
                    case Loop loop:
                        sawLoop = true;
                        Scan(loop.Start);
                        bool inner = Visit(loop.Body,computed,true,conditional);
                        Scan(loop.End);
                        // An inner loop may be empty. Don't assume later reads
                        // have been refreshed, but retain its enclosing inputs.
                        if (inner && inLoop) Consume();
                        break;
                    case Branch branch:
                        Scan(branch.Condition);
                        string initial=active;
                        bool yes = Visit(branch.WhenTrue,computed,inLoop,true);
                        string afterTrue=active;
                        active=initial;
                        bool no = Visit(branch.WhenFalse,computed,inLoop,true);
                        if(!Names.Equals(active,afterTrue))active="";
                        calculates = yes && no;
                        break;
                    case Statement line:
                        if(line.Code.Length==0)break;
                        if(ProcedureFlow.IsView(line.Code))
                        {
                            active=ProcedureFlow.Selected(line)??"";
                            break;
                        }
                        if (ProcedureFlow.Switch(line.Code))
                        {
                            result.ChangesCalculationLater |= sawLoop || inLoop || computed || result.Accessed.Count != 0;
                            break;
                        }
                        if(FormView.IsMatch(line.Code)||BlindShardExecutor.IsStatusCall(line.Code,status))break;
                        Scan(line);
                        calculates = VbaProjectInspector.Calculation.IsMatch(line.Code);
                        foreach (var call in VbaProjectInspector.CallsIn(line.Code))
                        {
                            var matches = procedures.Where(p => Names.Equals(call,p.Sub.Name) ||
                                Names.Equals(call,p.Module.Name+"."+p.Sub.Name)).ToArray();
                            if (matches.Length > 1 || matches.Length == 0 && !calculates &&
                                line.Code.StartsWith("Call ",StringComparison.OrdinalIgnoreCase))
                                throw new NotSupportedException("宏过程调用无法唯一定位");
                            if (matches.Length == 1)
                                calculates |= Inspect(matches[0].Module,matches[0].Sub,computed,inLoop,conditional);
                        }
                        break;
                }
                if (!calculates) continue;
                Consume();
                computed = hasCalculation = true;
            }
            protectedCells.UnionWith(pending);
            return hasCalculation;

            void Consume()
            {
                result.Transient.UnionWith(pending);
                pending.Clear();
            }

            void Scan(Statement line)
            {
                lineNumber=line.Line;
                if (UnsafeStatement.IsMatch(line.Code) || UnsafeMember.IsMatch(line.Code))
                    throw new NotSupportedException("宏包含动态访问或可能改变依赖关系");
                foreach (Match id in Id.Matches(line.Code))
                {
                    if (UnsafeIdentifiers.Contains(id.Value))
                        throw new NotSupportedException("宏包含动态访问或可能改变依赖关系");
                    if (functions.Contains(id.Value)) throw new NotSupportedException("宏调用自定义函数");
                }
                foreach (var (page, cell, write, column) in References(line, book, active))
                {
                    result.Accessed.Add(page);
                    if (!write)
                    {
                        result.Reads.Add(page);
                        if (!computed) result.BeforeCalculate.Add(page);
                        continue;
                    }
                    result.Writes.Add(page);
                    if (cell == null)
                    {
                        if (sawLoop) ambiguousWrites.Add((page,column));
                    }
                    else if (inLoop && !conditional) pending.Add(cell.Value);
                    else if (sawLoop || conditional) protectedCells.Add(cell.Value);
                }
            }
        }

        try
        {
            var entry = procedures.Where(p => Names.Equals(p.Module.Name,target.Module) && Names.Equals(p.Sub.Name,target.Procedure)).ToArray();
            if (entry.Length != 1) throw new NotSupportedException("未找到唯一宏入口");
            Inspect(entry[0].Module,entry[0].Sub,false,false,false);
            result.Transient.ExceptWith(protectedCells);
            result.Transient.RemoveWhere(id => ambiguousWrites.Contains((id.Sheet,0)) ||
                ambiguousWrites.Contains((id.Sheet,id.Column)));
        }
        catch (NotSupportedException ex)
        {
            result.SkipReason = lineNumber==0||ex.Message.StartsWith('第')?ex.Message:$"第 {lineNumber} 行 {ex.Message}";
            result.Transient.Clear();
        }
        return result;
    }

    // Resolve qualified accesses by their position rather than by the latest
    // sheet literal. A statement can mix unrelated names, reads and writes.
    private static IEnumerable<(string Page,CellId? Cell,bool Write,int Column)> References(
        Statement line, FormulaBook book, string active)
    {
        string Literal(Group group) => line.Text.Substring(group.Index+1,group.Length-2).Replace("\"\"","\"");
        string code = line.Code;
        var literals = new Dictionary<int,(int Index,string Sheet)>();
        var used = new HashSet<int>();
        foreach (Match page in Sheet.Matches(code))
        {
            var g = page.Groups["literal"];
            if (!g.Success || !book.Sheets.TryGetValue(Literal(g),out string? name))
                throw new NotSupportedException("宏包含动态或未解析的工作表名");
            literals[page.Index+page.Length] = (page.Index,name);
        }
        foreach (Match token in AnyRange.Matches(code))
        {
            string prefix = code[..token.Index].TrimEnd();
            if(!Names.Equals(token.Value,"Range") && Chained.IsMatch(prefix))continue;
            string context = active;
            if (prefix.EndsWith('.'))
            {
                int at = prefix[..^1].TrimEnd().Length;
                if (Names.Equals(token.Value, "Names") && WorldName.IsMatch(prefix[..at]))
                {
                    prefix = WorldName.Replace(prefix[..at],"").TrimEnd();
                    context = "";
                }
                else if (literals.TryGetValue(at,out var owner))
                {
                    context = owner.Sheet;
                    prefix = prefix[..owner.Index].TrimEnd();
                    used.Add(at);
                }
                else throw new NotSupportedException("工作表对象来源不确定");
            }
            var reference = Reference.Match(code,token.Index);
            bool lhs = Lhs.IsMatch(prefix);
            if (!reference.Success || reference.Index != token.Index)
            {
                // A dynamic row/column can be scoped to its worksheet, but
                // must never become a fixed input even if its column is fixed.
                if (Names.Equals(token.Value,"Range") || Names.Equals(token.Value,"Names") || !book.Sheets.ContainsKey(context))
                    throw new NotSupportedException("区域地址为动态表达式");
                var col = FixedColumn.Match(code,token.Index,code.Length-token.Index).Groups["col"];
                int column = 0;
                if (col.Success)
                {
                    if (col.Value.StartsWith('~'))
                    {
                        string letters = Literal(col);
                        if (letters.Length is > 0 and <= 3 && letters.All(char.IsAsciiLetter))
                            column = FormulaReferenceParser.Coordinates(letters).Col;
                    }
                    else int.TryParse(col.Value,out column);
                }
                yield return (context,null,lhs,column is >= 1 and <= 16384 ? column : 0);
                continue;
            }
            string address;
            if (reference.Groups["row"].Success)
            {
                if (!Names.Equals(token.Value,"Cells")) throw new NotSupportedException("区域参数无法解析");
                var col = reference.Groups["col"];
                string letter = col.Value.StartsWith('~') ? Literal(col) :
                    int.TryParse(col.Value,out int index) && index is >0 and <=16384 ? FormulaReferenceParser.ColumnName(index) : "";
                address = letter + reference.Groups["row"].Value;
            }
            else address = Literal(reference.Groups["literal"]);
            if (!Resolve(book,context,address,out var sheet,out var cell))
                throw new NotSupportedException("存在无法定位的名称或引用");
            string suffix = code[(token.Index+reference.Length)..];
            bool assignment = lhs && Assign.IsMatch(suffix);
            yield return (sheet, assignment ? cell : null, assignment || lhs && BlockWrite.IsMatch(suffix),0);
        }
        foreach (var (at, owner) in literals)
            if (!used.Contains(at)) yield return (owner.Sheet,null,false,0);
    }

    private static bool Resolve(FormulaBook book,string context,string literal,out string sheet,out CellId? cell)
    {
        cell=null;
        sheet=context;
        string area=literal.Trim();
        for (int depth=0; depth<8; depth++)
        {
            int separator=area.LastIndexOf('!');
            if (separator>=0)
            {
                var name=area[..separator].Trim('\'').Replace("''","'");
                if (!book.Sheets.TryGetValue(name,out var canonical)) return false;
                sheet=canonical;
                area=area[(separator+1)..];
            }
            if (Area.IsMatch(area))
            {
                if (!book.Sheets.ContainsKey(sheet)) return false;
                var (row,col)=FormulaReferenceParser.Coordinates(area);
                if (!area.Contains(':') && row>0 && col>0 && (depth==0 || area.Count(c=>c=='$')==2))
                    cell=new(sheet,row,col);
                return true;
            }
            string key=area.ToUpperInvariant();
            if (!book.Names.TryGetValue((sheet,key),out var definition) &&
                !book.Names.TryGetValue(("",key),out definition)) return false;
            area=definition.Trim().TrimStart('=');
            if (!area.Contains('!') && Area.IsMatch(area)) return false;
        }
        return false;
    }

    internal int ExcludeInputs(WorkbookDelta merged)
    {
        int removed=0;
        foreach (var cell in Transient)
            if (merged.TryGetValue(cell.Sheet,out var delta) && delta.Remove(new(cell.Row,cell.Column)))
            {
                removed++;
                if (delta.Count==0) merged.Remove(cell.Sheet);
            }
        return removed;
    }
}


