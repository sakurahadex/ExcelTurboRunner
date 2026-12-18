using System.Text.RegularExpressions;
using ExcelTurboRunner.Core.Parser;
using static ExcelTurboRunner.Core.Engine.MacroAccessTree;

namespace ExcelTurboRunner.Core.Engine;

// Resolve the analysis tree only. Original statements and their physical line
// numbers are retained for VBIDE edits. Bindings never escape a branch or loop.
internal sealed class ProcedureFlow
{
    private static readonly StringComparer Names=StringComparer.OrdinalIgnoreCase;
    private static Regex R(string pattern)=>new(pattern,RegexOptions.IgnoreCase|RegexOptions.CultureInvariant|RegexOptions.NonBacktracking,TimeSpan.FromSeconds(1));
    private static readonly Regex Definition=R(@"^(?:Let\s+|Const\s+)?(?<id>\w+)(?:\s+As\s+String)?\s*=\s*(?<value>~+|(?:Application\.)?ActiveSheet\s*\.\s*Name)$");
    private static readonly Regex Write=R(@"^(?:(?:Let|Const|Set|For|Static)\s+)?(?<id>\w+)(?:\s+As\s+\w+)?\s*=");
    private static readonly Regex Argument=R(@"\b(?<kind>(?:Work)?Sheets|Range|Names)\s*(?:\.\s*Item\s*)?\(\s*(?<id>[\p{L}_]\w*)\s*\)");
    private static readonly Regex Page=R(@"\b(?:Work)?Sheets\s*(?:\.\s*Item\s*)?\(");
    private static readonly Regex StaticPage=R(@"\b(?:Work)?Sheets\s*(?:\.\s*Item\s*)?\(\s*~+\s*\)");
    private static readonly Regex View=R(@"^(?:(?:ThisWorkbook|ActiveWorkbook|Application)\s*\.\s*)?(?:Work)?Sheets\s*(?:\.\s*Item\s*)?\(\s*(?<id>~+|\w+)\s*\)\s*\.\s*(?:Select|Activate)\s*(?:\(\))?$");
    private static readonly Regex GoView=R(@"^Application\s*\.\s*Goto\s+(?:Reference\s*:=\s*)?(?:(?:(?:Work)?Sheets\s*\(\s*(?:~+|\w+)\s*\)\s*\.\s*)?Range\s*\(\s*(?:~+|\w+)\s*\)|~+|(?<alias>\w+))(?:\s*,\s*(?:Scroll\s*:=\s*)?(?:True|False))?$");
    private static readonly Regex Id=R(@"\b[\p{L}_]\w*\b");
    private static readonly Regex Active=R(@"\bActiveSheet\b");
    private static readonly Regex Direct=R(@"^(?:ThisWorkbook\s*\.\s*)?(?:Work)?Sheets\s*\(\s*~+\s*\)\s*\.\s*EnableCalculation\s*=\s*(?:True|False)$");
    private static readonly Regex FormatCopy=R(@"^Range\s*\(~+\)\s*\.\s*Offset\(\s*\d+\s*,\s*\d+\s*\)\s*\.Copy$");
    private static readonly Regex FormatPaste=R(@"^Range\s*\(~+\)\s*\.Offset\(\s*\d+\s*,\s*\d+\s*\)\.Resize\(\s*\w+\s*,\s*\w+\s*\)\.PasteSpecial\s+Paste\s*:=\s*xlPasteFormats(?:\s*,\s*(?:Operation|SkipBlanks|Transpose)\s*:=\s*(?:xlNone|False))*$");
    internal string? Host {get;private set;}
    internal string? Reason {get;private set;}
    internal List<Node> Body {get;private set;}=[];
    internal static bool Switch(string code)=>Direct.IsMatch(code);
    internal static bool IsView(string code)=>View.IsMatch(code)||GoView.IsMatch(code);
    internal static string? Selected(Statement s)
    {
        var id=View.Match(s.Code).Groups["id"];
        return id.Success&&id.Value.StartsWith('~')?Literal(s,id):null;
    }
    private static string Literal(Statement s,Group g)=>s.Text.Substring(g.Index+1,g.Length-2).Replace("\"\"","\"");
    private static IEnumerable<Statement> Flatten(IEnumerable<Node> nodes)
    {
        foreach(var node in nodes)
            if(node is Statement s)yield return s;
            else if(node is Branch b)
            {
                yield return b.Condition;
                foreach(var line in Flatten(b.WhenTrue.Concat(b.WhenFalse)))yield return line;
            }
            else if(node is Loop l)
            {
                yield return l.Start;
                foreach(var line in Flatten(l.Body))yield return line;
                yield return l.End;
            }
    }

    internal static ProcedureFlow Analyze(VbaModule module,VbaSub sub,string? host)
    {
        var analysis=new ProcedureFlow();
        var root=Parse(module,sub);
        var all=Flatten(root).ToArray();
        var viewVariables=new HashSet<string>(Names);
        var writes=all.Select(s=>Write.Match(s.Code)).Where(m=>m.Success)
            .GroupBy(m=>m.Groups["id"].Value,Names).ToDictionary(g=>g.Key,g=>g.Count(),Names);
        var unsafeNames=new HashSet<string>(Names);
        // Unknown calls can change ByRef arguments. Never substitute through them.
        foreach(var s in all)
        {
            if(IsView(s.Code)||Definition.IsMatch(s.Code))continue;
            string rest=Argument.Replace(s.Code," ");
            if(rest.Contains('(')||rest.StartsWith("Call ",StringComparison.OrdinalIgnoreCase)||
               (!rest.Contains('=')&&rest.Contains(' ')&&!rest.StartsWith("Dim ",StringComparison.OrdinalIgnoreCase)))
                foreach(Match id in Id.Matches(rest))unsafeNames.Add(id.Value);
        }
        void Reject(Statement s,string reason)=>analysis.Reason??=$"第 {s.Line} 行 {reason}";
        Statement Resolve(Statement s,Dictionary<string,string> values,bool repeated)
        {
            var def=Definition.Match(s.Code);
            if(def.Success)
            {
                string key=def.Groups["id"].Value;
                var value=def.Groups["value"];
                bool unique=!repeated&&writes.GetValueOrDefault(key)==1&&!unsafeNames.Contains(key);
                if(value.Value.StartsWith('~'))
                {
                    if(unique)values[key]=Literal(s,value);
                    return s;
                }
                var uses=all.Where(l=>l!=s && Id.Matches(l.Code).Any(i=>Names.Equals(i.Value,key)) &&
                    !l.Code.StartsWith("Dim ",StringComparison.OrdinalIgnoreCase)).ToArray();
                if(uses.All(l=>IsView(l.Code)))
                {
                    viewVariables.Add(key);
                    return new("","",s.Line);
                }
                if(!unique||host==null || all.Any(l=>l.Line<s.Line && IsView(l.Code)))
                {
                    Reject(s,"ActiveSheet.Name 参与数据访问，无法唯一确定宿主表");
                    return s;
                }
                analysis.Host=host;
                values[key]=host;
                return new("","",s.Line);
            }
            string text=s.Text,code=s.Code;
            var viewTarget=GoView.Match(code).Groups["alias"];
            if(viewTarget.Success && !viewVariables.Contains(viewTarget.Value) && !values.ContainsKey(viewTarget.Value))
                Reject(s,"Application.Goto 的目标来源不明");
            foreach(Match m in Argument.Matches(code).Reverse())
            {
                var id=m.Groups["id"];
                if(!values.TryGetValue(id.Value,out string? name))
                {
                    if(!IsView(code)&&!m.Groups["kind"].Value.EndsWith("Sheets",StringComparison.OrdinalIgnoreCase))
                        Reject(s,$"区域参数 {id.Value} 未确定为过程内常量");
                    continue;
                }
                string quote="\""+name.Replace("\"","\"\"")+"\"";
                text=text.Remove(id.Index,id.Length).Insert(id.Index,quote);
                code=code.Remove(id.Index,id.Length).Insert(id.Index,new string('~',quote.Length));
            }
            if(!IsView(code))
            {
                if(Page.IsMatch(StaticPage.Replace(code," ")))Reject(s,"工作表名为动态表达式，无法证明分片独立");
                if(Active.IsMatch(code))Reject(s,"ActiveSheet 参与动态数据访问");
            }
            return new(text,code,s.Line);
        }

        List<Node> Bind(List<Node> body,Dictionary<string,string> values,bool repeated)
        {
            var output=new List<Node>();
            foreach(var n in body)
                output.Add(n switch
                {
                    Statement s=>Resolve(s,values,repeated),
                    Loop l=>new Loop(Resolve(l.Start,values,true),Bind(l.Body,new(values,Names),true),l.End),
                    Branch b=>new Branch(Resolve(b.Condition,values,repeated),Bind(b.WhenTrue,new(values,Names),repeated),
                        Bind(b.WhenFalse,new(values,Names),repeated)),
                    _=>throw new NotSupportedException()
                });
            for(int i=1;i<output.Count;i++)
                if(output[i-1] is Statement copy && output[i] is Statement paste &&
                   FormatCopy.IsMatch(copy.Code)&&FormatPaste.IsMatch(paste.Code))
                    output[i-1]=copy.Slice(0,copy.Code.LastIndexOf('.'));
            return output;
        }
        analysis.Body=Bind(root,new(Names),false);
        return analysis;
    }
}
