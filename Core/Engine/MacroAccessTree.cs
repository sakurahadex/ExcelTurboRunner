using System.Text.RegularExpressions;
using ExcelTurboRunner.Core.Parser;

namespace ExcelTurboRunner.Core.Engine;

// Structural subset for data flow. The shared lexer joins continuations, splits
// statements and masks literals/comments before any block keywords are parsed.
internal static class MacroAccessTree
{
    internal abstract record Node;
    internal sealed record Statement(string Text, string Code,int Line=0) : Node
    {
        public Statement Slice(int from, int? until = null)
        {
            int end = until ?? Code.Length;
            return new(Text[from..end].Trim(), Code[from..end].Trim(),Line);
        }
    }
    internal sealed record Loop(Statement Start, List<Node> Body, Statement End) : Node;
    internal sealed record Branch(Statement Condition, List<Node> WhenTrue, List<Node> WhenFalse) : Node;

    private static readonly Regex Header = new(@"^(?:Public\s+|Private\s+|Static\s+|Friend\s+)*Sub\b|^End\s+Sub\b",
        RegexOptions.NonBacktracking | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex Keyword = new(@"^(?:For|Next|Do|Loop|While|Wend|If|ElseIf|Else|End\s+If)\b",
        RegexOptions.NonBacktracking | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex BranchTokens = new(@"\b(?:Then|Else)\b",
        RegexOptions.NonBacktracking | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    internal static List<Node> Parse(VbaModule module, VbaSub sub)
    {
        var source = new List<Statement>();
        foreach (var line in VbaProjectInspector.Statements(module.Source))
        {
            if (line.First < sub.StartLine || line.Last > sub.EndLine || Header.IsMatch(line.Code)) continue;
            if (Keyword.Match(line.Code).Value.Equals("Next",StringComparison.OrdinalIgnoreCase))
                for (int i = 0; i < line.Code.Count(c => c == ','); i++) source.Add(new("Next","Next",line.First));
            source.Add(new(line.Text,line.Code,line.First));
        }
        int pos = 0;
        string Current() => pos == source.Count ? "" : Keyword.Match(source[pos].Code).Value.ToUpperInvariant();
        var nodes = Body(0);
        if (pos != source.Count) throw new NotSupportedException($"第 {source[pos].Line} 行 VBA 块结束位置不确定");
        return nodes;

        List<Node> Body(int depth)
        {
            if (depth > 100) throw new NotSupportedException("宏语句嵌套过深");
            var body = new List<Node>();
            while (pos < source.Count)
            {
                string keyword = Current();
                if (keyword is "ELSE" or "ELSEIF" or "NEXT" or "LOOP" or "WEND" || keyword.StartsWith("END",StringComparison.Ordinal)) break;
                var line = source[pos++];
                if (keyword == "IF") body.Add(Conditional(line,depth+1));
                else if (keyword is "FOR" or "WHILE" or "DO")
                {
                    var inner = Body(depth+1);
                    string end = keyword switch { "FOR" => "NEXT", "WHILE" => "WEND", _ => "LOOP" };
                    if (Current() != end) throw new NotSupportedException($"第 {line.Line} 行宏循环边界不确定");
                    body.Add(new Loop(line,inner,source[pos++]));
                }
                else body.Add(line);
            }
            return body;
        }

        Branch Conditional(Statement line, int depth)
        {
            var tokens = BranchTokens.Matches(line.Code);
            if (tokens.Count is < 1 or > 2 || !tokens[0].Value.Equals("Then",StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException($"第 {line.Line} 行VBA 分支边界不确定");
            var condition = line.Slice(0,tokens[0].Index);
            int after = tokens[0].Index + tokens[0].Length;
            if (after != line.Code.Length)
            {
                if (tokens.Count == 1) return new(condition,[line.Slice(after)],[]);
                if (!tokens[1].Value.Equals("Else",StringComparison.OrdinalIgnoreCase))
                    throw new NotSupportedException($"第 {line.Line} 行不支持嵌套的单行 If");
                return new(condition,[line.Slice(after,tokens[1].Index)],[line.Slice(tokens[1].Index+tokens[1].Length)]);
            }
            var whenTrue = Body(depth);
            if (Current() == "ELSEIF") return new(condition,whenTrue,[Conditional(source[pos++],depth+1)]);
            List<Node> whenFalse = [];
            if (Current() == "ELSE")
            {
                if (source[pos++].Code.Length != 4) throw new NotSupportedException($"第 {line.Line} 行分支语义不明确");
                whenFalse = Body(depth);
            }
            if (!Current().StartsWith("END",StringComparison.Ordinal)) throw new NotSupportedException($"第 {line.Line} 行宏分支未闭合");
            pos++;
            return new(condition,whenTrue,whenFalse);
        }
    }
}
