using System.Text.RegularExpressions;

namespace ExcelTurboRunner.Core.Engine;

internal static partial class BlindShardExecutor
{
    private static readonly Regex CursorAdvance = Pattern(@"^(?:Let\s+)?(?<var>\w+)\s*=\s*\k<var>\s*\+\s*[1-9]\d*&?$", extended: true);
    private static readonly Regex ForIndex = Pattern(@"^For\s+(?<var>\w+)[%&^!]?\s*=");
    private static readonly Regex ColumnToken = Pattern(@"\G\s*(?<part>\d+&?|[\p{L}_]\w*|[()+*/-])", extended: true);

    // A fresh row belongs to exactly one iteration of the entire procedure.
    // Never evaluate its inner loop variable in the skipped branch.
    private sealed class RowEligibility
    {
        private readonly List<Statement> body;
        private readonly int open, next, start, end, outer, outerEnd;
        private readonly HashSet<string> locals;
        private readonly Stack<string> inner = new();
        private readonly HashSet<string> proven = new(Names);
        private readonly HashSet<string> invariant = new(Names);
        private readonly HashSet<string> checkedArrays = new(Names);

        internal RowEligibility(List<Statement> body, int open, int next, int start, int end, int outer, HashSet<string> locals)
        {
            this.body = body;
            this.open = open;
            this.next = next;
            this.start = start;
            this.end = end;
            this.outer = outer;
            this.locals = locals;
            int depth = 1;
            outerEnd = outer;
            while (depth != 0 && ++outerEnd < body.Count)
            {
                if (For.IsMatch(body[outerEnd].Code)) depth++;
                if (Regex.IsMatch(body[outerEnd].Code, @"(?i)^Next\b", RegexOptions.NonBacktracking)) depth--;
            }
        }

        internal void Enter(string code)
        {
            foreach (string index in inner)
                if (index.Length != 0 && Writes(code, index))
                    throw new NotSupportedException($"嵌套循环变量 {index} 在循环体内被修改");
            if (For.IsMatch(code)) inner.Push(ForIndex.Match(code).Groups["var"].Value);
            else if (Regex.IsMatch(code, @"(?i)^Next\b", RegexOptions.NonBacktracking) && inner.Count != 0) inner.Pop();
        }

        private static bool Writes(string code, string id) => Regex.IsMatch(code,
            $@"(?i)(?:^|\bThen\s+|\bElse\s+)(?:(?:Let|Set|For(?:\s+Each)?)\s+)?{Regex.Escape(id)}[%&^!]?\s*(?:=|\bIn\b)", RegexOptions.NonBacktracking);

        private static bool MayPassByRef(string code, string id)
        {
            var rhs = ArrayWrite.Replace(code, "");
            if (!Regex.IsMatch(rhs, $@"(?i)\b{Regex.Escape(id)}\b", RegexOptions.NonBacktracking)) return false;
            return Regex.IsMatch(rhs, $@"(?i)(?:[(,]\s*|\b(?:Call\s+)?[\w.]+\s+){Regex.Escape(id)}\s*(?=[,)]|$)", RegexOptions.None, TimeSpan.FromSeconds(1))
                && !Regex.IsMatch(rhs, @"(?i)^(?:Next|Dim|ReDim|Const)\b", RegexOptions.NonBacktracking);
        }

        private bool IsIntegerLocal(string name)
        {
            var declaration = Pattern($@"(?:^Dim\s+|,\s*){Regex.Escape(name)}(?:\s+As\s+(?:Long|Integer|Byte|LongLong)|[%&^])\s*(?:,|$)");
            return body.Take(outer).Any(l => Regex.IsMatch(l.Code, @"(?i)^Dim\s", RegexOptions.NonBacktracking) && declaration.IsMatch(l.Code));
        }

        private bool MonotonicRowCursor(string row)
        {
            // Initializer must dominate the outermost repeated group. A reset
            // for each group would allow two workers to claim the same row.
            if (!IsIntegerLocal(row)) return false;
            var init = Pattern($@"^(?:Let\s+)?{Regex.Escape(row)}\s*=\s*[+-]?\d+&?$");
            int initialized = -1, advanced = -1, blocks = 0;
            for (int i = 0; i < outerEnd; i++)
            {
                string code = body[i].Code;
                if (i < outer)
                {
                    if (Regex.IsMatch(code, @"(?i)^(?:End\s+(?:If|Select|With)|Next|Loop|Wend)\b", RegexOptions.NonBacktracking)) blocks--;
                    if (Regex.IsMatch(code, @"(?i)^(?:If\b.*\bThen$|Select\s+Case\b|With\b|For\b|Do\b|While\b)", RegexOptions.NonBacktracking)) blocks++;
                }
                if (Writes(code, row))
                {
                    if (i < outer && blocks == 0 && initialized < 0 && init.IsMatch(code)) initialized = i;
                    else if (i >= end && i < next && advanced < 0 && CursorAdvance.IsMatch(code)) advanced = i;
                    else return false;
                }
                else if (initialized >= 0 && MayPassByRef(code, row)) return false;
            }
            return initialized >= 0 && advanced >= 0 && body[advanced - 1].Last < body[advanced].First;
        }

        private bool IsInvariant(string name)
        {
            if (invariant.Contains(name)) return true;
            string id = Regex.Escape(name);
            if (!body.Take(open).Any(s => Regex.IsMatch(s.Code, $@"(?i)^(?:Const\s+{id}\b|(?:Let\s+)?{id}\s*=)", RegexOptions.NonBacktracking))) return false;
            for (int i = open; i < next; i++)
                if (Writes(body[i].Code, name) || MayPassByRef(body[i].Code, name)) return false;
            invariant.Add(name);
            return true;
        }

        private bool SafeColumn(string expression)
        {
            bool operand = true;
            int depth = 0, pos = 0;
            while (pos < expression.Length)
            {
                var match = ColumnToken.Match(expression, pos);
                if (!match.Success) return false;
                pos += match.Length;
                string part = match.Groups["part"].Value;
                if (operand)
                {
                    if (part == "(") { depth++; continue; }
                    if (part is "+" or "-") continue;
                    if (!char.IsAsciiDigit(part[0]) && !inner.Contains(part, Names) && !IsInvariant(part)) return false;
                    operand = false;
                }
                else if (part == ")") { if (--depth < 0) return false; }
                else if (part is "+" or "-" or "*" or "/") operand = true;
                else return false;
            }
            return !operand && depth == 0;
        }

        internal bool UniqueRow(Match write)
        {
            string array = write.Groups["name"].Value;
            var indices = write.Groups["indices"].Value.Split(',', StringSplitOptions.TrimEntries);
            if (indices.Length != 2 || !Regex.IsMatch(indices[0], @"^\w+$", RegexOptions.NonBacktracking)) return false;
            string row = indices[0];
            if (!proven.Contains(row))
            {
                var loop = ForIndex.Match(body[open].Code);
                bool induction = loop.Success && Names.Equals(loop.Groups["var"].Value, row);
                if (induction)
                {
                    if (outer != open) return false; // outer pass may reuse the same slots
                    for (int i = open + 1; i < next; i++)
                        if (Writes(body[i].Code, row) || MayPassByRef(body[i].Code, row))
                            throw new NotSupportedException("计算循环变量在循环内被修改或传址");
                }
                else
                {
                    if (!body.Skip(open + 1).Take(next - open - 1).Any(l => Writes(l.Code, row)))
                    {
                        if (body.Skip(start).Take(end - start).Any(l => MayPassByRef(l.Code, row)))
                            throw new NotSupportedException($"数组行号 {row} 可能通过引用修改");
                        return false;
                    }
                    if (!MonotonicRowCursor(row))
                        throw new NotSupportedException($"数组行号 {row} 不是独立、无条件递增的整型游标");
                }
                proven.Add(row);
            }
            if (!locals.Contains(array)) throw new NotSupportedException("行分片仅允许局部 Variant 数组");
            if (checkedArrays.Add(array))
            {
                var use = Pattern($@"\b{Regex.Escape(array)}\b");
                for (int i = outer; i < outerEnd; i++)
                {
                    var code = body[i].Code;
                    if (!use.IsMatch(code)) continue;
                    var lhs = ArrayWrite.Match(code);
                    if (!lhs.Success || !Names.Equals(lhs.Groups["name"].Value, array)
                        || !Names.Equals(lhs.Groups["indices"].Value.Split(',')[0].Trim(), row)
                        || use.IsMatch(code[lhs.Length..]))
                        throw new NotSupportedException($"数组 {array} 存在非当前行写入或跨步读取");
                }
            }
            if (!SafeColumn(indices[1])) throw new NotSupportedException($"数组 {array} 列下标不在局部循环或不变量范围内");
            return true;
        }
    }
}
