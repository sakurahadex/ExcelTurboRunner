using System.Text.RegularExpressions;
using ExcelTurboRunner.Core.Parser;
using System.Collections.Concurrent;
using System.IO;

namespace ExcelTurboRunner.Core.Engine;

internal static partial class BlindShardExecutor
{
    internal sealed record OutputSite(int Line,string Cursor,string Destination);
    private const string Owner=@"(?:(?:Work)?Sheets\s*\(\s*(?:~+|\w+)\s*\)\s*\.\s*)?Range\s*\(\s*(?:~+|\w+)\s*\)";
    private static readonly Regex OffsetWrite=Pattern(@"^(?<dest>"+Owner+@")\s*\.Offset\s*\(\s*(?<index>\w+)\s*,\s*0\s*\)\s*\.Value2?\s*=\s*"+Owner+@"\s*\.Value2?$");
    private static readonly Regex Advance=Pattern(@"^(?<index>\w+)\s*=\s*(?<prior>\w+)\s*\+\s*(?:[1-9]\d*|"+Owner+@"(?:\.Value2?)?)$");

    // A data-dependent height cannot be advanced on skipped steps. Keep each
    // worker's local writes compact and replay the actual increments in step order.
    private static List<OutputSite> OutputSites(List<Statement> body,int outer,int start,int end,string[] lines)
    {
        var sites=new List<OutputSite>();
        int depth=0;
        for(int i=start;i+1<end;i++)
        {
            var s=body[i];
            if(Regex.IsMatch(s.Code,@"(?i)^(?:If\b.*\bThen|For\b.*|Select\s+Case\b.*)$",RegexOptions.NonBacktracking))depth++;
            if(Regex.IsMatch(s.Code,@"(?i)^(?:End\s+(?:If|Select)|Next)\b",RegexOptions.NonBacktracking))depth--;
            var output=OffsetWrite.Match(s.Code);
            if(depth!=0||!output.Success)continue;
            var update=body[i+1];
            var m=Advance.Match(update.Code);
            string cursor=output.Groups["index"].Value;
            if(!m.Success||!Names.Equals(cursor,m.Groups["index"].Value)||!Names.Equals(cursor,m.Groups["prior"].Value))continue;
            if(s.First!=s.Last||update.First!=update.Last||s.Last>=update.First||
               i+2<body.Count&&body[i+2].First==update.Last)continue;
            string id=Regex.Escape(cursor);
            var use=Pattern(@"\b"+id+@"\b");
            var init=Pattern("^"+id+@"\s*=\s*\d+$");
            if(body.Take(outer).Count(l=>init.IsMatch(l.Code))!=1 ||
               body.Where((_,k)=>k!=i&&k!=i+1).Any(l=>use.IsMatch(l.Code)&&!init.IsMatch(l.Code)&&!Declaration.IsMatch(l.Code)))continue;
            var dest=output.Groups["dest"];
            string original=lines[s.First-1].TrimStart();
            if(original.Length<dest.Index+dest.Length)continue;
            sites.Add(new(update.First,cursor,original.Substring(dest.Index,dest.Length)));
        }
        return sites;
    }
}

internal sealed class OffsetOutputs
{
    private sealed record Block(string Sheet,int Row,int Col,int From,int To,object? Values);
    private readonly ConcurrentDictionary<(int Step,int Slot),Block> _writes=new();
    internal void Capture(int step,int slot,string sheet,int row,int col,int from,int to,object? values)
    {
        if(step<=0||slot<1||row<=0||col<=0||from<0||to<=from)throw new InvalidDataException($"第 {step} 步输出游标未正向推进");
        _writes[(step,slot)]=new(sheet,row,col,from,to,values);
    }

    internal void Accept(OffsetOutputs completed)
    {
        foreach(var pair in completed._writes)_writes[pair.Key]=pair.Value;
    }

    internal void Replay(WorkbookDelta result,int slots,int steps,int workers,CancellationToken token,Action<string> log)
    {
        if(slots==0)return;
        var outputs=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var regions=new List<(string Sheet,int Row,int Col,int EndRow,int EndCol)>();
        for(int id=1;id<=slots;id++)
        {
            int offset=0;
            var local=new int[workers];
            Block? first=null;
            for(int step=1;step<=steps;step++)
            {
                token.ThrowIfCancellationRequested();
                if(!_writes.TryRemove((step,id),out var b))
                    throw new InvalidDataException($"输出块 {id} 缺少第 {step} 步的行距，无法安全推算其后坐标。");
                if(first==null)
                {
                    first=b;offset=b.From;Array.Fill(local,offset);
                    outputs.Add(b.Sheet);
                }
                int worker=(step-1)%workers;
                if(local[worker]!=b.From||first.Row!=b.Row||first.Col!=b.Col||!StringComparer.OrdinalIgnoreCase.Equals(first.Sheet,b.Sheet))
                    throw new InvalidDataException($"第 {step} 步结果区域或游标发生非预期改变");
                var matrix=b.Values as object[,];
                int h=matrix?.GetLength(0)??1,w=matrix?.GetLength(1)??1;
                if(step>1 && ((first.Values as object[,])?.GetLength(0)!=matrix?.GetLength(0) ||
                    (first.Values as object[,])?.GetLength(1)!=matrix?.GetLength(1)))
                    throw new InvalidDataException($"第 {step} 步输出矩形尺寸发生变化");
                int stride=b.To-b.From;
                if((step<steps && stride>h) || b.Row+offset+h-1L>1048576 || b.Col+w-1>16384)
                    throw new InvalidDataException($"第 {step} 步结果不连续或超出工作表范围");
                if(step==steps)
                {
                    int lastRow=checked(b.Row+offset+h-1),lastColumn=b.Col+w-1;
                    int top=first.Row+first.From;
                    if(regions.Any(r=>StringComparer.OrdinalIgnoreCase.Equals(b.Sheet,r.Sheet) &&
                       top<=r.EndRow && r.Row<=lastRow && b.Col<=r.EndCol && r.Col<=lastColumn))
                        throw new InvalidDataException($"输出区域 {id} 与其他区域重叠，不能独立归并。");
                    regions.Add((b.Sheet,top,b.Col,lastRow,lastColumn));
                }
                if(!result.TryGetValue(b.Sheet,out var values))result[b.Sheet]=values=[];
                // The following serial write overwrites the tail of this rectangle.
                int rows=step==steps?h:stride;
                for(int y=0;y<rows;y++)
                for(int x=0;x<w;x++)
                {
                    object? v=matrix==null?b.Values:matrix[y+matrix.GetLowerBound(0),x+matrix.GetLowerBound(1)];
                    values[new(b.Row+offset+y,b.Col+x)]=v is DBNull or "" ? null : v;
                }
                offset=checked(offset+stride);
                local[worker]=b.To;
            }
        }
        log($"[变距输出] 按全局顺序归并 {steps} 步 × {slots} 个区域 · {string.Join("、",outputs)}");
    }
}
