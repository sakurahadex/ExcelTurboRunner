using System.Collections.Concurrent;
using System.IO;

namespace ExcelTurboRunner.Core.Columnar;

internal sealed partial class VectorizedExecutor(ColumnarResult scan,string path,CancellationToken token,Action<string> log) : IDisposable
{
    private readonly ColumnStore _store=scan.Store;
    private readonly TemplateCompiler _compiler=new();
    private readonly Expr[] _roots=new Expr[scan.Store.Blocks.Count];
    private readonly Dictionary<ColumnKey,List<int>> _blocks=[];
    private readonly ConcurrentDictionary<(int Sheet,string Text),Scalar> _addresses=new();
    private readonly ConcurrentDictionary<Region,byte> _trimmed=new();
    internal int TrimmedRanges=>_trimmed.Count;
    private readonly MicroFallbackEvaluator _cold=new(scan.Store,path,token,log);
    public void Dispose()
    {
        foreach(var list in _activate.Values)foreach(var item in list)item.Release();
        _scatter.Clear();
        LiveBuffers=0;
        _counters.Dispose();
        _cold.Dispose();
    }
    public int Processes=>_cold.Processes;
    private bool _serial;
    private int _depth;
    private long _completed;
    private sealed class Deferred : Exception;
    private readonly record struct Chunk(int Id,int First,int Last,int Direction);
    private readonly record struct Frame(int Sheet,int Col,int Row,int Id=-1);
    private struct Counters
    {
        public long Groups,Joins,Indirect,Missing,Offsets,GroupHits,JoinHits,Invalid;
    }
    private sealed class Ledger { public Counters Data; }
    private readonly ThreadLocal<Ledger> _counters=new(()=>new(),true);
    internal long Groups,Joins,Indirect,Missing,Offsets,GroupHits,JoinHits,Invalid;
    internal int Templates=>_compiler.Count;
    internal int IndexCount=>_groups.Count+_joins.Count;
    internal int FallbackBlocks=>_cold.Blocks;
    internal long FallbackCells=>_cold.Cells;
    internal int Chunks { get; private set; }

    internal void Run(int workers,Action<long> progress)
    {
        var graph=scan.Graph;
        for(int id=0;id<_roots.Length;id++)
        {
            token.ThrowIfCancellationRequested();
            var block=_store.Blocks[id];
            var key=new ColumnKey(block.SheetId,block.ColIndex);
            if(!_blocks.TryGetValue(key,out var list))_blocks.Add(key,list=[]);
            list.Add(id);
            _roots[id]=_compiler.Compile(block.Template);
            // Cached input must never masquerade as freshly evaluated output.
            _store.Columns[key].Tags.AsSpan(block.StartRow-1,block.Length).Fill((byte)CellTag.Pending);
        }
        var options=new ParallelOptions{MaxDegreeOfParallelism=Math.Max(1,workers),CancellationToken=token};
        var pending=new ConcurrentQueue<Chunk>();
        IntraRowCseOptimizer();
        for(int level=0;level<graph.Layers.Count;level++)
        {
            var layer=graph.Layers[level];
            if(_activate.TryGetValue(level,out var init))
                foreach(var shared in init){shared.Activate();LiveBuffers++;}
            var jobs=new List<Chunk>();
            // Build maps concurrently only after all inputs from prior levels have settled.
            Parallel.ForEach(layer.Where(id=>_store.Blocks[id].Length>=4096),options,id=>
            {
                var map=DictionaryExecutionOptimizer(id);
                if(map!=null)lock(_scatter){_scatter[id]=map;Compressed.Add(id);}
            });
            foreach(int id in layer)
            {
                token.ThrowIfCancellationRequested();
                var b=_store.Blocks[id];
                int dir=graph.RowDirections.GetValueOrDefault(id);
                int size=dir==0&&!_scatter.ContainsKey(id)?4096:b.Length;
                for(int row=b.StartRow;row<=b.EndRow;row+=size)
                {
                    int last=Math.Min(b.EndRow,row+size-1);
                    jobs.Add(dir==2?new(id,last,row,-1):new(id,row,last,1));
                }
            }
            Chunks+=jobs.Count;
            Parallel.ForEach(jobs,options,job=>
            {
                var local=_counters.Value!;
                _scatter.TryGetValue(job.Id,out var map);
                var block=_store.Blocks[job.Id];
                var column=_store.Columns[new(block.SheetId,block.ColIndex)];
                int saved=0;
                for(int r=job.First;;r+=job.Direction)
                {
                    if(map!=null && map[r-block.StartRow] is int prior && prior>0)
                    {
                        if((r&255)==0)token.ThrowIfCancellationRequested();
                        column.Numbers[r-1]=column.Numbers[prior-1];
                        column.StringOrErrorIds[r-1]=column.StringOrErrorIds[prior-1];
                        Volatile.Write(ref column.Tags[r-1],column.Tags[prior-1]);
                        saved++;
                        if(r==job.Last)break;
                        continue;
                    }
                    var checkpoint=local.Data;
                    try { Compute(job.Id,r); }
                    catch(Deferred){local.Data=checkpoint;pending.Enqueue(job with {First=r});break;}
                    if((r&255)==0)progress(Interlocked.Read(ref _completed));
                    if(r==job.Last)break;
                }
                if(saved>0)
                {
                    Interlocked.Add(ref DictionarySaved,saved);
                    Interlocked.Add(ref _completed,saved);
                    for(int j=0;j<block.Samples.Count;j++)
                    {
                        int row=block.Samples[j].Row;
                        if(map![row-block.StartRow]>0 && column.Tags[row-1]!=(byte)CellTag.Pending)_scatterMask[job.Id]|=1<<j;
                    }
                }
            });
            _scatter.Clear();
            if(graph.CseLastUse.TryGetValue(level,out var final))
                foreach(var shared in final){if(shared.Reused)CseHits++;shared.Release();LiveBuffers--;}
            progress(_completed);
        }
        // Dynamic dependencies or conditional SCCs can reference a later layer. Finish
        // only deferred tails after the barrier. No waiting on other chunks or stale reads.
        _serial=true;
        foreach(var job in pending)
        {
            for(int r=job.First;;r+=job.Direction)
            {
                Compute(job.Id,r);
                if((r&255)==0)progress(_completed);
                if(r==job.Last)break;
            }
        }
        foreach(var ledger in _counters.Values)
        {
            var c=ledger.Data;
            Groups+=c.Groups;Joins+=c.Joins;GroupHits+=c.GroupHits;JoinHits+=c.JoinHits;
            Indirect+=c.Indirect;Missing+=c.Missing;Offsets+=c.Offsets;Invalid+=c.Invalid;
        }
        if(_completed!=_store.FormulaCount)throw new InvalidDataException($"列式计算步数不符 {_completed}/{_store.FormulaCount}");
        var names=_store.SheetIds.OrderBy(p=>p.Value).Select(p=>p.Key).ToArray();
        foreach(var cycle in graph.Cycles)
        {
            token.ThrowIfCancellationRequested();
            string Describe(int id)
            {
                var b=_store.Blocks[id];
                var col=Letters(b.ColIndex);
                var guard=b.Template.References.Any(a=>a.Conditional)?"条件分支":"直接引用";
                return $"{names[b.SheetId]}!{col}{b.StartRow}:{col}{b.EndRow} ({guard})";
            }
            log("[列块候选环] "+string.Join(" ↔ ",cycle.Select(Describe))+" · 按需取值完成，未触发运行期闭环");
        }
    }

    internal static string Letters(int col)
    {
        string s="";
        while(col>0){col--;s=(char)('A'+col%26)+s;col/=26;}
        return s;
    }

    private void Compute(int id,int row)
    {
        token.ThrowIfCancellationRequested();
        var b=_store.Blocks[id];
        var column=_store.Columns[new(b.SheetId,b.ColIndex)];
        int i=row-1;
        if(column.Tags[i]!=(byte)CellTag.Pending)return;
        if(_serial)
        {
            if(++_depth>256 || !System.Runtime.CompilerServices.RuntimeHelpers.TryEnsureSufficientExecutionStack())
                throw new ColumnarLimitException($"动态依赖深度超限 · {scan.Graph.Diagnostics(_store.Blocks.Count)}");
            column.Tags[i]=(byte)CellTag.Visiting;
        }
        var frame=new Frame(b.SheetId,b.ColIndex,row,id);
        Scalar value;
        try { value=One(Eval(_roots[id],frame)); }
        catch(MicroFallbackEvaluator.Required ex)
        {
            if(!_serial)throw new Deferred();
            var tags=column.Tags.AsSpan(b.StartRow-1,b.Length);
            int remaining=tags.Count((byte)CellTag.Pending)+tags.Count((byte)CellTag.Visiting);
            var inputs=scan.Graph.InputsFor(id,token);
            foreach(int source in inputs)
            {
                if(source==id)continue;
                var input=_store.Blocks[source];
                bool reverse=scan.Graph.RowDirections.GetValueOrDefault(source)==2;
                for(int k=0;k<input.Length;k++)Compute(source,reverse?input.EndRow-k:input.StartRow+k);
            }
            _cold.Fill(id,ex.Message,inputs);
            _completed+=remaining;
            _depth--;
            return;
        }
        if(value.Tag==CellTag.Empty)value=Scalar.Num(0);
        if(value.Tag is CellTag.String or CellTag.Error)column.StringOrErrorIds[i]=_store.Strings.Intern(value.Text!);
        else column.Numbers[i]=value.Number;
        Volatile.Write(ref column.Tags[i],(byte)value.Tag);
        if(_serial)_depth--;
        Interlocked.Increment(ref _completed);
    }

    private Scalar Read(int sheet,int col,int row)
    {
        var key=new ColumnKey(sheet,col);
        if(!_store.Columns.TryGetValue(key,out var data)||row>data.UsedRowCount)return default;
        int i=row-1;
        var tag=(CellTag)Volatile.Read(ref data.Tags[i]);
        if(tag==CellTag.Visiting)throw new InvalidDataException($"检测到实际循环依赖，工作表 {sheet+1}，{Letters(col)}{row}。请使用迭代模式。");
        if(tag==CellTag.Pending)
        {
            if(!_serial)throw new Deferred();
            var list=_blocks[key];
            int lo=0,hi=list.Count-1;
            while(lo<hi)
            {
                int mid=(lo+hi)/2;
                if(_store.Blocks[list[mid]].EndRow<row)lo=mid+1;else hi=mid;
            }
            Compute(list[lo],row);
            tag=(CellTag)data.Tags[i];
        }
        return tag switch
        {
            CellTag.Number or CellTag.Bool=>new(tag,data.Numbers[i]),
            CellTag.String or CellTag.Error=>new(tag,Text:_store.Strings[data.StringOrErrorIds[i]]),
            _=>default
        };
    }
    private Scalar One(Scalar v)=>!v.Range?v:v.Area.Width==1 && v.Area.Height==1?
        Read(v.Area.Sheet,v.Area.Left,v.Area.Top):ValueError;

    private int Rows(Region r)
    {
        int end=0;
        for(int c=r.Left;c<=r.Right;c++)
            if(_store.Columns.TryGetValue(new(r.Sheet,c),out var data))end=Math.Max(end,data.UsedRowCount);
        if(r.Height==FormulaLexer.MaxRow && end<r.Bottom)_trimmed.TryAdd(r,0);
        return Math.Clamp(end-r.Top+1,0,r.Height);
    }
    private Scalar Reference(Area a,int sheet,int col,int row)
    {
        if(a.Sheet!=null&&!_store.SheetIds.TryGetValue(a.Sheet,out sheet))return RefError;
        int x=a.First.Column?.At(col)??1,y=a.Last.Column?.At(col)??FormulaLexer.MaxColumn;
        int top=a.First.Row?.At(row)??1,end=a.Last.Row?.At(row)??FormulaLexer.MaxRow;
        return Scalar.Ref(new(sheet,Math.Min(x,y),Math.Min(top,end),Math.Max(x,y),Math.Max(top,end)));
    }

    private Scalar Resolve(string text,int sheet)
    {
        if(!_addresses.TryGetValue((sheet,text),out var result))
        {
            // Check the qualifier before parsing coordinates. Thousands of distinct
            // row suffixes can share one missing sheet and need no address cache.
            int sep=text.LastIndexOf('!');
            if(sep>0)
            {
                string name=text[0]=='\'' && sep>1 && text[sep-1]=='\''?
                    text[1..(sep-1)].Replace("''","'"):text[..sep];
                if(!_store.SheetIds.ContainsKey(name))
                {
                    _counters.Value!.Data.Missing++;
                    return RefError;
                }
            }
            var refs=FormulaLexer.Scan(text,1,1).References;
            result=refs.Length==1 && refs[0].Start==0 && refs[0].End==text.Length?
                Reference(refs[0],sheet,1,1):default;
            if(_addresses.Count<100000)_addresses.TryAdd((sheet,text),result);
        }
        if(result.Range)_counters.Value!.Data.Indirect++;
        else if(result.Tag==CellTag.Empty){_counters.Value!.Data.Invalid++;return RefError;}
        else _counters.Value!.Data.Missing++;
        return result;
    }
}
