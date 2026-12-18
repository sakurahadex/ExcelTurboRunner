namespace ExcelTurboRunner.Core.Columnar;

internal readonly record struct ColumnEdge(int SourceBlock,int SheetId,int FirstColumn,int LastColumn);

internal sealed class ColumnBlockDag
{
    public HashSet<ColumnEdge> Edges { get; }=[];
    public HashSet<string> MissingSheets { get; }=new(StringComparer.OrdinalIgnoreCase);
    public List<int[]> Cycles { get; }=[];
    // Virtual columns inherit the consumers' dependency barriers. Demand evaluation
    // preserves short-circuit branches and keeps their edges out of Tarjan.
    internal Dictionary<int,List<CseBlock>> CseLastUse { get; }=[];
    public List<List<int>> Layers { get; }=[];
    public Dictionary<int,int> RowDirections { get; }=[];
    public int AggregateBlocks { get; private set; }
    public int LookupBlocks { get; private set; }
    public int DynamicBlocks { get; private set; }
    public int FallbackBlocks { get; private set; }
    public long RangeCount { get; private set; }
    public long HeavyCount { get; private set; }
    public bool IsDag => Cycles.Count==0;
    public int ConditionalCycles { get; private set; }
    public int HubCount { get; private set; }
    public int HubEdges { get; private set; }
    public int EdgeCount { get; private set; }
    public string EdgeLeaders { get; private set; }="未建图";
    internal string Diagnostics(int count)=>
        $"Blocks={count} · Edges={EdgeCount} · HubEdges={HubEdges} · Top 3 列 {EdgeLeaders}";
    public int RefinedComponents { get; private set; }

    // The graph points from consumer to prerequisite. Keep physical spans for the
    // rare native fallback; never expose a virtual id to the executor or writer.
    private readonly record struct SpanRef(ColumnKey Key,List<int> Blocks,int From,int Until,bool Required)
    {
        public bool Whole => From==0 && Until==Blocks.Count;
    }
    private readonly Dictionary<int,List<SpanRef>> _ranges=[];
    private List<int>?[] _direct=[];
    internal IReadOnlyList<int> InputsFor(int id,CancellationToken token)
    {
        if(!_ranges.TryGetValue(id,out var ranges))return _direct[id]??[];
        var result=new HashSet<int>(_direct[id]??[]);
        foreach(var span in ranges)
            for(int i=span.From;i<span.Until;i++)
            {
                token.ThrowIfCancellationRequested();
                result.Add(span.Blocks[i]);
            }
        return [..result];
    }

    private sealed class ColumnHub(ColumnKey key,List<int> blocks)
    {
        public ColumnKey Key { get; }=key;
        public List<int> Blocks { get; }=blocks;
        public int Id=-1;
        // Only used for partial ranges inside a provisional SCC.
        public readonly Dictionary<(int,int),int> Subtrees=[];
    }

    internal static ColumnBlockDag Build(ColumnStore store,CancellationToken token,Action<int>? pulse=null,
        int edgeLimit=4_000_000)
    {
        var graph=new ColumnBlockDag();
        var blocks=store.Blocks;
        int count=blocks.Count;
        var columns=new Dictionary<ColumnKey,List<int>>();
        var sheets=new Dictionary<int,List<int>>();
        var weights=new Dictionary<ColumnKey,int>();
        ColumnKey Key(int id)=>new(blocks[id].SheetId,blocks[id].ColIndex);
        string Leaders()
        {
            var names=store.SheetIds.OrderBy(p=>p.Value).Select(p=>p.Key).ToArray();
            return weights.Count==0 ? "无边" : string.Join("、",weights.OrderByDescending(p=>p.Value).Take(3)
                .Select(p=>$"{names[p.Key.SheetId]}!{VectorizedExecutor.Letters(p.Key.ColIndex)} ({p.Value})"));
        }
        void Charge(ColumnKey key,int amount,bool hub)
        {
            graph.EdgeCount+=amount;
            if(hub)graph.HubEdges+=amount;
            weights[key]=weights.GetValueOrDefault(key)+amount;
            if(graph.EdgeCount<=edgeLimit)return;
            graph.EdgeLeaders=Leaders();
            throw new ColumnarLimitException($"列块交叠关系过密 · {graph.Diagnostics(count)}");
        }
        for(int i=0;i<count;i++)
        {
            token.ThrowIfCancellationRequested();
            var key=Key(i);
            if(!columns.TryGetValue(key,out var indices))
            {
                columns.Add(key,indices=[]);
                if(!sheets.TryGetValue(key.SheetId,out var keys))sheets.Add(key.SheetId,keys=[]);
                keys.Add(key.ColIndex);
            }
            indices.Add(i);
        }
        foreach(var keys in sheets.Values){token.ThrowIfCancellationRequested();keys.Sort();}
        var direct=graph._direct=new List<int>?[count];
        var required=new List<int>?[count];
        int staged=0;
        for(int source=0;source<count;source++)
        {
            token.ThrowIfCancellationRequested();
            if((source&255)==0)pulse?.Invoke(0);
            var block=blocks[source];
            var info=block.Template;
            if(info.Range)graph.RangeCount+=block.Length;
            if(info.Heavy)graph.HeavyCount+=block.Length;
            if(info.Dynamic)graph.DynamicBlocks++;
            if(info.Aggregate)graph.AggregateBlocks++;
            if(info.Lookup)graph.LookupBlocks++;
            block.Unsupported|=info.Fallback;
            HashSet<int>? unique=null,always=null;
            int directions=0,requiredDirections=0;
            foreach(var area in info.References)
            {
                token.ThrowIfCancellationRequested();
                int sheet=block.SheetId;
                if(area.Sheet!=null && !store.SheetIds.TryGetValue(area.Sheet,out sheet))
                {
                    graph.MissingSheets.Add(area.Sheet);
                    block.Unsupported=true;
                    continue;
                }
                int c1=area.First.Column?.At(block.ColIndex)??1;
                int c2=area.Last.Column?.At(block.ColIndex)??FormulaLexer.MaxColumn;
                if(c1>c2)(c1,c2)=(c2,c1);
                int first=Math.Min(area.First.Row?.At(block.StartRow)??1,area.Last.Row?.At(block.StartRow)??1);
                int last=Math.Max(area.First.Row?.At(block.EndRow)??FormulaLexer.MaxRow,area.Last.Row?.At(block.EndRow)??FormulaLexer.MaxRow);
                if(c1<1 || c2>FormulaLexer.MaxColumn || first<1 || last>FormulaLexer.MaxRow)
                    block.Unsupported=true;
                graph.Edges.Add(new(source,sheet,c1,c2));
                if(!sheets.TryGetValue(sheet,out var targets))continue;
                int index=targets.BinarySearch(c1);
                if(index<0)index=~index;
                for(;index<targets.Count && targets[index]<=c2;index++)
                {
                    token.ThrowIfCancellationRequested();
                    var key=new ColumnKey(sheet,targets[index]);
                    var list=columns[key];
                    int lo=0,hi=list.Count;
                    while(first>1 && lo<hi)
                    {
                        int mid=(lo+hi)/2;
                        if(blocks[list[mid]].EndRow<first)lo=mid+1;else hi=mid;
                    }
                    int from=lo;
                    if(last>=FormulaLexer.MaxRow)lo=list.Count;
                    hi=list.Count;
                    while(lo<hi)
                    {
                        int mid=(lo+hi)/2;
                        if(blocks[list[mid]].StartRow<=last)lo=mid+1;else hi=mid;
                    }
                    if(lo-from>1 && key!=Key(source))
                    {
                        if(!graph._ranges.TryGetValue(source,out var spans))graph._ranges.Add(source,spans=[]);
                        // Deduplicate repeated inputs such as SUMIFS(v,k,...,k,...).
                        var span=new SpanRef(key,list,from,lo,!area.Conditional);
                        if(spans.Count!=0 && spans[^1]==span)continue;
                        spans.Add(span);
                        // Span metadata has its own memory bound. Never charge
                        // provisional repeated ranges as physical scheduling edges.
                        if(++staged>8_000_000)
                        {
                            graph.EdgeLeaders=Leaders();
                            throw new ColumnarLimitException($"临时区间索引超限 · Spans={staged} · {graph.Diagnostics(count)}");
                        }
                        continue;
                    }
                    for(int j=from;j<lo;j++)
                    {
                        token.ThrowIfCancellationRequested();
                        int target=list[j];
                        if(source==target && area.First.Row is {Absolute:false} a &&
                           area.Last.Row is {Absolute:false} b && a.Value!=0 && b.Value!=0 &&
                           Math.Sign(a.Value)==Math.Sign(b.Value))
                        {
                            int bit=a.Value<0 ? 1 : 2;
                            directions|=bit;
                            if(!area.Conditional)requiredDirections|=bit;
                            continue;
                        }
                        (unique??=[]).Add(target);
                        if(!area.Conditional)(always??=[]).Add(target);
                    }
                }
            }
            if(directions!=0)graph.RowDirections[source]=directions;
            if(directions==3)(unique??=[]).Add(source);
            if(requiredDirections==3)(always??=[]).Add(source);
            if(unique!=null)
            {
                direct[source]=[..unique];
                Charge(Key(source),unique.Count,false);
            }
            if(always!=null)required[source]=always.Count==unique?.Count ? direct[source] : [..always];
            if(block.Unsupported)graph.FallbackBlocks++;
        }
        // One column barrier for all full references. A partial range can only
        // introduce a false cycle if its consumer and the hub share an SCC.
        var deps=new List<List<int>?>(direct);
        var mandatory=new List<List<int>?>(required);
        var hubs=new Dictionary<ColumnKey,ColumnHub>();
        var directWeights=new Dictionary<ColumnKey,int>(weights);
        int directCount=graph.EdgeCount;
        int Virtual(ColumnHub hub,List<int> children)
        {
            int id=deps.Count;
            deps.Add(children);
            mandatory.Add(children);
            Charge(hub.Key,children.Count,true);
            return id;
        }
        int Segment(ColumnHub hub,int start,int end)
        {
            token.ThrowIfCancellationRequested();
            if(end-start==1)return hub.Blocks[start];
            if(hub.Subtrees.TryGetValue((start,end),out int id))return id;
            int mid=(start+end)/2;
            return hub.Subtrees[(start,end)]=Virtual(hub,[Segment(hub,start,mid),Segment(hub,mid,end)]);
        }
        void Connect(HashSet<int>? refine)
        {
            foreach(var (source,spans) in graph._ranges)
            {
                token.ThrowIfCancellationRequested();
                var all=new HashSet<int>(direct[source]??[]);
                var must=new HashSet<int>(required[source]??[]);
                foreach(var span in spans)
                {
                    if(!hubs.TryGetValue(span.Key,out var hub))
                        hubs.Add(span.Key,hub=new(span.Key,span.Blocks));
                    void Link(int input)
                    {
                        if(all.Add(input))Charge(Key(source),1,input>=count);
                        if(span.Required)must.Add(input);
                    }
                    // Canonical subranges share a tree even in large cyclic components.
                    void Exact(int start,int end)
                    {
                        if(start>=span.Until || end<=span.From)return;
                        if(start>=span.From && end<=span.Until){Link(Segment(hub,start,end));return;}
                        int mid=(start+end)/2;
                        Exact(start,mid);
                        Exact(mid,end);
                    }
                    if(!span.Whole && refine?.Contains(source)==true)Exact(0,span.Blocks.Count);
                    else
                    {
                        if(hub.Id<0)hub.Id=Virtual(hub,span.Blocks);
                        Link(hub.Id);
                    }
                }
                deps[source]=[..all];
                mandatory[source]=must.Count==all.Count?deps[source]:[..must];
            }
        }
        Connect(null);
        var refine=new HashSet<int>();
        graph.Tarjan(deps,count,token,pulse,refine);
        if(refine.Count!=0)
        {
            // Removing spurious paths cannot create a new SCC. Reuse direct edges
            // and only split partial references of the affected consumers.
            graph.Cycles.Clear();
            graph.Layers.Clear();
            deps.RemoveRange(count,deps.Count-count);
            mandatory.RemoveRange(count,mandatory.Count-count);
            hubs.Clear();
            weights=directWeights;
            graph.EdgeCount=directCount;
            graph.HubEdges=0;
            Connect(refine);
            graph.Tarjan(deps,count,token,pulse);
        }
        graph.HubCount=hubs.Count;
        graph.EdgeLeaders=Leaders();
        if(!graph.IsDag)
        {
            var hard=new ColumnBlockDag();
            hard.Tarjan(mandatory,count,token,null);
            var cyclic=hard.Cycles.SelectMany(component=>component).ToHashSet();
            graph.ConditionalCycles=graph.Cycles.Count(component=>!component.Any(cyclic.Contains));
        }
        return graph;
    }

    // The depths of virtual barriers are transparent. Only real blocks are
    // exposed to scheduling, diagnostics and conditional-cycle classification.
    private void Tarjan(List<List<int>?> deps,int count,CancellationToken token,Action<int>? pulse,
        HashSet<int>? refine=null)
    {
        int n=deps.Count,clock=0;
        int[] id=new int[n],low=new int[n],levels=new int[n];
        var open=new bool[n];
        Stack<int> stack=new();
        Stack<(int Vertex,int Next)> frames=new();
        void Enter(int v)
        {
            id[v]=low[v]=++clock;
            open[v]=true;
            stack.Push(v);
            frames.Push((v,0));
        }
        for(int root=0;root<n;root++)
        {
            if(id[root]!=0)continue;
            Enter(root);
            while(frames.TryPop(out var f))
            {
                token.ThrowIfCancellationRequested();
                int v=f.Vertex;
                if((v&255)==0 && f.Next==0)pulse?.Invoke(Layers.Count);
                if(deps[v] is { } adjacent && f.Next<adjacent.Count)
                {
                    int child=adjacent[f.Next];
                    frames.Push((v,f.Next+1));
                    if(id[child]==0)Enter(child);
                    else if(open[child])low[v]=Math.Min(low[v],id[child]);
                    continue;
                }
                if(frames.TryPeek(out var parent))
                    low[parent.Vertex]=Math.Min(low[parent.Vertex],low[v]);
                if(low[v]!=id[v])continue;
                int item,level=0;
                List<int> component=[];
                do
                {
                    token.ThrowIfCancellationRequested();
                    item=stack.Pop();
                    component.Add(item);
                    if(deps[item] is { } inputs)
                        foreach(int input in inputs)if(!open[input])level=Math.Max(level,levels[input]);
                }while(item!=v);
                bool mixed=component.Count>1 && component.Any(x=>x>=count);
                if(component.Count>1 || deps[v]?.Contains(v)==true)
                {
                    var real=component.Where(x=>x<count).ToArray();
                    Cycles.Add(real);
                    if(mixed && refine!=null)
                    {
                        RefinedComponents++;
                        foreach(int member in real)
                            if(_ranges.TryGetValue(member,out var ranges) && ranges.Any(s=>!s.Whole))
                                refine.Add(member);
                    }
                }
                bool hasBlock=mixed || v<count;
                if(hasBlock)while(Layers.Count<=level)Layers.Add([]);
                foreach(int member in component)
                {
                    open[member]=false;
                    levels[member]=level+(hasBlock?1:0);
                    if(member<count)Layers[level].Add(member);
                }
            }
        }
        pulse?.Invoke(Layers.Count);
    }
}
