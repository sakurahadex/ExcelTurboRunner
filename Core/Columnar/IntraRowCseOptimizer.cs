using System.Text;

namespace ExcelTurboRunner.Core.Columnar;

internal sealed class CseBlock(int start,int length)
{
    internal readonly int Start=start;
    internal readonly object[] Stripes=Enumerable.Range(0,16).Select(_=>new object()).ToArray();
    // Demand-allocate pages. A dictionary-compressed consumer often needs
    // just a few representatives from an otherwise very long column.
    internal sealed class Page
    {
        internal readonly Scalar[] Values=new Scalar[256];
        internal readonly bool[] Ready=new bool[256];
    }
    internal Page?[] Data=[];
    internal bool Reused;
    internal void Activate()=>Data=new Page?[(length+255)/256];
    internal void Release()=>Data=[];
}

internal sealed partial class VectorizedExecutor
{
    internal readonly HashSet<int> CseConsumers=[];
    internal long CseSaved;
    internal int CseBlocks,CseHits,LiveBuffers;
    private readonly int[] _reuseMask=new int[scan.Store.Blocks.Count];
    private readonly int[] _scatterMask=new int[scan.Store.Blocks.Count];
    private void Mark(int[] flags,int id,int row)
    {
        var samples=_store.Blocks[id].Samples;
        if(samples.Count==0||row>samples[^1].Row)return;
        if(row!=samples[^1].Row && row>samples[Math.Max(0,samples.Count-2)].Row)return;
        for(int i=0;i<samples.Count;i++)
            if(samples[i].Row==row){Interlocked.Or(ref flags[id],1<<i);return;}
    }
    internal bool Reused(int id,int index)=>(_reuseMask[id]&(1<<index))!=0;
    internal bool Scattered(int id,int index)=>(_scatterMask[id]&(1<<index))!=0;
    private readonly Dictionary<int,List<CseBlock>> _activate=[];
    private readonly HashSet<int> _excluded=[];

    // Template signatures are relative to their hosts. For sharing, bind each
    // operand to its real column and preserve the absolute/relative row mode.
    private static string? Identity(Expr expr,FormulaBlock host)
    {
        var key=new StringBuilder();
        bool Append(Expr node)
        {
            if(node.Op is "INDIRECT" or "OFFSET" or "ROW" or "COLUMN" or "UNSUPPORTED" or "RAND" or "NOW" or "TODAY" or "RANDBETWEEN")return false;
            key.Append('(').Append(node.Op).Append(':');
            if(node.Op=="literal")
            {
                var v=node.Literal;
                key.Append((int)v.Tag).Append(':').Append(BitConverter.DoubleToInt64Bits(v.Number))
                    .Append(':').Append(v.Text?.Length??-1).Append(':').Append(v.Text);
            }
            if(node.Op=="ref")
            {
                var a=node.Address;
                key.Append(a.Sheet?.Length??-1).Append(':').Append(a.Sheet);
                void Endpoint(Address p)=>key.Append('/').Append(p.Column?.At(host.ColIndex)).Append('/').Append(p.Row?.ToString());
                Endpoint(a.First);Endpoint(a.Last);
            }
            foreach(var child in node.Args)if(!Append(child))return false;
            key.Append(')');
            return true;
        }
        return Append(expr)?key.ToString():null;
    }

    private void IntraRowCseOptimizer()
    {
        var graph=scan.Graph;
        graph.CseLastUse.Clear();
        var level=new int[_roots.Length];
        for(int l=0;l<graph.Layers.Count;l++)foreach(int id in graph.Layers[l])level[id]=l;
        foreach(var cycle in graph.Cycles)_excluded.UnionWith(cycle);
        _excluded.UnionWith(graph.RowDirections.Keys);
        var bands=Enumerable.Range(0,_roots.Length).Where(id=>!_excluded.Contains(id))
            .GroupBy(id=>{var b=_store.Blocks[id];return (b.SheetId,b.StartRow,b.EndRow);});
        foreach(var band in bands)
        {
            token.ThrowIfCancellationRequested();
            if(band.Count()<2)continue;
            var sets=new Dictionary<string,List<(int Id,Expr Node)>>(StringComparer.Ordinal);
            void Visit(int id,Expr node)
            {
                if(node.Op is "MATCH" or "INDEX" or "VLOOKUP" or "SUMIFS" or "AVERAGEIFS" or "COUNTIFS" or "&" or "CONCATENATE"
                    && Identity(node,_store.Blocks[id]) is string key)
                {
                    if(!sets.TryGetValue(key,out var users))sets.Add(key,users=[]);
                    users.Add((id,node));
                }
                foreach(var arg in node.Args)Visit(id,arg);
            }
            foreach(var id in band)Visit(id,_roots[id]);
            var assigned=new Dictionary<(int,Expr),CseBlock>();
            foreach(var users in sets.Values)
            {
                if(users.Count<2||users.All(u=>u.Id==users[0].Id))continue;
                int first=users.Min(u=>level[u.Id]),last=users.Max(u=>level[u.Id]);
                var block=new CseBlock(band.Key.StartRow,band.Key.EndRow-band.Key.StartRow+1);
                if(!_activate.TryGetValue(first,out var init))_activate[first]=init=[];
                if(!graph.CseLastUse.TryGetValue(last,out var final))graph.CseLastUse[last]=final=[];
                init.Add(block);final.Add(block);CseBlocks++;
                foreach(var user in users){assigned[user]=block;CseConsumers.Add(user.Id);}
            }
            Expr Bind(int id,Expr e)
            {
                assigned.TryGetValue((id,e),out var slot);
                return new(e.Op,e.Args.Select(arg=>Bind(id,arg)).ToArray())
                    {Literal=e.Literal,Address=e.Address,Shared=slot};
            }
            foreach(int id in band)if(CseConsumers.Contains(id))_roots[id]=Bind(id,_roots[id]);
        }
    }
}
