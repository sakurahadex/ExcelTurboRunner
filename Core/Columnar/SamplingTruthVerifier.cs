using System.IO;

namespace ExcelTurboRunner.Core.Columnar;

internal readonly record struct TruthSample(int Id,string Sheet,int Column,Origin Source,string Signature,Scalar Expected,
    bool Summary,bool Dynamic,bool Cse,bool Dictionary)
{
    public string Address=>VectorizedExecutor.Letters(Column)+Source.Row;
    public void Check(Scalar value,string stage,Action<string> log)
    {
        if(value.Tag==Expected.Tag && (value.Tag==CellTag.Number?Math.Abs(value.Number-Expected.Number)<=1e-9:value==Expected))return;
        var warning=$"[{stage}差异] '{Sheet}'!{Address} · 直算 {Expected.Tag} {Expected.Display()} · 复核 {value.Tag} {value.Display()} · 模板 {Signature}";
        log(warning);
        throw new InvalidDataException(warning);
    }
}

internal sealed partial class VectorizedExecutor
{
    // A new scalar context has no block bindings, CSE slots, scatter maps or
    // indexes from the execution pass. Never look up a merged template here.
    internal Scalar ReferenceCell(TruthSample sample)
    {
        var o=sample.Source;
        var raw=FormulaLexer.Scan(o.Text,o.MasterRow,o.MasterColumn);
        var expr=new TemplateCompiler().Compile(raw);
        var result=One(Eval(expr,new(_store.SheetIds[sample.Sheet],sample.Column,o.Row)));
        return result.Tag==CellTag.Empty?Scalar.Num(0):result;
    }
    internal Scalar Result(int sheet,int col,int row)=>Read(sheet,col,row);
}

internal static class SamplingTruthVerifier
{
    internal static List<TruthSample> Verify(ColumnarResult scan,VectorizedExecutor runner,CancellationToken token,Action<string> log)
    {
        var store=scan.Store;
        using var reference=new VectorizedExecutor(scan,string.Empty,token,log);
        var names=store.SheetIds.OrderBy(p=>p.Value).Select(p=>p.Key).ToArray();
        var buckets=Enumerable.Range(0,7).Select(_=>new Queue<(int,Origin)>()).ToArray();
        var output=new List<TruthSample>(300);
        var visited=new HashSet<(int,int)>();
        int skipped=0;
        // Interleave categories and sheets so even a short native audit sees both sides of seams.
        foreach(int id in Enumerable.Range(0,store.Blocks.Count).OrderBy(i=>store.Blocks[i].ColIndex))
        {
            token.ThrowIfCancellationRequested();
            var b=store.Blocks[id];
            if(b.Samples.Count==0)continue;
            var head=b.Samples[0];
            if(b.StartRow<=16 && (b.Template.Range||b.Template.Aggregate))buckets[0].Enqueue((id,head));
            foreach(var o in b.Samples)if(o.Boundary)buckets[1].Enqueue((id,o));
            for(int j=b.Samples.Count-1;j>=0;j--)
            {
                if(runner.Reused(id,j))buckets[2].Enqueue((id,b.Samples[j]));
                if(runner.Scattered(id,j))buckets[3].Enqueue((id,b.Samples[j]));
            }
            if(b.IsDynamicBlock)buckets[4].Enqueue((id,head));
            buckets[5].Enqueue((id,head));buckets[6].Enqueue((id,b.Samples[^1]));
        }
        while(output.Count<300 && buckets.Any(q=>q.Count>0))
        foreach(var queue in buckets)
        {
            if(output.Count==300)break;
            while(queue.TryDequeue(out var entry))
            {
                token.ThrowIfCancellationRequested();
                var (id,o)=entry;
                if(!visited.Add((id,o.Row)))continue;
                var b=store.Blocks[id];
                if(b.Unsupported){skipped++;continue;}
                int index=b.Samples.IndexOf(o);
                var sample=new TruthSample(id,names[b.SheetId],b.ColIndex,o,b.Template.Signature,runner.Result(b.SheetId,b.ColIndex,o.Row),
                    o.Row<=16 && (b.Template.Range||b.Template.Aggregate),b.IsDynamicBlock,runner.Reused(id,index),runner.Scattered(id,index));
                output.Add(sample);break;
            }
        }
        var unsupported=new bool[output.Count];
        ColumnarIo.ForEach(Enumerable.Range(0,output.Count),token,(i,ct)=>
        {
            ct.ThrowIfCancellationRequested();
            var sample=output[i];
            try{sample.Check(reference.ReferenceCell(sample),"独立单格自检",log);}
            catch(MicroFallbackEvaluator.Required){unsupported[i]=true;}
        });
        for(int i=output.Count-1;i>=0;i--)if(unsupported[i]){output.RemoveAt(i);skipped++;}
        log($"[独立单格自检] {Describe(output)} · 无法独立验算 {skipped} 格");
        return output;
    }

    internal static string Describe(IReadOnlyList<TruthSample> samples)=>samples.Count==0?"无可比样本":
        $"{samples.Count}/{samples.Count} 格通过 · 差异 0 · 顶部汇总 {samples.Count(s=>s.Summary)} · 跨组边界 {samples.Count(s=>s.Source.Boundary)} · CSE {samples.Count(s=>s.Cse)} · 字典 {samples.Count(s=>s.Dictionary)} · 动态 {samples.Count(s=>s.Dynamic)}";
}
