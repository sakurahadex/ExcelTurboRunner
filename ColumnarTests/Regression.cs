#if COLUMNAR_TEST
using System.Diagnostics;

namespace ExcelTurboRunner.Core.Columnar;

internal static class Regression
{
    private static void Check(bool valid,string reason)
    {
        if(!valid)throw new InvalidDataException(reason);
    }

    internal static void Small()
    {
        string path=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".xlsx");
        try
        {
            Fixture.Create(path, [("O'Hare", w=>w.Write("""
                <row r="1"><c r="A1"><v>0</v></c><c r="B1"><f>Other!A1</f></c><c r="C1" t="s"><v>0</v></c><c r="D1" t="s"><v>1</v></c><c r="E1" t="b"><v>1</v></c><c r="F1" t="e"><v>#N/A</v></c></row>
                <row r="2"><c r="A2"><v>-1.25</v></c><c r="B2"><f>Other!A2</f></c><c r="D2" t="inlineStr"><is><t>abc</t></is></c><c r="G2"><f t="shared" si="5" ref="G2:H4">A2+$C$1</f></c><c r="H2"><f t="shared" si="5"/></c></row>
                <row r="3"><c r="G3"><f t="shared" si="5"/><v>0</v></c><c r="H3"><f t="shared" si="5"/></c></row><row r="4"><c r="G4"><f t="shared" si="5"/><v>0</v></c><c r="H4"><f t="shared" si="5"/></c></row><row r="5"><c r="G5" s="4"/></row>
                """)), ("Other", w=>w.Write("""
                <row r="1"><c r="A1"><f>'O''Hare'!A1</f></c><c r="B1"><f>SUM(A:A)+SUM(A2:A500000)</f></c><c r="C1"><f>INDIRECT("'"&amp;$A1&amp;"'!"&amp;B$1&amp;":"&amp;B$1)</f></c></row>
                <row r="2"><c r="A2"><f>'O''Hare'!A2</f></c></row>
                """))],"<si><r><t>a</t></r><r><t>bc</t></r></si><si><t>ABC</t></si>");
            using var held=new FileStream(path,FileMode.Open,FileAccess.ReadWrite,FileShare.ReadWrite|FileShare.Delete);
            var (store,g,_,_)=StreamingColumnarLoader.Inspect(path);
            var columns=store.Columns;
            Check(columns[new(0,1)].Numbers.SequenceEqual([0d,-1.25]) &&
                columns[new(0,1)].Tags.SequenceEqual(new byte[]{1,1}) && columns[new(0,5)].Numbers[0]==1 &&
                columns[new(0,6)].Tags[0]==(byte)CellTag.Error,"typed SoA, zero");
            var ids=columns[new(0,4)].StringOrErrorIds;
            Check(ids[0]!=ids[1] && store.Strings.FoldedId(ids[0])==store.Strings.FoldedId(ids[1]) &&
                store.Strings[ids[1]]=="abc" && columns[new(0,3)].StringOrErrorIds[0]==ids[1],"pooled text");
            Check(g.IsDag && g.Layers.Count==3 && g.MissingSheets.Count==0 && g.DynamicBlocks==1,"cross worksheet DAG");
            Check(store.FormulaCount==12 && store.Blocks.Count==6 && store.SharedFormulaCount==6 &&
                columns[new(0,7)].UsedRowCount==4 && columns[new(0,7)].Tags[3]==1 &&
                columns[new(0,8)].Tags.Length==4,"shared block, cached zeros, styled blank");
            Check(g.Edges.Count(e=>store.Blocks[e.SourceBlock].IsDynamicBlock)==2 &&
                g.Edges.Any(e=>store.Blocks[e.SourceBlock].ColIndex==8 && e.FirstColumn==2) &&
                g.Edges.Count(e=>store.Blocks[e.SourceBlock].ColIndex==2 && e.SheetId==1 && store.Blocks[e.SourceBlock].SheetId==1)==1,
                "static parameters, relative shift, whole range edge");
            try { StreamingColumnarLoader.Inspect(path,templateLimit:2); throw new Exception("limit"); }
            catch(ColumnarLimitException) {}
            var quoted=FormulaLexer.Scan("""IFERROR(INDIRECT("'"&$N32&"'!"&O$4&":"&O$4),"a""b'No'!Z12")""",32,2);
            Check(quoted.Dynamic && quoted.References.Length==3 && quoted.References.All(a=>a.Sheet==null),"quoted reference");
            var rec=FormulaLexer.Scan("OFFSET(C1,0,H1)+SUM(C2:E500000)",2,2);
            Check(rec.Dynamic && rec.References.Length==3,"dynamic offsets");
            Console.WriteLine("PASS typed columns, used bounds, shared cross-column shifts, escaped quotes, topology, interval dedup, circuit breaker");
        }
        finally { File.Delete(path); }
        try
        {
            Fixture.Create(path,[("Tree",w=>w.Write("""
                <row r="1"><c r="A1"><f>B1</f></c><c r="B1"><f>A1</f></c><c r="C1"><f>IF(E1,D1,0)</f></c><c r="D1"><f>C1</f></c></row>
                <row r="2"><c r="A2"><f>A1+1</f></c></row><row r="3"><c r="A3"><f>A2+1</f></c></row>
                """))]);
            var g=StreamingColumnarLoader.Inspect(path).Graph;
            Check(g.Cycles.Count==2 && g.ConditionalCycles==1 && !g.IsDag,"candidate cycles");
            Console.WriteLine("PASS unconditional and guarded SCCs, monotone row recurrence");
        }
        finally {File.Delete(path);}
    }

    internal static void Large(string path)
    {
        var ticks=new List<double>();
        var clock=Stopwatch.StartNew();
        var result=StreamingColumnarLoader.Inspect(path,default,p=>ticks.Add(clock.Elapsed.TotalMilliseconds));
        clock.Stop();
        Program.Report(result);
        Check(result.Store.FormulaCount==20000000 && result.Store.Blocks.Count==200 &&
            result.Graph.Edges.Count==450 && result.Graph.IsDag && result.Graph.DynamicBlocks==50 &&
            result.Graph.AggregateBlocks==50 && result.Graph.LookupBlocks==50 &&
            result.Store.Blocks.All(b=>b.Length==100000 && result.Store.Columns[new(b.SheetId,b.ColIndex)].Tags.Length==100000),"large shape");
        Check(ticks.Count>=2 && ticks.Zip(ticks.Skip(1)).All(pair=>pair.Second-pair.First>=198),"progress throttle");
        Console.WriteLine($"20M end-to-end={clock.Elapsed.TotalMilliseconds:F2} ms callbacks={ticks.Count}");
        using var cts=new CancellationTokenSource();
        using var started=new ManualResetEventSlim();
        var task=Task.Run(()=>StreamingColumnarLoader.Inspect(path,cts.Token,p=>{if(p.Blocks>0)started.Set();}));
        Check(started.Wait(5000),"no mid-scan progress");
        var timer=Stopwatch.StartNew();
        cts.Cancel();
        try{task.GetAwaiter().GetResult();throw new Exception("cancel ignored");}
        catch(OperationCanceledException){}
        using var exclusive=File.Open(path,FileMode.Open,FileAccess.ReadWrite,FileShare.None);
        Console.WriteLine($"Cancel through exclusive reopen {timer.Elapsed.TotalMilliseconds:F2} ms");
        Check(timer.ElapsedMilliseconds<500,"cancellation deadline");
        Check(clock.ElapsedMilliseconds<3000,"3 second deadline exceeded");
    }
}
#endif
