#if COLUMNAR_TEST
namespace ExcelTurboRunner.Core.Columnar;
internal static class Program
{
    [STAThread]
    public static void Main(string[] args)
    {
        if (args.Length == 0) { M3Regression.Run(); M21Regression.Run(); return; }
        switch(args[0])
        {
            case "sliced":Fixture.Sliced(args[1],args.Length==2);return;
            case "native-file":
                var data=StreamingColumnarLoader.Inspect(args[1]);
                using(var vector=new VectorizedExecutor(data,args[1],default,Console.WriteLine))
                {
                    vector.Run(8,_=>{});
                    var picks=SamplingTruthVerifier.Verify(data,vector,default,Console.WriteLine);
                    using var native=new MicroFallbackEvaluator(data.Store,Path.GetFullPath(args[2]),default,Console.WriteLine);
                    native.Verify(picks.Take(120).ToArray());
                }
                return;
            case "m3":M3Regression.Run();return;
            case "m21":M21Regression.Run();return;
            case "sliced-check":M21Regression.Large(args[1],args.Length==2);return;
            case "sliced-cache":M21Regression.Caches(args[1]);return;
            case "structure":M21Regression.CompareStructure(args[1],args[2]);return;
            case "full":FullNativeAudit.Compare(args[1],args[2],args[3]);return;
            case "legacy-audit":LegacyAuditProbe.Run(args[1],args[2..].Select(int.Parse).ToArray()).GetAwaiter().GetResult();return;
            case "small":case "cold":M2Regression.Small(args[0]=="cold").GetAwaiter().GetResult();return;
            case "generate-m2":M2Regression.Generate(args[1]);return;
            case "stress":M2Regression.Stress(args[1]).GetAwaiter().GetResult();return;
            case "cancel":M2Regression.Cancel(args[1]).GetAwaiter().GetResult();return;
        }
        if(args[0]=="compare"){Audit.Compare(args[1],args[2],args[3]);return;}
        if(args[0] is "run" or "audit")
        {
            var engine=new ColumnarWorkbookEngine();
            engine.Log+=Console.WriteLine;
            engine.Progress+=p=>Console.WriteLine(p);
            var result=engine.ExecuteAsync(new(args[1],8,Output:args[2],NativeAudit:args[0]=="audit"),default).GetAwaiter().GetResult();
            Console.WriteLine(result.Metrics);
            return;
        }
        if(args[0]=="dump")
        {
            var scan=StreamingColumnarLoader.Inspect(args[1]);
            Report(scan);
            foreach(var b in scan.Store.Blocks.DistinctBy(b=>b.Template.Signature))
                Console.WriteLine($"{b.SheetId}.{b.ColIndex} {b.MasterFormula}");
            return;
        }
        if(args[0]=="window"){WindowProbe.Run(args[1],args[2]);return;}
        if(args[0]=="generate"){Fixture.Large(args[1]);return;}
        if(args[0]=="verify")
        {
            Regression.Small();
            Regression.Large(args[1]);
            args=args[2..];
        }
        foreach(var file in args)
            Report(StreamingColumnarLoader.Inspect(file,default,p=>Console.WriteLine(p)));
    }

    internal static void Report(ColumnarResult result)
    {
        var store=result.Store;
        var graph=result.Graph;
        Console.WriteLine($"elapsed={result.Milliseconds}ms sheets={store.SheetIds.Count} formulas={store.FormulaCount} shared={store.SharedFormulaCount} before={store.OriginalBlockCount} blocks={store.Blocks.Count} edges={graph.EdgeCount} hubs={graph.HubCount} hubEdges={graph.HubEdges} reviewed={graph.RefinedComponents} templates={store.DistinctFormulaTemplateCount} links={graph.Edges.Count} layers={graph.Layers.Count} cycles={graph.Cycles.Count} conditional={graph.ConditionalCycles} dynamic={graph.DynamicBlocks} aggregates={graph.AggregateBlocks} lookup={graph.LookupBlocks} fallback={graph.FallbackBlocks} unresolved={graph.MissingSheets.Count}");
    }
}
#endif
