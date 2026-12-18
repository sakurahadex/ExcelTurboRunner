using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Parser;

internal static class RecommendationSmoke
{
    internal static void Offline()
    {
        static void Check(bool ok, string message)
        {
            if (!ok) throw new InvalidDataException(message);
        }
        SystemCapacity capacity = new(12,24,32768);
        WorkbookWorkload small = new(2,1200,false,24,2);
        WorkbookWorkload heavy = new(58,319000,true,220000,39000);
        WorkerAdvice Recommend(WorkbookWorkload w,MacroWorkload? m=null) => WorkerRecommendation.Evaluate(w,capacity,m);
        Check(Recommend(small).Cores==12,"light acyclic");
        Check(Recommend(small with {HasCircularIteration=true}).Cores==12,"light iterative");
        Check(Recommend(heavy).Cores==4,"high fanout");
        var low = WorkerRecommendation.Evaluate(small,capacity with {AvailablePhysicalMB=500});
        Check(low.Cores==2 && low.MemoryLimit==2 && small.EstExcelMB==160,"RAM cap floor");
        var tight = WorkerRecommendation.Evaluate(small,new(8,16,200));
        Check(tight.MemoryLimit==0 && tight.Select(null).RequestedWorkers==1 &&
            tight.Select(4).RequestedWorkers==4,"zero budget is advisory");
        Check(Recommend(new(20,72000,true,100,5)).Cores==8,"medium");
        Check(WorkerRecommendation.Evaluate(small,new(12,6,5000)).Cores==6,"affinity");
        Check(Recommend(heavy,new(false,null)).Cores==1,"serial only");
        Check(Recommend(small,new(true,17)).Cores==3 && Recommend(small,new(true,60)).Cores==12,"step boundary");
        MacroWorkload deferred = new(true,120,60000,140000);
        Check(Recommend(heavy,deferred).Cores==4 &&
            WorkerRecommendation.Evaluate(heavy,capacity,deferred,accelerate:true).Cores==8 &&
            WorkerRecommendation.Evaluate(heavy,capacity,deferred,accelerate:true,events:true).Cores==4,"tier relief");
        var trim = heavy with {ThinCandidates=220000};
        Check(WorkerRecommendation.Evaluate(trim,capacity,thin:true).Cores==8 &&
              WorkerRecommendation.Evaluate(trim,capacity,new(true,120),thin:true).Cores==4,"output-only thinning");
        Check(WorkerRecommendation.Evaluate(trim,new(16,32,2100),thin:true).Cores==3,"RAM ceiling after boost");
        var report = new RunReport("x","y",DateTime.Now,7,1E-10,4).Render(new RunAudit{Workers=3},DateTime.Now,"","ok");
        Check(report.Contains("推荐 / 请求 / 实际 Worker | 4 / 7 / 3"),"snapshot of three counts");
        Console.WriteLine("PASS synthetic profiles acyclic=12, light iteration=12, high fanout=4, low memory=2, medium=8");
        Console.WriteLine("PASS advisory budgets, one-tier relief, step boundary, events, thinning and Run Log");
        const string code = """
            Sub Drive()
              For v = 1 To 17
                Worksheets("Input").Range("B2") = v
                Calculate
                Worksheets("Out").Cells(v,1) = Worksheets("Readout").Range("A1")
              Next v
            End Sub
            Sub SinglePass()
              Calculate
            End Sub
            """;
        var (_,subs)=VbaProjectInspector.Analyze(code,"M",true,false);
        VbaProject project = new(936,[new VbaModule("M","M",0,true,false,code,subs)]);
        var macro=MacroWorkload.Inspect(project,subs[0]);
        Check(macro.CanShard && macro.Steps==17 && !MacroWorkload.Inspect(project,subs[1]).CanShard,"AST assessment");
        var advice = WorkerRecommendation.Evaluate(small, new(8,14,800), macro);
        Check(advice.MemoryLimit==3 && advice.Select(null)==new WorkerSelection(3,3),"automatic memory recommendation");
        var selection=advice.Select(4);
        List<string> messages=[];
        var plan=BlindShardExecutor.PlanForRun(project,new("M","Drive"),selection.RequestedWorkers,messages.Add,out var steps);
        Check(steps==17 && plan.Workers==4 && messages.Count==0,"manual request clipped");
        var log=new RunReport("test","M.Drive",DateTime.Now,selection.RequestedWorkers,1E-10,selection.RecommendedWorkers)
            .Render(new RunAudit{Workers=plan.Workers},DateTime.Now,"","ok");
        Check(log.Contains("推荐 / 请求 / 实际 Worker | 3 / 4 / 4"),"manual audit");
        Check(BlindShardExecutor.PlanForRun(project,new("M","Drive"),18,messages.Add,out _).Workers==17 &&
            messages.Single().Contains("仅 17 步"),"known steps cap with explanation");
        messages.Clear();
        Check(BlindShardExecutor.PlanForRun(project,new("M","SinglePass"),4,messages.Add,out _).Workers==1 &&
            messages.Single().Contains("无法安全分片"),"unsafe macro with explanation");
        Console.WriteLine("PASS MemCap 3, recommended / requested / scheduled 3 / 4 / 4, short and unsafe macro logs");
        var b = new FormulaBook();
        foreach (string page in new[]{"Input","Out","Readout","Node","Extra"}) b.Register(page,page);
        b.Formulas[new("Node",1,1)]="0.5*A1+Input!B2";
        b.Formulas[new("Readout",1,1)]="Node!A1*2";
        b.Formulas[new("Extra",1,1)]="2+2";
        b.Analyze(default);
        var profiled = macro.WithTiers(b,project,subs[0],["Node"]);
        Check(profiled.Muted==1 && profiled.Deferred==1,"AST plus SCC reduction "+profiled);
        Console.WriteLine("PASS cached AST workload, 17 steps, 1 muted and 1 deferred");
        string path = Path.Combine(Path.GetTempPath(),Path.GetRandomFileName()+".xlsx");
        try
        {
            Create(path,0);
            var p=VbaProjectInspector.Inspect(path);
            WorkbookWorkload? snapshot=null;
            bool cycle = false;
            FormulaBook.Inspect(path,default,counted:book=>snapshot=WorkbookWorkload.Count(book,p.UncompressedXmlMB,default),
                analyzed:book=>cycle=book.Graph.Cycles.Count>0);
            Check(snapshot is {TotalFormulaCount:6, RangeAndLookupFormulaCount:3, VolatileOrHeavyFuncCount:2,
                UncompressedXmlMB:>0,HasCircularIteration:false} && cycle,"XML shared, quotes and SCC "+snapshot);
            Console.WriteLine("PASS shared formula counts, quoted text exclusion and SCC without iterate flag");
        }
        finally { File.Delete(path); }
    }

    private static void Create(string path,int rows)
    {
        using var archive=ZipFile.Open(path,ZipArchiveMode.Create);
        void Part(string name,string value)
        {
            using var text=new StreamWriter(archive.CreateEntry(name).Open());
            text.Write(value);
        }
        Part("xl/workbook.xml","<workbook><sheets><sheet name='Page' id='r1'/></sheets><calcPr iterate='"+(rows==0?0:1)+"'/></workbook>");
        Part("xl/_rels/workbook.xml.rels","<Relationships><Relationship Id='r1' Type='test/worksheet' Target='worksheets/x.xml'/></Relationships>");
        using var writer=new StreamWriter(archive.CreateEntry("xl/worksheets/x.xml", CompressionLevel.Fastest).Open());
        writer.Write("<worksheet><sheetData>");
        if (rows==0)
            writer.Write("""
                <row r="1"><c r="A1"><f t="shared" si="1">SUM(B1:D1)</f></c>
                <c r="B1"><f>INDEX(C1,1)</f></c><c r="C1"><f>IRR(D1)</f></c>
                <c r="D1"><f>0.5*D1+OFFSET(E1,1,0)</f></c><c r="E1"><f>"SUMPRODUCT(:) IRR("</f></c></row>
                <row r="2"><c r="A2"><f t="shared" si="1"/></c></row>
                """);
        for (int i=1;i<=rows;i++)
            writer.Write($"<row r='{i}'><c r='A{i}'><f>SUMPRODUCT(B{i}:D{i})</f><v>7</v></c></row>");
        writer.Write("</sheetData></worksheet>");
    }

    internal static void Measure()
    {
        string path=Path.Combine(Path.GetTempPath(),Path.GetRandomFileName()+".xlsx");
        try
        {
            Create(path,319000);
            var timer=Stopwatch.StartNew();
            var p=VbaProjectInspector.Inspect(path);
            var machine=SystemCapacity.Read();
            var initial=WorkerRecommendation.Evaluate(new(p.UncompressedXmlMB,-1,p.Iteration!.Enabled,0,0),machine);
            Console.WriteLine($"ZIP estimate {initial.Cores} workers in {timer.ElapsedMilliseconds} ms, {machine}");
            using var cts=new CancellationTokenSource();
            try
            {
                FormulaBook.Inspect(path,cts.Token,counted:b=>
                {
                    var load=WorkbookWorkload.Count(b,p.UncompressedXmlMB,cts.Token);
                    var rec=WorkerRecommendation.Evaluate(load,machine);
                    if (load.RangeAndLookupFormulaCount!=319000) throw new InvalidDataException();
                    Console.WriteLine($"PASS {timer.ElapsedMilliseconds} ms to counted profile, {rec}");
                    cts.Cancel();
                    cts.Token.ThrowIfCancellationRequested();
                });
            }
            catch(OperationCanceledException) when(cts.IsCancellationRequested) {}
        }
        finally {File.Delete(path);}
    }
}
