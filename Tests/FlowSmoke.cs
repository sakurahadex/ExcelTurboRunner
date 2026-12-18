using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.FormulaTurbo;
internal static class FlowSmoke
{
    internal static void Run()
    {
        static void Check(bool condition,string error)
        {
            if(!condition)throw new InvalidOperationException(error);
        }
        const string source="""
            Sub Batch()
              Dim a As Long, b As Long
              page = ActiveSheet.Name
              x = "Alpha"
              y = "Beta"
              leftRange = "D1"
              rightRange = "B2:C4"
              a = 1
              b = 0
              For tick = 1 To 23
                Calculate
                Sheets(x).Range(leftRange).Offset(a, 0).Value = Range("First").Value
                a = a + 1
                Worksheets(y).Range(rightRange).Offset(b, 0).Value2 = Range("Second").Value2
                b = b + Range("WidthKey").Value
              Next tick
              Sheets(page).Activate
            End Sub
            """;
        var book=new FormulaBook();
        foreach(string name in new[]{"Alpha","Beta","Entry"})book.Register(name,name);
        book.Names[("","FIRST")]="=Entry!$A$1";
        book.Names[("","SECOND")]="=Entry!$B$1:$C$3";
        book.Names[("","WIDTHKEY")]="=Entry!$D$1";
        var target=new MacroTarget("ModuleOne","Batch");
        (ShardPlan Plan,MacroSheetAccess Access) Analyze(string code,string? host=null)
        {
            var (_,subs)=VbaProjectInspector.Analyze(code,target.Module,true,false);
            subs.Single().ButtonHost=host;
            var project=new VbaProject(936,[new VbaModule(target.Module,target.Module,0,true,false,code,subs)]);
            return (BlindShardExecutor.PlanForRun(project,target,4,_=>{},out _),
                MacroSheetAccess.Analyze(project,target,book,"Entry"));
        }
        var inputs=Analyze(source).Access;
        var graph=ExcelTurboRunner.Core.Solver.FormulaGraph.Build(new()
        {
            [new("Unused",1,1)]="=1+2", [new("Entry",1,1)]="=Upstream!A1", [new("Upstream",1,1)]="=5"
        },["Alpha","Beta","Entry","Unused","Upstream"],new(),default);
        Check(FrozenSheets.Select(graph,inputs,new Dictionary<string,bool>()).SetEquals(["Unused"]),"Preserve indirect predecessors");
        var opaque=ExcelTurboRunner.Core.Solver.FormulaGraph.Build(new()
        {
            [new("Unused",1,1)]="=INDIRECT(A2)", [new("Entry",1,1)]="=2"
        },["Alpha","Beta","Entry","Unused","Upstream"],new(),default);
        Check(FrozenSheets.Select(opaque,inputs,new Dictionary<string,bool>{{"Unused",false}}).Count==0,"Opaque reference pruned");
        var staticError=ExcelTurboRunner.Core.Solver.FormulaGraph.Build(new()
        {
            [new("Unused",1,1)]="=IFERROR(Entry!#REF!,0)", [new("Entry",1,1)]="=2"
        },["Alpha","Beta","Entry","Unused","Upstream"],new(),default);
        Check(FrozenSheets.Select(staticError,inputs,new Dictionary<string,bool>{{"Unused",false}}).SetEquals(["Unused"]),"Static error is not a dynamic reference");
        var toggled=Analyze(source.Replace("Next tick","Sheets(\"Unused\").EnableCalculation = True\nNext tick")).Access;
        Check(FrozenSheets.Select(graph,toggled,new Dictionary<string,bool>{{"Unused",false}}).Count==0,"Late switch");
        using var inputXml=new MemoryStream(System.Text.Encoding.UTF8.GetBytes("""
            <worksheet xmlns="urn:test"><sheetData><row><c s="5"><f t="shared" si="1">1+1</f><v>2</v></c><c><f t="shared" si="1"/><v>0</v></c></row></sheetData></worksheet>
            """));
        using var outputXml=new MemoryStream();
        Check(FrozenSheets.Freeze(inputXml,outputXml,default)==2,"shared family");
        outputXml.Position=0;
        var xml=XDocument.Load(outputXml);
        XNamespace ns="urn:test";
        Check(!xml.Descendants(ns+"f").Any() && xml.Descendants(ns+"v").Select(v=>v.Value).SequenceEqual(["2","0"])
            && (string?)xml.Descendants(ns+"c").First().Attribute("s")=="5","Preserve zero, cache and style");
        foreach(string view in new[]{"Application.Goto page","Sheets(page).Activate","Worksheets(page).Select","Application.Goto Sheets(page).Range(\"D1\")"})
        {
            var (plan,access)=Analyze(source.Replace("Sheets(page).Activate",view));
            Check(plan.Workers==4 && plan.OutputCount==2 && plan.Buffered,"Dual gate "+plan.Reason);
            Check(access.SkipReason==null && access.Writes.SetEquals(["Alpha","Beta"]) &&
                access.Reads.Contains("Entry"),$"Flow {access.SkipReason} {string.Join(",",access.Writes)}");
        }
        string read=source.Replace("Sheets(x).Range(leftRange)","Sheets(page).Range(leftRange)");
        var unknown=Analyze(read);
        Check(unknown.Plan.Workers==1 && unknown.Plan.Reason!.Contains("第 3 行"),"Missing active source "+unknown.Plan.Reason);
        var bound=Analyze(read,"Alpha");
        Check(bound.Plan.Workers==4 && bound.Access.ButtonHost=="Alpha" && bound.Access.Writes.Contains("Alpha"),"Host resolution "+bound.Access.SkipReason);
        var dynamic=Analyze(source.Replace("    Calculate","    x = Range(\"D1\").Value\n    Calculate"));
        Check(dynamic.Plan.Workers==1 && dynamic.Plan.Reason!.Contains("第 13 行"),"Reassignment "+dynamic.Plan.Reason);
        var state=Analyze(source.Replace("    Calculate","    runningTotal = runningTotal + tick\n    Calculate"));
        Check(state.Plan.Workers==1 && state.Plan.Reason!.Contains("第 11 行") && state.Plan.Reason.Contains("runningTotal"),"Cross-step state "+state.Plan.Reason);
        var captured=new OffsetOutputs();
        var serial=new WorkbookDelta{["Alpha"]=[],["Beta"]=[]};
        var merged=new WorkbookDelta();
        var shards=Enumerable.Range(0,4).Select(_=>new OffsetOutputs()).ToArray();
        int[] offsets=new int[4];
        int at=0;
        for(int i=1;i<=23;i++)
        {
            int w=(i-1)%4,d=i%3+1;
            int local=(i-1)/4+1;
            shards[w].Capture(i,1,"Alpha",1,4,local,local+1,(double)i);
            serial["Alpha"][new(1+i,4)]=(double)i;
            object?[,] data={{0d,i},{null,i+1},{"",i+2}};
            shards[w].Capture(i,2,"Beta",2,2,offsets[w],offsets[w]+d,data);
            for(int row=0;row<3;row++)
            for(int col=0;col<2;col++)serial["Beta"][new(2+at+row,2+col)]=data[row,col] is "" ? null : data[row,col];
            offsets[w]+=d;
            at+=d;
        }
        foreach(var shard in shards.Reverse())captured.Accept(shard);
        captured.Replay(merged,2,23,4,default,Console.WriteLine);
        foreach(var (sheet,cells) in serial)
            Check(merged[sheet].Count==cells.Count && cells.All(p=>merged[sheet].TryGetValue(p.Key,out var v)&&Equals(p.Value,v)),"Mismatch "+sheet);
        var known=new CalculationProgress(4,20).Display(3,2,TimeSpan.FromSeconds(6));
        var estimated=new CalculationProgress(4,null).Display(3,2,TimeSpan.FromSeconds(6));
        Check(known.Percent==15 && known.Text.Contains("3 / 20") && estimated.Percent==null &&
            estimated.Text.Contains("s/步") && !estimated.Text.Contains('%'),"Progress units");
        Console.WriteLine("PASS procedure data flow, button host, blockers, dual variable-height replay and honest progress");
    }

    internal static async Task CompareLive()
    {
        const string fixture="""
            Public Sub CompareBatch()
              Dim page As String, x As String, y As String, leftRange As String, rightRange As String
              Dim a As Long, b As Long, tick As Long
              page = ActiveSheet.Name
              x = "Data"
              y = "Result"
              leftRange = "R1"
              rightRange = "E2:F4"
              a = 1
              b = 0
              For tick = 1 To 23
                Range("A1") = tick
                Range("A2") = (tick Mod 3) + 1
                Range("G2:H4") = tick
                Calculate
                Application.Calculate
                Sheets(x).Range(leftRange).Offset(a, 0).Value = Range("B1").Value
                a = a + 1
                Worksheets(y).Range(rightRange).Offset(b, 0).Value2 = Range("G2:H4").Value2
                b = b + Range("A2").Value
              Next tick
              Sheets(page).Activate
            End Sub
            """;
        var folder=Directory.CreateTempSubdirectory("dual-shard-");
        try
        {
            var source=Path.Combine(folder.FullName,"synthetic.xlsm");
            using(var sta=new StaComThread())await sta.InvokeAsync(()=>EngineSmoke.CreateFixture(source,extra:fixture));
            var expected=new Dictionary<string,double>();
            int offset=2;
            for(int i=1;i<=23;i++)
            {
                expected["1:R"+(1+i)]=i*i;
                for(int j=0;j<3;j++)
                    foreach(var c in "EF")expected["2:"+c+(offset+j)]=i;
                offset+=i%3+1;
            }
            foreach(int n in new[]{1,4})
            {
                await using var pool=new ExcelWorkerPool(n,Console.WriteLine);
                var path=await pool.RunAsync(source,new MacroTarget("Model","CompareBatch"));
                if(pool.Audit.Workers!=n || pool.Audit.Progress.Sum()!=23 || !pool.Audit.Errors.IsEmpty)
                    throw new InvalidDataException("Incorrect worker or step count");
                using var zip=ZipFile.OpenRead(path);
                int verified=0;
                foreach(var p in new[]{1,2})
                {
                    using var stream=zip.GetEntry($"xl/worksheets/sheet{p}.xml")!.Open();
                    var doc=XElement.Load(stream);
                    var ns=doc.Name.Namespace;
                    foreach(var cell in doc.Descendants(ns+"c"))
                    {
                        string addr=p+":"+(string?)cell.Attribute("r");
                        if(!expected.TryGetValue(addr,out var value))continue;
                        if((double?)cell.Element(ns+"v")!=value)throw new InvalidDataException(addr);
                        verified++;
                    }
                }
                if(verified!=expected.Count)throw new InvalidDataException("Missing cells");
                Console.WriteLine($"PASS {n} workers: {verified} cells from two tabs, 23 completed iterations, 46 Calculate calls");
            }
        }
        finally { folder.Delete(true); }
    }

    internal static void Diagnose(string path,string module,string name)
    {
        var project=VbaProjectInspector.Inspect(path);
        var sub=project.RunnableMacros.Single(m=>m.ModuleName==module&&m.Name==name);
        var target=new MacroTarget(module,name,true,FoldCalculate:true);
        var plan=BlindShardExecutor.PlanForRun(project,target,4,Console.WriteLine,out var steps);
        Console.WriteLine($"Host={sub.ButtonHost}, Workers={plan.Workers} Outputs={plan.OutputCount} Reason={plan.Reason} Steps={steps}");
        var book=FormulaBook.Read(path,default);
        var a=MacroSheetAccess.Analyze(project,target,book,book.ActiveSheet);
        Console.WriteLine($"Access={a.SkipReason} R={string.Join(",",a.Reads)} W={string.Join(",",a.Writes)}");
        var switches=VbaHotPatcher.CalculationSwitches(project,target);
        Console.WriteLine($"Sensitive={book.Graph.Sensitive} Diagnostics={book.Graph.Diagnostics.Count} {book.Graph.Diagnostics.FirstOrDefault()}");
        foreach(var sw in switches)
            if(book.Graph.InputsBySheet.TryGetValue(sw.Key,out var info))
                Console.WriteLine($"Switch {sw.Key}: enabled={sw.Value}, opaque={info.Opaque}");
        var frozen=FrozenSheets.Select(book.Graph,a,switches);
        Console.WriteLine($"Frozen={frozen.Count} switchesLater={a.ChangesCalculationLater}");
        if (frozen.Count > 0)
        {
            string temp=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".xlsm");
            try { Console.WriteLine("Removed="+FrozenSheets.Copy(path,temp,frozen,default)); }
            finally { File.Delete(temp); }
        }
        var load=WorkbookWorkload.Count(book,project.UncompressedXmlMB,default);
        var candidates=book.Graph.Cycles.SelectMany(c=>c).Select(c=>c.Cell.Sheet).Distinct().ToArray();
        Console.WriteLine("candidate="+string.Join(",",candidates));
        Console.WriteLine(WorkerRecommendation.Evaluate(load,SystemCapacity.Read(),MacroWorkload.Inspect(project,sub).WithTiers(book,project,sub,candidates),true));
        foreach(var (page,input) in book.Graph.InputsBySheet)
            Console.WriteLine($"{page} unknown={input.Unknown} formulas={input.FormulaCount} upstream={string.Join(",",input.Parents)}");
        var tier=RequiredSheets.SplitBySheet(book.Graph,a,candidates);
        Console.WriteLine($"Muted={string.Join(",",tier.Tier0.Keys)} reason={tier.SkipReason}");
    }
}
