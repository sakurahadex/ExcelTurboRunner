using System.Diagnostics;

namespace ExcelTurboRunner.Core.Columnar;

internal static class M3Regression
{
    private static void Require(bool ok,string reason)
    {
        if(!ok)throw new InvalidDataException(reason);
    }

    internal static void Run()
    {
        var dir=Directory.CreateTempSubdirectory();
        string path=Path.Combine(dir.FullName,"fixture.xlsx");
        string output=Path.Combine(dir.FullName,"out.xlsx");
        try
        {
            DateTime sample = new(2026,4,17,19,35,42);
            foreach(var (format,expected) in new[]{("hh:mm","19:35"),("yyyy-mm-dd hh:mm:ss","2026-04-17 19:35:42"),
                ("mm/dd","04/17"),("mm:ss","35:42"),("HH:MM","19:35"),("h:mm AM/PM","7:35 PM")})
                Require(VectorizedExecutor.FormatDateTime(sample,format)==expected,format);
            bool killed=false;
            Require(!MicroFallbackEvaluator.AwaitShutdown(new TaskCompletionSource().Task,10,()=>killed=true) && killed,"hung COM");
            Require(MicroFallbackEvaluator.AwaitShutdown(Task.CompletedTask,100,()=>throw new Exception()),"normal COM");
            string locked=Path.Combine(dir.FullName,"locked.part"), other=Path.Combine(dir.FullName,"other.part");
            using(var handle=File.Create(locked))
            {
                File.WriteAllText(other,"part");
                ParallelPackage.Cleanup([locked,other]);
                Require(File.Exists(locked) && !File.Exists(other),"independent cleanup");
            }
            File.Delete(locked);
            Console.WriteLine("PASS Excel date/time, hung COM deadline, isolated part cleanup");
            static void Rows(TextWriter w)
            {
                for(int row=1;row<=8192;row++)
                {
                    string x=((row-1)%4) switch
                    {
                        0=>"><v>0</v>",1=>" t=\"str\"><v/>",2=>" t=\"str\"><v>0</v>",_=>" t=\"e\"><v>#N/A</v>"
                    };
                    int si=(row-1)/64;
                    string f=row%64==1?$"<f t=\"shared\" si=\"{si}\" ref=\"F{row}:F{row+63}\">B{row}+3</f>":$"<f t=\"shared\" si=\"{si}\"/>";
                    w.Write($"<row r=\"{row}\"><c r=\"A{row}\"{x}</c><c r=\"B{row}\"><v>{row}</v></c>"+
                        $"<c r=\"C{row}\"><f>MATCH(B{row},B:B,0)+1</f></c><c r=\"D{row}\"><f>MATCH(B{row},B:B,0)+2</f></c>"+
                        $"<c r=\"E{row}\"><f>A{row}</f></c><c r=\"F{row}\">{f}</c></row>");
                }
            }
            Fixture.Create(path,[("p",Rows),("q",Rows)]);
            var scan=StreamingColumnarLoader.Inspect(path);
            using var executor=new VectorizedExecutor(scan,path,default,Console.WriteLine);
            executor.Run(4,_=>{});
            Require(executor.LiveBuffers==0 && scan.Graph.CseLastUse.Values.SelectMany(x=>x).All(x=>x.Data.Length==0),"live CSE buffers");
            Require(executor.CseBlocks==2 && executor.CseSaved==16384 && executor.Joins==16384,"shared MATCH count");
            Require(executor.Compressed.Count==2 && executor.DictionarySaved==16376,"typed tuple count");
            var samples=SamplingTruthVerifier.Verify(scan,executor,default,Console.WriteLine);
            Require(new[]{64,65,128,129}.All(row=>samples.Any(s=>s.Source.Row==row&&s.Source.Boundary)),"missing seams");
            var col=scan.Store.Columns[new(0,6)];
            col.Numbers[64]+=1;
            try{SamplingTruthVerifier.Verify(scan,executor,default,_=>{});throw new Exception("missed drift");}
            catch(InvalidDataException ex) when(ex.Message.Contains("F65")&&ex.Message.Contains("模板")){}
            col.Numbers[64]-=1;
            StreamingXlsxWriter.Write(path,output,scan.Store,default,_=>{});
            M21Regression.CompareStructure(path,output);
            var result=StreamingColumnarLoader.Inspect(output).Store;
            for(int sheet=0;sheet<2;sheet++)
            for(int r=0;r<8192;r++)
            {
                var d=result.Columns[new(sheet,5)];
                var tag=(CellTag)d.Tags[r];
                Require((r%4) switch{
                    0=>tag==CellTag.Number&&d.Numbers[r]==0,
                    1=>tag==CellTag.String&&result.Strings[d.StringOrErrorIds[r]]=="",
                    2=>tag==CellTag.String&&result.Strings[d.StringOrErrorIds[r]]=="0",
                    _=>tag==CellTag.Error&&result.Strings[d.StringOrErrorIds[r]]=="#N/A"
                },"scatter type mismatch");
                for(int c=3;c<=4;c++)Require(result.Columns[new(sheet,c)].Numbers[r]==r+c-1,"wrong MATCH");
                Require(result.Columns[new(sheet,6)].Numbers[r]==r+4,"shared offset mismatch");
            }
            Console.WriteLine("PASS CSE reuse + release, typed scatter, shared seams and injected drift");
            foreach(bool writing in new[]{false,true})
            {
                using var stop=new CancellationTokenSource();
                var clock=new Stopwatch();
                void Abort(){lock(clock){if(clock.IsRunning)return;clock.Start();stop.Cancel();}}
                try
                {
                    if(writing)StreamingXlsxWriter.Write(path,output+".partial",scan.Store,stop.Token,_=>Abort());
                    else
                    {
                        using var timer=new Timer(_=>Abort(),null,10,Timeout.Infinite);
                        StreamingColumnarLoader.Inspect(path,stop.Token);
                    }
                    throw new Exception("cancellation ignored");
                }
                catch(OperationCanceledException) when(stop.IsCancellationRequested){}
                using var handle=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.None);
                Require(dir.GetFiles().Length==2,"leaked temp parts");
                clock.Stop();
                Console.WriteLine($"PASS {(writing?"write":"read")} cancellation through exclusive reopen {clock.Elapsed.TotalMilliseconds:F2} ms");
                Require(clock.Elapsed.TotalMilliseconds<50,"cancel timeout");
            }
        }
        finally{dir.Delete(true);}
    }
}
