using System.Diagnostics;
using System.Security;
using ExcelTurboRunner.Core.Contracts;

namespace ExcelTurboRunner.Core.Columnar;

internal static class M2Regression
{
    private static void Check(bool ok,string reason)
    {
        if(!ok)throw new InvalidDataException(reason);
    }

    private static string Get(ColumnStore store,int col,int row=1)
    {
        var c=store.Columns[new(0,col)];
        int i=row-1;
        var tag=(CellTag)c.Tags[i];
        return tag switch
        {
            CellTag.String=>"s"+store.Strings[c.StringOrErrorIds[i]],
            CellTag.Error=>store.Strings[c.StringOrErrorIds[i]],
            CellTag.Bool=>c.Numbers[i]==1?"TRUE":"FALSE",
            CellTag.Number=>c.Numbers[i].ToString("R",System.Globalization.CultureInfo.InvariantCulture),
            _=>"empty"
        };
    }
    private static string Formula(int i,string formula)=>$"<c r=\"{VectorizedExecutor.Letters(i)}1\"><f>{SecurityElement.Escape(formula)}</f><v>-4321</v></c>";
    public static async Task Small(bool cold)
    {
        var dir=Directory.CreateTempSubdirectory("ColumnarM2");
        try
        {
            string src=Path.Combine(dir.FullName,"in.xlsx");
            (string Expression,string Answer)[] cases=cold?[("2+7","9"),("SQRT(A1)","3"),("B1+4","7")]:
            [
                ("SUMIFS(Data!B:B,Data!A:A,202105)","7"),("AVERAGEIFS(Data!B:B,Data!A:A,\"202105\")","3.5"),
                ("COUNTIFS(Data!A:A,\"a*\",Data!B:B,\">4\")","2"),("SUMIFS(Data!B:B,Data!A:A,\"Ab?\",Data!B:B,\"<>6\")","5"),
                ("MATCH(202105,Data!A2:A4,0)","#N/A"),("MATCH(\"202105\",Data!A:A,0)","2"),
                ("VLOOKUP(\"aBc\",Data!A:B,2,FALSE)","5"),("INDEX(Data!B:B,MATCH(202105,Data!A:A,0))","3"),
                ("IFERROR(INDIRECT(\"'Bad'!A1\"),7)","7"),("OFFSET(A1,0,1)","3.5"),
                ("IF(FALSE,L1,3)","3"),("K1+1","4"),("SUMIFS(Data!B:B,Data!A:A,#N/A)","0"),
                ("AGGREGATE(1,6,Data!B1:B2,1/0,5)","4"),("_xlfn.AGGREGATE(2,6,Data!B1:B2,#REF!)","2"),
                ("AGGREGATE(4,6,Data!B:B,9)","9"),("AGGREGATE(5,6,Data!B:B,1/0)","3"),("AGGREGATE(9,6,3,4,5,1/0)","12"),
                ("YEAR(MIN(\"2024/03/01\",\"2023-01-02\"))","2023"),("MONTH(MAX(\"2024/03/01\",\"2023-01-02\"))","3"),
                ("DAY(\"2024-02-29\")","29"),("DATEDIF(\"2022-02-03\",\"2024/02/01\",\"Y\")","1"),
                ("TEXT(VALUE(\"2024-03-01\"),\"YYYY/MM/DD\")","s2024/03/01"),("N(TRUE)+N(\"21\")","1"),
                ("IF(AND(NOT(FALSE),OR(0,1)),LEFT(\"ABCDE\",1)&MID(\"abc\",2,1)&RIGHT(\"xy\",1),\"!\")","sAby"),
                ("INT(-2.1)+ROUND(ABS(-4.5),0)","2"),("LEN(\"AB\"&Data!A6)+Data!A6","2"),
                ("1/0","#DIV/0!"),("IFERROR(#VALUE!,\"\")","s"),("COUNTIFS(Data!B1:B4,\"<=4\")","2"),
                ("COUNTIFS(Data!B1:B4,\">=4\",Data!B1:B4,\"<6\")","2"),("SUM(Data!B:B)","18"),
                ("MATCH(\"AbC\",Data!A:A,0)=3","TRUE"),("INDIRECT(\"Data!B2\")","4"),
                ("ROUND(1.005,2)","1.01"),("ROUND(-2.675,2)","-2.68")
            ];
            Fixture.Create(src,[("Out",w=>{
                w.Write("<row r=\"1\">");
                for(int i=0;i<cases.Length;i++)w.Write(Formula(i+1,cases[i].Expression));
                w.Write("</row>");
            }),("Data",w=>w.Write("""
                <row r="1"><c r="A1"><v>202105</v></c><c r="B1"><v>3</v></c></row>
                <row r="2"><c r="A2" t="str"><v>202105</v></c><c r="B2"><v>4</v></c></row>
                <row r="3"><c r="A3" t="str"><v>ABC</v></c><c r="B3"><v>5</v></c></row>
                <row r="4"><c r="A4" t="str"><v>abd</v></c><c r="B4"><v>6</v></c></row>
                """))]);
            await using IWorkbookEngine engine=new ColumnarWorkbookEngine();
            engine.Log+=Console.WriteLine;
            var result=await engine.ExecuteAsync(new(src,4),default);
            var store=StreamingColumnarLoader.Inspect(result.Output).Store;
            for(int i=0;i<cases.Length;i++)
            {
                string actual=Get(store,i+1);
                Check(cases[i].Answer==actual,$"{cases[i]} actual {actual}");
            }
            int expected=cold?1:0;
            Check(result.Metrics!.FallbackBlocks==expected && result.Metrics.FallbackCells==expected &&
                result.Metrics.ExcelProcesses==expected,"unplanned fallback");
            Console.WriteLine($"PASS {cases.Length} formulas, fallback blocks={expected}");
            if(cold)return;
            string cycle=Path.Combine(dir.FullName,"cycle.xlsx"),noFile=Path.Combine(dir.FullName,"invalid.xlsx");
            Fixture.Create(cycle,[("Cycle",w=>w.Write("<row r=\"1\">"+Formula(1,"IF(TRUE,B1,1)")+Formula(2,"A1")+"</row>"))]);
            try{await engine.ExecuteAsync(new(cycle,4,Output:noFile),default);throw new Exception("cycle missed");}
            catch(InvalidDataException ex) when(ex.Message.Contains("实际循环")){}
            Check(!File.Exists(noFile),"cycle file leaked");
            Console.WriteLine("PASS real cycle blocked, no stale output");
        }
        finally {dir.Delete(true);}
    }

    public static void Generate(string file)
    {
        const int n=100000;
        Fixture.Create(file,[("Scan",w=>
        {
            string[] formulas=[
                "SUMIFS(Src!B:B,Src!A:A,A1)",
                "INDEX(Src!B:B,MATCH(A1,Src!A:A,0))",
                """SUMIFS(INDIRECT("'"&B1&"'!B:B"),INDIRECT("'"&B1&"'!A:A"),A1)""",
                "OFFSET(C1,0,1)+E1",
                """IFERROR(INDIRECT("'Missing'!B"&A1),A1)"""
            ];
            for(int row=1;row<=n;row++)
            {
                w.Write($"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c><c r=\"B{row}\" t=\"str\"><v>Src</v></c>");
                for(int i=0;i<formulas.Length;i++)
                {
                    var col=VectorizedExecutor.Letters(i+3);
                    w.Write($"<c r=\"{col}{row}\"><f t=\"shared\" si=\"{i}\"");
                    if(row==1)w.Write($" ref=\"{col}1:{col}{n}\">{SecurityElement.Escape(formulas[i])}</f>");
                    else w.Write("/>");
                    w.Write($"<v>{-row}</v></c>");
                }
                w.Write("</row>");
            }
        }),("Src",w=>{
            for(int r=1;r<=n;r++)w.Write($"<row r=\"{r}\"><c r=\"A{r}\"><v>{r}</v></c><c r=\"B{r}\"><v>{r*2}</v></c></row>");
        })]);
    }

    public static async Task Stress(string path)
    {
        await using var engine=new ColumnarWorkbookEngine();
        engine.Log+=Console.WriteLine;
        var result=await engine.ExecuteAsync(new(path,8),default);
        var m=result.Metrics!;
        Console.WriteLine(m);
        Check(m.ExcelProcesses==0 && m.Templates==5 && m.Indexes==2 && m.Chunks==125 && m.Formulas==500000 &&
            m.Offsets==100000 && m.Resolved==200000 && m.Missing==100000 && m.GroupHits==200000 && m.JoinHits==100000,"stress metrics");
        var store=StreamingColumnarLoader.Inspect(result.Output).Store;
        for(int col=3;col<=7;col++)
        for(int row=1;row<=100000;row++)
        {
            var c=store.Columns[new(0,col)];
            if(c.Tags[row-1]!=(byte)CellTag.Number || c.Numbers[row-1]!=row*(col==6?4:col==7?1:2))
                throw new Exception($"bad result at {row},{col}");
        }
        Console.WriteLine($"PASS 500000 fresh caches in {result.Output}");
    }

    public static async Task Cancel(string path)
    {
        foreach(string phase in new[]{"扫描工作表","列块求值","流式写入"})
        {
            using var stop=new CancellationTokenSource();
            await using var engine=new ColumnarWorkbookEngine();
            var timer=new Stopwatch();
            var folder=Directory.CreateTempSubdirectory();
            try
            {
                engine.Progress+=p=>{
                    if(!timer.IsRunning && p.Phase.Contains(phase)){timer.Start();stop.Cancel();}
                };
                try
                {
                    await engine.ExecuteAsync(new(path,8,Output:Path.Combine(folder.FullName,"cancel.xlsx")),stop.Token);
                    throw new Exception("cancel did not reach "+phase);
                }
                catch(OperationCanceledException) when(stop.IsCancellationRequested){}
                using var probe=File.Open(path,FileMode.Open,FileAccess.ReadWrite,FileShare.None);
                Check(!folder.GetFiles().Any(),"partial output");
                Console.WriteLine($"PASS {phase} Cancel -> exclusive reopen {timer.Elapsed.TotalMilliseconds:F2} ms");
                Check(timer.ElapsedMilliseconds<500,"cancel time");
            }
            finally {folder.Delete(true);}
        }
    }
}
