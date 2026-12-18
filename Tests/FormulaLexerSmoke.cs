using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Security;
using System.Text.RegularExpressions;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

internal static class FormulaLexerSmoke
{
    private static void Check(bool ok,string reason)
    {
        if(!ok)throw new InvalidDataException(reason);
    }

    internal static void Offline()
    {
        const string fragment = """INDIRECT("'"&$N32&"'!"&O$4&":"&O$4)""";
        string nested="$N32";
        for(int i=0;i<6;i++)nested=fragment.Replace("$N32",nested);
        string chain="SUMIFS("+string.Join(",",Enumerable.Repeat(fragment,6))+ ",1)";
        string stress=chain+"+"+nested+"+LEN(\""+new string('\'',12)+new string('x',71)+"\"\"'Ghost'!A7\")+'A''B'!C2";
        string file=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".xlsx");
        int timeouts=0;
        void Watch(object? _,System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs e)
        {
            if(e.Exception is RegexMatchTimeoutException)Interlocked.Increment(ref timeouts);
        }
        AppDomain.CurrentDomain.FirstChanceException+=Watch;
        try
        {
            using(var zip=ZipFile.Open(file,ZipArchiveMode.Create))
            {
                void Part(string path,string xml)
                {
                    using var output=new StreamWriter(zip.CreateEntry(path).Open());
                    output.Write(xml);
                }
                Part("xl/workbook.xml","<workbook><sheets><sheet name='First' id='r1'/><sheet name=\"A'B\" id='r2'/></sheets></workbook>");
                Part("xl/_rels/workbook.xml.rels","<Relationships><Relationship Id='r1' Type='test/worksheet' Target='a.xml'/><Relationship Id='r2' Type='test/worksheet' Target='b.xml'/></Relationships>");
                Part("xl/b.xml","<worksheet><sheetData><row r='2'><c r='C2'><f>2</f></c></row></sheetData></worksheet>");
                using var page=new StreamWriter(zip.CreateEntry("xl/a.xml").Open());
                page.Write("<worksheet><sheetData>");
                var escaped=SecurityElement.Escape(stress);
                for(int i=1;i<=4096;i++)
                {
                    string f=i<=2048?"<f>"+escaped+"</f>":i==2049?"<f t='shared' si='1'>"+escaped+"</f>":"<f t='shared' si='1'/>";
                    page.Write($"<row r='{i}'><c r='A{i}'>{f}</c></row>");
                }
                page.Write("<row r='4097'><c r='A4097'><f>\"unterminated</f></c></row></sheetData></worksheet>");
            }
            var sw=Stopwatch.StartNew();
            var project=VbaProjectInspector.Inspect(file);
            WorkbookWorkload? profile=null;
            string report=FormulaBook.Inspect(file,default,counted:b=>profile=WorkbookWorkload.Count(b,project.UncompressedXmlMB,default),
                analyzed:b=>
                {
                    Check(b.Graph.InputsBySheet["First"].Parents.SetEquals(["A'B"]) && b.Graph.DynamicCells.Count==4096,"graph edges");
                    Check(b.Diagnostics.Count==1 && b.Diagnostics[0].Contains("表索引 1") && b.Diagnostics[0].Contains("公式长度"),"cell isolation");
                    Check(b.Graph.Edges[new("First",2049,1)].Contains(new("A'B",2,3)) &&
                        !b.Graph.Edges[new("First",2050,1)].Contains(new("A'B",2,3)),"translated child");
                });
            sw.Stop();
            var references=FormulaReferenceParser.References(stress).ToArray();
            Check(references.Count(x=>x.Sheet!=null)==1 && references.Single(x=>x.Sheet!=null).Sheet=="A'B" &&
                references.Count(x=>x.Dynamic)==12 && references.All(x=>x.Area!="A7"),"literal leak");
            Check(profile is {VolatileOrHeavyFuncCount:4096,RangeAndLookupFormulaCount:0} && report.Contains("解析降级"),"shared profile");
            Check(FormulaReferenceParser.TranslateShared(fragment,1,1)==fragment.Replace("$N32","$N33").Replace("O$4","P$4"),"shared shift");
            Check(FormulaReferenceParser.References("'A''B'!$XFD:$XFD").Single().Area=="$XFD:$XFD","boundary");
            Console.WriteLine($"PASS 4096 formulas, 12 quotes, 71 chars, 6 nested INDIRECT, false sheets=0, timeouts={timeouts}, preview={sw.ElapsedMilliseconds} ms");
            Check(timeouts==0,"timeout");
        }
        finally
        {
            AppDomain.CurrentDomain.FirstChanceException-=Watch;
            File.Delete(file);
        }
        var b=new FormulaBook();
        b.Register("Data","a");b.Register("Result","b");
        void Set(string sheet,int row,int col,object value)
        {
            CellId id=new(sheet,row,col);
            b.Record(id);
            if(value is string s && s.StartsWith('='))b.Formulas[id]=s[1..];else b.Values[id]=value;
        }
        Set("Data",1,1,202105d); Set("Data",2,1,"202105");
        Set("Data",1,2,4d);Set("Data",2,2,8d);
        Set("Data",1,3,"q");Set("Data",2,3,"Q");
        Set("Data",1,4,"=1/0");
        Set("Data",1,5,"=Result!B1+3");
        Set("Result",1,2,"=1+1");
        Set("Result",1,3,"=\"Da\"&\"ta\"");
        Set("Result",1,4,"=\"E\"");
        (string Formula,object Answer)[] tests=[
            ("SUMIFS(Data!B:B,Data!A:A,202105,Data!C:C,\"Q\")",12d),
            ("AVERAGEIFS(Data!B:B,Data!A:A,\"202105\")",6d),
            ("COUNTIFS(Data!A:A,202105)",2d),
            ("MATCH(\"202105\",Data!A:A,0)",2d),
            ("VLOOKUP(202105,Data!A:B,2,FALSE)",4d),
            ("VLOOKUP(\"202105\",Data!A:B,2,FALSE)",8d),
            ("MATCH(\"202105\",Data!A1:A1,0)",new ExcelError("#N/A")),
            ("IFERROR(INDIRECT(\"'Missing'!X:X\"),7)",7d),
            ("SUM(INDIRECT(\"'\"&C1&\"'!\"&D1&\":\"&D1))",5d),
            ("OFFSET(Data!A1,0,4)",5d),
            ("_xlfn.AGGREGATE(9,6,Data!B1:B2,Data!D1,Data!E1)",17d),
            ("AGGREGATE(1,6,Data!B1:B2,Data!D1)",6d),
            ("AGGREGATE(2,6,Data!B1:B2,Data!D1)",2d),
            ("AGGREGATE(4,6,Data!B1:B2,Data!D1)",8d),
            ("AGGREGATE(5,6,Data!B1:B2,Data!D1)",4d),
            ("YEAR(\"2020-03-21\")+MONTH(\"2020/03/21\")+DAY(\"2020-03-21\")",2044d),
            ("DATEDIF(\"2020/03/21\",\"2021-03-21\",\"Y\")",1d),
            ("MAX(\"2020/03/21\",MIN(TEXT(DATE(2020,3,22),\"YYYY-MM-DD\"),\"2020/03/23\"))",new DateTime(2020,3,22).ToOADate()),
            ("N(\"202105\")+VALUE(\"17\")+N(TRUE)",18d),
            ("IFERROR(1/0,\"ok\")","ok")];
        for(int i=0;i<tests.Length;i++)Set("Result",i+1,1,"="+tests[i].Formula);
        for(int i=2;i<=1100;i++)Set("Data",i,6,"=OFFSET(B"+i+",0,0)+1");
        Set("Result",1,6,"=Result!F2");Set("Result",2,6,"=Result!F1");
        b.Analyze(default);
        foreach(int workers in new[]{1,8})
        {
            var stats=new FormulaStats();
            var map=new MemoryCalculator(b).Compute(workers,stats,default);
            for(int i=0;i<tests.Length;i++)
            {
                object? got=map.GetValueOrDefault(new("Result",i+1,1));
                Check(Equals(got,tests[i].Answer),tests[i].Formula+" got "+got);
            }
            Check(map.Count==b.Formulas.Count-2 && stats.Offset==1100 && stats.Indirect==2 && stats.Clips>0,"isolated SCC or counters");
        }
        Console.WriteLine("PASS split DAG, delayed reads, isolated cycle, typed indexes, AGGREGATE, OFFSET and date coercion");
    }
}
