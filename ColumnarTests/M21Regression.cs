#if COLUMNAR_TEST
using ExcelTurboRunner.Core.Engine;
using System.IO.Compression;
using System.Xml;

namespace ExcelTurboRunner.Core.Columnar;

internal static class M21Regression
{
    private static void Check(bool ok,string name)
    {
        if(!ok)throw new InvalidDataException(name);
    }

    internal static void Large(string path,bool fragmented)
    {
        var scan=StreamingColumnarLoader.Inspect(path);
        Program.Report(scan);
        var s=scan.Store;
        var g=scan.Graph;
        Check(s.FormulaCount==20_000_000 && s.SharedFormulaCount==s.FormulaCount &&
              s.OriginalBlockCount==1563*200 && s.Blocks.Count==(fragmented?398:200),"64-row run count");
        Check(s.Blocks.Count(b=>b.StartRow==1 && b.EndRow==100000)==(fragmented?198:200),"homogeneous columns");
        Check(g.IsDag && g.Layers.SelectMany(x=>x).Order().SequenceEqual(Enumerable.Range(0,s.Blocks.Count)),"virtual node escaped");
        if(fragmented)
        {
            Check(g.HubCount==2 && g.HubEdges==500 && g.EdgeCount==500,"unexpected dense graph");
            Check(g.InputsFor(s.Blocks.FindIndex(b=>b.ColIndex==3),default).Count==200,"exact fallback");
        }
        Console.WriteLine("PASS 100000 x 200 independent si every 64 rows, "+(fragmented?"100 heterogeneous groups per input column":"all homogeneous"));
    }

    internal static void Caches(string path)
    {
        var s=StreamingColumnarLoader.Inspect(path).Store;
        Check(s.FormulaCount==20_000_000 && s.OriginalBlockCount==312600,"missing caches");
        for(int c=0;c<200;c++)
        {
            var d=s.Columns[new(0,c+1)];
            for(int r=0;r<100000;r++)
            {
                int part=(r/64)*100/1563;
                int expected=c switch { 0=>1+part,1=>1024+part,2=>1024*1024,3=>1024,_=>1+part+c };
                if(d.Tags[r]!=(byte)CellTag.Number || d.Numbers[r]!=expected)
                    throw new InvalidDataException($"cell {r+1},{c+1}: {d.Numbers[r]} vs {expected}");
            }
        }
        Console.WriteLine("PASS all 20000000 new caches, shared ranges retained");
    }

    internal static void Run()
    {
        Regression.Small();
        var folder=Directory.CreateTempSubdirectory();
        try
        {
            var path=Path.Combine(folder.FullName,"matrix.xlsx");
            Fixture.Create(path,[("Grid",w=>w.Write("""
                <row r="1"><c r="A1"><v>4</v></c><c r="B1"><f t="shared" si="1" ref="B1:C2">A1+1</f></c><c r="C1"><f t="shared" si="1"/></c></row>
                <row r="2"><c r="A2"><v>5</v></c><c r="B2"><f t="shared" si="1"/></c><c r="C2"><f t="shared" si="1"/></c></row>
                <row r="3"><c r="A3"><v>6</v></c><c r="B3"><f t="shared" si="55" ref="B3:C4">A3+1</f></c><c r="C3"><f t="shared" si="55"/></c></row>
                <row r="4"><c r="A4"><v>7</v></c><c r="B4"><f t="shared" si="55"/></c><c r="C4"><f t="shared" si="55"/></c></row>
                <row r="5"><c r="A5"><v>8</v></c><c r="B5"><f>A5+1</f></c><c r="C5"><f>B5+1</f></c></row>
                <row r="7"><c r="B7"><f>A7+1</f></c></row>
                """))]);
            var scan=StreamingColumnarLoader.Inspect(path);
            Check(scan.Store.OriginalBlockCount==7 && scan.Store.Blocks.Count==3,"2D mixed and gap");
            using(var engine=new VectorizedExecutor(scan,path,default,Console.WriteLine))engine.Run(4,_=>{});
            var outPath=Path.Combine(folder.FullName,"output.xlsx");
            StreamingXlsxWriter.Write(path,outPath,scan.Store,default,_=>{});
            CompareStructure(path,outPath);
            var result=StreamingColumnarLoader.Inspect(outPath).Store;
            Check(result.Columns[new(0,3)].Numbers.SequenceEqual([6d,7,8,9,10]),"cross-si offsets");
            Console.WriteLine("PASS horizontal and vertical shifts, adjacent plain formulas and empty gap");

            ColumnBlockDag Graph(string first,string second)
            {
                var file=Path.Combine(folder.FullName,Guid.NewGuid()+".xlsx");
                Fixture.Create(file,[("X",w=>w.Write($"""
                    <row r="1"><c r="A1"><f>{first}</f></c><c r="B1"><f>{second}</f></c></row>
                    <row r="2"><c r="B2"><f>1</f></c></row>
                    <row r="3"><c r="B3"><f>2</f></c></row>
                    """))]);
                return StreamingColumnarLoader.Inspect(file).Graph;
            }
            var g=Graph("SUM(B2:B3)","A1");
            Check(g.RefinedComponents==1 && g.IsDag && g.Layers.Count==3 && g.InputsFor(0,default).Count==2,"partial hub false SCC");
            Check(Graph("SUM(B:B)","A1").Cycles.Single().Length==2,"true hub cycle");
            Check(Graph("IF(FALSE,SUM(B1:B2),0)","A1").ConditionalCycles==1,"guarded partial hub");
            Check(Graph("1","SUM(B2:B3)").IsDag,"same-column summary");
            Check(!Graph("1","B1").IsDag,"explicit self reference");
            Console.WriteLine("PASS hub refinement, conditional and mandatory cycles, same-column intervals");
            Dense();
            var advice=ColumnarInspection.Recommend(new WorkbookWorkload(1800,1_000_000,false,0,0),new(8,16,4096));
            Check(advice.Cores==8 && !advice.Reason.Contains("进程") && advice.Select(10).RequestedWorkers==10,"thread budget");
            Console.WriteLine("PASS "+advice.Reason);
        }
        finally {folder.Delete(true);}
    }

    private static void Dense()
    {
        var s=new ColumnStore();
        s.SheetIds.Add("Test",0);
        const int n=2500;
        for(int c=1;c<=2;c++)
        for(int r=1;r<=n;r++)
        {
            var formula=c==1?r.ToString():"SUM(A:A)+"+r;
            s.Blocks.Add(new(0,c,r,r,r,formula,c,FormulaLexer.Scan(formula,r,c)));
        }
        var g=ColumnBlockDag.Build(s,default);
        Check(g.HubCount==1 && g.EdgeCount==2*n && g.HubEdges==2*n && g.IsDag,"dense whole-column");
        Console.WriteLine($"PASS dense {n} x {n} reduced to {g.EdgeCount} edges");
        try{ColumnBlockDag.Build(s,default,edgeLimit:n+1);throw new Exception("edge limit missed");}
        catch(ColumnarLimitException e)
        {
            Check(new[]{"Blocks=","Edges=","HubEdges=","Top 3","Test!"}.All(e.Message.Contains),"edge diagnostics");
            Console.WriteLine("PASS intentionally lowered budget "+e.Message);
        }
    }

    internal static void CompareStructure(string source,string result)
    {
        using var original=ZipFile.OpenRead(source);
        using var output=ZipFile.OpenRead(result);
        long formulas=0,shared=0;
        foreach(var sheet in original.Entries.Where(e=>e.FullName.StartsWith("xl/worksheets/") && e.FullName.EndsWith(".xml")))
        {
            using var a=sheet.Open();
            using var b=output.GetEntry(sheet.FullName)!.Open();
            using var x=XmlReader.Create(a);
            using var y=XmlReader.Create(b);
            static bool Next(XmlReader reader)
            {
                while(reader.Read())
                    if(reader.NodeType==XmlNodeType.Element && reader.NamespaceURI=="http://schemas.openxmlformats.org/spreadsheetml/2006/main" &&
                       reader.LocalName is "c" or "f")return true;
                return false;
            }
            while(Next(x))
            {
                Check(Next(y) && x.LocalName==y.LocalName,"cell or formula missing");
                if(x.LocalName=="c")
                {
                    Check(x.GetAttribute("r")==y.GetAttribute("r") && x.GetAttribute("s")==y.GetAttribute("s"),"address/style");
                    continue;
                }
                formulas++;
                if(x.GetAttribute("t")=="shared")shared++;
                Check(x.AttributeCount==y.AttributeCount,"formula attributes");
                for(int i=0;i<x.AttributeCount;i++)
                {
                    x.MoveToAttribute(i);
                    Check(x.Value==y.GetAttribute(x.Name),"attribute");
                }
                x.MoveToElement();
                Check(x.ReadString()==y.ReadString(),"formula");
            }
            Check(!Next(y),"extra cells");
        }
        Console.WriteLine($"PASS source addresses, styles and formula XML, formulas={formulas} shared={shared}");
    }
}
#endif
