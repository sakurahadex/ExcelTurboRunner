using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using System.Globalization;
using System.Security.Cryptography;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

internal static class FormulaAudit
{
    private static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
    private static string Encode(object o)=>o switch
    {
        ExcelError e=>"e"+e.Code,string s=>"s"+s,bool b=>"b"+(b?"1":"0"),
        double d=>"n"+d.ToString("R",Inv),_=>throw new InvalidDataException()
    };
    private static void Compare(Dictionary<CellId,object> map,Dictionary<CellId,string> native,FormulaBook book,bool strict)
    {
        int errors=0;
        double worst=0;
        var groups=new Dictionary<string,int>();
        foreach(var (id,value) in map)
        {
            string expected=native[id],got=Encode(value);
            if(expected==got)continue;
            if(expected[0]=='n' && got[0]=='n')
            {
                double delta=Math.Abs(double.Parse(expected[1..],Inv)-double.Parse(got[1..],Inv));
                if(delta==0)continue;
                worst=Math.Max(worst,delta);
            }
            if(errors++<12)Console.WriteLine($"diff {id} {got} vs {expected} {book.Formulas[id][..Math.Min(100,book.Formulas[id].Length)]}");
            string key=id.Sheet+"."+FormulaReferenceParser.ColumnName(id.Column);
            groups[key]=groups.GetValueOrDefault(key)+1;
        }
        Console.WriteLine($"checked={map.Count} errors={errors} maxDiff={worst:R} missing={native.Count-map.Count} "+string.Join(",",groups.OrderByDescending(x=>x.Value).Take(8)));
        if(strict && (errors!=0 || native.Count!=map.Count))throw new InvalidDataException("Value2 mismatch");
    }
    internal static async Task Run(string path,string mode,string dest)
    {
        var dir=Directory.CreateDirectory(Path.GetFullPath(dest));
        string source=Path.Combine(dir.FullName,"Source.xlsx");
        string truth=Path.Combine(dir.FullName,"Value2.dat");
        if(mode=="native")WorkbookSource.CreateSnapshot(path,source,null,default);
        byte[] hash=SHA256.HashData(File.ReadAllBytes(source));
        int timeouts=0;
        AppDomain.CurrentDomain.FirstChanceException+=(_,e)=>{if(e.Exception is System.Text.RegularExpressions.RegexMatchTimeoutException)Interlocked.Increment(ref timeouts);};
        var watch=Stopwatch.StartNew();
        var profile=VbaProjectInspector.Inspect(source);
        Console.WriteLine(FormulaBook.Inspect(source,default,counted:b=>WorkbookWorkload.Count(b,profile.UncompressedXmlMB,default)));
        Console.WriteLine($"preview={watch.ElapsedMilliseconds} ms timeouts={timeouts}");
        var m=FormulaBook.Read(source,default);
        var missingSheets=m.Formulas.Values.SelectMany(s=>FormulaLexer.Scan(s)).Where(t=>t.Sheet!=null && !m.Sheets.ContainsKey(t.Sheet))
            .Select(t=>t.Sheet).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        Console.WriteLine($"unresolved static sheet names={missingSheets.Length}, diagnostics={m.Diagnostics.Count}");
        if(missingSheets.Any(name=>name!.Contains('&')))throw new InvalidDataException("phantom sheet qualifier");
        Console.WriteLine("sheets="+m.Sheets.Count+" graphParents="+m.Graph.InputsBySheet.Values.SelectMany(v=>v.Parents).Distinct().Count()+" sensitive="+m.Sensitive);
        if(mode=="native")
        {
            using var sta=new StaComThread();
            await sta.InvokeAsync(()=> FormulaSmoke.Excel((instance,com)=>
            {
                dynamic app=instance;
                dynamic wb=com.Keep(com.Keep(app.Workbooks).Open(source,UpdateLinks:0,ReadOnly:true,AddToMru:false));
                try
                {
                    app.CalculateFullRebuild();
                    if(app.CalculationState!=0)throw new InvalidOperationException("calculation not done");
                    var cells=NativeBlocks.Fetch((object)wb,m.Formulas.Keys,default);
                    using var output=new BinaryWriter(File.Create(truth));
                    output.Write(hash);
                    foreach(var (id,o) in cells){output.Write(id.Sheet);output.Write(id.Row);output.Write(id.Column);output.Write(Encode(o));}
                    Console.WriteLine($"Excel CalculateFullRebuild Value2={cells.Count}");
                }finally{wb.Close(false);}
            }));
            return;
        }
        Dictionary<CellId,string> expected=[];
        using(var r=new BinaryReader(File.OpenRead(truth)))
        {
            if(!r.ReadBytes(32).SequenceEqual(hash))throw new InvalidDataException("snapshot mismatch");
            while(r.BaseStream.Position<r.BaseStream.Length)expected.Add(new(r.ReadString(),r.ReadInt32(),r.ReadInt32()),r.ReadString());
        }
        if(mode=="memory")
        {
            var stats=new FormulaStats();
            var solved=new MemoryCalculator(m).Compute(8,stats,default);
            Console.WriteLine($"memory={solved.Count} indirect={stats.Indirect} offset={stats.Offset} trim={stats.Clips} indexes={stats.Indexes}");
            Compare(solved,expected,m,false);
            foreach(var g in m.Formulas.Keys.Where(k=>!solved.ContainsKey(k)).GroupBy(k=>k.Sheet))
            {
                var ready=g.Where(k=>m.Graph.Edges[k].All(d=>d.Column==0||solved.ContainsKey(d))).ToArray();
                Console.WriteLine($"{g.Key} missed={g.Count()} ready={ready.Length}");
                foreach(var id in ready.Concat(g).DistinctBy(k=>k.Column).Take(5))Console.WriteLine($" {id} {m.Formulas[id][..Math.Min(150,m.Formulas[id].Length)]} expected {expected[id]}");
                foreach(var id in g.Where(m.Graph.DynamicCells.Contains).Take(1))Console.WriteLine($" Dynamic {id} {m.Formulas[id][..Math.Min(100,m.Formulas[id].Length)]} expected {expected[id]}");
            }
            return;
        }
        await using var pool=new ExcelWorkerPool(8,Console.WriteLine);
        string file=await pool.RunAsync(source,new MacroTarget("","",FormulaOnly:true,Optimize:true,Iteration:new(false,100,1E-10)));
        var metrics=pool.Audit.Formula;
        Console.WriteLine($"{metrics.Summary} indirect={metrics.Indirect} offset={metrics.Offset} trim={metrics.Clips} timeouts={timeouts} total={watch.ElapsedMilliseconds} ms");
        Dictionary<CellId,object> saved=[];
        using var zip=ZipFile.OpenRead(file);
        foreach(var (sheet,part) in m.Parts)
        {
            using var input=zip.GetEntry(part)!.Open();
            var xml=XElement.Load(input);
            var ns=xml.Name.Namespace;
            foreach(var c in xml.Descendants(ns+"c").Where(c=>c.Element(ns+"f")!=null))
            {
                var (row,col)=FormulaReferenceParser.Coordinates((string)c.Attribute("r")!);
                string v=c.Element(ns+"v")!.Value;
                saved.Add(new(sheet,row,col),(string?)c.Attribute("t") switch{"b"=>v=="1","e"=>new ExcelError(v),"str"=>v,_=>double.Parse(v,Inv)});
            }
        }
        Compare(saved,expected,m,true);
        if(timeouts!=0 || !SHA256.HashData(File.ReadAllBytes(source)).SequenceEqual(hash))throw new InvalidDataException();
    }
}
