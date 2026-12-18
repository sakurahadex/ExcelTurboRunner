using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;
using static ExcelTurboRunner.Core.Solver.FormulaReferenceParser;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal sealed record ExcelError(string Code);
internal sealed record TableBand(string Sheet,int First,int Last,int[] Columns)
{
    internal int KeepThrough => First+9;
    internal int Count => Last-First+1;
}
internal sealed class FormulaStats
{
    internal string Scenario = "";
    internal int Total, Direct, Indexes, Indirect, Offset, Clips, Fallback, Stripped, Slices;
    internal string OutputCalculation = "未确认";
    internal string AuditLocation = "";
    internal int RefreshedSheets;
    internal Dictionary<string,long> Times { get; } = [];
    internal string Summary => $"公式 {Total} 格 · 内存直算 {Direct} 格 · 索引 {Indexes} 个 · Excel 补算 {Fallback} 格 · 瘦身 {Stripped} 格";
}

internal sealed class FormulaBook
{
    internal readonly Dictionary<string,string> Parts = new(StringComparer.OrdinalIgnoreCase);
    internal readonly Dictionary<string,string> Sheets = new(StringComparer.OrdinalIgnoreCase);
    internal readonly Dictionary<(string Sheet,string Name),string> Names = [];
    internal readonly Dictionary<CellId,string> Formulas = [];
    internal readonly Dictionary<CellId,object> Values = [];
    internal readonly Dictionary<string,int> Last = [];
    internal readonly Dictionary<string,int> Width = [];
    internal readonly Dictionary<string,TableBand> Bands = [];
    internal readonly HashSet<CellId> Special = [];
    internal readonly Dictionary<CellId,(string? Row,string Col)> Inputs=[];
    internal readonly Dictionary<CellId,string> TableRefs = [];
    internal readonly Dictionary<CellId,string> Shared = [];
    internal readonly Dictionary<string,(CellId Cell,string Text)> Masters = [];
    internal readonly Dictionary<string,Template> Templates = [];
    internal readonly List<string> Diagnostics = [];
    internal FormulaGraph Graph = null!;
    internal string Mode = "auto";
    internal string ActiveSheet = "";
    internal int OriginalMaxIterations = 100;
    internal double OriginalMaxChange = 0.001;
    internal bool Iterate, Date1904, HasArrays, Sensitive;
    internal int WholeColumns;
    internal void Register(string name,string part)
    {
        Sheets[name]=name;
        Parts[name]=part;
        Last[name]=Width[name]=1;
    }
    internal void Record(CellId id)
    {
        Last[id.Sheet]=Math.Max(Last[id.Sheet],id.Row);
        Width[id.Sheet]=Math.Max(Width[id.Sheet],id.Column);
    }
    internal static FormulaBook Read(string path,CancellationToken token,bool scan=false,Action<string>? progress=null,
        Action<FormulaBook>? counted=null) =>
        WorkbookSource.Read(path,source=>
        {
            var version=WorkbookVersion.From(source);
            var book=new FormulaBook();
            using var zip=new ZipArchive(source,ZipArchiveMode.Read,true);
            Stream Open(string part)=>zip.GetEntry(part)?.Open() ?? throw new InvalidDataException($"工作簿缺少 {part}");
            using var workbook=Open("xl/workbook.xml");
            using var rels=Open("xl/_rels/workbook.xml.rels");
            var xml=XElement.Load(workbook);
            var ns=xml.Name.Namespace;
            var calc=xml.Element(ns+"calcPr");
            book.Mode=(string?)calc?.Attribute("calcMode") ?? "auto";
            book.OriginalMaxIterations=(int?)calc?.Attribute("iterateCount") ?? 100;
            book.OriginalMaxChange=(double?)calc?.Attribute("iterateDelta") ?? 0.001;
            book.Iterate=(bool?)calc?.Attribute("iterate") ?? false;
            book.Date1904=(bool?)xml.Element(ns+"workbookPr")?.Attribute("date1904") ?? false;
            book.Sensitive=(bool?)calc?.Attribute("fullPrecision")==false;
            var sheets=xml.Element(ns+"sheets")!.Elements().ToArray();
            int tab = (int?)xml.Element(ns+"bookViews")?.Element(ns+"workbookView")?.Attribute("activeTab") ?? 0;
            if ((uint)tab < sheets.Length) book.ActiveSheet = (string?)sheets[tab].Attribute("name") ?? "";
            var targets=XElement.Load(rels).Elements().Where(r=>((string?)r.Attribute("Type"))?.EndsWith("/worksheet")==true)
                .ToDictionary(r=>(string)r.Attribute("Id")!,r=>(string)r.Attribute("Target")!);
            foreach(var def in xml.Descendants(ns+"definedName"))
            {
                string scope=def.Attribute("localSheetId") is XAttribute a ? (string)sheets[(int)a].Attribute("name")! : "";
                book.Names[(scope,((string)def.Attribute("name")!).ToUpperInvariant())]=def.Value;
            }
            List<string> strings=[];
            if(!scan && zip.GetEntry("xl/sharedStrings.xml") is {} entry)
            {
                using var input=entry.Open();
                using var reader=XmlReader.Create(input);
                while(reader.Read()) if(reader.NodeType==XmlNodeType.Element && reader.LocalName=="si")
                    strings.Add(ReadText(reader));
            }
            foreach(var sheet in sheets)
            {
                string name=(string)sheet.Attribute("name")!;
                string id=sheet.Attributes().Single(a=>a.Name.LocalName=="id").Value;
                if(!targets.TryGetValue(id,out var target)) continue;
                string part=Uri.UnescapeDataString(new Uri(new Uri("http://package/xl/workbook.xml"),target).AbsolutePath.TrimStart('/'));
                book.Register(name,part);
                using var input=Open(part);
                using var r=XmlReader.Create(input);
                int row=0,col=0;
                CellId cell=default;
                string? type=null;
                while(r.Read())
                {
                    if(r.NodeType!=XmlNodeType.Element || r.NamespaceURI!=ns.NamespaceName) continue;
                    switch(r.LocalName)
                    {
                        case "row":
                            token.ThrowIfCancellationRequested();
                            row=int.TryParse(r.GetAttribute("r"),out int n)?n:row+1;col=0; break;
                        case "c":
                            if(r.GetAttribute("r") is string address) (row,col)=Coordinates(address); else col++;
                            cell=new(name,row,col);
                            type=r.GetAttribute("t");
                            break;
                        case "f":
                            book.Record(cell);
                            string? kind=r.GetAttribute("t");
                            string? si=kind=="shared"? name+"\0"+r.GetAttribute("si"):null;
                            if(kind is "array" or "dataTable")
                            {
                                book.HasArrays=true;
                                book.Special.Add(cell);
                                if(kind=="dataTable" && r.GetAttribute("r1") is string driver)
                                {
                                    if(r.GetAttribute("dt2D") is "1" or "true" && r.GetAttribute("r2") is string second)
                                        book.Inputs[cell]=(driver,second);
                                    else if(r.GetAttribute("dtr") is not ("1" or "true"))book.Inputs[cell]=(null,driver);
                                }
                                if(r.GetAttribute("ref") is string area)
                                {
                                    book.TableRefs[cell]=area;
                                    var (endRow,endCol)=Coordinates(area.Split(':')[^1]);
                                    book.Record(new(name,endRow,endCol));
                                }
                            }
                            string text=r.ReadString();
                            if(si!=null)
                            {
                                book.Shared[cell]=si;
                                if(text.Length>0)
                                {
                                    book.Masters[si]=(cell,text);
                                    book.Templates[si]=new Template(text);
                                }
                            }
                            book.Formulas[cell]=text;
                            break;
                        case "is" when !scan:
                            book.Values[cell]=ReadText(r); book.Record(cell); break;
                        case "v" when scan: book.Record(cell); break;
                        case "v" when !scan && !book.Formulas.ContainsKey(cell):
                            string v=r.ReadString();
                            if(v.Length==0) break;
                            book.Record(cell);
                            book.Values[cell]=type switch
                            {
                                "s"=>strings[int.Parse(v,CultureInfo.InvariantCulture)],
                                "b"=>v=="1","e"=>new ExcelError(v),"str"=>v,
                                "d"=>DateTime.Parse(v,CultureInfo.InvariantCulture).ToOADate()-(book.Date1904?1462:0),
                                _=>double.Parse(v,CultureInfo.InvariantCulture)
                            };
                            break;
                    }
                }
            }
            progress?.Invoke($"工作簿离线公式体检摘要\n\n工作表  {book.Sheets.Count}    公式格  {book.Formulas.Count:N0}    共享公式格  {book.Shared.Count:N0}\ncalcMode  {book.Mode}    iterate  {(book.Iterate?1:0)}\n\n正在检查跨表引用、同构明细与循环依赖…");
            counted?.Invoke(book);
            var options=new ParallelOptions{CancellationToken=token,MaxDegreeOfParallelism=Math.Min(12,Environment.ProcessorCount)};
            foreach(var batch in book.Shared.Chunk(16384))
            {
                string[] expanded=new string[batch.Length];
                Parallel.For(0,batch.Length,options,i=>
                {
                    var (cell,si)=batch[i];
                    if(!book.Masters.TryGetValue(si,out var master))
                    {
                        expanded[i]="";
                        lock(book.Diagnostics)book.Diagnostics.Add($"共享公式缺少主格 · 表索引 {Array.IndexOf(book.Sheets.Keys.ToArray(),cell.Sheet)+1} · {cell.Address} · 公式长度 0");
                        book.Sensitive=true;
                        return;
                    }
                    var (origin,formula)=master;
                    expanded[i]=cell==origin ? formula : TranslateTemplate(book.Templates[si],cell.Row-origin.Row,cell.Column-origin.Column);
                });
                for(int i=0;i<batch.Length;i++)book.Formulas[batch[i].Key]=expanded[i];
            }
            version.Check(source);
            book.Analyze(token);
            return book;
        },token);

    private static string ReadText(XmlReader reader)
    {
        using var sub=reader.ReadSubtree();
        var s=new System.Text.StringBuilder();
        while(sub.Read()) if(sub.NodeType==XmlNodeType.Element && sub.LocalName=="t" && sub.Depth<=2) s.Append(sub.ReadString());
        return s.ToString();
    }

    internal void Analyze(CancellationToken token)
    {
        foreach(var sheet in Formulas.Keys.GroupBy(c=>c.Sheet))
        {
            var groups=sheet.GroupBy(c=>c.Row).OrderBy(g=>g.Key).ToArray();
            var first=groups.First();
            var columns=first.Select(c=>c.Column).Order().ToArray();
            if(groups.Length<=1000||groups[^1].Key-first.Key+1!=groups.Length||sheet.Any(Special.Contains))continue;
            var options=new ParallelOptions{CancellationToken=token,MaxDegreeOfParallelism=Math.Min(12,Environment.ProcessorCount)};
            var uniform=Parallel.For(1,groups.Length,options,(i,state)=>
            {
                if(groups[i].Count()!=columns.Length){state.Stop();return;}
                foreach(int col in columns)
                {
                    var origin=new CellId(sheet.Key,first.Key,col);
                    var cell=new CellId(sheet.Key,first.Key+i,col);
                    if(Shared.TryGetValue(cell,out string? si)&&Shared.GetValueOrDefault(origin)==si)continue;
                    if(!Formulas.TryGetValue(cell,out string? value)||value!=TranslateShared(Formulas[origin],i,0))
                    {state.Stop();return;}
                }
            });
            if(uniform.IsCompleted) Bands[sheet.Key]=new(sheet.Key,first.Key,groups[^1].Key,columns);
        }
        Graph=FormulaGraph.Build(Formulas,Sheets.Keys,Names,token,Shared,Masters,Templates);
        Sensitive |= Graph.Sensitive;
        Diagnostics.AddRange(Graph.Diagnostics);
        WholeColumns=Graph.WholeColumns;
    }

    internal static string Inspect(string path,CancellationToken token,Action<string>? progress=null,
        Action<FormulaBook>? counted=null, Action<FormulaBook>? analyzed=null)
    {
        var clock=Stopwatch.StartNew();
        string note="";
        var b=Path.GetExtension(path).Equals(".xlsb",StringComparison.OrdinalIgnoreCase)
            ? BinaryInspection.Scan(path,token,out note,counted):Read(path,token,true,progress,counted);
        analyzed?.Invoke(b);
        if(b.Diagnostics.Count>0)note+="\n解析降级 "+b.Diagnostics.Count+" 格\n"+string.Join("\n",b.Diagnostics.Take(5));
        var bands=string.Join("\n",b.Bands.Values.Select(t=>$"  {t.Sheet}  ·  {t.Count:N0} 行 × {b.Width[t.Sheet]} 列"));
        return $"工作簿离线公式体检摘要     {clock.ElapsedMilliseconds} ms\n\n工作表  {b.Sheets.Count}    公式格  {b.Formulas.Count:N0}    共享公式格  {b.Shared.Count:N0}\n"+
            $"INDIRECT / OFFSET  {b.Graph.DynamicCells.Count:N0}    整列引用  {b.WholeColumns:N0}\n静态候选环路  {b.Graph.Cycles.Count:N0}    calcMode  {b.Mode}    iterate  {(b.Iterate?1:0)}\n\n"+
            "超过 1,000 行的同构表\n"+(bands==""?"  无":bands)+note;
    }
}
