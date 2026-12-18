using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace ExcelTurboRunner.Core.Columnar;

internal readonly record struct ScanProgress(int Sheet,int Sheets,int Blocks,int Layers)
{
    public override string ToString() => $"正在扫描工作表 {Sheet}/{Sheets} · 已归并 {Blocks:N0} 个列块 · 拓扑分层 {Layers} 层";
}

internal sealed record ColumnarResult(ColumnStore Store, ColumnBlockDag Graph, long Milliseconds,long LoadMs);

internal sealed class StreamingColumnarLoader
{
    private ColumnStore _store=new();
    private readonly Dictionary<string,FormulaTemplate> _templates=new(StringComparer.Ordinal);
    private List<int> _strings=[];
    private readonly CancellationToken _token;
    private readonly Action<ScanProgress>? _progress;
    private readonly Stopwatch _clock=Stopwatch.StartNew();
    private long _next;
    private int _sheet,_blocks;
    private sealed class Budget { internal long Used; }
    private Budget _budget=new();
    private long _allocated;
    private long _reported;
    private readonly int _templateLimit;
    private readonly long _capacity=Math.Clamp(GC.GetGCMemoryInfo().TotalAvailableMemoryBytes/32, 25_000_000L, 250_000_000L);

    private StreamingColumnarLoader(CancellationToken token,Action<ScanProgress>? progress,int templateLimit)
        => (_token,_progress,_templateLimit)=(token,progress,templateLimit);

    internal static ColumnarResult Inspect(string path,CancellationToken token=default,Action<ScanProgress>? progress=null,
        int templateLimit=100000)
    {
        var scan=new StreamingColumnarLoader(token,progress,templateLimit);
        scan.Load(path);
        long loaded=scan._clock.ElapsedMilliseconds;
        var graph=ColumnBlockDag.Build(scan._store,token,level=>scan.Pulse(level));
        return new(scan._store,graph,scan._clock.ElapsedMilliseconds,loaded);
    }

    private void Pulse(int layers=0)
    {
        _token.ThrowIfCancellationRequested();
        if(_progress==null)return;
        long next=Volatile.Read(ref _next),now=_clock.ElapsedMilliseconds;
        if(now<next || Interlocked.CompareExchange(ref _next,now+200,next)!=next)return;
        _progress(new(_sheet,_store.SheetIds.Count,_blocks,layers));
        _token.ThrowIfCancellationRequested();
    }

    private static XmlReader Reader(Stream input) => XmlReader.Create(input,new XmlReaderSettings
    {
        DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,IgnoreComments=true,IgnoreProcessingInstructions=true
    });

    private void Load(string path)
    {
        _token.ThrowIfCancellationRequested();
        using var file=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
        using var zip=new ZipArchive(file,ZipArchiveMode.Read);
        foreach(var entry in zip.Entries)
        {
            _token.ThrowIfCancellationRequested();
            if(entry.FullName.EndsWith(".xml",StringComparison.OrdinalIgnoreCase))
                _store.UncompressedXmlMB+=entry.Length/1048576d;
        }
        ZipArchiveEntry Part(string name)=>zip.GetEntry(name)??throw new InvalidDataException($"缺少工作簿部件 {name}");
        var relations=new Dictionary<string,string>(StringComparer.Ordinal);
        string strings="xl/sharedStrings.xml";
        using(var input=Part("xl/_rels/workbook.xml.rels").Open())
        using(var x=Reader(input))
        {
            while(x.Read())
            {
                _token.ThrowIfCancellationRequested();
                if(x.NodeType!=XmlNodeType.Element || x.LocalName!="Relationship" ||
                    x.GetAttribute("TargetMode")=="External" || x.GetAttribute("Target") is not string target) continue;
                string part=Uri.UnescapeDataString(new Uri(new Uri("https://package.invalid/xl/workbook.xml"),target).AbsolutePath[1..]);
                var type=x.GetAttribute("Type");
                if(type?.EndsWith("/sharedStrings",StringComparison.Ordinal)==true)strings=part;
                if(type==null || type.EndsWith("/worksheet",StringComparison.Ordinal))
                    relations.Add(x.GetAttribute("Id")!,part);
            }
        }
        var parts=_store.Parts;
        using(var input=Part("xl/workbook.xml").Open())
        using(var x=Reader(input))
        {
            while(x.Read())
            {
                _token.ThrowIfCancellationRequested();
                if(x.NodeType!=XmlNodeType.Element)continue;
                if(x.LocalName=="workbookPr")_store.Date1904=x.GetAttribute("date1904") is "true" or "1";
                if(x.LocalName=="calcPr")
                {
                    _store.Iterate=x.GetAttribute("iterate") is "1" or "true";
                    _store.Mode=x.GetAttribute("calcMode")??"auto";
                }
                if(x.LocalName!="sheet")continue;
                string name=x.GetAttribute("name")!;
                string? id=null;
                while(x.MoveToNextAttribute()) if(x.LocalName=="id")id=x.Value;
                x.MoveToElement();
                if(id==null || !relations.TryGetValue(id,out var part))continue;
                _store.SheetIds.Add(name,parts.Count);
                parts.Add(part);
            }
        }
        if(parts.Count==0)throw new InvalidDataException("未找到可读取的工作表");
        if(zip.GetEntry(strings) is { } sst)
        {
            using var input=sst.Open();
            using var x=Reader(input);
            while(x.Read())
            {
                _token.ThrowIfCancellationRequested();
                if(x.NodeType==XmlNodeType.Element && x.LocalName=="si")
                    _strings.Add(_store.Strings.Intern(Text(x)));
            }
        }
        // All package metadata is immutable from here on. Never seek inside a
        // ZipArchive owned by another thread. Commit sheets in workbook order.
        var jobs=parts.Select((part,id)=>(id,part,size:Part(part).Length)).OrderByDescending(x=>x.size).ToArray();
        var pages=new ColumnStore[parts.Count];
        var counts=new int[parts.Count];
        var signatures=new HashSet<string>(StringComparer.Ordinal);
        var sync=new object();
        _sheet=1;
        Pulse();
        ColumnarIo.ForEach(jobs,_token,(job,ct)=>
        {
            int id=job.id;
            using var stream=ColumnarIo.Read(path);
            using var package=new ZipArchive(stream,ZipArchiveMode.Read);
            using var input=package.GetEntry(job.part)!.Open();
            var page=new StreamingColumnarLoader(ct,p=>
            {
                lock(sync)
                {
                    _blocks+=p.Blocks-counts[id];
                    counts[id]=p.Blocks;
                    Pulse();
                }
            },_templateLimit){_strings=_strings,_sheet=id+1,_budget=_budget,
                _store=new ColumnStore{Strings=_store.Strings}};
            using var compact=new SharedRowStream(input,ct,()=>page.Pulse());
            using var xml=Reader(compact);
            page.ReadSheet(xml,compact,id);
            pages[id]=page._store;
            lock(sync)
            {
                _blocks+=page._store.Blocks.Count-counts[id];
                _sheet=Math.Min(_sheet+1,parts.Count);
                foreach(var key in page._templates.Keys)
                {
                    ct.ThrowIfCancellationRequested();
                    if(signatures.Add(key) && signatures.Count>_templateLimit)throw LoadLimit("独立公式模板超限");
                }
                Pulse();
            }
        });
        foreach(var page in pages)
        {
            _token.ThrowIfCancellationRequested();
            foreach(var pair in page.Columns)_store.Columns.Add(pair.Key,pair.Value);
            _store.Blocks.AddRange(page.Blocks);
            _store.FormulaCount+=page.FormulaCount;
            _store.SharedFormulaCount+=page.SharedFormulaCount;
            _store.OriginalBlockCount+=page.OriginalBlockCount;
            if(_store.Blocks.Count>500000)throw LoadLimit("归并后列块超限");
        }
        _store.DistinctFormulaTemplateCount=signatures.Count;
    }

    private string Text(XmlReader x)
    {
        if(x.IsEmptyElement)return "";
        int depth=x.Depth,phonetic=-1;
        var text=new StringBuilder();
        while(x.Read() && x.Depth>depth)
        {
            _token.ThrowIfCancellationRequested();
            if(x.LocalName=="rPh")phonetic=x.NodeType==XmlNodeType.Element && !x.IsEmptyElement ? x.Depth : -1;
            if(phonetic<0 && x.NodeType==XmlNodeType.Element && x.LocalName=="t")text.Append(x.ReadString());
        }
        return text.ToString();
    }

    private ColumnarLimitException LoadLimit(string reason) =>
        new($"{reason} · Blocks={_blocks} · Edges=0 · HubEdges=0 · Top 3 列未建图（加载阶段）");

    private sealed record Shape(string Text,(int Start,int End,int Offset)[] Digits,FormulaTemplate Template)
    {
        internal bool Matches(string text,int row)
        {
            int pos=0,old=0;
            foreach(var (start,end,offset) in Digits)
            {
                int n=start-old;
                if(pos+n>=text.Length || !text.AsSpan(pos,n).SequenceEqual(Text.AsSpan(old,n)))return false;
                pos+=n;
                int value=0,begin=pos;
                while(pos<text.Length && char.IsAsciiDigit(text[pos]))
                {
                    if(pos-begin>6)return false;
                    value=value*10+text[pos++]-'0';
                }
                if(pos==begin || value<1 || value!=row+offset || value>FormulaLexer.MaxRow)return false;
                old=end;
            }
            return text.AsSpan(pos).SequenceEqual(Text.AsSpan(old));
        }
    }

    private FormulaTemplate Template(string formula,int row,int col,Builder builder)
    {
        if(formula.Length>32768)throw LoadLimit($"工作表 {_sheet} 第 {row} 行第 {col} 列公式长度超限");
        if(builder.Shape is { } shape && shape.Matches(formula,row))return shape.Template;
        var value=FormulaLexer.Scan(formula,row,col);
        // Only skip lexing when every byte of the previous formula matches,
        // except for explicitly identified relative row coordinates.
        var digits=new List<(int,int,int)>();
        void Add(int end,Coordinate? coordinate)
        {
            if(coordinate is not {Absolute:false} c)return;
            int start=end;
            while(start>0 && char.IsAsciiDigit(formula[start-1]))start--;
            if(start<end)digits.Add((start,end,c.Value));
        }
        foreach(var area in value.References)
        {
            var body=formula.AsSpan(area.Start,area.End-area.Start);
            int colon=body.LastIndexOf(':');
            if(colon>body.LastIndexOf('!'))
            {
                int end=area.Start+colon;
                while(end>area.Start && char.IsWhiteSpace(formula[end-1]))end--;
                Add(end,area.First.Row);
            }
            Add(area.End,area.Last.Row);
        }
        builder.Shape=new(formula,digits.ToArray(),_templates.GetValueOrDefault(value.Signature,value));
        if(_templates.TryGetValue(value.Signature,out var previous))return previous;
        if(_templates.Count>=_templateLimit)throw LoadLimit($"独立公式模板超过 {_templateLimit:N0} 个");
        _templates.Add(value.Signature,value);
        return value;
    }

    private readonly record struct Master(int Row,int Column,string Text,FormulaTemplate Template);
    private readonly record struct Run(int Start,int End,int Shared,Master Master,bool Unsupported,Master Last=default);
    private sealed class Builder
    {
        internal Shape? Shape;
        internal readonly ColumnData Data=new();
        internal readonly List<Run> Runs=[];
    }

    private void ReadSheet(XmlReader x,SharedRowStream compact,int sheet)
    {
        var columns=new Dictionary<int,Builder>();
        var masters=new Dictionary<int,Master>();
        int row=0,end=0,col=0,depth=-1;
        while(x.Read())
        {
            if(x.LocalName=="sheetData")
            {
                depth=x.NodeType==XmlNodeType.Element && !x.IsEmptyElement ? x.Depth : -1;
                continue;
            }
            if(depth<0 || x.NodeType!=XmlNodeType.Element)continue;
            if(x.LocalName=="row")
            {
                Pulse();
                row=int.TryParse(x.GetAttribute("r"),out var index)?index:end+1;
                end=compact.EndRow(row);
                col=0;
                continue;
            }
            if(x.LocalName!="c" || x.Depth!=depth+2)continue;
            _token.ThrowIfCancellationRequested();
            if(x.GetAttribute("r") is string cell)
            {
                int k=0;
                while(k<cell.Length && char.IsAsciiLetter(cell[k]))k++;
                col=FormulaLexer.Column(cell.AsSpan(0,k));
                if(col==0 || !int.TryParse(cell.AsSpan(k),out int cellRow) || cellRow!=row)
                    throw new InvalidDataException($"工作表 {sheet+1} 单元格坐标异常 {cell}");
            }
            else col++;
            if(x.IsEmptyElement)continue;
            string? type=x.GetAttribute("t"), value=null, formula=null;
            int si=-1;
            bool special=false;
            while(x.Read() && x.Depth>depth+2)
            {
                if(x.NodeType!=XmlNodeType.Element)continue;
                switch(x.LocalName)
                {
                    case "f":
                        string? kind=x.GetAttribute("t");
                        special=kind is not (null or "normal" or "shared");
                        if(kind=="shared" && (!int.TryParse(x.GetAttribute("si"),out si) || si<0))
                            throw new InvalidDataException($"工作表 {sheet+1} 共享公式缺少有效编号");
                        formula=x.IsEmptyElement ? "" : x.ReadString();
                        break;
                    case "v": value=x.IsEmptyElement ? (type=="str"?"":null) : x.ReadString();break;
                    case "is": value=Text(x);break;
                }
            }
            if(formula==null && value==null)continue;
            if(!columns.TryGetValue(col,out var builder))columns.Add(col,builder=new());
            var data=builder.Data;
            _allocated+=Math.Max(0,end-data.UsedRowCount);
            if(_allocated-_reported>=4096)
            {
                if(Interlocked.Add(ref _budget.Used,_allocated-_reported)>_capacity)
                    throw LoadLimit("稀疏列的存储空间超过内存预算");
                _reported=_allocated;
            }
            CellTag tag=CellTag.Empty;
            double number=0;
            int id=0;
            if(value!=null)
            {
                switch(type)
                {
                    case "s": tag=CellTag.String;id=_strings[int.Parse(value,CultureInfo.InvariantCulture)];break;
                    case "inlineStr":case "str":case "d":tag=CellTag.String;id=_store.Strings.Intern(value);break;
                    case "e":tag=CellTag.Error;id=_store.Strings.Intern(value);break;
                    case "b":tag=CellTag.Bool;number=value is "1" or "true"?1:0;break;
                    default:
                        if(double.TryParse(value,NumberStyles.Float,CultureInfo.InvariantCulture,out number))tag=CellTag.Number;
                        else if(value.Length!=0)throw new InvalidDataException($"工作表 {sheet+1} 第 {row} 行数值无效");
                        break;
                }
            }
            if(tag==CellTag.Empty && formula==null)continue;
            data.Write(row,end,tag,number,id);
            if(formula==null)continue;
            _store.FormulaCount+=end-row+1;
            Master master=default;
            if(si>=0)
            {
                _store.SharedFormulaCount+=end-row+1;
                if(formula.Length!=0)
                    masters.Add(si,new(row,col,formula,Template(formula,row,col,builder)));
            }
            else master=new(row,col,formula,Template(formula,row,col,builder));
            var runs=builder.Runs;
            if(runs.Count!=0 && runs[^1] is var prior && prior.End+1==row && !special && !prior.Unsupported &&
               (si>=0 ? prior.Shared==si : prior.Shared<0 && ReferenceEquals(prior.Master.Template,master.Template)))
                runs[^1]=prior with {End=end,Last=master};
            else
            {
                _store.OriginalBlockCount++;
                _blocks++;
                runs.Add(new(row,end,si,master,special));
            }
        }

        foreach(var (column,builder) in columns)
        {
            _token.ThrowIfCancellationRequested();
            builder.Data.Seal();
            _store.Columns.Add(new(sheet,column),builder.Data);
            // Shared ids describe the XML encoding only. A horizontal shared group has
            // one run in each column, but its two-dimensional offsets are master-relative.
            var runs=builder.Runs;
            if(!Ordered(runs))runs.Sort(static (a,b)=>a.Start.CompareTo(b.Start));
            FormulaBlock? pending=null;
            Origin tail=default;
            void Emit()
            {
                if(pending==null)return;
                if(_store.Blocks.Count>=500000)
                    throw LoadLimit("归并后列块超限");
                if(pending.Samples[^1].Row!=tail.Row)pending.Samples.Add(tail);
                _store.Blocks.Add(pending);
            }
            foreach(var run in runs)
            {
                _token.ThrowIfCancellationRequested();
                Master master=run.Master;
                if(run.Shared>=0 && !masters.TryGetValue(run.Shared,out master))
                    throw new InvalidDataException($"工作表 {sheet+1} 共享公式 {run.Shared} 缺少主格");
                if(pending!=null && pending.EndRow>=run.Start)
                    throw new InvalidDataException($"工作表 {sheet+1} 第 {column} 列公式行交叠");
                // Template() interns the complete normalized signature. Keep special
                // (e.g. array/data-table) regions isolated even if the text matches.
                if(pending!=null && pending.EndRow+1==run.Start && !pending.Unsupported &&
                   !run.Unsupported && ReferenceEquals(pending.Template,master.Template))
                {
                    if(pending.Samples.Count<9)
                    {
                        if(pending.Samples[^1].Row!=tail.Row)pending.Samples.Add(tail with { Boundary=true });
                        else pending.Samples[^1]=tail with { Boundary=true };
                        pending.Samples.Add(new(run.Start,master.Row,master.Column,master.Text,true));
                    }
                    tail=run.Last.Text==null?new(run.End,master.Row,master.Column,master.Text,false):
                        new(run.End,run.Last.Row,run.Last.Column,run.Last.Text,false);
                    pending=pending with { EndRow=run.End };
                    _blocks--;
                    continue;
                }
                Emit();
                pending=new(sheet,column,run.Start,run.End,master.Row,master.Text,master.Column,master.Template)
                    { Unsupported=run.Unsupported || master.Text.Length==0 };
                pending.Samples.Add(new(run.Start,master.Row,master.Column,master.Text,false));
                tail=run.Last.Text==null?new(run.End,master.Row,master.Column,master.Text,false):
                        new(run.End,run.Last.Row,run.Last.Column,run.Last.Text,false);
            }
            Emit();
        }

        static bool Ordered(List<Run> list)
        {
            for(int i=1;i<list.Count;i++)if(list[i-1].Start>list[i].Start)return false;
            return true;
        }
    }
}
