using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Solver;
using static ExcelTurboRunner.Core.Solver.FormulaReferenceParser;

namespace ExcelTurboRunner.Core.FormulaTurbo;

internal static partial class UnifiedResultWriter
{
    internal static void SaveXml(string template,string destination,FormulaBook? book,
        Dictionary<CellId,object>? results,bool thin,FormulaStats stats,CancellationToken token)
    {
        using var source=ZipFile.OpenRead(template);
        using var output=ZipFile.Open(destination,ZipArchiveMode.Create);
        var names=book?.Parts.ToDictionary(p=>p.Value,p=>p.Key);
        foreach(var part in source.Entries)
        {
            token.ThrowIfCancellationRequested();
            string path=part.FullName;
            if(path=="xl/calcChain.xml")continue;
            using var input=part.Open();
            using var stream=output.CreateEntry(path,CompressionLevel.Fastest).Open();
            if(path is "xl/_rels/workbook.xml.rels" or "[Content_Types].xml")
            {
                var root=XElement.Load(input,LoadOptions.PreserveWhitespace);
                root.Elements().Where(e=>(string?)e.Attribute("PartName")=="/xl/calcChain.xml"||
                    ((string?)e.Attribute("Type"))?.EndsWith("/calcChain")==true).Remove();
                root.Save(stream,SaveOptions.DisableFormatting);
            }
            else if(names!=null && names.TryGetValue(path,out var sheet))
                Sheet(input,stream,sheet,book!,results!,thin,stats,token);
            else input.CopyTo(stream);
        }
    }
    private static void Sheet(Stream input,Stream output,string sheet,FormulaBook book,Dictionary<CellId,object> results,
        bool thin,FormulaStats stats,CancellationToken token)
    {
        using var reader=XmlReader.Create(input);
        using var writer=XmlWriter.Create(output,new XmlWriterSettings {NewLineHandling=NewLineHandling.Entitize});
        var band=thin?book.Bands.GetValueOrDefault(sheet):null;
        if(band!=null && book.Shared.Any(p=>p.Key.Sheet==sheet && p.Key.Row<=band.KeepThrough &&
           book.Masters[p.Value].Cell.Row>band.KeepThrough))band=null;
        int row=0,col=0;
        reader.MoveToContent();
        string ns=reader.NamespaceURI;
        while(!reader.EOF)
        {
            if(reader.NodeType==XmlNodeType.Element && reader.NamespaceURI==ns)
            {
                if(reader.LocalName=="row")
                {
                    token.ThrowIfCancellationRequested();
                    row=int.TryParse(reader.GetAttribute("r"),out var r)?r:row+1;
                    col=0;
                }
                if(reader.LocalName=="c")
                {
                    if(reader.GetAttribute("r") is string address)(row,col)=Coordinates(address);else col++;
                    CellId id=new(sheet,row,col);
                    if(results.TryGetValue(id,out var value))
                    {
                        var cell=(XElement)XNode.ReadFrom(reader);
                        XNamespace xn=ns;
                        var f=cell.Element(xn+"f");
                        if(f!=null&&band!=null)
                        {
                            if(row>band.KeepThrough){f.Remove();stats.Stripped++;}
                            else if((string?)f.Attribute("t")=="shared" && (string?)f.Attribute("ref") is string rect)
                            {
                                var ends=rect.Split(':');
                                var (end,c)=Coordinates(ends[^1]);
                                if(end>band.KeepThrough)f.SetAttributeValue("ref",ends[0]+":"+ColumnName(c)+band.KeepThrough);
                            }
                        }
                        var (type,text)=value switch
                        {
                            double d=>("n",d.ToString("G17",CultureInfo.InvariantCulture)),
                            string s=>("str",s),bool b=>("b",b?"1":"0"),ExcelError e=>("e",e.Code),
                            _=>throw new InvalidDataException($"无法保存 {id} 的结果类型")
                        };
                        cell.SetAttributeValue("t",type);
                        cell.Element(xn+"is")?.Remove();
                        var v=cell.Element(xn+"v");
                        if(v==null)
                        {
                            v=new XElement(xn+"v");
                            if(cell.Element(xn+"extLst") is {} ext)ext.AddBeforeSelf(v);else cell.Add(v);
                        }
                        v.Value=text;
                        cell.WriteTo(writer);
                        continue;
                    }
                    if(book.Formulas.ContainsKey(id))throw new InvalidDataException($"缺少公式缓存 {id}");
                }
            }
            if(reader.NodeType==XmlNodeType.Element)
            {
                writer.WriteStartElement(reader.Prefix,reader.LocalName,reader.NamespaceURI);
                writer.WriteAttributes(reader,false);
                if(reader.IsEmptyElement)writer.WriteEndElement();
            }
            else if(reader.NodeType==XmlNodeType.EndElement) writer.WriteFullEndElement();
            else {writer.WriteNode(reader,false);continue;}
            reader.Read();
        }
    }
}
