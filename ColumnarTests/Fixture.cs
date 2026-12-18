#if COLUMNAR_TEST
using System.IO.Compression;
using System.Text;
using System.Security;

namespace ExcelTurboRunner.Core.Columnar;

internal static class Fixture
{
    private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
    public static void Create(string file, (string Name,Action<TextWriter> Rows)[] sheets,string? strings=null)
    {
        using var zip = ZipFile.Open(file,ZipArchiveMode.Create);
        StreamWriter Writer(string part) => new(zip.CreateEntry(part, CompressionLevel.Fastest).Open(),new UTF8Encoding(false),131072);
        void Write(string part,string xml) { using var w=Writer(part);w.Write(xml); }
        string Entry(string part,string kind) => $"<Override PartName=\"/xl/{part}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.{kind}+xml\"/>";
        string types=Entry("workbook","sheet.main"), links="", pages="";
        Write("_rels/.rels",$"<Relationships xmlns=\"{Pkg}\"><Relationship Id=\"r0\" Type=\"{Rel}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
        int n=0;
        foreach(var (name,rows) in sheets)
        {
            string part="worksheets/sheet"+(++n);
            pages+=$"<sheet name=\"{SecurityElement.Escape(name)}\" sheetId=\"{n}\" r:id=\"r{n}\"/>";
            links+=$"<Relationship Id=\"r{n}\" Type=\"{Rel}/worksheet\" Target=\"{part}.xml\"/>";
            types+=Entry(part,"worksheet");
            using var w=Writer("xl/"+part+".xml");
            w.Write($"<worksheet xmlns=\"{Ns}\"><sheetData>");
            rows(w);
            w.Write("</sheetData></worksheet>");
        }
        if (strings != null)
        {
            Write("xl/sharedStrings.xml",$"<sst xmlns=\"{Ns}\">{strings}</sst>");
            types+=Entry("sharedStrings","sharedStrings");
            links+=$"<Relationship Id=\"s\" Type=\"{Rel}/sharedStrings\" Target=\"sharedStrings.xml\"/>";
        }
        Write("xl/workbook.xml",$"<workbook xmlns=\"{Ns}\" xmlns:r=\"{Rel}\"><sheets>{pages}</sheets></workbook>");
        Write("xl/_rels/workbook.xml.rels",$"<Relationships xmlns=\"{Pkg}\">{links}</Relationships>");
        Write("[Content_Types].xml","<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"+types+"</Types>");
    }

    public static void Large(string file)
    {
        static string Letters(int col) => col==0 ? "" : Letters((col-1)/26)+(char)('A'+(col-1)%26);
        Create(file,[("Grid",w=>{
            const int height=100000,width=200;
            var prefixes=new string[width];
            var endings=new string[width];
            w.Write("<row r=\"1\">");
            for(int i=0;i<width;i++)
            {
                var name=Letters(i+1);
                string text=(i%4) switch {
                    0=>"SUMIFS('Raw'!A:A,'Raw'!B:B,'Raw'!C1)",
                    1=>"INDEX('Raw'!C:C,MATCH('Raw'!D1,'Raw'!B:B,0))",
                    2=>"""INDIRECT("'"&'Raw'!$A1&"'!"&'Raw'!B$1&":"&'Raw'!B$1)""",
                    _=>"SUM('Raw'!B2:B500000)" };
                w.Write($"<c r=\"{name}1\"><f t=\"shared\" ref=\"{name}1:{name}{height}\" si=\"{i}\">{SecurityElement.Escape(text)}</f></c>");
                prefixes[i]=$"<c r=\"{name}";
                endings[i]=$"\"><f t=\"shared\" si=\"{i}\"/></c>";
            }
            w.Write("</row>");
            for(int r=2;r<=height;r++)
            {
                string row=r.ToString();
                w.Write("<row r=\"");w.Write(row);w.Write("\">");
                for(int i=0;i<width;i++){w.Write(prefixes[i]);w.Write(row);w.Write(endings[i]);}
                w.Write("</row>");
            }
        }),("Raw",w=>w.Write("<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"))]);
    }

    // Excel saves independent vertical shared groups, including a final partial one.
    public static void Sliced(string file,bool fragmented=true)
    {
        const int height=100000,width=200,stride=64;
        Create(file,[("Data",w=>
        {
            string[] names=Enumerable.Range(1,width).Select(VectorizedExecutor.Letters).ToArray();
            var suffix=new string[width];
            for(int start=1,group=0;start<=height;start+=stride,group++)
            {
                int last=Math.Min(height,start+stride-1);
                int fragment=fragmented?group*100/((height+stride-1)/stride):0;
                w.Write($"<row r=\"{start}\">");
                for(int c=0;c<width;c++)
                {
                    string col=names[c],si=(group*width+c).ToString();
                    string formula=c switch
                    {
                        0=>$"1+{fragment}",
                        1=>$"SUMIFS(A:A,A:A,1)+{fragment}",
                        2=>"SUMIFS(B:B,A:A,1)",
                        3=>"INDEX(B:B,MATCH(1,A:A,0))",
                        _=>$"A{start}+{c}"
                    };
                    w.Write($"<c r=\"{col}{start}\"><f t=\"shared\" ref=\"{col}{start}:{col}{last}\" si=\"{si}\">{formula}</f><v>0</v></c>");
                    suffix[c]=$"\"><f t=\"shared\" si=\"{si}\"/><v>0</v></c>";
                }
                w.Write("</row>");
                for(int r=start+1;r<=last;r++)
                {
                    string row=r.ToString();
                    w.Write("<row r=\"");w.Write(row);w.Write("\">");
                    for(int c=0;c<width;c++)
                    {
                        w.Write("<c r=\"");w.Write(names[c]);w.Write(row);w.Write(suffix[c]);
                    }
                    w.Write("</row>");
                }
            }
        })]);
    }
}
#endif
