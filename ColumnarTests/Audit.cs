using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml;
using System.Text;

namespace ExcelTurboRunner.Core.Columnar;

internal static class Audit
{
    public static void Compare(string source,string output,string native)
    {
        var expected=new Dictionary<(string,string),string>();
        using(var r=new BinaryReader(File.OpenRead(native)))
        {
            using var raw=new FileStream(source,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
            if(!r.ReadBytes(32).SequenceEqual(SHA256.HashData(raw)))throw new Exception("native source hash");
            while(r.BaseStream.Position<r.BaseStream.Length)
            {
                string sheet=r.ReadString();
                int row=r.ReadInt32(),col=r.ReadInt32();
                expected.Add((sheet,VectorizedExecutor.Letters(col)+row),r.ReadString());
            }
        }
        var store=StreamingColumnarLoader.Inspect(source).Store;
        using var a=ZipFile.OpenRead(source);
        using var b=ZipFile.OpenRead(output);
        int verified=0,errors=0,parts=0;
        double worst=0;
        if(a.Entries.Count!=b.Entries.Count)throw new Exception("zip size");
        foreach(var part in a.Entries)
        {
            using var old=part.Open();
            using var fresh=b.GetEntry(part.FullName)!.Open();
            int sheet=store.Parts.IndexOf(part.FullName);
            if(sheet<0 || !store.Blocks.Any(block=>block.SheetId==sheet))
            {
                if(!SHA256.HashData(old).SequenceEqual(SHA256.HashData(fresh)))throw new Exception(part.FullName);
                parts++;
                if(sheet>=0)Console.WriteLine($"{store.SheetIds.ElementAt(sheet).Key} 0 formulas, byte-identical");
                continue;
            }
            string name=store.SheetIds.Single(p=>p.Value==sheet).Key;
            var before=Read(old);var after=Read(fresh);
            if(before.Structure!=after.Structure)throw new Exception("styles, formulas or constants changed "+name);
            int count=0;
            foreach(var (addr,actual) in after.Values)
            {
                if(!expected.Remove((name,addr),out var target))throw new Exception($"unexpected {name}!{addr}");
                verified++;
                if(actual==target)continue;
                if(actual.StartsWith('n') && target.StartsWith('n'))
                {
                    double delta=Math.Abs(double.Parse(target[1..],CultureInfo.InvariantCulture)-double.Parse(actual[1..],CultureInfo.InvariantCulture));
                    worst=Math.Max(worst,delta);
                    if(delta<=1e-9)continue;
                }
                if(++count<=6)Console.WriteLine($"{name}!{addr} expected={target} actual={actual}");
            }
            errors+=count;
            Console.WriteLine($"{name} {after.Values.Count} formulas differences={count}");
        }
        Console.WriteLine($"checked={verified} missing={expected.Count} differences={errors} maxAbs={worst:R} unchangedParts={parts} styles/shared/formulas/constants=equal");
        if(errors>0||expected.Count>0||verified!=store.FormulaCount)throw new Exception("comparison failed");
    }

    private static (string Structure,Dictionary<string,string> Values) Read(Stream input)
    {
        var hash=new StringBuilder();
        var values=new Dictionary<string,string>();
        using var xml=XmlReader.Create(input);
        while(xml.Read())
        {
            if(xml.NodeType!=XmlNodeType.Element || xml.LocalName!="c")continue;
            string address=xml.GetAttribute("r")!;
            string type=xml.GetAttribute("t")??"n";
            hash.Append('|').Append(address).Append('/').Append(xml.GetAttribute("s"));
            using var cell=xml.ReadSubtree();
            bool formula=false;
            string value="";
            cell.Read();
            while(cell.Read())
            {
                if(cell.NodeType!=XmlNodeType.Element)continue;
                if(cell.LocalName=="f")
                {
                    formula=true;
                    hash.Append(":formula");
                    while(cell.MoveToNextAttribute())hash.Append('/').Append(cell.Name).Append('=').Append(cell.Value);
                    cell.MoveToElement();
                    if(!cell.IsEmptyElement)hash.Append(cell.ReadString());
                }
                else if(cell.LocalName=="v")value=cell.IsEmptyElement?"":cell.ReadString();
                else if(cell.LocalName=="t")hash.Append(cell.ReadString());
            }
            if(formula)values.Add(address,(type=="str"?"s":type)+value);
            else hash.Append(type).Append(':').Append(value);
        }
        return (Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(hash.ToString()))),values);
    }
}
