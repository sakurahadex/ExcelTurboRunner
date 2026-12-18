using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Parser;
using OpenMcdf;

// dotnet run --project Tests/InteropSmoke.csproj -- --parser
internal static class ParserSmoke
{
    private static void Check(bool valid, string detail)
    {
        if (!valid) throw new InvalidDataException(detail);
    }

    public static void Run()
    {
        MsOvbaDecompressor.SelfTest();
        byte[] sixteen = "0123456789abcdef"u8.ToArray();
        byte[] boundary = [1, 20, 0xB0, 0, .. sixteen[..8], 0, .. sixteen[8..], 1, 0, 0xF0];
        Check(MsOvbaDecompressor.Decompress(boundary).AsSpan().SequenceEqual("0123456789abcdef012"u8), "16 literals");
        byte[] seventeen = [1, 21, 0xB0, 0, .. sixteen[..8], 0, .. sixteen[8..], 2, 103, 0, 0x80];
        Check(MsOvbaDecompressor.Decompress(seventeen).AsSpan().SequenceEqual("0123456789abcdefg012"u8), "17 literals");
        try
        {
            MsOvbaDecompressor.Decompress(boundary, 18);
            throw new Exception("Limit ignored.");
        }
        catch (InvalidDataException) { }
        Console.WriteLine("PASS MS-OVBA self-test, 16/17-bit-width transition, output limit");
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        foreach (int page in new[] { 936, 54936 })
            TestWorkbook(page);
    }

    private static void TestWorkbook(int page)
    {
        var directory = Directory.CreateTempSubdirectory("ParserSmoke-");
        string path = Path.Combine(directory.FullName, "测试.xlsm");
        Guid job = Guid.NewGuid();
        string workers = Path.Combine(Path.GetTempPath(), "ExcelTurboRunner", job.ToString("N"));
        string comment = page == 936 ? "中文批次测试" : "四字节中文𠀀";
        string macroName = page == 936 ? "运行模型" : "运行模型𠀀";
        string source = $"""
            Attribute VB_Name = "计算模块"
            ' {comment}
            Public Sub {macroName}( _
              )
              For 行号 = Cells(1, "To") To _
                    终点 Step 2
                For j = 1 To 5
                  Cells(j, 2).GoalSeek Goal:=1, ChangingCell:=Cells(j, 1)
                Next j, 行号
              For Each x In 区域: For i = 1 To 9: Next i: Next x
              For k = 3 To 1 Step -1: Next
            End Sub
            Static Sub 无求解()
              s = "a "" ' : .GoalSeek" ' .GoalSeek
              Rem .GoalSeek: For i = 1 To 2
            End Sub
            Private Sub 隐藏(): End Sub
            Sub 有参(ByVal x As Long): End Sub
            Function 不是宏(): End Function
            """;
        try
        {
            byte[] binary = Project(Encoding.GetEncoding(page), source);
            using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
            {
                Write(zip, "xl/vbaProject.bin", binary);
                Write(zip, "xl/workbook.xml", "<workbook xmlns='urn:sheet'><fileVersion/><fileSharing/><sheets/></workbook>"u8);
                Write(zip, "xl/printerSettings/printerSettings1.bin", [1, 2, 3]);
                Write(zip, "[Content_Types].xml", "<Types><Override PartName='/xl/printerSettings/printerSettings1.bin'/></Types>"u8);
                Write(zip, "xl/worksheets/_rels/sheet1.xml.rels",
                    "<Relationships><Relationship Id='rId1' Target='../printerSettings/printerSettings1.bin' Type='urn:a/printerSettings'/><Relationship Id='rId2' Type='urn:a/drawing'/></Relationships>"u8);
                Write(zip, "xl/worksheets/sheet1.xml",
                    "<worksheet xmlns='urn:sheet' xmlns:r='urn:office/relationships'><sheetData><f>A1+2</f></sheetData><pageSetup orientation='portrait' r:id='rId1'/><drawing r:id='rId2'/></worksheet>"u8);
            }
            byte[] before = File.ReadAllBytes(path);
            VbaProject result;
            IReadOnlyList<string> paths;
            // 模拟编辑器已持有写权限、仍允许其他进程只读访问的工作簿。
            using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
            {
                result = VbaProjectInspector.Inspect(path);
                paths = WorkbookSlimmer.CreateWorkerCopies(path, job, 2);
            }
            if (page == 936) TestExclusiveLocks(path, macroName);
            TestSnapshot(path, before);
            Check(result.CodePage == page && result.Modules.Count == 3, "PROJECTCODEPAGE or module count");
            var module = result.Modules[0];
            Check(module.Name == "计算模块" && module.StreamName == "源代码" && module.TextOffset == 7 &&
                  module.Source == source && module.Procedures.Count == 4, "Unicode names, offsets or source");
            Check(result.RunnableMacros.Count == 2 && result.Modules[2].IsPrivate, "Macro visibility");
            var macro = result.RunnableMacros[0];
            Check(macro.Name == macroName && macro.HasGoalSeek && macro.OuterLoops.Count == 2, "Procedure analysis");
            var loop = macro.OuterLoops[0];
            Check(loop.Variable == "行号" && loop.Start == "Cells(1, \"To\")" && loop.End == "终点" &&
                  loop.Step == "2" && macro.OuterLoops[1].Step == "-1", "For expressions");
            Check(!result.RunnableMacros[1].HasGoalSeek && result.RunnableMacros[1].OuterLoops.Count == 0,
                "Comments or string literals interpreted as code");
            Check(File.ReadAllBytes(paths[0]).SequenceEqual(File.ReadAllBytes(paths[1])), "Worker clone differs.");
            string again = WorkbookSlimmer.CreateWorkerCopy(paths[0], job, 2);
            foreach (string copy in new[] { paths[0], again })
            {
                using var zip = ZipFile.OpenRead(copy);
                Check(zip.Entries.All(e => !e.FullName.Contains("printerSettings")), "Printer part left behind.");
                using var vba = zip.GetEntry("xl/vbaProject.bin")!.Open();
                using var bytes = new MemoryStream();
                vba.CopyTo(bytes);
                Check(bytes.ToArray().SequenceEqual(binary), "VBA bytes changed.");
                var workbook = Read(zip, "xl/workbook.xml");
                Check(workbook.Elements().Select(e => e.Name.LocalName).SequenceEqual(["fileVersion", "workbookPr", "sheets"])
                    && (string?)workbook.Elements().ElementAt(1).Attribute("updateLinks") == "never", "Workbook metadata");
                var sheet = Read(zip, "xl/worksheets/sheet1.xml");
                Check(!Read(zip, "[Content_Types].xml").HasElements &&
                      Read(zip, "xl/worksheets/_rels/sheet1.xml.rels").Elements().Single().Attribute("Id")?.Value == "rId2" &&
                      sheet.Descendants().Single(e => e.Name.LocalName == "pageSetup").Attributes().Single().Value == "portrait" &&
                      sheet.Descendants().Single(e => e.Name.LocalName == "f").Value == "A1+2", "Sheet integrity");
            }
            try
            {
                WorkbookSlimmer.CreateWorkerCopy(path, job, 0);
                throw new Exception("Existing worker overwritten.");
            }
            catch (IOException) { }
            Check(File.ReadAllBytes(path).SequenceEqual(before), "Source file changed.");
            Console.WriteLine($"PASS CP{page}, MS-OVBA dir, VBA analysis and worker copies under shared read, XML relationships, original bytes");
        }
        finally
        {
            directory.Delete(true);
            if (Directory.Exists(workers)) Directory.Delete(workers, true);
        }
    }

    private static void TestSnapshot(string path, byte[] before)
    {
        string saved = Path.ChangeExtension(path, ".xlsb");
        string snapshot = Path.Combine(Path.GetDirectoryName(path)!, "input.xlsb");
        // 本测试只依赖 ZIP 内的 VBA 部分。另存后，已建好的作业仍应读取保存前的版本。
        File.Copy(path, saved);
        WorkbookVersion version;
        using (File.Open(saved, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
        {
            version = VbaProjectInspector.InspectSaved(saved).Version;
            WorkbookSource.CreateSnapshot(saved, snapshot, version, default);
        }
        File.WriteAllBytes(saved, [1, 2, 3]);
        Check(File.ReadAllBytes(snapshot).SequenceEqual(before), "Snapshot changed with original");
        Check(VbaProjectInspector.Inspect(snapshot).RunnableMacros.Count == 2, "Snapshot VBA missing");
        string rejected = snapshot + ".stale";
        try
        {
            WorkbookSource.CreateSnapshot(saved, rejected, version, default);
            throw new Exception("Stale preview accepted.");
        }
        catch (IOException ex) when (ex.Message.Contains("变化")) { }
        Check(!File.Exists(rejected), "Stale job left a partial snapshot.");
        Console.WriteLine("PASS shared snapshot, isolation after save and stale preview rejection");
    }

    private static void TestExclusiveLocks(string path, string macroName)
    {
        using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            try
            {
                VbaProjectInspector.Inspect(path);
                throw new Exception("Exclusive lock ignored.");
            }
            catch (IOException ex) when (ex.Message.Contains("占用")) { }
        }

        // 保存期间的短暂独占应在重试后自动恢复。
        using var saving = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        using var release = new Timer(_ => saving.Dispose(), null, 50, Timeout.Infinite);
        var result = VbaProjectInspector.Inspect(path);
        Check(result.RunnableMacros[0].Name == macroName, "Retry after a transient lock lost the macro.");
        Console.WriteLine("PASS exclusive lock guidance and retry after temporary lock");
    }

    private static void Write(ZipArchive archive, string name, ReadOnlySpan<byte> bytes)
    {
        using var output = archive.CreateEntry(name).Open();
        output.Write(bytes);
    }

    private static XElement Read(ZipArchive archive, string name)
    {
        using var input = archive.GetEntry(name)!.Open();
        return XElement.Load(input);
    }

    internal static byte[] Project(Encoding encoding, string source)
    {
        using var file = new MemoryStream();
        using (var root = RootStorage.Create(file))
        {
            var vba = root.CreateStorage("VBA");
            using var dir = new MemoryStream();
            using var writer = new BinaryWriter(dir);
            void Field(ushort id, byte[] value)
            {
                writer.Write(id);
                writer.Write(value.Length);
                writer.Write(value);
            }
            Field(3, BitConverter.GetBytes((ushort)encoding.CodePage));
            Field(9, new byte[4]);
            writer.Write((ushort)0);
            Field(0x0F, [3, 0]);
            Field(0x13, [0, 0]);
            void Module(string name, string streamName, string text, ushort kind)
            {
                Field(0x19, encoding.GetBytes(name));
                Field(0x47, Encoding.Unicode.GetBytes(name));
                Field(0x1A, encoding.GetBytes(streamName));
                Field(0x32, Encoding.Unicode.GetBytes(streamName));
                Field(0x31, BitConverter.GetBytes(7));
                Field(kind, []);
                Field(0x2B, []);
                using var stream = vba.CreateStream(streamName);
                stream.Write(new byte[7]);
                stream.Write(Literals(encoding.GetBytes(text)));
            }
            Module("计算模块", "源代码", source, 0x21);
            Module("Sheet1", "Sheet1", "Public Sub EventHandler(): End Sub", 0x22);
            Module("PrivateModule", "PrivateModule", "Option Private Module\r\nSub Internal(): End Sub", 0x21);
            Field(0x10, []);
            using var directory = vba.CreateStream("dir");
            directory.Write(Literals(dir.ToArray()));
        }
        return file.ToArray();
    }

    private static byte[] Literals(byte[] data)
    {
        using var result = new MemoryStream();
        result.WriteByte(1);
        int length = data.Length + (data.Length + 7) / 8;
        result.Write(BitConverter.GetBytes((ushort)(0xB000 | (length - 1))));
        for (int i = 0; i < data.Length; i += 8)
        {
            result.WriteByte(0);
            result.Write(data.AsSpan(i, Math.Min(8, data.Length - i)));
        }
        return result.ToArray();
    }
}
