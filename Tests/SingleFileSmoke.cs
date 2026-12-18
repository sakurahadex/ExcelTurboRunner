using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Windows.Automation;

// 用无可运行过程的真实 CFB 项目验证跨目录部署。不会预热 Excel 或执行宏。
internal static class SingleFileSmoke
{
    public static void Run(string? archive = null, bool lightOnly = false)
    {
        var temp = Directory.CreateTempSubdirectory("Turbo-部署验证-");
        try
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            string input = Path.Combine(temp.FullName, "只读测试.xlsm");
            using (var zip = ZipFile.Open(input, ZipArchiveMode.Create))
            {
                using (var writer = new StreamWriter(zip.CreateEntry("xl/workbook.xml").Open()))
                    writer.Write("<workbook><calcPr iterate='1' iterateCount='3210' iterateDelta='1E-7'/></workbook>");
                using var dest = zip.CreateEntry("xl/vbaProject.bin").Open();
                dest.Write(ParserSmoke.Project(Encoding.GetEncoding(936), "Private Sub LocalOnly()\r\nEnd Sub\r\n"));
            }
            using var editor = File.Open(input, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
            string[] variants = archive != null ? ["ExcelTurboRunner-win-x64"] :
                lightOnly ? ["single-light"] : ["single-light", "single-portable"];
            foreach (string variant in variants)
            {
                var dir = temp.CreateSubdirectory(variant);
                string exe = Path.Combine(dir.FullName, "ExcelTurboRunner.exe");
                if (archive == null)
                    File.Copy(Path.Combine("bin", "Release", "net8.0-windows", "win-x64", variant, "ExcelTurboRunner.exe"), exe);
                else
                    ZipFile.ExtractToDirectory(archive, dir.FullName);
                bool portable = archive?.EndsWith("-Portable-win-x64.zip", StringComparison.OrdinalIgnoreCase) == true;
                int expectedFiles = archive == null ? 1 : 12;
                var files = dir.GetFiles("*", SearchOption.AllDirectories);
                if (archive != null)
                {
                    string[] expected = ["ExcelTurboRunner.exe","ExcelTurboRunner.dll",
                        "ExcelTurboRunner.deps.json","ExcelTurboRunner.runtimeconfig.json",
                        "OpenMcdf.dll","CommunityToolkit.Mvvm.dll","LICENSE","README.md",
                        "README.zh-CN.md","THIRD-PARTY-NOTICES.md","docs/USER_GUIDE.md","docs/USER_GUIDE.zh-CN.md"];
                    if (portable) expected = [..expected,"coreclr.dll","hostfxr.dll","PresentationFramework.dll"];
                    if (files.Any(f=>f.Extension.Equals(".pdb",StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidDataException("Release contains debug symbols");
                    if (expected.Any(name => !File.Exists(Path.Combine(dir.FullName,name))))
                        throw new InvalidDataException("Missing release files");
                    foreach (string guide in expected.Where(p=>p.StartsWith("docs/",StringComparison.Ordinal)))
                    {
                        string text = File.ReadAllText(Path.Combine(dir.FullName,guide),new UTF8Encoding(false,true));
                        string[] modes=guide.Contains("zh-CN") ? ["宏与迭代","列式直算","双擎协同"]
                            : ["Macro & Iteration","Columnar Engine","Hybrid Engine"];
                        if (!text.Contains("Get-FileHash") || modes.Any(mode=>!text.Contains(mode)))
                            throw new InvalidDataException("Invalid manual " + guide);
                    }
                }
                var start = new ProcessStartInfo(exe) { WorkingDirectory = dir.FullName, UseShellExecute = false, WindowStyle = ProcessWindowStyle.Hidden };
                start.ArgumentList.Add(input);
                using var proc = Process.Start(start)!;
                try
                {
                    var clock = Stopwatch.StartNew();
                    bool read = false;
                    while (!proc.HasExited && clock.Elapsed < TimeSpan.FromSeconds(25))
                    {
                        Thread.Sleep(300);
                        proc.Refresh();
                        if (proc.MainWindowHandle == 0) continue;
                        var window = AutomationElement.FromHandle(proc.MainWindowHandle);
                        AutomationElement? Find(string id) => window.FindFirst(TreeScope.Descendants,
                            new PropertyCondition(AutomationElement.AutomationIdProperty, id));
                        // The fixture turns iteration on only after parsing. Defaults alone do not prove a successful load.
                        if (Find("IterationEnabled")?.GetCurrentPattern(TogglePattern.Pattern) is TogglePattern toggle &&
                            toggle.Current.ToggleState == ToggleState.On &&
                            Find("IterationLimit")?.GetCurrentPattern(ValuePattern.Pattern) is ValuePattern limit &&
                            limit.Current.Value == "100" &&
                            Find("Tolerance")?.GetCurrentPattern(ValuePattern.Pattern) is ValuePattern tolerance &&
                            tolerance.Current.Value == "1E-10")
                        {
                            read = true;
                            break;
                        }
                    }
                    if (!read || (portable ? files.Length <= expectedFiles : files.Length != expectedFiles))
                        throw new InvalidOperationException($"Failed isolated launch or parsing: {variant}");
                    Console.WriteLine($"PASS {variant}, {files.Length} files, workbook parsed, MaxIterations=100, MaxChange=1E-10");
                }
                finally
                {
                    if (!proc.HasExited) proc.CloseMainWindow();
                    if (!proc.WaitForExit(10000)) throw new InvalidOperationException("Test window did not close");
                }
            }
        }
        finally { temp.Delete(true); }
    }
}
