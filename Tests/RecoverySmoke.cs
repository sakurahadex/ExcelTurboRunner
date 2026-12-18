using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.Core.Parser;

internal static class RecoverySmoke
{
    private static void Check(bool ok, string text)
    {
        if (!ok) throw new InvalidOperationException(text);
    }

    internal static async Task Run(bool verifyOnly = false)
    {
        var health = new WorkerHealth();
        for (int i=0; i<=120; i+=5)
            Check(!health.Stalled(TimeSpan.FromSeconds(i),1,TimeSpan.FromMilliseconds(i*10)), "Busy worker killed");
        Check(!health.Stalled(TimeSpan.FromSeconds(205),1,TimeSpan.FromMilliseconds(1200)), "Early timeout");
        Check(health.Stalled(TimeSpan.FromSeconds(210),1,TimeSpan.FromMilliseconds(1200)), "Missing timeout");
        Check(!health.Stalled(TimeSpan.FromSeconds(215),2,TimeSpan.FromMilliseconds(1200)), "Heartbeat ignored");
        Console.WriteLine("PASS watchdog CPU / heartbeat / 90 s");
        var folder = Directory.CreateTempSubdirectory("TurboRecovery-");
        try
        {
            string source = Path.Combine(folder.FullName,"Recovery.xlsm");
            using (var sta = new StaComThread())
                await sta.InvokeAsync(()=>EngineSmoke.CreateFixture(source, extra:"""
                    Public Sub VerifyTraversal()
                        Dim i As Long, limit As Long, ans As Long
                        If MsgBox("Run " & CStr(1), vbQuestion + vbYesNo) = vbNo Then Exit Sub
                        ans = MsgBox( _
                            "Ready?", vbOKCancel + vbInformation)
                        If ans <> vbOK Then Exit Sub
                        MsgBox "Should never appear"
                        If InStr(ThisWorkbook.Name, "shard_0_attempt_0") > 0 Then Exit Sub
                        limit = 16
                        If InStr(ThisWorkbook.Name, "shard_1_attempt_0") > 0 Then limit = 7
                        For i = 1 To limit
                            Calculate
                            Calculate
                            Cells(i, 8).Value2 = i - 1
                        Next i
                    End Sub
                    Public Sub PermanentZero()
                        Dim i As Long
                        If InStr(ThisWorkbook.Name, "shard_1_attempt_") > 0 Then Exit Sub
                        For i = 1 To 9
                            Calculate
                            Cells(i, 8).Value2 = i
                        Next i
                    End Sub
                    Public Sub FewCases()
                        Dim i As Long
                        For i = 1 To 2
                            Calculate
                            Cells(i, 8).Value2 = i
                        Next i
                    End Sub
                    Public Sub DirectRows()
                        Dim i As Long
                        For i = 1 To 16
                            If i = 2 Then Application.Wait Now + TimeSerial(0, 0, 8)
                            If i = 11 And InStr(ThisWorkbook.Name, "attempt_0") > 0 Then Application.Wait Now + TimeSerial(0, 0, 5)
                            Calculate
                            Cells(i, 8).Value2 = i - 1
                        Next i
                    End Sub
                    Public Sub LateBuffer()
                        Dim i As Long
                        Dim buffer(1 To 16, 1 To 1) As Variant
                        For i = 1 To 16
                            If i = 9 And InStr(ThisWorkbook.Name, "attempt_0") > 0 Then Application.Wait Now + TimeSerial(0, 0, 31)
                            If i = 11 And InStr(ThisWorkbook.Name, "attempt_0") > 0 Then Application.Wait Now + TimeSerial(0, 0, 5)
                            Calculate
                            buffer(i, 1) = i - 1
                        Next i
                        Range("H1:H16").Value2 = buffer
                    End Sub
                    Public Sub TimedSave()
                        Dim i As Long
                        For i = 1 To 16
                            If i = 1 Then Application.Wait Now + TimeSerial(0, 0, 31)
                            If i = 3 And InStr(ThisWorkbook.Name, "attempt_0") > 0 Then Application.Wait Now + TimeSerial(0, 0, 5)
                            Calculate
                            Cells(i, 8).Value2 = i - 1
                        Next i
                    End Sub
                    Public Sub BadPoint()
                        Dim i As Long
                        For i = 1 To 16
                            If i = 11 Then Application.Wait Now + TimeSerial(0, 0, 5)
                            Calculate
                            Cells(i, 8).Value2 = i - 1
                        Next i
                    End Sub
                    """));
            if (verifyOnly)
            {
                var log = new ConcurrentQueue<string>();
                await using var pool = new ExcelWorkerPool(3,line => { log.Enqueue(line); Console.WriteLine(line); });
                using var timer = new CancellationTokenSource(TimeSpan.FromSeconds(240));
                var output = await pool.RunAsync(source,new MacroTarget("Model","VerifyTraversal",true,AutoConfirm:true),timer.Token);
                var audit = pool.Audit;
                Check(audit.Handoffs.Count == 2 && audit.Errors.IsEmpty && audit.Finished == 3 &&
                    audit.IncompleteShards.IsEmpty && audit.UnassignedShards.IsEmpty &&
                    audit.Progress.SequenceEqual(new long[]{6,5,5}) && audit.Scenes.Count == 32 &&
                    log.Count(x=>x.Contains("[异常静默早退]"))==2 && log.Any(x=>x.Contains("WM_COMMAND(6)")) && !log.Any(x=>x.Contains("WM_COMMAND(7)")), "Step mismatch");
                using var archive = ZipFile.OpenRead(output);
                using var stream = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
                var sheet = XElement.Load(stream);
                XNamespace ns = sheet.Name.Namespace;
                var cells = sheet.Descendants(ns+"c").ToDictionary(c=>(string)c.Attribute("r")!,c=>c.Element(ns+"v")?.Value);
                for(int i=1;i<=16;i++) Check(cells.GetValueOrDefault($"H{i}")== (i-1).ToString(),"Missing result H"+i);
                Console.WriteLine("PASS zero and short returns, 16/16 rows, 32 calculations, explicit approval");

                await pool.RunAsync(source,new MacroTarget("Model","FewCases",true),timer.Token);
                audit = pool.Audit;
                Check(audit.Finished == 2 && audit.UnassignedShards.IsEmpty &&
                    audit.Progress.SequenceEqual(new long[]{1,1}) &&
                    audit.Errors.IsEmpty && audit.IncompleteShards.IsEmpty && audit.Handoffs.IsEmpty,
                    "Known short loop launched an empty shard");
                Console.WriteLine("PASS two steps cap the requested three workers to two");

                try
                {
                    await pool.RunAsync(source,new MacroTarget("Model","PermanentZero",true),timer.Token);
                    throw new InvalidOperationException("Published output despite a permanent zero-step shard");
                }
                catch (InvalidDataException)
                {
                    audit = pool.Audit;
                    Check(audit.Finished == 2 && audit.Errors.ContainsKey(2) && audit.IncompleteShards.ContainsKey(2) &&
                        audit.Handoffs.Count(x=>x.Shard == 1) == 4 && audit.UnassignedShards.IsEmpty &&
                        log.Any(x=>x.Contains("[存在漏算分片，结果不完整]")), "Permanent zero-step shard not reported");
                }
                Console.WriteLine("PASS permanent zero-step shard blocked publication after four handoffs");
                return;
            }
            foreach (var macro in new[]{"DirectRows","LateBuffer","BadPoint","TimedSave"})
            {
                using var timer = new CancellationTokenSource(TimeSpan.FromSeconds(120));
                var owned = new ConcurrentDictionary<int,Process>();
                var attempts = new ConcurrentQueue<(Process Excel, string State)>();
                var timeline = new ConcurrentQueue<string>();
                int targetStep = macro=="TimedSave" ? 3 : 11;
                int savedStep = macro == "TimedSave" ? targetStep - 2 : 0;
                int kills = macro=="BadPoint" ? 2 : 1;
                var start = DateTime.UtcNow;
                await using var pool = new ExcelWorkerPool(2,line=>{
                    timeline.Enqueue($"{DateTime.Now:HH:mm:ss.fff} {line}");
                    Console.WriteLine(line);
                    var ready=Regex.Match(line,@"^Excel PID (\d+) 已就绪");
                    if(ready.Success)
                    {
                        int id=int.Parse(ready.Groups[1].Value);
                        var excel=Process.GetProcessById(id);
                        if (excel.StartTime.ToUniversalTime()>=start.AddSeconds(-1) && excel.ProcessName.Equals("EXCEL",StringComparison.OrdinalIgnoreCase))
                        {
                            _=excel.SafeHandle;
                            owned.TryAdd(id,excel);
                        }
                    }
                    var m=Regex.Match(line,@"^\[分片启动\] Shard 0 · Attempt (\d+) · PID (\d+) · (.+)$");
                    if(m.Success && int.Parse(m.Groups[1].Value)<kills)
                        attempts.Enqueue((owned[int.Parse(m.Groups[2].Value)],m.Groups[3].Value));
                });
                try
                {
                    var task=pool.RunAsync(source,new MacroTarget("Model",macro,true,Iteration:new IterationSettings(true,100,1E-10)),timer.Token);
                    int killed = 0;
                    for(int kill=0;kill<kills;kill++)
                    {
                        while(attempts.IsEmpty && !task.IsCompleted) await Task.Delay(25,timer.Token);
                        Check(attempts.TryDequeue(out var target),"Missing launch");
                        Check(Path.GetFileName(Path.GetDirectoryName(target.State))==$"shard_0_attempt_{kill}", "Shared attempt folder");
                        while(!task.IsCompleted)
                        {
                            if(File.Exists(target.State))
                            {
                                ShardCheckpoint state;
                                using (var f=File.Open(target.State,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
                                    state=JsonSerializer.Deserialize<ShardCheckpoint>(f,new JsonSerializerOptions(JsonSerializerDefaults.Web))!;
                                if(state.InFlightStep==targetStep)
                                {
                                    Check(state.LastSavedStep==savedStep,"Unconfirmed step");
                                    target.Excel.Kill();
                                    killed++;
                                    Console.WriteLine($"TEST Kill PID {target.Excel.Id} · Scene {targetStep}");
                                    break;
                                }
                            }
                            await Task.Delay(25,timer.Token);
                        }
                    }
                    string output=await task;
                    Check(killed == kills && !timeline.Any(l=>l.Contains("检查点写入失败") || l.Contains("Checkpoint save failed")), "Kill or checkpoint failure");
                    var audit=pool.Audit;
                    Check(audit.Handoffs.Count==kills && audit.Handoffs.All(h=>h.Resume==(macro=="LateBuffer"?0:savedStep)), "Wrong resume");
                    if(macro!="BadPoint") Check(audit.Handoffs.First().Reused==(macro!="DirectRows"),"Wrong worker lease");
                    bool bad=macro=="BadPoint";
                    Check(bad ? audit.Poison.Single().Scene==11 && output.Contains("_含部分异常") : audit.Errors.IsEmpty, "Poison tracking");
                    using var archive=ZipFile.OpenRead(output);
                    using var stream=archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
                    var sheet=XElement.Load(stream);
                    XNamespace ns=sheet.Name.Namespace;
                    var cells=sheet.Descendants(ns+"c").ToDictionary(c=>(string)c.Attribute("r")!,c=>c.Element(ns+"v")?.Value);
                    for(int i=1;i<=16;i++)
                        Check(cells.GetValueOrDefault($"H{i}")==((bad && i==11)?null:(i-1).ToString()),$"{macro} missing H{i}");
                    Check(audit.Scenes.Count==(bad?15:16) && audit.Scenes.DistinctBy(x=>x.Scene).Count()==audit.Scenes.Count, "Duplicate scenes");
                    var report=new RunReport(source,macro,start.ToLocalTime(),2,1E-10);
                    foreach(string line in timeline) report.Append(line);
                    var preserved = Path.Combine(AppContext.BaseDirectory,macro+".xlsm");
                    File.Copy(output,preserved,true);
                    var md=report.Render(audit,DateTime.Now,preserved,"模拟进程故障回归");
                    Check(md.Contains("分片容错轨迹") && (!bad || md.Contains("[毒丸场景跳过] Shard 0 · Scene 11")), "Missing audit");
                    File.WriteAllText(Path.Combine(AppContext.BaseDirectory,macro+".md"),md);
                    Console.WriteLine($"PASS {macro} {(bad?15:16)} rows, {kills} handoff(s)");
                }
                finally { foreach(var p in owned.Values) p.Dispose(); }
            }
        }
        finally { folder.Delete(true); }
    }
}
