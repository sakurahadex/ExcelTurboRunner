using ExcelTurboRunner.Core.Engine;
using ExcelTurboRunner.Core.Interop;
using System.IO;

internal static class ZeroShardSmoke
{
    private static void Check(bool ok, string message)
    {
        if (!ok) throw new InvalidOperationException(message);
    }

    internal static void Offline()
    {
        Check(DialogInterceptor.YesNoAnswer(true,true,"Macro","Continue?")==7,"Default accepted");
        Check(DialogInterceptor.YesNoAnswer(true,true,"Macro","Continue?",true)==6,"Opt-in refused");
        foreach (var prompt in new[]{"删除文件","format drive","Delete files"," "})
            Check(DialogInterceptor.YesNoAnswer(true,true,"Macro",prompt,true)==7,"Unsafe approval");
        foreach (object? bad in new object?[]{null,double.NaN,double.PositiveInfinity,double.NegativeInfinity})
        {
            object?[] report=Enumerable.Repeat<object?>(0,19).ToArray();
            report[12]=bad;
            try { ExcelTurboRunner.Core.Solver.SolverStatistics.Read(report); throw new Exception("Invalid report accepted"); }
            catch (InvalidOperationException ex) when (ex.Message.Contains("统计无效")) {}
        }
        int attempts=0;
        long? pulse=WorkerHealth.ReadPulseAsync(()=>++attempts<3 ? throw new IOException() : 42,default).GetAwaiter().GetResult();
        Check(pulse==42 && attempts==3,"Heartbeat retry");
        for (int i = 0; i < 3; ++i)
        {
            Check(DialogInterceptor.WaitForRender("Worker", " ", i), "Blank body was accepted");
            Check(DialogInterceptor.WaitForRender("", "Continue?", i), "Blank title was accepted");
        }
        Check(!DialogInterceptor.WaitForRender("", "", 3), "Unbounded render wait");
        Check(!DialogInterceptor.WaitForRender("Worker", "Continue?", 1), "Rendered body ignored");
        Check(DialogInterceptor.YesNoAnswer(true, true, "Worker", "") == 7, "Blank macro prompt approved");
        Check(DialogInterceptor.YesNoAnswer(true, true, "", "继续？") == 7, "Blank title approved");
        Check(DialogInterceptor.YesNoAnswer(true, false, "Worker", "") == null, "Blank custom dialog submitted");
        Check(DialogInterceptor.YesNoAnswer(false, true, "", "") == null, "Blank question silently declined");
        Check(DialogInterceptor.YesNoAnswer(true, true, "Worker", "保存更改？") == 7, "Save prompt accepted");
        Check(DialogInterceptor.YesNoAnswer(false, true, "Worker", "Continue?") == 7, "Out-of-macro approval");

        var group = new ShardVerification(3);
        Check(group.Check(1, 0, 0, 0, []) != null, "Zero traversal passed");
        Check(group.Check(1, 9, 0, 9, []) != null, "Zero count passed with assigned steps");
        Check(group.Check(1, 7, 2, 9, []) != null, "Short traversal passed");
        Check(group.Check(1, 8, 3, 9, []) != null, "Short traversal with matching count passed");
        Check(group.Check(1, 9, 3, 9, [], 8) != null, "In-flight scene passed");
        Check(group.Check(1, 9, 3, 9, []) == null, "Valid retry rejected");
        Check(group.Check(2, 2, 0, 2, []) != null, "Launched empty shard accepted");
        Check(group.Check(2, 2, 0, 9, []) != null, "Short return misclassified as unassigned");
        Check(group.Check(1, 9, 2, 9, [5]) == null, "Isolated step counted");
        Check(group.Check(1, 9, 0, 9, [5]) != null, "Remaining steps ignored");
        int[] completed = [3, 0, 3];
        Check(Enumerable.Range(0, 3).Where(i => group.Check(i,9,completed[i],9,[]) != null)
            .SequenceEqual([1]), "Mixed zero/healthy shard identification");

        var shortVisit = group.ExpectedTotalAsync(0, 3, CancellationToken.None);
        var fullVisit = group.ExpectedTotalAsync(1, 9, CancellationToken.None);
        Check(!shortVisit.IsCompleted && !fullVisit.IsCompleted, "Barrier skipped a peer");
        group.Release(2); // A failed peer must never deadlock healthy workers.
        var totals = Task.WhenAll(shortVisit, fullVisit).WaitAsync(TimeSpan.FromSeconds(2)).GetAwaiter().GetResult();
        Check(totals.SequenceEqual(new[] { 9, 9 }), "Barrier did not publish peer total");
        Check(group.ExpectedTotalAsync(0, 12, CancellationToken.None).GetAwaiter().GetResult() == 12 &&
              group.ExpectedTotalAsync(1, 9, CancellationToken.None).GetAwaiter().GetResult() == 12,
              "Retry lost the maximum observed traversal");
        using var cancellation = new CancellationTokenSource();
        var pending = new ShardVerification(2).ExpectedTotalAsync(0, 4, cancellation.Token);
        cancellation.Cancel();
        try
        {
            _ = pending.WaitAsync(TimeSpan.FromSeconds(2)).GetAwaiter().GetResult();
            throw new InvalidOperationException("Barrier ignored cancellation");
        }
        catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { }
        VerifyLiveProgress();
        Console.WriteLine("PASS delayed dialogs, strict zero and short shard detection, independent heartbeat, cancellation");
    }

    private static void VerifyLiveProgress()
    {
        var folder = Directory.CreateTempSubdirectory("ShardPulse-");
        var logs = new List<string>();
        var attempt = new ShardAttempt(Path.Combine(folder.FullName, "batch.xlsb"), 0, 0, 0, [], logs.Add);
        try
        {
            var meter = new CalculationProgress(3, 9);
            var last = meter.Update(0, false);
            Check(!attempt.HadPulse && attempt.CompletedSteps == 0, "Phantom heartbeat");
            // Simulate a sharing violation: progress must not wait for a save
            // or be treated as a trusted restart boundary.
            using (File.Open(attempt.Checkpoint + ".new", FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                attempt.Commit(0, 1, 0, 0);
                Check(attempt.HadPulse && attempt.InFlightStep == 1, "Missing first in-flight step");
                for (int n = 1; n <= 3; n++)
                {
                    attempt.Commit(0, 0, n, 0);
                    double now = meter.Update(attempt.CompletedSteps, false);
                    Check(attempt.CompletedSteps == n && now > last && attempt.InFlightStep == 0,
                        "Checkpoint lock stopped live completion reporting");
                    last = now;
                }
                Check(logs.Count > 0 && attempt.ReadCommitted().LastSavedStep == 0, "Unexpected durable checkpoint");
            }
            attempt.Finish(new[] { 9, 3 });
            Check(attempt.ReadCommitted() == new ShardCheckpoint(0, 0, 3, 0, 9), "Final checkpoint not recovered");
        }
        finally { folder.Delete(true); }
    }
}
