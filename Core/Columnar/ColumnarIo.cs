using System.IO;
using System.IO.Compression;
using ExcelTurboRunner.Core.Engine;

namespace ExcelTurboRunner.Core.Columnar;

internal static class ColumnarIo
{
    public static int Parallelism
    {
        get
        {
            long mb=SystemCapacity.Read().AvailablePhysicalMB;
            return Math.Min(Math.Clamp(Environment.ProcessorCount,1,4),mb<0?2:(int)Math.Clamp(mb/384,1,4));
        }
    }

    internal static FileStream Read(string path)=>new(path,FileMode.Open,FileAccess.Read,
        FileShare.ReadWrite|FileShare.Delete,131072,FileOptions.SequentialScan);

    public static void ForEach<T>(IEnumerable<T> items,CancellationToken token,Action<T,CancellationToken> work)
    {
        using var stop=CancellationTokenSource.CreateLinkedTokenSource(token);
        try
        {
            Parallel.ForEach(items,new ParallelOptions{MaxDegreeOfParallelism=Parallelism,CancellationToken=stop.Token},item=>
            {
                try { work(item,stop.Token); }
                catch(OperationCanceledException) when(stop.IsCancellationRequested){throw;}
                catch {stop.Cancel();throw;}
            });
        }
        catch(AggregateException ex)
        {
            token.ThrowIfCancellationRequested();
            var cause=ex.Flatten().InnerExceptions.FirstOrDefault(e=>e is not OperationCanceledException)??ex;
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(cause).Throw();
        }
        token.ThrowIfCancellationRequested();
    }
}
