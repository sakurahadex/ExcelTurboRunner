#if COLUMNAR_TEST
extern alias Shell;
using System.Diagnostics;
using System.Windows;
using System.Windows.Threading;
using Shell::ExcelTurboRunner.Core.Interop;
using Shell::ExcelTurboRunner.UI;

namespace ExcelTurboRunner.Core.Columnar;

internal static class WindowProbe
{
    internal static void Run(string large,string sample)
    {
        using var job=new JobObjectManager();
        var app=new Application { ShutdownMode=ShutdownMode.OnExplicitShutdown };
        var vm=new MainViewModel(job,()=>new(8,16,128));
        var window=new MainWindow(vm) { ShowInTaskbar=false,WindowStartupLocation=WindowStartupLocation.Manual, Left=-5000 };
        Exception? failed=null;
        window.Loaded+=async (_,_)=>{
            try
            {
                var timer=new DispatcherTimer { Interval=TimeSpan.FromMilliseconds(25) };
                int ticks=0;
                timer.Tick+=(_,_)=>ticks++;
                async Task Until(string phrase)
                {
                    var t=Stopwatch.StartNew();
                    while(!vm.Preview.Contains(phrase) && t.ElapsedMilliseconds<5000)await Task.Delay(12);
                    if(!vm.Preview.Contains(phrase))throw new Exception(vm.Preview);
                }
                await vm.LoadAsync(large);
                timer.Start();
                await Until("已归并 200 个列块");
                var stop=Stopwatch.StartNew();
                await vm.ReleaseFileCommand.ExecuteAsync(null);
                using(File.Open(large,FileMode.Open,FileAccess.ReadWrite,FileShare.None)){}
                if(vm.HasFile || vm.Preview.Length!=0 || stop.ElapsedMilliseconds>=500 || ticks<2)
                    throw new Exception($"UI cancellation {stop.ElapsedMilliseconds}, ticks={ticks}");
                Console.WriteLine($"PASS live window released file in {stop.Elapsed.TotalMilliseconds:F2} ms; dispatcher ticks={ticks}");
                ticks=0;
                await vm.LoadAsync(large);
                await Until("列式检查引用完成");
                Console.WriteLine($"PASS dispatcher ticks={ticks} {vm.Preview}");
                timer.Stop();
                if(ticks<10 || !vm.PurePreset)throw new Exception("dispatcher stalled");
                await vm.LoadAsync(sample);
                await Until("列式检查引用完成");
                Console.WriteLine(vm.Preview);
                if(vm.WorkerHint.Contains("进程") || !vm.WorkerHint.Contains("计算线程"))
                    throw new Exception(vm.WorkerHint);
                vm.Cores=Math.Min(vm.MaxCores,4);
                Console.WriteLine($"PASS C# thread recommendation, manual={vm.Cores}, {vm.WorkerHint}");
                await vm.RunCommand.ExecuteAsync(null);
                if(vm.Logs.Any(l=>l.Message.Contains("内存预算约容纳")||l.Message.Contains("单进程预计")))
                    throw new Exception("Excel memory estimate in columnar log");
                if(vm.NativeAudit || !vm.LastReport!.Contains("[优化]") || !vm.LastReport.Contains("[独立单格自检]") || !vm.HasResult || !vm.LastReport!.Contains("列式直算 M3") || vm.WorkerCount!=0 || vm.Progress!=100)
                    throw new Exception("M3 UI run "+vm.Phase+string.Join("\n",vm.Logs.Select(l=>l.Message).TakeLast(5)));
                using(File.Open(vm.Output,FileMode.Open,FileAccess.ReadWrite,FileShare.None)){}
                Console.WriteLine($"PASS M3 from WPF, unlocked {vm.Output}");
                await vm.ReleaseFileCommand.ExecuteAsync(null);
            }
            catch(Exception e){failed=e;}
            finally {await vm.DisposeAsync();app.Shutdown();}
        };
        app.Run(window);
        if(failed!=null)throw failed;
    }
}
#endif
