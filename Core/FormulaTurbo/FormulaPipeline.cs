using System.Diagnostics;
using System.IO;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

public sealed partial class ExcelWorkerPool
{
    private async Task<string> RunFormulasAsync(string source,string input,bool binary,MacroTarget target,int cores,
        Func<string,string> temp,CancellationToken token)
    {
        var stats=Audit.Formula;
        var clock=Stopwatch.StartNew();
        var settings=target.Iteration??new IterationSettings(false,100,1E-10);
        Progress?.Invoke("读取公式与跨表依赖",6,null);
        FormulaBook model;
        if(binary)
        {
            await EnsureWorkersAsync(1,token);
            model=await _workers[0].WithFormulaCopy(input,1,settings,token,(_,book,_)=>NativeBlocks.ReadBinary(book,token));
            if (target.Accelerate && settings.Enabled)
            {
                var original = WorkbookSource.Read(input, stream =>
                {
                    using var zip = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read, true);
                    return WorkbookInspection.Read(zip).Settings;
                }, token);
                model.OriginalMaxIterations = original?.MaxIterations ?? 100;
                model.OriginalMaxChange = original?.MaxChange ?? 0.001;
            }
        }
        else model=FormulaBook.Read(input,token);
        stats.Total=model.Formulas.Count;
        stats.Times["解析与依赖图"]=clock.ElapsedMilliseconds;
        clock.Restart();
        Log($"[全表公式重算] 工作表 {model.Sheets.Count} 张 · 公式 {stats.Total} 格 · 候选环 {model.Graph.Cycles.Count} 个。源工作簿宏与事件均禁用。");
        Progress?.Invoke("按依赖层级并行求值",22,null);
        var calculator=new MemoryCalculator(model);
        bool safe=!model.HasArrays&&!model.Sensitive&&!settings.Enabled;
        // Excel COM has no setter for a formula's cached value. On a binary
        // workbook only cells explicitly selected for conversion may be frozen.
        bool binaryThin=binary&&target.Thin&&model.Bands.Count>0&&safe;
        Dictionary<CellId,object> values=target.Optimize&&safe&&(!binary||binaryThin)?calculator.Compute(cores,stats,token):[];
        if(binary)
        {
            values=values.Where(p=>model.Bands.TryGetValue(p.Key.Sheet,out var band)&&p.Key.Row>band.KeepThrough&&
                p.Value is double or bool).ToDictionary();
            stats.Direct=values.Count;
            if(!binaryThin)Log("[XLSB] 保留二进制公式结构，缓存由 Excel 原生重算并保存。");
        }
        stats.Fallback=stats.Total-stats.Direct;
        foreach(var issue in model.Diagnostics.Take(5)) Log("[公式解析降级] "+issue);
        Log($"[内存直算] {stats.Direct}/{stats.Total} · 索引 {stats.Indexes} · INDIRECT {stats.Indirect} · OFFSET {stats.Offset} · 整列裁边 {stats.Clips} · Excel 补算 {stats.Fallback}");
        stats.Times["内存直算"]=clock.ElapsedMilliseconds;
        string completed=temp("result"+Path.GetExtension(source));
        if(binary||stats.Fallback>0||settings.Enabled||!target.Optimize)
        {
            clock.Restart();
            Progress?.Invoke("准备隔离计算副本",45,null);
            var jobs=target.Optimize&&cores>1&&(!binary||binaryThin)&&!settings.Enabled
                ? SlicePlan.Create(model,values,cores,token):[];
            int count=Audit.Workers=Math.Max(1,jobs.Count);
            await EnsureWorkersAsync(count,token);
            var worker=_workers[0];
            string master=temp("formula.xlsb");
            if(binary)File.Copy(input,master);
            else
            {
                string calculationSource=input;
                if(target.SlimWorkbook)
                {
                    var jobId=Guid.Parse(Path.GetFileName(Path.GetDirectoryName(input))!);
                    calculationSource=WorkbookSlimmer.CreateWorkerCopy(input,jobId,0);
                    temp(Path.GetFileName(calculationSource));
                }
                await worker.ConvertBinaryCopyAsync(calculationSource,master,token,50);
            }
            stats.Times["进程启动与二进制副本"]=clock.ElapsedMilliseconds;
            clock.Restart();
            async Task<Dictionary<CellId,object>> CalculateAsync(bool optimize)
            {
                if(optimize && jobs.Count>0)
                {
                    Progress?.Invoke("按行并行补算",57,null);
                    var pieces=await Task.WhenAll(jobs.Select((job,i)=>
                    {
                        var path=temp($"section_{i}.xlsb");
                        File.Copy(master,path);
                        return _workers[i].WithFormulaCopy(path,count,settings,token,(_,book,_)=>job.Calculate(book,token));
                    }));
                    foreach(var piece in pieces)foreach(var entry in piece)values[entry.Key]=entry.Value;
                    stats.Slices=jobs.Count;
                    Log($"[按行补算] {jobs.Count} 个 Worker，{pieces.Sum(p=>p.Count)} 格。");
                }
                Progress?.Invoke("刷新全部下游依赖",72,null);
                temp("formula.progress");
                var remaining=await worker.WithFormulaCopy(master,1,settings,token,(application,book,helper)=>
                {
                    if(optimize && jobs.Count>0 && model.Inputs.Count>0)SlicePlan.ApplyTables(book,model,values,token);
                    if(optimize && binaryThin)
                    {
                        var freeze=values.Where(p=>model.Bands.TryGetValue(p.Key.Sheet,out var band)&&p.Key.Row>band.KeepThrough&&
                            p.Value is double or bool).ToDictionary();
                        stats.Stripped=NativeBlocks.Transfer(book,freeze,token);
                    }
                    if(optimize && !binary && safe)
                    {
                        NativeBlocks.Transfer(book,values.Where(p=>p.Value is double or bool || p.Value is string {Length:>0})
                            .ToDictionary(),token);
                        if(target.Optimize)NativeBlocks.Optimize(book,model,calculator,stats,false,values,token);
                    }
                    if(target.Accelerate&&settings.Enabled)worker.SolveCopy(application,book,helper,model,settings,Audit);
                    else ((dynamic)application).CalculateFull();
                    token.ThrowIfCancellationRequested();
                    if(binary && !(target.Accelerate&&settings.Enabled))
                    {
                        if(target.Thin)NativeBlocks.Thin(book,model,stats,token);
                        ExcelWorker.SaveManual(application,book);
                        return new Dictionary<CellId,object>();
                    }
                    return NativeBlocks.Fetch(book,NativeBlocks.AllResults(model).Where(id=>!values.ContainsKey(id)),token);
                });
                return remaining;
            }
            try
            {
                var remaining=await CalculateAsync(target.Optimize);
                foreach(var entry in remaining)values[entry.Key]=entry.Value;
            }
            catch(Exception ex) when(!token.IsCancellationRequested && target.Optimize && !settings.Enabled &&
                (!binary||binaryThin) && ex is System.Runtime.InteropServices.COMException or NotSupportedException)
            {
                Log($"[副本优化] Excel 未接受分块或静态改写，在干净副本上重新计算。{ExceptionDetails.Describe(ex)}");
                values.Clear();
                stats.Stripped=stats.Slices=stats.Direct=stats.Indirect=stats.Offset=stats.Clips=0;
                stats.Fallback=stats.Total;
                values=await CalculateAsync(false);
            }
            if(binary)
            {
                if(target.Accelerate&&settings.Enabled)
                {
                    // Binary Excel caches cannot be assigned separately from the formula.
                    // Seed the clean workbook from solved values and restore its own equations before saving.
                    File.Copy(input,completed);
                    await worker.WithFormulaCopy(completed,1,settings,token,(application,book,_)=>
                    {
                        NativeBlocks.SeedCycles(book,model,values,token);
                        ((dynamic)application).CalculateFull();
                        if(target.Thin)NativeBlocks.Thin(book,model,stats,token);
                        ResultAudit.AddBinarySheet(book, Audit, token);
                        ExcelWorker.SaveManual(application,book);
                        return true;
                    });
                }
                else File.Copy(master,completed);
            }
            if(binary)
            {
                bool hasCode;
                using(var zip=System.IO.Compression.ZipFile.OpenRead(input))hasCode=zip.GetEntry("xl/vbaProject.bin")!=null;
                if(hasCode)RestoreOriginalProject(input,completed,input);
            }
            stats.Times["Excel 补算"]=clock.ElapsedMilliseconds;
            Audit.Finished=count;
            await StopWorkersAsync();
        }
        clock.Restart();
        Progress?.Invoke("写回缓存并保留原始计算设置",90,null);
        if(!binary)UnifiedResultWriter.SaveXml(input,completed,model,values,target.Thin,stats,token);
        UnifiedResultWriter.RestoreCalculation(input,completed,stats,Audit);
        if (stats.AuditLocation.Length > 0) Log($"[结果审计] {stats.AuditLocation}");
        string output=Publish(source,completed,token,false);
        stats.Times["保存与发布"]=clock.ElapsedMilliseconds;
        LastWrittenSheetCount=model.Formulas.Keys.Select(c=>c.Sheet).Distinct().Count();
        Log("[公式提速与纯算统计] "+stats.Summary+" · "+stats.OutputCalculation);
        Log($"已输出 {output}");
        return output;
    }
}
