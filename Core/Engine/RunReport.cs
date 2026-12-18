using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelTurboRunner.Core.Engine;

internal sealed class RunReport(string model, string macro, DateTime started, int requested, double target, int? recommended = null)
{
    private readonly List<string> _lines = [];
    internal string DefaultName => $"{Path.GetFileNameWithoutExtension(model)}_RunLog_{started:yyyyMMdd_HHmmss}.md";
    internal void Append(string line) => _lines.Add(line);
    internal string Render(RunAudit audit, DateTime ended, string output, string status)
    {
        var text = new StringBuilder();
        void Line(string value = "") => text.AppendLine(value);
        static string Escape(string value) => value.Replace("|", "\\|").ReplaceLineEndings(" ");
        static string Num(double value) => value.ToString("R", CultureInfo.InvariantCulture);
        void Field(string name, string value) => Line($"| {name} | {Escape(value)} |");
        void Code(string content)
        {
            string fence = new('~', Math.Max(3, 1 + Regex.Matches(content,"~+", RegexOptions.NonBacktracking).Select(x=>x.Length).DefaultIfEmpty().Max()));
            Line(fence + "text");
            Line(content);
            Line(fence);
        }
        var scenes = audit.Scenes.OrderBy(s => s.Scene).ThenBy(s=>s.Worker).ThenBy(s=>s.Local).ToArray();
        var degraded = scenes.Where(s=>s.Degraded).ToArray();
        var divergent = scenes.Where(s=>s.Divergence != null).ToArray();
        string tol = SceneResult.Number(target);
        Line("# ExcelTurboRunner 运行审计");
        Line();
        Line("## 1. 运行总览");
        Line();
        Line("| 项目 | 记录 |");
        Line("| --- | --- |");
        Field("模型", Path.GetFileName(model));
        Field("宏", macro);
        Field("开始时间", started.ToString("yyyy-MM-dd HH:mm:ss.fff"));
        Field("结束时间", ended.ToString("yyyy-MM-dd HH:mm:ss.fff"));
        Field("总耗时", $"{(ended-started).TotalSeconds:F3} 秒");
        Field("推荐 / 请求 / 实际 Worker", $"{recommended?.ToString() ?? "—"} / {requested} / {audit.Workers}");
        bool mixed = scenes.Any(s => s.ToleranceRatio.HasValue);
        Field("绝对容差", tol);
        if (mixed) Field("逐锚点混合容差", $"{tol} + {Solver.FixedPointAccelerator.RelativeTolerance:G} × max(1, abs(x))");
        if (!audit.IncompleteShards.IsEmpty)
            Field("完整性", "<span style=\"color:#B3261E\"><strong>存在漏算分片，结果不完整</strong></span> · Worker " +
                string.Join("、",audit.IncompleteShards.Keys.Order()));
        if (!audit.UnassignedShards.IsEmpty)
            Field("无归属步（未计入完整分片）", "Worker " + string.Join("、",audit.UnassignedShards.Keys.Order()));
        Field("完整分片 / 异常分片", $"{audit.Finished} / {audit.Errors.Count}");
        Field("Worker 故障次数", Math.Max(audit.Failures.Count, audit.Errors.Count).ToString());
        var handoffs = audit.Handoffs.ToArray();
        var poisons = audit.Poison.OrderBy(x=>x.Scene).ToArray();
        Field("Worker 自动重启 / 空闲补位", $"{handoffs.Count(x=>!x.Reused)} / {handoffs.Count(x=>x.Reused)}");
        Field("断点续算恢复步号", handoffs.Length == 0 ? "0" : string.Join("、",handoffs.Select(h=>$"Shard {h.Shard} → {h.Resume}")));
        Field("隔离跳过场景", poisons.Length == 0 ? "0" : string.Join("、",poisons.Select(x=>x.Scene)));
        if (poisons.Length > 0)
            Field("隔离原因", string.Join("、",poisons.Select(x=>$"Shard {x.Shard} · Scene {x.Scene} · {x.Reason}")));
        Field("任务状态", status);
        Field("输出文件", string.IsNullOrEmpty(output) ? "未生成" : output);
        Field("周期裁决 / 原生尝试", $"{scenes.Count(x=>x.Period>0)} / {scenes.Count(x=>x.Native)}");
        Field("[发散/无有限解]", divergent.Length.ToString());
        if (audit.Formula.AuditLocation.Length > 0) Field("结果内审计位置", audit.Formula.AuditLocation);
        if (scenes.Any(x=>x.Residual>=0)) Field("最大真残差", Num(scenes.Max(x=>x.Residual)));
        var measured = scenes.Where(s=>s.Residual>=0 && s.RelativeResidual.HasValue).ToArray();
        if (measured.Length > 0)
        {
            Field("最大相对残差", Num(measured.Max(s=>s.RelativeResidual!.Value)));
            Field("最大残差 / 对应锚点容差", Num(measured.Max(s=>s.ToleranceRatio ?? 0)));
        }
        Line();
        var f=audit.Formula;
        Line("## 公式提速与纯算统计");
        Line();
        Line("| 项目 | 记录 |");
        Line("| --- | --- |");
        Field("场景配置",f.Scenario);
        Field("总公式格数",f.Total.ToString());
        Field("内存哈希直算 / 命中率",$"{f.Direct} / {(double)f.Direct/Math.Max(1,f.Total):P2}");
        Field("哈希索引数",f.Indexes.ToString());
        Field("静态消解 INDIRECT / OFFSET",$"{f.Indirect} / {f.Offset}");
        Field("整列裁边",f.Clips.ToString());
        Field("无头 Excel 兜底格数",f.Fallback.ToString());
        Field("行切片 Worker 数",f.Slices.ToString());
        Field("瘦身剥离公式数",f.Stripped.ToString());
        Field("输出文件重算模式",f.OutputCalculation);
        Field("合并后局部刷新工作表", f.RefreshedSheets.ToString());
        if (audit.Timing is { Rounds: > 0 } sample)
        {
            double ms = 1000d / sample.Rounds;
            Field("计时轮数",sample.Rounds.ToString());
            Field("每轮锚点写入",$"{sample.WriteSeconds * ms:F4} ms");
            Field("每轮 Excel 重算",$"{sample.CalcSeconds * ms:F4} ms");
            Field("每轮写入与重算合计",$"{(sample.CalcSeconds+sample.WriteSeconds) * ms:F4} ms");
            Field("跳过未变动锚点写入",sample.Skipped.ToString());
            Field("母本冷重试",sample.ColdRetries.ToString());
        }
        foreach(var (stage,ms) in f.Times) Field(stage,$"{ms} ms");
        Line();
        Line("## 2. 收敛精度阶梯分布");
        Line();
        var counts = audit.LoopCounts.Values.Distinct().ToArray();
        int? missing = null;
        if (poisons.Length > 0 && audit.LoopCounts.Count == audit.Workers) missing = poisons.Length;
        else if (audit.Errors.IsEmpty && audit.IncompleteShards.IsEmpty && audit.Finished + audit.UnassignedShards.Count == audit.Workers && audit.Finished > 0) missing = 0;
        else if (counts.Length == 1 && scenes.Length > 0 && scenes.All(x=>x.Scene>=1 && x.Scene<=counts[0]) &&
                 scenes.DistinctBy(x=>x.Scene).Count() == scenes.Length)
            missing = counts[0] - scenes.Length;
        int total = scenes.Length + (missing ?? 0);
        Line("| 精度档位 | 场景数 | 占比 |");
        Line("| --- | ---: | ---: |");
        void Row(string name, int count) => Line($"| {name} | {count} | {(total == 0 ? "—" : (count*100.0/total).ToString("F2", CultureInfo.InvariantCulture)+"%")} |");
        Row(mixed ? "逐锚点混合容差（精确达标）" : $"≤ {tol}（精确达标）", scenes.Count(x=>x.Residual>=0 && !x.Degraded));
        foreach (var group in degraded.Where(x=>x.Divergence == null).GroupBy(x=>x.Tier).OrderBy(g=>g.Min(x=>x.Residual)))
            Row(group.Key + " 档位（降级保留）",group.Count());
        if (divergent.Length > 0) Row("[发散/无有限解]（原生保留）", divergent.Length);
        Row("无活动环（未验真）", scenes.Count(x=>x.Residual<0 && x.Divergence == null));
        if (missing.HasValue) Row("执行异常 / 未完成", missing.Value);
        else Line("| 执行异常 / 未完成 | 未知 | — |");
        Line();
        Line($"按 {scenes.Length} 次已记录的求解调用统计。每次取同步后所有循环锚点的最大绝对残差。相同场景有多次重算时逐次列示。");
        if (mixed) Line("相对残差按每格绝对残差除以 max(1, abs(x)) 计算。各项最大值可来自不同锚点，所有锚点同时通过才计为达标。");
        var scaled = measured.Where(s=>!s.Degraded && s.Residual > s.Target).ToArray();
        if (scaled.Length > 0)
        {
            Line();
            Line($"<details><summary>超过绝对容差但通过混合容差的 {scaled.Length} 次求解</summary>");
            Line();
            Line("| Scene | Worker | 最大绝对残差 | 最大相对残差 | 最大容差比 | 最大绝对残差所在格 | 步数 |");
            Line("| ---: | ---: | ---: | ---: | ---: | --- | ---: |");
            foreach (var s in scaled)
                Line($"| {s.Scene} | {s.Worker} | {Num(s.Residual)} | {s.RelativeResidual:R} | {s.ToleranceRatio:R} | {Escape(s.Cell)} | {s.Steps} |");
            Line();
            Line("</details>");
            Line();
        }
        if (scenes.Length == 0) Line($"没有求解残差记录。进度文件记录 {audit.Progress.Sum()} 个计算步。");
        if (!audit.Errors.IsEmpty)
            Line(missing.HasValue ? "未完成数由正常分片遍历的总步数减去已记录场景数推算。已求解的场景仍需核对实际回写。" :
                "宏未提供可核实的总步数，占比仅以已记录的调用为分母。");
        Line();
        Line("## 3. 精度降级与报错明细");
        Line();
        if (degraded.Length == 0) Line("无降级记录。");
        else
        {
            Line("| Scene | Worker | 分片内序号 | 目标 | 保留档位 | 绝对残差 | 相对残差 | 最大容差比 | 最差格 | 求解步数 | 原生尝试 | 周期 |");
            Line("| ---: | ---: | ---: | --- | --- | ---: | ---: | ---: | --- | ---: | --- | ---: |");
            foreach (var s in degraded)
                Line($"| {s.Scene} | {s.Worker} | {s.Local} | {tol} | {s.Tier} | {Num(s.Residual)} | {s.RelativeResidual:R} | {s.ToleranceRatio:R} | {Escape(s.Cell)} | {s.Steps} | {(s.Native?"是":"否")} | {s.Period} |");
        }
        Line();
        if (divergent.Length > 0)
        {
            Line("### [发散/无有限解]");
            Line("以下场景触发连续发散早停，未计入达标。该诊断依据实测迭代轨迹，不能据此断定方程无解。");
            foreach (var s in divergent)
                Line($"- Scene {s.Scene} · Worker {s.Worker} · 原生保留残差 {Num(s.Residual)} · {Escape(s.Divergence!)}");
            Line();
        }
        Line("### 分片容错轨迹");
        Line();
        foreach (var item in audit.IncompleteShards.OrderBy(e=>e.Key))
            Line($"- **漏算分片 · Worker {item.Key}** · {Escape(item.Value)}");
        if (handoffs.Length == 0) Line("自动重启 0 次，空闲补位 0 次。");
        foreach (var h in handoffs)
            Line($"- Shard {h.Shard} · Attempt {h.Attempt} · PID {h.Pid} · {(h.Reused?"空闲补位":"自动重启")} · {(h.Resume==0?"从头重放":$"从全局步 {h.Resume} 之后续算")} · {Escape(h.Reason)}");
        foreach (var p in poisons)
            Line($"- **[毒丸场景跳过] Shard {p.Shard} · Scene {p.Scene}** · {Escape(p.Reason)}");
        Line();
        if (audit.Errors.IsEmpty && audit.Failures.IsEmpty) Line("无 Worker 报错。");
        foreach (string error in audit.Failures) Code(error);
        foreach (var error in audit.Errors.OrderBy(x=>x.Key))
        {
            if (audit.Failures.Contains(error.Value)) continue;
            Line($"### Worker {error.Key} 报错原文");
            Code(error.Value);
        }
        Line();
        Line("## 4. 完整运行时间轴");
        Line();
        Code(string.Join(Environment.NewLine,_lines));
        return text.ToString();
    }
}
