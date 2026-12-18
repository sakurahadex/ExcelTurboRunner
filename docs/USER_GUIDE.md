# ExcelTurboRunner v1.0.0 user guide

[简体中文](USER_GUIDE.zh-CN.md) · [Home](../README.md) · [MIT license](../LICENSE)

**First time here? Start with [Download and verification](#download).** Before running a reporting batch, try a small sample. Check a total, the detail row count and a boundary case. Keep the original workbook as your baseline.

## 1. Choose a mode in 30 seconds

| What you need to do | Select | Files and Excel requirements |
|---|---|---|
| Change inputs for each scenario, run VBA or solve circular references | **Macro & Iteration** | Requires desktop Excel. Run macros in `.xlsm` or `.xlsb`. Recalculation only for `.xlsx` |
| Recalculate hundreds of thousands to millions of formulas, lookups and conditional totals without running macros | **Columnar Engine** | In-memory calculation for `.xlsx` and `.xlsm`. No Excel needed if all operations are supported. Native fallback and Excel Sample Audit require Excel |
| Run a macro that relies on large lookup tables or detailed calculations | **Hybrid Engine** | Requires desktop Excel. Macros in `.xlsm` and `.xlsb`, recalculation only for `.xlsx`. This preset enables iteration and working-copy optimizations in the macro pipeline |

**To update formulas only**, select the workbook recalculation entry and choose Columnar Engine. This skips VBA even if the file contains macros. Binary `.xlsb` files always use the Excel-backed path. Hybrid Engine does not independently calculate the workbook twice.

## 2. Switches at a glance

Choose a preset first. Changing individual options can clear its highlight. Before starting, check the selected entry and the switches. Some options apply only to a specific calculation path.

| Guidance | Switch | When to use it |
|---|---|---|
| 🟢 Usually on | Slim copy | Reduces printer settings and external link updates in the working copy. Refresh external data in Excel and save first if current values are required |
| 🟢 Usually on | Freeze display | Avoids unnecessary screen updates during batches. Test macros that depend on the visible interface on a small sample first |
| 🟢 Usually on | Optimize working copy | Uses indexes and bounded ranges where applicable. Turn it off for a diagnostic comparison |
| 🟡 As needed | Iterative calculation | Enable only for intentional circular references. Maximum iterations sets a budget. Maximum change sets the stopping tolerance. Reaching the limit does not establish convergence |
| 🟡 As needed | Superlinear Extrapolation (Aitken / Anderson) | Use with iteration. Review residuals and missed accuracy targets as well as elapsed time |
| 🟡 As needed | Fold consecutive Calculate calls | Use only when repeated calculations are equivalent. Disable if each call changes state or generates new random values |
| 🟡 As needed | Excel Sample Audit | Recommended before submitting or auditing columnar results. Uses desktop Excel to check selected cells in addition to the built-in checks. Passing a sample does not validate every cell |
| 🔴 Off by default | Compact sheets over 1,000 rows | Eligible detail blocks retain the first 10 formula rows. From row 11 onward formulas may become static values. Leave off if the recipient needs to change inputs, trace formulas or recalculate |
| 🔴 Off by default | Enable worksheet events | Use only when the macro requires event handlers. They may edit other cells or trigger additional actions |
| 🔴 Off by default | Auto-confirm (trusted macros only) | Authorize only reviewed macros. Changing or reloading the workbook clears permission. Dangerous wording is filtered, but detection is incomplete. Never enable for an unknown file |

## 3. Four steps to a reviewable result

1. **Save and load.** Save your changes in Excel and drop the workbook into the window. The application reads the source, works on copies and saves a separate output. You can usually leave Excel open. Only saved changes are visible. If another program holds an exclusive lock, release it and choose Reload.
2. **Check the target.** Select a macro or workbook recalculation, choose a preset and check the preview for missing sheets. Start with the recommended worker count for independent cases. Use one worker if a row needs the previous row's result.
3. **Run and monitor.** Look for an increasing completed-step count. When the total is unknown, a moving bar shows activity only. Avoid editing the source during the run.
4. **Review and archive.** Choose Open result, or hold Shift while clicking to locate it. Choose Save Run Log and keep the report with its output. Remove sensitive paths, macro names and dialog text before sharing.

### What to check in the Run Log

Some diagnostic text and report labels are in Chinese.

| Section | Review |
|---|---|
| Overview and completeness (运行总览) | Confirm the target and output path. Check failed shards, skipped cases and recovery points. Compare unique scenario IDs with the input list. Hold submission if cases are missing, skipped or no output was produced |
| Cycle decisions and native attempts (周期裁决 / 原生尝试) | A native attempt means Excel was asked to retry. Check the final accuracy of that case before judging the outcome |
| Accuracy and divergence (精度 / 发散) | Review the tolerance, maximum residual and counts of downgraded or divergent cases. Look up the scenario and worst cell. Recheck downgraded cases in Excel and refer divergent cases to the model owner |
| Self-check and sample audit (自检 / 抽样复核) | Check sample size, unverified cells, mismatches and any reported errors. A disabled or empty audit has no measured error. Investigate mismatches by address, input version and external link cache |

**Example.** A batch has 100 input cases and 100 output rows but only 99 distinct case IDs. Investigate both duplicates and omissions even if every sampled cell matched.

<a id="download"></a>
## 4. Download and verification

Choose one ZIP for 64-bit Windows. **Portable (recommended)** includes .NET and needs no separate .NET 8 installation. **Lite** requires the x64 .NET 8 Desktop Runtime or a compatible newer desktop runtime. Excel requirements are listed in section 1.

Get the ZIP and `SHA256SUMS.txt` from the same trusted release. Open PowerShell in your download folder. For Lite, change `Portable` to `Lite` on the first line.

```powershell
$zip = 'ExcelTurboRunner-v1.0.0-Portable-win-x64.zip'
$lines = @(Get-Content -LiteralPath 'SHA256SUMS.txt' | Where-Object { ($_ -split '\s+', 2)[1] -ceq $zip })
if ($lines.Count -ne 1) { throw 'Missing or duplicate checksum' }
$expected = ($lines[0] -split '\s+', 2)[0]
if ((Get-FileHash -Algorithm SHA256 -LiteralPath $zip).Hash -ne $expected) { throw 'SHA-256 mismatch' }
'OK'
```

After `OK`, extract the entire ZIP. Keep the DLLs, JSON files and docs folder together, then start `ExcelTurboRunner.exe`. Stop if verification fails and check the source. A matching hash confirms agreement with the checksum list. It cannot authenticate that list.

## 5. Troubleshooting

**What if Windows SmartScreen or antivirus flags the download?**  
A new application may have limited download reputation. Keep protection enabled. Check the source and hash, ask your security team to investigate, or build from the MIT-licensed source. Calculation runs locally and requires no network connection or workbook upload. Macros, add-ins, links and system security checks can independently use the network. See [Windows application reputation](https://learn.microsoft.com/en-us/windows/security/operating-system-security/virus-and-threat-protection/microsoft-defender-smartscreen/).

**Why is the worker count locked at one?**  
Running totals, dynamic writes or unproven independence can require serial execution. Read the reason below the worker slider and find the indicated line in the source preview. Even a safe batch may use fewer workers if it has too few steps.

**What about .xlam add-ins and linked workbooks?**  
A separate Excel process may not load the add-ins used in your desktop session. Check versions, permissions, link paths and cache dates. Refresh and save dependencies in a controlled environment and compare key cells. Do not use results with missing functions, broken references or stale data. Portable includes neither Excel nor your add-ins.

**Why can Stop take time?**  
Columnar cancellation checkpoints usually respond in milliseconds. Large file operations, VBA and Excel shutdown can take longer. The application closes working copies, reclaims its own Excel processes and attempts forced cleanup on timeout. Wait for the idle status and check the log. Never use interrupted temporary files as final results or terminate every Excel process by name.

