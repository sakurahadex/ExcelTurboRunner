English | [简体中文](README.zh-CN.md)

**[User guide · Choose a mode in 30 seconds](docs/USER_GUIDE.md)** · [中文手册](docs/USER_GUIDE.zh-CN.md)

# ExcelTurboRunner v1.0.0

A bilingual Windows desktop application for running trusted Excel macros and recalculating formula-heavy workbooks locally. MIT for project code. See [third-party notices](THIRD-PARTY-NOTICES.md) before redistributing.

## Getting started

Use 64-bit Windows. Choose **Portable** for the bundled .NET runtime or **Lite** for the x64 .NET 8 Desktop Runtime or a compatible newer desktop runtime. Some low-level engine logs are currently in Chinese. Install Microsoft Excel for Windows for VBA, binary workbooks, Excel fallback and native audits. A supported columnar job can run without Excel. Extract the entire release folder and start `ExcelTurboRunner.exe`. Keep the DLLs and JSON files beside it.

1. Drop a saved workbook or use **Open file**. Save any pending edits in Excel and choose **Reload**. **Unload** clears the session.
2. Select a macro or the workbook recalculation entry. Select a preset and inspect warnings. Use one worker for stateful loops.
3. Start the run. Review the console, output and Run Log. Shift-click **Open result** to locate it in Explorer.
4. Use **EN / 中文** next to **Unload** to switch languages. The first launch follows the UI culture. Preferences are stored under LocalApplicationData in `ExcelTurboRunner/settings.json`. VBA, workbook data and raw diagnostics retain their original language.

## Engines

- **Macro & Iteration** uses isolated Excel processes and temporary copies. It analyzes VBA control flow, can distribute independent iterations and merges outputs in order. It supports cycle detection, Aitken and Anderson acceleration, mixed tolerances, native retries and checkpoint recovery. Eligible working copies may freeze inactive sheets to cached values. Uncertain plans may run serially.
- **Columnar Engine** streams Open XML worksheets in .xlsx and .xlsm files into column arrays. Shared formula templates, dependency scheduling, indexed lookups and grouped aggregation support parallel evaluation. It updates cached results in a new workbook. Unsupported operations may require Excel or stop safely. Built-in sampling and optional **Excel Sample Audit** do not prove all cells correct.
- **Hybrid Engine** enables iteration and working-copy optimizations through the macro pipeline. Binary .xlsb files use the Excel-backed path. Compact detail output can convert formulas to values when explicitly selected.

## Build and offline checks

Install the .NET 8 SDK or a newer compatible SDK on Windows. Run from the repository root in PowerShell. Restore needs NuGet access or a populated package cache. After restore, the following synthetic checks need no business data. These are console test programs. Run their apphosts directly and check each exit code.

From the repository root, **dotnet test -c Release** invokes the synthetic regression commands below. A populated NuGet cache is required offline. Private workbook paths and live Excel tests are opt-in.

```powershell
dotnet restore ExcelTurboRunner.csproj
dotnet build ExcelTurboRunner.csproj -c Release
dotnet publish Tests/InteropSmoke.csproj -c Release -r win-x64 --self-contained false -o bin/smoke
& ./bin/smoke/InteropSmoke.exe --engine
& ./bin/smoke/InteropSmoke.exe --parser
dotnet publish ColumnarTests/M2.csproj -c Release -r win-x64 --self-contained false -o bin/column-tests
& ./bin/column-tests/M2.exe small
& ./bin/column-tests/M2.exe m3
```

Use `pwsh -File scripts/Build-Release.ps1` to produce Lite and Portable ZIP files and SHA256SUMS.txt under `bin/ReleaseV1`. Use a fresh output location for each release. Live regression commands require installed Excel and an interactive desktop.

## Safety and limitations

Only run macros you have reviewed and trust. A copy is not a sandbox. VBA may access files, services or other workbooks. Automatic approval of macro prompts is off by default and resets on workbook change. Enable it only for trusted macros. Filtering dangerous phrases cannot prevent all destructive actions. The automation layer can dismiss prompts and temporarily enable access to the VBA project object model. Follow your organization's policies. Keep backups and avoid concurrent edits. Checkpoints cannot serialize VBA local arrays. Repeated calculations, events, dynamic references, volatile inputs and multiple fixed points can affect results. Verify important outputs independently with native Excel. Remove sensitive data from logs before sharing.

The software is supplied as is under the [MIT License](LICENSE). It provides no warranty of accuracy, suitability or regulatory compliance.
