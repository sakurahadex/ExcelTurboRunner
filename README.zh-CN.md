[English](README.md) | 简体中文

**[用户手册 · 30 秒选模式](docs/USER_GUIDE.zh-CN.md)** · [English guide](docs/USER_GUIDE.md)

# ExcelTurboRunner v1.0.0

在 Windows 本机运行可信 Excel 宏并重算大型公式工作簿。项目自有代码采用 MIT 许可证，重新分发前请阅读[第三方声明](THIRD-PARTY-NOTICES.md)。

## 快速使用

需要 64 位 Windows。Portable 版内含 .NET 运行时，Lite 版需安装 x64 .NET 8 桌面运行时或兼容的更高版本。运行宏、处理二进制工作簿、调用原生补算或抽样复核需要安装 Windows 桌面版 Excel。受支持的列式直算任务可独立运行。解压整个目录后打开 `ExcelTurboRunner.exe`，DLL 与 JSON 文件须保留在同一目录。

1. 拖入已保存的工作簿或点击“选择文件”。修改后先在 Excel 保存，再点“重新载入”。“释放文件”可清空当前会话。
2. 选择宏或全表公式重算入口，检查预警和计算预设。前后步存在状态依赖时请用单核。
3. 开始运行，检查控制台、输出副本和 Run Log。按住 Shift 点击“打开结果文件”可以定位文件。
4. 点击“释放文件”右侧的 **EN / 中文** 即时切换。首次启动随系统界面语言，偏好保存在本机 LocalApplicationData 下的 `ExcelTurboRunner/settings.json`。宏源码、工作簿内容和原始诊断保留原文。

## 双引擎

- **宏与迭代** 使用独立 Excel 进程和临时副本，分析 VBA 控制流，并行执行可独立计算的循环步，按顺序合并结果。支持循环识别、Aitken 与 Anderson 外推、混合容差、原生重试和检查点恢复。符合条件的工作副本可以冻结静音表缓存。无法安全分片时可能转为串行。
- **列式直算** 流式读取 .xlsx 和 .xlsm，使用列数组、共享公式模板、依赖调度、哈希查表和分组聚合并行求值，在新文件更新公式缓存。未支持的运算可能调用 Excel 或停止。内置样本自检和可选的“Excel 抽样复核”无法证明全部单元格正确。
- **双擎协同** 在宏管线中同时启用迭代和副本优化。.xlsb 使用 Excel 管线。显式勾选明细瘦身后，部分公式可能转为静态值。

## 编译和离线检查

在 Windows 安装 .NET 8 SDK 或兼容的更高版本，使用 PowerShell 在项目根目录运行以下命令。首次还原依赖需要访问 NuGet 或准备好本地缓存。还原后的合成检查无需业务数据。测试工程是控制台程序，请直接运行各自的可执行文件并检查退出码。

在仓库根目录执行 **dotnet test -c Release** 即可运行下列合成回归。离线时需预先缓存 NuGet 依赖。外部工作簿和 Excel 实机测试仅按显式命令执行。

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

执行 `pwsh -File scripts/Build-Release.ps1` 在 `bin/ReleaseV1` 生成 Lite、Portable 压缩包及 SHA256SUMS.txt。每次发布请使用新的输出位置。涉及真实 Excel 的回归需要已安装 Excel 和交互式桌面环境。

## 安全与免责声明

仅运行已审阅并信任的宏。临时副本无法隔离 VBA 对本地文件、外部服务或其他工作簿的访问。宏弹窗自动确认默认关闭，切换工作簿时重置。仅对可信宏启用，高风险词拦截无法防范所有破坏性操作。自动化可能代为确认弹窗，并临时启用 VBA 工程对象模型访问权限。请遵守组织安全策略，保留备份，运行期间避免同时编辑。检查点无法保存 VBA 局部数组。重复重算、事件、动态引用、易失输入和多解都可能影响结果。关键结果请用原生 Excel 独立对账，分享日志前请先脱敏。

软件依照 [MIT 许可证](LICENSE)按现状提供，不保证计算准确性、特定用途适用性或合规性。
