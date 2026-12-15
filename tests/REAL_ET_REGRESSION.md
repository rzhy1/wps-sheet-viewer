# 真实 WPS ET 命名区域回归

该回归至少需要一份原始 OLE2 `.et` 文件。若另有由 WPS/Excel 从同一原文件另存出的 `.xlsx`，可额外设置对照路径；对照文件不是运行 ET 往返测试的前提。测试不将真实业务文件提交到仓库。

在 Windows PowerShell 中执行：

```powershell
$env:WPS_ET_REGRESSION_SOURCE = "D:\\Regression\\source.et"
cargo test --all-targets -- --ignored real_et_defined_names_match_converted_xlsx_and_survive_roundtrip
```

如需同时比较 WPS/Excel 的独立转换结果，再设置：

```powershell
$env:WPS_ET_REGRESSION_EXPECTED_XLSX = "D:\\Regression\\source_from_wps.xlsx"
```

测试会：
1. 读取原始 ET，检查解析数量及重复的名称/作用域键；
2. 将 ET 安全另存为临时 XLSX，再次打开，逐项核对名称、公式、localSheetId 和 hidden；
3. 仅在提供可用对照 XLSX 时，额外比较两份文件的 definedNames；
4. 仅删除测试生成的临时 XLSX，不会修改或覆盖原始 ET / 对照 XLSX。

注意：对照 XLSX 若由会丢弃 definedNames 的转换工具生成，不能作为完整性基准；这不会再阻断独立的 ET 往返测试。

CI 默认运行合成 BIFF8 多工作表回归；真实 ET 回归因依赖用户的真实文件而标记为 ignored，必须显式传入文件路径后运行，不能将其视为已由 CI 执行。
