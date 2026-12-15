# 真实 WPS ET 命名区域回归

该回归需要一份原始 OLE2 `.et` 文件，以及由 WPS/Excel 从同一原文件另存出的 `.xlsx`。测试不将真实业务文件提交到仓库。

在 Windows PowerShell 中设置两个环境变量后执行：

```powershell
$env:WPS_ET_REGRESSION_SOURCE = "D:\\Regression\\source.et"
$env:WPS_ET_REGRESSION_EXPECTED_XLSX = "D:\\Regression\\source_from_wps.xlsx"
cargo test --all-targets -- --ignored real_et_defined_names_match_converted_xlsx_and_survive_roundtrip --exact
```

测试会：
1. 分别读取 ET 和对应 XLSX 的 definedNames；
2. 检查解析数量、重复项、名称、公式、localSheetId 和 hidden；
3. 将 ET 安全另存为临时 XLSX，再次打开并核对全部命名定义；
4. 仅删除测试生成的临时 XLSX，不会修改或覆盖原始 ET / 对照 XLSX。

CI 默认运行合成 BIFF8 多工作表回归；真实 ET 回归因依赖用户的真实文件而标记为 ignored，必须显式传入文件路径后运行，不能将其视为已由 CI 执行。
