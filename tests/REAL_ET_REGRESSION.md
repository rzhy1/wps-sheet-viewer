# 真实 WPS ET 文件完整性回归

该回归至少需要原始 OLE2 `.et` 文件。可选对照 XLSX 必须由 WPS、Excel 或 LibreOffice **直接从同一份原始 ET 独立转换**，不能使用本程序导出的 XLSX 作为对照。真实业务文件不提交到仓库。

## Windows PowerShell

```powershell
$env:WPS_ET_REGRESSION_SOURCE = "D:\Regression\source.et"
$env:WPS_ET_REGRESSION_EXPECTED_XLSX = "D:\Regression\source_reference.xlsx"
cargo test --all-targets -- --ignored real_et_metadata_and_defined_names_match_converted_xlsx_and_survive_roundtrip
```

若没有独立转换的 XLSX，可不设置 `WPS_ET_REGRESSION_EXPECTED_XLSX`；仍会执行 ET 读取、另存、重新打开和往返比对。

## 检查范围

1. 工作表数量、名称和隐藏状态。
2. 逐个比对非空/带样式单元格的值、类型、日期序列、样式，以及每条公式的坐标和文本；同时核对行数、列数和非空单元格/公式数量。
3. 合并区域、自动筛选范围。
4. 隐藏行列、冻结窗格，以及每一条行高/列宽的索引和值。
5. BIFF 样式表数量。
6. 对常用逻辑、条件汇总、查找引用、文本和日期函数进行单元测试；未知/不支持函数不得被静默改写。
7. 导出阶段逐单元格验证显式样式，并核对工作表隐藏状态、冻结窗格、筛选范围、隐藏行列和合并区域坐标。
8. 命名区域的名称、公式、localSheetId 和 hidden。
9. 保存后重新打开，再次逐项比对上述数据、样式、公式、工作表结构及命名区域。

## 真实文件注意事项

此前提供的同名 XLSX 不是完整性基准：它虽然保留了 59 张表、42,706 个非空单元格和 1,598 个合并区域，但没有 definedNames、外部工作簿链接、隐藏工作表、隐藏行列、冻结窗格和自动筛选，样式表也仅有 3 个 XF。不能用它判断原始 ET 的完整性。

可使用独立转换结果作为更完整的参考。对照文件与 ET 必须来自同一原件；如果转换器本身改变了名称公式或其他元数据，测试会明确失败，不能把这种差异误判为本程序已经无损。

CI 默认运行合成 BIFF8 回归；真实 ET 测试因依赖真实业务文件而标记为 ignored。除非明确传入文件路径并实际执行，否则不能将真实 ET 回归描述为已通过。
