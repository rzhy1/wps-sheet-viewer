# WPS 表格查看器

一个基于 Rust、egui 和 Calamine 的 Windows 桌面表格查看/编辑工具，重点处理 WPS ET/ETT 文件读取，并将工作簿另存为 XLSX。

## 当前能力

- 读取 WPS ET/ETT（OLE2/BIFF 与 OOXML 容器）、XLSX/XLSM、XLS、XLSB、ODS、CSV、TSV。
- 以 XLSX 作为主要可编辑导出格式；CSV 仅适合单工作表纯数据导出。
- 支持多工作表、单元格值/公式、基础格式、合并单元格、行列尺寸、隐藏行列/工作表、冻结窗格、自动筛选、命名区域和部分外部工作簿链接。
- 导出使用临时文件、结构校验和安全替换；ET/ETT 源文件不会被 XLSX 导出覆盖。
- 导出前验证单元格值、公式、合并区域坐标、显式单元格样式、工作表隐藏状态、冻结窗格、筛选范围及隐藏行列。发现差异时中止导出，而不是静默生成一个已知不完整的文件。

## 公式函数

当前内置计算器覆盖常见表格业务公式，包含：

- 汇总统计：`SUM`、`AVERAGE`、`COUNT`、`COUNTA`、`COUNTBLANK`、`MIN`、`MAX`、`PRODUCT`、`MEDIAN`。
- 条件汇总：`SUMIF`、`SUMIFS`、`COUNTIF`、`COUNTIFS`、`AVERAGEIF`、`AVERAGEIFS`、`MAXIFS`、`MINIFS`、`SUMPRODUCT`。
- 逻辑与错误处理：`IF`、`AND`、`OR`、`NOT`、`IFERROR`、`IFNA`、`NA`、`ISERROR`、`ISERR`、`ISNA`、`ISBLANK`、`ISNUMBER`、`ISTEXT`、`ISLOGICAL`。
- 数学：`ABS`、`INT`、`MOD`、`ROUND`、`ROUNDUP`、`ROUNDDOWN`、`TRUNC`、`SQRT`、`POWER`、`EXP`、`LN`、`LOG`、`LOG10`、`SIGN`、`PI`。
- 文本：`LEN`、`UPPER`、`LOWER`、`TRIM`、`CONCAT`、`CONCATENATE`、`LEFT`、`RIGHT`、`MID`、`REPT`、`EXACT`、`PROPER`、`CLEAN`、`FIND`、`SEARCH`、`SUBSTITUTE`、`REPLACE`、`VALUE`。
- 日期时间：`DATE`、`DATEVALUE`、`YEAR`、`MONTH`、`DAY`、`DAYS`、`TIME`、`HOUR`、`MINUTE`、`SECOND`、`WEEKDAY`、`WEEKNUM`、`EDATE`、`EOMONTH`、`NETWORKDAYS`、`WORKDAY`。
- 查找引用：`INDEX`、`MATCH`、`VLOOKUP`、`HLOOKUP`。

**重要限制：**这不是完整的 Excel/WPS 公式引擎。动态数组、数组公式、结构化表引用、外部工作簿公式、宏/UDF、部分财务/统计/工程函数，以及复杂日期格式/本地化格式仍可能不支持。遇到无法计算的公式时，应保留原公式和源文件缓存值，不应把未知函数当作 0 或擅自改写公式。函数名称存在不代表所有参数组合、错误传播和 Excel 边界语义都已完全兼容。

**格式冲突说明：**BIFF 样式可能同时带有不兼容的属性组合，例如水平居中与缩进并存、自动换行与缩小字体并存。XLSX 写入时按实际生效属性处理：缩进优先于不兼容的水平对齐，自动换行优先于缩小字体；其他未冲突的字体、颜色、边框、数字格式仍逐项校验。

## ET/ETT 转 XLSX 的保真边界

ET/ETT 的容器和内部记录随 WPS 版本、文件来源及功能而异。普通单元格数据、公式、样式、合并、部分工作表元数据可转换，但不能承诺任意 ET 文件都能 100% 无损转换。

图表、图片/绘图对象、数据透视表、数据验证、条件格式、宏、ActiveX/OLE 控件、切片器、扩展 XML、WPS 私有扩展等高级对象，可能无法完整映射到 XLSX。检测到未建模部件时应查看程序给出的风险提示；不要将“文件成功保存”误认为“所有高级对象均被保留”。

推荐流程：

1. 保留原始 ET/ETT 文件，不要覆盖原件。
2. 另存为 XLSX 后，先检查导出报告/风险提示。
3. 使用 WPS Office 或 Microsoft Excel 打开导出文件，确认没有修复提示，并抽查公式、样式、打印设置和高级对象。
4. 对关键业务文件，使用 WPS/Excel 独立另存一份 XLSX 作为参考，再运行真实文件回归测试。

## 构建与测试

```powershell
cargo fmt --check
cargo test --all-targets
cargo build --release
```

真实 ET 回归依赖用户自己的原始文件，不会将业务文件提交到仓库。详细步骤见 [tests/REAL_ET_REGRESSION.md](tests/REAL_ET_REGRESSION.md)。

## 设计原则

- 不覆盖原始 ET/ETT。
- 不将不支持的公式静默替换成 0。
- 不把无法验证的导出结果报告为无损。
- 对未知 OOXML/BIFF 功能优先明确提示风险，并用真实文件往返测试验证。