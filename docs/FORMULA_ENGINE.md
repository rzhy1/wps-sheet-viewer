# 公式引擎语义与边界

本文记录当前公式引擎已实现的行为及明确限制。它是一个持续完善的 Excel 公式计算实现，并非完整 Excel 兼容引擎。功能是否支持以实际实现和回归测试为准，不以函数名称登记为准。

## 错误诊断与递归保护

- `FormulaError` 在 tokenizer、parser、Evaluator 和诊断 API 之间传播，包含词法错误位置、语法错误位置及预期内容、未知函数和不支持的特性。类型中预留了 `Arity` 变体，但当前常见函数的参数数量不符合 Excel 规则时仍按工作表语义返回 `#VALUE!`，不作为解析诊断。
- `FormulaDiagnostic` 与 `recalculate_workbook_with_diagnostics` 可返回单元格位置及原始结构化错误；不支持的公式保留文件中已有的缓存值。
- 未启用迭代计算时，循环引用返回内部扩展错误码 `#CYCLE!`（不是 Excel 标准错误值）。导入/导出 `workbook.xml` 的 `calcPr iterate/iterateCount/iterateDelta`，启用后按最大迭代次数和最大数值变化量执行整本重算；默认 100 次、0.001，最大次数限制为 32767。达到上限仍未收敛时保留最后一轮结果。
- 公式依赖递归深度达到 64 时返回 `#NUM!`，用于防止栈耗尽；100,000 单元格依赖链压力测试验证该保护不会导致栈溢出，但不表示引擎会成功递归计算 100,000 层。
- 单条公式限制为 64 KiB、最多 10,000 个 token、括号嵌套最多 128 层；连续一元运算符和幂运算也有独立递归深度限制。超限或不支持的公式按现有策略保留原缓存值。

## 性能与依赖图

- 公式 token 按去除开头等号后的公式文本缓存，静态依赖扫描和运行时求值共享缓存；公式或工作簿结构变更时按重算策略更新缓存。
- 范围依赖按工作表和起始行建立索引，再对候选范围进行终止行、列的精确判断。
- 稀疏范围聚合通过统一的范围迭代器遍历实际存储的单元格，避免为整列引用构造百万级空单元格坐标数组。
- 聚合和文本函数在可行路径中移动拥有所有权的值，减少字符串及 `FVal` 的重复克隆。
- 数值内部文本转换使用最短往返表示，避免固定小数位格式造成有效 `f64` 精度损失；写回单元格时另按单元格显示约定格式化。

## 已实现的引用与数组能力

- 支持 A1 单元格引用、矩形区域引用、整列引用（如 `A:A`）和整行引用（如 `1:1`），并支持带工作表限定符的引用。
- 支持数组常量（如 `{1,2;3,4}`）作为已支持函数的参数；目前不支持顶层数组结果、完整逐元素数组运算或动态数组溢出。显式 `@` 已支持直接单元格/区域引用的隐式交叉，但函数返回数组、命名公式等上下文尚未覆盖。
- 支持简单定义名称解析，包括常量及直接单元格/区域引用；不应将其视为完整名称公式求值器。
- 支持 `ADDRESS`、`OFFSET`、A1 模式的 `INDIRECT`，并在运行时登记动态区域依赖；支持直接动态引用的 `ISREF`、`ISFORMULA`、`ROW`、`COLUMN`、`ROWS` 和 `COLUMNS`。
- 支持有限范围的 3D 引用，例如 `SUM(Sheet1:Sheet3!A1)`、`SUM('First Sheet:Last Sheet'!A1:B2)`。工作表区间按工作簿顺序包含首尾工作表；聚合函数按跨表区域计算，标量上下文采用首张工作表的左上角单元格。
- 3D 区域物化最多 1,000,000 个单元格，超过上限返回 `#NUM!`，以限制内存使用。3D 引用的静态依赖扫描和惰性分支依赖登记均应覆盖区间内所有工作表。

## 函数兼容范围

已实现基础版本的数学/统计函数包括 CEILING、FLOOR、MROUND、GCD、LCM、FACT、COMBIN、PERMUT、EVEN、ODD、SIGN、SUMSQ、RAND、RANDBETWEEN、STDEV.S、STDEV.P、VAR.S、VAR.P、MEDIAN、LARGE、SMALL、RANK.EQ、MAXIFS、MINIFS、PERCENTILE.INC、QUARTILE.INC、AVERAGEA 和 SUBTOTAL。`SUBTOTAL` 支持 1–11 与 101–111 编号，并忽略引用区域内嵌套的 `SUBTOTAL` 公式；1–11 会排除已识别的自动筛选隐藏行，101–111 还会排除手动隐藏行。当前支持自动筛选值列表及常见 `customFilters` 比较条件；动态筛选、Top 10、颜色/图标筛选和日期分组筛选仍未完整实现。筛选可见性会在重算时按当前单元格值刷新；包含 AutoFilter 的工作簿在增量值编辑时回退完整重算，保证筛选列更新与 SUBTOTAL 结果一致。

惰性分支包括 IF、IFERROR、IFNA、IFS、SWITCH 和 CHOOSE；逻辑函数包括 AND、OR、NOT、XOR、TRUE() 和 FALSE()。

信息/文本/日期函数包括 TYPE、ERROR.TYPE、N、T、ISNONTEXT、ISEVEN、ISODD、TEXT（常见数字、百分比、货币、科学计数法及日期/时间格式的有限子集）、TEXTJOIN、NUMBERVALUE、CHAR、CODE、UNICHAR、UNICODE、FIXED、ASC、DBCS、REPT、EXACT、TIME、DAYS、WEEKDAY、WEEKNUM、EDATE、EOMONTH、TODAY、NOW、DATEDIF、DAYS360、YEARFRAC、ISOWEEKNUM、NETWORKDAYS.INTL 和 WORKDAY.INTL。

查找函数包括 XLOOKUP、XMATCH 和 LOOKUP。`XLOOKUP` / `XMATCH` 的 `search_mode=2` 和 `search_mode=-2` 已使用升序/降序二分查找；通配符匹配及比较器无法确定顺序的值（例如 NaN）回退到线性扫描。其他搜索模式按各自语义执行线性查找。

## 尚未完整实现的 Excel 特性

以下项目仍有限制或未实现：

- `INDIRECT` 的外部工作簿引用、结构化表引用及通过文本构造的 3D 引用；A1 与常见 R1C1 单元格、区域、整行和整列引用模式已支持。
- 动态数组溢出、`#` 溢出运算符、`@` 的完整隐式交叉规则和完整数组逐元素计算。
- 完整名称公式求值、完整 3D 引用语义及外部工作簿 3D 引用。
- 完整 Excel 自定义格式解释（条件/颜色/区域设置/转义和占位符等完整语义）。
- `SUBTOTAL` 对动态筛选、Top 10、颜色/图标筛选和日期分组筛选的完整处理；常见值列表与自定义比较筛选已接入行可见性计算。
- `XLOOKUP` / `XMATCH` 的 `search_mode` 为 `2` 或 `-2` 时，对比较器能够确定顺序的数据执行升序/降序二分查找；通配符匹配及比较器无法确定顺序的值（例如 NaN）回退到线性路径。
- 1904 日期系统已保留工作簿标志，并在 XLSX 导出时转换日期序列；公式结果的日期显示仍由单元格数字格式决定。
- 循环引用迭代计算已支持 `calcPr` 的启用标志、最大迭代次数和最大变化量；跨平台的 `TODAY/NOW` 本地时区仍有平台差异。

## Unicode、数字与日期边界

- `LEN`、`LEFT`、`RIGHT`、`MID`、`FIND`、`SEARCH` 和 `REPLACE` 的位置/长度参数按 UTF-16 code unit 计数，例如单个补充平面 emoji 的长度为 2。`SEARCH` 支持 `*`、`?` 通配符及 `~` 转义；`FIND` 按字面查找。若截取边界落在代理对中间，Rust 字符串无法保存孤立代理项，当前以 U+FFFD 替代该半个代理对；这与 Excel 内部 UTF-16 字符串的底层表示仍有差异。
- 数值文本转换支持常见千分位逗号、百分号、科学计数法、常见货币符号及前后空格；不等同于 Excel 对所有区域设置、会计格式和本地化分隔符的完整解析。
- Windows 桌面版本的 TODAY/NOW 使用系统本地日期与时间（含毫秒）；非 Windows 构建暂回退 UTC。公式序列值仍按工作簿内部 1900 日期系统计算。
