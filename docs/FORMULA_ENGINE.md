# 公式引擎语义与边界

本文记录当前公式引擎的兼容性范围。它是一个增量实现，不应被视为完整 Excel 公式计算器。

## 错误与保护行为

- #CYCLE! 是本引擎用于报告检测到的循环引用的内部错误码，并非 Excel 工作表标准错误值。检测依据是当前递归求值路径中的重复单元格。
- Excel 对循环引用通常通过循环引用状态/警告以及可选迭代计算处理；本引擎目前不实现迭代计算，默认检测到循环后返回 #CYCLE!。
- 公式依赖递归深度达到 64 时返回 #NUM!，这是防止栈耗尽的保护错误，与循环引用检测分开。
- 单条公式限制为 64 KiB、最多 10,000 个 token、括号嵌套最多 128 层。超限或语法不支持的公式按现有策略保留文件中已有的缓存值。
- 普通数值聚合尽量遍历工作簿实际存储的单元格；条件聚合仍需要保留范围位置关系，并对超过 1,000,000 个单元格的稠密展开返回错误。
- 新增 recalculate_workbook_incremental_with_kind API。ChangeKind::Formula 和 ChangeKind::Structure 会自动回退到完整重算；旧的 recalculate_workbook_incremental 入口保留，兼容旧调用方，调用方仍须确保只在值变化时使用它。

## 当前新增的函数类别

已加入基础实现的数学/统计函数包括 CEILING、FLOOR、MROUND、GCD、LCM、FACT、COMBIN、PERMUT、EVEN、ODD、SUMSQ、RAND、RANDBETWEEN、STDEV.S、STDEV.P、VAR.S、VAR.P、LARGE、SMALL、RANK.EQ、PERCENTILE.INC、QUARTILE.INC、AVERAGEA 和 SUBTOTAL。SUBTOTAL 当前不根据行隐藏状态过滤数据。

惰性分支目前包括 IF、IFERROR、IFNA、IFS、SWITCH 和 CHOOSE；逻辑函数新增 XOR、TRUE() 和 FALSE()。

信息/文本/日期函数新增了 TYPE、ERROR.TYPE、N、T、ISNONTEXT、ISEVEN、ISODD、TEXT（有限格式子集）、TEXTJOIN、NUMBERVALUE、CHAR、CODE、UNICHAR、UNICODE、FIXED、ASC、DBCS、TODAY、NOW、DATEDIF、DAYS360、YEARFRAC、ISOWEEKNUM、NETWORKDAYS.INTL 和 WORKDAY.INTL。

查找函数新增 XLOOKUP、XMATCH 和 LOOKUP。XLOOKUP/XMATCH 的二分搜索模式目前使用线性扫描实现，保证基本匹配语义但不具备二分搜索性能保证。

## Unicode 与数字转换

- 当前 LEN、LEFT、RIGHT、MID、FIND 等文本操作按 Rust Unicode scalar value（char）处理。Excel 的部分文本函数按 UTF-16 code unit 计数；例如单个补充平面 emoji 在这里 LEN 为 1，而 Excel 通常为 2。
- 数值文本转换支持常见千分位逗号、百分号、科学计数法、常见货币符号及前后空格。它是近似 Excel 的通用解析，不等同于 Excel 对所有区域设置、会计格式和本地化分隔符的完整解析。
- TODAY/NOW 当前以 UTC 系统时间计算序列值，尚未应用 Windows 本地时区偏移；跨时区工作簿应将其视为兼容性限制。

## 尚未实现或不完整的高级特性

以下项目不应被认为已支持：动态数组/数组常量、整列/整行引用、命名区域求值、3D 引用、# 溢出运算符、@ 隐式交叉、1904 日期系统的完整工作簿级语义、OFFSET/INDIRECT 引用返回、ROW/COLUMN 的完整引用参数语义、ISREF/ISFORMULA 的完整引用语义，以及完整 Excel 格式字符串解释。

已新增 FormulaError、FormulaDiagnostic 和 recalculate_workbook_with_diagnostics API，可在完整重算后收集未知函数名或一般不支持原因；未知函数会给出 UnknownFunction，已知但不支持的函数/语法会给出 Unsupported。tokenizer/parser 内部仍以 () 传播错误，Lex/Parse/Arity 等带位置诊断尚未全面接入；诊断 API 当前是兼容层，不代表词法和语法错误已全部精确定位。未支持公式仍保留原缓存值。