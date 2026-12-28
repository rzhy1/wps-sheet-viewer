use crate::model::{CellKind, CellValue, WorkbookData};
use crate::theme::parse_excel_coord;
use std::collections::{HashMap, HashSet};
use std::sync::Arc;

#[derive(Clone, Debug)]
enum FVal {
    Num(f64),
    Text(String),
    Bool(bool),
    Empty,
    Err(&'static str),
}

impl FVal {
    fn as_num(&self) -> Result<f64, &'static str> {
        match self {
            FVal::Num(n) => Ok(*n),
            FVal::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
            FVal::Empty => Ok(0.0),
            FVal::Text(s) => parse_excel_number(s).ok_or("#VALUE!"),
            FVal::Err(e) => Err(e),
        }
    }

    fn as_bool(&self) -> Result<bool, &'static str> {
        match self {
            FVal::Bool(b) => Ok(*b),
            FVal::Num(n) => Ok(*n != 0.0),
            FVal::Empty => Ok(false),
            FVal::Text(s) => {
                if s.trim().eq_ignore_ascii_case("true") { Ok(true) }
                else if s.trim().eq_ignore_ascii_case("false") { Ok(false) }
                else if let Some(number) = parse_excel_number(s) { Ok(number != 0.0) }
                else { Err("#VALUE!") }
            }
            FVal::Err(e) => Err(e),
        }
    }

    fn as_text(&self) -> String {
        match self {
            FVal::Num(n) => format_formula_cell_number(*n),
            FVal::Text(s) => s.clone(),
            FVal::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
            FVal::Empty => String::new(),
            FVal::Err(e) => (*e).to_string(),
        }
    }

    fn is_non_empty(&self) -> bool {
        !matches!(self, FVal::Empty)
    }
}

fn parse_excel_number(input: &str) -> Option<f64> {
    // Excel accepts surrounding whitespace, one leading currency symbol,
    // a trailing percent sign, correctly grouped thousands, and exponents.
    // Do not blindly delete commas: malformed grouping such as "1,,000"
    // must remain text and produce #VALUE! in arithmetic contexts.
    let mut text = input.trim().to_string();
    if text.is_empty() {
        return None;
    }

    let currency = ['
fn number_result(value: f64) -> FVal {
    if !value.is_finite() { FVal::Err("#NUM!") } else { FVal::Num(value) }
}
fn clean_float(f: f64) -> String {
    debug_assert!(f.is_finite(), "non-finite values must be represented by FVal::Err");
    // Internal text coercion must preserve the exact f64 value.
    if f == 0.0 {
        return "0".to_string();
    }
    f.to_string()
}

/// Preserve the formula-cell text convention while keeping the cached FVal
/// at full f64 precision. This is a presentation boundary, not a calculation
/// conversion: formula-to-formula coercion continues to use clean_float().
fn format_formula_cell_number(f: f64) -> String {
    if f == 0.0 {
        // Reuse the exact round-trip formatter for signed-zero normalization.
        return clean_float(f);
    }

    // Excel numeric cells retain about 15 significant decimal digits. Format
    // at that precision (rather than truncating to 10 decimal places), then
    // expand the exponent so the cell text remains a plain decimal string.
    let scientific = format!("{:.14e}", f);
    let (mantissa, exponent) = scientific
        .split_once('e')
        .expect("scientific formatting always includes an exponent");
    let exponent: i32 = exponent.parse().expect("formatted exponent is an integer");
    let negative = mantissa.starts_with('-');
    let unsigned = mantissa.strip_prefix('-').unwrap_or(mantissa);
    let digits: String = unsigned.chars().filter(|&ch| ch != '.').collect();
    let decimal_pos = 1 + exponent;
    let mut rendered = if decimal_pos <= 0 {
        format!("0.{}{}", "0".repeat((-decimal_pos) as usize), digits)
    } else if decimal_pos as usize >= digits.len() {
        format!("{}{}", digits, "0".repeat(decimal_pos as usize - digits.len()))
    } else {
        let split = decimal_pos as usize;
        format!("{}.{}", &digits[..split], &digits[split..])
    };

    while rendered.contains('.') && rendered.ends_with('0') {
        rendered.pop();
    }
    if rendered.ends_with('.') {
        rendered.pop();
    }
    if negative {
        rendered.insert(0, '-');
    }
    rendered
}

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Num(f64),
    Str(String),
    Ident(String),
    QuotedIdent(String),
    Bang,
    Plus,
    Minus,
    Star,
    Slash,
    Caret,
    Amp,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    LParen,
    RParen,
    LBrace,
    RBrace,
    Comma,
    Semicolon,
    Colon,
    RefError,
}

fn tokenize(expr: &str) -> Result<Vec<Tok>, FormulaError> {
    const MAX_FORMULA_BYTES: usize = 64 * 1024;
    const MAX_TOKENS: usize = 10_000;
    const MAX_PAREN_DEPTH: usize = 128;
    const MAX_OPERATOR_RECURSION_DEPTH: usize = 128;
    if expr.len() > MAX_FORMULA_BYTES {
        return Err(FormulaError::Unsupported { feature: "公式长度超过 64 KiB 限制".to_string() });
    }
    let mut tokens = Vec::new();
    let chars: Vec<char> = expr.chars().collect();
    let mut i = 0;
    let mut paren_depth = 0usize;
    let mut unary_depth = 0usize;
    let mut power_depth = 0usize;

    while i < chars.len() {
        let c = chars[i];
        if c.is_whitespace() {
            i += 1;
            continue;
        }
        match c {
            '#' if chars.get(i..i + 5).is_some_and(|s| s.iter().copied().collect::<String>().eq_ignore_ascii_case("#REF!")) => {
                tokens.push(Tok::RefError);
                i += 5;
            }
            '+' => {
                tokens.push(Tok::Plus);
                i += 1;
            }
            '-' => {
                tokens.push(Tok::Minus);
                i += 1;
            }
            '*' => {
                tokens.push(Tok::Star);
                i += 1;
            }
            '/' => {
                tokens.push(Tok::Slash);
                i += 1;
            }
            '^' => {
                tokens.push(Tok::Caret);
                i += 1;
            }
            '&' => {
                tokens.push(Tok::Amp);
                i += 1;
            }
            '(' => {
                tokens.push(Tok::LParen);
                i += 1;
            }
            ')' => {
                tokens.push(Tok::RParen);
                i += 1;
            }
            '{' => {
                tokens.push(Tok::LBrace);
                i += 1;
            }
            '}' => {
                tokens.push(Tok::RBrace);
                i += 1;
            }
            ',' => {
                tokens.push(Tok::Comma);
                i += 1;
            }
            ';' => {
                tokens.push(Tok::Semicolon);
                i += 1;
            }
            ':' => {
                tokens.push(Tok::Colon);
                i += 1;
            }
            '!' => {
                tokens.push(Tok::Bang);
                i += 1;
            }
            '\'' => {
                let quote_pos = i;
                i += 1;
                let mut name = String::new();
                let mut closed = false;
                while i < chars.len() {
                    if chars[i] == '\'' {
                        if chars.get(i + 1) == Some(&'\'') {
                            name.push('\'');
                            i += 2;
                        } else {
                            i += 1;
                            closed = true;
                            break;
                        }
                    } else {
                        name.push(chars[i]);
                        i += 1;
                    }
                }
                if !closed {
                    return Err(FormulaError::Lex { pos: quote_pos, ch: '\'' });
                }
                tokens.push(Tok::QuotedIdent(name));
            }
            '=' => {
                tokens.push(Tok::Eq);
                i += 1;
            }
            '<' => {
                if chars.get(i + 1) == Some(&'>') {
                    tokens.push(Tok::Ne);
                    i += 2;
                } else if chars.get(i + 1) == Some(&'=') {
                    tokens.push(Tok::Le);
                    i += 2;
                } else {
                    tokens.push(Tok::Lt);
                    i += 1;
                }
            }
            '>' => {
                if chars.get(i + 1) == Some(&'=') {
                    tokens.push(Tok::Ge);
                    i += 2;
                } else {
                    tokens.push(Tok::Gt);
                    i += 1;
                }
            }
            '"' => {
                let quote_pos = i;
                i += 1;
                let mut s = String::new();
                let mut closed = false;
                while i < chars.len() {
                    if chars[i] == '"' {
                        if chars.get(i + 1) == Some(&'"') {
                            s.push('"');
                            i += 2;
                            continue;
                        }
                        i += 1;
                        closed = true;
                        break;
                    }
                    s.push(chars[i]);
                    i += 1;
                }
                if !closed {
                    return Err(FormulaError::Lex { pos: quote_pos, ch: '"' });
                }
                tokens.push(Tok::Str(s));
            }
            '0'..='9' | '.' => {
                let start = i;
                while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                    i += 1;
                }
                if chars.get(i).is_some_and(|ch| *ch == 'e' || *ch == 'E') {
                    i += 1;
                    if chars.get(i).is_some_and(|ch| *ch == '+' || *ch == '-') {
                        i += 1;
                    }
                    while i < chars.len() && chars[i].is_ascii_digit() {
                        i += 1;
                    }
                }
                let s: String = chars[start..i].iter().collect();
                let n = s.parse::<f64>().map_err(|_| FormulaError::Lex { pos: start, ch: chars[start] })?;
                if !n.is_finite() {
                    return Err(FormulaError::Lex { pos: start, ch: chars[start] });
                }
                tokens.push(Tok::Num(n));
            }
            _ if c == '$' || c.is_ascii_alphabetic() || c == '_' => {
                let start = i;
                while i < chars.len()
                    && (chars[i].is_ascii_alphanumeric()
                        || chars[i] == '$'
                        || chars[i] == '_'
                        || chars[i] == '.')
                {
                    i += 1;
                }
                let s: String = chars[start..i].iter().collect();
                tokens.push(Tok::Ident(s));
            }
            _ => return Err(FormulaError::Lex { pos: i, ch: c }),
        }
        if let Some(last) = tokens.last() {
            if tokens.len() > MAX_TOKENS {
                return Err(FormulaError::Unsupported { feature: "公式 token 数超过 10,000 限制".to_string() });
            }
            let token_index = tokens.len() - 1;
            match last {
                Tok::LParen => {
                    paren_depth += 1;
                    unary_depth = 0;
                    power_depth = 0;
                    if paren_depth > MAX_PAREN_DEPTH {
                        return Err(FormulaError::Unsupported { feature: "公式括号嵌套超过 128 层限制".to_string() });
                    }
                }
                Tok::RParen => {
                    paren_depth = paren_depth.saturating_sub(1);
                    unary_depth = 0;
                    power_depth = 0;
                }
                Tok::Comma => {
                    unary_depth = 0;
                    power_depth = 0;
                }
                Tok::Plus | Tok::Minus => {
                    let unary_context = token_index == 0 || matches!(
                        tokens.get(token_index - 1),
                        Some(Tok::LParen | Tok::Comma | Tok::Plus | Tok::Minus | Tok::Star |
                            Tok::Slash | Tok::Caret | Tok::Amp | Tok::Eq | Tok::Ne | Tok::Lt |
                            Tok::Le | Tok::Gt | Tok::Ge | Tok::Colon)
                    );
                    if unary_context {
                        unary_depth += 1;
                        if unary_depth > MAX_OPERATOR_RECURSION_DEPTH {
                            return Err(FormulaError::Unsupported {
                                feature: "连续一元运算符嵌套超过 128 层限制".to_string(),
                            });
                        }
                    } else {
                        unary_depth = 0;
                        power_depth = 0;
                    }
                }
                Tok::Caret => {
                    power_depth += 1;
                    unary_depth = 0;
                    if power_depth > MAX_OPERATOR_RECURSION_DEPTH {
                        return Err(FormulaError::Unsupported {
                            feature: "连续幂运算嵌套超过 128 层限制".to_string(),
                        });
                    }
                }
                Tok::Num(_) | Tok::Str(_) | Tok::Ident(_) | Tok::QuotedIdent(_) | Tok::RefError => {
                    unary_depth = 0;
                }
                _ => {
                    unary_depth = 0;
                    power_depth = 0;
                }
            }
        }
    }
    Ok(tokens)
}

#[derive(Clone)]
enum EvalArg {
    Val(FVal),
    Array { values: Vec<FVal>, rows: usize, cols: usize },
    Range { sheet_idx: usize, start: (usize, usize), end: (usize, usize) },
}

enum EvalOutcome {
    Value(FVal),
    Unsupported(FormulaError),
}

enum RefParse {
    NotRef,
    Valid { sheet_idx: usize, row: usize, col: usize, consumed: usize },
    FullColumn { sheet_idx: usize, col: usize, consumed: usize },
    FullRow { sheet_idx: usize, row: usize, consumed: usize },
    MissingSheet { consumed: usize },
}

type CellKey = (usize, usize, usize);
type RangeDependency = (CellKey, usize, usize, usize, usize, usize);
/// Excel 最大行数；线段树叶节点与工作表行号一一对应。
const EXCEL_ROW_COUNT: usize = 1_048_576;
const RANGE_TREE_BASE: usize = 1_048_576;
type RangeIndex = HashMap<usize, HashMap<usize, Vec<RangeDependency>>>;

/// 惰性遍历范围内实际存储的单元格，不预先构造 runs/坐标数组。
/// 对稀疏区域仅保留行列游标，避免一次性分配与命中段数量成比例的临时 Vec。
type SparseRows<'a> = std::iter::Enumerate<std::slice::Iter<'a, Vec<CellValue>>>;

struct SparseRangeIter<'a> {
    rows: SparseRows<'a>,
    row_offset: usize,
    formulas: &'a HashMap<(usize, usize), String>,
    start: (usize, usize),
    end: (usize, usize),
    current: Option<(usize, &'a Vec<CellValue>, usize)>,
}

impl<'a> SparseRangeIter<'a> {
    fn new(
        rows: &'a [Vec<CellValue>],
        formulas: &'a HashMap<(usize, usize), String>,
        start: (usize, usize),
        end: (usize, usize),
    ) -> Self {
        // 直接切片定位起始行，避免 enumerate().skip(start_row) 从第 0 行线性跳过。
        // 对接近工作表底部的范围，构造迭代器保持 O(1)。
        let row_slice = if start.0 <= end.0 && start.0 < rows.len() {
            let last_row = end.0.min(rows.len() - 1);
            rows.get(start.0..=last_row).unwrap_or(&[])
        } else {
            &[]
        };
        Self {
            rows: row_slice.iter().enumerate(),
            row_offset: start.0,
            formulas,
            start,
            end,
            current: None,
        }
    }
}

impl Iterator for SparseRangeIter<'_> {
    type Item = (usize, usize);

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            if let Some((row, values, col)) = self.current {
                let last_col = self.end.1.min(values.len().saturating_sub(1));
                if !values.is_empty() && col <= last_col {
                    self.current = Some((row, values, col.saturating_add(1)));
                    if values[col].kind != CellKind::Empty
                        || self.formulas.contains_key(&(row, col))
                    {
                        return Some((row, col));
                    }
                    continue;
                }
                self.current = None;
            }

            let (relative_row, values) = self.rows.next()?;
            let row = self.row_offset + relative_row;
            self.current = Some((row, values, self.start.1));
        }
    }
}

/// 以行区间线段树索引范围依赖。每个范围仅存储在 O(log 行数) 个规范节点中。
/// 对某个变更行，只需检查从叶节点到根节点的路径，避免扫描所有起始行早于该行的范围。
fn index_range_dependency(index: &mut RangeIndex, dependency: RangeDependency) {
    let start_row = dependency.2.min(EXCEL_ROW_COUNT - 1);
    let end_row = dependency.4.min(EXCEL_ROW_COUNT - 1);
    if start_row > end_row {
        return;
    }

    let mut left = RANGE_TREE_BASE + start_row;
    let mut right = RANGE_TREE_BASE + end_row + 1;
    let nodes = index.entry(dependency.1).or_default();
    while left < right {
        if left & 1 == 1 {
            nodes.entry(left).or_default().push(dependency);
            left += 1;
        }
        if right & 1 == 1 {
            right -= 1;
            nodes.entry(right).or_default().push(dependency);
        }
        left >>= 1;
        right >>= 1;
    }
}

/// 点查询只访问线段树的一条根叶路径，再检查列区间；查询复杂度不随已登记范围总数线性增长。
fn query_range_index(index: &RangeIndex, sheet_idx: usize, row: usize, col: usize) -> Vec<CellKey> {
    if row >= EXCEL_ROW_COUNT {
        return Vec::new();
    }
    let Some(nodes) = index.get(&sheet_idx) else {
        return Vec::new();
    };

    let mut formulas = Vec::new();
    let mut node = RANGE_TREE_BASE + row;
    while node > 0 {
        if let Some(ranges) = nodes.get(&node) {
            for &(formula, _, _, start_col, _, end_col) in ranges {
                if (start_col..=end_col).contains(&col) {
                    formulas.push(formula);
                }
            }
        }
        node >>= 1;
    }
    formulas.sort_unstable();
    formulas.dedup();
    formulas
}

/// 与解析器共用的引用识别逻辑，确保静态依赖扫描和运行时求值对引用语法的理解一致。
fn parse_excel_column(coord: &str) -> Option<usize> {
    if coord.is_empty() || !coord.bytes().all(|byte| byte.is_ascii_alphabetic()) {
        return None;
    }
    let mut value = 0usize;
    for byte in coord.bytes() {
        value = value.checked_mul(26)?
            .checked_add((byte.to_ascii_uppercase() - b'A' + 1) as usize)?;
        if value > 16_384 { return None; }
    }
    (value > 0).then_some(value - 1)
}

fn parse_excel_row_token(token: &Tok) -> Option<usize> {
    match token {
        Tok::Num(value) if value.is_finite()
            && value.fract() == 0.0
            && (1.0..=1_048_576.0).contains(value) => Some(*value as usize - 1),
        _ => None,
    }
}

fn parse_reference_tokens(
    workbook: &WorkbookData,
    tokens: &[Tok],
    pos: usize,
    default_sheet: usize,
) -> RefParse {
    match (tokens.get(pos), tokens.get(pos + 1), tokens.get(pos + 2)) {
        (Some(Tok::Ident(sheet_name)) | Some(Tok::QuotedIdent(sheet_name)), Some(Tok::Bang), Some(endpoint)) => {
            let target = sheet_name.to_lowercase();
            let Some(sheet_idx) = workbook.sheets.iter()
                .position(|sheet| sheet.name.to_lowercase() == target) else {
                return RefParse::MissingSheet { consumed: 3 };
            };
            match endpoint {
                Tok::Ident(coord) => {
                    if let Some((row, col)) = parse_excel_coord(coord) {
                        RefParse::Valid { sheet_idx, row, col, consumed: 3 }
                    } else if let Some(col) = parse_excel_column(coord) {
                        RefParse::FullColumn { sheet_idx, col, consumed: 3 }
                    } else {
                        RefParse::NotRef
                    }
                }
                Tok::Num(_) => parse_excel_row_token(endpoint)
                    .map(|row| RefParse::FullRow { sheet_idx, row, consumed: 3 })
                    .unwrap_or(RefParse::NotRef),
                _ => RefParse::NotRef,
            }
        }
        (Some(Tok::Ident(coord)), _, _) => {
            if let Some((row, col)) = parse_excel_coord(coord) {
                RefParse::Valid { sheet_idx: default_sheet, row, col, consumed: 1 }
            } else if let Some(col) = parse_excel_column(coord) {
                RefParse::FullColumn { sheet_idx: default_sheet, col, consumed: 1 }
            } else {
                RefParse::NotRef
            }
        }
        (Some(endpoint @ Tok::Num(_)), _, _) => parse_excel_row_token(endpoint)
            .map(|row| RefParse::FullRow { sheet_idx: default_sheet, row, consumed: 1 })
            .unwrap_or(RefParse::NotRef),
        _ => RefParse::NotRef,
    }
}

/// 解析 Excel 3-D 引用。支持 Sheet1:Sheet3!A1、'First Sheet:Last Sheet'!A1，
/// 以及其矩形、整列和整行区域形式。返回工作表区间和端点区域。
fn parse_3d_reference_tokens(
    workbook: &WorkbookData,
    tokens: &[Tok],
    pos: usize,
) -> Option<(usize, usize, (usize, usize), (usize, usize), usize)> {
    let (first_name, last_name, endpoint_pos, prefix_consumed) =
        match tokens.get(pos) {
            Some(Tok::QuotedIdent(span)) if tokens.get(pos + 1) == Some(&Tok::Bang) => {
                let (first, last) = span.split_once(':')?;
                (first, last, pos + 2, 2)
            }
            Some(Tok::Ident(first) | Tok::QuotedIdent(first))
                if tokens.get(pos + 1) == Some(&Tok::Colon)
                    && tokens.get(pos + 3) == Some(&Tok::Bang) =>
            {
                let last = match tokens.get(pos + 2) {
                    Some(Tok::Ident(name) | Tok::QuotedIdent(name)) => name.as_str(),
                    _ => return None,
                };
                (first.as_str(), last, pos + 4, 4)
            }
            _ => return None,
        };
    let find_sheet = |name: &str| {
        workbook.sheets.iter().position(|sheet| sheet.name.eq_ignore_ascii_case(name))
    };
    let first_sheet = find_sheet(first_name)?;
    let last_sheet = find_sheet(last_name)?;
    if first_sheet > last_sheet {
        return None;
    }
    let (endpoint_sheet, first, end, consumed) =
        parse_reference_range_tokens_in_workbook(workbook, tokens, endpoint_pos, first_sheet)?;
    if endpoint_sheet != first_sheet {
        return None;
    }
    Some((
        first_sheet,
        last_sheet,
        first,
        end,
        prefix_consumed + consumed,
    ))
}

fn parse_reference_range_tokens_in_workbook(
    workbook: &WorkbookData,
    tokens: &[Tok],
    pos: usize,
    default_sheet: usize,
) -> Option<(usize, (usize, usize), (usize, usize), usize)> {
    let first = parse_reference_tokens(workbook, tokens, pos, default_sheet);
    match first {
        RefParse::Valid { sheet_idx, row, col, consumed } => {
            let mut end = (row, col);
            let mut total = consumed;
            if tokens.get(pos + consumed) == Some(&Tok::Colon) {
                match parse_reference_tokens(workbook, tokens, pos + consumed + 1, sheet_idx) {
                    RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: n }
                        if end_sheet == sheet_idx => {
                            end = (end_row, end_col);
                            total += 1 + n;
                        }
                    _ => return None,
                }
            }
            Some((sheet_idx, (row.min(end.0), col.min(end.1)),
                (row.max(end.0), col.max(end.1)), total))
        }
        RefParse::FullColumn { sheet_idx, col, consumed } => {
            if tokens.get(pos + consumed) != Some(&Tok::Colon) { return None; }
            match parse_reference_tokens(workbook, tokens, pos + consumed + 1, sheet_idx) {
                RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: n }
                    if end_sheet == sheet_idx => Some((sheet_idx, (0, col.min(end_col)),
                        (1_048_575, col.max(end_col)), consumed + 1 + n)),
                _ => None,
            }
        }
        RefParse::FullRow { sheet_idx, row, consumed } => {
            if tokens.get(pos + consumed) != Some(&Tok::Colon) { return None; }
            match parse_reference_tokens(workbook, tokens, pos + consumed + 1, sheet_idx) {
                RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: n }
                    if end_sheet == sheet_idx => Some((sheet_idx, (row.min(end_row), 0),
                        (row.max(end_row), 16_383), consumed + 1 + n)),
                _ => None,
            }
        }
        _ => None,
    }
}

/// Excel 中 LOG10 等标识符也可能符合 A1 地址的词法形状；紧跟左括号时必须视为函数名。
fn is_function_call(tokens: &[Tok], pos: usize) -> bool {
    matches!(
        (tokens.get(pos), tokens.get(pos + 1)),
        (Some(Tok::Ident(_)), Some(Tok::LParen))
    )
}

/// 扫描完整 token 流，为公式建立静态依赖。惰性分支不会执行，但其中的引用仍必须参与失效传播。
fn find_defined_name<'a>(
    workbook: &'a WorkbookData,
    current_sheet_idx: usize,
    name: &str,
) -> Option<&'a crate::model::DefinedName> {
    workbook.risk_info.defined_names.iter()
        .find(|defined| defined.local_sheet_id == Some(current_sheet_idx)
            && defined.name.eq_ignore_ascii_case(name))
        .or_else(|| workbook.risk_info.defined_names.iter()
            .find(|defined| defined.local_sheet_id.is_none()
                && defined.name.eq_ignore_ascii_case(name)))
}

fn extract_static_dependencies(
    workbook: &WorkbookData,
    formula_key: CellKey,
    tokens: &[Tok],
    dependents: &mut HashMap<CellKey, HashSet<CellKey>>,
    range_dependents: &mut HashSet<RangeDependency>,
    range_index: &mut RangeIndex,
) {
    let mut expanding_names = HashSet::new();
    extract_static_dependencies_inner(
        workbook, formula_key, tokens, dependents, range_dependents, range_index,
        &mut expanding_names, 0,
    );
}

fn extract_static_dependencies_inner(
    workbook: &WorkbookData,
    formula_key: CellKey,
    tokens: &[Tok],
    dependents: &mut HashMap<CellKey, HashSet<CellKey>>,
    range_dependents: &mut HashSet<RangeDependency>,
    range_index: &mut RangeIndex,
    expanding_names: &mut HashSet<String>,
    depth: usize,
) {
    if depth > 32 { return; }
    let mut pos = 0usize;
    while pos < tokens.len() {
        if let Some((first_sheet, last_sheet, start, end, consumed)) =
            parse_3d_reference_tokens(workbook, tokens, pos)
        {
            for sheet_idx in first_sheet..=last_sheet {
                let dependency = (formula_key, sheet_idx, start.0, start.1, end.0, end.1);
                if range_dependents.insert(dependency) {
                    index_range_dependency(range_index, dependency);
                }
            }
            pos += consumed;
            continue;
        }
        if is_function_call(tokens, pos) {
            pos += 1;
            continue;
        }
        match parse_reference_tokens(workbook, tokens, pos, formula_key.0) {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let end_pos = pos + consumed;
                if tokens.get(end_pos) == Some(&Tok::Colon) {
                    match parse_reference_tokens(workbook, tokens, end_pos + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                let start = (row.min(end_row), col.min(end_col));
                                let end = (row.max(end_row), col.max(end_col));
                                let dependency = (formula_key, sheet_idx, start.0, start.1, end.0, end.1);
                                if range_dependents.insert(dependency) { index_range_dependency(range_index, dependency); }
                                pos = end_pos + 1 + end_consumed;
                                continue;
                            }
                        _ => {}
                    }
                }
                dependents.entry((sheet_idx, row, col)).or_default().insert(formula_key);
                pos += consumed;
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                let end_pos = pos + consumed;
                if tokens.get(end_pos) == Some(&Tok::Colon) {
                    if let RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: end_consumed } =
                        parse_reference_tokens(workbook, tokens, end_pos + 1, sheet_idx) {
                        if end_sheet == sheet_idx {
                            let dependency = (formula_key, sheet_idx, 0, col.min(end_col), 1_048_575, col.max(end_col));
                            if range_dependents.insert(dependency) { index_range_dependency(range_index, dependency); }
                            pos = end_pos + 1 + end_consumed;
                            continue;
                        }
                    }
                }
                pos += consumed;
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                let end_pos = pos + consumed;
                if tokens.get(end_pos) == Some(&Tok::Colon) {
                    if let RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: end_consumed } =
                        parse_reference_tokens(workbook, tokens, end_pos + 1, sheet_idx) {
                        if end_sheet == sheet_idx {
                            let dependency = (formula_key, sheet_idx, row.min(end_row), 0, row.max(end_row), 16_383);
                            if range_dependents.insert(dependency) { index_range_dependency(range_index, dependency); }
                            pos = end_pos + 1 + end_consumed;
                            continue;
                        }
                    }
                }
                pos += consumed;
            }
            RefParse::MissingSheet { consumed } => pos += consumed,
            RefParse::NotRef => {
                if let Some(Tok::Ident(name)) = tokens.get(pos) {
                    if !is_function_call(tokens, pos) {
                        if let Some(defined) = find_defined_name(workbook, formula_key.0, name) {
                            let key = format!("{}:{}", defined.local_sheet_id.map_or_else(|| "*".to_string(), |id| id.to_string()), defined.name.to_ascii_lowercase());
                            if expanding_names.insert(key.clone()) {
                                let expr = defined.formula.trim().trim_start_matches('=');
                                if let Ok(expanded) = tokenize(expr) {
                                    extract_static_dependencies_inner(
                                        workbook, formula_key, &expanded, dependents,
                                        range_dependents, range_index, expanding_names, depth + 1,
                                    );
                                }
                                expanding_names.remove(&key);
                            }
                        }
                    }
                }
                pos += 1;
            }
        }
    }
}


/// 公式引擎对外可见的结构化诊断类型；词法、语法、函数和求值错误均通过此类型传播。
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum FormulaError {
    Lex { pos: usize, ch: char },
    Parse { pos: usize, expected: String },
    UnknownFunction { name: String },
    Unsupported { feature: String },
    Arity { name: String, expected: String, got: usize },
}
impl std::fmt::Display for FormulaError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Lex { pos, ch } => write!(f, "词法错误：位置 {pos} 的字符 {ch:?} 不受支持"),
            Self::Parse { pos, expected } => write!(f, "语法错误：位置 {pos}，预期 {expected}"),
            Self::UnknownFunction { name } => write!(f, "未知函数：{name}"),
            Self::Unsupported { feature } => write!(f, "暂不支持：{feature}"),
            Self::Arity { name, expected, got } => write!(f, "函数 {name} 参数数量错误：预期 {expected}，实际 {got}"),
        }
    }
}
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct FormulaDiagnostic {
    pub sheet_idx: usize,
    pub row: usize,
    pub col: usize,
    pub error: FormulaError,
}

fn is_known_function_name(name: &str) -> bool {
    matches!(name,
        "IF"|"IFERROR"|"IFNA"|"IFS"|"SWITCH"|"CHOOSE"|"SUM"|"AVERAGE"|"COUNT"|"COUNTA"|"COUNTBLANK"|
        "MIN"|"MAX"|"MAXIFS"|"MINIFS"|"MEDIAN"|"PRODUCT"|"SUMIF"|"SUMIFS"|"COUNTIF"|"COUNTIFS"|"AVERAGEIF"|"AVERAGEIFS"|"SUMPRODUCT"|
        "ABS"|"SQRT"|"EXP"|"LN"|"LOG"|"LOG10"|"POWER"|"MOD"|"PI"|"INT"|"SIGN"|"ROUND"|"ROUNDUP"|"ROUNDDOWN"|
        "TRUNC"|"CEILING"|"FLOOR"|"MROUND"|"GCD"|"LCM"|"FACT"|"COMBIN"|"PERMUT"|"EVEN"|"ODD"|"SUMSQ"|
        "RAND"|"RANDBETWEEN"|"STDEV.S"|"STDEV.P"|"VAR.S"|"VAR.P"|"LARGE"|"SMALL"|"RANK.EQ"|
        "PERCENTILE.INC"|"QUARTILE.INC"|"AVERAGEA"|"SUBTOTAL"|"XLOOKUP"|"XMATCH"|"LOOKUP"|"INDEX"|"MATCH"|
        "VLOOKUP"|"HLOOKUP"|"DATE"|"DATEVALUE"|"YEAR"|"MONTH"|"DAY"|"HOUR"|"MINUTE"|"SECOND"|"TODAY"|"NOW"|
        "DATEDIF"|"DAYS"|"DAYS360"|"YEARFRAC"|"TIME"|"WEEKDAY"|"WEEKNUM"|"EDATE"|"EOMONTH"|"ISOWEEKNUM"|"NETWORKDAYS"|"WORKDAY"|"NETWORKDAYS.INTL"|"WORKDAY.INTL"|
        "LEN"|"LEFT"|"RIGHT"|"MID"|"FIND"|"SEARCH"|"SUBSTITUTE"|"REPLACE"|"REPT"|"EXACT"|"UPPER"|"LOWER"|"PROPER"|"TRIM"|
        "CLEAN"|"CONCAT"|"CONCATENATE"|"TEXT"|"TEXTJOIN"|"VALUE"|"NUMBERVALUE"|"CHAR"|"CODE"|"UNICHAR"|
        "UNICODE"|"FIXED"|"ASC"|"DBCS"|"ISERROR"|"ISERR"|"ISNA"|"ISBLANK"|"ISNUMBER"|"ISTEXT"|"ISLOGICAL"|
        "ISNONTEXT"|"ISEVEN"|"ISODD"|"ISREF"|"ISFORMULA"|"ROW"|"COLUMN"|"ROWS"|"COLUMNS"|
        "OFFSET"|"INDIRECT"|"ADDRESS"|"AND"|"OR"|"NOT"|"XOR"|"TYPE"|"ERROR.TYPE"|"N"|"T"|"NA"|"TRUE"|"FALSE")
}

/// 完整重算并返回未计算公式的诊断。Unsupported 公式仍保留原缓存单元格，不会被错误文本覆盖。
pub fn recalculate_workbook_with_diagnostics(
    workbook: &mut WorkbookData,
    graph: &mut FormulaDependencyGraph,
) -> Vec<FormulaDiagnostic> {
    recalculate_workbook_with_graph(workbook,graph);
    let mut diagnostics=Vec::new();
    for (key, result) in &graph.cache {
        if let Err(error) = result {
            diagnostics.push(FormulaDiagnostic {
                sheet_idx: key.0,
                row: key.1,
                col: key.2,
                error: error.clone(),
            });
        }
    }
    diagnostics.sort_by_key(|d|(d.sheet_idx,d.row,d.col));
    diagnostics
}

/// 增量重算的变更类型。公式文本或工作表结构变化时必须重建依赖图。
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ChangeKind { Value, Formula, Structure }

/// 公式依赖图与公式结果缓存。输入单元格变化时，只失效并重算其传递依赖公式。
#[derive(Default)]
pub struct FormulaDependencyGraph {
    /// 静态依赖：由完整公式 token 流提取，覆盖惰性分支。
    static_dependents: HashMap<CellKey, HashSet<CellKey>>,
    static_range_dependents: HashSet<RangeDependency>,
    static_range_index: RangeIndex,
    /// 动态依赖：由实际求值过程补充，兼容静态扫描未覆盖的表达式形态。
    dependents: HashMap<CellKey, HashSet<CellKey>>,
    range_dependents: HashSet<RangeDependency>,
    range_index: RangeIndex,
    cache: HashMap<CellKey, Result<FVal, FormulaError>>,
    /// Formula-text keyed token cache shared by static dependency scanning and evaluation.
    token_cache: HashMap<String, Result<Arc<Vec<Tok>>, FormulaError>>,
    valid: bool,
    last_recalculated_count: usize,
}

struct Evaluator<'a> {
    workbook: &'a WorkbookData,
    current_sheet_idx: usize,
    current_formula: Option<CellKey>,
    cache: &'a mut HashMap<CellKey, Result<FVal, FormulaError>>,
    token_cache: &'a mut HashMap<String, Result<Arc<Vec<Tok>>, FormulaError>>,
    dependents: &'a mut HashMap<CellKey, HashSet<CellKey>>,
    range_dependents: &'a mut HashSet<RangeDependency>,
    range_index: &'a mut RangeIndex,
    visiting: &'a mut HashSet<CellKey>,
}

impl<'a> Evaluator<'a> {
    fn parse_reference_at(&self, tokens: &[Tok], pos: usize, default_sheet: usize) -> RefParse {
        parse_reference_tokens(self.workbook, tokens, pos, default_sheet)
    }

    fn eval_cell(&mut self, sheet_idx: usize, r: usize, c: usize) -> Result<FVal, FormulaError> {
        let key = (sheet_idx, r, c);
        if let Some(parent) = self.current_formula {
            if parent != key {
                self.dependents.entry(key).or_default().insert(parent);
            }
        }
        if let Some(cached) = self.cache.get(&key) {
            return cached.clone();
        }
        let Some(sheet) = self.workbook.sheets.get(sheet_idx) else {
            return Ok(FVal::Err("#REF!"));
        };
        if let Some(formula) = sheet.formulas.get(&(r, c)).cloned() {
            if self.visiting.contains(&key) { return Ok(FVal::Err("#CYCLE!")); }
            // Windows 测试线程栈较小；保守限制为 64 层，避免深链在保护触发前耗尽栈。
            if self.visiting.len() >= 64 { return Ok(FVal::Err("#NUM!")); }
            self.visiting.insert(key);
            let previous_sheet = self.current_sheet_idx;
            let previous_formula = self.current_formula;
            self.current_sheet_idx = sheet_idx;
            self.current_formula = Some(key);
            let res = self.eval_formula_str(&formula);
            self.current_sheet_idx = previous_sheet;
            self.current_formula = previous_formula;
            self.visiting.remove(&key);
            match res {
                EvalOutcome::Value(v) => {
                    self.cache.insert(key, Ok(v.clone()));
                    Ok(v)
                }
                EvalOutcome::Unsupported(error) => {
                    // 不可解码公式必须保留 Calamine 提供的原始缓存单元格，
                    // 同时把真实解析错误保存在缓存中供诊断 API 直接返回。
                    self.cache.insert(key, Err(error.clone()));
                    Err(error)
                }
            }
        } else {
            Ok(self.raw_cell_to_fval(sheet_idx, r, c))
        }
    }

    fn raw_cell_to_fval(&self, sheet_idx: usize, r: usize, c: usize) -> FVal {
        let Some(cell) = self.workbook.sheets.get(sheet_idx).and_then(|sheet| sheet.rows.get(r)).and_then(|rw| rw.get(c)) else {
            return FVal::Empty;
        };
        match cell.kind {
            CellKind::Empty => FVal::Empty,
            CellKind::Number => match cell.text.trim().parse::<f64>() {
                Ok(n) if n.is_finite() => FVal::Num(n),
                Ok(_) => FVal::Err("#NUM!"),
                Err(_) => FVal::Text(cell.text.clone()),
            },
            CellKind::Bool => FVal::Bool(cell.text.eq_ignore_ascii_case("true")),
            CellKind::Error => FVal::Err(match cell.text.as_str() {
                "#NULL!" => "#NULL!",
                "#DIV/0!" => "#DIV/0!",
                "#VALUE!" => "#VALUE!",
                "#REF!" => "#REF!",
                "#NAME?" => "#NAME?",
                "#NUM!" => "#NUM!",
                "#N/A" => "#N/A",
                "#SPILL!" => "#SPILL!",
                "#CALC!" => "#CALC!",
                "#FIELD!" => "#FIELD!",
                "#BLOCKED!" => "#BLOCKED!",
                "#GETTING_DATA" => "#GETTING_DATA",
                _ => "#VALUE!",
            }),
            CellKind::Text => FVal::Text(cell.text.clone()),
            CellKind::Date => cell.date_serial
                .map(FVal::Num)
                .unwrap_or_else(|| {
                    if cell.text.is_empty() { FVal::Empty } else { FVal::Text(cell.text.clone()) }
                }),
        }
    }

    fn eval_formula_str(&mut self, formula: &str) -> EvalOutcome {
        let expr = formula.trim().trim_start_matches('=');
        let tokenized = match self.token_cache.get(expr) {
            Some(cached) => cached.clone(),
            None => {
                let tokenized = tokenize(expr).map(Arc::new);
                self.token_cache.insert(expr.to_string(), tokenized.clone());
                tokenized
            }
        };
        let tokens = match tokenized {
            Ok(tokens) => tokens,
            Err(error) => return EvalOutcome::Unsupported(error),
        };
        if tokens.is_empty() {
            return EvalOutcome::Value(FVal::Empty);
        }
        let mut pos = 0usize;
        match self.parse_cmp(&tokens, &mut pos) {
            Ok(v) if pos == tokens.len() => EvalOutcome::Value(v),
            Ok(_) => EvalOutcome::Unsupported(FormulaError::Parse {
                pos,
                expected: "公式结束".to_string(),
            }),
            Err(error) => EvalOutcome::Unsupported(error),
        }
    }

    fn parse_cmp(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let mut left = self.parse_concat(t, p)?;
        while let Some(op) = t.get(*p) {
            let op_code = match op {
                Tok::Eq => 0,
                Tok::Ne => 1,
                Tok::Lt => 2,
                Tok::Le => 3,
                Tok::Gt => 4,
                Tok::Ge => 5,
                _ => break,
            };
            *p += 1;
            let right = self.parse_concat(t, p)?;
            left = cmp_vals(&left, &right, op_code);
        }
        Ok(left)
    }

    fn parse_concat(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let mut left = self.parse_add_sub(t, p)?;
        while t.get(*p) == Some(&Tok::Amp) {
            *p += 1;
            let right = self.parse_add_sub(t, p)?;
            if let FVal::Err(e) = left {
                left = FVal::Err(e);
            } else if let FVal::Err(e) = right {
                left = FVal::Err(e);
            } else {
                left = FVal::Text(format!("{}{}", left.as_text(), right.as_text()));
            }
        }
        Ok(left)
    }

    fn parse_add_sub(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let mut left = self.parse_mul_div(t, p)?;
        while let Some(op) = t.get(*p) {
            let is_add = match op {
                Tok::Plus => true,
                Tok::Minus => false,
                _ => break,
            };
            *p += 1;
            let right = self.parse_mul_div(t, p)?;
            left = match (left.as_num(), right.as_num()) {
                (Ok(a), Ok(b)) => number_result(if is_add { a + b } else { a - b }),
                (Err(e), _) | (_, Err(e)) => FVal::Err(e),
            };
        }
        Ok(left)
    }

    fn parse_mul_div(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let mut left = self.parse_pow(t, p)?;
        while let Some(op) = t.get(*p) {
            let is_mul = match op {
                Tok::Star => true,
                Tok::Slash => false,
                _ => break,
            };
            *p += 1;
            let right = self.parse_pow(t, p)?;
            left = match (left.as_num(), right.as_num()) {
                (Ok(a), Ok(b)) => {
                    if is_mul { number_result(a * b) }
                    else if b == 0.0 { FVal::Err("#DIV/0!") }
                    else { number_result(a / b) }
                }
                (Err(e), _) | (_, Err(e)) => FVal::Err(e),
            };
        }
        Ok(left)
    }

    fn parse_pow(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let left = self.parse_unary(t, p)?;
        if t.get(*p) == Some(&Tok::Caret) {
            *p += 1;
            let right = self.parse_pow(t, p)?;
            return match (left.as_num(), right.as_num()) {
                (Ok(a), Ok(b)) => Ok(number_result(a.powf(b))),
                (Err(e), _) | (_, Err(e)) => Ok(FVal::Err(e)),
            };
        }
        Ok(left)
    }

    fn parse_unary(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        match t.get(*p) {
            Some(Tok::Plus) => {
                *p += 1;
                self.parse_unary(t, p)
            }
            Some(Tok::Minus) => {
                *p += 1;
                let v = self.parse_unary(t, p)?;
                Ok(match v.as_num() {
                    Ok(n) => FVal::Num(-n),
                    Err(e) => FVal::Err(e),
                })
            }
            _ => self.parse_primary(t, p),
        }
    }

    fn parse_primary(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        // Function names such as LOG10 also match Excel A1-style cell references.
        // Prefer a function call when an identifier is immediately followed by '('.
        let is_function_call = is_function_call(t, *p);
        if !is_function_call {
            if let Some((first_sheet, last_sheet, start, end, consumed)) =
                self.parse_3d_reference_range_tokens(t, *p)
            {
                *p += consumed;
                self.register_dynamic_range_dependency(first_sheet, start, end);
                if last_sheet > first_sheet {
                    // A bare 3-D reference in scalar context uses the first sheet's
                    // top-left cell; aggregate functions retain the complete 3-D area.
                }
                return Ok(self.eval_cell(first_sheet, start.0, start.1)
                    .unwrap_or_else(|_| self.raw_cell_to_fval(first_sheet, start.0, start.1)));
            }
            if let Some(Tok::Ident(name)) = t.get(*p) {
                if !name.eq_ignore_ascii_case("TRUE") && !name.eq_ignore_ascii_case("FALSE") {
                    if let Some(argument) = self.resolve_defined_name_argument(name) {
                        *p += 1;
                        return match argument {
                            EvalArg::Val(value) => Ok(value),
                            EvalArg::Range { sheet_idx, start, .. } =>
                                Ok(self.eval_cell(sheet_idx, start.0, start.1)
                                    .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, start.0, start.1))),
                            EvalArg::Array { values, .. } => Ok(values.into_iter().next().unwrap_or(FVal::Empty)),
                        };
                    }
                }
            }
            match self.parse_reference_at(t, *p, self.current_sheet_idx) {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                *p += consumed;
                return Ok(self.eval_cell(sheet_idx, row, col)
                    .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col)));
            }
            RefParse::MissingSheet { consumed } => {
                *p += consumed;
                return Ok(FVal::Err("#REF!"));
            }
                RefParse::FullColumn { .. } | RefParse::FullRow { .. } => {}
                RefParse::NotRef => {}
            }
        }

        let Some(tok) = t.get(*p).cloned() else {
            return Err(FormulaError::Parse { pos: *p, expected: "值、引用或函数调用".to_string() });
        };
        match tok {
            Tok::RefError => {
                *p += 1;
                Ok(FVal::Err("#REF!"))
            }
            Tok::Num(n) => {
                *p += 1;
                Ok(FVal::Num(n))
            }
            Tok::Str(s) => {
                *p += 1;
                Ok(FVal::Text(s))
            }
            Tok::LParen => {
                *p += 1;
                let v = self.parse_cmp(t, p)?;
                if t.get(*p) != Some(&Tok::RParen) { return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() }); }
                *p += 1;
                Ok(v)
            }
            Tok::Ident(name) => {
                *p += 1;
                if t.get(*p) == Some(&Tok::LParen) {
                    *p += 1;
                    let upper = name.to_ascii_uppercase();
                    if matches!(upper.as_str(), "OFFSET" | "INDIRECT") {
                        let argument = self.parse_dynamic_reference_function_after_open(&upper, t, p)?;
                        if t.get(*p) != Some(&Tok::RParen) {
                            return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() });
                        }
                        *p += 1;
                        return self.eval_reference_arg_scalar(argument);
                    }
                    if matches!(upper.as_str(), "ROWS" | "COLUMNS")
                        && t.get(*p) == Some(&Tok::LBrace)
                    {
                        let array = self.parse_array_constant(t, p)?;
                        if t.get(*p) != Some(&Tok::RParen) {
                            return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() });
                        }
                        *p += 1;
                        if let EvalArg::Array { rows, cols, .. } = array {
                            return Ok(FVal::Num(if upper == "ROWS" { rows as f64 } else { cols as f64 }));
                        }
                        return Ok(FVal::Err("#VALUE!"));
                    }
                    if matches!(upper.as_str(), "ISREF" | "ISFORMULA" | "ROW" | "COLUMN" | "ROWS" | "COLUMNS") {
                        let value = self.parse_reference_metadata_function(&upper, t, p)?;
                        if t.get(*p) != Some(&Tok::RParen) {
                            return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() });
                        }
                        *p += 1;
                        return Ok(value);
                    }
                    if matches!(upper.as_str(), "IF" | "IFERROR" | "IFNA" | "IFS" | "SWITCH" | "CHOOSE") {
                        let value = self.parse_lazy_function(&upper, t, p)?;
                        if t.get(*p) != Some(&Tok::RParen) { return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() }); }
                        *p += 1;
                        return Ok(value);
                    }
                    let mut args = Vec::new();
                    if t.get(*p) != Some(&Tok::RParen) {
                        loop {
                            args.push(self.parse_fn_arg(t, p)?);
                            if t.get(*p) == Some(&Tok::Comma) {
                                *p += 1;
                            } else {
                                break;
                            }
                        }
                    }
                    if t.get(*p) != Some(&Tok::RParen) { return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() }); }
                    *p += 1;
                    self.eval_function(&upper, args)
                } else if name.eq_ignore_ascii_case("TRUE") {
                    Ok(FVal::Bool(true))
                } else if name.eq_ignore_ascii_case("FALSE") {
                    Ok(FVal::Bool(false))
                } else {
                    Err(FormulaError::Parse { pos: *p, expected: "单元格引用、TRUE/FALSE 或函数调用".to_string() })
                }
            }
            _ => Err(FormulaError::Parse { pos: *p, expected: "值、引用或函数调用".to_string() }),
        }
    }

    fn skip_remaining_fn_args(&self, t: &[Tok], p: &mut usize) -> Result<(), FormulaError> {
        if !matches!(t.get(*p), Some(Tok::Comma | Tok::RParen) | None) {
            self.skip_fn_argument(t, p)?;
        }
        while t.get(*p) == Some(&Tok::Comma) {
            *p += 1;
            if t.get(*p) == Some(&Tok::RParen) { break; }
            self.skip_fn_argument(t, p)?;
        }
        Ok(())
    }

    fn has_top_level_comma(&self, t: &[Tok], mut p: usize) -> bool {
        let mut depth=0usize;
        while let Some(token)=t.get(p) {
            match token {
                Tok::LParen=>depth+=1,
                Tok::RParen if depth==0=>return false,
                Tok::RParen=>depth-=1,
                Tok::LBrace=>depth+=1,
                Tok::RBrace=>depth=depth.saturating_sub(1),
                Tok::Comma if depth==0=>return true,
                _=>{}
            }
            p+=1;
        }
        false
    }

    /// 跳过当前函数参数而不求值；用于 IF/IFERROR/IFNA 的惰性分支。
    fn skip_fn_argument(&self, t: &[Tok], p: &mut usize) -> Result<(), FormulaError> {
        let start = *p;
        let mut depth = 0usize;
        while let Some(token) = t.get(*p) {
            match token {
                Tok::LParen => depth += 1,
                Tok::RParen if depth == 0 => break,
                Tok::RParen => depth -= 1,
                Tok::LBrace => depth += 1,
                Tok::RBrace => depth = depth.saturating_sub(1),
                Tok::Comma if depth == 0 => break,
                _ => {}
            }
            *p += 1;
        }
        if *p == start {
            Err(FormulaError::Parse { pos: *p, expected: "函数参数".to_string() })
        } else {
            Ok(())
        }
    }

    fn parse_lazy_function(&mut self, name: &str, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let first = self.parse_fn_arg(t, p)?;
        if t.get(*p) != Some(&Tok::Comma) { return Ok(FVal::Err("#VALUE!")); }
        *p += 1;
        match name {
            "IFS" => {
                let mut condition=match first {
                    EvalArg::Val(v)=>v.as_bool(),
                    EvalArg::Range{..} | EvalArg::Array{..}=>Err("#VALUE!"),
                };
                loop {
                    if condition==Ok(true) {
                        let selected=if matches!(t.get(*p),Some(Tok::Comma|Tok::RParen)) {FVal::Err("#VALUE!")}
                            else {match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")}};
                        self.skip_remaining_fn_args(t,p)?;
                        return Ok(selected);
                    }
                    if condition.is_err() {
                        let error=condition.err().unwrap_or("#VALUE!");
                        self.skip_fn_argument(t,p)?;
                        self.skip_remaining_fn_args(t,p)?;
                        return Ok(FVal::Err(error));
                    }
                    self.skip_fn_argument(t,p)?;
                    if t.get(*p)==Some(&Tok::RParen) { return Ok(FVal::Err("#N/A")); }
                    if t.get(*p)!=Some(&Tok::Comma) { return Ok(FVal::Err("#VALUE!")); }
                    *p+=1;
                    condition=match self.parse_fn_arg(t,p)? {
                        EvalArg::Val(v)=>v.as_bool(),
                        EvalArg::Range{..} | EvalArg::Array{..}=>Err("#VALUE!"),
                    };
                }
            }
            "CHOOSE" => {
                let index=match first {EvalArg::Val(v)=>v.as_num(),_=>Err("#VALUE!")};
                let index=match index {Ok(n) if n.is_finite() && n.fract()==0.0 && n>=1.0=>n as usize,_=>{self.skip_remaining_fn_args(t,p)?;return Ok(FVal::Err("#VALUE!"));}};
                for _ in 1..index {
                    if t.get(*p)==Some(&Tok::RParen) {return Ok(FVal::Err("#VALUE!"));}
                    self.skip_fn_argument(t,p)?;
                    if t.get(*p)==Some(&Tok::Comma) {*p+=1;} else {return Ok(FVal::Err("#VALUE!"));}
                }
                let selected=match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")};
                self.skip_remaining_fn_args(t,p)?;
                Ok(selected)
            }
            "SWITCH" => {
                let expression=match first {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>return Ok(FVal::Err("#VALUE!"))};
                loop {
                    if t.get(*p)==Some(&Tok::RParen) {return Ok(FVal::Err("#N/A"));}
                    let candidate=match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")};
                    if t.get(*p)==Some(&Tok::RParen) {return Ok(candidate);}
                    if t.get(*p)!=Some(&Tok::Comma) {return Ok(FVal::Err("#VALUE!"));}
                    *p+=1;
                    let matched=compare_fvals(&expression,&candidate)==Some(std::cmp::Ordering::Equal);
                    if matched {
                        let selected=match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")};
                        self.skip_remaining_fn_args(t,p)?;
                        return Ok(selected);
                    }
                    self.skip_fn_argument(t,p)?;
                    if t.get(*p)==Some(&Tok::RParen) {return Ok(FVal::Err("#N/A"));}
                    if t.get(*p)!=Some(&Tok::Comma) {return Ok(FVal::Err("#VALUE!"));}
                    *p+=1;
                    if !self.has_top_level_comma(t,*p) {
                        let default=match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")};
                        return Ok(default);
                    }
                }
            }
            "IF" => {
                let condition = match first {
                    EvalArg::Val(value) => value.as_bool(),
                    EvalArg::Range { .. } | EvalArg::Array { .. } => Err("#VALUE!"),
                };
                let true_branch_missing = matches!(t.get(*p), Some(Tok::Comma | Tok::RParen));
                match condition {
                    Ok(true) => {
                        let selected = if true_branch_missing {
                            EvalArg::Val(FVal::Num(0.0))
                        } else {
                            self.parse_fn_arg(t, p)?
                        };
                        if t.get(*p) == Some(&Tok::Comma) {
                            *p += 1;
                            if t.get(*p) != Some(&Tok::RParen) {
                                self.skip_fn_argument(t, p)?;
                            }
                        }
                        match selected {
                            EvalArg::Val(value) => Ok(value),
                            EvalArg::Range { .. } | EvalArg::Array { .. } => Ok(FVal::Err("#VALUE!")),
                        }
                    }
                    Ok(false) => {
                        if !true_branch_missing {
                            self.skip_fn_argument(t, p)?;
                        }
                        if t.get(*p) == Some(&Tok::Comma) {
                            *p += 1;
                            if t.get(*p) == Some(&Tok::RParen) {
                                Ok(FVal::Bool(false))
                            } else {
                                match self.parse_fn_arg(t, p)? {
                                    EvalArg::Val(value) => Ok(value),
                                    EvalArg::Range { .. } | EvalArg::Array { .. } => Ok(FVal::Err("#VALUE!")),
                                }
                            }
                        } else {
                            Ok(FVal::Bool(false))
                        }
                    }
                    Err(error) => {
                        if !true_branch_missing {
                            self.skip_fn_argument(t, p)?;
                        }
                        if t.get(*p) == Some(&Tok::Comma) {
                            *p += 1;
                            if t.get(*p) != Some(&Tok::RParen) {
                                self.skip_fn_argument(t, p)?;
                            }
                        }
                        Ok(FVal::Err(error))
                    }
                }
            }
            "IFERROR" | "IFNA" => {
                let should_fallback = match &first {
                    EvalArg::Val(FVal::Err(error)) if name == "IFERROR" => {
                        let _ = error;
                        true
                    }
                    EvalArg::Val(FVal::Err("#N/A")) if name == "IFNA" => true,
                    _ => false,
                };
                if should_fallback {
                    match self.parse_fn_arg(t, p)? {
                        EvalArg::Val(value) => Ok(value),
                        EvalArg::Range { .. } | EvalArg::Array { .. } => Ok(FVal::Err("#VALUE!")),
                    }
                } else {
                    self.skip_fn_argument(t, p)?;
                    match first {
                        EvalArg::Val(value) => Ok(value),
                        EvalArg::Range { .. } | EvalArg::Array { .. } => Ok(FVal::Err("#VALUE!")),
                    }
                }
            }
            _ => Err(FormulaError::Unsupported { feature: format!("惰性函数 {name} 尚未实现") }),
        }
    }

    fn parse_reference_metadata_function(
        &mut self,
        name: &str,
        tokens: &[Tok],
        pos: &mut usize,
    ) -> Result<FVal, FormulaError> {
        if tokens.get(*pos) == Some(&Tok::RParen) {
            return match (name, self.current_formula) {
                ("ROW", Some((_, row, _))) => Ok(FVal::Num((row + 1) as f64)),
                ("COLUMN", Some((_, _, col))) => Ok(FVal::Num((col + 1) as f64)),
                _ => Ok(FVal::Err("#VALUE!")),
            };
        }

        // OFFSET / INDIRECT produce references, so reference metadata functions
        // must inspect the reference itself instead of its implicit-intersection value.
        if is_function_call(tokens, *pos) {
            if let Some(Tok::Ident(function_name)) = tokens.get(*pos) {
                let function_name = function_name.to_ascii_uppercase();
                if matches!(function_name.as_str(), "OFFSET" | "INDIRECT") {
                    *pos += 2;
                    let argument = self.parse_dynamic_reference_function_after_open(
                        &function_name, tokens, pos,
                    )?;
                    if tokens.get(*pos) != Some(&Tok::RParen) {
                        return Err(FormulaError::Parse {
                            pos: *pos,
                            expected: "动态引用函数右括号 ')'".to_string(),
                        });
                    }
                    *pos += 1;
                    return Ok(match argument {
                        EvalArg::Range { sheet_idx, start, end } => match name {
                            "ISREF" => FVal::Bool(true),
                            "ISFORMULA" => FVal::Bool(self.workbook.sheets.get(sheet_idx)
                                .is_some_and(|sheet| sheet.formulas.contains_key(&start))),
                            "ROW" => FVal::Num((start.0 + 1) as f64),
                            "COLUMN" => FVal::Num((start.1 + 1) as f64),
                            "ROWS" => FVal::Num((end.0 - start.0 + 1) as f64),
                            "COLUMNS" => FVal::Num((end.1 - start.1 + 1) as f64),
                            _ => FVal::Err("#VALUE!"),
                        },
                        EvalArg::Array { rows, cols, .. } => match name {
                            "ISREF" | "ISFORMULA" => FVal::Bool(false),
                            "ROWS" => FVal::Num(rows as f64),
                            "COLUMNS" => FVal::Num(cols as f64),
                            _ => FVal::Err("#VALUE!"),
                        },
                        EvalArg::Val(FVal::Err(error)) => FVal::Err(error),
                        EvalArg::Val(_) => match name {
                            "ISREF" | "ISFORMULA" => FVal::Bool(false),
                            _ => FVal::Err("#VALUE!"),
                        },
                    });
                }
            }
        }

        if let Some((first_sheet, last_sheet, start, end, consumed)) =
            self.parse_3d_reference_range_tokens(tokens, *pos)
        {
            *pos += consumed;
            for sheet_idx in first_sheet..=last_sheet {
                self.register_dynamic_range_dependency(sheet_idx, start, end);
            }
            return Ok(match name {
                "ISREF" => FVal::Bool(true),
                "ISFORMULA" => FVal::Bool(self.workbook.sheets.get(first_sheet)
                    .is_some_and(|sheet| sheet.formulas.contains_key(&start))),
                "ROW" => FVal::Num((start.0 + 1) as f64),
                "COLUMN" => FVal::Num((start.1 + 1) as f64),
                "ROWS" => FVal::Num((end.0 - start.0 + 1) as f64),
                "COLUMNS" => FVal::Num((end.1 - start.1 + 1) as f64),
                _ => FVal::Err("#VALUE!"),
            });
        }

        let first = *pos;
        let parsed = self.parse_reference_at(tokens, first, self.current_sheet_idx);
        let (sheet_idx, start_ref, end_ref, consumed) = match parsed {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let mut end_ref = (row, col);
                let mut total = consumed;
                if tokens.get(first + consumed) == Some(&Tok::Colon) {
                    match self.parse_reference_at(tokens, first + consumed + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: er, col: ec, consumed: n } if end_sheet == sheet_idx => {
                            end_ref = (er, ec);
                            total += 1 + n;
                        }
                        _ => return Ok(FVal::Err("#REF!")),
                    }
                }
                (sheet_idx, (row, col), end_ref, total)
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                let colon_pos = first + consumed;
                if tokens.get(colon_pos) != Some(&Tok::Colon) {
                    *pos = colon_pos;
                    return if matches!(name, "ISREF" | "ISFORMULA") { Ok(FVal::Bool(false)) } else { Ok(FVal::Err("#VALUE!")) };
                }
                match self.parse_reference_at(tokens, colon_pos + 1, sheet_idx) {
                    RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: n } if end_sheet == sheet_idx =>
                        (sheet_idx, (0, col.min(end_col)), (1_048_575, col.max(end_col)), consumed + 1 + n),
                    _ => return Ok(FVal::Err("#REF!")),
                }
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                let colon_pos = first + consumed;
                if tokens.get(colon_pos) != Some(&Tok::Colon) {
                    *pos = colon_pos;
                    return if matches!(name, "ISREF" | "ISFORMULA") { Ok(FVal::Bool(false)) } else { Ok(FVal::Err("#VALUE!")) };
                }
                match self.parse_reference_at(tokens, colon_pos + 1, sheet_idx) {
                    RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: n } if end_sheet == sheet_idx =>
                        (sheet_idx, (row.min(end_row), 0), (row.max(end_row), 16_383), consumed + 1 + n),
                    _ => return Ok(FVal::Err("#REF!")),
                }
            }
            RefParse::MissingSheet { consumed } => {
                *pos = first + consumed;
                if tokens.get(*pos) == Some(&Tok::Colon) {
                    *pos += 1;
                    match self.parse_reference_at(tokens, *pos, self.current_sheet_idx) {
                        RefParse::Valid { consumed, .. }
                        | RefParse::FullColumn { consumed, .. }
                        | RefParse::FullRow { consumed, .. }
                        | RefParse::MissingSheet { consumed } => *pos += consumed,
                        RefParse::NotRef => {}
                    }
                }
                return if matches!(name, "ISREF" | "ISFORMULA") { Ok(FVal::Bool(false)) } else { Ok(FVal::Err("#REF!")) };
            }
            RefParse::NotRef => {
                let _ = self.parse_cmp(tokens, pos)?;
                return if matches!(name, "ISREF" | "ISFORMULA") { Ok(FVal::Bool(false)) } else { Ok(FVal::Err("#VALUE!")) };
            }
        };
        *pos = first + consumed;
        let start = (start_ref.0.min(end_ref.0), start_ref.1.min(end_ref.1));
        let end = (start_ref.0.max(end_ref.0), start_ref.1.max(end_ref.1));

        match name {
            "ISREF" => Ok(FVal::Bool(true)),
            "ISFORMULA" => Ok(FVal::Bool(self.workbook.sheets.get(sheet_idx)
                .is_some_and(|sheet| sheet.formulas.contains_key(&start)))),
            "ROW" => Ok(FVal::Num((start.0 + 1) as f64)),
            "COLUMN" => Ok(FVal::Num((start.1 + 1) as f64)),
            "ROWS" => Ok(FVal::Num((end.0 - start.0 + 1) as f64)),
            "COLUMNS" => Ok(FVal::Num((end.1 - start.1 + 1) as f64)),
            _ => Ok(FVal::Err("#VALUE!")),
        }
    }

    fn parse_array_constant(&self, tokens: &[Tok], pos: &mut usize) -> Result<EvalArg, FormulaError> {
        if tokens.get(*pos) != Some(&Tok::LBrace) {
            return Err(FormulaError::Parse { pos: *pos, expected: "数组常量起始符 '{'".to_string() });
        }
        *pos += 1;
        let mut values = Vec::new();
        let mut rows = 1usize;
        let mut row_cols = 0usize;
        let mut expected_cols = None;
        loop {
            let value = match tokens.get(*pos) {
                Some(Tok::Num(number)) => FVal::Num(*number),
                Some(Tok::Str(text)) => FVal::Text(text.clone()),
                Some(Tok::Ident(name)) if name.eq_ignore_ascii_case("TRUE") => FVal::Bool(true),
                Some(Tok::Ident(name)) if name.eq_ignore_ascii_case("FALSE") => FVal::Bool(false),
                Some(Tok::RefError) => FVal::Err("#REF!"),
                _ => return Err(FormulaError::Parse { pos: *pos, expected: "数组常量中的数字、文本、逻辑值或错误值".to_string() }),
            };
            values.push(value);
            row_cols += 1;
            *pos += 1;

            match tokens.get(*pos) {
                Some(Tok::Comma) => *pos += 1,
                Some(Tok::Semicolon) => {
                    if expected_cols.is_some_and(|cols| cols != row_cols) {
                        return Err(FormulaError::Parse { pos: *pos, expected: "每行具有相同列数的矩形数组".to_string() });
                    }
                    expected_cols = Some(row_cols);
                    rows += 1;
                    row_cols = 0;
                    *pos += 1;
                }
                Some(Tok::RBrace) => {
                    if expected_cols.is_some_and(|cols| cols != row_cols) {
                        return Err(FormulaError::Parse { pos: *pos, expected: "每行具有相同列数的矩形数组".to_string() });
                    }
                    let cols = expected_cols.unwrap_or(row_cols);
                    *pos += 1;
                    return Ok(EvalArg::Array { values, rows, cols });
                }
                _ => return Err(FormulaError::Parse { pos: *pos, expected: "数组列分隔符 ','、行分隔符 ';' 或结束符 '}'".to_string() }),
            }
        }
    }

    fn resolve_defined_name_argument(&mut self, name: &str) -> Option<EvalArg> {
        let formula = find_defined_name(self.workbook, self.current_sheet_idx, name)?.formula.clone();
        let expr = formula.trim().trim_start_matches('=').to_string();
        let tokenized = match self.token_cache.get(&expr) {
            Some(cached) => cached.clone(),
            None => {
                let parsed = tokenize(&expr).map(Arc::new);
                self.token_cache.insert(expr.clone(), parsed.clone());
                parsed
            }
        };
        let tokens = tokenized.ok()?;

        if tokens.len() == 1 {
            let literal = match tokens.first()? {
                Tok::Num(value) => Some(FVal::Num(*value)),
                Tok::Str(value) => Some(FVal::Text(value.clone())),
                Tok::Ident(value) if value.eq_ignore_ascii_case("TRUE") => Some(FVal::Bool(true)),
                Tok::Ident(value) if value.eq_ignore_ascii_case("FALSE") => Some(FVal::Bool(false)),
                Tok::RefError => Some(FVal::Err("#REF!")),
                _ => None,
            };
            if let Some(value) = literal { return Some(EvalArg::Val(value)); }
        }

        let (sheet_idx, start, end, consumed) = match parse_reference_tokens(
            self.workbook, &tokens, 0, self.current_sheet_idx,
        ) {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let mut end = (row, col);
                let mut total = consumed;
                if tokens.get(consumed) == Some(&Tok::Colon) {
                    match parse_reference_tokens(self.workbook, &tokens, consumed + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                end = (end_row, end_col);
                                total += 1 + end_consumed;
                            }
                        _ => return Some(EvalArg::Val(FVal::Err("#REF!"))),
                    }
                }
                (sheet_idx, (row.min(end.0), col.min(end.1)), (row.max(end.0), col.max(end.1)), total)
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                if tokens.get(consumed) != Some(&Tok::Colon) { return None; }
                match parse_reference_tokens(self.workbook, &tokens, consumed + 1, sheet_idx) {
                    RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: end_consumed }
                        if end_sheet == sheet_idx => (sheet_idx, (0, col.min(end_col)), (1_048_575, col.max(end_col)), consumed + 1 + end_consumed),
                    _ => return Some(EvalArg::Val(FVal::Err("#REF!"))),
                }
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                if tokens.get(consumed) != Some(&Tok::Colon) { return None; }
                match parse_reference_tokens(self.workbook, &tokens, consumed + 1, sheet_idx) {
                    RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: end_consumed }
                        if end_sheet == sheet_idx => (sheet_idx, (row.min(end_row), 0), (row.max(end_row), 16_383), consumed + 1 + end_consumed),
                    _ => return Some(EvalArg::Val(FVal::Err("#REF!"))),
                }
            }
            RefParse::MissingSheet { .. } => return Some(EvalArg::Val(FVal::Err("#REF!"))),
            RefParse::NotRef => return None,
        };
        if consumed != tokens.len() { return None; }
        if start == end {
            let value = self.eval_cell(sheet_idx, start.0, start.1)
                .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, start.0, start.1));
            return Some(EvalArg::Val(value));
        }
        if let Some(formula) = self.current_formula {
            let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
            if self.range_dependents.insert(dependency) {
                index_range_dependency(self.range_index, dependency);
            }
        }
        Some(EvalArg::Range { sheet_idx, start, end })
    }


    fn parse_reference_range_tokens(
        &self,
        tokens: &[Tok],
        pos: usize,
        default_sheet: usize,
    ) -> Option<(usize, (usize, usize), (usize, usize), usize)> {
        let first = self.parse_reference_at(tokens, pos, default_sheet);
        match first {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let mut end = (row, col);
                let mut total = consumed;
                if tokens.get(pos + consumed) == Some(&Tok::Colon) {
                    match self.parse_reference_at(tokens, pos + consumed + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: n }
                            if end_sheet == sheet_idx => {
                                end = (end_row, end_col);
                                total += 1 + n;
                            }
                        _ => return None,
                    }
                }
                Some((sheet_idx, (row.min(end.0), col.min(end.1)),
                    (row.max(end.0), col.max(end.1)), total))
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                if tokens.get(pos + consumed) != Some(&Tok::Colon) { return None; }
                match self.parse_reference_at(tokens, pos + consumed + 1, sheet_idx) {
                    RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: n }
                        if end_sheet == sheet_idx => Some((sheet_idx, (0, col.min(end_col)),
                            (1_048_575, col.max(end_col)), consumed + 1 + n)),
                    _ => None,
                }
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                if tokens.get(pos + consumed) != Some(&Tok::Colon) { return None; }
                match self.parse_reference_at(tokens, pos + consumed + 1, sheet_idx) {
                    RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: n }
                        if end_sheet == sheet_idx => Some((sheet_idx, (row.min(end_row), 0),
                            (row.max(end_row), 16_383), consumed + 1 + n)),
                    _ => None,
                }
            }
            _ => None,
        }
    }

    fn resolve_defined_name_reference_range(
        &self,
        name: &str,
    ) -> Option<(usize, (usize, usize), (usize, usize))> {
        let formula = find_defined_name(self.workbook, self.current_sheet_idx, name)?.formula.clone();
        let expression = formula.trim().trim_start_matches('=');
        let tokens = tokenize(expression).ok()?;
        let (sheet_idx, start, end, consumed) =
            self.parse_reference_range_tokens(&tokens, 0, self.current_sheet_idx)?;
        (consumed == tokens.len()).then_some((sheet_idx, start, end))
    }

    fn parse_3d_reference_range_tokens(
        &self,
        tokens: &[Tok],
        pos: usize,
    ) -> Option<(usize, usize, (usize, usize), (usize, usize), usize)> {
        parse_3d_reference_tokens(self.workbook, tokens, pos)
    }

    fn collect_3d_reference_argument(
        &mut self,
        first_sheet: usize,
        last_sheet: usize,
        start: (usize, usize),
        end: (usize, usize),
    ) -> Result<EvalArg, FormulaError> {
        const MAX_3D_REFERENCE_CELLS: usize = 1_000_000;
        let row_count = end.0.saturating_sub(start.0).saturating_add(1);
        let col_count = end.1.saturating_sub(start.1).saturating_add(1);
        let sheet_count = last_sheet.saturating_sub(first_sheet).saturating_add(1);
        let Some(rows) = row_count.checked_mul(sheet_count) else {
            return Ok(EvalArg::Val(FVal::Err("#NUM!")));
        };
        let Some(total_cells) = rows.checked_mul(col_count) else {
            return Ok(EvalArg::Val(FVal::Err("#NUM!")));
        };
        if total_cells > MAX_3D_REFERENCE_CELLS {
            return Ok(EvalArg::Val(FVal::Err("#NUM!")));
        }

        let mut values = Vec::with_capacity(total_cells);
        for sheet_idx in first_sheet..=last_sheet {
            self.register_dynamic_range_dependency(sheet_idx, start, end);
            for row in start.0..=end.0 {
                for col in start.1..=end.1 {
                    let value = self.eval_cell(sheet_idx, row, col)
                        .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col));
                    values.push(value);
                }
            }
        }
        Ok(EvalArg::Array { values, rows, cols: col_count })
    }

    fn register_dynamic_range_dependency(
        &mut self,
        sheet_idx: usize,
        start: (usize, usize),
        end: (usize, usize),
    ) {
        if let Some(formula) = self.current_formula {
            let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
            if self.range_dependents.insert(dependency) {
                index_range_dependency(self.range_index, dependency);
            }
        }
    }

    fn parse_dynamic_reference_function_after_open(
        &mut self,
        name: &str,
        tokens: &[Tok],
        pos: &mut usize,
    ) -> Result<EvalArg, FormulaError> {
        if name == "INDIRECT" {
            let reference = self.parse_cmp(tokens, pos)?;
            let reference_text = reference.as_text();
            if tokens.get(*pos) == Some(&Tok::Comma) {
                *pos += 1;
                let mode = self.parse_cmp(tokens, pos)?;
                if !mode.as_bool().unwrap_or(false) {
                    return Err(FormulaError::Unsupported {
                        feature: "INDIRECT 的 R1C1 引用模式".to_string(),
                    });
                }
            }
            let parsed_tokens = match tokenize(&reference_text) {
                Ok(parsed) => parsed,
                Err(_) => return Ok(EvalArg::Val(FVal::Err("#REF!"))),
            };
            if let Some((sheet_idx, start, end, consumed)) =
                self.parse_reference_range_tokens(&parsed_tokens, 0, self.current_sheet_idx)
            {
                if consumed != parsed_tokens.len() {
                    return Ok(EvalArg::Val(FVal::Err("#REF!")));
                }
                self.register_dynamic_range_dependency(sheet_idx, start, end);
                return Ok(EvalArg::Range { sheet_idx, start, end });
            }
            // INDIRECT also accepts workbook- and sheet-scoped defined names.
            if let [Tok::Ident(name)] = parsed_tokens.as_slice() {
                if let Some((sheet_idx, start, end)) =
                    self.resolve_defined_name_reference_range(name)
                {
                    self.register_dynamic_range_dependency(sheet_idx, start, end);
                    return Ok(EvalArg::Range { sheet_idx, start, end });
                }
                if let Some(argument) = self.resolve_defined_name_argument(name) {
                    return Ok(argument);
                }
            }
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        }

        let base_reference =
            self.parse_reference_range_tokens(tokens, *pos, self.current_sheet_idx)
                .or_else(|| {
                    if let Some(Tok::Ident(name)) = tokens.get(*pos) {
                        if let Some((sheet_idx, start, end)) =
                            self.resolve_defined_name_reference_range(name)
                        {
                            return Some((sheet_idx, start, end, 1));
                        }
                    }
                    None
                });
        let Some((sheet_idx, base_start, base_end, consumed)) = base_reference else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        *pos += consumed;
        if tokens.get(*pos) != Some(&Tok::Comma) {
            return Err(FormulaError::Parse {
                pos: *pos,
                expected: "OFFSET 的行偏移参数 ','".to_string(),
            });
        }
        *pos += 1;
        let row_value = self.parse_cmp(tokens, pos)?;
        if tokens.get(*pos) != Some(&Tok::Comma) {
            return Err(FormulaError::Parse {
                pos: *pos,
                expected: "OFFSET 的列偏移参数 ','".to_string(),
            });
        }
        *pos += 1;
        let col_value = self.parse_cmp(tokens, pos)?;
        let to_offset = |value: &FVal| -> Option<i64> {
            let number = value.as_num().ok()?;
            if !number.is_finite() || number < i64::MIN as f64 || number > i64::MAX as f64 {
                return None;
            }
            Some(number.trunc() as i64)
        };
        let (Some(row_offset), Some(col_offset)) = (to_offset(&row_value), to_offset(&col_value)) else {
            return Ok(EvalArg::Val(FVal::Err("#VALUE!")));
        };

        let mut height = (base_end.0 - base_start.0 + 1) as i64;
        let mut width = (base_end.1 - base_start.1 + 1) as i64;
        if tokens.get(*pos) == Some(&Tok::Comma) {
            *pos += 1;
            let height_value = self.parse_cmp(tokens, pos)?;
            let Some(value) = to_offset(&height_value) else {
                return Ok(EvalArg::Val(FVal::Err("#VALUE!")));
            };
            height = value;
            if tokens.get(*pos) == Some(&Tok::Comma) {
                *pos += 1;
                let width_value = self.parse_cmp(tokens, pos)?;
                let Some(value) = to_offset(&width_value) else {
                    return Ok(EvalArg::Val(FVal::Err("#VALUE!")));
                };
                width = value;
            }
        }
        if height <= 0 || width <= 0 {
            return Ok(EvalArg::Val(FVal::Err("#VALUE!")));
        }
        let Some(start_row) = (base_start.0 as i64).checked_add(row_offset) else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        let Some(start_col) = (base_start.1 as i64).checked_add(col_offset) else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        let Some(end_row) = start_row.checked_add(height - 1) else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        let Some(end_col) = start_col.checked_add(width - 1) else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        if start_row < 0 || start_col < 0 || end_row >= 1_048_576 || end_col >= 16_384 {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        }
        let start = (start_row as usize, start_col as usize);
        let end = (end_row as usize, end_col as usize);
        self.register_dynamic_range_dependency(sheet_idx, start, end);
        Ok(EvalArg::Range { sheet_idx, start, end })
    }

    fn eval_reference_arg_scalar(&mut self, argument: EvalArg) -> Result<FVal, FormulaError> {
        match argument {
            EvalArg::Val(value) => Ok(value),
            EvalArg::Range { sheet_idx, start, .. } => self.eval_cell(sheet_idx, start.0, start.1)
                .or_else(|_| Ok(self.raw_cell_to_fval(sheet_idx, start.0, start.1))),
            EvalArg::Array { values, .. } => Ok(values.into_iter().next().unwrap_or(FVal::Empty)),
        }
    }

    fn parse_fn_arg(&mut self, t: &[Tok], p: &mut usize) -> Result<EvalArg, FormulaError> {
        if is_function_call(t, *p) {
            if let Some(Tok::Ident(name)) = t.get(*p) {
                let upper = name.to_ascii_uppercase();
                if matches!(upper.as_str(), "OFFSET" | "INDIRECT") {
                    *p += 2;
                    let argument = self.parse_dynamic_reference_function_after_open(&upper, t, p)?;
                    if t.get(*p) != Some(&Tok::RParen) {
                        return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() });
                    }
                    *p += 1;
                    return Ok(argument);
                }
            }
        }
        if t.get(*p) == Some(&Tok::LBrace) {
            return self.parse_array_constant(t, p);
        }
        if let Some((first_sheet, last_sheet, start, end, consumed)) =
            self.parse_3d_reference_range_tokens(t, *p)
        {
            *p += consumed;
            return self.collect_3d_reference_argument(first_sheet, last_sheet, start, end);
        }
        if !is_function_call(t, *p) {
            if let Some(Tok::Ident(name)) = t.get(*p) {
                if !name.eq_ignore_ascii_case("TRUE") && !name.eq_ignore_ascii_case("FALSE") {
                    if let Some(argument) = self.resolve_defined_name_argument(name) {
                        *p += 1;
                        return Ok(argument);
                    }
                }
            }
        }
        let first_pos = *p;
        match self.parse_reference_at(t, first_pos, self.current_sheet_idx) {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let colon_pos = first_pos + consumed;
                if t.get(colon_pos) == Some(&Tok::Colon) {
                    match self.parse_reference_at(t, colon_pos + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                *p = colon_pos + 1 + end_consumed;
                                let start = (row.min(end_row), col.min(end_col));
                                let end = (row.max(end_row), col.max(end_col));
                                if let Some(formula) = self.current_formula {
                                    let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
                                    if self.range_dependents.insert(dependency) { index_range_dependency(self.range_index, dependency); }
                                }
                                return Ok(EvalArg::Range { sheet_idx, start, end });
                            }
                        RefParse::MissingSheet { consumed } => {
                            *p = colon_pos + 1 + consumed;
                            return Ok(EvalArg::Val(FVal::Err("#REF!")));
                        }
                        _ => {}
                    }
                }
                if matches!(t.get(colon_pos), None | Some(Tok::Comma | Tok::RParen)) {
                    *p = first_pos + consumed;
                    return Ok(EvalArg::Val(self.eval_cell(sheet_idx, row, col)
                        .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col))));
                }
                return Ok(EvalArg::Val(self.parse_cmp(t, p)?));
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                let colon_pos = first_pos + consumed;
                if t.get(colon_pos) == Some(&Tok::Colon) {
                    match self.parse_reference_at(t, colon_pos + 1, sheet_idx) {
                        RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                *p = colon_pos + 1 + end_consumed;
                                let start = (0, col.min(end_col));
                                let end = (1_048_575, col.max(end_col));
                                if let Some(formula) = self.current_formula {
                                    let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
                                    if self.range_dependents.insert(dependency) { index_range_dependency(self.range_index, dependency); }
                                }
                                return Ok(EvalArg::Range { sheet_idx, start, end });
                            }
                        RefParse::MissingSheet { consumed } => {
                            *p = colon_pos + 1 + consumed;
                            return Ok(EvalArg::Val(FVal::Err("#REF!")));
                        }
                        _ => return Ok(EvalArg::Val(FVal::Err("#REF!"))),
                    }
                }
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                let colon_pos = first_pos + consumed;
                if t.get(colon_pos) == Some(&Tok::Colon) {
                    match self.parse_reference_at(t, colon_pos + 1, sheet_idx) {
                        RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                *p = colon_pos + 1 + end_consumed;
                                let start = (row.min(end_row), 0);
                                let end = (row.max(end_row), 16_383);
                                if let Some(formula) = self.current_formula {
                                    let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
                                    if self.range_dependents.insert(dependency) { index_range_dependency(self.range_index, dependency); }
                                }
                                return Ok(EvalArg::Range { sheet_idx, start, end });
                            }
                        RefParse::MissingSheet { consumed } => {
                            *p = colon_pos + 1 + consumed;
                            return Ok(EvalArg::Val(FVal::Err("#REF!")));
                        }
                        _ => return Ok(EvalArg::Val(FVal::Err("#REF!"))),
                    }
                }
            }
            RefParse::MissingSheet { consumed } => {
                *p = first_pos + consumed;
                if t.get(*p) == Some(&Tok::Colon) {
                    *p += 1;
                    match self.parse_reference_at(t, *p, self.current_sheet_idx) {
                        RefParse::Valid { consumed, .. }
                        | RefParse::FullColumn { consumed, .. }
                        | RefParse::FullRow { consumed, .. }
                        | RefParse::MissingSheet { consumed } => *p += consumed,
                        RefParse::NotRef => {}
                    }
                }
                return Ok(EvalArg::Val(FVal::Err("#REF!")));
            }
            RefParse::NotRef => {}
        }
        Ok(EvalArg::Val(self.parse_cmp(t, p)?))
    }

    fn collect_numbers(&mut self, args: &[EvalArg]) -> Result<Vec<f64>, &'static str> {
        let mut nums = Vec::new();
        for arg in args {
            match arg {
                EvalArg::Val(v) => match v {
                    FVal::Num(n) => nums.push(*n),
                    FVal::Bool(b) => nums.push(if *b { 1.0 } else { 0.0 }),
                    FVal::Text(text) => { if let Some(n) = parse_excel_number(text) { nums.push(n); } }
                    FVal::Empty => {}
                    FVal::Err(e) => return Err(e),
                },
                EvalArg::Array { values, .. } => {
                    for value in values {
                        match value {
                            FVal::Num(number) => nums.push(*number),
                            FVal::Bool(boolean) => nums.push(if *boolean { 1.0 } else { 0.0 }),
                            FVal::Text(text) => if let Some(number) = parse_excel_number(text) { nums.push(number); },
                            FVal::Empty => {}
                            FVal::Err(error) => return Err(error),
                        }
                    }
                }
                EvalArg::Range { sheet_idx, start: (r0, c0), end: (r1, c1) } => {
                    // 聚合函数只需实际存储的单元格；不再扫描 A1:A1048576 的百万个空位。
                    let Some(sheet) = self.workbook.sheets.get(*sheet_idx) else { return Err("#REF!"); };
                    let coords = SparseRangeIter::new(&sheet.rows, &sheet.formulas, (*r0, *c0), (*r1, *c1));
                    for (row, col) in coords {
                        match self.eval_cell(*sheet_idx, row, col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(*sheet_idx, row, col)) {
                            FVal::Num(n) => nums.push(n),
                            FVal::Err(e) => return Err(e),
                            _ => {}
                        }
                    }
                }
            }
        }
        Ok(nums)
    }

    fn collect_all_values(&mut self, args: &[EvalArg]) -> Vec<FVal> {
        // Borrow the argument slice directly. Cloning args.to_vec() duplicated
        // every array payload before the owned collector moved it into results.
        let mut vals = Vec::new();
        for arg in args {
            match arg {
                EvalArg::Val(value) => vals.push(value.clone()),
                EvalArg::Array { values, .. } => vals.extend(values.iter().cloned()),
                EvalArg::Range { sheet_idx, start, end } => {
                    let Some(sheet) = self.workbook.sheets.get(*sheet_idx) else {
                        vals.push(FVal::Err("#REF!"));
                        continue;
                    };
                    let coords = SparseRangeIter::new(&sheet.rows, &sheet.formulas, *start, *end);
                    for (row, col) in coords {
                        let value = self.eval_cell(*sheet_idx, row, col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(*sheet_idx, row, col));
                        if !matches!(value, FVal::Empty) {
                            vals.push(value);
                        }
                    }
                }
            }
        }
        vals
    }

    /// 消费拥有所有权的参数，直接移动标量 FVal，避免聚合/文本函数重复克隆字符串。
    fn collect_all_values_owned(&mut self, args: Vec<EvalArg>) -> Vec<FVal> {
        let mut vals = Vec::new();
        for arg in args {
            match arg {
                EvalArg::Val(value) => vals.push(value),
                EvalArg::Array { values, .. } => vals.extend(values),
                EvalArg::Range { sheet_idx, start, end } => {
                    let Some(sheet) = self.workbook.sheets.get(sheet_idx) else {
                        vals.push(FVal::Err("#REF!"));
                        continue;
                    };
                    let coords = SparseRangeIter::new(&sheet.rows, &sheet.formulas, start, end);
                    for (row, col) in coords {
                        let value = self.eval_cell(sheet_idx, row, col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col));
                        if !matches!(value, FVal::Empty) { vals.push(value); }
                    }
                }
            }
        }
        vals
    }

    /// COUNTBLANK 必须将请求区域中超出 used-range 的单元格也视为空白。
    /// 仅遍历工作簿实际存储的单元格，避免对整列/大区域进行无意义的全量扫描。
    fn count_blank(&mut self, args: &[EvalArg]) -> Result<usize, FormulaError> {
        let count_overflow = || FormulaError::Unsupported {
            feature: "COUNTBLANK 范围计数溢出".to_string(),
        };
        let mut blank_count = 0usize;
        for arg in args {
            match arg {
                EvalArg::Val(value) => {
                    if matches!(value, FVal::Empty)
                        || matches!(value, FVal::Text(text) if text.is_empty())
                    {
                        blank_count = blank_count.checked_add(1).ok_or_else(count_overflow)?;
                    }
                }
                EvalArg::Array { values, .. } => {
                    for value in values {
                        if matches!(value, FVal::Empty) || matches!(value, FVal::Text(text) if text.is_empty()) {
                            blank_count = blank_count.checked_add(1).ok_or_else(count_overflow)?;
                        }
                    }
                }
                EvalArg::Range { sheet_idx, start: (r0, c0), end: (r1, c1) } => {
                    let total_rows = r1.saturating_sub(*r0).saturating_add(1);
                    let total_cols = c1.saturating_sub(*c0).saturating_add(1);
                    let total_cells = total_rows.checked_mul(total_cols).ok_or_else(count_overflow)?;
                    let (rows_len, row_lengths) = {
                        let sheet = self.workbook.sheets.get(*sheet_idx).ok_or_else(|| FormulaError::Unsupported {
                            feature: "COUNTBLANK 引用的工作表不存在".to_string(),
                        })?;
                        (sheet.rows.len(), sheet.rows.iter().map(Vec::len).collect::<Vec<_>>())
                    };
                    let mut non_blank = 0usize;
                    if rows_len > 0 && *r0 < rows_len {
                        let last_row = (*r1).min(rows_len - 1);
                        for row in *r0..=last_row {
                            let row_len = row_lengths[row];
                            if row_len == 0 || *c0 >= row_len { continue; }
                            let last_col = (*c1).min(row_len - 1);
                            for col in *c0..=last_col {
                                let value = self.eval_cell(*sheet_idx, row, col)
                                    .unwrap_or_else(|_| self.raw_cell_to_fval(*sheet_idx, row, col));
                                if !matches!(value, FVal::Empty)
                                    && !matches!(value, FVal::Text(ref text) if text.is_empty())
                                {
                                    non_blank = non_blank.checked_add(1).ok_or_else(count_overflow)?;
                                }
                            }
                        }
                    }
                    let range_blanks = total_cells.saturating_sub(non_blank);
                    blank_count = blank_count.checked_add(range_blanks).ok_or_else(count_overflow)?;
                }
            }
        }
        Ok(blank_count)
    }

    fn values_for_range(&mut self, arg: &EvalArg) -> Result<Vec<FVal>, &'static str> {
        match arg {
            EvalArg::Range { sheet_idx, start: (r0, c0), end: (r1, c1) } => {
                let total = (r1.saturating_sub(*r0).saturating_add(1))
                    .checked_mul(c1.saturating_sub(*c0).saturating_add(1))
                    .ok_or("#NUM!")?;
                if total > 1_000_000 { return Err("#NUM!"); }
                let mut values = Vec::with_capacity(total);
                for row in *r0..=*r1 {
                    for col in *c0..=*c1 {
                        values.push(self.eval_cell(*sheet_idx, row, col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(*sheet_idx, row, col)));
                    }
                }
                Ok(values)
            }
            EvalArg::Array { values, .. } => Ok(values.clone()),
            EvalArg::Val(_) => Err("#VALUE!"),
        }
    }

    fn eval_criteria_function(&mut self, name: &str, args: &[EvalArg]) -> FVal {
        match name {
            "SUMIF" | "COUNTIF" | "AVERAGEIF" => {
                if !(2..=3).contains(&args.len()) { return FVal::Err("#VALUE!"); }
                let criteria_values = match self.values_for_range(&args[0]) {
                    Ok(values) => values,
                    Err(error) => return FVal::Err(error),
                };
                let criteria_shape = match Self::range_shape(&args[0]) {
                    Ok(shape) => shape,
                    Err(error) => return FVal::Err(error),
                };
                let criteria = match &args[1] {
                    EvalArg::Val(value) => value,
                    EvalArg::Range { .. } | EvalArg::Array { .. } => return FVal::Err("#VALUE!"),
                };
                let sum_values = if args.len() == 3 {
                    if Self::range_shape(&args[2]).ok() != Some(criteria_shape) {
                        return FVal::Err("#VALUE!");
                    }
                    match self.values_for_range(&args[2]) {
                        Ok(values) if values.len() == criteria_values.len() => Some(values),
                        Ok(_) => return FVal::Err("#VALUE!"),
                        Err(error) => return FVal::Err(error),
                    }
                } else {
                    None
                };
                let mut sum = 0.0;
                let mut count = 0usize;
                for (index, test) in criteria_values.iter().enumerate() {
                    if !criteria_matches(test, criteria) { continue; }
                    if name == "COUNTIF" { count += 1; continue; }
                    let value = sum_values.as_ref().map_or(test, |values| &values[index]);
                    match value {
                        FVal::Num(number) => { sum += number; count += 1; }
                        FVal::Err(error) => return FVal::Err(error),
                        _ => {}
                    }
                }
                match name {
                    "COUNTIF" => FVal::Num(count as f64),
                    "AVERAGEIF" if count == 0 => FVal::Err("#DIV/0!"),
                    "AVERAGEIF" => number_result(sum / count as f64),
                    _ => number_result(sum),
                }
            }
            "SUMIFS" | "COUNTIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => {
                let needs_sum_range = name != "COUNTIFS";
                let first_pair = if needs_sum_range { 1 } else { 0 };
                if args.len() < first_pair + 2 || (args.len() - first_pair) % 2 != 0 {
                    return FVal::Err("#VALUE!");
                }
                let sum_values = if needs_sum_range {
                    match self.values_for_range(&args[0]) {
                        Ok(values) => Some(values),
                        Err(error) => return FVal::Err(error),
                    }
                } else { None };
                let mut criteria_ranges = Vec::new();
                let mut criteria = Vec::new();
                let mut expected_len = sum_values.as_ref().map(Vec::len);
                let mut expected_shape = if needs_sum_range {
                    match Self::range_shape(&args[0]) {
                        Ok(shape) => Some(shape),
                        Err(error) => return FVal::Err(error),
                    }
                } else { None };
                for pair in (first_pair..args.len()).step_by(2) {
                    let shape = match Self::range_shape(&args[pair]) {
                        Ok(shape) => shape,
                        Err(error) => return FVal::Err(error),
                    };
                    if expected_shape.is_some_and(|expected| expected != shape) {
                        return FVal::Err("#VALUE!");
                    }
                    expected_shape = Some(shape);
                    let range = match self.values_for_range(&args[pair]) {
                        Ok(values) => values,
                        Err(error) => return FVal::Err(error),
                    };
                    if expected_len.is_some_and(|len| len != range.len()) {
                        return FVal::Err("#VALUE!");
                    }
                    expected_len = Some(range.len());
                    let criterion = match &args[pair + 1] {
                        EvalArg::Val(value) => value.clone(),
                        EvalArg::Range { .. } | EvalArg::Array { .. } => return FVal::Err("#VALUE!"),
                    };
                    criteria_ranges.push(range);
                    criteria.push(criterion);
                }
                let len = expected_len.unwrap_or(0);
                let mut sum = 0.0;
                let mut count = 0usize;
                let mut extrema: Option<f64> = None;
                for index in 0..len {
                    if !criteria_ranges.iter().zip(criteria.iter())
                        .all(|(range, criterion)| criteria_matches(&range[index], criterion)) {
                        continue;
                    }
                    if name == "COUNTIFS" { count += 1; continue; }
                    let value = &sum_values.as_ref().expect("sum range required")[index];
                    match value {
                        FVal::Num(number) => {
                            sum += number;
                            count += 1;
                            extrema = Some(match extrema {
                                Some(current) if name == "MAXIFS" => current.max(*number),
                                Some(current) if name == "MINIFS" => current.min(*number),
                                Some(current) => current,
                                None => *number,
                            });
                        }
                        FVal::Err(error) => return FVal::Err(error),
                        _ => {}
                    }
                }
                match name {
                    "COUNTIFS" => FVal::Num(count as f64),
                    "AVERAGEIFS" if count == 0 => FVal::Err("#DIV/0!"),
                    "AVERAGEIFS" => number_result(sum / count as f64),
                    "MAXIFS" | "MINIFS" => FVal::Num(extrema.unwrap_or(0.0)),
                    _ => number_result(sum),
                }
            }
            _ => FVal::Err("#VALUE!"),
        }
    }

    fn range_bounds(arg: &EvalArg) -> Result<(usize, usize, usize, usize, usize), &'static str> {
        match arg {
            EvalArg::Range { sheet_idx, start: (r0, c0), end: (r1, c1) } => {
                Ok((*sheet_idx, *r0, *c0, *r1, *c1))
            }
            EvalArg::Val(_) | EvalArg::Array { .. } => Err("#VALUE!"),
        }
    }

    fn range_shape(arg: &EvalArg) -> Result<(usize, usize), &'static str> {
        match arg {
            EvalArg::Range { start: (r0, c0), end: (r1, c1), .. } => {
                Ok((r1.saturating_sub(*r0) + 1, c1.saturating_sub(*c0) + 1))
            }
            EvalArg::Array { rows, cols, .. } => Ok((*rows, *cols)),
            EvalArg::Val(_) => Err("#VALUE!"),
        }
    }

    fn eval_lookup_function(&mut self, name: &str, args: &[EvalArg]) -> FVal {
        match name {
            "INDEX" => {
                if !(2..=3).contains(&args.len()) { return FVal::Err("#VALUE!"); }
                let (sheet_idx, r0, c0, r1, c1) = match Self::range_bounds(&args[0]) {
                    Ok(bounds) => bounds,
                    Err(error) => return FVal::Err(error),
                };
                let Some(row_arg) = scalar_arg(args, 1) else { return FVal::Err("#VALUE!"); };
                let Ok(row_num) = row_arg.as_num() else { return FVal::Err("#VALUE!"); };
                let col_num = match args.get(2) {
                    Some(EvalArg::Val(value)) => match value.as_num() {
                        Ok(number) => number,
                        Err(error) => return FVal::Err(error),
                    },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return FVal::Err("#VALUE!"),
                    None => 1.0,
                };
                if row_num < 1.0 || col_num < 1.0 { return FVal::Err("#VALUE!"); }
                let row = r0.saturating_add(row_num as usize - 1);
                let col = c0.saturating_add(col_num as usize - 1);
                if row > r1 || col > c1 { return FVal::Err("#REF!"); }
                self.eval_cell(sheet_idx, row, col).unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col))
            }
            "MATCH" => {
                if !(2..=3).contains(&args.len()) { return FVal::Err("#VALUE!"); }
                let lookup = match scalar_arg(args, 0) {
                    Some(value) => value,
                    None => return FVal::Err("#VALUE!"),
                };
                let (sheet_idx, r0, c0, r1, c1) = match Self::range_bounds(&args[1]) {
                    Ok(bounds) => bounds,
                    Err(error) => return FVal::Err(error),
                };
                if r0 != r1 && c0 != c1 { return FVal::Err("#N/A"); }
                let match_type = match args.get(2) {
                    Some(EvalArg::Val(value)) => match value.as_num() { Ok(n) => n as i32, Err(error) => return FVal::Err(error) },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return FVal::Err("#VALUE!"),
                    None => 1,
                };
                if ![-1, 0, 1].contains(&match_type) { return FVal::Err("#VALUE!"); }
                let length = if r0 == r1 { c1 - c0 + 1 } else { r1 - r0 + 1 };
                let mut best: Option<(usize, FVal)> = None;
                for offset in 0..length {
                    let row = if r0 == r1 { r0 } else { r0 + offset };
                    let col = if r0 == r1 { c0 + offset } else { c0 };
                    let value = self.eval_cell(sheet_idx, row, col).unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col));
                    if match_type == 0 {
                        if criteria_matches(&value, lookup) { return FVal::Num((offset + 1) as f64); }
                        continue;
                    }
                    let ordering = compare_fvals(&value, lookup);
                    let eligible = match (match_type, ordering) {
                        (1, Some(std::cmp::Ordering::Less | std::cmp::Ordering::Equal)) => true,
                        (-1, Some(std::cmp::Ordering::Greater | std::cmp::Ordering::Equal)) => true,
                        _ => false,
                    };
                    if eligible {
                        let replace = best.as_ref().is_none_or(|(_, current)| {
                            match (match_type, compare_fvals(&value, current)) {
                                (1, Some(std::cmp::Ordering::Greater)) => true,
                                (-1, Some(std::cmp::Ordering::Less)) => true,
                                _ => false,
                            }
                        });
                        if replace { best = Some((offset + 1, value)); }
                    }
                }
                best.map(|(position, _)| FVal::Num(position as f64)).unwrap_or(FVal::Err("#N/A"))
            }
            "VLOOKUP" | "HLOOKUP" => {
                if !(3..=4).contains(&args.len()) { return FVal::Err("#VALUE!"); }
                let lookup = match scalar_arg(args, 0) {
                    Some(value) => value,
                    None => return FVal::Err("#VALUE!"),
                };
                let (sheet_idx, r0, c0, r1, c1) = match Self::range_bounds(&args[1]) {
                    Ok(bounds) => bounds,
                    Err(error) => return FVal::Err(error),
                };
                let index = match scalar_arg(args, 2).and_then(|value| value.as_num().ok()) {
                    Some(value) if value >= 1.0 => value as usize,
                    _ => return FVal::Err("#VALUE!"),
                };
                let approximate = match args.get(3) {
                    Some(EvalArg::Val(value)) => value.as_bool().unwrap_or(false),
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return FVal::Err("#VALUE!"),
                    None => true,
                };
                let vertical = name == "VLOOKUP";
                let max_index = if vertical { c1 - c0 + 1 } else { r1 - r0 + 1 };
                if index > max_index { return FVal::Err("#REF!"); }
                let length = if vertical { r1 - r0 + 1 } else { c1 - c0 + 1 };
                let mut best: Option<(usize, FVal)> = None;
                for offset in 0..length {
                    let row = if vertical { r0 + offset } else { r0 };
                    let col = if vertical { c0 } else { c0 + offset };
                    let candidate = self.eval_cell(sheet_idx, row, col)
                        .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col));
                    if criteria_matches(&candidate, lookup) {
                        let result_row = if vertical { r0 + offset } else { r0 + index - 1 };
                        let result_col = if vertical { c0 + index - 1 } else { c0 + offset };
                        return self.eval_cell(sheet_idx, result_row, result_col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, result_row, result_col));
                    }
                    if approximate {
                        let eligible = matches!(compare_fvals(&candidate, lookup),
                            Some(std::cmp::Ordering::Less | std::cmp::Ordering::Equal));
                        if eligible {
                            let replace = best.as_ref().is_none_or(|(_, current)| {
                                matches!(compare_fvals(&candidate, current), Some(std::cmp::Ordering::Greater))
                            });
                            if replace { best = Some((offset, candidate)); }
                        }
                    }
                }
                if let Some((offset, _)) = best {
                    let result_row = if vertical { r0 + offset } else { r0 + index - 1 };
                    let result_col = if vertical { c0 + index - 1 } else { c0 + offset };
                    self.eval_cell(sheet_idx, result_row, result_col)
                        .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, result_row, result_col))
                } else { FVal::Err("#N/A") }
            }
            _ => FVal::Err("#VALUE!"),
        }
    }

    fn eval_sumproduct(&mut self, args: Vec<EvalArg>) -> FVal {
        if args.is_empty() { return FVal::Err("#VALUE!"); }
        let mut arrays: Vec<Vec<FVal>> = Vec::new();
        let mut scalar_flags = Vec::new();
        let mut range_length: Option<usize> = None;
        let mut range_shape: Option<(usize, usize)> = None;
        for arg in args {
            match arg {
                EvalArg::Array { values, rows, cols } => {
                    let shape = (rows, cols);
                    if range_shape.is_some_and(|expected| expected != shape) {
                        return FVal::Err("#VALUE!");
                    }
                    if range_length.is_some_and(|length| length != values.len()) {
                        return FVal::Err("#VALUE!");
                    }
                    range_shape = Some(shape);
                    range_length = Some(values.len());
                    // The argument vector is owned here: move array elements instead of cloning them.
                    arrays.push(values);
                    scalar_flags.push(false);
                }
                EvalArg::Range { sheet_idx, start, end } => {
                    let range = EvalArg::Range { sheet_idx, start, end };
                    let shape = match Self::range_shape(&range) {
                        Ok(shape) => shape,
                        Err(error) => return FVal::Err(error),
                    };
                    if range_shape.is_some_and(|expected| expected != shape) {
                        return FVal::Err("#VALUE!");
                    }
                    let values = match self.values_for_range(&range) {
                        Ok(values) => values,
                        Err(error) => return FVal::Err(error),
                    };
                    if range_length.is_some_and(|length| length != values.len()) {
                        return FVal::Err("#VALUE!");
                    }
                    range_shape = Some(shape);
                    range_length = Some(values.len());
                    arrays.push(values);
                    scalar_flags.push(false);
                }
                EvalArg::Val(value) => {
                    // Scalar arguments are moved into their one-element buffer.
                    arrays.push(vec![value]);
                    scalar_flags.push(true);
                }
            }
        }
        let length = range_length.unwrap_or(1);
        let mut total = 0.0;
        for index in 0..length {
            let mut product = 1.0;
            for (values, scalar) in arrays.iter().zip(scalar_flags.iter()) {
                let value = &values[if *scalar { 0 } else { index }];
                match value {
                    FVal::Num(number) => product *= number,
                    FVal::Bool(boolean) => product *= if *boolean { 1.0 } else { 0.0 },
                    FVal::Err(error) => return FVal::Err(error),
                    _ => product = 0.0,
                }
            }
            total += product;
        }
        number_result(total)
    }

    fn eval_function(&mut self, name: &str, args: Vec<EvalArg>) -> Result<FVal, FormulaError> {
        match name {
            "ADDRESS" => {
                if !(2..=5).contains(&args.len()) {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let (Some(row_arg), Some(col_arg)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let (Ok(row_value), Ok(col_value)) = (row_arg.as_num(), col_arg.as_num()) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let row = row_value.trunc();
                let col = col_value.trunc();
                if !(1.0..=1_048_576.0).contains(&row) || !(1.0..=16_384.0).contains(&col) {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let abs_num = match args.get(2) {
                    Some(EvalArg::Val(value)) => value.as_num().unwrap_or(1.0).trunc() as i32,
                    None => 1,
                    _ => return Ok(FVal::Err("#VALUE!")),
                };
                if !(1..=4).contains(&abs_num) {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let a1 = match args.get(3) {
                    Some(EvalArg::Val(value)) => value.as_bool().unwrap_or(false),
                    None => true,
                    _ => return Ok(FVal::Err("#VALUE!")),
                };
                let sheet_text = match args.get(4) {
                    Some(EvalArg::Val(value)) => value.as_text(),
                    None => String::new(),
                    _ => return Ok(FVal::Err("#VALUE!")),
                };
                let address = if a1 {
                    let column_name = excel_column_name(col as usize);
                    let column_part = if matches!(abs_num, 1 | 3) {
                        format!("${column_name}")
                    } else {
                        column_name
                    };
                    let row_part = if matches!(abs_num, 1 | 2) {
                        format!("${row:.0}")
                    } else {
                        format!("{row:.0}")
                    };
                    format!("{column_part}{row_part}")
                } else {
                    let (base_row, base_col) = self.current_formula
                        .map(|(_, r, c)| (r as f64 + 1.0, c as f64 + 1.0))
                        .unwrap_or((1.0, 1.0));
                    let row_part = if matches!(abs_num, 1 | 2) {
                        format!("R{row:.0}")
                    } else {
                        format!("R[{:.0}]", row - base_row)
                    };
                    let col_part = if matches!(abs_num, 1 | 3) {
                        format!("C{col:.0}")
                    } else {
                        format!("C[{:.0}]", col - base_col)
                    };
                    format!("{row_part}{col_part}")
                };
                if sheet_text.is_empty() {
                    Ok(FVal::Text(address))
                } else {
                    let quoted = sheet_text.chars().next().is_some_and(|ch| ch.is_ascii_alphabetic() || ch == '_')
                        && sheet_text.chars().all(|ch| ch.is_ascii_alphanumeric() || matches!(ch, '_' | '.'));
                    let sheet = if quoted {
                        sheet_text
                    } else {
                        format!("'{}'", sheet_text.replace('\'', "''"))
                    };
                    Ok(FVal::Text(format!("{sheet}!{address}")))
                }
            }
            "DATEDIF" => {
                if args.len()!=3 {return Ok(FVal::Err("#VALUE!"));}
                let (Some(start),Some(end),Some(unit))=(scalar_arg(&args,0),scalar_arg(&args,1),scalar_arg(&args,2)) else{return Ok(FVal::Err("#VALUE!"));};
                let (Ok(start),Ok(end))=(start.as_num(),end.as_num()) else{return Ok(FVal::Err("#VALUE!"));};
                if end<start {return Ok(FVal::Err("#NUM!"));}
                let (Some((sy,sm,sd)),Some((ey,em,ed)))=(excel_date_parts(start),excel_date_parts(end)) else{return Ok(FVal::Err("#NUM!"));};
                let result=match unit.as_text().to_ascii_uppercase().as_str() {
                    "D"=>end.floor()-start.floor(),
                    "Y"=>{let mut n=ey-sy;if (em,ed)<(sm,sd){n-=1;}n as f64},
                    "M"=>{let mut n=(ey-sy)*12+em as i32-sm as i32;if ed<sd{n-=1;}n as f64},
                    "YM"=>{let mut n=(em as i32-sm as i32).rem_euclid(12);if ed<sd{n=(n-1).rem_euclid(12);}n as f64},
                    "MD"=>{if ed>=sd {(ed-sd) as f64} else {(days_in_month(ey,if em==1 {12}else{em-1}) as i32-sd as i32+ed as i32) as f64}},
                    "YD"=>{let anchor=excel_serial_from_date(ey,sm as i32,sd as i32).unwrap_or(start);let anchor=if anchor>end {excel_serial_from_date(ey-1,sm as i32,sd as i32).unwrap_or(start)}else{anchor};end.floor()-anchor.floor()},
                    _=>return Ok(FVal::Err("#VALUE!"))
                };
                Ok(FVal::Num(result))
            }
            "DAYS360" | "YEARFRAC" => {
                if args.len()<2 || args.len()>3 {return Ok(FVal::Err("#VALUE!"));}
                let (Some(start),Some(end))=(scalar_arg(&args,0),scalar_arg(&args,1)) else{return Ok(FVal::Err("#VALUE!"));};
                let (Ok(start),Ok(end))=(start.as_num(),end.as_num()) else{return Ok(FVal::Err("#VALUE!"));};
                let (Some((sy,sm,mut sd)),Some((ey,em,mut ed)))=(excel_date_parts(start),excel_date_parts(end)) else{return Ok(FVal::Err("#NUM!"));};
                let basis=match args.get(2){Some(EvalArg::Val(v))=>v.as_num().unwrap_or(0.0) as i32,None=>0,Some(_)=>return Ok(FVal::Err("#VALUE!"))};
                if name=="DAYS360" {
                    let european=basis!=0;
                    if european {if sd==31{sd=30;}if ed==31{ed=30;}}
                    else {if sd==31{sd=30;}if ed==31 && sd>=30{ed=30;}}
                    Ok(FVal::Num(((ey-sy) as i64*360+(em as i64-sm as i64)*30+ed as i64-sd as i64) as f64))
                } else {
                    if !(0..=4).contains(&basis){return Ok(FVal::Err("#NUM!"));}
                    let days=end.floor()-start.floor();
                    let fraction=match basis {
                        0|4=>{
                            if basis==4 {if sd==31{sd=30;}if ed==31{ed=30;}}
                            else {if sd==31{sd=30;}if ed==31 && sd>=30{ed=30;}}
                            ((ey-sy) as f64*360.0+(em as f64-sm as f64)*30.0+ed as f64-sd as f64)/360.0
                        }
                        2=>days/360.0,
                        3=>days/365.0,
                        _=>{
                            if sy==ey {days/(if sy%400==0 || (sy%4==0 && sy%100!=0){366.0}else{365.0})}
                            else {
                                let mut total=0.0;
                                let first_end=excel_serial_from_date(sy+1,1,1).unwrap_or(end);
                                let first_start=excel_serial_from_date(sy,1,1).unwrap_or(start);
                                total+=(first_end.max(start).min(end)-start.max(first_start)).max(0.0)/(if sy%400==0 || (sy%4==0 && sy%100!=0){366.0}else{365.0});
                                total += (ey - sy - 1).max(0) as f64;
                                let last_start=excel_serial_from_date(ey,1,1).unwrap_or(end);
                                total+=(end-last_start.max(start)).max(0.0)/(if ey%400==0 || (ey%4==0 && ey%100!=0){366.0}else{365.0});
                                total
                            }
                        }
                    };
                    Ok(FVal::Num(fraction))
                }
            }
            "DATE" => {
                if args.len() != 3 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(year), Some(month), Some(day)) = (scalar_arg(&args, 0), scalar_arg(&args, 1), scalar_arg(&args, 2)) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let (Ok(mut year), Ok(month), Ok(day)) = (year.as_num(), month.as_num(), day.as_num()) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                year = year.trunc();
                if (0.0..1900.0).contains(&year) { year += 1900.0; }
                Ok(excel_serial_from_date(year as i32, month.trunc() as i32, day.trunc() as i32)
                    .map(FVal::Num).unwrap_or(FVal::Err("#NUM!")))
            }
            "YEAR" | "MONTH" | "DAY" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match value.as_num().ok().and_then(excel_date_parts) {
                    Some((year, month, day)) => FVal::Num(match name {
                        "YEAR" => year as f64,
                        "MONTH" => month as f64,
                        _ => day as f64,
                    }),
                    None => FVal::Err("#NUM!"),
                })
            }
            "TIME" => {
                if args.len() != 3 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(hour), Some(minute), Some(second)) = (scalar_arg(&args, 0), scalar_arg(&args, 1), scalar_arg(&args, 2)) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let (Ok(hour), Ok(minute), Ok(second)) = (hour.as_num(), minute.as_num(), second.as_num()) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                if hour < 0.0 || minute < 0.0 || second < 0.0 { return Ok(FVal::Err("#NUM!")); }
                let seconds = (hour.trunc() * 3600.0 + minute.trunc() * 60.0 + second.trunc()).rem_euclid(86_400.0);
                Ok(FVal::Num(seconds / 86_400.0))
            }
            "HOUR" | "MINUTE" | "SECOND" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match value.as_num() {
                    Ok(number) if number >= 0.0 && number.is_finite() => {
                        let seconds = (number.fract() * 86_400.0).round() as i64;
                        FVal::Num(match name {
                            "HOUR" => (seconds / 3600) % 24,
                            "MINUTE" => (seconds / 60) % 60,
                            _ => seconds % 60,
                        } as f64)
                    }
                    Ok(_) => FVal::Err("#NUM!"),
                    Err(error) => FVal::Err(error),
                })
            }
            "DAYS" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(end), Some(start)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match (end.as_num(), start.as_num()) {
                    (Ok(end), Ok(start)) => FVal::Num((end - start).trunc()),
                    (Err(error), _) | (_, Err(error)) => FVal::Err(error),
                })
            }
            "WEEKDAY" | "WEEKNUM" => {
                if args.is_empty() || args.len() > 2 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let Ok(serial) = value.as_num() else { return Ok(FVal::Err("#VALUE!")); };
                let Some((year, _, _)) = excel_date_parts(serial) else { return Ok(FVal::Err("#NUM!")); };
                let return_type = match args.get(1) {
                    Some(EvalArg::Val(value)) => match value.as_num() { Ok(n) => n as i32, Err(error) => return Ok(FVal::Err(error)) },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return Ok(FVal::Err("#VALUE!")),
                    None => if name == "WEEKDAY" { 1 } else { 1 },
                };
                let day_serial = serial.floor() as i64;
                let sunday_zero = excel_weekday_sunday_zero(day_serial) as i32;
                if name == "WEEKDAY" {
                    let result = match return_type {
                        1 => sunday_zero + 1,
                        2 => (sunday_zero + 6).rem_euclid(7) + 1,
                        3 => (sunday_zero + 6).rem_euclid(7),
                        11..=17 => (sunday_zero - (return_type - 10).rem_euclid(7)).rem_euclid(7) + 1,
                        _ => return Ok(FVal::Err("#NUM!")),
                    };
                    Ok(FVal::Num(result as f64))
                } else {
                    if return_type != 1 && return_type != 2 { return Ok(FVal::Err("#NUM!")); }
                    let jan1 = excel_serial_from_date(year, 1, 1).unwrap_or(1.0).floor() as i64;
                    let jan1_sunday_zero = excel_weekday_sunday_zero(jan1);
                    let jan1_weekday = if return_type == 1 { jan1_sunday_zero } else { (jan1_sunday_zero + 6).rem_euclid(7) };
                    let day_of_year = day_serial - jan1 + 1;
                    Ok(FVal::Num(((day_of_year + jan1_weekday - 1) / 7 + 1) as f64))
                }
            }
            "DATEVALUE" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(parse_date_text(&value.as_text()).map(FVal::Num).unwrap_or(FVal::Err("#VALUE!")))
            }
            "EDATE" | "EOMONTH" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(start), Some(months)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(start), Ok(months)) = (start.as_num(), months.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(shift_excel_month(start, months.trunc() as i32, name == "EOMONTH")
                    .map(FVal::Num).unwrap_or(FVal::Err("#NUM!")))
            }
            "NETWORKDAYS.INTL" | "WORKDAY.INTL" => {
                let workday=name=="WORKDAY.INTL";
                if args.len()<2 || args.len()>4 {return Ok(FVal::Err("#VALUE!"));}
                let (Some(first),Some(second))=(scalar_arg(&args,0),scalar_arg(&args,1)) else{return Ok(FVal::Err("#VALUE!"));};
                let (Ok(first),Ok(second))=(first.as_num(),second.as_num()) else{return Ok(FVal::Err("#VALUE!"));};
                let valid=|n:f64|n.is_finite()&&n>=0.0&&n.floor()<=2_958_465.0;
                if !valid(first) {return Ok(FVal::Err("#NUM!"));}
                let weekend=parse_weekend_mask(args.get(2).and_then(|a|if let EvalArg::Val(v)=a{Some(v)}else{None}));
                let Ok(weekend)=weekend else{return Ok(FVal::Err(weekend.err().unwrap_or("#VALUE!")));};
                if weekend.iter().all(|day| *day) { return Ok(FVal::Err("#NUM!")); }
                let holiday_arg=args.get(3);
                let holidays:HashSet<i64>=if let Some(arg)=holiday_arg {
                    self.collect_all_values(std::slice::from_ref(arg)).into_iter().filter_map(|v|v.as_num().ok().filter(|n|valid(*n)).map(|n|n.floor() as i64)).collect()
                }else{HashSet::new()};
                let is_workday=|day:i64|!weekend[excel_weekday_sunday_zero(day) as usize]&&!holidays.contains(&day);
                if workday {
                    if !second.is_finite()||second.trunc().abs()>1_000_000.0{return Ok(FVal::Err("#NUM!"));}
                    let mut day=first.floor() as i64;
                    let mut remaining=second.trunc() as i64;
                    let direction=if remaining<0 {-1} else {1};
                    if remaining==0 && !is_workday(day) {
                        for _ in 0..1_000_000 {day+=1;if is_workday(day){break;}}
                    } else {
                        let mut steps=0usize;
                        while remaining!=0 {
                            day+=direction;steps+=1;
                            if steps>1_000_000{return Ok(FVal::Err("#NUM!"));}
                            if is_workday(day){remaining-=direction;}
                        }
                    }
                    if !(0..=2_958_465).contains(&day){Ok(FVal::Err("#NUM!"))}else{Ok(FVal::Num(day as f64))}
                } else {
                    if !valid(second){return Ok(FVal::Err("#NUM!"));}
                    let start=first.floor() as i64;let end=second.floor() as i64;
                    let direction=if end<start {-1.0}else{1.0};
                    let (low,high)=if end<start {(end,start)}else{(start,end)};
                    if high-low>1_000_000{return Ok(FVal::Err("#NUM!"));}
                    let count=(low..=high).filter(|day|is_workday(*day)).count() as f64;
                    Ok(FVal::Num(count*direction))
                }
            }
            "NETWORKDAYS" | "WORKDAY" => {
                if args.len() < 2 || args.len() > 3 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(first), Some(second)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(first), Ok(second)) = (first.as_num(), second.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                // Excel dates are limited to the 1900-01-01..9999-12-31 serial range.
                // Validate before converting f64 to i64: saturating casts can otherwise turn
                // infinities or out-of-range dates into plausible-looking day counts.
                let valid_date = |serial: f64| {
                    serial.is_finite() && serial >= 0.0 && serial.floor() <= 2_958_465.0
                };
                if !valid_date(first) || !valid_date(second) {
                    return Ok(FVal::Err("#NUM!"));
                }
                let holidays: HashSet<i64> = if let Some(arg) = args.get(2) {
                    self.collect_all_values(std::slice::from_ref(arg)).into_iter()
                        .filter_map(|value| value.as_num().ok()
                            .filter(|number| valid_date(*number))
                            .map(|number| number.floor() as i64))
                        .collect()
                } else { HashSet::new() };
                if name == "NETWORKDAYS" {
                    let start = first.floor() as i64;
                    let end = second.floor() as i64;
                    let direction = if end < start { -1.0 } else { 1.0 };
                    let (low, high) = if end < start { (end, start) } else { (start, end) };
                    let total_days = high - low + 1;
                    let full_weeks = total_days / 7;
                    let mut count = full_weeks * 5;
                    let remainder = total_days % 7;
                    for offset in 0..remainder {
                        if (1..=5).contains(&excel_weekday_sunday_zero(low + full_weeks * 7 + offset)) {
                            count += 1;
                        }
                    }
                    let holiday_weekdays = holidays.iter().filter(|day| {
                        **day >= low && **day <= high && (1..=5).contains(&excel_weekday_sunday_zero(**day))
                    }).count() as i64;
                    count -= holiday_weekdays;
                    Ok(FVal::Num(count as f64 * direction))
                } else {
                    let mut day = first.floor() as i64;
                    if !second.is_finite() || second.trunc().abs() > 1_000_000.0 {
                        return Ok(FVal::Err("#NUM!"));
                    }
                    let mut remaining = second.trunc() as i64;
                    let direction = if remaining < 0 { -1 } else { 1 };
                    while remaining != 0 {
                        day += direction;
                        let weekday = excel_weekday_sunday_zero(day);
                        if (1..=5).contains(&weekday) && !holidays.contains(&day) {
                            remaining -= direction;
                        }
                    }
                    if second == 0.0 {
                        let weekday = excel_weekday_sunday_zero(day);
                        if weekday == 0 || weekday == 6 || holidays.contains(&day) {
                            loop {
                                day += 1;
                                let weekday = excel_weekday_sunday_zero(day);
                                if (1..=5).contains(&weekday) && !holidays.contains(&day) { break; }
                            }
                        }
                    }
                    if !(0..=2_958_465).contains(&day) {
                        return Ok(FVal::Err("#NUM!"));
                    }
                    Ok(FVal::Num(day as f64))
                }
            }
            "XLOOKUP" => {
                if args.len()<3 || args.len()>6 {return Ok(FVal::Err("#VALUE!"));}
                let Some(lookup)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let (ls,lr0,lc0,lr1,lc1)=match Self::range_bounds(&args[1]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let (rs,rr0,rc0,rr1,rc1)=match Self::range_bounds(&args[2]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let vertical=lc0==lc1;
                if !vertical && lr0!=lr1 {return Ok(FVal::Err("#VALUE!"));}
                let length=if vertical {lr1-lr0+1}else{lc1-lc0+1};
                let return_length=if vertical {rr1.saturating_sub(rr0)+1}else{rc1.saturating_sub(rc0)+1};
                if return_length!=length {return Ok(FVal::Err("#VALUE!"));}
                let not_found=args.get(3).and_then(|a|if let EvalArg::Val(v)=a{Some(v)}else{None});
                let mode=args.get(4).and_then(|a|if let EvalArg::Val(v)=a{v.as_num().ok()}else{None}).unwrap_or(0.0) as i32;
                let search=args.get(5).and_then(|a|if let EvalArg::Val(v)=a{v.as_num().ok()}else{None}).unwrap_or(1.0) as i32;
                if ![-1,0,1,2].contains(&mode)||![-2,-1,1,2].contains(&search){return Ok(FVal::Err("#VALUE!"));}
                let mut offsets:Vec<usize>=(0..length).collect();if search==-1||search==-2{offsets.reverse();}
                let mut best:Option<(usize,FVal)>=None;
                for offset in offsets {
                    let row=if vertical {lr0+offset}else{lr0};
                    let col=if vertical {lc0}else{lc0+offset};
                    let candidate=self.eval_cell(ls,row,col).unwrap_or_else(|_|self.raw_cell_to_fval(ls,row,col));
                    let exact=if mode==2 {wildcard_match(&lookup.as_text(),&candidate.as_text())}else{compare_fvals(&candidate,lookup)==Some(std::cmp::Ordering::Equal)};
                    if exact {
                        let (rr,rc)=if vertical {(rr0+offset,rc0)}else{(rr0,rc0+offset)};
                        return Ok(self.eval_cell(rs,rr,rc).unwrap_or_else(|_|self.raw_cell_to_fval(rs,rr,rc)));
                    }
                    if mode==0||mode==2 {continue;}
                    let ord=compare_fvals(&candidate,lookup);
                    let eligible=if mode==-1 {matches!(ord,Some(std::cmp::Ordering::Less|std::cmp::Ordering::Equal))}
                        else {matches!(ord,Some(std::cmp::Ordering::Greater|std::cmp::Ordering::Equal))};
                    if eligible {
                        let replace=best.as_ref().is_none_or(|(_,current)|{
                            let ord=compare_fvals(&candidate,current);
                            if mode==-1 {ord==Some(std::cmp::Ordering::Greater)}else{ord==Some(std::cmp::Ordering::Less)}
                        });
                        if replace {best=Some((offset,candidate));}
                    }
                }
                if let Some((offset,_))=best {
                    let (rr,rc)=if vertical {(rr0+offset,rc0)}else{(rr0,rc0+offset)};
                    Ok(self.eval_cell(rs,rr,rc).unwrap_or_else(|_|self.raw_cell_to_fval(rs,rr,rc)))
                }else{Ok(not_found.map_or(FVal::Err("#N/A"),|v|v.clone()))}
            }
            "XMATCH" => {
                if args.len()<2||args.len()>4{return Ok(FVal::Err("#VALUE!"));}
                let Some(lookup)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let (sheet,r0,c0,r1,c1)=match Self::range_bounds(&args[1]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let vertical=c0==c1;if !vertical&&r0!=r1{return Ok(FVal::Err("#N/A"));}
                let length=if vertical {r1-r0+1}else{c1-c0+1};
                let mode=args.get(2).and_then(|a|if let EvalArg::Val(v)=a{v.as_num().ok()}else{None}).unwrap_or(0.0) as i32;
                let search=args.get(3).and_then(|a|if let EvalArg::Val(v)=a{v.as_num().ok()}else{None}).unwrap_or(1.0) as i32;
                if ![-1,0,1,2].contains(&mode)||![-1,1,2,-2].contains(&search){return Ok(FVal::Err("#VALUE!"));}
                let mut offsets:Vec<usize>=(0..length).collect();if search<0{offsets.reverse();}
                let mut best:Option<(usize,FVal)>=None;
                for offset in offsets {
                    let row=if vertical {r0+offset}else{r0};let col=if vertical {c0}else{c0+offset};
                    let value=self.eval_cell(sheet,row,col).unwrap_or_else(|_|self.raw_cell_to_fval(sheet,row,col));
                    let exact=if mode==2 {wildcard_match(&lookup.as_text(),&value.as_text())}else{compare_fvals(&value,lookup)==Some(std::cmp::Ordering::Equal)};
                    if exact{return Ok(FVal::Num((offset+1) as f64));}
                    if mode==0||mode==2{continue;}
                    let ord=compare_fvals(&value,lookup);
                    let eligible=if mode==-1 {matches!(ord,Some(std::cmp::Ordering::Less|std::cmp::Ordering::Equal))}else{matches!(ord,Some(std::cmp::Ordering::Greater|std::cmp::Ordering::Equal))};
                    if eligible {
                        let replace=best.as_ref().is_none_or(|(_,current)|{
                            let ord=compare_fvals(&value,current);
                            if mode==-1 {ord==Some(std::cmp::Ordering::Greater)}else{ord==Some(std::cmp::Ordering::Less)}
                        });
                        if replace{best=Some((offset,value));}
                    }
                }
                Ok(best.map(|(i,_)|FVal::Num((i+1) as f64)).unwrap_or(FVal::Err("#N/A")))
            }
            "LOOKUP" => {
                if !(2..=3).contains(&args.len()){return Ok(FVal::Err("#VALUE!"));}
                let Some(lookup)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let (sheet,r0,c0,r1,c1)=match Self::range_bounds(&args[1]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let vertical=c0==c1;if !vertical&&r0!=r1{return Ok(FVal::Err("#N/A"));}
                let length=if vertical {r1-r0+1}else{c1-c0+1};
                let result_bounds=if args.len()==3 {Some(match Self::range_bounds(&args[2]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))})}else{None};
                if result_bounds.is_some_and(|(_,a,b,c,d)|if vertical {c.saturating_sub(a)+1!=length||d<b}else{d.saturating_sub(b)+1!=length||c<a}) {return Ok(FVal::Err("#VALUE!"));}
                let mut best:Option<(usize,FVal)>=None;
                for offset in 0..length {
                    let row=if vertical {r0+offset}else{r0};let col=if vertical {c0}else{c0+offset};
                    let value=self.eval_cell(sheet,row,col).unwrap_or_else(|_|self.raw_cell_to_fval(sheet,row,col));
                    if matches!(compare_fvals(&value,lookup),Some(std::cmp::Ordering::Less|std::cmp::Ordering::Equal)) {
                        if best.as_ref().is_none_or(|(_,current)|compare_fvals(&value,current)==Some(std::cmp::Ordering::Greater)){best=Some((offset,value));}
                    }
                }
                if let Some((offset,value))=best {
                    if let Some((rs,rr0,rc0,_,_))=result_bounds {
                        let (row,col)=if vertical {(rr0+offset,rc0)}else{(rr0,rc0+offset)};
                        Ok(self.eval_cell(rs,row,col).unwrap_or_else(|_|self.raw_cell_to_fval(rs,row,col)))
                    }else{Ok(value)}
                }else{Ok(FVal::Err("#N/A"))}
            }
            "INDEX" | "MATCH" | "VLOOKUP" | "HLOOKUP" => Ok(self.eval_lookup_function(name, &args)),
            "SUMPRODUCT" => Ok(self.eval_sumproduct(args)),
            "NA" => Ok(if args.is_empty() { FVal::Err("#N/A") } else { FVal::Err("#VALUE!") }),
            "ISERROR" | "ISERR" | "ISNA" | "ISBLANK" | "ISNUMBER" | "ISTEXT" | "ISLOGICAL" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let result = match name {
                    "ISERROR" => matches!(value, FVal::Err(_)),
                    "ISERR" => matches!(value, FVal::Err(error) if *error != "#N/A"),
                    "ISNA" => matches!(value, FVal::Err("#N/A")),
                    "ISBLANK" => matches!(value, FVal::Empty),
                    "ISNUMBER" => matches!(value, FVal::Num(_)),
                    "ISTEXT" => matches!(value, FVal::Text(_)),
                    "ISLOGICAL" => matches!(value, FVal::Bool(_)),
                    _ => false,
                };
                Ok(FVal::Bool(result))
            }
            "CEILING" | "FLOOR" | "MROUND" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(number), Some(significance)) = (scalar_arg(&args,0), scalar_arg(&args,1)) else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(number), Ok(significance)) = (number.as_num(), significance.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                if significance == 0.0 { return Ok(FVal::Num(0.0)); }
                if number != 0.0 && number.is_sign_positive() != significance.is_sign_positive() { return Ok(FVal::Err("#NUM!")); }
                let unit = significance.abs();
                let magnitude = number.abs() / unit;
                let rounded = match name {
                    "CEILING" => magnitude.ceil(),
                    "FLOOR" => magnitude.floor(),
                    _ => magnitude.round(),
                } * unit * number.signum();
                Ok(number_result(rounded))
            }
            "GCD" | "LCM" => {
                let values = match self.collect_numbers(&args) { Ok(v) if !v.is_empty() => v, Ok(_) => return Ok(FVal::Err("#VALUE!")), Err(e) => return Ok(FVal::Err(e)) };
                let mut result: u128 = if name == "GCD" { 0 } else { 1 };
                for value in values {
                    if !value.is_finite() || value < 0.0 || value.fract() != 0.0 || value > u64::MAX as f64 { return Ok(FVal::Err("#NUM!")); }
                    let mut n = value as u128;
                    if name == "GCD" {
                        let mut a=result; while n!=0 { let r=a%n; a=n; n=r; } result=a;
                    } else {
                        let mut a=result; let mut b=n; while b!=0 { let r=a%b; a=b; b=r; }
                        if a==0 { result=0; } else { result=result.checked_div(a).and_then(|v|v.checked_mul(n)).unwrap_or(u128::MAX); }
                    }
                    if result > 9_007_199_254_740_991u128 { return Ok(FVal::Err("#NUM!")); }
                }
                Ok(FVal::Num(result as f64))
            }
            "FACT" | "COMBIN" | "PERMUT" => {
                let expected = if name == "FACT" { 1 } else { 2 };
                if args.len() != expected { return Ok(FVal::Err("#VALUE!")); }
                let Some(first) = scalar_arg(&args,0) else { return Ok(FVal::Err("#VALUE!")); };
                let Ok(nf) = first.as_num() else { return Ok(FVal::Err("#VALUE!")); };
                let kf = if expected == 2 {
                    let Some(k) = scalar_arg(&args,1) else { return Ok(FVal::Err("#VALUE!")); };
                    match k.as_num() { Ok(v)=>v, Err(e)=>return Ok(FVal::Err(e)) }
                } else { 0.0 };
                if !nf.is_finite() || nf < 0.0 || nf.fract()!=0.0 || nf>170.0
                    || (expected==2 && (!kf.is_finite() || kf<0.0 || kf.fract()!=0.0 || kf>nf)) {
                    return Ok(FVal::Err("#NUM!"));
                }
                let n=nf as u32; let k=kf as u32;
                let mut result=1.0;
                match name {
                    "FACT" => for x in 2..=n { result*=x as f64; },
                    "PERMUT" => for x in (n-k+1)..=n { result*=x as f64; },
                    _ => { let m=k.min(n-k); for x in 1..=m { result=result*(n-m+x) as f64/x as f64; } }
                }
                Ok(number_result(result))
            }
            "EVEN" | "ODD" => {
                if args.len()!=1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(v)=scalar_arg(&args,0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match v.as_num() {
                    Ok(n) => { let a=n.abs(); let rounded=if name=="EVEN" { (a/2.0).ceil()*2.0 } else { ((a-1.0)/2.0).ceil().max(0.0)*2.0+1.0 }; number_result(rounded*n.signum()) },
                    Err(e)=>FVal::Err(e)
                })
            }
            "SUMSQ" => Ok(match self.collect_numbers(&args) {
                Ok(values) => number_result(values.iter().map(|v|v*v).sum()),
                Err(e) => FVal::Err(e),
            }),
            "RAND" => {
                if !args.is_empty() { return Ok(FVal::Err("#VALUE!")); }
                let nanos=std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d|d.as_nanos() as u64).unwrap_or(0);
                let mut x=nanos ^ ((std::process::id() as u64)<<32) ^ (&args as *const _ as usize as u64);
                x^=x>>12; x^=x<<25; x^=x>>27;
                Ok(FVal::Num((x.wrapping_mul(0x2545F4914F6CDD1D)>>11) as f64 / ((1u64<<53) as f64)))
            }
            "RANDBETWEEN" => {
                if args.len()!=2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(lo),Some(hi))=(scalar_arg(&args,0),scalar_arg(&args,1)) else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(lo),Ok(hi))=(lo.as_num(),hi.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                if !lo.is_finite() || !hi.is_finite() || lo.ceil()>hi.floor() { return Ok(FVal::Err("#NUM!")); }
                let low=lo.ceil() as i64; let high=hi.floor() as i64;
                if low < i32::MIN as i64 || high > i32::MAX as i64 {return Ok(FVal::Err("#NUM!"));}
                let seed=std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d|d.as_nanos() as u64).unwrap_or(0);
                let mut x=seed ^ (low as u64).rotate_left(17) ^ (high as u64);
                x^=x>>12; x^=x<<25; x^=x>>27;
                let span=(high as i128-low as i128+1) as u64;
                Ok(FVal::Num((low as i128+(x.wrapping_mul(0x2545F4914F6CDD1D) % span) as i128) as f64))
            }
            "STDEV.S" | "STDEV.P" | "VAR.S" | "VAR.P" => {
                let values=match self.collect_numbers(&args) {Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let sample=name.ends_with(".S");
                if values.is_empty() || (sample && values.len()<2) { return Ok(FVal::Err("#DIV/0!")); }
                let mean=values.iter().sum::<f64>()/values.len() as f64;
                let divisor=if sample {(values.len()-1) as f64} else {values.len() as f64};
                let variance=values.iter().map(|v|(v-mean).powi(2)).sum::<f64>()/divisor;
                Ok(number_result(if name.starts_with("STDEV") {variance.sqrt()} else {variance}))
            }
            "LARGE" | "SMALL" => {
                if args.len()!=2 { return Ok(FVal::Err("#VALUE!")); }
                let mut values=match self.collect_numbers(std::slice::from_ref(&args[0])) {Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let Some(karg)=scalar_arg(&args,1) else {return Ok(FVal::Err("#VALUE!"));};
                let Ok(k)=karg.as_num() else {return Ok(FVal::Err("#VALUE!"));};
                if k<1.0 || k.fract()!=0.0 || k>values.len() as f64 {return Ok(FVal::Err("#NUM!"));}
                values.sort_by(f64::total_cmp);
                let index=k as usize-1;
                Ok(FVal::Num(if name=="SMALL" {values[index]} else {values[values.len()-1-index]}))
            }
            "RANK.EQ" => {
                if !(2..=3).contains(&args.len()) {return Ok(FVal::Err("#VALUE!"));}
                let Some(number)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(number)=number.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                let values=match self.collect_numbers(std::slice::from_ref(&args[1])) {Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let order=match args.get(2) {Some(EvalArg::Val(v))=>v.as_num().unwrap_or(0.0),Some(_)=>return Ok(FVal::Err("#VALUE!")),None=>0.0};
                if order!=0.0 && order!=1.0 {return Ok(FVal::Err("#VALUE!"));}
                let rank=1+values.iter().filter(|v|if order==0.0 {**v>number} else {**v<number}).count();
                Ok(FVal::Num(rank as f64))
            }
            "PERCENTILE.INC" | "QUARTILE.INC" => {
                let expected=if name=="PERCENTILE.INC" {2} else {2};
                if args.len()!=expected {return Ok(FVal::Err("#VALUE!"));}
                let mut values=match self.collect_numbers(std::slice::from_ref(&args[0])) {Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                if values.is_empty() {return Ok(FVal::Err("#NUM!"));}
                let Some(karg)=scalar_arg(&args,1) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(mut k)=karg.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                if name=="QUARTILE.INC" {if k<0.0||k>4.0||k.fract()!=0.0{return Ok(FVal::Err("#NUM!"));} k/=4.0;}
                if !(0.0..=1.0).contains(&k) {return Ok(FVal::Err("#NUM!"));}
                values.sort_by(f64::total_cmp);
                let position=k*(values.len()-1) as f64;
                let low=position.floor() as usize; let high=position.ceil() as usize;
                Ok(FVal::Num(values[low]+(values[high]-values[low])*(position-low as f64)))
            }
            "AVERAGEA" => {
                let values=self.collect_all_values_owned(args);
                let mut sum=0.0; let mut count=0usize;
                for value in values {match value {
                    FVal::Num(n)=>{sum+=n;count+=1;}
                    FVal::Bool(b)=>{sum+=if b {1.0}else{0.0};count+=1;}
                    FVal::Text(_)=>count+=1,
                    FVal::Err(e)=>return Ok(FVal::Err(e)),
                    FVal::Empty=>{}
                }}
                Ok(if count==0 {FVal::Err("#DIV/0!")} else {number_result(sum/count as f64)})
            }
            "SUBTOTAL" => {
                if args.len()<2 {return Ok(FVal::Err("#VALUE!"));}
                let Some(codearg)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(raw_code)=codearg.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                if !raw_code.is_finite() || raw_code.fract()!=0.0 {return Ok(FVal::Err("#VALUE!"));}
                let code=raw_code as u16;
                let code=if (101..=111).contains(&code) {code-100} else {code};
                let data=&args[1..];
                match code {
                    1 => { let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))}; if v.is_empty(){Ok(FVal::Err("#DIV/0!"))}else{Ok(number_result(v.iter().sum::<f64>()/v.len() as f64))} }
                    2 => match self.collect_numbers(data){Ok(v)=>Ok(FVal::Num(v.len() as f64)),Err(e)=>Ok(FVal::Err(e))},
                    3 => Ok(FVal::Num(self.collect_all_values(data).len() as f64)),
                    4|5 => {let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};Ok(FVal::Num(if code==4 {v.into_iter().reduce(f64::max).unwrap_or(0.0)}else{v.into_iter().reduce(f64::min).unwrap_or(0.0)}))},
                    6 => {let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};Ok(number_result(v.into_iter().product()))},
                    7|8|10|11 => {
                        let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                        let sample=code==7||code==10;
                        if v.is_empty() || (sample && v.len()<2) {return Ok(FVal::Err("#DIV/0!"));}
                        let mean=v.iter().sum::<f64>()/v.len() as f64;
                        let variance=v.iter().map(|x|(x-mean).powi(2)).sum::<f64>()/(if sample {(v.len()-1) as f64} else {v.len() as f64});
                        Ok(number_result(if code==7||code==8 {variance.sqrt()} else {variance}))
                    }
                    9 => {let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};Ok(number_result(v.into_iter().sum()))},
                    _=>Ok(FVal::Err("#VALUE!"))
                }
            }
            "XOR" => {
                if args.is_empty() {return Ok(FVal::Err("#VALUE!"));}
                let values=self.collect_all_values_owned(args);
                let mut parity=false;
                for value in values {
                    match value.as_bool() {
                        Ok(flag)=>parity^=flag,
                        Err(e)=>return Ok(FVal::Err(e)),
                    }
                }
                Ok(FVal::Bool(parity))
            }
            "TRUE" | "FALSE" => Ok(if args.is_empty() { FVal::Bool(name=="TRUE") } else { FVal::Err("#VALUE!") }),
            "TYPE" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                Ok(FVal::Num(match v {FVal::Num(_)=>1.0,FVal::Text(_)=>2.0,FVal::Bool(_)=>4.0,FVal::Err(_)=>16.0,FVal::Empty=>1.0}))
            }
            "ERROR.TYPE" => {
                if args.len()!=1 {return Ok(FVal::Err("#N/A"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#N/A"));};
                let code=match v {FVal::Err(e)=>match *e {"#NULL!"=>1.0,"#DIV/0!"=>2.0,"#VALUE!"=>3.0,"#REF!"=>4.0,"#NAME?"=>5.0,"#NUM!"=>6.0,"#N/A"=>7.0,_=>return Ok(FVal::Err("#N/A"))},_=>return Ok(FVal::Err("#N/A"))};
                Ok(FVal::Num(code))
            }
            "N" | "T" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                Ok(if name=="T" {match v {FVal::Text(t)=>FVal::Text(t.clone()),_=>FVal::Text(String::new())}}
                    else {match v {FVal::Num(n)=>FVal::Num(*n),FVal::Bool(b)=>FVal::Num(if *b {1.0}else{0.0}),FVal::Err(e)=>FVal::Err(e),_=>FVal::Num(0.0)}})
            }
            "ISNONTEXT" | "ISEVEN" | "ISODD" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                Ok(match name {
                    "ISNONTEXT"=>FVal::Bool(!matches!(v,FVal::Text(_))),
                    _=>match v.as_num(){Ok(n)=>{let integer=n.trunc() as i128;FVal::Bool(if name=="ISEVEN" {integer%2==0}else{integer%2!=0})},Err(_)=>FVal::Bool(false)}
                })
            }
            "TEXT" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(value), Some(fmt)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let format = fmt.as_text();
                let Ok(number) = value.as_num() else {
                    return if format.contains('@') { Ok(FVal::Text(value.as_text())) } else { Ok(FVal::Err("#VALUE!")) };
                };
                if let Some(text) = format_excel_date_text(number, &format) {
                    return Ok(FVal::Text(text));
                }
                Ok(FVal::Text(format_excel_number_text(number, &format)))
            }
            "TEXTJOIN" => {
                if args.len()<3 {return Ok(FVal::Err("#VALUE!"));}
                let (Some(delimiter),Some(ignore))=(scalar_arg(&args,0),scalar_arg(&args,1)) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(ignore)=ignore.as_bool() else{return Ok(FVal::Err("#VALUE!"));};
                let delimiter=delimiter.as_text();
                let values=self.collect_all_values_owned(args.into_iter().skip(2).collect());
                let mut parts=Vec::new();
                for v in values {
                    if let FVal::Err(e)=&v {return Ok(FVal::Err(*e));}
                    if ignore && (matches!(v,FVal::Empty)||matches!(v,FVal::Text(ref t) if t.is_empty())) {continue;}
                    parts.push(v.as_text());
                }
                Ok(FVal::Text(parts.join(&delimiter)))
            }
            "NUMBERVALUE" => {
                if !(1..=3).contains(&args.len()) {return Ok(FVal::Err("#VALUE!"));}
                let Some(value)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let decimal=scalar_arg(&args,1).map(FVal::as_text).unwrap_or_else(||".".to_string());
                let group=scalar_arg(&args,2).map(FVal::as_text).unwrap_or_else(||",".to_string());
                if decimal==group || decimal.chars().count()!=1 || group.chars().count()>1 {return Ok(FVal::Err("#VALUE!"));}
                let mut text=value.as_text().trim().to_string();
                if !group.is_empty(){text=text.replace(&group,"");}
                if decimal!="." {text=text.replace(&decimal,".");}
                Ok(text.parse::<f64>().ok().filter(|v|v.is_finite()).map(FVal::Num).unwrap_or(FVal::Err("#VALUE!")))
            }
            "CHAR" | "UNICHAR" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                match v.as_num() {
                    Ok(n) if n.fract()==0.0 && n>=1.0 && n<=if name=="CHAR" {255.0}else{1_114_111.0} => {
                        if let Some(ch)=char::from_u32(n as u32) {Ok(FVal::Text(ch.to_string()))} else {Ok(FVal::Err("#VALUE!"))}
                    }
                    _=>Ok(FVal::Err("#VALUE!"))
                }
            }
            "CODE" | "UNICODE" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                Ok(v.as_text().chars().next().map(|ch|FVal::Num(ch as u32 as f64)).unwrap_or(FVal::Err("#VALUE!")))
            }
            "FIXED" => {
                if args.is_empty() || args.len()>3 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(number)=v.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                let decimals=match args.get(1){Some(EvalArg::Val(v))=>v.as_num().unwrap_or(2.0).trunc() as i32,None=>2,Some(_)=>return Ok(FVal::Err("#VALUE!"))};
                let commas=match args.get(2){Some(EvalArg::Val(v))=>!v.as_bool().unwrap_or(false),None=>true,Some(_)=>return Ok(FVal::Err("#VALUE!"))};
                if !(-15..=15).contains(&decimals){return Ok(FVal::Err("#VALUE!"));}
                let factor=10f64.powi(decimals.abs());
                let rounded=if decimals>=0 {(number*factor).round()/factor}else{(number/factor).round()*factor};
                Ok(FVal::Text(format_grouped_number(rounded,decimals.max(0) as usize,commas)))
            }
            "ASC" | "DBCS" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let converted:String=v.as_text().chars().map(|ch|{
                    if name=="DBCS" && ch==' ' {'\u{3000}'}
                    else if name=="DBCS" && ('!'..='~').contains(&ch) {char::from_u32(ch as u32+0xFEE0).unwrap_or(ch)}
                    else if name=="ASC" && ch=='\u{3000}' {' '}
                    else if name=="ASC" && ('\u{FF01}'..='\u{FF5E}').contains(&ch) {char::from_u32(ch as u32-0xFEE0).unwrap_or(ch)}
                    else {ch}
                }).collect();
                Ok(FVal::Text(converted))
            }
            "TODAY" | "NOW" => {
                if !args.is_empty(){return Ok(FVal::Err("#VALUE!"));}
                let unix=std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d|d.as_secs_f64()).unwrap_or(0.0);
                let serial=unix/86400.0+25569.0;
                Ok(FVal::Num(if name=="TODAY" {serial.floor()} else {serial}))
            }
            "ISOWEEKNUM" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(serial)=v.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                let Some((year,_,_))=excel_date_parts(serial) else{return Ok(FVal::Err("#NUM!"));};
                let day=serial.floor() as i64;
                let weekday=(excel_weekday_sunday_zero(day)+6).rem_euclid(7);
                let thursday=day+(3-weekday as i64);
                let week_year=excel_date_parts(thursday as f64).map(|p|p.0).unwrap_or(year);
                let jan4=excel_serial_from_date(week_year,1,4).unwrap_or(1.0).floor() as i64;
                let jan4weekday=(excel_weekday_sunday_zero(jan4)+6).rem_euclid(7);
                Ok(FVal::Num(((day-jan4+jan4weekday)/7+1) as f64))
            }
            "PRODUCT" => Ok(match self.collect_numbers(&args) {
                Ok(numbers) => number_result(if numbers.is_empty() { 0.0 } else { numbers.into_iter().product() }),
                Err(error) => FVal::Err(error),
            }),
            "MEDIAN" => Ok(match self.collect_numbers(&args) {
                Ok(numbers) if numbers.is_empty() => FVal::Err("#NUM!"),
                Ok(mut numbers) => {
                    numbers.sort_by(f64::total_cmp);
                    let middle = numbers.len() / 2;
                    FVal::Num(if numbers.len() % 2 == 0 {
                        numbers[middle - 1] / 2.0 + numbers[middle] / 2.0
                    } else { numbers[middle] })
                }
                Err(error) => FVal::Err(error),
            }),
            "ROUNDUP" | "ROUNDDOWN" | "TRUNC" => {
                if args.is_empty() || args.len() > 2 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let digits = match args.get(1) {
                    Some(EvalArg::Val(value)) => match value.as_num() {
                        Ok(number) => number.trunc() as i32,
                        Err(error) => return Ok(FVal::Err(error)),
                    },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return Ok(FVal::Err("#VALUE!")),
                    None => 0,
                };
                match value.as_num() {
                    Err(error) => Ok(FVal::Err(error)),
                    Ok(number) => {
                        if !(-308..=308).contains(&digits) { return Ok(FVal::Err("#NUM!")); }
                        let factor = 10f64.powi(digits);
                        let scaled = number * factor;
                        if !scaled.is_finite() || !factor.is_finite() || factor == 0.0 {
                            return Ok(FVal::Err("#NUM!"));
                        }
                        let rounded = match name {
                            "ROUNDUP" => if scaled >= 0.0 { scaled.ceil() } else { scaled.floor() },
                            "ROUNDDOWN" | "TRUNC" => scaled.trunc(),
                            _ => scaled,
                        };
                        Ok(FVal::Num(rounded / factor))
                    }
                }
            }
            "SQRT" | "EXP" | "LN" | "LOG10" | "SIGN" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match value.as_num() {
                    Err(error) => FVal::Err(error),
                    Ok(number) => match name {
                        "SQRT" if number < 0.0 => FVal::Err("#NUM!"),
                        "SQRT" => FVal::Num(number.sqrt()),
                        "EXP" => {
                            let result = number.exp();
                            if result.is_finite() { FVal::Num(result) } else { FVal::Err("#NUM!") }
                        }
                        "LN" if number <= 0.0 => FVal::Err("#NUM!"),
                        "LN" => FVal::Num(number.ln()),
                        "LOG10" if number <= 0.0 => FVal::Err("#NUM!"),
                        "LOG10" => FVal::Num(number.log10()),
                        "SIGN" => FVal::Num(if number > 0.0 { 1.0 } else if number < 0.0 { -1.0 } else { 0.0 }),
                        _ => FVal::Err("#VALUE!"),
                    }
                })
            }
            "POWER" | "LOG" => {
                if args.len() < 1 || args.len() > 2 || (name == "POWER" && args.len() != 2) {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let (Some(first), Some(second)) = (scalar_arg(&args, 0), if args.len() == 2 { scalar_arg(&args, 1) } else { None }) else {
                    if name == "LOG" && args.len() == 1 {
                        let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                        return Ok(match value.as_num() {
                            Ok(number) if number > 0.0 => FVal::Num(number.log10()),
                            Ok(_) => FVal::Err("#NUM!"),
                            Err(error) => FVal::Err(error),
                        });
                    }
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match (first.as_num(), second.as_num()) {
                    (Ok(base), Ok(exponent)) if name == "POWER" => {
                        let result = base.powf(exponent);
                        if result.is_finite() { FVal::Num(result) } else { FVal::Err("#NUM!") }
                    }
                    (Ok(number), Ok(base)) if number > 0.0 && base > 0.0 && base != 1.0 => FVal::Num(number.log(base)),
                    (Ok(_), Ok(_)) => FVal::Err("#NUM!"),
                    (Err(error), _) | (_, Err(error)) => FVal::Err(error),
                })
            }
            "PI" => Ok(if args.is_empty() { FVal::Num(std::f64::consts::PI) } else { FVal::Err("#VALUE!") }),
            "LEFT" | "RIGHT" | "MID" => {
                let valid = if name == "MID" { args.len() == 3 } else { (1..=2).contains(&args.len()) };
                if !valid { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let chars: Vec<char> = value.as_text().chars().collect();
                let (start, count) = if name == "MID" {
                    let (Some(start), Some(count)) = (scalar_arg(&args, 1), scalar_arg(&args, 2)) else { return Ok(FVal::Err("#VALUE!")); };
                    let (Ok(start), Ok(count)) = (start.as_num(), count.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                    if start < 1.0 || count < 0.0 { return Ok(FVal::Err("#VALUE!")); }
                    ((start as usize).saturating_sub(1), count as usize)
                } else {
                    let count = match args.get(1) {
                        Some(EvalArg::Val(value)) => match value.as_num() { Ok(n) if n >= 0.0 => n as usize, _ => return Ok(FVal::Err("#VALUE!")) },
                        Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return Ok(FVal::Err("#VALUE!")),
                        None => 1,
                    };
                    if name == "LEFT" { (0, count) } else { (chars.len().saturating_sub(count), count) }
                };
                Ok(FVal::Text(chars.into_iter().skip(start).take(count).collect()))
            }
            "REPT" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(value), Some(count)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                match count.as_num() {
                    Ok(n) if n >= 0.0 && n <= 100_000.0 => {
                        let text = value.as_text();
                        if text.len().saturating_mul(n as usize) > 1_000_000 { Ok(FVal::Err("#VALUE!")) }
                        else { Ok(FVal::Text(text.repeat(n as usize))) }
                    }
                    Ok(_) => Ok(FVal::Err("#VALUE!")),
                    Err(error) => Ok(FVal::Err(error)),
                }
            }
            "EXACT" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(a), Some(b)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(FVal::Bool(a.as_text() == b.as_text()))
            }
            "PROPER" | "CLEAN" | "VALUE" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let text = value.as_text();
                match name {
                    "PROPER" => {
                        let mut new_word = true;
                        let converted: String = text.chars().map(|ch| {
                            if ch.is_alphanumeric() {
                                let result = if new_word { ch.to_uppercase().to_string() } else { ch.to_lowercase().to_string() };
                                new_word = false;
                                result
                            } else {
                                new_word = true;
                                ch.to_string()
                            }
                        }).collect();
                        Ok(FVal::Text(converted))
                    }
                    "CLEAN" => Ok(FVal::Text(text.chars().filter(|ch| !(*ch as u32 <= 0x1f || (0x7f..=0x9f).contains(&(*ch as u32)))).collect())),
                    _ => Ok(match text.trim().parse::<f64>() {
                        Ok(number) => FVal::Num(number),
                        Err(_) => FVal::Err("#VALUE!"),
                    }),
                }
            }
            "FIND" | "SEARCH" => {
                if args.len() < 2 || args.len() > 3 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(needle), Some(haystack)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                let start = match args.get(2) {
                    Some(EvalArg::Val(value)) => match value.as_num() { Ok(n) if n >= 1.0 => n as usize, _ => return Ok(FVal::Err("#VALUE!")) },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return Ok(FVal::Err("#VALUE!")),
                    None => 1,
                };
                let source = haystack.as_text();
                let target = needle.as_text();
                let source_chars: Vec<char> = source.chars().collect();
                if start > source_chars.len() + 1 { return Ok(FVal::Err("#VALUE!")); }
                let remainder: String = source_chars.iter().skip(start - 1).collect();
                let (source_cmp, target_cmp) = if name == "SEARCH" {
                    (remainder.to_lowercase(), target.to_lowercase())
                } else { (remainder, target) };
                Ok(match source_cmp.find(&target_cmp) {
                    Some(byte_index) => FVal::Num(start as f64 + source_cmp[..byte_index].chars().count() as f64),
                    None => FVal::Err("#VALUE!"),
                })
            }
            "SUBSTITUTE" => {
                if args.len() < 3 || args.len() > 4 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(source), Some(old), Some(new)) = (scalar_arg(&args, 0), scalar_arg(&args, 1), scalar_arg(&args, 2)) else { return Ok(FVal::Err("#VALUE!")); };
                let source = source.as_text();
                let old = old.as_text();
                let new = new.as_text();
                if old.is_empty() { return Ok(FVal::Text(source)); }
                if let Some(EvalArg::Val(instance)) = args.get(3) {
                    let Ok(instance) = instance.as_num() else { return Ok(FVal::Err("#VALUE!")); };
                    if instance < 1.0 { return Ok(FVal::Err("#VALUE!")); }
                    let instance = instance.trunc() as usize;
                    let mut count = 0usize;
                    let mut output = String::new();
                    let mut rest = source.as_str();
                    while let Some(index) = rest.find(&old) {
                        output.push_str(&rest[..index]);
                        count += 1;
                        if count == instance { output.push_str(&new); }
                        else { output.push_str(&old); }
                        rest = &rest[index + old.len()..];
                    }
                    output.push_str(rest);
                    Ok(FVal::Text(output))
                } else if args.len() == 4 { Ok(FVal::Err("#VALUE!")) }
                else { Ok(FVal::Text(source.replace(&old, &new))) }
            }
            "REPLACE" => {
                if args.len() != 4 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(source), Some(start), Some(count), Some(replacement)) =
                    (scalar_arg(&args, 0), scalar_arg(&args, 1), scalar_arg(&args, 2), scalar_arg(&args, 3))
                    else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(start), Ok(count)) = (start.as_num(), count.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                if start < 1.0 || count < 0.0 { return Ok(FVal::Err("#VALUE!")); }
                let chars: Vec<char> = source.as_text().chars().collect();
                let start = (start as usize).saturating_sub(1).min(chars.len());
                let end = start.saturating_add(count as usize).min(chars.len());
                let mut output: String = chars[..start].iter().collect();
                output.push_str(&replacement.as_text());
                output.extend(chars[end..].iter());
                Ok(FVal::Text(output))
            }
            "SUMIF" | "COUNTIF" | "AVERAGEIF" | "SUMIFS" | "COUNTIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => {
                Ok(self.eval_criteria_function(name, &args))
            }
            "SUM" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => number_result(nums.into_iter().sum()),
                Err(e) => FVal::Err(e),
            }),
            "AVERAGE" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => {
                    if nums.is_empty() {
                        FVal::Err("#DIV/0!")
                    } else {
                        number_result(nums.iter().sum::<f64>() / nums.len() as f64)
                    }
                }
                Err(e) => FVal::Err(e),
            }),
            "COUNT" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => FVal::Num(nums.len() as f64),
                Err(e) => FVal::Err(e),
            }),
            "COUNTA" => {
                let vals = self.collect_all_values_owned(args);
                let cnt = vals.into_iter().filter(|v| v.is_non_empty()).count();
                Ok(FVal::Num(cnt as f64))
            }
            "COUNTBLANK" => Ok(FVal::Num(self.count_blank(&args)? as f64)),
            "MIN" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => FVal::Num(nums.into_iter().reduce(f64::min).unwrap_or(0.0)),
                Err(e) => FVal::Err(e),
            }),
            "MAX" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => FVal::Num(nums.into_iter().reduce(f64::max).unwrap_or(0.0)),
                Err(e) => FVal::Err(e),
            }),
            "IF" => {
                if args.len() < 2 || args.len() > 3 {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let cond = match &args[0] {
                    EvalArg::Val(v) => v.as_bool(),
                    _ => Err("#VALUE!"),
                };
                match cond {
                    Ok(true) => match &args[1] {
                        EvalArg::Val(v) => Ok(v.clone()),
                        _ => Ok(FVal::Err("#VALUE!")),
                    },
                    Ok(false) => {
                        if let Some(EvalArg::Val(v)) = args.get(2) {
                            Ok(v.clone())
                        } else {
                            Ok(FVal::Bool(false))
                        }
                    }
                    Err(e) => Ok(FVal::Err(e)),
                }
            }
            "ROUND" => {
                if args.len() != 2 {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let (EvalArg::Val(v), EvalArg::Val(d)) = (&args[0], &args[1]) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                match (v.as_num(), d.as_num()) {
                    (Ok(num), Ok(digits)) => {
                        let factor = 10f64.powi(digits.trunc() as i32);
                        Ok(FVal::Num((num * factor).round() / factor))
                    }
                    (Err(e), _) | (_, Err(e)) => Ok(FVal::Err(e)),
                }
            }
            "ABS" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match v.as_num() {
                    Ok(n) => FVal::Num(n.abs()),
                    Err(e) => FVal::Err(e),
                })
            }
            "INT" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match v.as_num() {
                    Ok(n) => FVal::Num(n.floor()),
                    Err(e) => FVal::Err(e),
                })
            }
            "MOD" => {
                if args.len() != 2 {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let (EvalArg::Val(a), EvalArg::Val(b)) = (&args[0], &args[1]) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match (a.as_num(), b.as_num()) {
                    (Ok(_), Ok(0.0)) => FVal::Err("#DIV/0!"),
                    (Ok(na), Ok(nb)) => FVal::Num(na - nb * (na / nb).floor()),
                    (Err(e), _) | (_, Err(e)) => FVal::Err(e),
                })
            }
            "LEN" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                // Excel LEN counts UTF-16 code units (a supplementary-plane
                // character such as 😀 occupies two units).
                Ok(FVal::Num(v.as_text().encode_utf16().count() as f64))
            }
            "UPPER" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(FVal::Text(v.as_text().to_uppercase()))
            }
            "LOWER" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(FVal::Text(v.as_text().to_lowercase()))
            }
            "TRIM" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(v) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let normalized = v.as_text().split(' ').filter(|part| !part.is_empty()).collect::<Vec<_>>().join(" ");
                Ok(FVal::Text(normalized))
            }
            "CONCAT" | "CONCATENATE" => {
                let vals = self.collect_all_values_owned(args);
                let mut out = String::new();
                for v in vals {
                    if let FVal::Err(e) = v {
                        return Ok(FVal::Err(e));
                    }
                    out.push_str(&v.as_text());
                }
                Ok(FVal::Text(out))
            }
            "AND" => {
                let vals = self.collect_all_values_owned(args);
                let mut res = true;
                for v in vals {
                    if matches!(v, FVal::Empty) {
                        continue;
                    }
                    match v.as_bool() {
                        Ok(b) => res &= b,
                        Err(e) => return Ok(FVal::Err(e)),
                    }
                }
                Ok(FVal::Bool(res))
            }
            "OR" => {
                let vals = self.collect_all_values_owned(args);
                let mut res = false;
                for v in vals {
                    if matches!(v, FVal::Empty) {
                        continue;
                    }
                    match v.as_bool() {
                        Ok(b) => res |= b,
                        Err(e) => return Ok(FVal::Err(e)),
                    }
                }
                Ok(FVal::Bool(res))
            }
            "NOT" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match v.as_bool() {
                    Ok(b) => FVal::Bool(!b),
                    Err(e) => FVal::Err(e),
                })
            }
            _ if !is_known_function_name(name) => Err(FormulaError::UnknownFunction { name: name.to_string() }),
            _ => Err(FormulaError::Unsupported { feature: format!("函数 {name} 尚未实现或当前参数形式不受支持") }),
        }
    }
}

fn parse_excel_format_condition(section: &str) -> Option<(&str, f64)> {
    let condition = section.strip_prefix('[')?.split_once(']')?.0;
    for operator in [">=", "<=", "<>", ">", "<", "="] {
        if let Some(value) = condition.strip_prefix(operator) {
            return value.trim().parse::<f64>().ok().map(|number| (operator, number));
        }
    }
    None
}

fn excel_format_condition_matches(number: f64, condition: (&str, f64)) -> bool {
    match condition.0 {
        ">=" => number >= condition.1,
        "<=" => number <= condition.1,
        ">" => number > condition.1,
        "<" => number < condition.1,
        "=" => number == condition.1,
        "<>" => number != condition.1,
        _ => false,
    }
}

fn select_excel_format_section<'a>(number: f64, sections: &'a [&'a str]) -> &'a str {
    if sections.iter().take(2).any(|section| parse_excel_format_condition(section).is_some()) {
        for section in sections.iter().take(2) {
            if let Some(condition) = parse_excel_format_condition(section) {
                if excel_format_condition_matches(number, condition) {
                    return section;
                }
            } else {
                return section;
            }
        }
        return sections.get(2).copied().unwrap_or_else(|| sections.last().copied().unwrap_or(""));
    }
    if number < 0.0 && sections.len() > 1 {
        sections[1]
    } else if number == 0.0 && sections.len() > 2 {
        sections[2]
    } else {
        sections.first().copied().unwrap_or("")
    }
}

/// Remove color/condition/locale directives while retaining elapsed-time tokens.
/// Currency symbols embedded in locale directives are preserved.
fn strip_excel_format_directives(format: &str) -> String {
    let chars: Vec<char> = format.chars().collect();
    let mut output = String::new();
    let mut index = 0usize;
    while index < chars.len() {
        if chars[index] == '[' {
            if let Some(relative_end) = chars[index + 1..].iter().position(|ch| *ch == ']') {
                let end = index + 1 + relative_end;
                let directive: String = chars[index + 1..end].iter().collect();
                let lower = directive.to_ascii_lowercase();
                let elapsed = matches!(lower.as_str(), "h" | "hh" | "m" | "mm" | "s" | "ss");
                if elapsed {
                    output.push('[');
                    output.push_str(&directive);
                    output.push(']');
                } else if let Some(locale) = directive.strip_prefix('$') {
                    let symbol = locale.split('-').next().unwrap_or("");
                    output.push_str(symbol);
                }
                index = end + 1;
                continue;
            }
        }
        output.push(chars[index]);
        index += 1;
    }
    output
}

fn format_excel_date_text(serial: f64, format: &str) -> Option<String> {
    let (year, month, day) = excel_date_parts(serial)?;
    let sections: Vec<&str> = format.split(';').collect();
    let selected = select_excel_format_section(serial, &sections);
    let normalized = strip_excel_format_directives(selected);
    let total_seconds = (serial * 86_400.0).round() as i64;
    let seconds = (serial.rem_euclid(1.0) * 86_400.0).round() as i64;
    let seconds = seconds.rem_euclid(86_400);
    let hour = (seconds / 3_600) as u32;
    let minute = ((seconds / 60) % 60) as u32;
    let second = (seconds % 60) as u32;
    let weekday = excel_weekday_sunday_zero(serial.floor() as i64) as usize;
    const MONTHS_SHORT: [&str; 12] = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
    const MONTHS_LONG: [&str; 12] = ["January","February","March","April","May","June","July","August","September","October","November","December"];
    const WEEKDAYS_SHORT: [&str; 7] = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"];
    const WEEKDAYS_LONG: [&str; 7] = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
    let chars: Vec<char> = normalized.chars().collect();
    let mut output = String::new();
    let mut index = 0usize;
    let mut time_context = false;
    let mut recognized_date_token = false;
    while index < chars.len() {
        if chars[index] == '"' {
            index += 1;
            while index < chars.len() && chars[index] != '"' {
                output.push(chars[index]);
                index += 1;
            }
            index += usize::from(index < chars.len());
            continue;
        }
        if chars[index] == '\\' {
            index += 1;
            if index < chars.len() { output.push(chars[index]); index += 1; }
            continue;
        }
        if chars[index] == '[' {
            if let Some(relative_end) = chars[index + 1..].iter().position(|ch| *ch == ']') {
                let end = index + 1 + relative_end;
                let token: String = chars[index + 1..end].iter().collect();
                let lower = token.to_ascii_lowercase();
                let count = lower.len();
                let elapsed_value = match lower.as_str() {
                    "h" | "hh" => Some(total_seconds / 3_600),
                    "m" | "mm" => Some(total_seconds / 60),
                    "s" | "ss" => Some(total_seconds),
                    _ => None,
                };
                if let Some(value) = elapsed_value {
                    recognized_date_token = true;
                    if count >= 2 {
                        output.push_str(&format!("{:02}", value));
                    } else {
                        output.push_str(&value.to_string());
                    }
                    time_context = true;
                    index = end + 1;
                    continue;
                }
            }
        }
        let remaining: String = chars[index..].iter().collect();
        let upper = remaining.to_ascii_uppercase();
        if upper.starts_with("AM/PM") {
            output.push_str(if hour % 24 < 12 { "AM" } else { "PM" });
            index += 5;
            continue;
        }
        let token = chars[index].to_ascii_lowercase();
        if matches!(token, 'y' | 'm' | 'd' | 'h' | 's') {
            recognized_date_token = true;
            let mut end = index + 1;
            while end < chars.len() && chars[end].to_ascii_lowercase() == token { end += 1; }
            let count = end - index;
            match token {
                'y' => {
                    let rendered = if count >= 4 { format!("{year:04}") } else { format!("{:02}", year.rem_euclid(100)) };
                    output.push_str(&rendered);
                    time_context = false;
                }
                'm' if time_context => {
                    let rendered = if count >= 2 { format!("{minute:02}") } else { minute.to_string() };
                    output.push_str(&rendered);
                }
                'm' => {
                    let value = match count {
                        4.. => MONTHS_LONG[(month.saturating_sub(1)) as usize],
                        3 => MONTHS_SHORT[(month.saturating_sub(1)) as usize],
                        2 => { output.push_str(&format!("{month:02}")); index = end; continue; }
                        _ => { output.push_str(&month.to_string()); index = end; continue; }
                    };
                    output.push_str(value);
                }
                'd' => {
                    let value = match count {
                        4.. => WEEKDAYS_LONG[weekday],
                        3 => WEEKDAYS_SHORT[weekday],
                        2 => { output.push_str(&format!("{day:02}")); index = end; time_context = false; continue; }
                        _ => { output.push_str(&day.to_string()); index = end; time_context = false; continue; }
                    };
                    output.push_str(value);
                    time_context = false;
                }
                'h' => {
                    let display_hour = if upper.contains("AM/PM") { ((hour + 11) % 12) + 1 } else { hour };
                    let rendered = if count >= 2 { format!("{display_hour:02}") } else { display_hour.to_string() };
                    output.push_str(&rendered);
                    time_context = true;
                }
                's' => {
                    let rendered = if count >= 2 { format!("{second:02}") } else { second.to_string() };
                    output.push_str(&rendered);
                    time_context = true;
                }
                _ => {}
            }
            index = end;
        } else {
            output.push(chars[index]);
            if chars[index] != ':' && chars[index] != ' ' { time_context = false; }
            index += 1;
        }
    }
    recognized_date_token.then_some(output)
}

fn format_excel_number_text(number: f64, format: &str) -> String {
    let sections: Vec<&str> = format.split(';').collect();
    let selected = select_excel_format_section(number, &sections);
    let normalized = strip_excel_format_directives(selected);
    if normalized.eq_ignore_ascii_case("general") || normalized == "@" {
        return number.to_string();
    }
    let negative = number < 0.0 && sections.len() == 1;
    let parenthesized = normalized.starts_with('(') && normalized.ends_with(')');
    let mut body = normalized.trim_matches(|ch: char| ch == '(' || ch == ')').trim().replace('@', "");
    let mut prefix = String::new();
    while body.chars().next().is_some_and(|ch| matches!(ch, '$' | '€' | '£' | '¥' | ' ')) {
        let ch = body.remove(0);
        prefix.push(ch);
    }
    let percent_count = body.chars().filter(|ch| *ch == '%').count();
    body = body.replace('%', "");
    let scaled = number.abs() * 100f64.powi(percent_count.min(3) as i32);
    if let Some((mantissa_format, _)) = body.split_once(['E', 'e']) {
        let decimals = mantissa_format.split_once('.')
            .map(|(_, fraction)| fraction.chars().filter(|ch| matches!(ch, '0' | '#')).count())
            .unwrap_or(0).min(15);
        let scientific = format!("{:.*E}", decimals, if parenthesized { number.abs() } else { number });
        let (mantissa, exponent) = scientific.split_once('E').unwrap_or((&scientific, "0"));
        let exponent_value = exponent.parse::<i32>().unwrap_or(0);
        return format!("{prefix}{mantissa}E{}{abs:02}", if exponent_value >= 0 { "+" } else { "-" }, abs = exponent_value.unsigned_abs());
    }
    let decimals = body.split_once('.')
        .map(|(_, fraction)| fraction.chars().filter(|ch| matches!(ch, '0' | '#')).count())
        .unwrap_or(0).min(15);
    let commas = body.contains(',');
    let formatted = format_grouped_number(if negative || parenthesized { scaled } else if number < 0.0 { -scaled } else { scaled }, decimals, commas);
    let formatted = if parenthesized && number < 0.0 { format!("({formatted})") } else { formatted };
    let sign = if negative && !parenthesized { "-" } else { "" };
    let suffix = if percent_count > 0 { "%".repeat(percent_count) } else { String::new() };
    format!("{sign}{prefix}{formatted}{suffix}")
}

fn excel_column_name(mut column: usize) -> String {
    let mut name = Vec::new();
    while column > 0 {
        let digit = (column - 1) % 26;
        name.push((b'A' + digit as u8) as char);
        column = (column - 1) / 26;
    }
    name.iter().rev().collect()
}

fn format_grouped_number(value: f64, decimals: usize, commas: bool) -> String {
    let raw=format!("{:.*}",decimals,value);
    if !commas {return raw;}
    let (sign,body)=if let Some(rest)=raw.strip_prefix('-'){("-",rest)}else{("",raw.as_str())};
    let (integer,fraction)=body.split_once('.').unwrap_or((body,""));
    let mut grouped=String::new();
    for (i,ch) in integer.chars().rev().enumerate() {
        if i>0 && i%3==0 {grouped.push(',');}
        grouped.push(ch);
    }
    let integer:String=grouped.chars().rev().collect();
    if fraction.is_empty(){format!("{sign}{integer}")}else{format!("{sign}{integer}.{fraction}")}
}

fn parse_weekend_mask(value: Option<&FVal>) -> Result<[bool; 7], &'static str> {
    let mut mask=[false;7];
    match value {
        None => {mask[0]=true;mask[6]=true;}
        Some(FVal::Text(pattern)) => {
            if pattern.chars().count()!=7 || !pattern.chars().all(|c|c=='0'||c=='1') {return Err("#VALUE!");}
            for (index,ch) in pattern.chars().enumerate() {
                if ch=='1' {let weekday=(index+1)%7;mask[weekday]=true;}
            }
        }
        Some(v) => {
            let code=v.as_num().map_err(|_|"#VALUE!")?;
            if code.fract()!=0.0 {return Err("#VALUE!");}
            match code as i32 {
                1=>{mask[0]=true;mask[6]=true;},
                2=>{mask[0]=true;mask[1]=true;},
                3=>{mask[1]=true;mask[2]=true;},
                4=>{mask[2]=true;mask[3]=true;},
                5=>{mask[3]=true;mask[4]=true;},
                6=>{mask[4]=true;mask[5]=true;},
                7=>{mask[5]=true;mask[6]=true;},
                11..=17=>mask[code as usize-11]=true,
                _=>return Err("#NUM!"),
            }
        }
    }
    Ok(mask)
}

fn days_from_civil(year: i32, month: u32, day: u32) -> i64 {
    let year = year - if month <= 2 { 1 } else { 0 };
    let era = if year >= 0 { year } else { year - 399 } / 400;
    let year_of_era = year - era * 400;
    let month_prime = month as i32 + if month > 2 { -3 } else { 9 };
    let day_of_year = (153 * month_prime + 2) / 5 + day as i32 - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era as i64 * 146_097 + day_of_era as i64 - 719_468
}

fn civil_from_days(days: i64) -> (i32, u32, u32) {
    let days = days + 719_468;
    let era = if days >= 0 { days } else { days - 146_096 } / 146_097;
    let day_of_era = (days - era * 146_097) as i32;
    let year_of_era = (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let mut year = year_of_era + era as i32 * 400;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month_prime = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * month_prime + 2) / 5 + 1;
    let month = month_prime + if month_prime < 10 { 3 } else { -9 };
    year += if month <= 2 { 1 } else { 0 };
    (year, month as u32, day as u32)
}

fn excel_serial_from_date(year: i32, month: i32, day: i32) -> Option<f64> {
    let month_index = month as i64 - 1;
    let year = year as i64 + month_index.div_euclid(12);
    let month = month_index.rem_euclid(12) as u32 + 1;
    if !(1900..=9999).contains(&year) || day < -31 || day > 366 { return None; }
    if year == 1900 && month == 2 && day == 29 { return Some(60.0); }
    let base = days_from_civil(1899, 12, 31);
    let target = days_from_civil(year as i32, month, 1) + day as i64 - 1;
    let serial = target - base;
    Some((serial + if target >= days_from_civil(1900, 3, 1) { 1 } else { 0 }) as f64)
}

fn excel_date_parts(serial: f64) -> Option<(i32, u32, u32)> {
    if !serial.is_finite() || !(0.0..=2_958_465.0).contains(&serial) { return None; }
    let whole = serial.floor() as i64;
    if whole == 60 { return Some((1900, 2, 29)); }
    let adjusted = if whole > 60 { whole - 1 } else { whole };
    Some(civil_from_days(days_from_civil(1899, 12, 31) + adjusted))
}

fn excel_weekday_sunday_zero(serial: i64) -> i64 {
    let corrected = serial - if serial > 60 { 1 } else { 0 };
    corrected.rem_euclid(7)
}

fn days_in_month(year: i32, month: u32) -> u32 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if year % 400 == 0 || (year % 4 == 0 && year % 100 != 0) => 29,
        2 => 28,
        _ => 30,
    }
}

fn shift_excel_month(serial: f64, months: i32, end_of_month: bool) -> Option<f64> {
    let (year, month, day) = excel_date_parts(serial)?;
    let index = year.checked_mul(12)?.checked_add(month as i32 - 1)?.checked_add(months)?;
    let target_year = index.div_euclid(12);
    let target_month = index.rem_euclid(12) as u32 + 1;
    let target_day = if end_of_month { days_in_month(target_year, target_month) } else { day.min(days_in_month(target_year, target_month)) };
    excel_serial_from_date(target_year, target_month as i32, target_day as i32)
}

fn parse_date_text(value: &str) -> Option<f64> {
    let parts: Vec<_> = value.trim().split(['-', '/', '.']).collect();
    if parts.len() != 3 { return None; }
    let (year, month, day) = if parts[0].len() >= 4 {
        (parts[0].parse::<i32>().ok()?, parts[1].parse::<i32>().ok()?, parts[2].parse::<i32>().ok()?)
    } else {
        let month = parts[0].parse::<i32>().ok()?;
        let day = parts[1].parse::<i32>().ok()?;
        let mut year = parts[2].parse::<i32>().ok()?;
        if year < 100 { year += if year < 30 { 2000 } else { 1900 }; }
        (year, month, day)
    };
    excel_serial_from_date(year, month, day)
}

fn scalar_arg(args: &[EvalArg], index: usize) -> Option<&FVal> {
    match args.get(index) {
        Some(EvalArg::Val(value)) => Some(value),
        _ => None,
    }
}

fn criteria_matches(value: &FVal, criteria: &FVal) -> bool {
    let raw = criteria.as_text();
    let error_code = match raw.trim().to_ascii_uppercase().as_str() {
        "#NULL!" => Some("#NULL!"), "#DIV/0!" => Some("#DIV/0!"), "#VALUE!" => Some("#VALUE!"),
        "#REF!" => Some("#REF!"), "#NAME?" => Some("#NAME?"), "#NUM!" => Some("#NUM!"),
        "#N/A" => Some("#N/A"), "#SPILL!" => Some("#SPILL!"), "#CALC!" => Some("#CALC!"),
        _ => None,
    };
    if let Some(expected) = error_code {
        return matches!(value, FVal::Err(actual) if actual.eq_ignore_ascii_case(expected));
    }
    if let FVal::Err(expected) = criteria {
        return matches!(value, FVal::Err(actual) if actual.eq_ignore_ascii_case(expected));
    }
    if let FVal::Err(_) = value { return false; }
    let (operator, expected) = if let Some(rest) = raw.strip_prefix(">=") {
        (">=", rest)
    } else if let Some(rest) = raw.strip_prefix("<=") {
        ("<=", rest)
    } else if let Some(rest) = raw.strip_prefix("<>") {
        ("<>", rest)
    } else if let Some(rest) = raw.strip_prefix('>') {
        (">", rest)
    } else if let Some(rest) = raw.strip_prefix('<') {
        ("<", rest)
    } else if let Some(rest) = raw.strip_prefix('=') {
        ("=", rest)
    } else {
        ("=", raw.as_str())
    };

    let expected_number = parse_excel_number(expected);
    let actual_number = match value {
        FVal::Num(number) => Some(*number),
        FVal::Bool(boolean) => Some(if *boolean { 1.0 } else { 0.0 }),
        FVal::Empty => Some(0.0),
        FVal::Text(text) => parse_excel_number(text),
        FVal::Err(_) => None,
    };
    if let (Some(actual), Some(wanted)) = (actual_number, expected_number) {
        return match operator {
            "=" => actual == wanted,
            "<>" => actual != wanted,
            ">" => actual > wanted,
            ">=" => actual >= wanted,
            "<" => actual < wanted,
            "<=" => actual <= wanted,
            _ => false,
        };
    }

    let actual = value.as_text().to_lowercase();
    let wanted = expected.to_lowercase();
    if wanted.contains('*') || wanted.contains('?') || wanted.contains('~') {
        let matched = wildcard_match(&wanted, &actual);
        return if operator == "<>" { !matched } else { matched };
    }
    let equal = actual == wanted;
    match operator {
        "=" => equal,
        "<>" => !equal,
        ">" => actual > wanted,
        ">=" => actual >= wanted,
        "<" => actual < wanted,
        "<=" => actual <= wanted,
        _ => false,
    }
}

fn wildcard_match(pattern: &str, text: &str) -> bool {
    let pattern = pattern.to_lowercase();
    let text = text.to_lowercase();
    let mut tokens = Vec::new();
    let mut chars = pattern.chars();
    while let Some(ch) = chars.next() {
        if ch == '~' {
            tokens.push((chars.next().unwrap_or('~'), false));
        } else {
            tokens.push((ch, ch == '*' || ch == '?'));
        }
    }
    let text: Vec<char> = text.chars().collect();
    let mut previous = vec![false; text.len() + 1];
    previous[0] = true;
    for (token, is_wildcard) in tokens {
        let mut current = vec![false; text.len() + 1];
        if is_wildcard && token == '*' {
            current[0] = previous[0];
            for index in 1..=text.len() {
                current[index] = previous[index] || current[index - 1];
            }
        } else {
            for index in 1..=text.len() {
                current[index] = previous[index - 1]
                    && (is_wildcard && token == '?' || token == text[index - 1]);
            }
        }
        previous = current;
    }
    previous[text.len()]
}

fn compare_fvals(a: &FVal, b: &FVal) -> Option<std::cmp::Ordering> {
    use std::cmp::Ordering;
    let rank = |v: &FVal| match v { FVal::Num(_) | FVal::Empty => 0, FVal::Text(_) => 1, FVal::Bool(_) => 2, FVal::Err(_) => 3 };
    match (a,b) {
        (FVal::Num(x),FVal::Num(y)) => x.partial_cmp(y),
        (FVal::Num(x),FVal::Empty) => x.partial_cmp(&0.0),
        (FVal::Empty,FVal::Num(y)) => 0.0f64.partial_cmp(y),
        (FVal::Empty,FVal::Empty) => Some(Ordering::Equal),
        (FVal::Text(x),FVal::Text(y)) => Some(x.to_lowercase().cmp(&y.to_lowercase())),
        (FVal::Empty,FVal::Text(y)) => Some(String::new().cmp(&y.to_lowercase())),
        (FVal::Text(x),FVal::Empty) => Some(x.to_lowercase().cmp(&String::new())),
        (FVal::Bool(x),FVal::Bool(y)) => Some(x.cmp(y)),
        _ => { let (ra,rb)=(rank(a),rank(b)); if ra!=rb {Some(ra.cmp(&rb))}
            else if ra==0 { let x=match a {FVal::Empty=>0.0,FVal::Num(n)=>*n,_=>0.0}; let y=match b {FVal::Empty=>0.0,FVal::Num(n)=>*n,_=>0.0}; x.partial_cmp(&y) }
            else {Some(a.as_text().to_lowercase().cmp(&b.as_text().to_lowercase()))} }
    }
}
fn cmp_vals(a: &FVal, b: &FVal, op_code: u8) -> FVal {
    if let FVal::Err(e)=a {return FVal::Err(e);}
    if let FVal::Err(e)=b {return FVal::Err(e);}
    let ord = compare_fvals(a,b);
    let Some(o) = ord else {
        return FVal::Bool(false);
    };
    let res = match op_code {
        0 => o == std::cmp::Ordering::Equal,
        1 => o != std::cmp::Ordering::Equal,
        2 => o == std::cmp::Ordering::Less,
        3 => o != std::cmp::Ordering::Greater,
        4 => o == std::cmp::Ordering::Greater,
        _ => o != std::cmp::Ordering::Less,
    };
    FVal::Bool(res)
}

/// 将计算缓存中的结果写回工作簿单元格。
fn apply_formula_results(
    workbook: &mut WorkbookData,
    coords: &[CellKey],
    cache: &HashMap<CellKey, Result<FVal, FormulaError>>,
) {
    for &(sheet_idx, r, c) in coords {
        if let Some(Ok(val)) = cache.get(&(sheet_idx, r, c)) {
            let Some(sheet) = workbook.sheets.get_mut(sheet_idx) else { continue; };
            if sheet.rows.len() <= r { sheet.rows.resize_with(r + 1, Vec::new); }
            if sheet.rows[r].len() <= c { sheet.rows[r].resize_with(c + 1, CellValue::default); }
            let style_idx = sheet.rows[r][c].style_idx;
            let (text, kind) = match val {
                FVal::Num(n) if !n.is_finite() => ("#NUM!".to_string(), CellKind::Error),
                FVal::Num(n) => (format_formula_cell_number(*n), CellKind::Number),
                FVal::Text(s) => (s.clone(), CellKind::Text),
                FVal::Bool(b) => (if *b { "TRUE" } else { "FALSE" }.to_string(), CellKind::Bool),
                FVal::Empty => (String::new(), CellKind::Empty),
                FVal::Err(e) => ((*e).to_string(), CellKind::Error),
            };
            sheet.rows[r][c] = CellValue { text, kind, style_idx, date_serial: None };
            sheet.col_count = sheet.col_count.max(c + 1);
        }
    }
}

/// 完整重建依赖图并重新计算整个工作簿。
pub fn recalculate_workbook_with_graph(
    workbook: &mut WorkbookData,
    graph: &mut FormulaDependencyGraph,
) {
    let coords: Vec<CellKey> = workbook.sheets.iter().enumerate()
        .flat_map(|(sheet_idx, sheet)| sheet.formulas.keys()
            .map(move |&(r, c)| (sheet_idx, r, c)))
        .collect();

    graph.cache.clear();
    graph.token_cache.clear();
    graph.static_dependents.clear();
    graph.static_range_dependents.clear();
    graph.static_range_index.clear();
    graph.dependents.clear();
    graph.range_dependents.clear();
    graph.range_index.clear();

    // 先按公式文本静态建图，不依赖 IF/IFERROR/IFNA 本次实际执行了哪个分支。
    for &(sheet_idx, row, col) in &coords {
        if let Some(formula) = workbook.sheets
            .get(sheet_idx)
            .and_then(|sheet| sheet.formulas.get(&(row, col)))
        {
            let expr = formula.trim().trim_start_matches('=');
            let tokenized = match graph.token_cache.get(expr) {
                Some(cached) => cached.clone(),
                None => {
                    let tokenized = tokenize(expr).map(Arc::new);
                    graph.token_cache.insert(expr.to_string(), tokenized.clone());
                    tokenized
                }
            };
            if let Ok(tokens) = tokenized {
                extract_static_dependencies(
                    workbook,
                    (sheet_idx, row, col),
                    &tokens,
                    &mut graph.static_dependents,
                    &mut graph.static_range_dependents,
                    &mut graph.static_range_index,
                );
            }
        }
    }

    graph.last_recalculated_count = coords.len();
    if coords.is_empty() {
        graph.valid = true;
        return;
    }

    let mut visiting = HashSet::new();
    {
        let FormulaDependencyGraph { cache, token_cache, dependents, range_dependents, range_index, .. } = graph;
        let mut eval = Evaluator {
            workbook,
            current_sheet_idx: 0,
            current_formula: None,
            cache,
            token_cache,
            dependents,
            range_dependents,
            range_index,
            visiting: &mut visiting,
        };
        for &(sheet_idx, r, c) in &coords {
            let _ = eval.eval_cell(sheet_idx, r, c);
        }
    }
    graph.valid = true;
    apply_formula_results(workbook, &coords, &graph.cache);
}

/// 仅重算发生变化的输入单元格所影响的公式及其下游依赖。
/// 公式内容或表格结构发生变化时，调用方必须改用完整重算以重建依赖图。
pub fn recalculate_workbook_incremental_with_kind(
    workbook: &mut WorkbookData,
    graph: &mut FormulaDependencyGraph,
    changed_sheet: usize,
    changed_row: usize,
    changed_col: usize,
    changed_kind: ChangeKind,
) {
    if changed_kind != ChangeKind::Value {
        recalculate_workbook_with_graph(workbook, graph);
        return;
    }
    if !graph.valid {
        recalculate_workbook_with_graph(workbook, graph);
        return;
    }

    // 输入单元格本身也会被 Evaluator 缓存；先移除旧值，避免下游公式读到修改前的缓存。
    graph.cache.remove(&(changed_sheet, changed_row, changed_col));

    let mut affected = HashSet::new();
    let mut pending = vec![(changed_sheet, changed_row, changed_col)];
    while let Some(key) = pending.pop() {
        // 静态依赖是主要失效依据；动态依赖作为补充，两者共同传播传递依赖。
        for dependency_map in [&graph.static_dependents, &graph.dependents] {
            if let Some(dependents) = dependency_map.get(&key) {
                for &dependent in dependents {
                    if workbook.sheets.get(dependent.0)
                        .is_some_and(|sheet| sheet.formulas.contains_key(&(dependent.1, dependent.2)))
                        && affected.insert(dependent)
                    {
                        pending.push(dependent);
                    }
                }
            }
        }
        for formula in query_range_index(&graph.static_range_index, key.0, key.1, key.2)
            .into_iter()
            .chain(query_range_index(&graph.range_index, key.0, key.1, key.2))
        {
            if workbook.sheets.get(formula.0)
                .is_some_and(|sheet| sheet.formulas.contains_key(&(formula.1, formula.2)))
                && affected.insert(formula)
            {
                pending.push(formula);
            }
        }
    }

    if affected.is_empty() {
        graph.last_recalculated_count = 0;
        return;
    }
    let mut coords: Vec<CellKey> = affected.into_iter().collect();
    coords.sort_unstable();
    graph.last_recalculated_count = coords.len();
    for key in &coords {
        graph.cache.remove(key);
    }

    let mut visiting = HashSet::new();
    {
        let FormulaDependencyGraph { cache, token_cache, dependents, range_dependents, range_index, .. } = graph;
        let mut eval = Evaluator {
            workbook,
            current_sheet_idx: 0,
            current_formula: None,
            cache,
            token_cache,
            dependents,
            range_dependents,
            range_index,
            visiting: &mut visiting,
        };
        for &(sheet_idx, r, c) in &coords {
            let _ = eval.eval_cell(sheet_idx, r, c);
        }
    }
    apply_formula_results(workbook, &coords, &graph.cache);
}

/// 兼容旧调用方：默认认为只修改了单元格值。
pub fn recalculate_workbook_incremental(
    workbook: &mut WorkbookData,
    graph: &mut FormulaDependencyGraph,
    changed_sheet: usize,
    changed_row: usize,
    changed_col: usize,
) {
    recalculate_workbook_incremental_with_kind(
        workbook, graph, changed_sheet, changed_row, changed_col, ChangeKind::Value,
    );
}

/// 兼容旧测试：不保留缓存的完整重算入口。
#[cfg(test)]
pub fn recalculate_workbook(workbook: &mut WorkbookData) {
    recalculate_workbook_with_graph(workbook, &mut FormulaDependencyGraph::default());
}


#[cfg(test)]
mod ref_error_tests {
    use super::recalculate_workbook;
    use super::wildcard_match;
    use crate::model::{CellKind, CellValue, SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn incremental_recalculation_updates_only_dependent_formula_chain() {
        use super::{recalculate_workbook_incremental, recalculate_workbook_with_graph, FormulaDependencyGraph};

        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "Sheet1");
        set_value(&mut workbook.sheets[sheet], 0, 0, "1");
        set_formula(&mut workbook.sheets[sheet], 0, 1, "=A1+1");
        set_formula(&mut workbook.sheets[sheet], 0, 2, "=B1+1");
        set_formula(&mut workbook.sheets[sheet], 0, 3, "=10+1");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[sheet].rows[0][1].text, "2");
        assert_eq!(workbook.sheets[sheet].rows[0][2].text, "3");
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "11");

        set_value(&mut workbook.sheets[sheet], 0, 0, "5");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 0, 0);

        assert_eq!(workbook.sheets[sheet].rows[0][1].text, "6");
        assert_eq!(workbook.sheets[sheet].rows[0][2].text, "7");
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "11");
        assert_eq!(graph.last_recalculated_count, 2, "only B1 and C1 should be recalculated");
    }

    #[test]
    fn incremental_recalculation_tracks_cross_sheet_range_dependencies() {
        use super::{recalculate_workbook_incremental, recalculate_workbook_with_graph, FormulaDependencyGraph};

        let mut workbook = WorkbookData::default();
        let summary = add_sheet(&mut workbook, "Summary");
        let data = add_sheet(&mut workbook, "Data Sheet");
        set_value(&mut workbook.sheets[data], 0, 0, "1");
        set_value(&mut workbook.sheets[data], 0, 1, "2");
        set_value(&mut workbook.sheets[data], 1, 0, "3");
        set_value(&mut workbook.sheets[data], 1, 1, "4");
        set_formula(
            &mut workbook.sheets[summary],
            0,
            0,
            "=SUM('Data Sheet'!A1:B2)",
        );

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "10");

        set_value(&mut workbook.sheets[data], 1, 1, "9");
        recalculate_workbook_incremental(&mut workbook, &mut graph, data, 1, 1);

        assert_eq!(workbook.sheets[summary].rows[0][0].text, "15");
        assert_eq!(graph.last_recalculated_count, 1, "only the dependent summary formula should be recalculated");
    }

    #[test]
    fn ref_error_is_evaluated_as_excel_error_value() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "Sheet1");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=#REF!");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[idx].rows[0][0].kind, CellKind::Error);
        assert_eq!(workbook.sheets[idx].rows[0][0].text, "#REF!");
    }

    #[test]
    fn ref_error_propagates_through_arithmetic() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "Sheet1");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=#REF!+1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[idx].rows[0][0].kind, CellKind::Error);
        assert_eq!(workbook.sheets[idx].rows[0][0].text, "#REF!");
    }

    #[test]
    fn evaluates_unquoted_cross_sheet_reference() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let second = add_sheet(&mut workbook, "Sheet2");
        set_value(&mut workbook.sheets[second], 0, 0, "41");
        set_formula(&mut workbook.sheets[first], 0, 0, "=Sheet2!A1+1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].text, "42");
    }

    #[test]
    fn evaluates_quoted_sheet_names_and_escaped_apostrophes() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let spaced = add_sheet(&mut workbook, "销售 数据");
        let escaped = add_sheet(&mut workbook, "客户'资料");
        set_value(&mut workbook.sheets[spaced], 2, 1, "12");
        set_value(&mut workbook.sheets[escaped], 0, 0, "30");
        set_formula(&mut workbook.sheets[first], 0, 0, "='销售 数据'!B3+'客户''资料'!A1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].text, "42");
    }

    #[test]
    fn evaluates_sum_over_cross_sheet_range() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let second = add_sheet(&mut workbook, "Sheet2");
        set_value(&mut workbook.sheets[second], 0, 0, "1");
        set_value(&mut workbook.sheets[second], 0, 1, "2");
        set_value(&mut workbook.sheets[second], 1, 0, "3");
        set_value(&mut workbook.sheets[second], 1, 1, "4");
        set_formula(&mut workbook.sheets[first], 0, 0, "=SUM(Sheet2!A1:B2)");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].text, "10");
    }

    #[test]
    fn unsupported_formula_preserves_cached_error_and_error_code_propagates() {
        let mut workbook = WorkbookData::default();
        let sheet_idx = add_sheet(&mut workbook, "S");
        {
            let sheet = &mut workbook.sheets[sheet_idx];
            set_value(sheet, 0, 0, "#N/A");
            sheet.rows[0][0].kind = CellKind::Error;
            sheet.formulas.insert((0, 0), "=UNKNOWN_FUNCTION(1)".to_string());
            set_formula(sheet, 0, 1, "=A1");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[sheet_idx];
        assert_eq!(sheet.rows[0][0].text, "#N/A");
        assert_eq!(sheet.rows[0][0].kind, CellKind::Error);
        assert_eq!(sheet.rows[0][1].text, "#N/A");
        assert_eq!(sheet.rows[0][1].kind, CellKind::Error);
    }

    #[test]
    fn date_references_use_serial_values_and_mod_matches_excel_sign_rules() {
        let mut workbook = WorkbookData::default();
        let sheet_idx = add_sheet(&mut workbook, "S");
        {
            let sheet = &mut workbook.sheets[sheet_idx];
            let mut date = CellValue::infer_from_text("2026-12-15".to_string());
            date.kind = CellKind::Date;
            date.date_serial = Some(46371.0);
            sheet.rows.resize_with(1, Vec::new);
            sheet.rows[0].resize_with(3, CellValue::default);
            sheet.rows[0][0] = date;
            set_formula(sheet, 0, 1, "A1+1");
            set_formula(sheet, 0, 2, "MOD(-3,2)");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[sheet_idx];
        assert_eq!(sheet.rows[0][1].text, "46372");
        assert_eq!(sheet.rows[0][2].text, "1");
    }

    #[test]
    fn missing_sheet_returns_ref_error() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        set_formula(&mut workbook.sheets[first], 0, 0, "=Missing!A1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].kind, CellKind::Error);
        assert_eq!(workbook.sheets[first].rows[0][0].text, "#REF!");
    }

    #[test]
    fn detects_cross_sheet_circular_references() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let second = add_sheet(&mut workbook, "Sheet2");
        set_formula(&mut workbook.sheets[first], 0, 0, "=Sheet2!A1");
        set_formula(&mut workbook.sheets[second], 0, 0, "=Sheet1!A1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].text, "#CYCLE!");
        assert_eq!(workbook.sheets[second].rows[0][0].text, "#CYCLE!");
    }
    #[test]
    fn if_and_error_handlers_evaluate_only_the_selected_branch() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=IF(1=1,10,1/0)");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=IF(1=0,UNKNOWN_FUNCTION(1),5)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=IFERROR(1/0,42)");
        set_formula(&mut workbook.sheets[idx], 0, 3, "=IFERROR(10,UNKNOWN_FUNCTION(1))");
        set_formula(&mut workbook.sheets[idx], 0, 4, "=IFNA(1/0,99)");
        set_formula(&mut workbook.sheets[idx], 0, 5, "=IFNA(NA(),99)");

        recalculate_workbook(&mut workbook);

        let sheet = &workbook.sheets[idx];
        assert_eq!(sheet.rows[0][0].text, "10");
        assert_eq!(sheet.rows[0][1].text, "5");
        assert_eq!(sheet.rows[0][2].text, "42");
        assert_eq!(sheet.rows[0][3].text, "10");
        assert_eq!(sheet.rows[0][4].text, "#DIV/0!");
        assert_eq!(sheet.rows[0][5].text, "99");
    }

    #[test]
    fn evaluates_if_aggregate_functions_with_comparison_and_wildcard_criteria() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        {
            let sheet = &mut workbook.sheets[idx];
            for (row, number, amount, label) in [
                (0, "1", "10", "apple"),
                (1, "2", "20", "apricot"),
                (2, "2", "30", "berry"),
                (3, "3", "40", "apple"),
            ] {
                set_value(sheet, row, 0, number);
                set_value(sheet, row, 1, amount);
                set_value(sheet, row, 2, label);
            }
            set_formula(sheet, 0, 3, "=SUMIF(A1:A4,\">1\",B1:B4)");
            set_formula(sheet, 1, 3, "=COUNTIF(A1:A4,2)");
            set_formula(sheet, 2, 3, "=AVERAGEIF(A1:A4,\">1\",B1:B4)");
            set_formula(sheet, 3, 3, "=SUMIFS(B1:B4,A1:A4,\">1\",C1:C4,\"a*\")");
            set_formula(sheet, 4, 3, "=COUNTIFS(A1:A4,\">=2\",C1:C4,\"a*\")");
            set_formula(sheet, 5, 3, "=AVERAGEIFS(B1:B4,A1:A4,\">1\",C1:C4,\"a*\")");
            set_formula(sheet, 6, 3, "=MAXIFS(B1:B4,A1:A4,\">1\",C1:C4,\"a*\")");
            set_formula(sheet, 7, 3, "=MINIFS(B1:B4,A1:A4,\">1\",C1:C4,\"a*\")");
            set_formula(sheet, 8, 3, "=COUNTIF(C1:C4,\"a*\")");
        }

        recalculate_workbook(&mut workbook);

        let sheet = &workbook.sheets[idx];
        assert_eq!(sheet.rows[0][3].text, "90");
        assert_eq!(sheet.rows[1][3].text, "2");
        assert_eq!(sheet.rows[2][3].text, "30");
        assert_eq!(sheet.rows[3][3].text, "60");
        assert_eq!(sheet.rows[4][3].text, "2");
        assert_eq!(sheet.rows[5][3].text, "30");
        assert_eq!(sheet.rows[6][3].text, "40");
        assert_eq!(sheet.rows[7][3].text, "20");
        assert_eq!(sheet.rows[8][3].text, "3");
    }

    #[test]
    fn evaluates_common_math_and_text_functions() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=ROUNDUP(1.231,2)");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=ROUNDDOWN(-1.239,2)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=TRUNC(-1.239,2)");
        set_formula(&mut workbook.sheets[idx], 0, 3, "=SQRT(81)");
        set_formula(&mut workbook.sheets[idx], 0, 4, "=POWER(2,8)");
        set_formula(&mut workbook.sheets[idx], 0, 5, "=LOG(1000)");
        set_formula(&mut workbook.sheets[idx], 0, 6, "=LEFT(\"Spreadsheet\",5)");
        set_formula(&mut workbook.sheets[idx], 0, 7, "=RIGHT(\"Spreadsheet\",4)");
        set_formula(&mut workbook.sheets[idx], 0, 8, "=MID(\"Spreadsheet\",6,3)");
        set_formula(&mut workbook.sheets[idx], 0, 9, "=PROPER(\"hello WORLD\")");
        set_formula(&mut workbook.sheets[idx], 0, 10, "=FIND(\"sheet\",\"Spreadsheet\")");
        set_formula(&mut workbook.sheets[idx], 0, 11, "=SUBSTITUTE(\"a-b-a\",\"a\",\"x\",2)");
        set_formula(&mut workbook.sheets[idx], 0, 12, "=ISNUMBER(123)");
        set_formula(&mut workbook.sheets[idx], 0, 13, "=ISNA(NA())");

        recalculate_workbook(&mut workbook);

        let row = &workbook.sheets[idx].rows[0];
        assert_eq!(row[0].text, "1.24");
        assert_eq!(row[1].text, "-1.23");
        assert_eq!(row[2].text, "-1.23");
        assert_eq!(row[3].text, "9");
        assert_eq!(row[4].text, "256");
        assert_eq!(row[5].text, "3");
        assert_eq!(row[6].text, "Sprea");
        assert_eq!(row[7].text, "heet");
        assert_eq!(row[8].text, "dsh");
        assert_eq!(row[9].text, "Hello World");
        assert_eq!(row[10].text, "7");
        assert_eq!(row[11].text, "a-b-x");
        assert_eq!(row[12].text, "TRUE");
        assert_eq!(row[13].text, "TRUE");
    }

    #[test]
    fn evaluates_index_match_vlookup_hlookup_and_sumproduct() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        {
            let sheet = &mut workbook.sheets[idx];
            for (row, key, amount) in [(0, "A", "10"), (1, "B", "20"), (2, "C", "30")] {
                set_value(sheet, row, 0, key);
                set_value(sheet, row, 1, amount);
            }
            set_value(sheet, 3, 0, "1");
            set_value(sheet, 3, 1, "2");
            set_value(sheet, 4, 0, "3");
            set_value(sheet, 4, 1, "4");
            set_formula(sheet, 0, 3, "=INDEX(B1:B3,2)");
            set_formula(sheet, 1, 3, "=MATCH(\"B\",A1:A3,0)");
            set_formula(sheet, 2, 3, "=VLOOKUP(\"C\",A1:B3,2,FALSE)");
            set_formula(sheet, 3, 3, "=HLOOKUP(2,A4:B5,2,FALSE)");
            set_formula(sheet, 4, 3, "=SUMPRODUCT(A4:B5)");
            set_formula(sheet, 5, 3, "=SUMPRODUCT(A4:A5,B4:B5)");
        }

        recalculate_workbook(&mut workbook);

        let sheet = &workbook.sheets[idx];
        assert_eq!(sheet.rows[0][3].text, "20");
        assert_eq!(sheet.rows[1][3].text, "2");
        assert_eq!(sheet.rows[2][3].text, "30");
        assert_eq!(sheet.rows[3][3].text, "4");
        assert_eq!(sheet.rows[4][3].text, "10");
        assert_eq!(sheet.rows[5][3].text, "14");
    }

    #[test]
    fn counta_counts_formula_empty_text_while_countblank_counts_it_as_blank() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=IF(TRUE,\"\",\"x\")");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=COUNTA(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=COUNTBLANK(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 3, "=TRIM(\"  a   b  \")");

        recalculate_workbook(&mut workbook);

        let row = &workbook.sheets[idx].rows[0];
        assert_eq!(row[0].kind, CellKind::Text);
        assert_eq!(row[1].text, "1");
        assert_eq!(row[2].text, "1");
        assert_eq!(row[3].text, "a b");
    }

    #[test]
    fn evaluates_excel_date_and_workday_functions() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=DATE(2024,2,29)");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=YEAR(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=MONTH(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 3, "=DAY(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 4, "=WEEKDAY(A1,2)");
        set_formula(&mut workbook.sheets[idx], 0, 5, "=DATE(1900,2,29)");
        set_formula(&mut workbook.sheets[idx], 0, 6, "=DATEVALUE(\"2024-02-29\")");
        set_formula(&mut workbook.sheets[idx], 0, 7, "=EOMONTH(DATE(2024,1,1),1)");
        set_formula(&mut workbook.sheets[idx], 0, 8, "=NETWORKDAYS(DATE(2024,3,1),DATE(2024,3,4))");
        set_formula(&mut workbook.sheets[idx], 0, 9, "=WORKDAY(DATE(2024,3,1),1)");
        set_formula(&mut workbook.sheets[idx], 0, 10, "=HOUR(TIME(12,30,0))");

        recalculate_workbook(&mut workbook);

        let row = &workbook.sheets[idx].rows[0];
        assert_eq!(row[0].text, "45351");
        assert_eq!(row[1].text, "2024");
        assert_eq!(row[2].text, "2");
        assert_eq!(row[3].text, "29");
        assert_eq!(row[4].text, "4");
        assert_eq!(row[5].text, "60");
        assert_eq!(row[6].text, "45351");
        assert_eq!(row[7].text, "45351");
        assert_eq!(row[8].text, "2");
        assert_eq!(row[9].text, "45355");
        assert_eq!(row[10].text, "12");
    }

    #[test]
    fn if_supports_omitted_true_and_false_arguments() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=IF(TRUE,,9)");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=IF(FALSE,9,)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=IF(FALSE,,9)");

        recalculate_workbook(&mut workbook);

        let row = &workbook.sheets[idx].rows[0];
        assert_eq!(row[0].text, "0");
        assert_eq!(row[1].text, "FALSE");
        assert_eq!(row[2].text, "9");
    }

    #[test]
    fn wildcard_criteria_support_tilde_escaped_metacharacters() {
        assert!(wildcard_match("a~*", "a*"));
        assert!(!wildcard_match("a~*", "abc"));
        assert!(wildcard_match("a?c", "abc"));
        assert!(wildcard_match("a*c", "abbbc"));
    }

}


#[cfg(test)]
mod formula_conformance_matrix_tests {
    use super::recalculate_workbook;
    use crate::model::{CellKind, SheetData, WorkbookData};

    fn new_sheet() -> (WorkbookData, usize) {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Conformance".to_string();
        workbook.sheets.push(sheet);
        (workbook, 0)
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn aggregation_functions_handle_numbers_text_and_blank_cells() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_value(sheet, 0, 0, "2");
            set_value(sheet, 1, 0, "3");
            sheet.rows[1][0].kind = CellKind::Text;
            set_value(sheet, 3, 0, "4");

            for (row, formula) in [
                (0, "=SUM(A1:A4)"),
                (1, "=AVERAGE(A1:A4)"),
                (2, "=COUNT(A1:A4)"),
                (3, "=COUNTA(A1:A4)"),
                (4, "=COUNTBLANK(A1:A4)"),
                (5, "=MIN(A1:A4)"),
                (6, "=MAX(A1:A4)"),
                (7, "=MEDIAN(A1:A4)"),
                (8, "=PRODUCT(A1:A4)"),
            ] {
                set_formula(sheet, row, 2, formula);
            }
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        let expected = ["6", "3", "2", "3", "1", "2", "4", "3", "8"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn logical_and_error_predicate_functions_cover_common_error_types() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_value(sheet, 0, 0, "#N/A");
            sheet.rows[0][0].kind = CellKind::Error;
            for (row, formula) in [
                (0, "=IFERROR(A1,7)"),
                (1, "=IFNA(A1,8)"),
                (2, "=ISERROR(A1)"),
                (3, "=ISERR(1/0)"),
                (4, "=ISNA(A1)"),
                (5, "=AND(TRUE,1,NOT(FALSE))"),
                (6, "=OR(FALSE,0,1)"),
                (7, "=NOT(0)"),
            ] {
                set_formula(sheet, row, 2, formula);
            }
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        let expected = ["7", "8", "TRUE", "TRUE", "TRUE", "TRUE", "TRUE", "TRUE"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn text_functions_support_unicode_case_and_instance_replacement() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            for (row, formula) in [
                (0, "=LEN(\"中文A\")"),
                (1, "=LEFT(\"中文A\",2)"),
                (2, "=RIGHT(\"中文A\",1)"),
                (3, "=MID(\"中文A\",2,2)"),
                (4, "=LOWER(\"AbC\")"),
                (5, "=UPPER(\"aBc\")"),
                (6, "=EXACT(\"Ab\",\"ab\")"),
                (7, "=SEARCH(\"S\",\"Spreadsheet\")"),
                (8, "=FIND(\"S\",\"Spreadsheet\")"),
                (9, "=SUBSTITUTE(\"a-b-a\",\"a\",\"x\",2)"),
                (10, "=REPLACE(\"abcdef\",2,3,\"X\")"),
                (11, "=REPT(\"ab\",3)"),
                (12, "=VALUE(\" 12.5 \")"),
            ] {
                set_formula(sheet, row, 2, formula);
            }
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        let expected = ["3", "中文", "A", "文A", "abc", "ABC", "FALSE", "1", "1", "a-b-x", "aXef", "ababab", "12.5"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn date_functions_cover_weekdays_holidays_and_serial_arithmetic() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_formula(sheet, 0, 2, "=DAYS(DATE(2024,3,10),DATE(2024,3,1))");
            set_formula(sheet, 1, 2, "=WEEKDAY(DATE(2024,3,3),2)");
            set_formula(sheet, 2, 2, "=NETWORKDAYS(DATE(2024,3,1),DATE(2024,3,8),DATE(2024,3,4))");
            set_formula(sheet, 3, 2, "=WORKDAY(DATE(2024,3,1),2,DATE(2024,3,4))");
            set_formula(sheet, 4, 2, "=TIME(25,0,0)");
            set_formula(sheet, 5, 2, "=MINUTE(TIME(12,34,56))");
            set_formula(sheet, 6, 2, "=SECOND(TIME(12,34,56))");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        // Friday + two workdays, skipping the Monday holiday, is Wednesday 2024-03-06.
        let expected = ["9", "7", "5", "45357", "0.0416666666666667", "34", "56"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn incremental_recalculation_tracks_blank_cells_inside_formula_ranges() {
        use super::{recalculate_workbook_incremental, recalculate_workbook_with_graph, FormulaDependencyGraph};
        let (mut workbook, idx) = new_sheet();
        set_value(&mut workbook.sheets[idx], 0, 0, "1");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=COUNTBLANK(A1:A5)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[idx].rows[0][1].text, "4");

        set_value(&mut workbook.sheets[idx], 2, 0, "9");
        recalculate_workbook_incremental(&mut workbook, &mut graph, idx, 2, 0);
        assert_eq!(workbook.sheets[idx].rows[0][1].text, "3");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn countblank_includes_cells_outside_the_used_range() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_value(sheet, 0, 0, "1");
            set_formula(sheet, 1, 0, "=IF(TRUE,\"\",\"x\")");
            set_formula(sheet, 0, 2, "=COUNTBLANK(A1:A10)");
            set_formula(sheet, 1, 2, "=COUNTBLANK(C5:D7)");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        assert_eq!(sheet.rows[0][2].text, "9", "A1:A10 contains one value and nine blanks");
        assert_eq!(sheet.rows[1][2].text, "6", "a range outside used cells is entirely blank");
    }

    #[test]
    fn remaining_math_text_type_and_week_functions_are_covered() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_formula(sheet, 0, 2, "=ABS(-3)");
            set_formula(sheet, 1, 2, "=INT(-3.2)");
            set_formula(sheet, 2, 2, "=ROUND(1.236,2)");
            set_formula(sheet, 3, 2, "=PI()");
            set_formula(sheet, 4, 2, "=EXP(0)");
            set_formula(sheet, 5, 2, "=LN(EXP(1))");
            set_formula(sheet, 6, 2, "=LOG10(100)");
            set_formula(sheet, 7, 2, "=SIGN(-5)");
            set_formula(sheet, 8, 2, "=CONCAT(\"a\",\"b\",1)");
            set_formula(sheet, 9, 2, "=CONCATENATE(\"x\",\"y\")");
            set_formula(sheet, 10, 2, "=ISBLANK(A20)");
            set_formula(sheet, 11, 2, "=ISTEXT(\"text\")");
            set_formula(sheet, 12, 2, "=ISLOGICAL(TRUE)");
            set_formula(sheet, 13, 2, "=WEEKNUM(DATE(2024,1,1),2)");
            set_formula(sheet, 14, 2, "=EDATE(DATE(2024,1,31),1)");
            set_formula(sheet, 15, 2, "=CONCAT(PI())");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        let expected = ["3", "-4", "1.24", "3.14159265358979", "1", "1", "2", "-1", "ab1", "xy", "TRUE", "TRUE", "TRUE", "1", "45351", "3.14159265358979"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn networkdays_and_workday_reject_invalid_excel_date_serials() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            for (row, formula) in [
                (0, "=NETWORKDAYS(-1,1)"),
                (1, "=NETWORKDAYS(1,2958466)"),
                (2, "=WORKDAY(-1,1)"),
                (3, "=WORKDAY(2958465,1)"),
                (4, "=WORKDAY(1,1000001)"),
                (5, "=NETWORKDAYS(2958465.5,2958465.75)"),
                (6, "=WORKDAY(2958465.5,0)"),
            ] {
                set_formula(sheet, row, 2, formula);
            }
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        for row in 0..5 {
            assert_eq!(sheet.rows[row][2].kind, CellKind::Error);
            assert_eq!(sheet.rows[row][2].text, "#NUM!", "invalid date should fail at C{}", row + 1);
        }
        assert_eq!(sheet.rows[5][2].text, "1", "time fractions on the final supported date remain valid");
        assert_eq!(sheet.rows[6][2].text, "2958465", "WORKDAY truncates a valid date-time serial to its date");
    }

    #[test]
    fn lookup_functions_return_not_available_for_missing_exact_matches() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_value(sheet, 0, 0, "A");
            set_value(sheet, 0, 1, "10");
            set_value(sheet, 1, 0, "B");
            set_value(sheet, 1, 1, "20");
            set_formula(sheet, 0, 3, "=VLOOKUP(\"Z\",A1:B2,2,FALSE)");
            set_formula(sheet, 1, 3, "=MATCH(\"Z\",A1:A2,0)");
            set_formula(sheet, 2, 3, "=INDEX(B1:B2,3)");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        for row in 0..2 {
            assert_eq!(sheet.rows[row][3].kind, CellKind::Error);
            assert_eq!(sheet.rows[row][3].text, "#N/A", "lookup error mismatch at D{}", row + 1);
        }
        assert_eq!(sheet.rows[2][3].kind, CellKind::Error);
        assert_eq!(sheet.rows[2][3].text, "#REF!", "INDEX out-of-range should return #REF!");
    }
}


#[cfg(test)]
mod static_dependency_tests {
    use super::{
        recalculate_workbook_incremental, recalculate_workbook_with_graph,
        recalculate_workbook, FormulaDependencyGraph,
    };
    use crate::model::{CellKind, SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_bool(sheet: &mut SheetData, row: usize, col: usize, value: bool) {
        set_value(sheet, row, col, if value { "TRUE" } else { "FALSE" });
        sheet.rows[row][col].kind = CellKind::Bool;
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn if_unselected_scalar_branch_is_a_static_dependency() {
        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "S");
        set_value(&mut workbook.sheets[sheet], 0, 0, "1");
        set_value(&mut workbook.sheets[sheet], 0, 1, "2");
        set_value(&mut workbook.sheets[sheet], 0, 2, "3");
        set_formula(&mut workbook.sheets[sheet], 0, 3, "=IF(A1>0,B1,C1)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "2");

        set_value(&mut workbook.sheets[sheet], 0, 2, "99");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 0, 2);

        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "2");
        assert_eq!(graph.last_recalculated_count, 1, "C1 must invalidate D1 although IF selected B1");
    }

    #[test]
    fn if_range_dependency_survives_both_true_and_false_branches() {
        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "S");
        set_bool(&mut workbook.sheets[sheet], 0, 0, true);
        set_value(&mut workbook.sheets[sheet], 0, 1, "1");
        set_value(&mut workbook.sheets[sheet], 1, 1, "2");
        set_value(&mut workbook.sheets[sheet], 2, 1, "3");
        set_formula(&mut workbook.sheets[sheet], 0, 3, "=IF(A1,SUM(B1:B3),0)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "6");

        set_value(&mut workbook.sheets[sheet], 1, 1, "20");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 1, 1);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "24");
        assert_eq!(graph.last_recalculated_count, 1);

        set_bool(&mut workbook.sheets[sheet], 0, 0, false);
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 0, 0);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "0");

        set_value(&mut workbook.sheets[sheet], 1, 1, "30");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 1, 1);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "0");
        assert_eq!(graph.last_recalculated_count, 1, "range dependency must remain active after switching to FALSE");
    }

    #[test]
    fn iferror_and_ifna_fallback_references_are_static_dependencies() {
        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "S");
        set_value(&mut workbook.sheets[sheet], 0, 0, "10");
        set_value(&mut workbook.sheets[sheet], 0, 1, "20");
        set_formula(&mut workbook.sheets[sheet], 0, 2, "=IFERROR(A1,B1)");
        set_formula(&mut workbook.sheets[sheet], 1, 2, "=IFNA(A2,B2)");
        set_value(&mut workbook.sheets[sheet], 1, 0, "11");
        set_value(&mut workbook.sheets[sheet], 1, 1, "21");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[sheet].rows[0][2].text, "10");
        assert_eq!(workbook.sheets[sheet].rows[1][2].text, "11");

        set_value(&mut workbook.sheets[sheet], 0, 1, "99");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 0, 1);
        assert_eq!(workbook.sheets[sheet].rows[0][2].text, "10");
        assert_eq!(graph.last_recalculated_count, 1);

        set_value(&mut workbook.sheets[sheet], 1, 1, "88");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 1, 1);
        assert_eq!(workbook.sheets[sheet].rows[1][2].text, "11");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn static_scanner_handles_absolute_cross_sheet_and_quoted_sheet_ranges() {
        let mut workbook = WorkbookData::default();
        let main = add_sheet(&mut workbook, "Main");
        let sales = add_sheet(&mut workbook, "销售 数据");
        set_value(&mut workbook.sheets[main], 0, 0, "1");
        set_value(&mut workbook.sheets[sales], 0, 0, "2");
        set_value(&mut workbook.sheets[sales], 1, 1, "3");
        set_formula(&mut workbook.sheets[main], 0, 2, "=IF(A1>0,$A$1,SUM('销售 数据'!$A$1:$B$2))");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[main].rows[0][2].text, "1");

        set_value(&mut workbook.sheets[sales], 1, 1, "30");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sales, 1, 1);
        assert_eq!(workbook.sheets[main].rows[0][2].text, "1");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn static_scanner_tracks_unquoted_qualified_single_cell_references() {
        let mut workbook = WorkbookData::default();
        let main = add_sheet(&mut workbook, "Main");
        let data = add_sheet(&mut workbook, "Sheet2");
        set_value(&mut workbook.sheets[data], 2, 1, "7");
        set_formula(&mut workbook.sheets[main], 0, 0, "=IF(FALSE,Sheet2!B3,0)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[main].rows[0][0].text, "0");

        set_value(&mut workbook.sheets[data], 2, 1, "70");
        recalculate_workbook_incremental(&mut workbook, &mut graph, data, 2, 1);
        assert_eq!(workbook.sheets[main].rows[0][0].text, "0");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn scanner_does_not_treat_log10_as_a_cell_or_referror_as_a_dependency() {
        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[sheet], 0, 0, "=LOG10(100)");
        set_formula(&mut workbook.sheets[sheet], 1, 0, "=#REF!");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let (log_row, log_col) = crate::theme::parse_excel_coord("LOG10").unwrap();
        assert!(!graph.dependents.contains_key(&(sheet, log_row, log_col)));
        assert!(graph.static_dependents.is_empty());
        assert!(graph.static_range_dependents.is_empty());
        assert!(graph.dependents.is_empty());
        assert!(graph.range_dependents.is_empty());
        assert_eq!(workbook.sheets[sheet].rows[0][0].text, "2");
    }

    #[test]
    fn incremental_and_full_recalculation_match_across_deterministic_random_changes() {
        let mut initial = WorkbookData::default();
        let sheet = add_sheet(&mut initial, "S");
        let other = add_sheet(&mut initial, "销售 数据");
        for (row, col, value) in [
            (0, 0, "1"), (0, 1, "2"), (1, 1, "3"), (2, 1, "4"),
            (0, 2, "5"), (0, 4, "6"), (0, 5, "7"), (0, 6, "8"),
        ] {
            set_value(&mut initial.sheets[sheet], row, col, value);
        }
        set_value(&mut initial.sheets[other], 0, 0, "9");
        set_formula(&mut initial.sheets[sheet], 0, 7, "=IF(A1>0,B1,C1)");
        set_formula(&mut initial.sheets[sheet], 1, 7, "=IF(A1,SUM(B1:B3),0)");
        set_formula(&mut initial.sheets[sheet], 2, 7, "=IFERROR(E1,F1)");
        set_formula(&mut initial.sheets[sheet], 3, 7, "=IFNA(G1,C1)");
        set_formula(&mut initial.sheets[sheet], 4, 7, "=IF(A1>0,'销售 数据'!$A$1,0)");
        set_formula(&mut initial.sheets[sheet], 5, 7, "=LOG10(100)+A1");

        let mut incremental = initial.clone();
        let mut full = initial;
        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut incremental, &mut graph);
        recalculate_workbook(&mut full);

        let inputs = [
            (sheet, 0, 0), (sheet, 0, 1), (sheet, 1, 1), (sheet, 2, 1),
            (sheet, 0, 2), (sheet, 0, 4), (sheet, 0, 5), (sheet, 0, 6),
            (other, 0, 0),
        ];
        let formulas = [(sheet, 0, 7), (sheet, 1, 7), (sheet, 2, 7),
            (sheet, 3, 7), (sheet, 4, 7), (sheet, 5, 7)];

        let mut seed = 0x5EED_u64;
        for _ in 0..128 {
            seed = seed.wrapping_mul(6364136223846793005).wrapping_add(1);
            let input_index = (seed as usize) % inputs.len();
            let (changed_sheet, row, col) = inputs[input_index];
            let value = ((seed >> 32) % 97 + 1).to_string();
            set_value(&mut incremental.sheets[changed_sheet], row, col, &value);
            set_value(&mut full.sheets[changed_sheet], row, col, &value);

            recalculate_workbook_incremental(
                &mut incremental, &mut graph, changed_sheet, row, col,
            );
            recalculate_workbook(&mut full);

            for &(formula_sheet, formula_row, formula_col) in &formulas {
                let actual = &incremental.sheets[formula_sheet].rows[formula_row][formula_col];
                let expected = &full.sheets[formula_sheet].rows[formula_row][formula_col];
                assert_eq!(
                    (actual.kind, actual.text.as_str()),
                    (expected.kind, expected.text.as_str()),
                    "incremental/full mismatch at ({formula_sheet},{formula_row},{formula_col}) after changing ({changed_sheet},{row},{col})"
                );
            }
        }
    }
}


#[cfg(test)]
mod formula_semantics_hardening_tests {
    use super::{
        apply_formula_results, recalculate_workbook, recalculate_workbook_incremental,
        recalculate_workbook_with_graph, tokenize, wildcard_match, FVal, FormulaDependencyGraph,
    };
    use crate::model::{CellKind, SheetData, WorkbookData};
    use std::collections::HashMap;
    use std::time::Instant;

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }
    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }
    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn compares_excel_scalar_types_in_excel_order() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=1<\"a\"");
        set_formula(&mut wb.sheets[s],0,1,"=\"a\"<TRUE");
        set_formula(&mut wb.sheets[s],0,2,"=1=\"1\"");
        recalculate_workbook(&mut wb);
        let row=&wb.sheets[s].rows[0];
        assert_eq!(row[0].text,"TRUE");
        assert_eq!(row[1].text,"TRUE");
        assert_eq!(row[2].text,"FALSE");
    }

    #[test]
    fn parses_excel_numeric_text_with_grouping_percent_and_exponent() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=\"1,000\"+1");
        set_formula(&mut wb.sheets[s],0,1,"=\"50%\"*2");
        set_formula(&mut wb.sheets[s],0,2,"=\"1e3\"+0");
        recalculate_workbook(&mut wb);
        let row=&wb.sheets[s].rows[0];
        assert_eq!(row[0].text,"1001");
        assert_eq!(row[1].text,"1");
        assert_eq!(row[2].text,"1000");
    }

    #[test]
    fn countif_can_match_error_codes_as_text_criteria() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_value(&mut wb.sheets[s],0,0,"#N/A");
        wb.sheets[s].rows[0][0].kind=CellKind::Error;
        set_value(&mut wb.sheets[s],1,0,"#DIV/0!");
        wb.sheets[s].rows[1][0].kind=CellKind::Error;
        set_formula(&mut wb.sheets[s],0,1,"=COUNTIF(A1:A2,\"#N/A\")");
        set_formula(&mut wb.sheets[s],1,1,"=COUNTIF(A1:A2,\"#DIV/0!\")");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][1].text,"1");
        assert_eq!(wb.sheets[s].rows[1][1].text,"1");
    }

    #[test]
    fn arithmetic_non_finite_results_are_error_cells() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=EXP(1000)");
        set_formula(&mut wb.sheets[s],0,1,"=1/0");
        set_formula(&mut wb.sheets[s],0,2,"=SUM(1e308,1e308)");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][0].text,"#NUM!");
        assert_eq!(wb.sheets[s].rows[0][0].kind,CellKind::Error);
        assert_eq!(wb.sheets[s].rows[0][1].text,"#DIV/0!");
        assert_eq!(wb.sheets[s].rows[0][1].kind,CellKind::Error);
        assert_eq!(wb.sheets[s].rows[0][2].text,"#NUM!");
        assert_eq!(wb.sheets[s].rows[0][2].kind,CellKind::Error);
    }

    #[test]
    fn empty_formula_result_is_written_as_empty_cell_not_numeric_zero() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        let mut cache=HashMap::new();
        cache.insert((s,0,0),Ok(FVal::Empty));
        apply_formula_results(&mut wb,&[(s,0,0)],&cache);
        assert_eq!(wb.sheets[s].rows[0][0].kind,CellKind::Empty);
        assert_eq!(wb.sheets[s].rows[0][0].text,"");
    }

    #[test]
    fn wildcard_escape_and_unicode_codepoint_matching() {
        assert!(wildcard_match("~*","*"));
        assert!(wildcard_match("~?","?"));
        assert!(wildcard_match("~~","~"));
        assert!(wildcard_match("中?","中文"));
        assert!(!wildcard_match("~*","anything"));
    }

    #[test]
    fn parser_rejects_extreme_parenthesis_nesting_without_panicking() {
        let expr=format!("{}1{}","(".repeat(10_000),")".repeat(10_000));
        assert!(tokenize(&expr).is_err());
    }

    #[test]
    fn sparse_sum_of_entire_column_visits_only_stored_cells() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_value(&mut wb.sheets[s],0,0,"1");
        set_value(&mut wb.sheets[s],1,0,"2");
        set_value(&mut wb.sheets[s],2,0,"3");
        set_formula(&mut wb.sheets[s],0,1,"=SUM(A1:A1048576)");
        let started=Instant::now();
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][1].text,"6");
        assert!(started.elapsed().as_millis()<100,"sparse SUM took {:?}",started.elapsed());
    }

    #[test]
    fn unicode_len_matches_excel_utf16_semantics_and_left_preserves_chinese() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=LEN(\"😀\")");
        set_formula(&mut wb.sheets[s],0,1,"=LEFT(\"中文测试\",2)");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][0].text,"2");
        assert_eq!(wb.sheets[s].rows[0][1].text,"中文");
    }

    #[test]
    fn numeric_text_rejects_malformed_grouping_and_currency_placement() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=\"1,,000\"+1");
        set_formula(&mut wb.sheets[s],0,1,"=\"12,34\"+1");
        set_formula(&mut wb.sheets[s],0,2,"=\"1,000$\"+1");
        set_formula(&mut wb.sheets[s],0,3,"=\"$1,000\"+1");
        recalculate_workbook(&mut wb);
        let row=&wb.sheets[s].rows[0];
        assert_eq!(row[0].text,"#VALUE!");
        assert_eq!(row[1].text,"#VALUE!");
        assert_eq!(row[2].text,"#VALUE!");
        assert_eq!(row[3].text,"1001");
    }

    #[test]
    fn absolute_reference_forms_are_resolved() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_value(&mut wb.sheets[s],0,0,"10");
        set_value(&mut wb.sheets[s],1,1,"20");
        set_value(&mut wb.sheets[s],2,2,"30");
        set_formula(&mut wb.sheets[s],3,3,"=$A$1+B$2+$C3");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[3][3].text,"60");
    }

    #[test]
    fn aggregate_error_propagates_and_iferror_handles_it() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_value(&mut wb.sheets[s],0,0,"1");
        set_value(&mut wb.sheets[s],1,0,"#N/A"); wb.sheets[s].rows[1][0].kind=CellKind::Error;
        set_value(&mut wb.sheets[s],2,0,"3");
        set_formula(&mut wb.sheets[s],0,1,"=SUM(A1:A3)");
        set_formula(&mut wb.sheets[s],1,1,"=IFERROR(SUM(A1:A3),0)");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][1].text,"#N/A");
        assert_eq!(wb.sheets[s].rows[1][1].text,"0");
    }

    #[test]
    fn common_math_and_statistics_functions_return_expected_values() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=CEILING(5.2,2)");
        set_formula(&mut wb.sheets[s],0,1,"=FLOOR(5.9,2)");
        set_formula(&mut wb.sheets[s],0,2,"=MROUND(5,2)");
        set_formula(&mut wb.sheets[s],0,3,"=GCD(12,18)");
        set_formula(&mut wb.sheets[s],0,4,"=LCM(4,6)");
        set_formula(&mut wb.sheets[s],0,5,"=FACT(5)");
        set_formula(&mut wb.sheets[s],0,6,"=COMBIN(5,2)");
        set_formula(&mut wb.sheets[s],0,7,"=PERMUT(5,2)");
        set_formula(&mut wb.sheets[s],0,8,"=EVEN(3)");
        set_formula(&mut wb.sheets[s],0,9,"=ODD(2)");
        set_formula(&mut wb.sheets[s],0,10,"=SUMSQ(3,4)");
        set_formula(&mut wb.sheets[s],0,11,"=STDEV.P(1,2,3)");
        set_formula(&mut wb.sheets[s],0,12,"=VAR.P(1,2,3)");
        set_formula(&mut wb.sheets[s],0,13,"=LARGE(A2:A4,1)");
        set_formula(&mut wb.sheets[s],0,14,"=SMALL(A2:A4,1)");
        set_formula(&mut wb.sheets[s],0,15,"=PERCENTILE.INC(A2:A4,0.5)");
        set_formula(&mut wb.sheets[s],0,16,"=QUARTILE.INC(A2:A4,2)");
        set_value(&mut wb.sheets[s],1,0,"1"); set_value(&mut wb.sheets[s],2,0,"2"); set_value(&mut wb.sheets[s],3,0,"3");
        recalculate_workbook(&mut wb);
        let row=&wb.sheets[s].rows[0];
        for (index,expected) in ["6","4","6","6","12","120","10","20","4","3","25","0.816496580927726","0.6666666666666666","3","1","2","2"].iter().enumerate() {
            let actual=row[index].text.parse::<f64>().unwrap();
            let wanted=expected.parse::<f64>().unwrap();
            assert!((actual-wanted).abs()<1e-9,"cell {index}: {actual} != {wanted}");
        }
    }

    #[test]
    fn lazy_ifs_switch_and_choose_do_not_evaluate_unselected_arguments() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=IFS(TRUE,11,UNKNOWN_FUNCTION(1),22)");
        set_formula(&mut wb.sheets[s],0,1,"=SWITCH(2,1,UNKNOWN_FUNCTION(1),2,33,UNKNOWN_FUNCTION(2))");
        set_formula(&mut wb.sheets[s],0,2,"=CHOOSE(2,UNKNOWN_FUNCTION(1),44,UNKNOWN_FUNCTION(2))");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][0].text,"11");
        assert_eq!(wb.sheets[s].rows[0][1].text,"33");
        assert_eq!(wb.sheets[s].rows[0][2].text,"44");
    }

    #[test]
    fn incremental_and_full_recalculation_match_after_deterministic_input_changes() {
        let mut incremental=WorkbookData::default(); let s=add_sheet(&mut incremental,"S");
        set_value(&mut incremental.sheets[s],0,0,"2");
        for row in 0..40 {
            let formula=if row==0 {"=A1+1".to_string()} else {format!("=B{}+{}",row,row%7+1)};
            set_formula(&mut incremental.sheets[s],row,1,&formula);
        }
        let mut full=incremental.clone();
        let mut graph=FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut incremental,&mut graph);
        set_value(&mut incremental.sheets[s],0,0,"17");
        set_value(&mut full.sheets[s],0,0,"17");
        recalculate_workbook_incremental(&mut incremental,&mut graph,s,0,0);
        recalculate_workbook(&mut full);
        for row in 0..40 {
            assert_eq!(incremental.sheets[s].rows[row][1].text,full.sheets[s].rows[row][1].text,"row {row}");
        }
    }
}


#[cfg(test)]
mod formula_change_kind_tests {
    use super::{recalculate_workbook_incremental_with_kind,recalculate_workbook_with_graph,ChangeKind,Evaluator,FVal,FormulaDependencyGraph,RangeIndex};
    use crate::model::{SheetData,WorkbookData};
    use std::collections::{HashMap, HashSet};
    fn sheet(w:&mut WorkbookData)->usize{let mut s=SheetData::default();s.name="S".into();w.sheets.push(s);0}
    fn val(s:&mut SheetData,r:usize,c:usize,v:&str){s.set_cell_text_preserve_style(r,c,v.into());}
    fn formula(s:&mut SheetData,r:usize,c:usize,v:&str){val(s,r,c,v);s.formulas.insert((r,c),v.into());}
    #[test]
    fn formula_change_forces_full_recalculation_and_dependency_rebuild(){
        let mut w=WorkbookData::default();let i=sheet(&mut w);val(&mut w.sheets[i],0,0,"1");formula(&mut w.sheets[i],0,1,"=A1+1");
        let mut g=FormulaDependencyGraph::default();recalculate_workbook_with_graph(&mut w,&mut g);
        formula(&mut w.sheets[i],0,1,"=A1+10");
        recalculate_workbook_incremental_with_kind(&mut w,&mut g,i,0,1,ChangeKind::Formula);
        assert_eq!(w.sheets[i].rows[0][1].text,"11");
        assert_eq!(g.last_recalculated_count,1);
    }
    #[test]
    fn ten_thousand_cell_dependency_chain_does_not_overflow_the_stack(){
        let mut w=WorkbookData::default();let i=sheet(&mut w);
        for row in 0..10_000 {
            let f=if row==9_999 {"=1".to_string()}else{format!("=A{}+1",row+2)};
            formula(&mut w.sheets[i],row,0,&f);
        }
        let mut g=FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut w,&mut g);
        assert!(matches!(w.sheets[i].rows[0][0].text.as_str(),"#NUM!"|"10000"));
    }

    #[test]
    fn formula_token_cache_is_shared_and_rebuilt_after_formula_changes() {
        let mut w = WorkbookData::default();
        let i = sheet(&mut w);
        formula(&mut w.sheets[i], 0, 0, "=1+1");
        formula(&mut w.sheets[i], 1, 0, "=1+1");
        let mut g = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut w, &mut g);
        assert_eq!(g.token_cache.len(), 1);
        assert!(g.token_cache.contains_key("1+1"));

        formula(&mut w.sheets[i], 0, 0, "=2+2");
        formula(&mut w.sheets[i], 1, 0, "=2+2");
        recalculate_workbook_incremental_with_kind(
            &mut w, &mut g, i, 0, 0, ChangeKind::Formula,
        );
        assert_eq!(g.token_cache.len(), 1);
        assert!(!g.token_cache.contains_key("1+1"));
        assert!(g.token_cache.contains_key("2+2"));
    }

    #[test]
    fn one_hundred_thousand_cell_dependency_chain_does_not_overflow_the_stack() {
        let mut w = WorkbookData::default();
        let i = sheet(&mut w);
        for row in 0..100_000 {
            let formula = if row == 99_999 {
                "=1".to_string()
            } else {
                format!("=A{}+1", row + 2)
            };
            w.sheets[i].formulas.insert((row, 0), formula);
        }

        // Evaluate the head directly: the workbook contains the full 100k
        // dependency chain, while the evaluator's explicit depth guard must
        // stop recursion safely before exhausting the Windows thread stack.
        let mut cache = HashMap::new();
        let mut token_cache = HashMap::new();
        let mut dependents = HashMap::new();
        let mut range_dependents = HashSet::new();
        let mut range_index = RangeIndex::new();
        let mut visiting = HashSet::new();
        let mut evaluator = Evaluator {
            workbook: &w,
            current_sheet_idx: 0,
            current_formula: None,
            cache: &mut cache,
            token_cache: &mut token_cache,
            dependents: &mut dependents,
            range_dependents: &mut range_dependents,
            range_index: &mut range_index,
            visiting: &mut visiting,
        };
        let result = evaluator.eval_cell(0, 0, 0).expect("depth limit returns a safe formula value");
        assert!(
            matches!(&result, FVal::Err("#NUM!")),
            "a 100k recursive dependency chain must stop at the explicit depth guard, got {result:?}"
        );
    }
}


#[cfg(test)]
mod extended_formula_function_tests {
    use super::recalculate_workbook;
    use crate::model::{SheetData,WorkbookData};
    fn make_sheet(w:&mut WorkbookData)->usize{let mut s=SheetData::default();s.name="S".into();w.sheets.push(s);0}
    fn val(s:&mut SheetData,r:usize,c:usize,v:&str){s.set_cell_text_preserve_style(r,c,v.into());}
    fn formula(s:&mut SheetData,r:usize,c:usize,v:&str){val(s,r,c,v);s.formulas.insert((r,c),v.into());}
    #[test]
    fn text_information_and_logical_functions_work(){
        let mut w=WorkbookData::default();let s=make_sheet(&mut w);
        formula(&mut w.sheets[s],0,0,"=TRUE()");
        formula(&mut w.sheets[s],0,1,"=FALSE()");
        formula(&mut w.sheets[s],0,2,"=TYPE(\"x\")");
        formula(&mut w.sheets[s],0,3,"=ERROR.TYPE(NA())");
        formula(&mut w.sheets[s],0,4,"=N(TRUE)");
        formula(&mut w.sheets[s],0,5,"=T(123)");
        formula(&mut w.sheets[s],0,6,"=TEXT(0.125,\"0.00%\")");
        formula(&mut w.sheets[s],0,7,"=TEXTJOIN(\"-\",TRUE,\"a\",\"\",\"b\")");
        formula(&mut w.sheets[s],0,8,"=NUMBERVALUE(\"1.234,56\",\",\",\".\")");
        formula(&mut w.sheets[s],0,9,"=CHAR(65)");
        formula(&mut w.sheets[s],0,10,"=UNICODE(\"😀\")");
        formula(&mut w.sheets[s],0,11,"=FIXED(1234.567,2,TRUE)");
        formula(&mut w.sheets[s],0,12,"=DBCS(\"ABC 123\")");
        formula(&mut w.sheets[s],0,13,"=ASC(\"ＡＢＣ　１２３\")");
        formula(&mut w.sheets[s],0,14,"=ISNONTEXT(42)");
        formula(&mut w.sheets[s],0,15,"=ISEVEN(4)");
        formula(&mut w.sheets[s],0,16,"=ISODD(5)");
        formula(&mut w.sheets[s],0,17,"=XOR(TRUE,FALSE,TRUE)");
        formula(&mut w.sheets[s],0,18,"=XOR(TRUE,FALSE,FALSE)");
        recalculate_workbook(&mut w);
        let row=&w.sheets[s].rows[0];
        let expected=["TRUE","FALSE","2","7","1","","12.50%","a-b","1234.56","A","128512","1234.57","ＡＢＣ　１２３","ABC 123","TRUE","TRUE","TRUE","FALSE","TRUE"];
        for (i,e) in expected.iter().enumerate(){assert_eq!(row[i].text,*e,"C{} mismatch",i+1);}
    }
    #[test]
    fn date_functions_and_international_weekends_work(){
        let mut w=WorkbookData::default();let s=make_sheet(&mut w);
        formula(&mut w.sheets[s],0,0,"=NETWORKDAYS.INTL(DATE(2026,1,1),DATE(2026,1,4),1)");
        formula(&mut w.sheets[s],0,1,"=TEXT(WORKDAY.INTL(DATE(2026,1,2),1,1),\"yyyy-mm-dd\")");
        formula(&mut w.sheets[s],0,2,"=DATEDIF(DATE(2020,1,1),DATE(2022,2,1),\"Y\")");
        formula(&mut w.sheets[s],0,3,"=DAYS360(DATE(2020,1,1),DATE(2020,2,1),FALSE)");
        formula(&mut w.sheets[s],0,4,"=YEARFRAC(DATE(2020,1,1),DATE(2021,1,1),3)");
        formula(&mut w.sheets[s],0,5,"=ISOWEEKNUM(DATE(2021,1,4))");
        recalculate_workbook(&mut w);
        let row=&w.sheets[s].rows[0];
        assert_eq!(row[0].text,"2");
        assert_eq!(row[1].text,"2026-01-05");
        assert_eq!(row[2].text,"2");
        assert_eq!(row[3].text,"30");
        assert!((row[4].text.parse::<f64>().unwrap()-1.002739726).abs()<1e-8);
        assert_eq!(row[5].text,"1");
    }
    #[test]
    fn xlookup_xmatch_and_lookup_handle_exact_and_approximate_matches(){
        let mut w=WorkbookData::default();let s=make_sheet(&mut w);
        for (r,key,value) in [(0,"1","one"),(1,"2","two"),(2,"3","three")] {val(&mut w.sheets[s],r,0,key);val(&mut w.sheets[s],r,1,value);}
        formula(&mut w.sheets[s],0,2,"=XLOOKUP(2,A1:A3,B1:B3,\"missing\")");
        formula(&mut w.sheets[s],1,2,"=XMATCH(3,A1:A3)");
        formula(&mut w.sheets[s],2,2,"=LOOKUP(2.5,A1:A3,B1:B3)");
        formula(&mut w.sheets[s],3,2,"=XLOOKUP(4,A1:A3,B1:B3,\"missing\")");
        recalculate_workbook(&mut w);
        assert_eq!(w.sheets[s].rows[0][2].text,"two");
        assert_eq!(w.sheets[s].rows[1][2].text,"3");
        assert_eq!(w.sheets[s].rows[2][2].text,"two");
        assert_eq!(w.sheets[s].rows[3][2].text,"missing");
    }
}


#[cfg(test)]
mod formula_diagnostic_tests {
    use super::{recalculate_workbook_with_diagnostics,FormulaDependencyGraph,FormulaError};
    use crate::model::{SheetData,WorkbookData};
    fn diagnose(formula: &str) -> FormulaError {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".into();
        sheet.set_cell_text_preserve_style(0, 0, "cached-value".into());
        sheet.formulas.insert((0, 0), formula.into());
        workbook.sheets.push(sheet);
        let mut graph = FormulaDependencyGraph::default();
        let diagnostics = recalculate_workbook_with_diagnostics(&mut workbook, &mut graph);
        assert_eq!(diagnostics.len(), 1);
        assert_eq!(workbook.sheets[0].rows[0][0].text, "cached-value");
        diagnostics[0].error.clone()
    }

    #[test]
    fn unsupported_unknown_function_is_reported_without_replacing_formula_cache() {
        assert!(matches!(
            diagnose("=UNKNOWN_FUNCTION(1)"),
            FormulaError::UnknownFunction { name } if name == "UNKNOWN_FUNCTION"
        ));
    }

    #[test]
    fn lexer_reports_the_exact_position_of_an_unsupported_character() {
        assert_eq!(
            diagnose("=SUM(1,@2)"),
            FormulaError::Lex { pos: 6, ch: '@' }
        );
    }

    #[test]
    fn unterminated_string_is_a_lexical_error() {
        assert_eq!(
            diagnose("=\"unterminated"),
            FormulaError::Lex { pos: 0, ch: '"' }
        );
    }

    #[test]
    fn parser_reports_a_missing_operand_with_its_token_position() {
        assert_eq!(
            diagnose("=1+"),
            FormulaError::Parse {
                pos: 2,
                expected: "值、引用或函数调用".to_string(),
            }
        );
    }

    #[test]
    fn indirect_r1c1_mode_is_reported_as_unsupported() {
        assert!(matches!(
            diagnose("=INDIRECT(\"R1C1\",FALSE)"),
            FormulaError::Unsupported { feature } if feature.contains("R1C1")
        ));
    }

    #[test]
    fn missing_function_closing_parenthesis_reports_parse_position() {
        assert_eq!(
            diagnose("=SUM(1"),
            FormulaError::Parse {
                pos: 3,
                expected: "右括号 ')'".to_string(),
            }
        );
    }

    #[test]
    fn unary_operator_recursion_is_rejected_before_parser_recursion() {
        let formula = format!("={}1", "-".repeat(129));
        assert!(matches!(
            diagnose(&formula),
            FormulaError::Unsupported { feature } if feature.contains("一元运算符")
        ));
    }

    #[test]
    fn power_operator_recursion_is_rejected_before_parser_recursion() {
        let formula = format!("=1{}", "^1".repeat(129));
        assert!(matches!(
            diagnose(&formula),
            FormulaError::Unsupported { feature } if feature.contains("幂运算")
        ));
    }
}


#[cfg(test)]
mod clean_float_precision_tests {
    use super::clean_float;

    #[test]
    fn preserves_f64_round_trip_precision_without_trailing_zero_noise() {
        for value in [1.234567890123, 0.000000000123456789, 123456789.12345679, -1.234567890123] {
            let rendered = clean_float(value);
            let parsed: f64 = rendered.parse().expect("clean_float must emit a parseable number");
            assert_eq!(parsed.to_bits(), value.to_bits(), "precision lost for {value}: {rendered}");
        }
        assert_eq!(clean_float(-0.0), "0");
        assert_eq!(clean_float(42.0), "42");
    }

    #[test]
    fn formula_cell_format_uses_excel_significant_precision_without_changing_cached_precision() {
        use super::format_formula_cell_number;
        assert_eq!(format_formula_cell_number(1.0 / 24.0), "0.0416666666666667");
        assert_eq!(format_formula_cell_number(std::f64::consts::PI), "3.14159265358979");
        assert_eq!(format_formula_cell_number(42.0), "42");
        assert_eq!(format_formula_cell_number(-0.0), "0");
        assert_eq!(format_formula_cell_number(1.0e-20), "0.00000000000000000001");
        assert_eq!(format_formula_cell_number(1.0e20), "100000000000000000000");
        assert_eq!(format_formula_cell_number(1.2345678901234567), "1.23456789012346");
        let precise = 1.234567890123_f64;
        assert_eq!(clean_float(precise).parse::<f64>().unwrap().to_bits(), precise.to_bits());
        assert_eq!(format_formula_cell_number(precise), "1.234567890123");
    }
}


#[cfg(test)]
mod formula_range_index_tests {
    use super::{index_range_dependency, query_range_index, RangeDependency, RangeIndex, SparseRangeIter};
    use crate::model::SheetData;

    #[test]
    fn range_index_filters_by_sheet_row_and_column() {
        let mut index = RangeIndex::new();
        let a: RangeDependency = ((0, 4, 2), 0, 1, 1, 8, 4);
        let b: RangeDependency = ((0, 5, 2), 0, 10, 0, 20, 10);
        let c: RangeDependency = ((1, 4, 2), 1, 0, 0, 20, 20);
        index_range_dependency(&mut index, a);
        index_range_dependency(&mut index, b);
        index_range_dependency(&mut index, c);

        assert_eq!(query_range_index(&index, 0, 4, 3), vec![(0, 4, 2)]);
        assert!(query_range_index(&index, 0, 9, 3).is_empty());
        assert_eq!(query_range_index(&index, 0, 12, 5), vec![(0, 5, 2)]);
        assert_eq!(query_range_index(&index, 1, 12, 5), vec![(1, 4, 2)]);
    }

    #[test]
    fn interval_tree_stores_long_ranges_in_logarithmic_nodes_and_queries_boundaries() {
        let mut index = RangeIndex::new();
        let full_sheet: RangeDependency = ((0, 0, 0), 0, 0, 0, 1_048_575, 16_383);
        let middle_rows: RangeDependency = ((0, 1, 0), 0, 250_000, 10, 750_000, 20);
        let single_row: RangeDependency = ((0, 2, 0), 0, 500_000, 0, 500_000, 100);
        index_range_dependency(&mut index, full_sheet);
        index_range_dependency(&mut index, middle_rows);
        index_range_dependency(&mut index, single_row);

        let stored_nodes: usize = index.get(&0).unwrap().values().map(Vec::len).sum();
        assert!(stored_nodes <= 42, "three ranges should use O(log N) segment nodes, got {stored_nodes}");
        assert_eq!(query_range_index(&index, 0, 0, 16_383), vec![(0, 0, 0)]);
        assert_eq!(
            query_range_index(&index, 0, 500_000, 15),
            vec![(0, 0, 0), (0, 1, 0), (0, 2, 0)],
        );
        assert_eq!(
            query_range_index(&index, 0, 750_000, 20),
            vec![(0, 0, 0), (0, 1, 0)],
        );
        assert_eq!(query_range_index(&index, 0, 750_001, 20), vec![(0, 0, 0)]);
        assert!(query_range_index(&index, 0, 1_048_576, 0).is_empty());
    }

    #[test]
    fn interval_tree_deduplicates_formula_hits_on_point_queries() {
        let mut index = RangeIndex::new();
        let formula: (usize, usize, usize) = (2, 9, 9);
        index_range_dependency(&mut index, (formula, 0, 10, 1, 100, 50));
        index_range_dependency(&mut index, (formula, 0, 20, 1, 90, 50));
        assert_eq!(query_range_index(&index, 0, 50, 25), vec![formula]);
    }

    #[test]
    fn sparse_range_iterator_clamps_full_column_end_to_stored_rows() {
        let mut sheet = SheetData::default();
        sheet.set_cell_text_preserve_style(2, 1, "kept".to_string());
        sheet.set_cell_text_preserve_style(5, 3, "also kept".to_string());

        let cells = SparseRangeIter::new(
            &sheet.rows,
            &sheet.formulas,
            (2, 0),
            (1_048_575, 16_383),
        )
        .collect::<Vec<_>>();

        assert_eq!(cells, vec![(2, 1), (5, 3)]);
    }

    #[test]
    fn sparse_range_iterator_returns_empty_when_start_is_beyond_stored_rows() {
        let mut sheet = SheetData::default();
        sheet.set_cell_text_preserve_style(1, 0, "earlier".to_string());

        let cells = SparseRangeIter::new(
            &sheet.rows,
            &sheet.formulas,
            (100_000, 0),
            (1_048_575, 16_383),
        )
        .collect::<Vec<_>>();

        assert!(cells.is_empty());
    }

    #[test]
    fn sparse_range_iterator_yields_only_stored_cells_in_bounds() {
        let mut sheet = SheetData::default();
        sheet.set_cell_text_preserve_style(0, 0, "outside-left".to_string());
        sheet.set_cell_text_preserve_style(0, 2, "inside".to_string());
        sheet.set_cell_text_preserve_style(2, 1, "inside".to_string());
        sheet.set_cell_text_preserve_style(3, 5, "outside-right".to_string());
        // A formula returning an empty value is still a non-blank cell for
        // COUNTA/ISBLANK semantics and must remain visible to the iterator.
        sheet.set_cell_text_preserve_style(1, 2, String::new());
        sheet.formulas.insert((1, 2), "=A1".to_string());

        let cells = SparseRangeIter::new(&sheet.rows, &sheet.formulas, (0, 1), (3, 3)).collect::<Vec<_>>();
        assert_eq!(cells, vec![(0, 2), (1, 2), (2, 1)]);
    }
}


#[cfg(test)]
mod address_function_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn address_supports_absolute_modes_r1c1_and_sheet_names() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Sheet 1".to_string();
        for (row, col, formula) in [
            (0, 0, "=ADDRESS(1,1)"),
            (1, 1, "=ADDRESS(3,4,4,FALSE)"),
            (2, 2, "=ADDRESS(2,3,1,FALSE)"),
            (3, 3, "=ADDRESS(1,1,1,TRUE,\"Sheet 1\")"),
            (4, 4, "=ADDRESS(1,1,4)"),
        ] {
            sheet.set_cell_text_preserve_style(row, col, formula.to_string());
            sheet.formulas.insert((row, col), formula.to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let rows = &workbook.sheets[0].rows;
        assert_eq!(rows[0][0].text, "$A$1");
        assert_eq!(rows[1][1].text, "R[1]C[2]");
        assert_eq!(rows[2][2].text, "R2C3");
        assert_eq!(rows[3][3].text, "'Sheet 1'!$A$1");
        assert_eq!(rows[4][4].text, "A1");
    }
}


#[cfg(test)]
mod reference_metadata_function_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn reference_functions_report_reference_and_range_metadata() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            (0, 0, "=1+1"),
            (0, 1, "=ISREF(A1)"),
            (0, 2, "=ISFORMULA(A1)"),
            (0, 3, "=ISFORMULA(A2)"),
            (0, 4, "=ROW(A1:B3)"),
            (0, 5, "=COLUMN(A1:B3)"),
            (0, 6, "=ROWS(A1:B3)"),
            (0, 7, "=COLUMNS(A1:B3)"),
            (1, 8, "=ROW()"),
            (1, 9, "=COLUMN()"),
            (0, 10, "=ISREF(123)"),
        ];
        for (row, col, formula) in formulas {
            sheet.set_cell_text_preserve_style(row, col, formula.to_string());
            sheet.formulas.insert((row, col), formula.to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let rows = &workbook.sheets[0].rows;
        assert_eq!(rows[0][1].text, "TRUE");
        assert_eq!(rows[0][2].text, "TRUE");
        assert_eq!(rows[0][3].text, "FALSE");
        assert_eq!(rows[0][4].text, "1");
        assert_eq!(rows[0][5].text, "1");
        assert_eq!(rows[0][6].text, "3");
        assert_eq!(rows[0][7].text, "2");
        assert_eq!(rows[1][8].text, "2");
        assert_eq!(rows[1][9].text, "10");
        assert_eq!(rows[0][10].text, "FALSE");
    }
}
#[cfg(test)]
mod text_format_compatibility_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn text_supports_common_date_time_currency_percent_and_scientific_formats() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            "=TEXT(45292,\"yyyy-mm-dd\")",
            "=TEXT(45292,\"mm/dd/yyyy\")",
            "=TEXT(0.5,\"h:mm AM/PM\")",
            "=TEXT(0.75,\"hh:mm:ss\")",
            "=TEXT(1234.5,\"$#,##0.00\")",
            "=TEXT(0.125,\"0.0%\")",
            "=TEXT(-1234.5,\"(#,##0.00)\")",
            "=TEXT(1234.5,\"0.00E+00\")",
            "=TEXT(-1234.5,\"$#,##0.00\")",
            "=TEXT(-1234.5,\"0.00E+00\")",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(0, col, (*formula).to_string());
            sheet.formulas.insert((0, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let row = &workbook.sheets[0].rows[0];
        let expected = [
            "2024-01-01",
            "01/01/2024",
            "12:00 PM",
            "18:00:00",
            "$1,234.50",
            "12.5%",
            "(1,234.50)",
            "1.23E+03",
            "-$1,234.50",
            "-1.23E+03",
        ];
        for (col, wanted) in expected.iter().enumerate() {
            assert_eq!(&row[col].text, wanted, "TEXT format result at column {col}");
        }
    }
}


#[cfg(test)]
mod whole_row_column_reference_tests {
    use super::{
        recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph,
        ChangeKind, FormulaDependencyGraph,
    };
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn whole_row_and_column_references_work_in_functions() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "1".to_string());
        sheet.set_cell_text_preserve_style(1, 0, "2".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "3".to_string());
        let formulas = [
            (0, 3, "=SUM(A:A)"),
            (2, 3, "=SUM(1:1)"),
            (3, 3, "=ROWS(A:A)"),
            (4, 3, "=COLUMNS(1:1)"),
            (5, 3, "=ISREF(A:A)"),
            (6, 3, "=ISREF(1:1)"),
            (7, 3, "=SUM(A:C)"),
            (8, 3, "=SUM(1:3)"),
        ];
        for (row, col, formula) in formulas {
            sheet.set_cell_text_preserve_style(row, col, formula.to_string());
            sheet.formulas.insert((row, col), formula.to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let rows = &workbook.sheets[0].rows;
        assert_eq!(rows[0][3].text, "3");
        assert_eq!(rows[2][3].text, "7");
        assert_eq!(rows[3][3].text, "1048576");
        assert_eq!(rows[4][3].text, "16384");
        assert_eq!(rows[5][3].text, "TRUE");
        assert_eq!(rows[6][3].text, "TRUE");
        assert_eq!(rows[7][3].text, "6");
        assert_eq!(rows[8][3].text, "16");

        workbook.sheets[0].set_cell_text_preserve_style(1, 0, "10".to_string());
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, 0, 1, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[0].rows[0][3].text, "11");
        assert_eq!(workbook.sheets[0].rows[2][3].text, "15");
        assert_eq!(workbook.sheets[0].rows[8][3].text, "40");
    }
}


#[cfg(test)]
mod array_constant_function_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn aggregate_functions_accept_rectangular_array_constants() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            "=SUM({1,2;3,4})",
            "=AVERAGE({1,2;3,4})",
            "=COUNT({1,\"x\";TRUE,4})",
            "=COUNTA({1,\"x\";TRUE,4})",
            "=SUM({1,2,3})",
            "=IF(FALSE,{1,2},0)",
            "=ROWS({1,2;3,4})",
            "=COLUMNS({1,2;3,4})",
            "=SUMPRODUCT({1,2;3,4},{1,1;1,1})",
            "=COUNTBLANK({1,\"\";TRUE,4})",
            "=TEXTJOIN(\"-\",TRUE,{\"a\",\"b\"})",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(0, col, (*formula).to_string());
            sheet.formulas.insert((0, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let row = &workbook.sheets[0].rows[0];
        let expected = ["10", "2.5", "3", "4", "6", "0", "2", "2", "10", "1", "a-b"];
        for (col, wanted) in expected.iter().enumerate() {
            assert_eq!(&row[col].text, wanted, "array constant result at column {col}");
        }
    }

    #[test]
    fn ragged_array_constants_are_rejected_with_parse_diagnostics() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formula = "=SUM({1,2;3})";
        sheet.set_cell_text_preserve_style(0, 0, formula.to_string());
        sheet.formulas.insert((0, 0), formula.to_string());
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        let diagnostics = super::recalculate_workbook_with_diagnostics(&mut workbook, &mut graph);
        assert!(diagnostics.iter().any(|diagnostic| {
            diagnostic.sheet_idx == 0
                && diagnostic.row == 0
                && diagnostic.col == 0
                && matches!(diagnostic.error, super::FormulaError::Parse { .. })
        }));
    }
}


#[cfg(test)]
mod defined_name_formula_tests {
    use super::{recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph, ChangeKind, FormulaDependencyGraph};
    use crate::model::{DefinedName, SheetData, WorkbookData};

    #[test]
    fn named_ranges_are_resolved_and_participate_in_incremental_dependencies() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "2".to_string());
        sheet.set_cell_text_preserve_style(1, 0, "3".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "=SUM(Revenue)".to_string());
        sheet.formulas.insert((0, 1), "=SUM(Revenue)".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.push(DefinedName {
            name: "Revenue".to_string(),
            formula: "S!$A$1:$A$2".to_string(),
            local_sheet_id: None,
            hidden: false,
        });

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "5");

        workbook.sheets[0].set_cell_text_preserve_style(1, 0, "10".to_string());
        recalculate_workbook_incremental_with_kind(&mut workbook, &mut graph, 0, 1, 0, ChangeKind::Value);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "12");
    }

    #[test]
    fn local_defined_name_takes_precedence_over_workbook_name() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "5".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "20".to_string());
        sheet.set_cell_text_preserve_style(0, 2, "=SUM(Rate)".to_string());
        sheet.formulas.insert((0, 2), "=SUM(Rate)".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.extend([
            DefinedName { name: "Rate".to_string(), formula: "S!$A$1".to_string(), local_sheet_id: None, hidden: false },
            DefinedName { name: "Rate".to_string(), formula: "S!$B$1".to_string(), local_sheet_id: Some(0), hidden: false },
        ]);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][2].text, "20");
    }

    #[test]
    fn literal_defined_names_work_in_scalar_expressions() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "=TaxRate*100".to_string());
        sheet.formulas.insert((0, 0), "=TaxRate*100".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.push(DefinedName {
            name: "TaxRate".to_string(),
            formula: "0.15".to_string(),
            local_sheet_id: None,
            hidden: false,
        });

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][0].text, "15");
    }
}


#[cfg(test)]
mod defined_name_lazy_dependency_tests {
    use super::{recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph, ChangeKind, FormulaDependencyGraph};
    use crate::model::{DefinedName, SheetData, WorkbookData};

    #[test]
    fn named_range_in_unselected_lazy_branch_still_invalidates_formula() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "2".to_string());
        sheet.set_cell_text_preserve_style(1, 0, "3".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "=IF(FALSE,SUM(Revenue),0)".to_string());
        sheet.formulas.insert((0, 1), "=IF(FALSE,SUM(Revenue),0)".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.push(DefinedName {
            name: "Revenue".to_string(),
            formula: "S!$A$1:$A$2".to_string(),
            local_sheet_id: None,
            hidden: false,
        });

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "0");

        workbook.sheets[0].set_cell_text_preserve_style(1, 0, "9".to_string());
        recalculate_workbook_incremental_with_kind(&mut workbook, &mut graph, 0, 1, 0, ChangeKind::Value);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "0");
        assert_eq!(graph.last_recalculated_count, 1,
            "static dependency expansion must retain named ranges in unselected IF branches");
    }
}


#[cfg(test)]
mod sumproduct_move_regression_tests {
    use super::recalculate_workbook;
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn sumproduct_preserves_array_and_scalar_broadcast_semantics() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            "=SUMPRODUCT({1,2;3,4},{1,1;1,1})",
            "=SUMPRODUCT({1,2;3,4},2)",
            "=SUMPRODUCT({1,2,3},{4,5,6})",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(0, col, (*formula).to_string());
            sheet.formulas.insert((0, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);
        recalculate_workbook(&mut workbook);
        let row = &workbook.sheets[0].rows[0];
        assert_eq!(row[0].text, "10");
        assert_eq!(row[1].text, "20");
        assert_eq!(row[2].text, "32");
    }
}


#[cfg(test)]
mod lookup_borrow_regression_tests {
    use super::recalculate_workbook;
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn lookup_and_criteria_functions_keep_results_after_borrowing_inputs() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        for (row, key, value) in [(0, "1", "one"), (1, "2", "two"), (2, "3", "three")] {
            sheet.set_cell_text_preserve_style(row, 0, key.to_string());
            sheet.set_cell_text_preserve_style(row, 1, value.to_string());
        }
        let formulas = [
            "=MATCH(2,A1:A3,0)",
            "=VLOOKUP(2,A1:B3,2,FALSE)",
            "=XLOOKUP(9,A1:A3,B1:B3,\"missing\")",
            "=SUMIF(A1:A3,\">1\")",
            "=AVERAGEIF(A1:A3,\">1\")",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(4, col, (*formula).to_string());
            sheet.formulas.insert((4, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);
        recalculate_workbook(&mut workbook);
        let row = &workbook.sheets[0].rows[4];
        let expected = ["2", "two", "missing", "5", "2.5"];
        for (col, wanted) in expected.iter().enumerate() {
            assert_eq!(row[col].text, *wanted, "lookup result at column {col}");
        }
    }
}


#[cfg(test)]
mod offset_indirect_reference_tests {
    use super::{
        recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph,
        ChangeKind, FormulaDependencyGraph,
    };
    use crate::model::{SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn offset_and_indirect_can_supply_ranges_to_aggregate_functions() {
        let mut workbook = WorkbookData::default();
        let data = add_sheet(&mut workbook, "Data");
        let other = add_sheet(&mut workbook, "Other Sheet");
        for (row, value) in ["1", "2", "3"].iter().enumerate() {
            set_value(&mut workbook.sheets[data], row, 0, value);
        }
        set_value(&mut workbook.sheets[data], 0, 1, "4");
        set_value(&mut workbook.sheets[data], 1, 1, "8");
        set_value(&mut workbook.sheets[other], 0, 0, "10");
        set_value(&mut workbook.sheets[other], 1, 0, "20");

        let formulas = [
            (0, 3, "=SUM(OFFSET(A1,1,0,2,1))", "5"),
            (1, 3, "=SUM(INDIRECT(\"A1:A3\"))", "6"),
            (2, 3, "=OFFSET(A1,1,1)", "8"),
            (3, 3, "=SUM(OFFSET(A1,0,0,2,2))", "15"),
        ];
        for (row, col, formula, _) in formulas {
            set_formula(&mut workbook.sheets[data], row, col, formula);
        }
        set_formula(&mut workbook.sheets[data], 4, 3, "=SUM(INDIRECT(\"'Other Sheet'!A1:A2\"))");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        for (row, col, _, expected) in formulas {
            assert_eq!(workbook.sheets[data].rows[row][col].text, expected);
        }
        assert_eq!(workbook.sheets[data].rows[4][3].text, "30");
    }

    #[test]
    fn dynamic_reference_dependencies_invalidate_on_value_changes() {
        let mut workbook = WorkbookData::default();
        let data = add_sheet(&mut workbook, "Data");
        set_value(&mut workbook.sheets[data], 0, 0, "1");
        set_value(&mut workbook.sheets[data], 1, 0, "2");
        set_value(&mut workbook.sheets[data], 2, 0, "3");
        set_formula(&mut workbook.sheets[data], 0, 3, "=SUM(OFFSET(A1,1,0,2,1))");
        set_formula(&mut workbook.sheets[data], 1, 3, "=SUM(INDIRECT(\"A1:A3\"))");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[data].rows[0][3].text, "5");
        assert_eq!(workbook.sheets[data].rows[1][3].text, "6");

        set_value(&mut workbook.sheets[data], 1, 0, "20");
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, data, 1, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[data].rows[0][3].text, "23");
        assert_eq!(workbook.sheets[data].rows[1][3].text, "24");
        assert_eq!(graph.last_recalculated_count, 2);
    }

    #[test]
    fn dynamic_reference_functions_return_excel_reference_errors_for_invalid_targets() {
        let mut workbook = WorkbookData::default();
        let data = add_sheet(&mut workbook, "Data");
        set_value(&mut workbook.sheets[data], 0, 0, "1");
        set_formula(&mut workbook.sheets[data], 0, 1, "=OFFSET(A1,-1,0)");
        set_formula(&mut workbook.sheets[data], 1, 1, "=INDIRECT(\"Missing!A1\")");
        set_formula(&mut workbook.sheets[data], 2, 1, "=OFFSET(A1,0,0,0,1)");

        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        assert_eq!(workbook.sheets[data].rows[0][1].text, "#REF!");
        assert_eq!(workbook.sheets[data].rows[1][1].text, "#REF!");
        assert_eq!(workbook.sheets[data].rows[2][1].text, "#VALUE!");
    }
}


#[cfg(test)]
mod dynamic_reference_metadata_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{DefinedName, SheetData, WorkbookData};

    #[test]
    fn reference_metadata_functions_preserve_dynamic_reference_identity() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "1".to_string());
        sheet.set_cell_text_preserve_style(1, 1, "2".to_string());
        sheet.set_cell_text_preserve_style(2, 1, "=1+1".to_string());
        sheet.formulas.insert((2, 1), "=1+1".to_string());
        let formulas = [
            (0, 3, "=ISREF(OFFSET(A1,1,1))", "TRUE"),
            (1, 3, "=ISREF(INDIRECT(\"A1\"))", "TRUE"),
            (2, 3, "=ROW(OFFSET(A1,1,1))", "2"),
            (3, 3, "=COLUMN(INDIRECT(\"B2\"))", "2"),
            (4, 3, "=ROWS(OFFSET(A1,0,0,2,3))", "2"),
            (5, 3, "=COLUMNS(INDIRECT(\"A1:B3\"))", "2"),
            (6, 3, "=ISFORMULA(INDIRECT(\"B3\"))", "TRUE"),
        ];
        for (row, col, formula, _) in formulas {
            sheet.set_cell_text_preserve_style(row, col, formula.to_string());
            sheet.formulas.insert((row, col), formula.to_string());
        }
        workbook.sheets.push(sheet);

        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        for (row, col, _, expected) in formulas {
            assert_eq!(workbook.sheets[0].rows[row][col].text, expected);
        }
    }

    #[test]
    fn indirect_resolves_defined_names_and_keeps_incremental_dependencies() {
        use super::{recalculate_workbook_incremental_with_kind, ChangeKind};
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "2".to_string());
        sheet.set_cell_text_preserve_style(1, 0, "3".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "=SUM(INDIRECT(\"Revenue\"))".to_string());
        sheet.formulas.insert((0, 1), "=SUM(INDIRECT(\"Revenue\"))".to_string());
        sheet.set_cell_text_preserve_style(1, 1, "=SUM(OFFSET(FirstCell,1,0))".to_string());
        sheet.formulas.insert((1, 1), "=SUM(OFFSET(FirstCell,1,0))".to_string());
        sheet.set_cell_text_preserve_style(2, 1, "=ISREF(INDIRECT(\"FirstCell\"))".to_string());
        sheet.formulas.insert((2, 1), "=ISREF(INDIRECT(\"FirstCell\"))".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.extend([
            DefinedName {
                name: "Revenue".to_string(),
                formula: "S!$A$1:$A$2".to_string(),
                local_sheet_id: None,
                hidden: false,
            },
            DefinedName {
                name: "FirstCell".to_string(),
                formula: "S!$A$1".to_string(),
                local_sheet_id: None,
                hidden: false,
            },
        ]);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "5");
        assert_eq!(workbook.sheets[0].rows[1][1].text, "3");
        assert_eq!(workbook.sheets[0].rows[2][1].text, "TRUE");
        workbook.sheets[0].set_cell_text_preserve_style(1, 0, "10".to_string());
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, 0, 1, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[0].rows[0][1].text, "12");
        assert_eq!(workbook.sheets[0].rows[1][1].text, "10");
        assert_eq!(workbook.sheets[0].rows[2][1].text, "TRUE");
        assert_eq!(graph.last_recalculated_count, 2);
    }
}


#[cfg(test)]
mod three_dimensional_reference_tests {
    use super::{
        recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph,
        ChangeKind, FormulaDependencyGraph,
    };
    use crate::model::{SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn three_dimensional_references_aggregate_across_inclusive_sheet_span() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let middle = add_sheet(&mut workbook, "Middle Data");
        let last = add_sheet(&mut workbook, "Sheet3");
        set_value(&mut workbook.sheets[first], 0, 0, "1");
        set_value(&mut workbook.sheets[middle], 0, 0, "2");
        set_value(&mut workbook.sheets[last], 0, 0, "3");
        set_value(&mut workbook.sheets[first], 1, 1, "10");
        set_value(&mut workbook.sheets[middle], 1, 1, "20");
        set_value(&mut workbook.sheets[last], 1, 1, "30");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(&mut workbook.sheets[summary], 0, 0, "=SUM(Sheet1:Sheet3!A1)");
        set_formula(&mut workbook.sheets[summary], 1, 0, "=SUM(Sheet1:Sheet3!B2)");
        set_formula(&mut workbook.sheets[summary], 2, 0, "=AVERAGE(Sheet1:Sheet3!A1)");
        set_formula(&mut workbook.sheets[summary], 3, 0, "=COUNT(Sheet1:Sheet3!A1)");
        set_formula(&mut workbook.sheets[summary], 4, 0, "=COUNTBLANK(Sheet1:Sheet3!A1:B2)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "6");
        assert_eq!(workbook.sheets[summary].rows[1][0].text, "60");
        assert_eq!(workbook.sheets[summary].rows[2][0].text, "2");
        assert_eq!(workbook.sheets[summary].rows[3][0].text, "3");
        assert_eq!(workbook.sheets[summary].rows[4][0].text, "6");
    }

    #[test]
    fn three_dimensional_dependencies_invalidate_when_middle_sheet_changes() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let middle = add_sheet(&mut workbook, "Sheet2");
        let last = add_sheet(&mut workbook, "Sheet3");
        set_value(&mut workbook.sheets[first], 0, 0, "1");
        set_value(&mut workbook.sheets[middle], 0, 0, "2");
        set_value(&mut workbook.sheets[last], 0, 0, "3");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(&mut workbook.sheets[summary], 0, 0, "=SUM(Sheet1:Sheet3!A1)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "6");

        set_value(&mut workbook.sheets[middle], 0, 0, "20");
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, middle, 0, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "24");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn three_dimensional_reference_metadata_uses_first_sheet_and_range_shape() {
        let mut workbook = WorkbookData::default();
        add_sheet(&mut workbook, "Sheet1");
        add_sheet(&mut workbook, "Sheet2");
        add_sheet(&mut workbook, "Sheet3");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(&mut workbook.sheets[summary], 0, 0, "=ISREF(Sheet1:Sheet3!A1:B2)");
        set_formula(&mut workbook.sheets[summary], 1, 0, "=ROWS(Sheet1:Sheet3!A1:B2)");
        set_formula(&mut workbook.sheets[summary], 2, 0, "=COLUMNS(Sheet1:Sheet3!A1:B2)");
        set_formula(&mut workbook.sheets[summary], 3, 0, "=ROW(Sheet1:Sheet3!A1:B2)");
        set_formula(&mut workbook.sheets[summary], 4, 0, "=COLUMN(Sheet1:Sheet3!A1:B2)");

        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "TRUE");
        assert_eq!(workbook.sheets[summary].rows[1][0].text, "2");
        assert_eq!(workbook.sheets[summary].rows[2][0].text, "2");
        assert_eq!(workbook.sheets[summary].rows[3][0].text, "1");
        assert_eq!(workbook.sheets[summary].rows[4][0].text, "1");
    }

    #[test]
    fn three_dimensional_references_enforce_materialization_limit() {
        let mut workbook = WorkbookData::default();
        add_sheet(&mut workbook, "Sheet1");
        add_sheet(&mut workbook, "Sheet2");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(&mut workbook.sheets[summary], 0, 0, "=SUM(Sheet1:Sheet2!A:A)");
        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "#NUM!");
    }
}


#[cfg(test)]
mod quoted_three_dimensional_reference_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn quoted_sheet_span_names_with_spaces_are_supported() {
        let mut workbook = WorkbookData::default();
        for (name, value) in [("First Sheet", "1"), ("Middle Data", "2"), ("Last Sheet", "3")] {
            let mut sheet = SheetData::default();
            sheet.name = name.to_string();
            sheet.set_cell_text_preserve_style(0, 0, value.to_string());
            workbook.sheets.push(sheet);
        }
        let mut summary = SheetData::default();
        summary.name = "Summary".to_string();
        summary.set_cell_text_preserve_style(0, 0, "=SUM('First Sheet:Last Sheet'!A1)".to_string());
        summary.formulas.insert((0, 0), "=SUM('First Sheet:Last Sheet'!A1)".to_string());
        workbook.sheets.push(summary);

        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        assert_eq!(workbook.sheets[3].rows[0][0].text, "6");
    }
}


#[cfg(test)]
mod static_three_dimensional_dependency_tests {
    use super::{recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph, ChangeKind, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn lazy_if_branch_registers_quoted_3d_dependencies_on_every_sheet() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "First Sheet");
        let middle = add_sheet(&mut workbook, "Middle Data");
        let last = add_sheet(&mut workbook, "Last Sheet");
        set_value(&mut workbook.sheets[first], 0, 0, "1");
        set_value(&mut workbook.sheets[middle], 0, 0, "2");
        set_value(&mut workbook.sheets[last], 0, 0, "3");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(
            &mut workbook.sheets[summary],
            0,
            0,
            "=IF(FALSE,SUM('First Sheet:Last Sheet'!A1),0)",
        );

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "0");
        assert_eq!(graph.static_range_dependents.len(), 3);
        assert!(graph.static_range_dependents.iter().any(|entry| entry.1 == first));
        assert!(graph.static_range_dependents.iter().any(|entry| entry.1 == middle));
        assert!(graph.static_range_dependents.iter().any(|entry| entry.1 == last));

        set_value(&mut workbook.sheets[middle], 0, 0, "20");
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, middle, 0, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "0");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn unquoted_3d_full_column_dependency_is_indexed_for_each_sheet() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let middle = add_sheet(&mut workbook, "Sheet2");
        let last = add_sheet(&mut workbook, "Sheet3");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(
            &mut workbook.sheets[summary],
            0,
            0,
            "=IF(FALSE,SUM(Sheet1:Sheet3!A:A),0)",
        );
        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(graph.static_range_dependents.len(), 3);
        assert!(graph.static_range_dependents.iter().all(|entry| {
            entry.2 == 0 && entry.3 == 0 && entry.4 == 1_048_575 && entry.5 == 0
        }));
        assert!([first, middle, last].iter().all(|sheet| {
            graph.static_range_dependents.iter().any(|entry| entry.1 == *sheet)
        }));
    }
}


#[cfg(test)]
mod implemented_function_registration_tests {
    use super::recalculate_workbook;
    use crate::model::{SheetData, WorkbookData};

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn implemented_statistics_math_text_and_logical_functions_are_registered() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Functions".to_string();
        for (row, (criterion, value)) in [("red", "10"), ("blue", "20"), ("red", "30")].iter().enumerate() {
            set_value(&mut sheet, row, 0, criterion);
            set_value(&mut sheet, row, 1, value);
        }
        let formulas = [
            (0, 3, "=MEDIAN(1,3,2)", "2"),
            (1, 3, "=SIGN(-5)", "-1"),
            (2, 3, "=REPT(\"ab\",3)", "ababab"),
            (3, 3, "=EXACT(\"A\",\"a\")", "FALSE"),
            (4, 3, "=MAXIFS(B1:B3,A1:A3,\"red\")", "30"),
            (5, 3, "=MINIFS(B1:B3,A1:A3,\"red\")", "10"),
            (6, 3, "=AND(TRUE,1)", "TRUE"),
            (7, 3, "=OR(FALSE,TRUE)", "TRUE"),
            (8, 3, "=NOT(TRUE)", "FALSE"),
        ];
        for (row, col, formula, _) in formulas {
            set_formula(&mut sheet, row, col, formula);
        }
        workbook.sheets.push(sheet);

        recalculate_workbook(&mut workbook);
        for (row, col, formula, expected) in formulas {
            assert_eq!(
                workbook.sheets[0].rows[row][col].text,
                expected,
                "{formula} must dispatch to its implemented evaluator"
            );
        }
    }

    #[test]
    fn implemented_date_and_time_functions_are_registered() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Dates".to_string();
        let formulas = [
            (0, 0, "=HOUR(TIME(12,30,0))", "12"),
            (1, 0, "=DAYS(DATE(2026,1,3),DATE(2026,1,1))", "2"),
            (2, 0, "=WEEKDAY(DATE(2026,1,4))", "1"),
            (3, 0, "=WEEKNUM(DATE(2026,1,4))", "2"),
            (4, 0, "=DAY(EDATE(DATE(2026,1,31),1))", "28"),
            (5, 0, "=DAY(EOMONTH(DATE(2026,1,15),1))", "28"),
        ];
        for (row, col, formula, _) in formulas {
            set_formula(&mut sheet, row, col, formula);
        }
        workbook.sheets.push(sheet);

        recalculate_workbook(&mut workbook);
        for (row, col, formula, expected) in formulas {
            assert_eq!(
                workbook.sheets[0].rows[row][col].text,
                expected,
                "{formula} must dispatch to its implemented evaluator"
            );
        }
    }
}


#[cfg(test)]
mod extended_text_format_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn text_supports_elapsed_time_locale_color_and_conditional_sections() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            "=TEXT(1.5,\"[h]:mm\")",
            "=TEXT(1.5,\"[mm]:ss\")",
            "=TEXT(1234.5,\"[Red]$#,##0.00\")",
            "=TEXT(1234.5,\"[$€-407]#,##0.00\")",
            "=TEXT(123,\"[>=100]0.0;[<100]0.00\")",
            "=TEXT(12,\"[>=100]0.0;[<100]0.00\")",
            "=TEXT(-12.5,\"0.00;[Red](0.00)\")",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(1, col, (*formula).to_string());
            sheet.formulas.insert((1, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);
        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        let row = &workbook.sheets[0].rows[1];
        let expected = ["36:00", "2160:00", "$1,234.50", "€1,234.50", "123.0", "12.00", "(12.50)"];
        for (col, wanted) in expected.iter().enumerate() {
            assert_eq!(&row[col].text, wanted, "extended TEXT format result at column {col}");
        }
    }
}

#[cfg(test)]
mod formula_operator_recursion_guard_tests {
    use super::{tokenize, FormulaError};

    #[test]
    fn unary_operator_chain_is_bounded_without_parentheses() {
        let formula = format!("{}1", "-".repeat(129));
        let error = tokenize(&formula).expect_err("129 unary operators must be rejected safely");
        assert!(matches!(error, FormulaError::Unsupported { feature } if feature.contains("一元运算符")));
    }

    #[test]
    fn power_operator_chain_is_bounded_without_parentheses() {
        let formula = format!("1{}", "^1".repeat(129));
        let error = tokenize(&formula).expect_err("129 power operators must be rejected safely");
        assert!(matches!(error, FormulaError::Unsupported { feature } if feature.contains("幂运算")));
    }
}
, '€', '£', '¥'];
    if text.chars().next().is_some_and(|ch| currency.contains(&ch)) {
        text.remove(0);
        text = text.trim_start().to_string();
    } else if text.chars().last().is_some_and(|ch| currency.contains(&ch)) {
        text.pop();
        text = text.trim_end().to_string();
    }
    if text.chars().any(|ch| currency.contains(&ch)) {
        return None;
    }

    let percent = text.ends_with('%');
    if percent {
        text.pop();
        text = text.trim_end().to_string();
        if text.ends_with('%') {
            return None;
        }
    }
    if text.is_empty() {
        return None;
    }

    // Whitespace between digits is not a valid thousands separator.
    if text.chars().any(char::is_whitespace) {
        return None;
    }

    let exponent_split = text.find(['e', 'E']);
    let (mantissa, exponent) = match exponent_split {
        Some(index) => {
            let (mantissa, suffix) = text.split_at(index);
            if suffix.len() < 2 {
                return None;
            }
            let exponent_digits = &suffix[1..];
            let digits = exponent_digits.strip_prefix('+')
                .or_else(|| exponent_digits.strip_prefix('-'))
                .unwrap_or(exponent_digits);
            if digits.is_empty() || !digits.bytes().all(|byte| byte.is_ascii_digit()) {
                return None;
            }
            (mantissa, Some(suffix))
        }
        None => (text.as_str(), None),
    };

    let unsigned = mantissa.strip_prefix('+').or_else(|| mantissa.strip_prefix('-')).unwrap_or(mantissa);
    if unsigned.is_empty() {
        return None;
    }
    let mut decimal_parts = unsigned.split('.');
    let integer = decimal_parts.next()?;
    let fractional = decimal_parts.next();
    if decimal_parts.next().is_some() {
        return None;
    }
    if let Some(frac) = fractional {
        if !frac.bytes().all(|byte| byte.is_ascii_digit()) {
            return None;
        }
    }

    if integer.contains(',') {
        let mut groups = integer.split(',');
        let first = groups.next()?;
        if first.is_empty() || first.len() > 3 || !first.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        if groups.any(|group| group.len() != 3 || !group.bytes().all(|b| b.is_ascii_digit())) {
            return None;
        }
    } else if !integer.is_empty() && !integer.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    if integer.is_empty() && fractional.is_none_or(str::is_empty) {
        return None;
    }

    let mut normalized = String::with_capacity(text.len());
    normalized.push_str(&text[..text.find(['e', 'E']).unwrap_or(text.len())].replace(',', ""));
    if let Some(exponent) = exponent {
        normalized.push_str(exponent);
    }
    let mut value = normalized.parse::<f64>().ok()?;
    if percent {
        value /= 100.0;
    }
    value.is_finite().then_some(value)
}
fn number_result(value: f64) -> FVal {
    if !value.is_finite() { FVal::Err("#NUM!") } else { FVal::Num(value) }
}
fn clean_float(f: f64) -> String {
    debug_assert!(f.is_finite(), "non-finite values must be represented by FVal::Err");
    // Internal text coercion must preserve the exact f64 value.
    if f == 0.0 {
        return "0".to_string();
    }
    f.to_string()
}

/// Preserve the formula-cell text convention while keeping the cached FVal
/// at full f64 precision. This is a presentation boundary, not a calculation
/// conversion: formula-to-formula coercion continues to use clean_float().
fn format_formula_cell_number(f: f64) -> String {
    if f == 0.0 {
        // Reuse the exact round-trip formatter for signed-zero normalization.
        return clean_float(f);
    }

    // Excel numeric cells retain about 15 significant decimal digits. Format
    // at that precision (rather than truncating to 10 decimal places), then
    // expand the exponent so the cell text remains a plain decimal string.
    let scientific = format!("{:.14e}", f);
    let (mantissa, exponent) = scientific
        .split_once('e')
        .expect("scientific formatting always includes an exponent");
    let exponent: i32 = exponent.parse().expect("formatted exponent is an integer");
    let negative = mantissa.starts_with('-');
    let unsigned = mantissa.strip_prefix('-').unwrap_or(mantissa);
    let digits: String = unsigned.chars().filter(|&ch| ch != '.').collect();
    let decimal_pos = 1 + exponent;
    let mut rendered = if decimal_pos <= 0 {
        format!("0.{}{}", "0".repeat((-decimal_pos) as usize), digits)
    } else if decimal_pos as usize >= digits.len() {
        format!("{}{}", digits, "0".repeat(decimal_pos as usize - digits.len()))
    } else {
        let split = decimal_pos as usize;
        format!("{}.{}", &digits[..split], &digits[split..])
    };

    while rendered.contains('.') && rendered.ends_with('0') {
        rendered.pop();
    }
    if rendered.ends_with('.') {
        rendered.pop();
    }
    if negative {
        rendered.insert(0, '-');
    }
    rendered
}

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Num(f64),
    Str(String),
    Ident(String),
    QuotedIdent(String),
    Bang,
    Plus,
    Minus,
    Star,
    Slash,
    Caret,
    Amp,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    LParen,
    RParen,
    LBrace,
    RBrace,
    Comma,
    Semicolon,
    Colon,
    RefError,
}

fn tokenize(expr: &str) -> Result<Vec<Tok>, FormulaError> {
    const MAX_FORMULA_BYTES: usize = 64 * 1024;
    const MAX_TOKENS: usize = 10_000;
    const MAX_PAREN_DEPTH: usize = 128;
    const MAX_OPERATOR_RECURSION_DEPTH: usize = 128;
    if expr.len() > MAX_FORMULA_BYTES {
        return Err(FormulaError::Unsupported { feature: "公式长度超过 64 KiB 限制".to_string() });
    }
    let mut tokens = Vec::new();
    let chars: Vec<char> = expr.chars().collect();
    let mut i = 0;
    let mut paren_depth = 0usize;
    let mut unary_depth = 0usize;
    let mut power_depth = 0usize;

    while i < chars.len() {
        let c = chars[i];
        if c.is_whitespace() {
            i += 1;
            continue;
        }
        match c {
            '#' if chars.get(i..i + 5).is_some_and(|s| s.iter().copied().collect::<String>().eq_ignore_ascii_case("#REF!")) => {
                tokens.push(Tok::RefError);
                i += 5;
            }
            '+' => {
                tokens.push(Tok::Plus);
                i += 1;
            }
            '-' => {
                tokens.push(Tok::Minus);
                i += 1;
            }
            '*' => {
                tokens.push(Tok::Star);
                i += 1;
            }
            '/' => {
                tokens.push(Tok::Slash);
                i += 1;
            }
            '^' => {
                tokens.push(Tok::Caret);
                i += 1;
            }
            '&' => {
                tokens.push(Tok::Amp);
                i += 1;
            }
            '(' => {
                tokens.push(Tok::LParen);
                i += 1;
            }
            ')' => {
                tokens.push(Tok::RParen);
                i += 1;
            }
            '{' => {
                tokens.push(Tok::LBrace);
                i += 1;
            }
            '}' => {
                tokens.push(Tok::RBrace);
                i += 1;
            }
            ',' => {
                tokens.push(Tok::Comma);
                i += 1;
            }
            ';' => {
                tokens.push(Tok::Semicolon);
                i += 1;
            }
            ':' => {
                tokens.push(Tok::Colon);
                i += 1;
            }
            '!' => {
                tokens.push(Tok::Bang);
                i += 1;
            }
            '\'' => {
                let quote_pos = i;
                i += 1;
                let mut name = String::new();
                let mut closed = false;
                while i < chars.len() {
                    if chars[i] == '\'' {
                        if chars.get(i + 1) == Some(&'\'') {
                            name.push('\'');
                            i += 2;
                        } else {
                            i += 1;
                            closed = true;
                            break;
                        }
                    } else {
                        name.push(chars[i]);
                        i += 1;
                    }
                }
                if !closed {
                    return Err(FormulaError::Lex { pos: quote_pos, ch: '\'' });
                }
                tokens.push(Tok::QuotedIdent(name));
            }
            '=' => {
                tokens.push(Tok::Eq);
                i += 1;
            }
            '<' => {
                if chars.get(i + 1) == Some(&'>') {
                    tokens.push(Tok::Ne);
                    i += 2;
                } else if chars.get(i + 1) == Some(&'=') {
                    tokens.push(Tok::Le);
                    i += 2;
                } else {
                    tokens.push(Tok::Lt);
                    i += 1;
                }
            }
            '>' => {
                if chars.get(i + 1) == Some(&'=') {
                    tokens.push(Tok::Ge);
                    i += 2;
                } else {
                    tokens.push(Tok::Gt);
                    i += 1;
                }
            }
            '"' => {
                let quote_pos = i;
                i += 1;
                let mut s = String::new();
                let mut closed = false;
                while i < chars.len() {
                    if chars[i] == '"' {
                        if chars.get(i + 1) == Some(&'"') {
                            s.push('"');
                            i += 2;
                            continue;
                        }
                        i += 1;
                        closed = true;
                        break;
                    }
                    s.push(chars[i]);
                    i += 1;
                }
                if !closed {
                    return Err(FormulaError::Lex { pos: quote_pos, ch: '"' });
                }
                tokens.push(Tok::Str(s));
            }
            '0'..='9' | '.' => {
                let start = i;
                while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                    i += 1;
                }
                if chars.get(i).is_some_and(|ch| *ch == 'e' || *ch == 'E') {
                    i += 1;
                    if chars.get(i).is_some_and(|ch| *ch == '+' || *ch == '-') {
                        i += 1;
                    }
                    while i < chars.len() && chars[i].is_ascii_digit() {
                        i += 1;
                    }
                }
                let s: String = chars[start..i].iter().collect();
                let n = s.parse::<f64>().map_err(|_| FormulaError::Lex { pos: start, ch: chars[start] })?;
                if !n.is_finite() {
                    return Err(FormulaError::Lex { pos: start, ch: chars[start] });
                }
                tokens.push(Tok::Num(n));
            }
            _ if c == '$' || c.is_ascii_alphabetic() || c == '_' => {
                let start = i;
                while i < chars.len()
                    && (chars[i].is_ascii_alphanumeric()
                        || chars[i] == '$'
                        || chars[i] == '_'
                        || chars[i] == '.')
                {
                    i += 1;
                }
                let s: String = chars[start..i].iter().collect();
                tokens.push(Tok::Ident(s));
            }
            _ => return Err(FormulaError::Lex { pos: i, ch: c }),
        }
        if let Some(last) = tokens.last() {
            if tokens.len() > MAX_TOKENS {
                return Err(FormulaError::Unsupported { feature: "公式 token 数超过 10,000 限制".to_string() });
            }
            let token_index = tokens.len() - 1;
            match last {
                Tok::LParen => {
                    paren_depth += 1;
                    unary_depth = 0;
                    power_depth = 0;
                    if paren_depth > MAX_PAREN_DEPTH {
                        return Err(FormulaError::Unsupported { feature: "公式括号嵌套超过 128 层限制".to_string() });
                    }
                }
                Tok::RParen => {
                    paren_depth = paren_depth.saturating_sub(1);
                    unary_depth = 0;
                    power_depth = 0;
                }
                Tok::Comma => {
                    unary_depth = 0;
                    power_depth = 0;
                }
                Tok::Plus | Tok::Minus => {
                    let unary_context = token_index == 0 || matches!(
                        tokens.get(token_index - 1),
                        Some(Tok::LParen | Tok::Comma | Tok::Plus | Tok::Minus | Tok::Star |
                            Tok::Slash | Tok::Caret | Tok::Amp | Tok::Eq | Tok::Ne | Tok::Lt |
                            Tok::Le | Tok::Gt | Tok::Ge | Tok::Colon)
                    );
                    if unary_context {
                        unary_depth += 1;
                        if unary_depth > MAX_OPERATOR_RECURSION_DEPTH {
                            return Err(FormulaError::Unsupported {
                                feature: "连续一元运算符嵌套超过 128 层限制".to_string(),
                            });
                        }
                    } else {
                        unary_depth = 0;
                        power_depth = 0;
                    }
                }
                Tok::Caret => {
                    power_depth += 1;
                    unary_depth = 0;
                    if power_depth > MAX_OPERATOR_RECURSION_DEPTH {
                        return Err(FormulaError::Unsupported {
                            feature: "连续幂运算嵌套超过 128 层限制".to_string(),
                        });
                    }
                }
                Tok::Num(_) | Tok::Str(_) | Tok::Ident(_) | Tok::QuotedIdent(_) | Tok::RefError => {
                    unary_depth = 0;
                }
                _ => {
                    unary_depth = 0;
                    power_depth = 0;
                }
            }
        }
    }
    Ok(tokens)
}

#[derive(Clone)]
enum EvalArg {
    Val(FVal),
    Array { values: Vec<FVal>, rows: usize, cols: usize },
    Range { sheet_idx: usize, start: (usize, usize), end: (usize, usize) },
}

enum EvalOutcome {
    Value(FVal),
    Unsupported(FormulaError),
}

enum RefParse {
    NotRef,
    Valid { sheet_idx: usize, row: usize, col: usize, consumed: usize },
    FullColumn { sheet_idx: usize, col: usize, consumed: usize },
    FullRow { sheet_idx: usize, row: usize, consumed: usize },
    MissingSheet { consumed: usize },
}

type CellKey = (usize, usize, usize);
type RangeDependency = (CellKey, usize, usize, usize, usize, usize);
/// Excel 最大行数；线段树叶节点与工作表行号一一对应。
const EXCEL_ROW_COUNT: usize = 1_048_576;
const RANGE_TREE_BASE: usize = 1_048_576;
type RangeIndex = HashMap<usize, HashMap<usize, Vec<RangeDependency>>>;

/// 惰性遍历范围内实际存储的单元格，不预先构造 runs/坐标数组。
/// 对稀疏区域仅保留行列游标，避免一次性分配与命中段数量成比例的临时 Vec。
type SparseRows<'a> = std::iter::Enumerate<std::slice::Iter<'a, Vec<CellValue>>>;

struct SparseRangeIter<'a> {
    rows: SparseRows<'a>,
    row_offset: usize,
    formulas: &'a HashMap<(usize, usize), String>,
    start: (usize, usize),
    end: (usize, usize),
    current: Option<(usize, &'a Vec<CellValue>, usize)>,
}

impl<'a> SparseRangeIter<'a> {
    fn new(
        rows: &'a [Vec<CellValue>],
        formulas: &'a HashMap<(usize, usize), String>,
        start: (usize, usize),
        end: (usize, usize),
    ) -> Self {
        // 直接切片定位起始行，避免 enumerate().skip(start_row) 从第 0 行线性跳过。
        // 对接近工作表底部的范围，构造迭代器保持 O(1)。
        let row_slice = if start.0 <= end.0 && start.0 < rows.len() {
            let last_row = end.0.min(rows.len() - 1);
            rows.get(start.0..=last_row).unwrap_or(&[])
        } else {
            &[]
        };
        Self {
            rows: row_slice.iter().enumerate(),
            row_offset: start.0,
            formulas,
            start,
            end,
            current: None,
        }
    }
}

impl Iterator for SparseRangeIter<'_> {
    type Item = (usize, usize);

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            if let Some((row, values, col)) = self.current {
                let last_col = self.end.1.min(values.len().saturating_sub(1));
                if !values.is_empty() && col <= last_col {
                    self.current = Some((row, values, col.saturating_add(1)));
                    if values[col].kind != CellKind::Empty
                        || self.formulas.contains_key(&(row, col))
                    {
                        return Some((row, col));
                    }
                    continue;
                }
                self.current = None;
            }

            let (relative_row, values) = self.rows.next()?;
            let row = self.row_offset + relative_row;
            self.current = Some((row, values, self.start.1));
        }
    }
}

/// 以行区间线段树索引范围依赖。每个范围仅存储在 O(log 行数) 个规范节点中。
/// 对某个变更行，只需检查从叶节点到根节点的路径，避免扫描所有起始行早于该行的范围。
fn index_range_dependency(index: &mut RangeIndex, dependency: RangeDependency) {
    let start_row = dependency.2.min(EXCEL_ROW_COUNT - 1);
    let end_row = dependency.4.min(EXCEL_ROW_COUNT - 1);
    if start_row > end_row {
        return;
    }

    let mut left = RANGE_TREE_BASE + start_row;
    let mut right = RANGE_TREE_BASE + end_row + 1;
    let nodes = index.entry(dependency.1).or_default();
    while left < right {
        if left & 1 == 1 {
            nodes.entry(left).or_default().push(dependency);
            left += 1;
        }
        if right & 1 == 1 {
            right -= 1;
            nodes.entry(right).or_default().push(dependency);
        }
        left >>= 1;
        right >>= 1;
    }
}

/// 点查询只访问线段树的一条根叶路径，再检查列区间；查询复杂度不随已登记范围总数线性增长。
fn query_range_index(index: &RangeIndex, sheet_idx: usize, row: usize, col: usize) -> Vec<CellKey> {
    if row >= EXCEL_ROW_COUNT {
        return Vec::new();
    }
    let Some(nodes) = index.get(&sheet_idx) else {
        return Vec::new();
    };

    let mut formulas = Vec::new();
    let mut node = RANGE_TREE_BASE + row;
    while node > 0 {
        if let Some(ranges) = nodes.get(&node) {
            for &(formula, _, _, start_col, _, end_col) in ranges {
                if (start_col..=end_col).contains(&col) {
                    formulas.push(formula);
                }
            }
        }
        node >>= 1;
    }
    formulas.sort_unstable();
    formulas.dedup();
    formulas
}

/// 与解析器共用的引用识别逻辑，确保静态依赖扫描和运行时求值对引用语法的理解一致。
fn parse_excel_column(coord: &str) -> Option<usize> {
    if coord.is_empty() || !coord.bytes().all(|byte| byte.is_ascii_alphabetic()) {
        return None;
    }
    let mut value = 0usize;
    for byte in coord.bytes() {
        value = value.checked_mul(26)?
            .checked_add((byte.to_ascii_uppercase() - b'A' + 1) as usize)?;
        if value > 16_384 { return None; }
    }
    (value > 0).then_some(value - 1)
}

fn parse_excel_row_token(token: &Tok) -> Option<usize> {
    match token {
        Tok::Num(value) if value.is_finite()
            && value.fract() == 0.0
            && (1.0..=1_048_576.0).contains(value) => Some(*value as usize - 1),
        _ => None,
    }
}

fn parse_reference_tokens(
    workbook: &WorkbookData,
    tokens: &[Tok],
    pos: usize,
    default_sheet: usize,
) -> RefParse {
    match (tokens.get(pos), tokens.get(pos + 1), tokens.get(pos + 2)) {
        (Some(Tok::Ident(sheet_name)) | Some(Tok::QuotedIdent(sheet_name)), Some(Tok::Bang), Some(endpoint)) => {
            let target = sheet_name.to_lowercase();
            let Some(sheet_idx) = workbook.sheets.iter()
                .position(|sheet| sheet.name.to_lowercase() == target) else {
                return RefParse::MissingSheet { consumed: 3 };
            };
            match endpoint {
                Tok::Ident(coord) => {
                    if let Some((row, col)) = parse_excel_coord(coord) {
                        RefParse::Valid { sheet_idx, row, col, consumed: 3 }
                    } else if let Some(col) = parse_excel_column(coord) {
                        RefParse::FullColumn { sheet_idx, col, consumed: 3 }
                    } else {
                        RefParse::NotRef
                    }
                }
                Tok::Num(_) => parse_excel_row_token(endpoint)
                    .map(|row| RefParse::FullRow { sheet_idx, row, consumed: 3 })
                    .unwrap_or(RefParse::NotRef),
                _ => RefParse::NotRef,
            }
        }
        (Some(Tok::Ident(coord)), _, _) => {
            if let Some((row, col)) = parse_excel_coord(coord) {
                RefParse::Valid { sheet_idx: default_sheet, row, col, consumed: 1 }
            } else if let Some(col) = parse_excel_column(coord) {
                RefParse::FullColumn { sheet_idx: default_sheet, col, consumed: 1 }
            } else {
                RefParse::NotRef
            }
        }
        (Some(endpoint @ Tok::Num(_)), _, _) => parse_excel_row_token(endpoint)
            .map(|row| RefParse::FullRow { sheet_idx: default_sheet, row, consumed: 1 })
            .unwrap_or(RefParse::NotRef),
        _ => RefParse::NotRef,
    }
}

/// 解析 Excel 3-D 引用。支持 Sheet1:Sheet3!A1、'First Sheet:Last Sheet'!A1，
/// 以及其矩形、整列和整行区域形式。返回工作表区间和端点区域。
fn parse_3d_reference_tokens(
    workbook: &WorkbookData,
    tokens: &[Tok],
    pos: usize,
) -> Option<(usize, usize, (usize, usize), (usize, usize), usize)> {
    let (first_name, last_name, endpoint_pos, prefix_consumed) =
        match tokens.get(pos) {
            Some(Tok::QuotedIdent(span)) if tokens.get(pos + 1) == Some(&Tok::Bang) => {
                let (first, last) = span.split_once(':')?;
                (first, last, pos + 2, 2)
            }
            Some(Tok::Ident(first) | Tok::QuotedIdent(first))
                if tokens.get(pos + 1) == Some(&Tok::Colon)
                    && tokens.get(pos + 3) == Some(&Tok::Bang) =>
            {
                let last = match tokens.get(pos + 2) {
                    Some(Tok::Ident(name) | Tok::QuotedIdent(name)) => name.as_str(),
                    _ => return None,
                };
                (first.as_str(), last, pos + 4, 4)
            }
            _ => return None,
        };
    let find_sheet = |name: &str| {
        workbook.sheets.iter().position(|sheet| sheet.name.eq_ignore_ascii_case(name))
    };
    let first_sheet = find_sheet(first_name)?;
    let last_sheet = find_sheet(last_name)?;
    if first_sheet > last_sheet {
        return None;
    }
    let (endpoint_sheet, first, end, consumed) =
        parse_reference_range_tokens_in_workbook(workbook, tokens, endpoint_pos, first_sheet)?;
    if endpoint_sheet != first_sheet {
        return None;
    }
    Some((
        first_sheet,
        last_sheet,
        first,
        end,
        prefix_consumed + consumed,
    ))
}

fn parse_reference_range_tokens_in_workbook(
    workbook: &WorkbookData,
    tokens: &[Tok],
    pos: usize,
    default_sheet: usize,
) -> Option<(usize, (usize, usize), (usize, usize), usize)> {
    let first = parse_reference_tokens(workbook, tokens, pos, default_sheet);
    match first {
        RefParse::Valid { sheet_idx, row, col, consumed } => {
            let mut end = (row, col);
            let mut total = consumed;
            if tokens.get(pos + consumed) == Some(&Tok::Colon) {
                match parse_reference_tokens(workbook, tokens, pos + consumed + 1, sheet_idx) {
                    RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: n }
                        if end_sheet == sheet_idx => {
                            end = (end_row, end_col);
                            total += 1 + n;
                        }
                    _ => return None,
                }
            }
            Some((sheet_idx, (row.min(end.0), col.min(end.1)),
                (row.max(end.0), col.max(end.1)), total))
        }
        RefParse::FullColumn { sheet_idx, col, consumed } => {
            if tokens.get(pos + consumed) != Some(&Tok::Colon) { return None; }
            match parse_reference_tokens(workbook, tokens, pos + consumed + 1, sheet_idx) {
                RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: n }
                    if end_sheet == sheet_idx => Some((sheet_idx, (0, col.min(end_col)),
                        (1_048_575, col.max(end_col)), consumed + 1 + n)),
                _ => None,
            }
        }
        RefParse::FullRow { sheet_idx, row, consumed } => {
            if tokens.get(pos + consumed) != Some(&Tok::Colon) { return None; }
            match parse_reference_tokens(workbook, tokens, pos + consumed + 1, sheet_idx) {
                RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: n }
                    if end_sheet == sheet_idx => Some((sheet_idx, (row.min(end_row), 0),
                        (row.max(end_row), 16_383), consumed + 1 + n)),
                _ => None,
            }
        }
        _ => None,
    }
}

/// Excel 中 LOG10 等标识符也可能符合 A1 地址的词法形状；紧跟左括号时必须视为函数名。
fn is_function_call(tokens: &[Tok], pos: usize) -> bool {
    matches!(
        (tokens.get(pos), tokens.get(pos + 1)),
        (Some(Tok::Ident(_)), Some(Tok::LParen))
    )
}

/// 扫描完整 token 流，为公式建立静态依赖。惰性分支不会执行，但其中的引用仍必须参与失效传播。
fn find_defined_name<'a>(
    workbook: &'a WorkbookData,
    current_sheet_idx: usize,
    name: &str,
) -> Option<&'a crate::model::DefinedName> {
    workbook.risk_info.defined_names.iter()
        .find(|defined| defined.local_sheet_id == Some(current_sheet_idx)
            && defined.name.eq_ignore_ascii_case(name))
        .or_else(|| workbook.risk_info.defined_names.iter()
            .find(|defined| defined.local_sheet_id.is_none()
                && defined.name.eq_ignore_ascii_case(name)))
}

fn extract_static_dependencies(
    workbook: &WorkbookData,
    formula_key: CellKey,
    tokens: &[Tok],
    dependents: &mut HashMap<CellKey, HashSet<CellKey>>,
    range_dependents: &mut HashSet<RangeDependency>,
    range_index: &mut RangeIndex,
) {
    let mut expanding_names = HashSet::new();
    extract_static_dependencies_inner(
        workbook, formula_key, tokens, dependents, range_dependents, range_index,
        &mut expanding_names, 0,
    );
}

fn extract_static_dependencies_inner(
    workbook: &WorkbookData,
    formula_key: CellKey,
    tokens: &[Tok],
    dependents: &mut HashMap<CellKey, HashSet<CellKey>>,
    range_dependents: &mut HashSet<RangeDependency>,
    range_index: &mut RangeIndex,
    expanding_names: &mut HashSet<String>,
    depth: usize,
) {
    if depth > 32 { return; }
    let mut pos = 0usize;
    while pos < tokens.len() {
        if let Some((first_sheet, last_sheet, start, end, consumed)) =
            parse_3d_reference_tokens(workbook, tokens, pos)
        {
            for sheet_idx in first_sheet..=last_sheet {
                let dependency = (formula_key, sheet_idx, start.0, start.1, end.0, end.1);
                if range_dependents.insert(dependency) {
                    index_range_dependency(range_index, dependency);
                }
            }
            pos += consumed;
            continue;
        }
        if is_function_call(tokens, pos) {
            pos += 1;
            continue;
        }
        match parse_reference_tokens(workbook, tokens, pos, formula_key.0) {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let end_pos = pos + consumed;
                if tokens.get(end_pos) == Some(&Tok::Colon) {
                    match parse_reference_tokens(workbook, tokens, end_pos + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                let start = (row.min(end_row), col.min(end_col));
                                let end = (row.max(end_row), col.max(end_col));
                                let dependency = (formula_key, sheet_idx, start.0, start.1, end.0, end.1);
                                if range_dependents.insert(dependency) { index_range_dependency(range_index, dependency); }
                                pos = end_pos + 1 + end_consumed;
                                continue;
                            }
                        _ => {}
                    }
                }
                dependents.entry((sheet_idx, row, col)).or_default().insert(formula_key);
                pos += consumed;
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                let end_pos = pos + consumed;
                if tokens.get(end_pos) == Some(&Tok::Colon) {
                    if let RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: end_consumed } =
                        parse_reference_tokens(workbook, tokens, end_pos + 1, sheet_idx) {
                        if end_sheet == sheet_idx {
                            let dependency = (formula_key, sheet_idx, 0, col.min(end_col), 1_048_575, col.max(end_col));
                            if range_dependents.insert(dependency) { index_range_dependency(range_index, dependency); }
                            pos = end_pos + 1 + end_consumed;
                            continue;
                        }
                    }
                }
                pos += consumed;
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                let end_pos = pos + consumed;
                if tokens.get(end_pos) == Some(&Tok::Colon) {
                    if let RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: end_consumed } =
                        parse_reference_tokens(workbook, tokens, end_pos + 1, sheet_idx) {
                        if end_sheet == sheet_idx {
                            let dependency = (formula_key, sheet_idx, row.min(end_row), 0, row.max(end_row), 16_383);
                            if range_dependents.insert(dependency) { index_range_dependency(range_index, dependency); }
                            pos = end_pos + 1 + end_consumed;
                            continue;
                        }
                    }
                }
                pos += consumed;
            }
            RefParse::MissingSheet { consumed } => pos += consumed,
            RefParse::NotRef => {
                if let Some(Tok::Ident(name)) = tokens.get(pos) {
                    if !is_function_call(tokens, pos) {
                        if let Some(defined) = find_defined_name(workbook, formula_key.0, name) {
                            let key = format!("{}:{}", defined.local_sheet_id.map_or_else(|| "*".to_string(), |id| id.to_string()), defined.name.to_ascii_lowercase());
                            if expanding_names.insert(key.clone()) {
                                let expr = defined.formula.trim().trim_start_matches('=');
                                if let Ok(expanded) = tokenize(expr) {
                                    extract_static_dependencies_inner(
                                        workbook, formula_key, &expanded, dependents,
                                        range_dependents, range_index, expanding_names, depth + 1,
                                    );
                                }
                                expanding_names.remove(&key);
                            }
                        }
                    }
                }
                pos += 1;
            }
        }
    }
}


/// 公式引擎对外可见的结构化诊断类型；词法、语法、函数和求值错误均通过此类型传播。
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum FormulaError {
    Lex { pos: usize, ch: char },
    Parse { pos: usize, expected: String },
    UnknownFunction { name: String },
    Unsupported { feature: String },
    Arity { name: String, expected: String, got: usize },
}
impl std::fmt::Display for FormulaError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Lex { pos, ch } => write!(f, "词法错误：位置 {pos} 的字符 {ch:?} 不受支持"),
            Self::Parse { pos, expected } => write!(f, "语法错误：位置 {pos}，预期 {expected}"),
            Self::UnknownFunction { name } => write!(f, "未知函数：{name}"),
            Self::Unsupported { feature } => write!(f, "暂不支持：{feature}"),
            Self::Arity { name, expected, got } => write!(f, "函数 {name} 参数数量错误：预期 {expected}，实际 {got}"),
        }
    }
}
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct FormulaDiagnostic {
    pub sheet_idx: usize,
    pub row: usize,
    pub col: usize,
    pub error: FormulaError,
}

fn is_known_function_name(name: &str) -> bool {
    matches!(name,
        "IF"|"IFERROR"|"IFNA"|"IFS"|"SWITCH"|"CHOOSE"|"SUM"|"AVERAGE"|"COUNT"|"COUNTA"|"COUNTBLANK"|
        "MIN"|"MAX"|"MAXIFS"|"MINIFS"|"MEDIAN"|"PRODUCT"|"SUMIF"|"SUMIFS"|"COUNTIF"|"COUNTIFS"|"AVERAGEIF"|"AVERAGEIFS"|"SUMPRODUCT"|
        "ABS"|"SQRT"|"EXP"|"LN"|"LOG"|"LOG10"|"POWER"|"MOD"|"PI"|"INT"|"SIGN"|"ROUND"|"ROUNDUP"|"ROUNDDOWN"|
        "TRUNC"|"CEILING"|"FLOOR"|"MROUND"|"GCD"|"LCM"|"FACT"|"COMBIN"|"PERMUT"|"EVEN"|"ODD"|"SUMSQ"|
        "RAND"|"RANDBETWEEN"|"STDEV.S"|"STDEV.P"|"VAR.S"|"VAR.P"|"LARGE"|"SMALL"|"RANK.EQ"|
        "PERCENTILE.INC"|"QUARTILE.INC"|"AVERAGEA"|"SUBTOTAL"|"XLOOKUP"|"XMATCH"|"LOOKUP"|"INDEX"|"MATCH"|
        "VLOOKUP"|"HLOOKUP"|"DATE"|"DATEVALUE"|"YEAR"|"MONTH"|"DAY"|"HOUR"|"MINUTE"|"SECOND"|"TODAY"|"NOW"|
        "DATEDIF"|"DAYS"|"DAYS360"|"YEARFRAC"|"TIME"|"WEEKDAY"|"WEEKNUM"|"EDATE"|"EOMONTH"|"ISOWEEKNUM"|"NETWORKDAYS"|"WORKDAY"|"NETWORKDAYS.INTL"|"WORKDAY.INTL"|
        "LEN"|"LEFT"|"RIGHT"|"MID"|"FIND"|"SEARCH"|"SUBSTITUTE"|"REPLACE"|"REPT"|"EXACT"|"UPPER"|"LOWER"|"PROPER"|"TRIM"|
        "CLEAN"|"CONCAT"|"CONCATENATE"|"TEXT"|"TEXTJOIN"|"VALUE"|"NUMBERVALUE"|"CHAR"|"CODE"|"UNICHAR"|
        "UNICODE"|"FIXED"|"ASC"|"DBCS"|"ISERROR"|"ISERR"|"ISNA"|"ISBLANK"|"ISNUMBER"|"ISTEXT"|"ISLOGICAL"|
        "ISNONTEXT"|"ISEVEN"|"ISODD"|"ISREF"|"ISFORMULA"|"ROW"|"COLUMN"|"ROWS"|"COLUMNS"|
        "OFFSET"|"INDIRECT"|"ADDRESS"|"AND"|"OR"|"NOT"|"XOR"|"TYPE"|"ERROR.TYPE"|"N"|"T"|"NA"|"TRUE"|"FALSE")
}

/// 完整重算并返回未计算公式的诊断。Unsupported 公式仍保留原缓存单元格，不会被错误文本覆盖。
pub fn recalculate_workbook_with_diagnostics(
    workbook: &mut WorkbookData,
    graph: &mut FormulaDependencyGraph,
) -> Vec<FormulaDiagnostic> {
    recalculate_workbook_with_graph(workbook,graph);
    let mut diagnostics=Vec::new();
    for (key, result) in &graph.cache {
        if let Err(error) = result {
            diagnostics.push(FormulaDiagnostic {
                sheet_idx: key.0,
                row: key.1,
                col: key.2,
                error: error.clone(),
            });
        }
    }
    diagnostics.sort_by_key(|d|(d.sheet_idx,d.row,d.col));
    diagnostics
}

/// 增量重算的变更类型。公式文本或工作表结构变化时必须重建依赖图。
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ChangeKind { Value, Formula, Structure }

/// 公式依赖图与公式结果缓存。输入单元格变化时，只失效并重算其传递依赖公式。
#[derive(Default)]
pub struct FormulaDependencyGraph {
    /// 静态依赖：由完整公式 token 流提取，覆盖惰性分支。
    static_dependents: HashMap<CellKey, HashSet<CellKey>>,
    static_range_dependents: HashSet<RangeDependency>,
    static_range_index: RangeIndex,
    /// 动态依赖：由实际求值过程补充，兼容静态扫描未覆盖的表达式形态。
    dependents: HashMap<CellKey, HashSet<CellKey>>,
    range_dependents: HashSet<RangeDependency>,
    range_index: RangeIndex,
    cache: HashMap<CellKey, Result<FVal, FormulaError>>,
    /// Formula-text keyed token cache shared by static dependency scanning and evaluation.
    token_cache: HashMap<String, Result<Arc<Vec<Tok>>, FormulaError>>,
    valid: bool,
    last_recalculated_count: usize,
}

struct Evaluator<'a> {
    workbook: &'a WorkbookData,
    current_sheet_idx: usize,
    current_formula: Option<CellKey>,
    cache: &'a mut HashMap<CellKey, Result<FVal, FormulaError>>,
    token_cache: &'a mut HashMap<String, Result<Arc<Vec<Tok>>, FormulaError>>,
    dependents: &'a mut HashMap<CellKey, HashSet<CellKey>>,
    range_dependents: &'a mut HashSet<RangeDependency>,
    range_index: &'a mut RangeIndex,
    visiting: &'a mut HashSet<CellKey>,
}

impl<'a> Evaluator<'a> {
    fn parse_reference_at(&self, tokens: &[Tok], pos: usize, default_sheet: usize) -> RefParse {
        parse_reference_tokens(self.workbook, tokens, pos, default_sheet)
    }

    fn eval_cell(&mut self, sheet_idx: usize, r: usize, c: usize) -> Result<FVal, FormulaError> {
        let key = (sheet_idx, r, c);
        if let Some(parent) = self.current_formula {
            if parent != key {
                self.dependents.entry(key).or_default().insert(parent);
            }
        }
        if let Some(cached) = self.cache.get(&key) {
            return cached.clone();
        }
        let Some(sheet) = self.workbook.sheets.get(sheet_idx) else {
            return Ok(FVal::Err("#REF!"));
        };
        if let Some(formula) = sheet.formulas.get(&(r, c)).cloned() {
            if self.visiting.contains(&key) { return Ok(FVal::Err("#CYCLE!")); }
            // Windows 测试线程栈较小；保守限制为 64 层，避免深链在保护触发前耗尽栈。
            if self.visiting.len() >= 64 { return Ok(FVal::Err("#NUM!")); }
            self.visiting.insert(key);
            let previous_sheet = self.current_sheet_idx;
            let previous_formula = self.current_formula;
            self.current_sheet_idx = sheet_idx;
            self.current_formula = Some(key);
            let res = self.eval_formula_str(&formula);
            self.current_sheet_idx = previous_sheet;
            self.current_formula = previous_formula;
            self.visiting.remove(&key);
            match res {
                EvalOutcome::Value(v) => {
                    self.cache.insert(key, Ok(v.clone()));
                    Ok(v)
                }
                EvalOutcome::Unsupported(error) => {
                    // 不可解码公式必须保留 Calamine 提供的原始缓存单元格，
                    // 同时把真实解析错误保存在缓存中供诊断 API 直接返回。
                    self.cache.insert(key, Err(error.clone()));
                    Err(error)
                }
            }
        } else {
            Ok(self.raw_cell_to_fval(sheet_idx, r, c))
        }
    }

    fn raw_cell_to_fval(&self, sheet_idx: usize, r: usize, c: usize) -> FVal {
        let Some(cell) = self.workbook.sheets.get(sheet_idx).and_then(|sheet| sheet.rows.get(r)).and_then(|rw| rw.get(c)) else {
            return FVal::Empty;
        };
        match cell.kind {
            CellKind::Empty => FVal::Empty,
            CellKind::Number => match cell.text.trim().parse::<f64>() {
                Ok(n) if n.is_finite() => FVal::Num(n),
                Ok(_) => FVal::Err("#NUM!"),
                Err(_) => FVal::Text(cell.text.clone()),
            },
            CellKind::Bool => FVal::Bool(cell.text.eq_ignore_ascii_case("true")),
            CellKind::Error => FVal::Err(match cell.text.as_str() {
                "#NULL!" => "#NULL!",
                "#DIV/0!" => "#DIV/0!",
                "#VALUE!" => "#VALUE!",
                "#REF!" => "#REF!",
                "#NAME?" => "#NAME?",
                "#NUM!" => "#NUM!",
                "#N/A" => "#N/A",
                "#SPILL!" => "#SPILL!",
                "#CALC!" => "#CALC!",
                "#FIELD!" => "#FIELD!",
                "#BLOCKED!" => "#BLOCKED!",
                "#GETTING_DATA" => "#GETTING_DATA",
                _ => "#VALUE!",
            }),
            CellKind::Text => FVal::Text(cell.text.clone()),
            CellKind::Date => cell.date_serial
                .map(FVal::Num)
                .unwrap_or_else(|| {
                    if cell.text.is_empty() { FVal::Empty } else { FVal::Text(cell.text.clone()) }
                }),
        }
    }

    fn eval_formula_str(&mut self, formula: &str) -> EvalOutcome {
        let expr = formula.trim().trim_start_matches('=');
        let tokenized = match self.token_cache.get(expr) {
            Some(cached) => cached.clone(),
            None => {
                let tokenized = tokenize(expr).map(Arc::new);
                self.token_cache.insert(expr.to_string(), tokenized.clone());
                tokenized
            }
        };
        let tokens = match tokenized {
            Ok(tokens) => tokens,
            Err(error) => return EvalOutcome::Unsupported(error),
        };
        if tokens.is_empty() {
            return EvalOutcome::Value(FVal::Empty);
        }
        let mut pos = 0usize;
        match self.parse_cmp(&tokens, &mut pos) {
            Ok(v) if pos == tokens.len() => EvalOutcome::Value(v),
            Ok(_) => EvalOutcome::Unsupported(FormulaError::Parse {
                pos,
                expected: "公式结束".to_string(),
            }),
            Err(error) => EvalOutcome::Unsupported(error),
        }
    }

    fn parse_cmp(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let mut left = self.parse_concat(t, p)?;
        while let Some(op) = t.get(*p) {
            let op_code = match op {
                Tok::Eq => 0,
                Tok::Ne => 1,
                Tok::Lt => 2,
                Tok::Le => 3,
                Tok::Gt => 4,
                Tok::Ge => 5,
                _ => break,
            };
            *p += 1;
            let right = self.parse_concat(t, p)?;
            left = cmp_vals(&left, &right, op_code);
        }
        Ok(left)
    }

    fn parse_concat(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let mut left = self.parse_add_sub(t, p)?;
        while t.get(*p) == Some(&Tok::Amp) {
            *p += 1;
            let right = self.parse_add_sub(t, p)?;
            if let FVal::Err(e) = left {
                left = FVal::Err(e);
            } else if let FVal::Err(e) = right {
                left = FVal::Err(e);
            } else {
                left = FVal::Text(format!("{}{}", left.as_text(), right.as_text()));
            }
        }
        Ok(left)
    }

    fn parse_add_sub(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let mut left = self.parse_mul_div(t, p)?;
        while let Some(op) = t.get(*p) {
            let is_add = match op {
                Tok::Plus => true,
                Tok::Minus => false,
                _ => break,
            };
            *p += 1;
            let right = self.parse_mul_div(t, p)?;
            left = match (left.as_num(), right.as_num()) {
                (Ok(a), Ok(b)) => number_result(if is_add { a + b } else { a - b }),
                (Err(e), _) | (_, Err(e)) => FVal::Err(e),
            };
        }
        Ok(left)
    }

    fn parse_mul_div(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let mut left = self.parse_pow(t, p)?;
        while let Some(op) = t.get(*p) {
            let is_mul = match op {
                Tok::Star => true,
                Tok::Slash => false,
                _ => break,
            };
            *p += 1;
            let right = self.parse_pow(t, p)?;
            left = match (left.as_num(), right.as_num()) {
                (Ok(a), Ok(b)) => {
                    if is_mul { number_result(a * b) }
                    else if b == 0.0 { FVal::Err("#DIV/0!") }
                    else { number_result(a / b) }
                }
                (Err(e), _) | (_, Err(e)) => FVal::Err(e),
            };
        }
        Ok(left)
    }

    fn parse_pow(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let left = self.parse_unary(t, p)?;
        if t.get(*p) == Some(&Tok::Caret) {
            *p += 1;
            let right = self.parse_pow(t, p)?;
            return match (left.as_num(), right.as_num()) {
                (Ok(a), Ok(b)) => Ok(number_result(a.powf(b))),
                (Err(e), _) | (_, Err(e)) => Ok(FVal::Err(e)),
            };
        }
        Ok(left)
    }

    fn parse_unary(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        match t.get(*p) {
            Some(Tok::Plus) => {
                *p += 1;
                self.parse_unary(t, p)
            }
            Some(Tok::Minus) => {
                *p += 1;
                let v = self.parse_unary(t, p)?;
                Ok(match v.as_num() {
                    Ok(n) => FVal::Num(-n),
                    Err(e) => FVal::Err(e),
                })
            }
            _ => self.parse_primary(t, p),
        }
    }

    fn parse_primary(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        // Function names such as LOG10 also match Excel A1-style cell references.
        // Prefer a function call when an identifier is immediately followed by '('.
        let is_function_call = is_function_call(t, *p);
        if !is_function_call {
            if let Some((first_sheet, last_sheet, start, end, consumed)) =
                self.parse_3d_reference_range_tokens(t, *p)
            {
                *p += consumed;
                self.register_dynamic_range_dependency(first_sheet, start, end);
                if last_sheet > first_sheet {
                    // A bare 3-D reference in scalar context uses the first sheet's
                    // top-left cell; aggregate functions retain the complete 3-D area.
                }
                return Ok(self.eval_cell(first_sheet, start.0, start.1)
                    .unwrap_or_else(|_| self.raw_cell_to_fval(first_sheet, start.0, start.1)));
            }
            if let Some(Tok::Ident(name)) = t.get(*p) {
                if !name.eq_ignore_ascii_case("TRUE") && !name.eq_ignore_ascii_case("FALSE") {
                    if let Some(argument) = self.resolve_defined_name_argument(name) {
                        *p += 1;
                        return match argument {
                            EvalArg::Val(value) => Ok(value),
                            EvalArg::Range { sheet_idx, start, .. } =>
                                Ok(self.eval_cell(sheet_idx, start.0, start.1)
                                    .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, start.0, start.1))),
                            EvalArg::Array { values, .. } => Ok(values.into_iter().next().unwrap_or(FVal::Empty)),
                        };
                    }
                }
            }
            match self.parse_reference_at(t, *p, self.current_sheet_idx) {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                *p += consumed;
                return Ok(self.eval_cell(sheet_idx, row, col)
                    .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col)));
            }
            RefParse::MissingSheet { consumed } => {
                *p += consumed;
                return Ok(FVal::Err("#REF!"));
            }
                RefParse::FullColumn { .. } | RefParse::FullRow { .. } => {}
                RefParse::NotRef => {}
            }
        }

        let Some(tok) = t.get(*p).cloned() else {
            return Err(FormulaError::Parse { pos: *p, expected: "值、引用或函数调用".to_string() });
        };
        match tok {
            Tok::RefError => {
                *p += 1;
                Ok(FVal::Err("#REF!"))
            }
            Tok::Num(n) => {
                *p += 1;
                Ok(FVal::Num(n))
            }
            Tok::Str(s) => {
                *p += 1;
                Ok(FVal::Text(s))
            }
            Tok::LParen => {
                *p += 1;
                let v = self.parse_cmp(t, p)?;
                if t.get(*p) != Some(&Tok::RParen) { return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() }); }
                *p += 1;
                Ok(v)
            }
            Tok::Ident(name) => {
                *p += 1;
                if t.get(*p) == Some(&Tok::LParen) {
                    *p += 1;
                    let upper = name.to_ascii_uppercase();
                    if matches!(upper.as_str(), "OFFSET" | "INDIRECT") {
                        let argument = self.parse_dynamic_reference_function_after_open(&upper, t, p)?;
                        if t.get(*p) != Some(&Tok::RParen) {
                            return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() });
                        }
                        *p += 1;
                        return self.eval_reference_arg_scalar(argument);
                    }
                    if matches!(upper.as_str(), "ROWS" | "COLUMNS")
                        && t.get(*p) == Some(&Tok::LBrace)
                    {
                        let array = self.parse_array_constant(t, p)?;
                        if t.get(*p) != Some(&Tok::RParen) {
                            return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() });
                        }
                        *p += 1;
                        if let EvalArg::Array { rows, cols, .. } = array {
                            return Ok(FVal::Num(if upper == "ROWS" { rows as f64 } else { cols as f64 }));
                        }
                        return Ok(FVal::Err("#VALUE!"));
                    }
                    if matches!(upper.as_str(), "ISREF" | "ISFORMULA" | "ROW" | "COLUMN" | "ROWS" | "COLUMNS") {
                        let value = self.parse_reference_metadata_function(&upper, t, p)?;
                        if t.get(*p) != Some(&Tok::RParen) {
                            return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() });
                        }
                        *p += 1;
                        return Ok(value);
                    }
                    if matches!(upper.as_str(), "IF" | "IFERROR" | "IFNA" | "IFS" | "SWITCH" | "CHOOSE") {
                        let value = self.parse_lazy_function(&upper, t, p)?;
                        if t.get(*p) != Some(&Tok::RParen) { return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() }); }
                        *p += 1;
                        return Ok(value);
                    }
                    let mut args = Vec::new();
                    if t.get(*p) != Some(&Tok::RParen) {
                        loop {
                            args.push(self.parse_fn_arg(t, p)?);
                            if t.get(*p) == Some(&Tok::Comma) {
                                *p += 1;
                            } else {
                                break;
                            }
                        }
                    }
                    if t.get(*p) != Some(&Tok::RParen) { return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() }); }
                    *p += 1;
                    self.eval_function(&upper, args)
                } else if name.eq_ignore_ascii_case("TRUE") {
                    Ok(FVal::Bool(true))
                } else if name.eq_ignore_ascii_case("FALSE") {
                    Ok(FVal::Bool(false))
                } else {
                    Err(FormulaError::Parse { pos: *p, expected: "单元格引用、TRUE/FALSE 或函数调用".to_string() })
                }
            }
            _ => Err(FormulaError::Parse { pos: *p, expected: "值、引用或函数调用".to_string() }),
        }
    }

    fn skip_remaining_fn_args(&self, t: &[Tok], p: &mut usize) -> Result<(), FormulaError> {
        if !matches!(t.get(*p), Some(Tok::Comma | Tok::RParen) | None) {
            self.skip_fn_argument(t, p)?;
        }
        while t.get(*p) == Some(&Tok::Comma) {
            *p += 1;
            if t.get(*p) == Some(&Tok::RParen) { break; }
            self.skip_fn_argument(t, p)?;
        }
        Ok(())
    }

    fn has_top_level_comma(&self, t: &[Tok], mut p: usize) -> bool {
        let mut depth=0usize;
        while let Some(token)=t.get(p) {
            match token {
                Tok::LParen=>depth+=1,
                Tok::RParen if depth==0=>return false,
                Tok::RParen=>depth-=1,
                Tok::LBrace=>depth+=1,
                Tok::RBrace=>depth=depth.saturating_sub(1),
                Tok::Comma if depth==0=>return true,
                _=>{}
            }
            p+=1;
        }
        false
    }

    /// 跳过当前函数参数而不求值；用于 IF/IFERROR/IFNA 的惰性分支。
    fn skip_fn_argument(&self, t: &[Tok], p: &mut usize) -> Result<(), FormulaError> {
        let start = *p;
        let mut depth = 0usize;
        while let Some(token) = t.get(*p) {
            match token {
                Tok::LParen => depth += 1,
                Tok::RParen if depth == 0 => break,
                Tok::RParen => depth -= 1,
                Tok::LBrace => depth += 1,
                Tok::RBrace => depth = depth.saturating_sub(1),
                Tok::Comma if depth == 0 => break,
                _ => {}
            }
            *p += 1;
        }
        if *p == start {
            Err(FormulaError::Parse { pos: *p, expected: "函数参数".to_string() })
        } else {
            Ok(())
        }
    }

    fn parse_lazy_function(&mut self, name: &str, t: &[Tok], p: &mut usize) -> Result<FVal, FormulaError> {
        let first = self.parse_fn_arg(t, p)?;
        if t.get(*p) != Some(&Tok::Comma) { return Ok(FVal::Err("#VALUE!")); }
        *p += 1;
        match name {
            "IFS" => {
                let mut condition=match first {
                    EvalArg::Val(v)=>v.as_bool(),
                    EvalArg::Range{..} | EvalArg::Array{..}=>Err("#VALUE!"),
                };
                loop {
                    if condition==Ok(true) {
                        let selected=if matches!(t.get(*p),Some(Tok::Comma|Tok::RParen)) {FVal::Err("#VALUE!")}
                            else {match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")}};
                        self.skip_remaining_fn_args(t,p)?;
                        return Ok(selected);
                    }
                    if condition.is_err() {
                        let error=condition.err().unwrap_or("#VALUE!");
                        self.skip_fn_argument(t,p)?;
                        self.skip_remaining_fn_args(t,p)?;
                        return Ok(FVal::Err(error));
                    }
                    self.skip_fn_argument(t,p)?;
                    if t.get(*p)==Some(&Tok::RParen) { return Ok(FVal::Err("#N/A")); }
                    if t.get(*p)!=Some(&Tok::Comma) { return Ok(FVal::Err("#VALUE!")); }
                    *p+=1;
                    condition=match self.parse_fn_arg(t,p)? {
                        EvalArg::Val(v)=>v.as_bool(),
                        EvalArg::Range{..} | EvalArg::Array{..}=>Err("#VALUE!"),
                    };
                }
            }
            "CHOOSE" => {
                let index=match first {EvalArg::Val(v)=>v.as_num(),_=>Err("#VALUE!")};
                let index=match index {Ok(n) if n.is_finite() && n.fract()==0.0 && n>=1.0=>n as usize,_=>{self.skip_remaining_fn_args(t,p)?;return Ok(FVal::Err("#VALUE!"));}};
                for _ in 1..index {
                    if t.get(*p)==Some(&Tok::RParen) {return Ok(FVal::Err("#VALUE!"));}
                    self.skip_fn_argument(t,p)?;
                    if t.get(*p)==Some(&Tok::Comma) {*p+=1;} else {return Ok(FVal::Err("#VALUE!"));}
                }
                let selected=match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")};
                self.skip_remaining_fn_args(t,p)?;
                Ok(selected)
            }
            "SWITCH" => {
                let expression=match first {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>return Ok(FVal::Err("#VALUE!"))};
                loop {
                    if t.get(*p)==Some(&Tok::RParen) {return Ok(FVal::Err("#N/A"));}
                    let candidate=match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")};
                    if t.get(*p)==Some(&Tok::RParen) {return Ok(candidate);}
                    if t.get(*p)!=Some(&Tok::Comma) {return Ok(FVal::Err("#VALUE!"));}
                    *p+=1;
                    let matched=compare_fvals(&expression,&candidate)==Some(std::cmp::Ordering::Equal);
                    if matched {
                        let selected=match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")};
                        self.skip_remaining_fn_args(t,p)?;
                        return Ok(selected);
                    }
                    self.skip_fn_argument(t,p)?;
                    if t.get(*p)==Some(&Tok::RParen) {return Ok(FVal::Err("#N/A"));}
                    if t.get(*p)!=Some(&Tok::Comma) {return Ok(FVal::Err("#VALUE!"));}
                    *p+=1;
                    if !self.has_top_level_comma(t,*p) {
                        let default=match self.parse_fn_arg(t,p)? {EvalArg::Val(v)=>v,EvalArg::Range{..} | EvalArg::Array{..}=>FVal::Err("#VALUE!")};
                        return Ok(default);
                    }
                }
            }
            "IF" => {
                let condition = match first {
                    EvalArg::Val(value) => value.as_bool(),
                    EvalArg::Range { .. } | EvalArg::Array { .. } => Err("#VALUE!"),
                };
                let true_branch_missing = matches!(t.get(*p), Some(Tok::Comma | Tok::RParen));
                match condition {
                    Ok(true) => {
                        let selected = if true_branch_missing {
                            EvalArg::Val(FVal::Num(0.0))
                        } else {
                            self.parse_fn_arg(t, p)?
                        };
                        if t.get(*p) == Some(&Tok::Comma) {
                            *p += 1;
                            if t.get(*p) != Some(&Tok::RParen) {
                                self.skip_fn_argument(t, p)?;
                            }
                        }
                        match selected {
                            EvalArg::Val(value) => Ok(value),
                            EvalArg::Range { .. } | EvalArg::Array { .. } => Ok(FVal::Err("#VALUE!")),
                        }
                    }
                    Ok(false) => {
                        if !true_branch_missing {
                            self.skip_fn_argument(t, p)?;
                        }
                        if t.get(*p) == Some(&Tok::Comma) {
                            *p += 1;
                            if t.get(*p) == Some(&Tok::RParen) {
                                Ok(FVal::Bool(false))
                            } else {
                                match self.parse_fn_arg(t, p)? {
                                    EvalArg::Val(value) => Ok(value),
                                    EvalArg::Range { .. } | EvalArg::Array { .. } => Ok(FVal::Err("#VALUE!")),
                                }
                            }
                        } else {
                            Ok(FVal::Bool(false))
                        }
                    }
                    Err(error) => {
                        if !true_branch_missing {
                            self.skip_fn_argument(t, p)?;
                        }
                        if t.get(*p) == Some(&Tok::Comma) {
                            *p += 1;
                            if t.get(*p) != Some(&Tok::RParen) {
                                self.skip_fn_argument(t, p)?;
                            }
                        }
                        Ok(FVal::Err(error))
                    }
                }
            }
            "IFERROR" | "IFNA" => {
                let should_fallback = match &first {
                    EvalArg::Val(FVal::Err(error)) if name == "IFERROR" => {
                        let _ = error;
                        true
                    }
                    EvalArg::Val(FVal::Err("#N/A")) if name == "IFNA" => true,
                    _ => false,
                };
                if should_fallback {
                    match self.parse_fn_arg(t, p)? {
                        EvalArg::Val(value) => Ok(value),
                        EvalArg::Range { .. } | EvalArg::Array { .. } => Ok(FVal::Err("#VALUE!")),
                    }
                } else {
                    self.skip_fn_argument(t, p)?;
                    match first {
                        EvalArg::Val(value) => Ok(value),
                        EvalArg::Range { .. } | EvalArg::Array { .. } => Ok(FVal::Err("#VALUE!")),
                    }
                }
            }
            _ => Err(FormulaError::Unsupported { feature: format!("惰性函数 {name} 尚未实现") }),
        }
    }

    fn parse_reference_metadata_function(
        &mut self,
        name: &str,
        tokens: &[Tok],
        pos: &mut usize,
    ) -> Result<FVal, FormulaError> {
        if tokens.get(*pos) == Some(&Tok::RParen) {
            return match (name, self.current_formula) {
                ("ROW", Some((_, row, _))) => Ok(FVal::Num((row + 1) as f64)),
                ("COLUMN", Some((_, _, col))) => Ok(FVal::Num((col + 1) as f64)),
                _ => Ok(FVal::Err("#VALUE!")),
            };
        }

        // OFFSET / INDIRECT produce references, so reference metadata functions
        // must inspect the reference itself instead of its implicit-intersection value.
        if is_function_call(tokens, *pos) {
            if let Some(Tok::Ident(function_name)) = tokens.get(*pos) {
                let function_name = function_name.to_ascii_uppercase();
                if matches!(function_name.as_str(), "OFFSET" | "INDIRECT") {
                    *pos += 2;
                    let argument = self.parse_dynamic_reference_function_after_open(
                        &function_name, tokens, pos,
                    )?;
                    if tokens.get(*pos) != Some(&Tok::RParen) {
                        return Err(FormulaError::Parse {
                            pos: *pos,
                            expected: "动态引用函数右括号 ')'".to_string(),
                        });
                    }
                    *pos += 1;
                    return Ok(match argument {
                        EvalArg::Range { sheet_idx, start, end } => match name {
                            "ISREF" => FVal::Bool(true),
                            "ISFORMULA" => FVal::Bool(self.workbook.sheets.get(sheet_idx)
                                .is_some_and(|sheet| sheet.formulas.contains_key(&start))),
                            "ROW" => FVal::Num((start.0 + 1) as f64),
                            "COLUMN" => FVal::Num((start.1 + 1) as f64),
                            "ROWS" => FVal::Num((end.0 - start.0 + 1) as f64),
                            "COLUMNS" => FVal::Num((end.1 - start.1 + 1) as f64),
                            _ => FVal::Err("#VALUE!"),
                        },
                        EvalArg::Array { rows, cols, .. } => match name {
                            "ISREF" | "ISFORMULA" => FVal::Bool(false),
                            "ROWS" => FVal::Num(rows as f64),
                            "COLUMNS" => FVal::Num(cols as f64),
                            _ => FVal::Err("#VALUE!"),
                        },
                        EvalArg::Val(FVal::Err(error)) => FVal::Err(error),
                        EvalArg::Val(_) => match name {
                            "ISREF" | "ISFORMULA" => FVal::Bool(false),
                            _ => FVal::Err("#VALUE!"),
                        },
                    });
                }
            }
        }

        if let Some((first_sheet, last_sheet, start, end, consumed)) =
            self.parse_3d_reference_range_tokens(tokens, *pos)
        {
            *pos += consumed;
            for sheet_idx in first_sheet..=last_sheet {
                self.register_dynamic_range_dependency(sheet_idx, start, end);
            }
            return Ok(match name {
                "ISREF" => FVal::Bool(true),
                "ISFORMULA" => FVal::Bool(self.workbook.sheets.get(first_sheet)
                    .is_some_and(|sheet| sheet.formulas.contains_key(&start))),
                "ROW" => FVal::Num((start.0 + 1) as f64),
                "COLUMN" => FVal::Num((start.1 + 1) as f64),
                "ROWS" => FVal::Num((end.0 - start.0 + 1) as f64),
                "COLUMNS" => FVal::Num((end.1 - start.1 + 1) as f64),
                _ => FVal::Err("#VALUE!"),
            });
        }

        let first = *pos;
        let parsed = self.parse_reference_at(tokens, first, self.current_sheet_idx);
        let (sheet_idx, start_ref, end_ref, consumed) = match parsed {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let mut end_ref = (row, col);
                let mut total = consumed;
                if tokens.get(first + consumed) == Some(&Tok::Colon) {
                    match self.parse_reference_at(tokens, first + consumed + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: er, col: ec, consumed: n } if end_sheet == sheet_idx => {
                            end_ref = (er, ec);
                            total += 1 + n;
                        }
                        _ => return Ok(FVal::Err("#REF!")),
                    }
                }
                (sheet_idx, (row, col), end_ref, total)
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                let colon_pos = first + consumed;
                if tokens.get(colon_pos) != Some(&Tok::Colon) {
                    *pos = colon_pos;
                    return if matches!(name, "ISREF" | "ISFORMULA") { Ok(FVal::Bool(false)) } else { Ok(FVal::Err("#VALUE!")) };
                }
                match self.parse_reference_at(tokens, colon_pos + 1, sheet_idx) {
                    RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: n } if end_sheet == sheet_idx =>
                        (sheet_idx, (0, col.min(end_col)), (1_048_575, col.max(end_col)), consumed + 1 + n),
                    _ => return Ok(FVal::Err("#REF!")),
                }
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                let colon_pos = first + consumed;
                if tokens.get(colon_pos) != Some(&Tok::Colon) {
                    *pos = colon_pos;
                    return if matches!(name, "ISREF" | "ISFORMULA") { Ok(FVal::Bool(false)) } else { Ok(FVal::Err("#VALUE!")) };
                }
                match self.parse_reference_at(tokens, colon_pos + 1, sheet_idx) {
                    RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: n } if end_sheet == sheet_idx =>
                        (sheet_idx, (row.min(end_row), 0), (row.max(end_row), 16_383), consumed + 1 + n),
                    _ => return Ok(FVal::Err("#REF!")),
                }
            }
            RefParse::MissingSheet { consumed } => {
                *pos = first + consumed;
                if tokens.get(*pos) == Some(&Tok::Colon) {
                    *pos += 1;
                    match self.parse_reference_at(tokens, *pos, self.current_sheet_idx) {
                        RefParse::Valid { consumed, .. }
                        | RefParse::FullColumn { consumed, .. }
                        | RefParse::FullRow { consumed, .. }
                        | RefParse::MissingSheet { consumed } => *pos += consumed,
                        RefParse::NotRef => {}
                    }
                }
                return if matches!(name, "ISREF" | "ISFORMULA") { Ok(FVal::Bool(false)) } else { Ok(FVal::Err("#REF!")) };
            }
            RefParse::NotRef => {
                let _ = self.parse_cmp(tokens, pos)?;
                return if matches!(name, "ISREF" | "ISFORMULA") { Ok(FVal::Bool(false)) } else { Ok(FVal::Err("#VALUE!")) };
            }
        };
        *pos = first + consumed;
        let start = (start_ref.0.min(end_ref.0), start_ref.1.min(end_ref.1));
        let end = (start_ref.0.max(end_ref.0), start_ref.1.max(end_ref.1));

        match name {
            "ISREF" => Ok(FVal::Bool(true)),
            "ISFORMULA" => Ok(FVal::Bool(self.workbook.sheets.get(sheet_idx)
                .is_some_and(|sheet| sheet.formulas.contains_key(&start)))),
            "ROW" => Ok(FVal::Num((start.0 + 1) as f64)),
            "COLUMN" => Ok(FVal::Num((start.1 + 1) as f64)),
            "ROWS" => Ok(FVal::Num((end.0 - start.0 + 1) as f64)),
            "COLUMNS" => Ok(FVal::Num((end.1 - start.1 + 1) as f64)),
            _ => Ok(FVal::Err("#VALUE!")),
        }
    }

    fn parse_array_constant(&self, tokens: &[Tok], pos: &mut usize) -> Result<EvalArg, FormulaError> {
        if tokens.get(*pos) != Some(&Tok::LBrace) {
            return Err(FormulaError::Parse { pos: *pos, expected: "数组常量起始符 '{'".to_string() });
        }
        *pos += 1;
        let mut values = Vec::new();
        let mut rows = 1usize;
        let mut row_cols = 0usize;
        let mut expected_cols = None;
        loop {
            let value = match tokens.get(*pos) {
                Some(Tok::Num(number)) => FVal::Num(*number),
                Some(Tok::Str(text)) => FVal::Text(text.clone()),
                Some(Tok::Ident(name)) if name.eq_ignore_ascii_case("TRUE") => FVal::Bool(true),
                Some(Tok::Ident(name)) if name.eq_ignore_ascii_case("FALSE") => FVal::Bool(false),
                Some(Tok::RefError) => FVal::Err("#REF!"),
                _ => return Err(FormulaError::Parse { pos: *pos, expected: "数组常量中的数字、文本、逻辑值或错误值".to_string() }),
            };
            values.push(value);
            row_cols += 1;
            *pos += 1;

            match tokens.get(*pos) {
                Some(Tok::Comma) => *pos += 1,
                Some(Tok::Semicolon) => {
                    if expected_cols.is_some_and(|cols| cols != row_cols) {
                        return Err(FormulaError::Parse { pos: *pos, expected: "每行具有相同列数的矩形数组".to_string() });
                    }
                    expected_cols = Some(row_cols);
                    rows += 1;
                    row_cols = 0;
                    *pos += 1;
                }
                Some(Tok::RBrace) => {
                    if expected_cols.is_some_and(|cols| cols != row_cols) {
                        return Err(FormulaError::Parse { pos: *pos, expected: "每行具有相同列数的矩形数组".to_string() });
                    }
                    let cols = expected_cols.unwrap_or(row_cols);
                    *pos += 1;
                    return Ok(EvalArg::Array { values, rows, cols });
                }
                _ => return Err(FormulaError::Parse { pos: *pos, expected: "数组列分隔符 ','、行分隔符 ';' 或结束符 '}'".to_string() }),
            }
        }
    }

    fn resolve_defined_name_argument(&mut self, name: &str) -> Option<EvalArg> {
        let formula = find_defined_name(self.workbook, self.current_sheet_idx, name)?.formula.clone();
        let expr = formula.trim().trim_start_matches('=').to_string();
        let tokenized = match self.token_cache.get(&expr) {
            Some(cached) => cached.clone(),
            None => {
                let parsed = tokenize(&expr).map(Arc::new);
                self.token_cache.insert(expr.clone(), parsed.clone());
                parsed
            }
        };
        let tokens = tokenized.ok()?;

        if tokens.len() == 1 {
            let literal = match tokens.first()? {
                Tok::Num(value) => Some(FVal::Num(*value)),
                Tok::Str(value) => Some(FVal::Text(value.clone())),
                Tok::Ident(value) if value.eq_ignore_ascii_case("TRUE") => Some(FVal::Bool(true)),
                Tok::Ident(value) if value.eq_ignore_ascii_case("FALSE") => Some(FVal::Bool(false)),
                Tok::RefError => Some(FVal::Err("#REF!")),
                _ => None,
            };
            if let Some(value) = literal { return Some(EvalArg::Val(value)); }
        }

        let (sheet_idx, start, end, consumed) = match parse_reference_tokens(
            self.workbook, &tokens, 0, self.current_sheet_idx,
        ) {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let mut end = (row, col);
                let mut total = consumed;
                if tokens.get(consumed) == Some(&Tok::Colon) {
                    match parse_reference_tokens(self.workbook, &tokens, consumed + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                end = (end_row, end_col);
                                total += 1 + end_consumed;
                            }
                        _ => return Some(EvalArg::Val(FVal::Err("#REF!"))),
                    }
                }
                (sheet_idx, (row.min(end.0), col.min(end.1)), (row.max(end.0), col.max(end.1)), total)
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                if tokens.get(consumed) != Some(&Tok::Colon) { return None; }
                match parse_reference_tokens(self.workbook, &tokens, consumed + 1, sheet_idx) {
                    RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: end_consumed }
                        if end_sheet == sheet_idx => (sheet_idx, (0, col.min(end_col)), (1_048_575, col.max(end_col)), consumed + 1 + end_consumed),
                    _ => return Some(EvalArg::Val(FVal::Err("#REF!"))),
                }
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                if tokens.get(consumed) != Some(&Tok::Colon) { return None; }
                match parse_reference_tokens(self.workbook, &tokens, consumed + 1, sheet_idx) {
                    RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: end_consumed }
                        if end_sheet == sheet_idx => (sheet_idx, (row.min(end_row), 0), (row.max(end_row), 16_383), consumed + 1 + end_consumed),
                    _ => return Some(EvalArg::Val(FVal::Err("#REF!"))),
                }
            }
            RefParse::MissingSheet { .. } => return Some(EvalArg::Val(FVal::Err("#REF!"))),
            RefParse::NotRef => return None,
        };
        if consumed != tokens.len() { return None; }
        if start == end {
            let value = self.eval_cell(sheet_idx, start.0, start.1)
                .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, start.0, start.1));
            return Some(EvalArg::Val(value));
        }
        if let Some(formula) = self.current_formula {
            let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
            if self.range_dependents.insert(dependency) {
                index_range_dependency(self.range_index, dependency);
            }
        }
        Some(EvalArg::Range { sheet_idx, start, end })
    }


    fn parse_reference_range_tokens(
        &self,
        tokens: &[Tok],
        pos: usize,
        default_sheet: usize,
    ) -> Option<(usize, (usize, usize), (usize, usize), usize)> {
        let first = self.parse_reference_at(tokens, pos, default_sheet);
        match first {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let mut end = (row, col);
                let mut total = consumed;
                if tokens.get(pos + consumed) == Some(&Tok::Colon) {
                    match self.parse_reference_at(tokens, pos + consumed + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: n }
                            if end_sheet == sheet_idx => {
                                end = (end_row, end_col);
                                total += 1 + n;
                            }
                        _ => return None,
                    }
                }
                Some((sheet_idx, (row.min(end.0), col.min(end.1)),
                    (row.max(end.0), col.max(end.1)), total))
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                if tokens.get(pos + consumed) != Some(&Tok::Colon) { return None; }
                match self.parse_reference_at(tokens, pos + consumed + 1, sheet_idx) {
                    RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: n }
                        if end_sheet == sheet_idx => Some((sheet_idx, (0, col.min(end_col)),
                            (1_048_575, col.max(end_col)), consumed + 1 + n)),
                    _ => None,
                }
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                if tokens.get(pos + consumed) != Some(&Tok::Colon) { return None; }
                match self.parse_reference_at(tokens, pos + consumed + 1, sheet_idx) {
                    RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: n }
                        if end_sheet == sheet_idx => Some((sheet_idx, (row.min(end_row), 0),
                            (row.max(end_row), 16_383), consumed + 1 + n)),
                    _ => None,
                }
            }
            _ => None,
        }
    }

    fn resolve_defined_name_reference_range(
        &self,
        name: &str,
    ) -> Option<(usize, (usize, usize), (usize, usize))> {
        let formula = find_defined_name(self.workbook, self.current_sheet_idx, name)?.formula.clone();
        let expression = formula.trim().trim_start_matches('=');
        let tokens = tokenize(expression).ok()?;
        let (sheet_idx, start, end, consumed) =
            self.parse_reference_range_tokens(&tokens, 0, self.current_sheet_idx)?;
        (consumed == tokens.len()).then_some((sheet_idx, start, end))
    }

    fn parse_3d_reference_range_tokens(
        &self,
        tokens: &[Tok],
        pos: usize,
    ) -> Option<(usize, usize, (usize, usize), (usize, usize), usize)> {
        parse_3d_reference_tokens(self.workbook, tokens, pos)
    }

    fn collect_3d_reference_argument(
        &mut self,
        first_sheet: usize,
        last_sheet: usize,
        start: (usize, usize),
        end: (usize, usize),
    ) -> Result<EvalArg, FormulaError> {
        const MAX_3D_REFERENCE_CELLS: usize = 1_000_000;
        let row_count = end.0.saturating_sub(start.0).saturating_add(1);
        let col_count = end.1.saturating_sub(start.1).saturating_add(1);
        let sheet_count = last_sheet.saturating_sub(first_sheet).saturating_add(1);
        let Some(rows) = row_count.checked_mul(sheet_count) else {
            return Ok(EvalArg::Val(FVal::Err("#NUM!")));
        };
        let Some(total_cells) = rows.checked_mul(col_count) else {
            return Ok(EvalArg::Val(FVal::Err("#NUM!")));
        };
        if total_cells > MAX_3D_REFERENCE_CELLS {
            return Ok(EvalArg::Val(FVal::Err("#NUM!")));
        }

        let mut values = Vec::with_capacity(total_cells);
        for sheet_idx in first_sheet..=last_sheet {
            self.register_dynamic_range_dependency(sheet_idx, start, end);
            for row in start.0..=end.0 {
                for col in start.1..=end.1 {
                    let value = self.eval_cell(sheet_idx, row, col)
                        .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col));
                    values.push(value);
                }
            }
        }
        Ok(EvalArg::Array { values, rows, cols: col_count })
    }

    fn register_dynamic_range_dependency(
        &mut self,
        sheet_idx: usize,
        start: (usize, usize),
        end: (usize, usize),
    ) {
        if let Some(formula) = self.current_formula {
            let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
            if self.range_dependents.insert(dependency) {
                index_range_dependency(self.range_index, dependency);
            }
        }
    }

    fn parse_dynamic_reference_function_after_open(
        &mut self,
        name: &str,
        tokens: &[Tok],
        pos: &mut usize,
    ) -> Result<EvalArg, FormulaError> {
        if name == "INDIRECT" {
            let reference = self.parse_cmp(tokens, pos)?;
            let reference_text = reference.as_text();
            if tokens.get(*pos) == Some(&Tok::Comma) {
                *pos += 1;
                let mode = self.parse_cmp(tokens, pos)?;
                if !mode.as_bool().unwrap_or(false) {
                    return Err(FormulaError::Unsupported {
                        feature: "INDIRECT 的 R1C1 引用模式".to_string(),
                    });
                }
            }
            let parsed_tokens = match tokenize(&reference_text) {
                Ok(parsed) => parsed,
                Err(_) => return Ok(EvalArg::Val(FVal::Err("#REF!"))),
            };
            if let Some((sheet_idx, start, end, consumed)) =
                self.parse_reference_range_tokens(&parsed_tokens, 0, self.current_sheet_idx)
            {
                if consumed != parsed_tokens.len() {
                    return Ok(EvalArg::Val(FVal::Err("#REF!")));
                }
                self.register_dynamic_range_dependency(sheet_idx, start, end);
                return Ok(EvalArg::Range { sheet_idx, start, end });
            }
            // INDIRECT also accepts workbook- and sheet-scoped defined names.
            if let [Tok::Ident(name)] = parsed_tokens.as_slice() {
                if let Some((sheet_idx, start, end)) =
                    self.resolve_defined_name_reference_range(name)
                {
                    self.register_dynamic_range_dependency(sheet_idx, start, end);
                    return Ok(EvalArg::Range { sheet_idx, start, end });
                }
                if let Some(argument) = self.resolve_defined_name_argument(name) {
                    return Ok(argument);
                }
            }
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        }

        let base_reference =
            self.parse_reference_range_tokens(tokens, *pos, self.current_sheet_idx)
                .or_else(|| {
                    if let Some(Tok::Ident(name)) = tokens.get(*pos) {
                        if let Some((sheet_idx, start, end)) =
                            self.resolve_defined_name_reference_range(name)
                        {
                            return Some((sheet_idx, start, end, 1));
                        }
                    }
                    None
                });
        let Some((sheet_idx, base_start, base_end, consumed)) = base_reference else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        *pos += consumed;
        if tokens.get(*pos) != Some(&Tok::Comma) {
            return Err(FormulaError::Parse {
                pos: *pos,
                expected: "OFFSET 的行偏移参数 ','".to_string(),
            });
        }
        *pos += 1;
        let row_value = self.parse_cmp(tokens, pos)?;
        if tokens.get(*pos) != Some(&Tok::Comma) {
            return Err(FormulaError::Parse {
                pos: *pos,
                expected: "OFFSET 的列偏移参数 ','".to_string(),
            });
        }
        *pos += 1;
        let col_value = self.parse_cmp(tokens, pos)?;
        let to_offset = |value: &FVal| -> Option<i64> {
            let number = value.as_num().ok()?;
            if !number.is_finite() || number < i64::MIN as f64 || number > i64::MAX as f64 {
                return None;
            }
            Some(number.trunc() as i64)
        };
        let (Some(row_offset), Some(col_offset)) = (to_offset(&row_value), to_offset(&col_value)) else {
            return Ok(EvalArg::Val(FVal::Err("#VALUE!")));
        };

        let mut height = (base_end.0 - base_start.0 + 1) as i64;
        let mut width = (base_end.1 - base_start.1 + 1) as i64;
        if tokens.get(*pos) == Some(&Tok::Comma) {
            *pos += 1;
            let height_value = self.parse_cmp(tokens, pos)?;
            let Some(value) = to_offset(&height_value) else {
                return Ok(EvalArg::Val(FVal::Err("#VALUE!")));
            };
            height = value;
            if tokens.get(*pos) == Some(&Tok::Comma) {
                *pos += 1;
                let width_value = self.parse_cmp(tokens, pos)?;
                let Some(value) = to_offset(&width_value) else {
                    return Ok(EvalArg::Val(FVal::Err("#VALUE!")));
                };
                width = value;
            }
        }
        if height <= 0 || width <= 0 {
            return Ok(EvalArg::Val(FVal::Err("#VALUE!")));
        }
        let Some(start_row) = (base_start.0 as i64).checked_add(row_offset) else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        let Some(start_col) = (base_start.1 as i64).checked_add(col_offset) else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        let Some(end_row) = start_row.checked_add(height - 1) else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        let Some(end_col) = start_col.checked_add(width - 1) else {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        };
        if start_row < 0 || start_col < 0 || end_row >= 1_048_576 || end_col >= 16_384 {
            return Ok(EvalArg::Val(FVal::Err("#REF!")));
        }
        let start = (start_row as usize, start_col as usize);
        let end = (end_row as usize, end_col as usize);
        self.register_dynamic_range_dependency(sheet_idx, start, end);
        Ok(EvalArg::Range { sheet_idx, start, end })
    }

    fn eval_reference_arg_scalar(&mut self, argument: EvalArg) -> Result<FVal, FormulaError> {
        match argument {
            EvalArg::Val(value) => Ok(value),
            EvalArg::Range { sheet_idx, start, .. } => self.eval_cell(sheet_idx, start.0, start.1)
                .or_else(|_| Ok(self.raw_cell_to_fval(sheet_idx, start.0, start.1))),
            EvalArg::Array { values, .. } => Ok(values.into_iter().next().unwrap_or(FVal::Empty)),
        }
    }

    fn parse_fn_arg(&mut self, t: &[Tok], p: &mut usize) -> Result<EvalArg, FormulaError> {
        if is_function_call(t, *p) {
            if let Some(Tok::Ident(name)) = t.get(*p) {
                let upper = name.to_ascii_uppercase();
                if matches!(upper.as_str(), "OFFSET" | "INDIRECT") {
                    *p += 2;
                    let argument = self.parse_dynamic_reference_function_after_open(&upper, t, p)?;
                    if t.get(*p) != Some(&Tok::RParen) {
                        return Err(FormulaError::Parse { pos: *p, expected: "右括号 ')'".to_string() });
                    }
                    *p += 1;
                    return Ok(argument);
                }
            }
        }
        if t.get(*p) == Some(&Tok::LBrace) {
            return self.parse_array_constant(t, p);
        }
        if let Some((first_sheet, last_sheet, start, end, consumed)) =
            self.parse_3d_reference_range_tokens(t, *p)
        {
            *p += consumed;
            return self.collect_3d_reference_argument(first_sheet, last_sheet, start, end);
        }
        if !is_function_call(t, *p) {
            if let Some(Tok::Ident(name)) = t.get(*p) {
                if !name.eq_ignore_ascii_case("TRUE") && !name.eq_ignore_ascii_case("FALSE") {
                    if let Some(argument) = self.resolve_defined_name_argument(name) {
                        *p += 1;
                        return Ok(argument);
                    }
                }
            }
        }
        let first_pos = *p;
        match self.parse_reference_at(t, first_pos, self.current_sheet_idx) {
            RefParse::Valid { sheet_idx, row, col, consumed } => {
                let colon_pos = first_pos + consumed;
                if t.get(colon_pos) == Some(&Tok::Colon) {
                    match self.parse_reference_at(t, colon_pos + 1, sheet_idx) {
                        RefParse::Valid { sheet_idx: end_sheet, row: end_row, col: end_col, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                *p = colon_pos + 1 + end_consumed;
                                let start = (row.min(end_row), col.min(end_col));
                                let end = (row.max(end_row), col.max(end_col));
                                if let Some(formula) = self.current_formula {
                                    let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
                                    if self.range_dependents.insert(dependency) { index_range_dependency(self.range_index, dependency); }
                                }
                                return Ok(EvalArg::Range { sheet_idx, start, end });
                            }
                        RefParse::MissingSheet { consumed } => {
                            *p = colon_pos + 1 + consumed;
                            return Ok(EvalArg::Val(FVal::Err("#REF!")));
                        }
                        _ => {}
                    }
                }
                if matches!(t.get(colon_pos), None | Some(Tok::Comma | Tok::RParen)) {
                    *p = first_pos + consumed;
                    return Ok(EvalArg::Val(self.eval_cell(sheet_idx, row, col)
                        .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col))));
                }
                return Ok(EvalArg::Val(self.parse_cmp(t, p)?));
            }
            RefParse::FullColumn { sheet_idx, col, consumed } => {
                let colon_pos = first_pos + consumed;
                if t.get(colon_pos) == Some(&Tok::Colon) {
                    match self.parse_reference_at(t, colon_pos + 1, sheet_idx) {
                        RefParse::FullColumn { sheet_idx: end_sheet, col: end_col, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                *p = colon_pos + 1 + end_consumed;
                                let start = (0, col.min(end_col));
                                let end = (1_048_575, col.max(end_col));
                                if let Some(formula) = self.current_formula {
                                    let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
                                    if self.range_dependents.insert(dependency) { index_range_dependency(self.range_index, dependency); }
                                }
                                return Ok(EvalArg::Range { sheet_idx, start, end });
                            }
                        RefParse::MissingSheet { consumed } => {
                            *p = colon_pos + 1 + consumed;
                            return Ok(EvalArg::Val(FVal::Err("#REF!")));
                        }
                        _ => return Ok(EvalArg::Val(FVal::Err("#REF!"))),
                    }
                }
            }
            RefParse::FullRow { sheet_idx, row, consumed } => {
                let colon_pos = first_pos + consumed;
                if t.get(colon_pos) == Some(&Tok::Colon) {
                    match self.parse_reference_at(t, colon_pos + 1, sheet_idx) {
                        RefParse::FullRow { sheet_idx: end_sheet, row: end_row, consumed: end_consumed }
                            if end_sheet == sheet_idx => {
                                *p = colon_pos + 1 + end_consumed;
                                let start = (row.min(end_row), 0);
                                let end = (row.max(end_row), 16_383);
                                if let Some(formula) = self.current_formula {
                                    let dependency = (formula, sheet_idx, start.0, start.1, end.0, end.1);
                                    if self.range_dependents.insert(dependency) { index_range_dependency(self.range_index, dependency); }
                                }
                                return Ok(EvalArg::Range { sheet_idx, start, end });
                            }
                        RefParse::MissingSheet { consumed } => {
                            *p = colon_pos + 1 + consumed;
                            return Ok(EvalArg::Val(FVal::Err("#REF!")));
                        }
                        _ => return Ok(EvalArg::Val(FVal::Err("#REF!"))),
                    }
                }
            }
            RefParse::MissingSheet { consumed } => {
                *p = first_pos + consumed;
                if t.get(*p) == Some(&Tok::Colon) {
                    *p += 1;
                    match self.parse_reference_at(t, *p, self.current_sheet_idx) {
                        RefParse::Valid { consumed, .. }
                        | RefParse::FullColumn { consumed, .. }
                        | RefParse::FullRow { consumed, .. }
                        | RefParse::MissingSheet { consumed } => *p += consumed,
                        RefParse::NotRef => {}
                    }
                }
                return Ok(EvalArg::Val(FVal::Err("#REF!")));
            }
            RefParse::NotRef => {}
        }
        Ok(EvalArg::Val(self.parse_cmp(t, p)?))
    }

    fn collect_numbers(&mut self, args: &[EvalArg]) -> Result<Vec<f64>, &'static str> {
        let mut nums = Vec::new();
        for arg in args {
            match arg {
                EvalArg::Val(v) => match v {
                    FVal::Num(n) => nums.push(*n),
                    FVal::Bool(b) => nums.push(if *b { 1.0 } else { 0.0 }),
                    FVal::Text(text) => { if let Some(n) = parse_excel_number(text) { nums.push(n); } }
                    FVal::Empty => {}
                    FVal::Err(e) => return Err(e),
                },
                EvalArg::Array { values, .. } => {
                    for value in values {
                        match value {
                            FVal::Num(number) => nums.push(*number),
                            FVal::Bool(boolean) => nums.push(if *boolean { 1.0 } else { 0.0 }),
                            FVal::Text(text) => if let Some(number) = parse_excel_number(text) { nums.push(number); },
                            FVal::Empty => {}
                            FVal::Err(error) => return Err(error),
                        }
                    }
                }
                EvalArg::Range { sheet_idx, start: (r0, c0), end: (r1, c1) } => {
                    // 聚合函数只需实际存储的单元格；不再扫描 A1:A1048576 的百万个空位。
                    let Some(sheet) = self.workbook.sheets.get(*sheet_idx) else { return Err("#REF!"); };
                    let coords = SparseRangeIter::new(&sheet.rows, &sheet.formulas, (*r0, *c0), (*r1, *c1));
                    for (row, col) in coords {
                        match self.eval_cell(*sheet_idx, row, col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(*sheet_idx, row, col)) {
                            FVal::Num(n) => nums.push(n),
                            FVal::Err(e) => return Err(e),
                            _ => {}
                        }
                    }
                }
            }
        }
        Ok(nums)
    }

    fn collect_all_values(&mut self, args: &[EvalArg]) -> Vec<FVal> {
        // Borrow the argument slice directly. Cloning args.to_vec() duplicated
        // every array payload before the owned collector moved it into results.
        let mut vals = Vec::new();
        for arg in args {
            match arg {
                EvalArg::Val(value) => vals.push(value.clone()),
                EvalArg::Array { values, .. } => vals.extend(values.iter().cloned()),
                EvalArg::Range { sheet_idx, start, end } => {
                    let Some(sheet) = self.workbook.sheets.get(*sheet_idx) else {
                        vals.push(FVal::Err("#REF!"));
                        continue;
                    };
                    let coords = SparseRangeIter::new(&sheet.rows, &sheet.formulas, *start, *end);
                    for (row, col) in coords {
                        let value = self.eval_cell(*sheet_idx, row, col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(*sheet_idx, row, col));
                        if !matches!(value, FVal::Empty) {
                            vals.push(value);
                        }
                    }
                }
            }
        }
        vals
    }

    /// 消费拥有所有权的参数，直接移动标量 FVal，避免聚合/文本函数重复克隆字符串。
    fn collect_all_values_owned(&mut self, args: Vec<EvalArg>) -> Vec<FVal> {
        let mut vals = Vec::new();
        for arg in args {
            match arg {
                EvalArg::Val(value) => vals.push(value),
                EvalArg::Array { values, .. } => vals.extend(values),
                EvalArg::Range { sheet_idx, start, end } => {
                    let Some(sheet) = self.workbook.sheets.get(sheet_idx) else {
                        vals.push(FVal::Err("#REF!"));
                        continue;
                    };
                    let coords = SparseRangeIter::new(&sheet.rows, &sheet.formulas, start, end);
                    for (row, col) in coords {
                        let value = self.eval_cell(sheet_idx, row, col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col));
                        if !matches!(value, FVal::Empty) { vals.push(value); }
                    }
                }
            }
        }
        vals
    }

    /// COUNTBLANK 必须将请求区域中超出 used-range 的单元格也视为空白。
    /// 仅遍历工作簿实际存储的单元格，避免对整列/大区域进行无意义的全量扫描。
    fn count_blank(&mut self, args: &[EvalArg]) -> Result<usize, FormulaError> {
        let count_overflow = || FormulaError::Unsupported {
            feature: "COUNTBLANK 范围计数溢出".to_string(),
        };
        let mut blank_count = 0usize;
        for arg in args {
            match arg {
                EvalArg::Val(value) => {
                    if matches!(value, FVal::Empty)
                        || matches!(value, FVal::Text(text) if text.is_empty())
                    {
                        blank_count = blank_count.checked_add(1).ok_or_else(count_overflow)?;
                    }
                }
                EvalArg::Array { values, .. } => {
                    for value in values {
                        if matches!(value, FVal::Empty) || matches!(value, FVal::Text(text) if text.is_empty()) {
                            blank_count = blank_count.checked_add(1).ok_or_else(count_overflow)?;
                        }
                    }
                }
                EvalArg::Range { sheet_idx, start: (r0, c0), end: (r1, c1) } => {
                    let total_rows = r1.saturating_sub(*r0).saturating_add(1);
                    let total_cols = c1.saturating_sub(*c0).saturating_add(1);
                    let total_cells = total_rows.checked_mul(total_cols).ok_or_else(count_overflow)?;
                    let (rows_len, row_lengths) = {
                        let sheet = self.workbook.sheets.get(*sheet_idx).ok_or_else(|| FormulaError::Unsupported {
                            feature: "COUNTBLANK 引用的工作表不存在".to_string(),
                        })?;
                        (sheet.rows.len(), sheet.rows.iter().map(Vec::len).collect::<Vec<_>>())
                    };
                    let mut non_blank = 0usize;
                    if rows_len > 0 && *r0 < rows_len {
                        let last_row = (*r1).min(rows_len - 1);
                        for row in *r0..=last_row {
                            let row_len = row_lengths[row];
                            if row_len == 0 || *c0 >= row_len { continue; }
                            let last_col = (*c1).min(row_len - 1);
                            for col in *c0..=last_col {
                                let value = self.eval_cell(*sheet_idx, row, col)
                                    .unwrap_or_else(|_| self.raw_cell_to_fval(*sheet_idx, row, col));
                                if !matches!(value, FVal::Empty)
                                    && !matches!(value, FVal::Text(ref text) if text.is_empty())
                                {
                                    non_blank = non_blank.checked_add(1).ok_or_else(count_overflow)?;
                                }
                            }
                        }
                    }
                    let range_blanks = total_cells.saturating_sub(non_blank);
                    blank_count = blank_count.checked_add(range_blanks).ok_or_else(count_overflow)?;
                }
            }
        }
        Ok(blank_count)
    }

    fn values_for_range(&mut self, arg: &EvalArg) -> Result<Vec<FVal>, &'static str> {
        match arg {
            EvalArg::Range { sheet_idx, start: (r0, c0), end: (r1, c1) } => {
                let total = (r1.saturating_sub(*r0).saturating_add(1))
                    .checked_mul(c1.saturating_sub(*c0).saturating_add(1))
                    .ok_or("#NUM!")?;
                if total > 1_000_000 { return Err("#NUM!"); }
                let mut values = Vec::with_capacity(total);
                for row in *r0..=*r1 {
                    for col in *c0..=*c1 {
                        values.push(self.eval_cell(*sheet_idx, row, col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(*sheet_idx, row, col)));
                    }
                }
                Ok(values)
            }
            EvalArg::Array { values, .. } => Ok(values.clone()),
            EvalArg::Val(_) => Err("#VALUE!"),
        }
    }

    fn eval_criteria_function(&mut self, name: &str, args: &[EvalArg]) -> FVal {
        match name {
            "SUMIF" | "COUNTIF" | "AVERAGEIF" => {
                if !(2..=3).contains(&args.len()) { return FVal::Err("#VALUE!"); }
                let criteria_values = match self.values_for_range(&args[0]) {
                    Ok(values) => values,
                    Err(error) => return FVal::Err(error),
                };
                let criteria_shape = match Self::range_shape(&args[0]) {
                    Ok(shape) => shape,
                    Err(error) => return FVal::Err(error),
                };
                let criteria = match &args[1] {
                    EvalArg::Val(value) => value,
                    EvalArg::Range { .. } | EvalArg::Array { .. } => return FVal::Err("#VALUE!"),
                };
                let sum_values = if args.len() == 3 {
                    if Self::range_shape(&args[2]).ok() != Some(criteria_shape) {
                        return FVal::Err("#VALUE!");
                    }
                    match self.values_for_range(&args[2]) {
                        Ok(values) if values.len() == criteria_values.len() => Some(values),
                        Ok(_) => return FVal::Err("#VALUE!"),
                        Err(error) => return FVal::Err(error),
                    }
                } else {
                    None
                };
                let mut sum = 0.0;
                let mut count = 0usize;
                for (index, test) in criteria_values.iter().enumerate() {
                    if !criteria_matches(test, criteria) { continue; }
                    if name == "COUNTIF" { count += 1; continue; }
                    let value = sum_values.as_ref().map_or(test, |values| &values[index]);
                    match value {
                        FVal::Num(number) => { sum += number; count += 1; }
                        FVal::Err(error) => return FVal::Err(error),
                        _ => {}
                    }
                }
                match name {
                    "COUNTIF" => FVal::Num(count as f64),
                    "AVERAGEIF" if count == 0 => FVal::Err("#DIV/0!"),
                    "AVERAGEIF" => number_result(sum / count as f64),
                    _ => number_result(sum),
                }
            }
            "SUMIFS" | "COUNTIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => {
                let needs_sum_range = name != "COUNTIFS";
                let first_pair = if needs_sum_range { 1 } else { 0 };
                if args.len() < first_pair + 2 || (args.len() - first_pair) % 2 != 0 {
                    return FVal::Err("#VALUE!");
                }
                let sum_values = if needs_sum_range {
                    match self.values_for_range(&args[0]) {
                        Ok(values) => Some(values),
                        Err(error) => return FVal::Err(error),
                    }
                } else { None };
                let mut criteria_ranges = Vec::new();
                let mut criteria = Vec::new();
                let mut expected_len = sum_values.as_ref().map(Vec::len);
                let mut expected_shape = if needs_sum_range {
                    match Self::range_shape(&args[0]) {
                        Ok(shape) => Some(shape),
                        Err(error) => return FVal::Err(error),
                    }
                } else { None };
                for pair in (first_pair..args.len()).step_by(2) {
                    let shape = match Self::range_shape(&args[pair]) {
                        Ok(shape) => shape,
                        Err(error) => return FVal::Err(error),
                    };
                    if expected_shape.is_some_and(|expected| expected != shape) {
                        return FVal::Err("#VALUE!");
                    }
                    expected_shape = Some(shape);
                    let range = match self.values_for_range(&args[pair]) {
                        Ok(values) => values,
                        Err(error) => return FVal::Err(error),
                    };
                    if expected_len.is_some_and(|len| len != range.len()) {
                        return FVal::Err("#VALUE!");
                    }
                    expected_len = Some(range.len());
                    let criterion = match &args[pair + 1] {
                        EvalArg::Val(value) => value.clone(),
                        EvalArg::Range { .. } | EvalArg::Array { .. } => return FVal::Err("#VALUE!"),
                    };
                    criteria_ranges.push(range);
                    criteria.push(criterion);
                }
                let len = expected_len.unwrap_or(0);
                let mut sum = 0.0;
                let mut count = 0usize;
                let mut extrema: Option<f64> = None;
                for index in 0..len {
                    if !criteria_ranges.iter().zip(criteria.iter())
                        .all(|(range, criterion)| criteria_matches(&range[index], criterion)) {
                        continue;
                    }
                    if name == "COUNTIFS" { count += 1; continue; }
                    let value = &sum_values.as_ref().expect("sum range required")[index];
                    match value {
                        FVal::Num(number) => {
                            sum += number;
                            count += 1;
                            extrema = Some(match extrema {
                                Some(current) if name == "MAXIFS" => current.max(*number),
                                Some(current) if name == "MINIFS" => current.min(*number),
                                Some(current) => current,
                                None => *number,
                            });
                        }
                        FVal::Err(error) => return FVal::Err(error),
                        _ => {}
                    }
                }
                match name {
                    "COUNTIFS" => FVal::Num(count as f64),
                    "AVERAGEIFS" if count == 0 => FVal::Err("#DIV/0!"),
                    "AVERAGEIFS" => number_result(sum / count as f64),
                    "MAXIFS" | "MINIFS" => FVal::Num(extrema.unwrap_or(0.0)),
                    _ => number_result(sum),
                }
            }
            _ => FVal::Err("#VALUE!"),
        }
    }

    fn range_bounds(arg: &EvalArg) -> Result<(usize, usize, usize, usize, usize), &'static str> {
        match arg {
            EvalArg::Range { sheet_idx, start: (r0, c0), end: (r1, c1) } => {
                Ok((*sheet_idx, *r0, *c0, *r1, *c1))
            }
            EvalArg::Val(_) | EvalArg::Array { .. } => Err("#VALUE!"),
        }
    }

    fn range_shape(arg: &EvalArg) -> Result<(usize, usize), &'static str> {
        match arg {
            EvalArg::Range { start: (r0, c0), end: (r1, c1), .. } => {
                Ok((r1.saturating_sub(*r0) + 1, c1.saturating_sub(*c0) + 1))
            }
            EvalArg::Array { rows, cols, .. } => Ok((*rows, *cols)),
            EvalArg::Val(_) => Err("#VALUE!"),
        }
    }

    fn eval_lookup_function(&mut self, name: &str, args: &[EvalArg]) -> FVal {
        match name {
            "INDEX" => {
                if !(2..=3).contains(&args.len()) { return FVal::Err("#VALUE!"); }
                let (sheet_idx, r0, c0, r1, c1) = match Self::range_bounds(&args[0]) {
                    Ok(bounds) => bounds,
                    Err(error) => return FVal::Err(error),
                };
                let Some(row_arg) = scalar_arg(args, 1) else { return FVal::Err("#VALUE!"); };
                let Ok(row_num) = row_arg.as_num() else { return FVal::Err("#VALUE!"); };
                let col_num = match args.get(2) {
                    Some(EvalArg::Val(value)) => match value.as_num() {
                        Ok(number) => number,
                        Err(error) => return FVal::Err(error),
                    },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return FVal::Err("#VALUE!"),
                    None => 1.0,
                };
                if row_num < 1.0 || col_num < 1.0 { return FVal::Err("#VALUE!"); }
                let row = r0.saturating_add(row_num as usize - 1);
                let col = c0.saturating_add(col_num as usize - 1);
                if row > r1 || col > c1 { return FVal::Err("#REF!"); }
                self.eval_cell(sheet_idx, row, col).unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col))
            }
            "MATCH" => {
                if !(2..=3).contains(&args.len()) { return FVal::Err("#VALUE!"); }
                let lookup = match scalar_arg(args, 0) {
                    Some(value) => value,
                    None => return FVal::Err("#VALUE!"),
                };
                let (sheet_idx, r0, c0, r1, c1) = match Self::range_bounds(&args[1]) {
                    Ok(bounds) => bounds,
                    Err(error) => return FVal::Err(error),
                };
                if r0 != r1 && c0 != c1 { return FVal::Err("#N/A"); }
                let match_type = match args.get(2) {
                    Some(EvalArg::Val(value)) => match value.as_num() { Ok(n) => n as i32, Err(error) => return FVal::Err(error) },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return FVal::Err("#VALUE!"),
                    None => 1,
                };
                if ![-1, 0, 1].contains(&match_type) { return FVal::Err("#VALUE!"); }
                let length = if r0 == r1 { c1 - c0 + 1 } else { r1 - r0 + 1 };
                let mut best: Option<(usize, FVal)> = None;
                for offset in 0..length {
                    let row = if r0 == r1 { r0 } else { r0 + offset };
                    let col = if r0 == r1 { c0 + offset } else { c0 };
                    let value = self.eval_cell(sheet_idx, row, col).unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col));
                    if match_type == 0 {
                        if criteria_matches(&value, lookup) { return FVal::Num((offset + 1) as f64); }
                        continue;
                    }
                    let ordering = compare_fvals(&value, lookup);
                    let eligible = match (match_type, ordering) {
                        (1, Some(std::cmp::Ordering::Less | std::cmp::Ordering::Equal)) => true,
                        (-1, Some(std::cmp::Ordering::Greater | std::cmp::Ordering::Equal)) => true,
                        _ => false,
                    };
                    if eligible {
                        let replace = best.as_ref().is_none_or(|(_, current)| {
                            match (match_type, compare_fvals(&value, current)) {
                                (1, Some(std::cmp::Ordering::Greater)) => true,
                                (-1, Some(std::cmp::Ordering::Less)) => true,
                                _ => false,
                            }
                        });
                        if replace { best = Some((offset + 1, value)); }
                    }
                }
                best.map(|(position, _)| FVal::Num(position as f64)).unwrap_or(FVal::Err("#N/A"))
            }
            "VLOOKUP" | "HLOOKUP" => {
                if !(3..=4).contains(&args.len()) { return FVal::Err("#VALUE!"); }
                let lookup = match scalar_arg(args, 0) {
                    Some(value) => value,
                    None => return FVal::Err("#VALUE!"),
                };
                let (sheet_idx, r0, c0, r1, c1) = match Self::range_bounds(&args[1]) {
                    Ok(bounds) => bounds,
                    Err(error) => return FVal::Err(error),
                };
                let index = match scalar_arg(args, 2).and_then(|value| value.as_num().ok()) {
                    Some(value) if value >= 1.0 => value as usize,
                    _ => return FVal::Err("#VALUE!"),
                };
                let approximate = match args.get(3) {
                    Some(EvalArg::Val(value)) => value.as_bool().unwrap_or(false),
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return FVal::Err("#VALUE!"),
                    None => true,
                };
                let vertical = name == "VLOOKUP";
                let max_index = if vertical { c1 - c0 + 1 } else { r1 - r0 + 1 };
                if index > max_index { return FVal::Err("#REF!"); }
                let length = if vertical { r1 - r0 + 1 } else { c1 - c0 + 1 };
                let mut best: Option<(usize, FVal)> = None;
                for offset in 0..length {
                    let row = if vertical { r0 + offset } else { r0 };
                    let col = if vertical { c0 } else { c0 + offset };
                    let candidate = self.eval_cell(sheet_idx, row, col)
                        .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, row, col));
                    if criteria_matches(&candidate, lookup) {
                        let result_row = if vertical { r0 + offset } else { r0 + index - 1 };
                        let result_col = if vertical { c0 + index - 1 } else { c0 + offset };
                        return self.eval_cell(sheet_idx, result_row, result_col)
                            .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, result_row, result_col));
                    }
                    if approximate {
                        let eligible = matches!(compare_fvals(&candidate, lookup),
                            Some(std::cmp::Ordering::Less | std::cmp::Ordering::Equal));
                        if eligible {
                            let replace = best.as_ref().is_none_or(|(_, current)| {
                                matches!(compare_fvals(&candidate, current), Some(std::cmp::Ordering::Greater))
                            });
                            if replace { best = Some((offset, candidate)); }
                        }
                    }
                }
                if let Some((offset, _)) = best {
                    let result_row = if vertical { r0 + offset } else { r0 + index - 1 };
                    let result_col = if vertical { c0 + index - 1 } else { c0 + offset };
                    self.eval_cell(sheet_idx, result_row, result_col)
                        .unwrap_or_else(|_| self.raw_cell_to_fval(sheet_idx, result_row, result_col))
                } else { FVal::Err("#N/A") }
            }
            _ => FVal::Err("#VALUE!"),
        }
    }

    fn eval_sumproduct(&mut self, args: Vec<EvalArg>) -> FVal {
        if args.is_empty() { return FVal::Err("#VALUE!"); }
        let mut arrays: Vec<Vec<FVal>> = Vec::new();
        let mut scalar_flags = Vec::new();
        let mut range_length: Option<usize> = None;
        let mut range_shape: Option<(usize, usize)> = None;
        for arg in args {
            match arg {
                EvalArg::Array { values, rows, cols } => {
                    let shape = (rows, cols);
                    if range_shape.is_some_and(|expected| expected != shape) {
                        return FVal::Err("#VALUE!");
                    }
                    if range_length.is_some_and(|length| length != values.len()) {
                        return FVal::Err("#VALUE!");
                    }
                    range_shape = Some(shape);
                    range_length = Some(values.len());
                    // The argument vector is owned here: move array elements instead of cloning them.
                    arrays.push(values);
                    scalar_flags.push(false);
                }
                EvalArg::Range { sheet_idx, start, end } => {
                    let range = EvalArg::Range { sheet_idx, start, end };
                    let shape = match Self::range_shape(&range) {
                        Ok(shape) => shape,
                        Err(error) => return FVal::Err(error),
                    };
                    if range_shape.is_some_and(|expected| expected != shape) {
                        return FVal::Err("#VALUE!");
                    }
                    let values = match self.values_for_range(&range) {
                        Ok(values) => values,
                        Err(error) => return FVal::Err(error),
                    };
                    if range_length.is_some_and(|length| length != values.len()) {
                        return FVal::Err("#VALUE!");
                    }
                    range_shape = Some(shape);
                    range_length = Some(values.len());
                    arrays.push(values);
                    scalar_flags.push(false);
                }
                EvalArg::Val(value) => {
                    // Scalar arguments are moved into their one-element buffer.
                    arrays.push(vec![value]);
                    scalar_flags.push(true);
                }
            }
        }
        let length = range_length.unwrap_or(1);
        let mut total = 0.0;
        for index in 0..length {
            let mut product = 1.0;
            for (values, scalar) in arrays.iter().zip(scalar_flags.iter()) {
                let value = &values[if *scalar { 0 } else { index }];
                match value {
                    FVal::Num(number) => product *= number,
                    FVal::Bool(boolean) => product *= if *boolean { 1.0 } else { 0.0 },
                    FVal::Err(error) => return FVal::Err(error),
                    _ => product = 0.0,
                }
            }
            total += product;
        }
        number_result(total)
    }

    fn eval_function(&mut self, name: &str, args: Vec<EvalArg>) -> Result<FVal, FormulaError> {
        match name {
            "ADDRESS" => {
                if !(2..=5).contains(&args.len()) {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let (Some(row_arg), Some(col_arg)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let (Ok(row_value), Ok(col_value)) = (row_arg.as_num(), col_arg.as_num()) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let row = row_value.trunc();
                let col = col_value.trunc();
                if !(1.0..=1_048_576.0).contains(&row) || !(1.0..=16_384.0).contains(&col) {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let abs_num = match args.get(2) {
                    Some(EvalArg::Val(value)) => value.as_num().unwrap_or(1.0).trunc() as i32,
                    None => 1,
                    _ => return Ok(FVal::Err("#VALUE!")),
                };
                if !(1..=4).contains(&abs_num) {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let a1 = match args.get(3) {
                    Some(EvalArg::Val(value)) => value.as_bool().unwrap_or(false),
                    None => true,
                    _ => return Ok(FVal::Err("#VALUE!")),
                };
                let sheet_text = match args.get(4) {
                    Some(EvalArg::Val(value)) => value.as_text(),
                    None => String::new(),
                    _ => return Ok(FVal::Err("#VALUE!")),
                };
                let address = if a1 {
                    let column_name = excel_column_name(col as usize);
                    let column_part = if matches!(abs_num, 1 | 3) {
                        format!("${column_name}")
                    } else {
                        column_name
                    };
                    let row_part = if matches!(abs_num, 1 | 2) {
                        format!("${row:.0}")
                    } else {
                        format!("{row:.0}")
                    };
                    format!("{column_part}{row_part}")
                } else {
                    let (base_row, base_col) = self.current_formula
                        .map(|(_, r, c)| (r as f64 + 1.0, c as f64 + 1.0))
                        .unwrap_or((1.0, 1.0));
                    let row_part = if matches!(abs_num, 1 | 2) {
                        format!("R{row:.0}")
                    } else {
                        format!("R[{:.0}]", row - base_row)
                    };
                    let col_part = if matches!(abs_num, 1 | 3) {
                        format!("C{col:.0}")
                    } else {
                        format!("C[{:.0}]", col - base_col)
                    };
                    format!("{row_part}{col_part}")
                };
                if sheet_text.is_empty() {
                    Ok(FVal::Text(address))
                } else {
                    let quoted = sheet_text.chars().next().is_some_and(|ch| ch.is_ascii_alphabetic() || ch == '_')
                        && sheet_text.chars().all(|ch| ch.is_ascii_alphanumeric() || matches!(ch, '_' | '.'));
                    let sheet = if quoted {
                        sheet_text
                    } else {
                        format!("'{}'", sheet_text.replace('\'', "''"))
                    };
                    Ok(FVal::Text(format!("{sheet}!{address}")))
                }
            }
            "DATEDIF" => {
                if args.len()!=3 {return Ok(FVal::Err("#VALUE!"));}
                let (Some(start),Some(end),Some(unit))=(scalar_arg(&args,0),scalar_arg(&args,1),scalar_arg(&args,2)) else{return Ok(FVal::Err("#VALUE!"));};
                let (Ok(start),Ok(end))=(start.as_num(),end.as_num()) else{return Ok(FVal::Err("#VALUE!"));};
                if end<start {return Ok(FVal::Err("#NUM!"));}
                let (Some((sy,sm,sd)),Some((ey,em,ed)))=(excel_date_parts(start),excel_date_parts(end)) else{return Ok(FVal::Err("#NUM!"));};
                let result=match unit.as_text().to_ascii_uppercase().as_str() {
                    "D"=>end.floor()-start.floor(),
                    "Y"=>{let mut n=ey-sy;if (em,ed)<(sm,sd){n-=1;}n as f64},
                    "M"=>{let mut n=(ey-sy)*12+em as i32-sm as i32;if ed<sd{n-=1;}n as f64},
                    "YM"=>{let mut n=(em as i32-sm as i32).rem_euclid(12);if ed<sd{n=(n-1).rem_euclid(12);}n as f64},
                    "MD"=>{if ed>=sd {(ed-sd) as f64} else {(days_in_month(ey,if em==1 {12}else{em-1}) as i32-sd as i32+ed as i32) as f64}},
                    "YD"=>{let anchor=excel_serial_from_date(ey,sm as i32,sd as i32).unwrap_or(start);let anchor=if anchor>end {excel_serial_from_date(ey-1,sm as i32,sd as i32).unwrap_or(start)}else{anchor};end.floor()-anchor.floor()},
                    _=>return Ok(FVal::Err("#VALUE!"))
                };
                Ok(FVal::Num(result))
            }
            "DAYS360" | "YEARFRAC" => {
                if args.len()<2 || args.len()>3 {return Ok(FVal::Err("#VALUE!"));}
                let (Some(start),Some(end))=(scalar_arg(&args,0),scalar_arg(&args,1)) else{return Ok(FVal::Err("#VALUE!"));};
                let (Ok(start),Ok(end))=(start.as_num(),end.as_num()) else{return Ok(FVal::Err("#VALUE!"));};
                let (Some((sy,sm,mut sd)),Some((ey,em,mut ed)))=(excel_date_parts(start),excel_date_parts(end)) else{return Ok(FVal::Err("#NUM!"));};
                let basis=match args.get(2){Some(EvalArg::Val(v))=>v.as_num().unwrap_or(0.0) as i32,None=>0,Some(_)=>return Ok(FVal::Err("#VALUE!"))};
                if name=="DAYS360" {
                    let european=basis!=0;
                    if european {if sd==31{sd=30;}if ed==31{ed=30;}}
                    else {if sd==31{sd=30;}if ed==31 && sd>=30{ed=30;}}
                    Ok(FVal::Num(((ey-sy) as i64*360+(em as i64-sm as i64)*30+ed as i64-sd as i64) as f64))
                } else {
                    if !(0..=4).contains(&basis){return Ok(FVal::Err("#NUM!"));}
                    let days=end.floor()-start.floor();
                    let fraction=match basis {
                        0|4=>{
                            if basis==4 {if sd==31{sd=30;}if ed==31{ed=30;}}
                            else {if sd==31{sd=30;}if ed==31 && sd>=30{ed=30;}}
                            ((ey-sy) as f64*360.0+(em as f64-sm as f64)*30.0+ed as f64-sd as f64)/360.0
                        }
                        2=>days/360.0,
                        3=>days/365.0,
                        _=>{
                            if sy==ey {days/(if sy%400==0 || (sy%4==0 && sy%100!=0){366.0}else{365.0})}
                            else {
                                let mut total=0.0;
                                let first_end=excel_serial_from_date(sy+1,1,1).unwrap_or(end);
                                let first_start=excel_serial_from_date(sy,1,1).unwrap_or(start);
                                total+=(first_end.max(start).min(end)-start.max(first_start)).max(0.0)/(if sy%400==0 || (sy%4==0 && sy%100!=0){366.0}else{365.0});
                                total += (ey - sy - 1).max(0) as f64;
                                let last_start=excel_serial_from_date(ey,1,1).unwrap_or(end);
                                total+=(end-last_start.max(start)).max(0.0)/(if ey%400==0 || (ey%4==0 && ey%100!=0){366.0}else{365.0});
                                total
                            }
                        }
                    };
                    Ok(FVal::Num(fraction))
                }
            }
            "DATE" => {
                if args.len() != 3 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(year), Some(month), Some(day)) = (scalar_arg(&args, 0), scalar_arg(&args, 1), scalar_arg(&args, 2)) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let (Ok(mut year), Ok(month), Ok(day)) = (year.as_num(), month.as_num(), day.as_num()) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                year = year.trunc();
                if (0.0..1900.0).contains(&year) { year += 1900.0; }
                Ok(excel_serial_from_date(year as i32, month.trunc() as i32, day.trunc() as i32)
                    .map(FVal::Num).unwrap_or(FVal::Err("#NUM!")))
            }
            "YEAR" | "MONTH" | "DAY" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match value.as_num().ok().and_then(excel_date_parts) {
                    Some((year, month, day)) => FVal::Num(match name {
                        "YEAR" => year as f64,
                        "MONTH" => month as f64,
                        _ => day as f64,
                    }),
                    None => FVal::Err("#NUM!"),
                })
            }
            "TIME" => {
                if args.len() != 3 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(hour), Some(minute), Some(second)) = (scalar_arg(&args, 0), scalar_arg(&args, 1), scalar_arg(&args, 2)) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let (Ok(hour), Ok(minute), Ok(second)) = (hour.as_num(), minute.as_num(), second.as_num()) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                if hour < 0.0 || minute < 0.0 || second < 0.0 { return Ok(FVal::Err("#NUM!")); }
                let seconds = (hour.trunc() * 3600.0 + minute.trunc() * 60.0 + second.trunc()).rem_euclid(86_400.0);
                Ok(FVal::Num(seconds / 86_400.0))
            }
            "HOUR" | "MINUTE" | "SECOND" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match value.as_num() {
                    Ok(number) if number >= 0.0 && number.is_finite() => {
                        let seconds = (number.fract() * 86_400.0).round() as i64;
                        FVal::Num(match name {
                            "HOUR" => (seconds / 3600) % 24,
                            "MINUTE" => (seconds / 60) % 60,
                            _ => seconds % 60,
                        } as f64)
                    }
                    Ok(_) => FVal::Err("#NUM!"),
                    Err(error) => FVal::Err(error),
                })
            }
            "DAYS" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(end), Some(start)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match (end.as_num(), start.as_num()) {
                    (Ok(end), Ok(start)) => FVal::Num((end - start).trunc()),
                    (Err(error), _) | (_, Err(error)) => FVal::Err(error),
                })
            }
            "WEEKDAY" | "WEEKNUM" => {
                if args.is_empty() || args.len() > 2 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let Ok(serial) = value.as_num() else { return Ok(FVal::Err("#VALUE!")); };
                let Some((year, _, _)) = excel_date_parts(serial) else { return Ok(FVal::Err("#NUM!")); };
                let return_type = match args.get(1) {
                    Some(EvalArg::Val(value)) => match value.as_num() { Ok(n) => n as i32, Err(error) => return Ok(FVal::Err(error)) },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return Ok(FVal::Err("#VALUE!")),
                    None => if name == "WEEKDAY" { 1 } else { 1 },
                };
                let day_serial = serial.floor() as i64;
                let sunday_zero = excel_weekday_sunday_zero(day_serial) as i32;
                if name == "WEEKDAY" {
                    let result = match return_type {
                        1 => sunday_zero + 1,
                        2 => (sunday_zero + 6).rem_euclid(7) + 1,
                        3 => (sunday_zero + 6).rem_euclid(7),
                        11..=17 => (sunday_zero - (return_type - 10).rem_euclid(7)).rem_euclid(7) + 1,
                        _ => return Ok(FVal::Err("#NUM!")),
                    };
                    Ok(FVal::Num(result as f64))
                } else {
                    if return_type != 1 && return_type != 2 { return Ok(FVal::Err("#NUM!")); }
                    let jan1 = excel_serial_from_date(year, 1, 1).unwrap_or(1.0).floor() as i64;
                    let jan1_sunday_zero = excel_weekday_sunday_zero(jan1);
                    let jan1_weekday = if return_type == 1 { jan1_sunday_zero } else { (jan1_sunday_zero + 6).rem_euclid(7) };
                    let day_of_year = day_serial - jan1 + 1;
                    Ok(FVal::Num(((day_of_year + jan1_weekday - 1) / 7 + 1) as f64))
                }
            }
            "DATEVALUE" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(parse_date_text(&value.as_text()).map(FVal::Num).unwrap_or(FVal::Err("#VALUE!")))
            }
            "EDATE" | "EOMONTH" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(start), Some(months)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(start), Ok(months)) = (start.as_num(), months.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(shift_excel_month(start, months.trunc() as i32, name == "EOMONTH")
                    .map(FVal::Num).unwrap_or(FVal::Err("#NUM!")))
            }
            "NETWORKDAYS.INTL" | "WORKDAY.INTL" => {
                let workday=name=="WORKDAY.INTL";
                if args.len()<2 || args.len()>4 {return Ok(FVal::Err("#VALUE!"));}
                let (Some(first),Some(second))=(scalar_arg(&args,0),scalar_arg(&args,1)) else{return Ok(FVal::Err("#VALUE!"));};
                let (Ok(first),Ok(second))=(first.as_num(),second.as_num()) else{return Ok(FVal::Err("#VALUE!"));};
                let valid=|n:f64|n.is_finite()&&n>=0.0&&n.floor()<=2_958_465.0;
                if !valid(first) {return Ok(FVal::Err("#NUM!"));}
                let weekend=parse_weekend_mask(args.get(2).and_then(|a|if let EvalArg::Val(v)=a{Some(v)}else{None}));
                let Ok(weekend)=weekend else{return Ok(FVal::Err(weekend.err().unwrap_or("#VALUE!")));};
                if weekend.iter().all(|day| *day) { return Ok(FVal::Err("#NUM!")); }
                let holiday_arg=args.get(3);
                let holidays:HashSet<i64>=if let Some(arg)=holiday_arg {
                    self.collect_all_values(std::slice::from_ref(arg)).into_iter().filter_map(|v|v.as_num().ok().filter(|n|valid(*n)).map(|n|n.floor() as i64)).collect()
                }else{HashSet::new()};
                let is_workday=|day:i64|!weekend[excel_weekday_sunday_zero(day) as usize]&&!holidays.contains(&day);
                if workday {
                    if !second.is_finite()||second.trunc().abs()>1_000_000.0{return Ok(FVal::Err("#NUM!"));}
                    let mut day=first.floor() as i64;
                    let mut remaining=second.trunc() as i64;
                    let direction=if remaining<0 {-1} else {1};
                    if remaining==0 && !is_workday(day) {
                        for _ in 0..1_000_000 {day+=1;if is_workday(day){break;}}
                    } else {
                        let mut steps=0usize;
                        while remaining!=0 {
                            day+=direction;steps+=1;
                            if steps>1_000_000{return Ok(FVal::Err("#NUM!"));}
                            if is_workday(day){remaining-=direction;}
                        }
                    }
                    if !(0..=2_958_465).contains(&day){Ok(FVal::Err("#NUM!"))}else{Ok(FVal::Num(day as f64))}
                } else {
                    if !valid(second){return Ok(FVal::Err("#NUM!"));}
                    let start=first.floor() as i64;let end=second.floor() as i64;
                    let direction=if end<start {-1.0}else{1.0};
                    let (low,high)=if end<start {(end,start)}else{(start,end)};
                    if high-low>1_000_000{return Ok(FVal::Err("#NUM!"));}
                    let count=(low..=high).filter(|day|is_workday(*day)).count() as f64;
                    Ok(FVal::Num(count*direction))
                }
            }
            "NETWORKDAYS" | "WORKDAY" => {
                if args.len() < 2 || args.len() > 3 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(first), Some(second)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(first), Ok(second)) = (first.as_num(), second.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                // Excel dates are limited to the 1900-01-01..9999-12-31 serial range.
                // Validate before converting f64 to i64: saturating casts can otherwise turn
                // infinities or out-of-range dates into plausible-looking day counts.
                let valid_date = |serial: f64| {
                    serial.is_finite() && serial >= 0.0 && serial.floor() <= 2_958_465.0
                };
                if !valid_date(first) || !valid_date(second) {
                    return Ok(FVal::Err("#NUM!"));
                }
                let holidays: HashSet<i64> = if let Some(arg) = args.get(2) {
                    self.collect_all_values(std::slice::from_ref(arg)).into_iter()
                        .filter_map(|value| value.as_num().ok()
                            .filter(|number| valid_date(*number))
                            .map(|number| number.floor() as i64))
                        .collect()
                } else { HashSet::new() };
                if name == "NETWORKDAYS" {
                    let start = first.floor() as i64;
                    let end = second.floor() as i64;
                    let direction = if end < start { -1.0 } else { 1.0 };
                    let (low, high) = if end < start { (end, start) } else { (start, end) };
                    let total_days = high - low + 1;
                    let full_weeks = total_days / 7;
                    let mut count = full_weeks * 5;
                    let remainder = total_days % 7;
                    for offset in 0..remainder {
                        if (1..=5).contains(&excel_weekday_sunday_zero(low + full_weeks * 7 + offset)) {
                            count += 1;
                        }
                    }
                    let holiday_weekdays = holidays.iter().filter(|day| {
                        **day >= low && **day <= high && (1..=5).contains(&excel_weekday_sunday_zero(**day))
                    }).count() as i64;
                    count -= holiday_weekdays;
                    Ok(FVal::Num(count as f64 * direction))
                } else {
                    let mut day = first.floor() as i64;
                    if !second.is_finite() || second.trunc().abs() > 1_000_000.0 {
                        return Ok(FVal::Err("#NUM!"));
                    }
                    let mut remaining = second.trunc() as i64;
                    let direction = if remaining < 0 { -1 } else { 1 };
                    while remaining != 0 {
                        day += direction;
                        let weekday = excel_weekday_sunday_zero(day);
                        if (1..=5).contains(&weekday) && !holidays.contains(&day) {
                            remaining -= direction;
                        }
                    }
                    if second == 0.0 {
                        let weekday = excel_weekday_sunday_zero(day);
                        if weekday == 0 || weekday == 6 || holidays.contains(&day) {
                            loop {
                                day += 1;
                                let weekday = excel_weekday_sunday_zero(day);
                                if (1..=5).contains(&weekday) && !holidays.contains(&day) { break; }
                            }
                        }
                    }
                    if !(0..=2_958_465).contains(&day) {
                        return Ok(FVal::Err("#NUM!"));
                    }
                    Ok(FVal::Num(day as f64))
                }
            }
            "XLOOKUP" => {
                if args.len()<3 || args.len()>6 {return Ok(FVal::Err("#VALUE!"));}
                let Some(lookup)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let (ls,lr0,lc0,lr1,lc1)=match Self::range_bounds(&args[1]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let (rs,rr0,rc0,rr1,rc1)=match Self::range_bounds(&args[2]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let vertical=lc0==lc1;
                if !vertical && lr0!=lr1 {return Ok(FVal::Err("#VALUE!"));}
                let length=if vertical {lr1-lr0+1}else{lc1-lc0+1};
                let return_length=if vertical {rr1.saturating_sub(rr0)+1}else{rc1.saturating_sub(rc0)+1};
                if return_length!=length {return Ok(FVal::Err("#VALUE!"));}
                let not_found=args.get(3).and_then(|a|if let EvalArg::Val(v)=a{Some(v)}else{None});
                let mode=args.get(4).and_then(|a|if let EvalArg::Val(v)=a{v.as_num().ok()}else{None}).unwrap_or(0.0) as i32;
                let search=args.get(5).and_then(|a|if let EvalArg::Val(v)=a{v.as_num().ok()}else{None}).unwrap_or(1.0) as i32;
                if ![-1,0,1,2].contains(&mode)||![-2,-1,1,2].contains(&search){return Ok(FVal::Err("#VALUE!"));}
                let mut offsets:Vec<usize>=(0..length).collect();if search==-1||search==-2{offsets.reverse();}
                let mut best:Option<(usize,FVal)>=None;
                for offset in offsets {
                    let row=if vertical {lr0+offset}else{lr0};
                    let col=if vertical {lc0}else{lc0+offset};
                    let candidate=self.eval_cell(ls,row,col).unwrap_or_else(|_|self.raw_cell_to_fval(ls,row,col));
                    let exact=if mode==2 {wildcard_match(&lookup.as_text(),&candidate.as_text())}else{compare_fvals(&candidate,lookup)==Some(std::cmp::Ordering::Equal)};
                    if exact {
                        let (rr,rc)=if vertical {(rr0+offset,rc0)}else{(rr0,rc0+offset)};
                        return Ok(self.eval_cell(rs,rr,rc).unwrap_or_else(|_|self.raw_cell_to_fval(rs,rr,rc)));
                    }
                    if mode==0||mode==2 {continue;}
                    let ord=compare_fvals(&candidate,lookup);
                    let eligible=if mode==-1 {matches!(ord,Some(std::cmp::Ordering::Less|std::cmp::Ordering::Equal))}
                        else {matches!(ord,Some(std::cmp::Ordering::Greater|std::cmp::Ordering::Equal))};
                    if eligible {
                        let replace=best.as_ref().is_none_or(|(_,current)|{
                            let ord=compare_fvals(&candidate,current);
                            if mode==-1 {ord==Some(std::cmp::Ordering::Greater)}else{ord==Some(std::cmp::Ordering::Less)}
                        });
                        if replace {best=Some((offset,candidate));}
                    }
                }
                if let Some((offset,_))=best {
                    let (rr,rc)=if vertical {(rr0+offset,rc0)}else{(rr0,rc0+offset)};
                    Ok(self.eval_cell(rs,rr,rc).unwrap_or_else(|_|self.raw_cell_to_fval(rs,rr,rc)))
                }else{Ok(not_found.map_or(FVal::Err("#N/A"),|v|v.clone()))}
            }
            "XMATCH" => {
                if args.len()<2||args.len()>4{return Ok(FVal::Err("#VALUE!"));}
                let Some(lookup)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let (sheet,r0,c0,r1,c1)=match Self::range_bounds(&args[1]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let vertical=c0==c1;if !vertical&&r0!=r1{return Ok(FVal::Err("#N/A"));}
                let length=if vertical {r1-r0+1}else{c1-c0+1};
                let mode=args.get(2).and_then(|a|if let EvalArg::Val(v)=a{v.as_num().ok()}else{None}).unwrap_or(0.0) as i32;
                let search=args.get(3).and_then(|a|if let EvalArg::Val(v)=a{v.as_num().ok()}else{None}).unwrap_or(1.0) as i32;
                if ![-1,0,1,2].contains(&mode)||![-1,1,2,-2].contains(&search){return Ok(FVal::Err("#VALUE!"));}
                let mut offsets:Vec<usize>=(0..length).collect();if search<0{offsets.reverse();}
                let mut best:Option<(usize,FVal)>=None;
                for offset in offsets {
                    let row=if vertical {r0+offset}else{r0};let col=if vertical {c0}else{c0+offset};
                    let value=self.eval_cell(sheet,row,col).unwrap_or_else(|_|self.raw_cell_to_fval(sheet,row,col));
                    let exact=if mode==2 {wildcard_match(&lookup.as_text(),&value.as_text())}else{compare_fvals(&value,lookup)==Some(std::cmp::Ordering::Equal)};
                    if exact{return Ok(FVal::Num((offset+1) as f64));}
                    if mode==0||mode==2{continue;}
                    let ord=compare_fvals(&value,lookup);
                    let eligible=if mode==-1 {matches!(ord,Some(std::cmp::Ordering::Less|std::cmp::Ordering::Equal))}else{matches!(ord,Some(std::cmp::Ordering::Greater|std::cmp::Ordering::Equal))};
                    if eligible {
                        let replace=best.as_ref().is_none_or(|(_,current)|{
                            let ord=compare_fvals(&value,current);
                            if mode==-1 {ord==Some(std::cmp::Ordering::Greater)}else{ord==Some(std::cmp::Ordering::Less)}
                        });
                        if replace{best=Some((offset,value));}
                    }
                }
                Ok(best.map(|(i,_)|FVal::Num((i+1) as f64)).unwrap_or(FVal::Err("#N/A")))
            }
            "LOOKUP" => {
                if !(2..=3).contains(&args.len()){return Ok(FVal::Err("#VALUE!"));}
                let Some(lookup)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let (sheet,r0,c0,r1,c1)=match Self::range_bounds(&args[1]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let vertical=c0==c1;if !vertical&&r0!=r1{return Ok(FVal::Err("#N/A"));}
                let length=if vertical {r1-r0+1}else{c1-c0+1};
                let result_bounds=if args.len()==3 {Some(match Self::range_bounds(&args[2]){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))})}else{None};
                if result_bounds.is_some_and(|(_,a,b,c,d)|if vertical {c.saturating_sub(a)+1!=length||d<b}else{d.saturating_sub(b)+1!=length||c<a}) {return Ok(FVal::Err("#VALUE!"));}
                let mut best:Option<(usize,FVal)>=None;
                for offset in 0..length {
                    let row=if vertical {r0+offset}else{r0};let col=if vertical {c0}else{c0+offset};
                    let value=self.eval_cell(sheet,row,col).unwrap_or_else(|_|self.raw_cell_to_fval(sheet,row,col));
                    if matches!(compare_fvals(&value,lookup),Some(std::cmp::Ordering::Less|std::cmp::Ordering::Equal)) {
                        if best.as_ref().is_none_or(|(_,current)|compare_fvals(&value,current)==Some(std::cmp::Ordering::Greater)){best=Some((offset,value));}
                    }
                }
                if let Some((offset,value))=best {
                    if let Some((rs,rr0,rc0,_,_))=result_bounds {
                        let (row,col)=if vertical {(rr0+offset,rc0)}else{(rr0,rc0+offset)};
                        Ok(self.eval_cell(rs,row,col).unwrap_or_else(|_|self.raw_cell_to_fval(rs,row,col)))
                    }else{Ok(value)}
                }else{Ok(FVal::Err("#N/A"))}
            }
            "INDEX" | "MATCH" | "VLOOKUP" | "HLOOKUP" => Ok(self.eval_lookup_function(name, &args)),
            "SUMPRODUCT" => Ok(self.eval_sumproduct(args)),
            "NA" => Ok(if args.is_empty() { FVal::Err("#N/A") } else { FVal::Err("#VALUE!") }),
            "ISERROR" | "ISERR" | "ISNA" | "ISBLANK" | "ISNUMBER" | "ISTEXT" | "ISLOGICAL" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let result = match name {
                    "ISERROR" => matches!(value, FVal::Err(_)),
                    "ISERR" => matches!(value, FVal::Err(error) if *error != "#N/A"),
                    "ISNA" => matches!(value, FVal::Err("#N/A")),
                    "ISBLANK" => matches!(value, FVal::Empty),
                    "ISNUMBER" => matches!(value, FVal::Num(_)),
                    "ISTEXT" => matches!(value, FVal::Text(_)),
                    "ISLOGICAL" => matches!(value, FVal::Bool(_)),
                    _ => false,
                };
                Ok(FVal::Bool(result))
            }
            "CEILING" | "FLOOR" | "MROUND" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(number), Some(significance)) = (scalar_arg(&args,0), scalar_arg(&args,1)) else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(number), Ok(significance)) = (number.as_num(), significance.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                if significance == 0.0 { return Ok(FVal::Num(0.0)); }
                if number != 0.0 && number.is_sign_positive() != significance.is_sign_positive() { return Ok(FVal::Err("#NUM!")); }
                let unit = significance.abs();
                let magnitude = number.abs() / unit;
                let rounded = match name {
                    "CEILING" => magnitude.ceil(),
                    "FLOOR" => magnitude.floor(),
                    _ => magnitude.round(),
                } * unit * number.signum();
                Ok(number_result(rounded))
            }
            "GCD" | "LCM" => {
                let values = match self.collect_numbers(&args) { Ok(v) if !v.is_empty() => v, Ok(_) => return Ok(FVal::Err("#VALUE!")), Err(e) => return Ok(FVal::Err(e)) };
                let mut result: u128 = if name == "GCD" { 0 } else { 1 };
                for value in values {
                    if !value.is_finite() || value < 0.0 || value.fract() != 0.0 || value > u64::MAX as f64 { return Ok(FVal::Err("#NUM!")); }
                    let mut n = value as u128;
                    if name == "GCD" {
                        let mut a=result; while n!=0 { let r=a%n; a=n; n=r; } result=a;
                    } else {
                        let mut a=result; let mut b=n; while b!=0 { let r=a%b; a=b; b=r; }
                        if a==0 { result=0; } else { result=result.checked_div(a).and_then(|v|v.checked_mul(n)).unwrap_or(u128::MAX); }
                    }
                    if result > 9_007_199_254_740_991u128 { return Ok(FVal::Err("#NUM!")); }
                }
                Ok(FVal::Num(result as f64))
            }
            "FACT" | "COMBIN" | "PERMUT" => {
                let expected = if name == "FACT" { 1 } else { 2 };
                if args.len() != expected { return Ok(FVal::Err("#VALUE!")); }
                let Some(first) = scalar_arg(&args,0) else { return Ok(FVal::Err("#VALUE!")); };
                let Ok(nf) = first.as_num() else { return Ok(FVal::Err("#VALUE!")); };
                let kf = if expected == 2 {
                    let Some(k) = scalar_arg(&args,1) else { return Ok(FVal::Err("#VALUE!")); };
                    match k.as_num() { Ok(v)=>v, Err(e)=>return Ok(FVal::Err(e)) }
                } else { 0.0 };
                if !nf.is_finite() || nf < 0.0 || nf.fract()!=0.0 || nf>170.0
                    || (expected==2 && (!kf.is_finite() || kf<0.0 || kf.fract()!=0.0 || kf>nf)) {
                    return Ok(FVal::Err("#NUM!"));
                }
                let n=nf as u32; let k=kf as u32;
                let mut result=1.0;
                match name {
                    "FACT" => for x in 2..=n { result*=x as f64; },
                    "PERMUT" => for x in (n-k+1)..=n { result*=x as f64; },
                    _ => { let m=k.min(n-k); for x in 1..=m { result=result*(n-m+x) as f64/x as f64; } }
                }
                Ok(number_result(result))
            }
            "EVEN" | "ODD" => {
                if args.len()!=1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(v)=scalar_arg(&args,0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match v.as_num() {
                    Ok(n) => { let a=n.abs(); let rounded=if name=="EVEN" { (a/2.0).ceil()*2.0 } else { ((a-1.0)/2.0).ceil().max(0.0)*2.0+1.0 }; number_result(rounded*n.signum()) },
                    Err(e)=>FVal::Err(e)
                })
            }
            "SUMSQ" => Ok(match self.collect_numbers(&args) {
                Ok(values) => number_result(values.iter().map(|v|v*v).sum()),
                Err(e) => FVal::Err(e),
            }),
            "RAND" => {
                if !args.is_empty() { return Ok(FVal::Err("#VALUE!")); }
                let nanos=std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d|d.as_nanos() as u64).unwrap_or(0);
                let mut x=nanos ^ ((std::process::id() as u64)<<32) ^ (&args as *const _ as usize as u64);
                x^=x>>12; x^=x<<25; x^=x>>27;
                Ok(FVal::Num((x.wrapping_mul(0x2545F4914F6CDD1D)>>11) as f64 / ((1u64<<53) as f64)))
            }
            "RANDBETWEEN" => {
                if args.len()!=2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(lo),Some(hi))=(scalar_arg(&args,0),scalar_arg(&args,1)) else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(lo),Ok(hi))=(lo.as_num(),hi.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                if !lo.is_finite() || !hi.is_finite() || lo.ceil()>hi.floor() { return Ok(FVal::Err("#NUM!")); }
                let low=lo.ceil() as i64; let high=hi.floor() as i64;
                if low < i32::MIN as i64 || high > i32::MAX as i64 {return Ok(FVal::Err("#NUM!"));}
                let seed=std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d|d.as_nanos() as u64).unwrap_or(0);
                let mut x=seed ^ (low as u64).rotate_left(17) ^ (high as u64);
                x^=x>>12; x^=x<<25; x^=x>>27;
                let span=(high as i128-low as i128+1) as u64;
                Ok(FVal::Num((low as i128+(x.wrapping_mul(0x2545F4914F6CDD1D) % span) as i128) as f64))
            }
            "STDEV.S" | "STDEV.P" | "VAR.S" | "VAR.P" => {
                let values=match self.collect_numbers(&args) {Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let sample=name.ends_with(".S");
                if values.is_empty() || (sample && values.len()<2) { return Ok(FVal::Err("#DIV/0!")); }
                let mean=values.iter().sum::<f64>()/values.len() as f64;
                let divisor=if sample {(values.len()-1) as f64} else {values.len() as f64};
                let variance=values.iter().map(|v|(v-mean).powi(2)).sum::<f64>()/divisor;
                Ok(number_result(if name.starts_with("STDEV") {variance.sqrt()} else {variance}))
            }
            "LARGE" | "SMALL" => {
                if args.len()!=2 { return Ok(FVal::Err("#VALUE!")); }
                let mut values=match self.collect_numbers(std::slice::from_ref(&args[0])) {Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let Some(karg)=scalar_arg(&args,1) else {return Ok(FVal::Err("#VALUE!"));};
                let Ok(k)=karg.as_num() else {return Ok(FVal::Err("#VALUE!"));};
                if k<1.0 || k.fract()!=0.0 || k>values.len() as f64 {return Ok(FVal::Err("#NUM!"));}
                values.sort_by(f64::total_cmp);
                let index=k as usize-1;
                Ok(FVal::Num(if name=="SMALL" {values[index]} else {values[values.len()-1-index]}))
            }
            "RANK.EQ" => {
                if !(2..=3).contains(&args.len()) {return Ok(FVal::Err("#VALUE!"));}
                let Some(number)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(number)=number.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                let values=match self.collect_numbers(std::slice::from_ref(&args[1])) {Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                let order=match args.get(2) {Some(EvalArg::Val(v))=>v.as_num().unwrap_or(0.0),Some(_)=>return Ok(FVal::Err("#VALUE!")),None=>0.0};
                if order!=0.0 && order!=1.0 {return Ok(FVal::Err("#VALUE!"));}
                let rank=1+values.iter().filter(|v|if order==0.0 {**v>number} else {**v<number}).count();
                Ok(FVal::Num(rank as f64))
            }
            "PERCENTILE.INC" | "QUARTILE.INC" => {
                let expected=if name=="PERCENTILE.INC" {2} else {2};
                if args.len()!=expected {return Ok(FVal::Err("#VALUE!"));}
                let mut values=match self.collect_numbers(std::slice::from_ref(&args[0])) {Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                if values.is_empty() {return Ok(FVal::Err("#NUM!"));}
                let Some(karg)=scalar_arg(&args,1) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(mut k)=karg.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                if name=="QUARTILE.INC" {if k<0.0||k>4.0||k.fract()!=0.0{return Ok(FVal::Err("#NUM!"));} k/=4.0;}
                if !(0.0..=1.0).contains(&k) {return Ok(FVal::Err("#NUM!"));}
                values.sort_by(f64::total_cmp);
                let position=k*(values.len()-1) as f64;
                let low=position.floor() as usize; let high=position.ceil() as usize;
                Ok(FVal::Num(values[low]+(values[high]-values[low])*(position-low as f64)))
            }
            "AVERAGEA" => {
                let values=self.collect_all_values_owned(args);
                let mut sum=0.0; let mut count=0usize;
                for value in values {match value {
                    FVal::Num(n)=>{sum+=n;count+=1;}
                    FVal::Bool(b)=>{sum+=if b {1.0}else{0.0};count+=1;}
                    FVal::Text(_)=>count+=1,
                    FVal::Err(e)=>return Ok(FVal::Err(e)),
                    FVal::Empty=>{}
                }}
                Ok(if count==0 {FVal::Err("#DIV/0!")} else {number_result(sum/count as f64)})
            }
            "SUBTOTAL" => {
                if args.len()<2 {return Ok(FVal::Err("#VALUE!"));}
                let Some(codearg)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(raw_code)=codearg.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                if !raw_code.is_finite() || raw_code.fract()!=0.0 {return Ok(FVal::Err("#VALUE!"));}
                let code=raw_code as u16;
                let code=if (101..=111).contains(&code) {code-100} else {code};
                let data=&args[1..];
                match code {
                    1 => { let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))}; if v.is_empty(){Ok(FVal::Err("#DIV/0!"))}else{Ok(number_result(v.iter().sum::<f64>()/v.len() as f64))} }
                    2 => match self.collect_numbers(data){Ok(v)=>Ok(FVal::Num(v.len() as f64)),Err(e)=>Ok(FVal::Err(e))},
                    3 => Ok(FVal::Num(self.collect_all_values(data).len() as f64)),
                    4|5 => {let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};Ok(FVal::Num(if code==4 {v.into_iter().reduce(f64::max).unwrap_or(0.0)}else{v.into_iter().reduce(f64::min).unwrap_or(0.0)}))},
                    6 => {let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};Ok(number_result(v.into_iter().product()))},
                    7|8|10|11 => {
                        let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};
                        let sample=code==7||code==10;
                        if v.is_empty() || (sample && v.len()<2) {return Ok(FVal::Err("#DIV/0!"));}
                        let mean=v.iter().sum::<f64>()/v.len() as f64;
                        let variance=v.iter().map(|x|(x-mean).powi(2)).sum::<f64>()/(if sample {(v.len()-1) as f64} else {v.len() as f64});
                        Ok(number_result(if code==7||code==8 {variance.sqrt()} else {variance}))
                    }
                    9 => {let v=match self.collect_numbers(data){Ok(v)=>v,Err(e)=>return Ok(FVal::Err(e))};Ok(number_result(v.into_iter().sum()))},
                    _=>Ok(FVal::Err("#VALUE!"))
                }
            }
            "XOR" => {
                if args.is_empty() {return Ok(FVal::Err("#VALUE!"));}
                let values=self.collect_all_values_owned(args);
                let mut parity=false;
                for value in values {
                    match value.as_bool() {
                        Ok(flag)=>parity^=flag,
                        Err(e)=>return Ok(FVal::Err(e)),
                    }
                }
                Ok(FVal::Bool(parity))
            }
            "TRUE" | "FALSE" => Ok(if args.is_empty() { FVal::Bool(name=="TRUE") } else { FVal::Err("#VALUE!") }),
            "TYPE" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                Ok(FVal::Num(match v {FVal::Num(_)=>1.0,FVal::Text(_)=>2.0,FVal::Bool(_)=>4.0,FVal::Err(_)=>16.0,FVal::Empty=>1.0}))
            }
            "ERROR.TYPE" => {
                if args.len()!=1 {return Ok(FVal::Err("#N/A"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#N/A"));};
                let code=match v {FVal::Err(e)=>match *e {"#NULL!"=>1.0,"#DIV/0!"=>2.0,"#VALUE!"=>3.0,"#REF!"=>4.0,"#NAME?"=>5.0,"#NUM!"=>6.0,"#N/A"=>7.0,_=>return Ok(FVal::Err("#N/A"))},_=>return Ok(FVal::Err("#N/A"))};
                Ok(FVal::Num(code))
            }
            "N" | "T" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                Ok(if name=="T" {match v {FVal::Text(t)=>FVal::Text(t.clone()),_=>FVal::Text(String::new())}}
                    else {match v {FVal::Num(n)=>FVal::Num(*n),FVal::Bool(b)=>FVal::Num(if *b {1.0}else{0.0}),FVal::Err(e)=>FVal::Err(e),_=>FVal::Num(0.0)}})
            }
            "ISNONTEXT" | "ISEVEN" | "ISODD" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                Ok(match name {
                    "ISNONTEXT"=>FVal::Bool(!matches!(v,FVal::Text(_))),
                    _=>match v.as_num(){Ok(n)=>{let integer=n.trunc() as i128;FVal::Bool(if name=="ISEVEN" {integer%2==0}else{integer%2!=0})},Err(_)=>FVal::Bool(false)}
                })
            }
            "TEXT" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(value), Some(fmt)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                let format = fmt.as_text();
                let Ok(number) = value.as_num() else {
                    return if format.contains('@') { Ok(FVal::Text(value.as_text())) } else { Ok(FVal::Err("#VALUE!")) };
                };
                if let Some(text) = format_excel_date_text(number, &format) {
                    return Ok(FVal::Text(text));
                }
                Ok(FVal::Text(format_excel_number_text(number, &format)))
            }
            "TEXTJOIN" => {
                if args.len()<3 {return Ok(FVal::Err("#VALUE!"));}
                let (Some(delimiter),Some(ignore))=(scalar_arg(&args,0),scalar_arg(&args,1)) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(ignore)=ignore.as_bool() else{return Ok(FVal::Err("#VALUE!"));};
                let delimiter=delimiter.as_text();
                let values=self.collect_all_values_owned(args.into_iter().skip(2).collect());
                let mut parts=Vec::new();
                for v in values {
                    if let FVal::Err(e)=&v {return Ok(FVal::Err(*e));}
                    if ignore && (matches!(v,FVal::Empty)||matches!(v,FVal::Text(ref t) if t.is_empty())) {continue;}
                    parts.push(v.as_text());
                }
                Ok(FVal::Text(parts.join(&delimiter)))
            }
            "NUMBERVALUE" => {
                if !(1..=3).contains(&args.len()) {return Ok(FVal::Err("#VALUE!"));}
                let Some(value)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let decimal=scalar_arg(&args,1).map(FVal::as_text).unwrap_or_else(||".".to_string());
                let group=scalar_arg(&args,2).map(FVal::as_text).unwrap_or_else(||",".to_string());
                if decimal==group || decimal.chars().count()!=1 || group.chars().count()>1 {return Ok(FVal::Err("#VALUE!"));}
                let mut text=value.as_text().trim().to_string();
                if !group.is_empty(){text=text.replace(&group,"");}
                if decimal!="." {text=text.replace(&decimal,".");}
                Ok(text.parse::<f64>().ok().filter(|v|v.is_finite()).map(FVal::Num).unwrap_or(FVal::Err("#VALUE!")))
            }
            "CHAR" | "UNICHAR" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                match v.as_num() {
                    Ok(n) if n.fract()==0.0 && n>=1.0 && n<=if name=="CHAR" {255.0}else{1_114_111.0} => {
                        if let Some(ch)=char::from_u32(n as u32) {Ok(FVal::Text(ch.to_string()))} else {Ok(FVal::Err("#VALUE!"))}
                    }
                    _=>Ok(FVal::Err("#VALUE!"))
                }
            }
            "CODE" | "UNICODE" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                Ok(v.as_text().chars().next().map(|ch|FVal::Num(ch as u32 as f64)).unwrap_or(FVal::Err("#VALUE!")))
            }
            "FIXED" => {
                if args.is_empty() || args.len()>3 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(number)=v.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                let decimals=match args.get(1){Some(EvalArg::Val(v))=>v.as_num().unwrap_or(2.0).trunc() as i32,None=>2,Some(_)=>return Ok(FVal::Err("#VALUE!"))};
                let commas=match args.get(2){Some(EvalArg::Val(v))=>!v.as_bool().unwrap_or(false),None=>true,Some(_)=>return Ok(FVal::Err("#VALUE!"))};
                if !(-15..=15).contains(&decimals){return Ok(FVal::Err("#VALUE!"));}
                let factor=10f64.powi(decimals.abs());
                let rounded=if decimals>=0 {(number*factor).round()/factor}else{(number/factor).round()*factor};
                Ok(FVal::Text(format_grouped_number(rounded,decimals.max(0) as usize,commas)))
            }
            "ASC" | "DBCS" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let converted:String=v.as_text().chars().map(|ch|{
                    if name=="DBCS" && ch==' ' {'\u{3000}'}
                    else if name=="DBCS" && ('!'..='~').contains(&ch) {char::from_u32(ch as u32+0xFEE0).unwrap_or(ch)}
                    else if name=="ASC" && ch=='\u{3000}' {' '}
                    else if name=="ASC" && ('\u{FF01}'..='\u{FF5E}').contains(&ch) {char::from_u32(ch as u32-0xFEE0).unwrap_or(ch)}
                    else {ch}
                }).collect();
                Ok(FVal::Text(converted))
            }
            "TODAY" | "NOW" => {
                if !args.is_empty(){return Ok(FVal::Err("#VALUE!"));}
                let unix=std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d|d.as_secs_f64()).unwrap_or(0.0);
                let serial=unix/86400.0+25569.0;
                Ok(FVal::Num(if name=="TODAY" {serial.floor()} else {serial}))
            }
            "ISOWEEKNUM" => {
                if args.len()!=1 {return Ok(FVal::Err("#VALUE!"));}
                let Some(v)=scalar_arg(&args,0) else{return Ok(FVal::Err("#VALUE!"));};
                let Ok(serial)=v.as_num() else{return Ok(FVal::Err("#VALUE!"));};
                let Some((year,_,_))=excel_date_parts(serial) else{return Ok(FVal::Err("#NUM!"));};
                let day=serial.floor() as i64;
                let weekday=(excel_weekday_sunday_zero(day)+6).rem_euclid(7);
                let thursday=day+(3-weekday as i64);
                let week_year=excel_date_parts(thursday as f64).map(|p|p.0).unwrap_or(year);
                let jan4=excel_serial_from_date(week_year,1,4).unwrap_or(1.0).floor() as i64;
                let jan4weekday=(excel_weekday_sunday_zero(jan4)+6).rem_euclid(7);
                Ok(FVal::Num(((day-jan4+jan4weekday)/7+1) as f64))
            }
            "PRODUCT" => Ok(match self.collect_numbers(&args) {
                Ok(numbers) => number_result(if numbers.is_empty() { 0.0 } else { numbers.into_iter().product() }),
                Err(error) => FVal::Err(error),
            }),
            "MEDIAN" => Ok(match self.collect_numbers(&args) {
                Ok(numbers) if numbers.is_empty() => FVal::Err("#NUM!"),
                Ok(mut numbers) => {
                    numbers.sort_by(f64::total_cmp);
                    let middle = numbers.len() / 2;
                    FVal::Num(if numbers.len() % 2 == 0 {
                        numbers[middle - 1] / 2.0 + numbers[middle] / 2.0
                    } else { numbers[middle] })
                }
                Err(error) => FVal::Err(error),
            }),
            "ROUNDUP" | "ROUNDDOWN" | "TRUNC" => {
                if args.is_empty() || args.len() > 2 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let digits = match args.get(1) {
                    Some(EvalArg::Val(value)) => match value.as_num() {
                        Ok(number) => number.trunc() as i32,
                        Err(error) => return Ok(FVal::Err(error)),
                    },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return Ok(FVal::Err("#VALUE!")),
                    None => 0,
                };
                match value.as_num() {
                    Err(error) => Ok(FVal::Err(error)),
                    Ok(number) => {
                        if !(-308..=308).contains(&digits) { return Ok(FVal::Err("#NUM!")); }
                        let factor = 10f64.powi(digits);
                        let scaled = number * factor;
                        if !scaled.is_finite() || !factor.is_finite() || factor == 0.0 {
                            return Ok(FVal::Err("#NUM!"));
                        }
                        let rounded = match name {
                            "ROUNDUP" => if scaled >= 0.0 { scaled.ceil() } else { scaled.floor() },
                            "ROUNDDOWN" | "TRUNC" => scaled.trunc(),
                            _ => scaled,
                        };
                        Ok(FVal::Num(rounded / factor))
                    }
                }
            }
            "SQRT" | "EXP" | "LN" | "LOG10" | "SIGN" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(match value.as_num() {
                    Err(error) => FVal::Err(error),
                    Ok(number) => match name {
                        "SQRT" if number < 0.0 => FVal::Err("#NUM!"),
                        "SQRT" => FVal::Num(number.sqrt()),
                        "EXP" => {
                            let result = number.exp();
                            if result.is_finite() { FVal::Num(result) } else { FVal::Err("#NUM!") }
                        }
                        "LN" if number <= 0.0 => FVal::Err("#NUM!"),
                        "LN" => FVal::Num(number.ln()),
                        "LOG10" if number <= 0.0 => FVal::Err("#NUM!"),
                        "LOG10" => FVal::Num(number.log10()),
                        "SIGN" => FVal::Num(if number > 0.0 { 1.0 } else if number < 0.0 { -1.0 } else { 0.0 }),
                        _ => FVal::Err("#VALUE!"),
                    }
                })
            }
            "POWER" | "LOG" => {
                if args.len() < 1 || args.len() > 2 || (name == "POWER" && args.len() != 2) {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let (Some(first), Some(second)) = (scalar_arg(&args, 0), if args.len() == 2 { scalar_arg(&args, 1) } else { None }) else {
                    if name == "LOG" && args.len() == 1 {
                        let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                        return Ok(match value.as_num() {
                            Ok(number) if number > 0.0 => FVal::Num(number.log10()),
                            Ok(_) => FVal::Err("#NUM!"),
                            Err(error) => FVal::Err(error),
                        });
                    }
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match (first.as_num(), second.as_num()) {
                    (Ok(base), Ok(exponent)) if name == "POWER" => {
                        let result = base.powf(exponent);
                        if result.is_finite() { FVal::Num(result) } else { FVal::Err("#NUM!") }
                    }
                    (Ok(number), Ok(base)) if number > 0.0 && base > 0.0 && base != 1.0 => FVal::Num(number.log(base)),
                    (Ok(_), Ok(_)) => FVal::Err("#NUM!"),
                    (Err(error), _) | (_, Err(error)) => FVal::Err(error),
                })
            }
            "PI" => Ok(if args.is_empty() { FVal::Num(std::f64::consts::PI) } else { FVal::Err("#VALUE!") }),
            "LEFT" | "RIGHT" | "MID" => {
                let valid = if name == "MID" { args.len() == 3 } else { (1..=2).contains(&args.len()) };
                if !valid { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let chars: Vec<char> = value.as_text().chars().collect();
                let (start, count) = if name == "MID" {
                    let (Some(start), Some(count)) = (scalar_arg(&args, 1), scalar_arg(&args, 2)) else { return Ok(FVal::Err("#VALUE!")); };
                    let (Ok(start), Ok(count)) = (start.as_num(), count.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                    if start < 1.0 || count < 0.0 { return Ok(FVal::Err("#VALUE!")); }
                    ((start as usize).saturating_sub(1), count as usize)
                } else {
                    let count = match args.get(1) {
                        Some(EvalArg::Val(value)) => match value.as_num() { Ok(n) if n >= 0.0 => n as usize, _ => return Ok(FVal::Err("#VALUE!")) },
                        Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return Ok(FVal::Err("#VALUE!")),
                        None => 1,
                    };
                    if name == "LEFT" { (0, count) } else { (chars.len().saturating_sub(count), count) }
                };
                Ok(FVal::Text(chars.into_iter().skip(start).take(count).collect()))
            }
            "REPT" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(value), Some(count)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                match count.as_num() {
                    Ok(n) if n >= 0.0 && n <= 100_000.0 => {
                        let text = value.as_text();
                        if text.len().saturating_mul(n as usize) > 1_000_000 { Ok(FVal::Err("#VALUE!")) }
                        else { Ok(FVal::Text(text.repeat(n as usize))) }
                    }
                    Ok(_) => Ok(FVal::Err("#VALUE!")),
                    Err(error) => Ok(FVal::Err(error)),
                }
            }
            "EXACT" => {
                if args.len() != 2 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(a), Some(b)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                Ok(FVal::Bool(a.as_text() == b.as_text()))
            }
            "PROPER" | "CLEAN" | "VALUE" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(value) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let text = value.as_text();
                match name {
                    "PROPER" => {
                        let mut new_word = true;
                        let converted: String = text.chars().map(|ch| {
                            if ch.is_alphanumeric() {
                                let result = if new_word { ch.to_uppercase().to_string() } else { ch.to_lowercase().to_string() };
                                new_word = false;
                                result
                            } else {
                                new_word = true;
                                ch.to_string()
                            }
                        }).collect();
                        Ok(FVal::Text(converted))
                    }
                    "CLEAN" => Ok(FVal::Text(text.chars().filter(|ch| !(*ch as u32 <= 0x1f || (0x7f..=0x9f).contains(&(*ch as u32)))).collect())),
                    _ => Ok(match text.trim().parse::<f64>() {
                        Ok(number) => FVal::Num(number),
                        Err(_) => FVal::Err("#VALUE!"),
                    }),
                }
            }
            "FIND" | "SEARCH" => {
                if args.len() < 2 || args.len() > 3 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(needle), Some(haystack)) = (scalar_arg(&args, 0), scalar_arg(&args, 1)) else { return Ok(FVal::Err("#VALUE!")); };
                let start = match args.get(2) {
                    Some(EvalArg::Val(value)) => match value.as_num() { Ok(n) if n >= 1.0 => n as usize, _ => return Ok(FVal::Err("#VALUE!")) },
                    Some(EvalArg::Range { .. }) | Some(EvalArg::Array { .. }) => return Ok(FVal::Err("#VALUE!")),
                    None => 1,
                };
                let source = haystack.as_text();
                let target = needle.as_text();
                let source_chars: Vec<char> = source.chars().collect();
                if start > source_chars.len() + 1 { return Ok(FVal::Err("#VALUE!")); }
                let remainder: String = source_chars.iter().skip(start - 1).collect();
                let (source_cmp, target_cmp) = if name == "SEARCH" {
                    (remainder.to_lowercase(), target.to_lowercase())
                } else { (remainder, target) };
                Ok(match source_cmp.find(&target_cmp) {
                    Some(byte_index) => FVal::Num(start as f64 + source_cmp[..byte_index].chars().count() as f64),
                    None => FVal::Err("#VALUE!"),
                })
            }
            "SUBSTITUTE" => {
                if args.len() < 3 || args.len() > 4 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(source), Some(old), Some(new)) = (scalar_arg(&args, 0), scalar_arg(&args, 1), scalar_arg(&args, 2)) else { return Ok(FVal::Err("#VALUE!")); };
                let source = source.as_text();
                let old = old.as_text();
                let new = new.as_text();
                if old.is_empty() { return Ok(FVal::Text(source)); }
                if let Some(EvalArg::Val(instance)) = args.get(3) {
                    let Ok(instance) = instance.as_num() else { return Ok(FVal::Err("#VALUE!")); };
                    if instance < 1.0 { return Ok(FVal::Err("#VALUE!")); }
                    let instance = instance.trunc() as usize;
                    let mut count = 0usize;
                    let mut output = String::new();
                    let mut rest = source.as_str();
                    while let Some(index) = rest.find(&old) {
                        output.push_str(&rest[..index]);
                        count += 1;
                        if count == instance { output.push_str(&new); }
                        else { output.push_str(&old); }
                        rest = &rest[index + old.len()..];
                    }
                    output.push_str(rest);
                    Ok(FVal::Text(output))
                } else if args.len() == 4 { Ok(FVal::Err("#VALUE!")) }
                else { Ok(FVal::Text(source.replace(&old, &new))) }
            }
            "REPLACE" => {
                if args.len() != 4 { return Ok(FVal::Err("#VALUE!")); }
                let (Some(source), Some(start), Some(count), Some(replacement)) =
                    (scalar_arg(&args, 0), scalar_arg(&args, 1), scalar_arg(&args, 2), scalar_arg(&args, 3))
                    else { return Ok(FVal::Err("#VALUE!")); };
                let (Ok(start), Ok(count)) = (start.as_num(), count.as_num()) else { return Ok(FVal::Err("#VALUE!")); };
                if start < 1.0 || count < 0.0 { return Ok(FVal::Err("#VALUE!")); }
                let chars: Vec<char> = source.as_text().chars().collect();
                let start = (start as usize).saturating_sub(1).min(chars.len());
                let end = start.saturating_add(count as usize).min(chars.len());
                let mut output: String = chars[..start].iter().collect();
                output.push_str(&replacement.as_text());
                output.extend(chars[end..].iter());
                Ok(FVal::Text(output))
            }
            "SUMIF" | "COUNTIF" | "AVERAGEIF" | "SUMIFS" | "COUNTIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => {
                Ok(self.eval_criteria_function(name, &args))
            }
            "SUM" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => number_result(nums.into_iter().sum()),
                Err(e) => FVal::Err(e),
            }),
            "AVERAGE" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => {
                    if nums.is_empty() {
                        FVal::Err("#DIV/0!")
                    } else {
                        number_result(nums.iter().sum::<f64>() / nums.len() as f64)
                    }
                }
                Err(e) => FVal::Err(e),
            }),
            "COUNT" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => FVal::Num(nums.len() as f64),
                Err(e) => FVal::Err(e),
            }),
            "COUNTA" => {
                let vals = self.collect_all_values_owned(args);
                let cnt = vals.into_iter().filter(|v| v.is_non_empty()).count();
                Ok(FVal::Num(cnt as f64))
            }
            "COUNTBLANK" => Ok(FVal::Num(self.count_blank(&args)? as f64)),
            "MIN" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => FVal::Num(nums.into_iter().reduce(f64::min).unwrap_or(0.0)),
                Err(e) => FVal::Err(e),
            }),
            "MAX" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => FVal::Num(nums.into_iter().reduce(f64::max).unwrap_or(0.0)),
                Err(e) => FVal::Err(e),
            }),
            "IF" => {
                if args.len() < 2 || args.len() > 3 {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let cond = match &args[0] {
                    EvalArg::Val(v) => v.as_bool(),
                    _ => Err("#VALUE!"),
                };
                match cond {
                    Ok(true) => match &args[1] {
                        EvalArg::Val(v) => Ok(v.clone()),
                        _ => Ok(FVal::Err("#VALUE!")),
                    },
                    Ok(false) => {
                        if let Some(EvalArg::Val(v)) = args.get(2) {
                            Ok(v.clone())
                        } else {
                            Ok(FVal::Bool(false))
                        }
                    }
                    Err(e) => Ok(FVal::Err(e)),
                }
            }
            "ROUND" => {
                if args.len() != 2 {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let (EvalArg::Val(v), EvalArg::Val(d)) = (&args[0], &args[1]) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                match (v.as_num(), d.as_num()) {
                    (Ok(num), Ok(digits)) => {
                        let factor = 10f64.powi(digits.trunc() as i32);
                        Ok(FVal::Num((num * factor).round() / factor))
                    }
                    (Err(e), _) | (_, Err(e)) => Ok(FVal::Err(e)),
                }
            }
            "ABS" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match v.as_num() {
                    Ok(n) => FVal::Num(n.abs()),
                    Err(e) => FVal::Err(e),
                })
            }
            "INT" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match v.as_num() {
                    Ok(n) => FVal::Num(n.floor()),
                    Err(e) => FVal::Err(e),
                })
            }
            "MOD" => {
                if args.len() != 2 {
                    return Ok(FVal::Err("#VALUE!"));
                }
                let (EvalArg::Val(a), EvalArg::Val(b)) = (&args[0], &args[1]) else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match (a.as_num(), b.as_num()) {
                    (Ok(_), Ok(0.0)) => FVal::Err("#DIV/0!"),
                    (Ok(na), Ok(nb)) => FVal::Num(na - nb * (na / nb).floor()),
                    (Err(e), _) | (_, Err(e)) => FVal::Err(e),
                })
            }
            "LEN" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(FVal::Num(v.as_text().chars().count() as f64))
            }
            "UPPER" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(FVal::Text(v.as_text().to_uppercase()))
            }
            "LOWER" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(FVal::Text(v.as_text().to_lowercase()))
            }
            "TRIM" => {
                if args.len() != 1 { return Ok(FVal::Err("#VALUE!")); }
                let Some(v) = scalar_arg(&args, 0) else { return Ok(FVal::Err("#VALUE!")); };
                let normalized = v.as_text().split(' ').filter(|part| !part.is_empty()).collect::<Vec<_>>().join(" ");
                Ok(FVal::Text(normalized))
            }
            "CONCAT" | "CONCATENATE" => {
                let vals = self.collect_all_values_owned(args);
                let mut out = String::new();
                for v in vals {
                    if let FVal::Err(e) = v {
                        return Ok(FVal::Err(e));
                    }
                    out.push_str(&v.as_text());
                }
                Ok(FVal::Text(out))
            }
            "AND" => {
                let vals = self.collect_all_values_owned(args);
                let mut res = true;
                for v in vals {
                    if matches!(v, FVal::Empty) {
                        continue;
                    }
                    match v.as_bool() {
                        Ok(b) => res &= b,
                        Err(e) => return Ok(FVal::Err(e)),
                    }
                }
                Ok(FVal::Bool(res))
            }
            "OR" => {
                let vals = self.collect_all_values_owned(args);
                let mut res = false;
                for v in vals {
                    if matches!(v, FVal::Empty) {
                        continue;
                    }
                    match v.as_bool() {
                        Ok(b) => res |= b,
                        Err(e) => return Ok(FVal::Err(e)),
                    }
                }
                Ok(FVal::Bool(res))
            }
            "NOT" => {
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(match v.as_bool() {
                    Ok(b) => FVal::Bool(!b),
                    Err(e) => FVal::Err(e),
                })
            }
            _ if !is_known_function_name(name) => Err(FormulaError::UnknownFunction { name: name.to_string() }),
            _ => Err(FormulaError::Unsupported { feature: format!("函数 {name} 尚未实现或当前参数形式不受支持") }),
        }
    }
}

fn parse_excel_format_condition(section: &str) -> Option<(&str, f64)> {
    let condition = section.strip_prefix('[')?.split_once(']')?.0;
    for operator in [">=", "<=", "<>", ">", "<", "="] {
        if let Some(value) = condition.strip_prefix(operator) {
            return value.trim().parse::<f64>().ok().map(|number| (operator, number));
        }
    }
    None
}

fn excel_format_condition_matches(number: f64, condition: (&str, f64)) -> bool {
    match condition.0 {
        ">=" => number >= condition.1,
        "<=" => number <= condition.1,
        ">" => number > condition.1,
        "<" => number < condition.1,
        "=" => number == condition.1,
        "<>" => number != condition.1,
        _ => false,
    }
}

fn select_excel_format_section<'a>(number: f64, sections: &'a [&'a str]) -> &'a str {
    if sections.iter().take(2).any(|section| parse_excel_format_condition(section).is_some()) {
        for section in sections.iter().take(2) {
            if let Some(condition) = parse_excel_format_condition(section) {
                if excel_format_condition_matches(number, condition) {
                    return section;
                }
            } else {
                return section;
            }
        }
        return sections.get(2).copied().unwrap_or_else(|| sections.last().copied().unwrap_or(""));
    }
    if number < 0.0 && sections.len() > 1 {
        sections[1]
    } else if number == 0.0 && sections.len() > 2 {
        sections[2]
    } else {
        sections.first().copied().unwrap_or("")
    }
}

/// Remove color/condition/locale directives while retaining elapsed-time tokens.
/// Currency symbols embedded in locale directives are preserved.
fn strip_excel_format_directives(format: &str) -> String {
    let chars: Vec<char> = format.chars().collect();
    let mut output = String::new();
    let mut index = 0usize;
    while index < chars.len() {
        if chars[index] == '[' {
            if let Some(relative_end) = chars[index + 1..].iter().position(|ch| *ch == ']') {
                let end = index + 1 + relative_end;
                let directive: String = chars[index + 1..end].iter().collect();
                let lower = directive.to_ascii_lowercase();
                let elapsed = matches!(lower.as_str(), "h" | "hh" | "m" | "mm" | "s" | "ss");
                if elapsed {
                    output.push('[');
                    output.push_str(&directive);
                    output.push(']');
                } else if let Some(locale) = directive.strip_prefix('$') {
                    let symbol = locale.split('-').next().unwrap_or("");
                    output.push_str(symbol);
                }
                index = end + 1;
                continue;
            }
        }
        output.push(chars[index]);
        index += 1;
    }
    output
}

fn format_excel_date_text(serial: f64, format: &str) -> Option<String> {
    let (year, month, day) = excel_date_parts(serial)?;
    let sections: Vec<&str> = format.split(';').collect();
    let selected = select_excel_format_section(serial, &sections);
    let normalized = strip_excel_format_directives(selected);
    let total_seconds = (serial * 86_400.0).round() as i64;
    let seconds = (serial.rem_euclid(1.0) * 86_400.0).round() as i64;
    let seconds = seconds.rem_euclid(86_400);
    let hour = (seconds / 3_600) as u32;
    let minute = ((seconds / 60) % 60) as u32;
    let second = (seconds % 60) as u32;
    let weekday = excel_weekday_sunday_zero(serial.floor() as i64) as usize;
    const MONTHS_SHORT: [&str; 12] = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
    const MONTHS_LONG: [&str; 12] = ["January","February","March","April","May","June","July","August","September","October","November","December"];
    const WEEKDAYS_SHORT: [&str; 7] = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"];
    const WEEKDAYS_LONG: [&str; 7] = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
    let chars: Vec<char> = normalized.chars().collect();
    let mut output = String::new();
    let mut index = 0usize;
    let mut time_context = false;
    let mut recognized_date_token = false;
    while index < chars.len() {
        if chars[index] == '"' {
            index += 1;
            while index < chars.len() && chars[index] != '"' {
                output.push(chars[index]);
                index += 1;
            }
            index += usize::from(index < chars.len());
            continue;
        }
        if chars[index] == '\\' {
            index += 1;
            if index < chars.len() { output.push(chars[index]); index += 1; }
            continue;
        }
        if chars[index] == '[' {
            if let Some(relative_end) = chars[index + 1..].iter().position(|ch| *ch == ']') {
                let end = index + 1 + relative_end;
                let token: String = chars[index + 1..end].iter().collect();
                let lower = token.to_ascii_lowercase();
                let count = lower.len();
                let elapsed_value = match lower.as_str() {
                    "h" | "hh" => Some(total_seconds / 3_600),
                    "m" | "mm" => Some(total_seconds / 60),
                    "s" | "ss" => Some(total_seconds),
                    _ => None,
                };
                if let Some(value) = elapsed_value {
                    recognized_date_token = true;
                    if count >= 2 {
                        output.push_str(&format!("{:02}", value));
                    } else {
                        output.push_str(&value.to_string());
                    }
                    time_context = true;
                    index = end + 1;
                    continue;
                }
            }
        }
        let remaining: String = chars[index..].iter().collect();
        let upper = remaining.to_ascii_uppercase();
        if upper.starts_with("AM/PM") {
            output.push_str(if hour % 24 < 12 { "AM" } else { "PM" });
            index += 5;
            continue;
        }
        let token = chars[index].to_ascii_lowercase();
        if matches!(token, 'y' | 'm' | 'd' | 'h' | 's') {
            recognized_date_token = true;
            let mut end = index + 1;
            while end < chars.len() && chars[end].to_ascii_lowercase() == token { end += 1; }
            let count = end - index;
            match token {
                'y' => {
                    let rendered = if count >= 4 { format!("{year:04}") } else { format!("{:02}", year.rem_euclid(100)) };
                    output.push_str(&rendered);
                    time_context = false;
                }
                'm' if time_context => {
                    let rendered = if count >= 2 { format!("{minute:02}") } else { minute.to_string() };
                    output.push_str(&rendered);
                }
                'm' => {
                    let value = match count {
                        4.. => MONTHS_LONG[(month.saturating_sub(1)) as usize],
                        3 => MONTHS_SHORT[(month.saturating_sub(1)) as usize],
                        2 => { output.push_str(&format!("{month:02}")); index = end; continue; }
                        _ => { output.push_str(&month.to_string()); index = end; continue; }
                    };
                    output.push_str(value);
                }
                'd' => {
                    let value = match count {
                        4.. => WEEKDAYS_LONG[weekday],
                        3 => WEEKDAYS_SHORT[weekday],
                        2 => { output.push_str(&format!("{day:02}")); index = end; time_context = false; continue; }
                        _ => { output.push_str(&day.to_string()); index = end; time_context = false; continue; }
                    };
                    output.push_str(value);
                    time_context = false;
                }
                'h' => {
                    let display_hour = if upper.contains("AM/PM") { ((hour + 11) % 12) + 1 } else { hour };
                    let rendered = if count >= 2 { format!("{display_hour:02}") } else { display_hour.to_string() };
                    output.push_str(&rendered);
                    time_context = true;
                }
                's' => {
                    let rendered = if count >= 2 { format!("{second:02}") } else { second.to_string() };
                    output.push_str(&rendered);
                    time_context = true;
                }
                _ => {}
            }
            index = end;
        } else {
            output.push(chars[index]);
            if chars[index] != ':' && chars[index] != ' ' { time_context = false; }
            index += 1;
        }
    }
    recognized_date_token.then_some(output)
}

fn format_excel_number_text(number: f64, format: &str) -> String {
    let sections: Vec<&str> = format.split(';').collect();
    let selected = select_excel_format_section(number, &sections);
    let normalized = strip_excel_format_directives(selected);
    if normalized.eq_ignore_ascii_case("general") || normalized == "@" {
        return number.to_string();
    }
    let negative = number < 0.0 && sections.len() == 1;
    let parenthesized = normalized.starts_with('(') && normalized.ends_with(')');
    let mut body = normalized.trim_matches(|ch: char| ch == '(' || ch == ')').trim().replace('@', "");
    let mut prefix = String::new();
    while body.chars().next().is_some_and(|ch| matches!(ch, '$' | '€' | '£' | '¥' | ' ')) {
        let ch = body.remove(0);
        prefix.push(ch);
    }
    let percent_count = body.chars().filter(|ch| *ch == '%').count();
    body = body.replace('%', "");
    let scaled = number.abs() * 100f64.powi(percent_count.min(3) as i32);
    if let Some((mantissa_format, _)) = body.split_once(['E', 'e']) {
        let decimals = mantissa_format.split_once('.')
            .map(|(_, fraction)| fraction.chars().filter(|ch| matches!(ch, '0' | '#')).count())
            .unwrap_or(0).min(15);
        let scientific = format!("{:.*E}", decimals, if parenthesized { number.abs() } else { number });
        let (mantissa, exponent) = scientific.split_once('E').unwrap_or((&scientific, "0"));
        let exponent_value = exponent.parse::<i32>().unwrap_or(0);
        return format!("{prefix}{mantissa}E{}{abs:02}", if exponent_value >= 0 { "+" } else { "-" }, abs = exponent_value.unsigned_abs());
    }
    let decimals = body.split_once('.')
        .map(|(_, fraction)| fraction.chars().filter(|ch| matches!(ch, '0' | '#')).count())
        .unwrap_or(0).min(15);
    let commas = body.contains(',');
    let formatted = format_grouped_number(if negative || parenthesized { scaled } else if number < 0.0 { -scaled } else { scaled }, decimals, commas);
    let formatted = if parenthesized && number < 0.0 { format!("({formatted})") } else { formatted };
    let sign = if negative && !parenthesized { "-" } else { "" };
    let suffix = if percent_count > 0 { "%".repeat(percent_count) } else { String::new() };
    format!("{sign}{prefix}{formatted}{suffix}")
}

fn excel_column_name(mut column: usize) -> String {
    let mut name = Vec::new();
    while column > 0 {
        let digit = (column - 1) % 26;
        name.push((b'A' + digit as u8) as char);
        column = (column - 1) / 26;
    }
    name.iter().rev().collect()
}

fn format_grouped_number(value: f64, decimals: usize, commas: bool) -> String {
    let raw=format!("{:.*}",decimals,value);
    if !commas {return raw;}
    let (sign,body)=if let Some(rest)=raw.strip_prefix('-'){("-",rest)}else{("",raw.as_str())};
    let (integer,fraction)=body.split_once('.').unwrap_or((body,""));
    let mut grouped=String::new();
    for (i,ch) in integer.chars().rev().enumerate() {
        if i>0 && i%3==0 {grouped.push(',');}
        grouped.push(ch);
    }
    let integer:String=grouped.chars().rev().collect();
    if fraction.is_empty(){format!("{sign}{integer}")}else{format!("{sign}{integer}.{fraction}")}
}

fn parse_weekend_mask(value: Option<&FVal>) -> Result<[bool; 7], &'static str> {
    let mut mask=[false;7];
    match value {
        None => {mask[0]=true;mask[6]=true;}
        Some(FVal::Text(pattern)) => {
            if pattern.chars().count()!=7 || !pattern.chars().all(|c|c=='0'||c=='1') {return Err("#VALUE!");}
            for (index,ch) in pattern.chars().enumerate() {
                if ch=='1' {let weekday=(index+1)%7;mask[weekday]=true;}
            }
        }
        Some(v) => {
            let code=v.as_num().map_err(|_|"#VALUE!")?;
            if code.fract()!=0.0 {return Err("#VALUE!");}
            match code as i32 {
                1=>{mask[0]=true;mask[6]=true;},
                2=>{mask[0]=true;mask[1]=true;},
                3=>{mask[1]=true;mask[2]=true;},
                4=>{mask[2]=true;mask[3]=true;},
                5=>{mask[3]=true;mask[4]=true;},
                6=>{mask[4]=true;mask[5]=true;},
                7=>{mask[5]=true;mask[6]=true;},
                11..=17=>mask[code as usize-11]=true,
                _=>return Err("#NUM!"),
            }
        }
    }
    Ok(mask)
}

fn days_from_civil(year: i32, month: u32, day: u32) -> i64 {
    let year = year - if month <= 2 { 1 } else { 0 };
    let era = if year >= 0 { year } else { year - 399 } / 400;
    let year_of_era = year - era * 400;
    let month_prime = month as i32 + if month > 2 { -3 } else { 9 };
    let day_of_year = (153 * month_prime + 2) / 5 + day as i32 - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era as i64 * 146_097 + day_of_era as i64 - 719_468
}

fn civil_from_days(days: i64) -> (i32, u32, u32) {
    let days = days + 719_468;
    let era = if days >= 0 { days } else { days - 146_096 } / 146_097;
    let day_of_era = (days - era * 146_097) as i32;
    let year_of_era = (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let mut year = year_of_era + era as i32 * 400;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month_prime = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * month_prime + 2) / 5 + 1;
    let month = month_prime + if month_prime < 10 { 3 } else { -9 };
    year += if month <= 2 { 1 } else { 0 };
    (year, month as u32, day as u32)
}

fn excel_serial_from_date(year: i32, month: i32, day: i32) -> Option<f64> {
    let month_index = month as i64 - 1;
    let year = year as i64 + month_index.div_euclid(12);
    let month = month_index.rem_euclid(12) as u32 + 1;
    if !(1900..=9999).contains(&year) || day < -31 || day > 366 { return None; }
    if year == 1900 && month == 2 && day == 29 { return Some(60.0); }
    let base = days_from_civil(1899, 12, 31);
    let target = days_from_civil(year as i32, month, 1) + day as i64 - 1;
    let serial = target - base;
    Some((serial + if target >= days_from_civil(1900, 3, 1) { 1 } else { 0 }) as f64)
}

fn excel_date_parts(serial: f64) -> Option<(i32, u32, u32)> {
    if !serial.is_finite() || !(0.0..=2_958_465.0).contains(&serial) { return None; }
    let whole = serial.floor() as i64;
    if whole == 60 { return Some((1900, 2, 29)); }
    let adjusted = if whole > 60 { whole - 1 } else { whole };
    Some(civil_from_days(days_from_civil(1899, 12, 31) + adjusted))
}

fn excel_weekday_sunday_zero(serial: i64) -> i64 {
    let corrected = serial - if serial > 60 { 1 } else { 0 };
    corrected.rem_euclid(7)
}

fn days_in_month(year: i32, month: u32) -> u32 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if year % 400 == 0 || (year % 4 == 0 && year % 100 != 0) => 29,
        2 => 28,
        _ => 30,
    }
}

fn shift_excel_month(serial: f64, months: i32, end_of_month: bool) -> Option<f64> {
    let (year, month, day) = excel_date_parts(serial)?;
    let index = year.checked_mul(12)?.checked_add(month as i32 - 1)?.checked_add(months)?;
    let target_year = index.div_euclid(12);
    let target_month = index.rem_euclid(12) as u32 + 1;
    let target_day = if end_of_month { days_in_month(target_year, target_month) } else { day.min(days_in_month(target_year, target_month)) };
    excel_serial_from_date(target_year, target_month as i32, target_day as i32)
}

fn parse_date_text(value: &str) -> Option<f64> {
    let parts: Vec<_> = value.trim().split(['-', '/', '.']).collect();
    if parts.len() != 3 { return None; }
    let (year, month, day) = if parts[0].len() >= 4 {
        (parts[0].parse::<i32>().ok()?, parts[1].parse::<i32>().ok()?, parts[2].parse::<i32>().ok()?)
    } else {
        let month = parts[0].parse::<i32>().ok()?;
        let day = parts[1].parse::<i32>().ok()?;
        let mut year = parts[2].parse::<i32>().ok()?;
        if year < 100 { year += if year < 30 { 2000 } else { 1900 }; }
        (year, month, day)
    };
    excel_serial_from_date(year, month, day)
}

fn scalar_arg(args: &[EvalArg], index: usize) -> Option<&FVal> {
    match args.get(index) {
        Some(EvalArg::Val(value)) => Some(value),
        _ => None,
    }
}

fn criteria_matches(value: &FVal, criteria: &FVal) -> bool {
    let raw = criteria.as_text();
    let error_code = match raw.trim().to_ascii_uppercase().as_str() {
        "#NULL!" => Some("#NULL!"), "#DIV/0!" => Some("#DIV/0!"), "#VALUE!" => Some("#VALUE!"),
        "#REF!" => Some("#REF!"), "#NAME?" => Some("#NAME?"), "#NUM!" => Some("#NUM!"),
        "#N/A" => Some("#N/A"), "#SPILL!" => Some("#SPILL!"), "#CALC!" => Some("#CALC!"),
        _ => None,
    };
    if let Some(expected) = error_code {
        return matches!(value, FVal::Err(actual) if actual.eq_ignore_ascii_case(expected));
    }
    if let FVal::Err(expected) = criteria {
        return matches!(value, FVal::Err(actual) if actual.eq_ignore_ascii_case(expected));
    }
    if let FVal::Err(_) = value { return false; }
    let (operator, expected) = if let Some(rest) = raw.strip_prefix(">=") {
        (">=", rest)
    } else if let Some(rest) = raw.strip_prefix("<=") {
        ("<=", rest)
    } else if let Some(rest) = raw.strip_prefix("<>") {
        ("<>", rest)
    } else if let Some(rest) = raw.strip_prefix('>') {
        (">", rest)
    } else if let Some(rest) = raw.strip_prefix('<') {
        ("<", rest)
    } else if let Some(rest) = raw.strip_prefix('=') {
        ("=", rest)
    } else {
        ("=", raw.as_str())
    };

    let expected_number = parse_excel_number(expected);
    let actual_number = match value {
        FVal::Num(number) => Some(*number),
        FVal::Bool(boolean) => Some(if *boolean { 1.0 } else { 0.0 }),
        FVal::Empty => Some(0.0),
        FVal::Text(text) => parse_excel_number(text),
        FVal::Err(_) => None,
    };
    if let (Some(actual), Some(wanted)) = (actual_number, expected_number) {
        return match operator {
            "=" => actual == wanted,
            "<>" => actual != wanted,
            ">" => actual > wanted,
            ">=" => actual >= wanted,
            "<" => actual < wanted,
            "<=" => actual <= wanted,
            _ => false,
        };
    }

    let actual = value.as_text().to_lowercase();
    let wanted = expected.to_lowercase();
    if wanted.contains('*') || wanted.contains('?') || wanted.contains('~') {
        let matched = wildcard_match(&wanted, &actual);
        return if operator == "<>" { !matched } else { matched };
    }
    let equal = actual == wanted;
    match operator {
        "=" => equal,
        "<>" => !equal,
        ">" => actual > wanted,
        ">=" => actual >= wanted,
        "<" => actual < wanted,
        "<=" => actual <= wanted,
        _ => false,
    }
}

fn wildcard_match(pattern: &str, text: &str) -> bool {
    let pattern = pattern.to_lowercase();
    let text = text.to_lowercase();
    let mut tokens = Vec::new();
    let mut chars = pattern.chars();
    while let Some(ch) = chars.next() {
        if ch == '~' {
            tokens.push((chars.next().unwrap_or('~'), false));
        } else {
            tokens.push((ch, ch == '*' || ch == '?'));
        }
    }
    let text: Vec<char> = text.chars().collect();
    let mut previous = vec![false; text.len() + 1];
    previous[0] = true;
    for (token, is_wildcard) in tokens {
        let mut current = vec![false; text.len() + 1];
        if is_wildcard && token == '*' {
            current[0] = previous[0];
            for index in 1..=text.len() {
                current[index] = previous[index] || current[index - 1];
            }
        } else {
            for index in 1..=text.len() {
                current[index] = previous[index - 1]
                    && (is_wildcard && token == '?' || token == text[index - 1]);
            }
        }
        previous = current;
    }
    previous[text.len()]
}

fn compare_fvals(a: &FVal, b: &FVal) -> Option<std::cmp::Ordering> {
    use std::cmp::Ordering;
    let rank = |v: &FVal| match v { FVal::Num(_) | FVal::Empty => 0, FVal::Text(_) => 1, FVal::Bool(_) => 2, FVal::Err(_) => 3 };
    match (a,b) {
        (FVal::Num(x),FVal::Num(y)) => x.partial_cmp(y),
        (FVal::Num(x),FVal::Empty) => x.partial_cmp(&0.0),
        (FVal::Empty,FVal::Num(y)) => 0.0f64.partial_cmp(y),
        (FVal::Empty,FVal::Empty) => Some(Ordering::Equal),
        (FVal::Text(x),FVal::Text(y)) => Some(x.to_lowercase().cmp(&y.to_lowercase())),
        (FVal::Empty,FVal::Text(y)) => Some(String::new().cmp(&y.to_lowercase())),
        (FVal::Text(x),FVal::Empty) => Some(x.to_lowercase().cmp(&String::new())),
        (FVal::Bool(x),FVal::Bool(y)) => Some(x.cmp(y)),
        _ => { let (ra,rb)=(rank(a),rank(b)); if ra!=rb {Some(ra.cmp(&rb))}
            else if ra==0 { let x=match a {FVal::Empty=>0.0,FVal::Num(n)=>*n,_=>0.0}; let y=match b {FVal::Empty=>0.0,FVal::Num(n)=>*n,_=>0.0}; x.partial_cmp(&y) }
            else {Some(a.as_text().to_lowercase().cmp(&b.as_text().to_lowercase()))} }
    }
}
fn cmp_vals(a: &FVal, b: &FVal, op_code: u8) -> FVal {
    if let FVal::Err(e)=a {return FVal::Err(e);}
    if let FVal::Err(e)=b {return FVal::Err(e);}
    let ord = compare_fvals(a,b);
    let Some(o) = ord else {
        return FVal::Bool(false);
    };
    let res = match op_code {
        0 => o == std::cmp::Ordering::Equal,
        1 => o != std::cmp::Ordering::Equal,
        2 => o == std::cmp::Ordering::Less,
        3 => o != std::cmp::Ordering::Greater,
        4 => o == std::cmp::Ordering::Greater,
        _ => o != std::cmp::Ordering::Less,
    };
    FVal::Bool(res)
}

/// 将计算缓存中的结果写回工作簿单元格。
fn apply_formula_results(
    workbook: &mut WorkbookData,
    coords: &[CellKey],
    cache: &HashMap<CellKey, Result<FVal, FormulaError>>,
) {
    for &(sheet_idx, r, c) in coords {
        if let Some(Ok(val)) = cache.get(&(sheet_idx, r, c)) {
            let Some(sheet) = workbook.sheets.get_mut(sheet_idx) else { continue; };
            if sheet.rows.len() <= r { sheet.rows.resize_with(r + 1, Vec::new); }
            if sheet.rows[r].len() <= c { sheet.rows[r].resize_with(c + 1, CellValue::default); }
            let style_idx = sheet.rows[r][c].style_idx;
            let (text, kind) = match val {
                FVal::Num(n) if !n.is_finite() => ("#NUM!".to_string(), CellKind::Error),
                FVal::Num(n) => (format_formula_cell_number(*n), CellKind::Number),
                FVal::Text(s) => (s.clone(), CellKind::Text),
                FVal::Bool(b) => (if *b { "TRUE" } else { "FALSE" }.to_string(), CellKind::Bool),
                FVal::Empty => (String::new(), CellKind::Empty),
                FVal::Err(e) => ((*e).to_string(), CellKind::Error),
            };
            sheet.rows[r][c] = CellValue { text, kind, style_idx, date_serial: None };
            sheet.col_count = sheet.col_count.max(c + 1);
        }
    }
}

/// 完整重建依赖图并重新计算整个工作簿。
pub fn recalculate_workbook_with_graph(
    workbook: &mut WorkbookData,
    graph: &mut FormulaDependencyGraph,
) {
    let coords: Vec<CellKey> = workbook.sheets.iter().enumerate()
        .flat_map(|(sheet_idx, sheet)| sheet.formulas.keys()
            .map(move |&(r, c)| (sheet_idx, r, c)))
        .collect();

    graph.cache.clear();
    graph.token_cache.clear();
    graph.static_dependents.clear();
    graph.static_range_dependents.clear();
    graph.static_range_index.clear();
    graph.dependents.clear();
    graph.range_dependents.clear();
    graph.range_index.clear();

    // 先按公式文本静态建图，不依赖 IF/IFERROR/IFNA 本次实际执行了哪个分支。
    for &(sheet_idx, row, col) in &coords {
        if let Some(formula) = workbook.sheets
            .get(sheet_idx)
            .and_then(|sheet| sheet.formulas.get(&(row, col)))
        {
            let expr = formula.trim().trim_start_matches('=');
            let tokenized = match graph.token_cache.get(expr) {
                Some(cached) => cached.clone(),
                None => {
                    let tokenized = tokenize(expr).map(Arc::new);
                    graph.token_cache.insert(expr.to_string(), tokenized.clone());
                    tokenized
                }
            };
            if let Ok(tokens) = tokenized {
                extract_static_dependencies(
                    workbook,
                    (sheet_idx, row, col),
                    &tokens,
                    &mut graph.static_dependents,
                    &mut graph.static_range_dependents,
                    &mut graph.static_range_index,
                );
            }
        }
    }

    graph.last_recalculated_count = coords.len();
    if coords.is_empty() {
        graph.valid = true;
        return;
    }

    let mut visiting = HashSet::new();
    {
        let FormulaDependencyGraph { cache, token_cache, dependents, range_dependents, range_index, .. } = graph;
        let mut eval = Evaluator {
            workbook,
            current_sheet_idx: 0,
            current_formula: None,
            cache,
            token_cache,
            dependents,
            range_dependents,
            range_index,
            visiting: &mut visiting,
        };
        for &(sheet_idx, r, c) in &coords {
            let _ = eval.eval_cell(sheet_idx, r, c);
        }
    }
    graph.valid = true;
    apply_formula_results(workbook, &coords, &graph.cache);
}

/// 仅重算发生变化的输入单元格所影响的公式及其下游依赖。
/// 公式内容或表格结构发生变化时，调用方必须改用完整重算以重建依赖图。
pub fn recalculate_workbook_incremental_with_kind(
    workbook: &mut WorkbookData,
    graph: &mut FormulaDependencyGraph,
    changed_sheet: usize,
    changed_row: usize,
    changed_col: usize,
    changed_kind: ChangeKind,
) {
    if changed_kind != ChangeKind::Value {
        recalculate_workbook_with_graph(workbook, graph);
        return;
    }
    if !graph.valid {
        recalculate_workbook_with_graph(workbook, graph);
        return;
    }

    // 输入单元格本身也会被 Evaluator 缓存；先移除旧值，避免下游公式读到修改前的缓存。
    graph.cache.remove(&(changed_sheet, changed_row, changed_col));

    let mut affected = HashSet::new();
    let mut pending = vec![(changed_sheet, changed_row, changed_col)];
    while let Some(key) = pending.pop() {
        // 静态依赖是主要失效依据；动态依赖作为补充，两者共同传播传递依赖。
        for dependency_map in [&graph.static_dependents, &graph.dependents] {
            if let Some(dependents) = dependency_map.get(&key) {
                for &dependent in dependents {
                    if workbook.sheets.get(dependent.0)
                        .is_some_and(|sheet| sheet.formulas.contains_key(&(dependent.1, dependent.2)))
                        && affected.insert(dependent)
                    {
                        pending.push(dependent);
                    }
                }
            }
        }
        for formula in query_range_index(&graph.static_range_index, key.0, key.1, key.2)
            .into_iter()
            .chain(query_range_index(&graph.range_index, key.0, key.1, key.2))
        {
            if workbook.sheets.get(formula.0)
                .is_some_and(|sheet| sheet.formulas.contains_key(&(formula.1, formula.2)))
                && affected.insert(formula)
            {
                pending.push(formula);
            }
        }
    }

    if affected.is_empty() {
        graph.last_recalculated_count = 0;
        return;
    }
    let mut coords: Vec<CellKey> = affected.into_iter().collect();
    coords.sort_unstable();
    graph.last_recalculated_count = coords.len();
    for key in &coords {
        graph.cache.remove(key);
    }

    let mut visiting = HashSet::new();
    {
        let FormulaDependencyGraph { cache, token_cache, dependents, range_dependents, range_index, .. } = graph;
        let mut eval = Evaluator {
            workbook,
            current_sheet_idx: 0,
            current_formula: None,
            cache,
            token_cache,
            dependents,
            range_dependents,
            range_index,
            visiting: &mut visiting,
        };
        for &(sheet_idx, r, c) in &coords {
            let _ = eval.eval_cell(sheet_idx, r, c);
        }
    }
    apply_formula_results(workbook, &coords, &graph.cache);
}

/// 兼容旧调用方：默认认为只修改了单元格值。
pub fn recalculate_workbook_incremental(
    workbook: &mut WorkbookData,
    graph: &mut FormulaDependencyGraph,
    changed_sheet: usize,
    changed_row: usize,
    changed_col: usize,
) {
    recalculate_workbook_incremental_with_kind(
        workbook, graph, changed_sheet, changed_row, changed_col, ChangeKind::Value,
    );
}

/// 兼容旧测试：不保留缓存的完整重算入口。
#[cfg(test)]
pub fn recalculate_workbook(workbook: &mut WorkbookData) {
    recalculate_workbook_with_graph(workbook, &mut FormulaDependencyGraph::default());
}


#[cfg(test)]
mod ref_error_tests {
    use super::recalculate_workbook;
    use super::wildcard_match;
    use crate::model::{CellKind, CellValue, SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn incremental_recalculation_updates_only_dependent_formula_chain() {
        use super::{recalculate_workbook_incremental, recalculate_workbook_with_graph, FormulaDependencyGraph};

        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "Sheet1");
        set_value(&mut workbook.sheets[sheet], 0, 0, "1");
        set_formula(&mut workbook.sheets[sheet], 0, 1, "=A1+1");
        set_formula(&mut workbook.sheets[sheet], 0, 2, "=B1+1");
        set_formula(&mut workbook.sheets[sheet], 0, 3, "=10+1");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[sheet].rows[0][1].text, "2");
        assert_eq!(workbook.sheets[sheet].rows[0][2].text, "3");
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "11");

        set_value(&mut workbook.sheets[sheet], 0, 0, "5");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 0, 0);

        assert_eq!(workbook.sheets[sheet].rows[0][1].text, "6");
        assert_eq!(workbook.sheets[sheet].rows[0][2].text, "7");
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "11");
        assert_eq!(graph.last_recalculated_count, 2, "only B1 and C1 should be recalculated");
    }

    #[test]
    fn incremental_recalculation_tracks_cross_sheet_range_dependencies() {
        use super::{recalculate_workbook_incremental, recalculate_workbook_with_graph, FormulaDependencyGraph};

        let mut workbook = WorkbookData::default();
        let summary = add_sheet(&mut workbook, "Summary");
        let data = add_sheet(&mut workbook, "Data Sheet");
        set_value(&mut workbook.sheets[data], 0, 0, "1");
        set_value(&mut workbook.sheets[data], 0, 1, "2");
        set_value(&mut workbook.sheets[data], 1, 0, "3");
        set_value(&mut workbook.sheets[data], 1, 1, "4");
        set_formula(
            &mut workbook.sheets[summary],
            0,
            0,
            "=SUM('Data Sheet'!A1:B2)",
        );

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "10");

        set_value(&mut workbook.sheets[data], 1, 1, "9");
        recalculate_workbook_incremental(&mut workbook, &mut graph, data, 1, 1);

        assert_eq!(workbook.sheets[summary].rows[0][0].text, "15");
        assert_eq!(graph.last_recalculated_count, 1, "only the dependent summary formula should be recalculated");
    }

    #[test]
    fn ref_error_is_evaluated_as_excel_error_value() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "Sheet1");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=#REF!");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[idx].rows[0][0].kind, CellKind::Error);
        assert_eq!(workbook.sheets[idx].rows[0][0].text, "#REF!");
    }

    #[test]
    fn ref_error_propagates_through_arithmetic() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "Sheet1");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=#REF!+1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[idx].rows[0][0].kind, CellKind::Error);
        assert_eq!(workbook.sheets[idx].rows[0][0].text, "#REF!");
    }

    #[test]
    fn evaluates_unquoted_cross_sheet_reference() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let second = add_sheet(&mut workbook, "Sheet2");
        set_value(&mut workbook.sheets[second], 0, 0, "41");
        set_formula(&mut workbook.sheets[first], 0, 0, "=Sheet2!A1+1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].text, "42");
    }

    #[test]
    fn evaluates_quoted_sheet_names_and_escaped_apostrophes() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let spaced = add_sheet(&mut workbook, "销售 数据");
        let escaped = add_sheet(&mut workbook, "客户'资料");
        set_value(&mut workbook.sheets[spaced], 2, 1, "12");
        set_value(&mut workbook.sheets[escaped], 0, 0, "30");
        set_formula(&mut workbook.sheets[first], 0, 0, "='销售 数据'!B3+'客户''资料'!A1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].text, "42");
    }

    #[test]
    fn evaluates_sum_over_cross_sheet_range() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let second = add_sheet(&mut workbook, "Sheet2");
        set_value(&mut workbook.sheets[second], 0, 0, "1");
        set_value(&mut workbook.sheets[second], 0, 1, "2");
        set_value(&mut workbook.sheets[second], 1, 0, "3");
        set_value(&mut workbook.sheets[second], 1, 1, "4");
        set_formula(&mut workbook.sheets[first], 0, 0, "=SUM(Sheet2!A1:B2)");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].text, "10");
    }

    #[test]
    fn unsupported_formula_preserves_cached_error_and_error_code_propagates() {
        let mut workbook = WorkbookData::default();
        let sheet_idx = add_sheet(&mut workbook, "S");
        {
            let sheet = &mut workbook.sheets[sheet_idx];
            set_value(sheet, 0, 0, "#N/A");
            sheet.rows[0][0].kind = CellKind::Error;
            sheet.formulas.insert((0, 0), "=UNKNOWN_FUNCTION(1)".to_string());
            set_formula(sheet, 0, 1, "=A1");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[sheet_idx];
        assert_eq!(sheet.rows[0][0].text, "#N/A");
        assert_eq!(sheet.rows[0][0].kind, CellKind::Error);
        assert_eq!(sheet.rows[0][1].text, "#N/A");
        assert_eq!(sheet.rows[0][1].kind, CellKind::Error);
    }

    #[test]
    fn date_references_use_serial_values_and_mod_matches_excel_sign_rules() {
        let mut workbook = WorkbookData::default();
        let sheet_idx = add_sheet(&mut workbook, "S");
        {
            let sheet = &mut workbook.sheets[sheet_idx];
            let mut date = CellValue::infer_from_text("2026-12-15".to_string());
            date.kind = CellKind::Date;
            date.date_serial = Some(46371.0);
            sheet.rows.resize_with(1, Vec::new);
            sheet.rows[0].resize_with(3, CellValue::default);
            sheet.rows[0][0] = date;
            set_formula(sheet, 0, 1, "A1+1");
            set_formula(sheet, 0, 2, "MOD(-3,2)");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[sheet_idx];
        assert_eq!(sheet.rows[0][1].text, "46372");
        assert_eq!(sheet.rows[0][2].text, "1");
    }

    #[test]
    fn missing_sheet_returns_ref_error() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        set_formula(&mut workbook.sheets[first], 0, 0, "=Missing!A1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].kind, CellKind::Error);
        assert_eq!(workbook.sheets[first].rows[0][0].text, "#REF!");
    }

    #[test]
    fn detects_cross_sheet_circular_references() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let second = add_sheet(&mut workbook, "Sheet2");
        set_formula(&mut workbook.sheets[first], 0, 0, "=Sheet2!A1");
        set_formula(&mut workbook.sheets[second], 0, 0, "=Sheet1!A1");

        recalculate_workbook(&mut workbook);

        assert_eq!(workbook.sheets[first].rows[0][0].text, "#CYCLE!");
        assert_eq!(workbook.sheets[second].rows[0][0].text, "#CYCLE!");
    }
    #[test]
    fn if_and_error_handlers_evaluate_only_the_selected_branch() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=IF(1=1,10,1/0)");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=IF(1=0,UNKNOWN_FUNCTION(1),5)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=IFERROR(1/0,42)");
        set_formula(&mut workbook.sheets[idx], 0, 3, "=IFERROR(10,UNKNOWN_FUNCTION(1))");
        set_formula(&mut workbook.sheets[idx], 0, 4, "=IFNA(1/0,99)");
        set_formula(&mut workbook.sheets[idx], 0, 5, "=IFNA(NA(),99)");

        recalculate_workbook(&mut workbook);

        let sheet = &workbook.sheets[idx];
        assert_eq!(sheet.rows[0][0].text, "10");
        assert_eq!(sheet.rows[0][1].text, "5");
        assert_eq!(sheet.rows[0][2].text, "42");
        assert_eq!(sheet.rows[0][3].text, "10");
        assert_eq!(sheet.rows[0][4].text, "#DIV/0!");
        assert_eq!(sheet.rows[0][5].text, "99");
    }

    #[test]
    fn evaluates_if_aggregate_functions_with_comparison_and_wildcard_criteria() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        {
            let sheet = &mut workbook.sheets[idx];
            for (row, number, amount, label) in [
                (0, "1", "10", "apple"),
                (1, "2", "20", "apricot"),
                (2, "2", "30", "berry"),
                (3, "3", "40", "apple"),
            ] {
                set_value(sheet, row, 0, number);
                set_value(sheet, row, 1, amount);
                set_value(sheet, row, 2, label);
            }
            set_formula(sheet, 0, 3, "=SUMIF(A1:A4,\">1\",B1:B4)");
            set_formula(sheet, 1, 3, "=COUNTIF(A1:A4,2)");
            set_formula(sheet, 2, 3, "=AVERAGEIF(A1:A4,\">1\",B1:B4)");
            set_formula(sheet, 3, 3, "=SUMIFS(B1:B4,A1:A4,\">1\",C1:C4,\"a*\")");
            set_formula(sheet, 4, 3, "=COUNTIFS(A1:A4,\">=2\",C1:C4,\"a*\")");
            set_formula(sheet, 5, 3, "=AVERAGEIFS(B1:B4,A1:A4,\">1\",C1:C4,\"a*\")");
            set_formula(sheet, 6, 3, "=MAXIFS(B1:B4,A1:A4,\">1\",C1:C4,\"a*\")");
            set_formula(sheet, 7, 3, "=MINIFS(B1:B4,A1:A4,\">1\",C1:C4,\"a*\")");
            set_formula(sheet, 8, 3, "=COUNTIF(C1:C4,\"a*\")");
        }

        recalculate_workbook(&mut workbook);

        let sheet = &workbook.sheets[idx];
        assert_eq!(sheet.rows[0][3].text, "90");
        assert_eq!(sheet.rows[1][3].text, "2");
        assert_eq!(sheet.rows[2][3].text, "30");
        assert_eq!(sheet.rows[3][3].text, "60");
        assert_eq!(sheet.rows[4][3].text, "2");
        assert_eq!(sheet.rows[5][3].text, "30");
        assert_eq!(sheet.rows[6][3].text, "40");
        assert_eq!(sheet.rows[7][3].text, "20");
        assert_eq!(sheet.rows[8][3].text, "3");
    }

    #[test]
    fn evaluates_common_math_and_text_functions() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=ROUNDUP(1.231,2)");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=ROUNDDOWN(-1.239,2)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=TRUNC(-1.239,2)");
        set_formula(&mut workbook.sheets[idx], 0, 3, "=SQRT(81)");
        set_formula(&mut workbook.sheets[idx], 0, 4, "=POWER(2,8)");
        set_formula(&mut workbook.sheets[idx], 0, 5, "=LOG(1000)");
        set_formula(&mut workbook.sheets[idx], 0, 6, "=LEFT(\"Spreadsheet\",5)");
        set_formula(&mut workbook.sheets[idx], 0, 7, "=RIGHT(\"Spreadsheet\",4)");
        set_formula(&mut workbook.sheets[idx], 0, 8, "=MID(\"Spreadsheet\",6,3)");
        set_formula(&mut workbook.sheets[idx], 0, 9, "=PROPER(\"hello WORLD\")");
        set_formula(&mut workbook.sheets[idx], 0, 10, "=FIND(\"sheet\",\"Spreadsheet\")");
        set_formula(&mut workbook.sheets[idx], 0, 11, "=SUBSTITUTE(\"a-b-a\",\"a\",\"x\",2)");
        set_formula(&mut workbook.sheets[idx], 0, 12, "=ISNUMBER(123)");
        set_formula(&mut workbook.sheets[idx], 0, 13, "=ISNA(NA())");

        recalculate_workbook(&mut workbook);

        let row = &workbook.sheets[idx].rows[0];
        assert_eq!(row[0].text, "1.24");
        assert_eq!(row[1].text, "-1.23");
        assert_eq!(row[2].text, "-1.23");
        assert_eq!(row[3].text, "9");
        assert_eq!(row[4].text, "256");
        assert_eq!(row[5].text, "3");
        assert_eq!(row[6].text, "Sprea");
        assert_eq!(row[7].text, "heet");
        assert_eq!(row[8].text, "dsh");
        assert_eq!(row[9].text, "Hello World");
        assert_eq!(row[10].text, "7");
        assert_eq!(row[11].text, "a-b-x");
        assert_eq!(row[12].text, "TRUE");
        assert_eq!(row[13].text, "TRUE");
    }

    #[test]
    fn evaluates_index_match_vlookup_hlookup_and_sumproduct() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        {
            let sheet = &mut workbook.sheets[idx];
            for (row, key, amount) in [(0, "A", "10"), (1, "B", "20"), (2, "C", "30")] {
                set_value(sheet, row, 0, key);
                set_value(sheet, row, 1, amount);
            }
            set_value(sheet, 3, 0, "1");
            set_value(sheet, 3, 1, "2");
            set_value(sheet, 4, 0, "3");
            set_value(sheet, 4, 1, "4");
            set_formula(sheet, 0, 3, "=INDEX(B1:B3,2)");
            set_formula(sheet, 1, 3, "=MATCH(\"B\",A1:A3,0)");
            set_formula(sheet, 2, 3, "=VLOOKUP(\"C\",A1:B3,2,FALSE)");
            set_formula(sheet, 3, 3, "=HLOOKUP(2,A4:B5,2,FALSE)");
            set_formula(sheet, 4, 3, "=SUMPRODUCT(A4:B5)");
            set_formula(sheet, 5, 3, "=SUMPRODUCT(A4:A5,B4:B5)");
        }

        recalculate_workbook(&mut workbook);

        let sheet = &workbook.sheets[idx];
        assert_eq!(sheet.rows[0][3].text, "20");
        assert_eq!(sheet.rows[1][3].text, "2");
        assert_eq!(sheet.rows[2][3].text, "30");
        assert_eq!(sheet.rows[3][3].text, "4");
        assert_eq!(sheet.rows[4][3].text, "10");
        assert_eq!(sheet.rows[5][3].text, "14");
    }

    #[test]
    fn counta_counts_formula_empty_text_while_countblank_counts_it_as_blank() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=IF(TRUE,\"\",\"x\")");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=COUNTA(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=COUNTBLANK(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 3, "=TRIM(\"  a   b  \")");

        recalculate_workbook(&mut workbook);

        let row = &workbook.sheets[idx].rows[0];
        assert_eq!(row[0].kind, CellKind::Text);
        assert_eq!(row[1].text, "1");
        assert_eq!(row[2].text, "1");
        assert_eq!(row[3].text, "a b");
    }

    #[test]
    fn evaluates_excel_date_and_workday_functions() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=DATE(2024,2,29)");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=YEAR(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=MONTH(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 3, "=DAY(A1)");
        set_formula(&mut workbook.sheets[idx], 0, 4, "=WEEKDAY(A1,2)");
        set_formula(&mut workbook.sheets[idx], 0, 5, "=DATE(1900,2,29)");
        set_formula(&mut workbook.sheets[idx], 0, 6, "=DATEVALUE(\"2024-02-29\")");
        set_formula(&mut workbook.sheets[idx], 0, 7, "=EOMONTH(DATE(2024,1,1),1)");
        set_formula(&mut workbook.sheets[idx], 0, 8, "=NETWORKDAYS(DATE(2024,3,1),DATE(2024,3,4))");
        set_formula(&mut workbook.sheets[idx], 0, 9, "=WORKDAY(DATE(2024,3,1),1)");
        set_formula(&mut workbook.sheets[idx], 0, 10, "=HOUR(TIME(12,30,0))");

        recalculate_workbook(&mut workbook);

        let row = &workbook.sheets[idx].rows[0];
        assert_eq!(row[0].text, "45351");
        assert_eq!(row[1].text, "2024");
        assert_eq!(row[2].text, "2");
        assert_eq!(row[3].text, "29");
        assert_eq!(row[4].text, "4");
        assert_eq!(row[5].text, "60");
        assert_eq!(row[6].text, "45351");
        assert_eq!(row[7].text, "45351");
        assert_eq!(row[8].text, "2");
        assert_eq!(row[9].text, "45355");
        assert_eq!(row[10].text, "12");
    }

    #[test]
    fn if_supports_omitted_true_and_false_arguments() {
        let mut workbook = WorkbookData::default();
        let idx = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[idx], 0, 0, "=IF(TRUE,,9)");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=IF(FALSE,9,)");
        set_formula(&mut workbook.sheets[idx], 0, 2, "=IF(FALSE,,9)");

        recalculate_workbook(&mut workbook);

        let row = &workbook.sheets[idx].rows[0];
        assert_eq!(row[0].text, "0");
        assert_eq!(row[1].text, "FALSE");
        assert_eq!(row[2].text, "9");
    }

    #[test]
    fn wildcard_criteria_support_tilde_escaped_metacharacters() {
        assert!(wildcard_match("a~*", "a*"));
        assert!(!wildcard_match("a~*", "abc"));
        assert!(wildcard_match("a?c", "abc"));
        assert!(wildcard_match("a*c", "abbbc"));
    }

}


#[cfg(test)]
mod formula_conformance_matrix_tests {
    use super::recalculate_workbook;
    use crate::model::{CellKind, SheetData, WorkbookData};

    fn new_sheet() -> (WorkbookData, usize) {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Conformance".to_string();
        workbook.sheets.push(sheet);
        (workbook, 0)
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn aggregation_functions_handle_numbers_text_and_blank_cells() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_value(sheet, 0, 0, "2");
            set_value(sheet, 1, 0, "3");
            sheet.rows[1][0].kind = CellKind::Text;
            set_value(sheet, 3, 0, "4");

            for (row, formula) in [
                (0, "=SUM(A1:A4)"),
                (1, "=AVERAGE(A1:A4)"),
                (2, "=COUNT(A1:A4)"),
                (3, "=COUNTA(A1:A4)"),
                (4, "=COUNTBLANK(A1:A4)"),
                (5, "=MIN(A1:A4)"),
                (6, "=MAX(A1:A4)"),
                (7, "=MEDIAN(A1:A4)"),
                (8, "=PRODUCT(A1:A4)"),
            ] {
                set_formula(sheet, row, 2, formula);
            }
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        let expected = ["6", "3", "2", "3", "1", "2", "4", "3", "8"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn logical_and_error_predicate_functions_cover_common_error_types() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_value(sheet, 0, 0, "#N/A");
            sheet.rows[0][0].kind = CellKind::Error;
            for (row, formula) in [
                (0, "=IFERROR(A1,7)"),
                (1, "=IFNA(A1,8)"),
                (2, "=ISERROR(A1)"),
                (3, "=ISERR(1/0)"),
                (4, "=ISNA(A1)"),
                (5, "=AND(TRUE,1,NOT(FALSE))"),
                (6, "=OR(FALSE,0,1)"),
                (7, "=NOT(0)"),
            ] {
                set_formula(sheet, row, 2, formula);
            }
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        let expected = ["7", "8", "TRUE", "TRUE", "TRUE", "TRUE", "TRUE", "TRUE"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn text_functions_support_unicode_case_and_instance_replacement() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            for (row, formula) in [
                (0, "=LEN(\"中文A\")"),
                (1, "=LEFT(\"中文A\",2)"),
                (2, "=RIGHT(\"中文A\",1)"),
                (3, "=MID(\"中文A\",2,2)"),
                (4, "=LOWER(\"AbC\")"),
                (5, "=UPPER(\"aBc\")"),
                (6, "=EXACT(\"Ab\",\"ab\")"),
                (7, "=SEARCH(\"S\",\"Spreadsheet\")"),
                (8, "=FIND(\"S\",\"Spreadsheet\")"),
                (9, "=SUBSTITUTE(\"a-b-a\",\"a\",\"x\",2)"),
                (10, "=REPLACE(\"abcdef\",2,3,\"X\")"),
                (11, "=REPT(\"ab\",3)"),
                (12, "=VALUE(\" 12.5 \")"),
            ] {
                set_formula(sheet, row, 2, formula);
            }
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        let expected = ["3", "中文", "A", "文A", "abc", "ABC", "FALSE", "1", "1", "a-b-x", "aXef", "ababab", "12.5"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn date_functions_cover_weekdays_holidays_and_serial_arithmetic() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_formula(sheet, 0, 2, "=DAYS(DATE(2024,3,10),DATE(2024,3,1))");
            set_formula(sheet, 1, 2, "=WEEKDAY(DATE(2024,3,3),2)");
            set_formula(sheet, 2, 2, "=NETWORKDAYS(DATE(2024,3,1),DATE(2024,3,8),DATE(2024,3,4))");
            set_formula(sheet, 3, 2, "=WORKDAY(DATE(2024,3,1),2,DATE(2024,3,4))");
            set_formula(sheet, 4, 2, "=TIME(25,0,0)");
            set_formula(sheet, 5, 2, "=MINUTE(TIME(12,34,56))");
            set_formula(sheet, 6, 2, "=SECOND(TIME(12,34,56))");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        // Friday + two workdays, skipping the Monday holiday, is Wednesday 2024-03-06.
        let expected = ["9", "7", "5", "45357", "0.0416666666666667", "34", "56"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn incremental_recalculation_tracks_blank_cells_inside_formula_ranges() {
        use super::{recalculate_workbook_incremental, recalculate_workbook_with_graph, FormulaDependencyGraph};
        let (mut workbook, idx) = new_sheet();
        set_value(&mut workbook.sheets[idx], 0, 0, "1");
        set_formula(&mut workbook.sheets[idx], 0, 1, "=COUNTBLANK(A1:A5)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[idx].rows[0][1].text, "4");

        set_value(&mut workbook.sheets[idx], 2, 0, "9");
        recalculate_workbook_incremental(&mut workbook, &mut graph, idx, 2, 0);
        assert_eq!(workbook.sheets[idx].rows[0][1].text, "3");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn countblank_includes_cells_outside_the_used_range() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_value(sheet, 0, 0, "1");
            set_formula(sheet, 1, 0, "=IF(TRUE,\"\",\"x\")");
            set_formula(sheet, 0, 2, "=COUNTBLANK(A1:A10)");
            set_formula(sheet, 1, 2, "=COUNTBLANK(C5:D7)");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        assert_eq!(sheet.rows[0][2].text, "9", "A1:A10 contains one value and nine blanks");
        assert_eq!(sheet.rows[1][2].text, "6", "a range outside used cells is entirely blank");
    }

    #[test]
    fn remaining_math_text_type_and_week_functions_are_covered() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_formula(sheet, 0, 2, "=ABS(-3)");
            set_formula(sheet, 1, 2, "=INT(-3.2)");
            set_formula(sheet, 2, 2, "=ROUND(1.236,2)");
            set_formula(sheet, 3, 2, "=PI()");
            set_formula(sheet, 4, 2, "=EXP(0)");
            set_formula(sheet, 5, 2, "=LN(EXP(1))");
            set_formula(sheet, 6, 2, "=LOG10(100)");
            set_formula(sheet, 7, 2, "=SIGN(-5)");
            set_formula(sheet, 8, 2, "=CONCAT(\"a\",\"b\",1)");
            set_formula(sheet, 9, 2, "=CONCATENATE(\"x\",\"y\")");
            set_formula(sheet, 10, 2, "=ISBLANK(A20)");
            set_formula(sheet, 11, 2, "=ISTEXT(\"text\")");
            set_formula(sheet, 12, 2, "=ISLOGICAL(TRUE)");
            set_formula(sheet, 13, 2, "=WEEKNUM(DATE(2024,1,1),2)");
            set_formula(sheet, 14, 2, "=EDATE(DATE(2024,1,31),1)");
            set_formula(sheet, 15, 2, "=CONCAT(PI())");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        let expected = ["3", "-4", "1.24", "3.14159265358979", "1", "1", "2", "-1", "ab1", "xy", "TRUE", "TRUE", "TRUE", "1", "45351", "3.14159265358979"];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(sheet.rows[row][2].text, *value, "formula result mismatch at C{}", row + 1);
        }
    }

    #[test]
    fn networkdays_and_workday_reject_invalid_excel_date_serials() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            for (row, formula) in [
                (0, "=NETWORKDAYS(-1,1)"),
                (1, "=NETWORKDAYS(1,2958466)"),
                (2, "=WORKDAY(-1,1)"),
                (3, "=WORKDAY(2958465,1)"),
                (4, "=WORKDAY(1,1000001)"),
                (5, "=NETWORKDAYS(2958465.5,2958465.75)"),
                (6, "=WORKDAY(2958465.5,0)"),
            ] {
                set_formula(sheet, row, 2, formula);
            }
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        for row in 0..5 {
            assert_eq!(sheet.rows[row][2].kind, CellKind::Error);
            assert_eq!(sheet.rows[row][2].text, "#NUM!", "invalid date should fail at C{}", row + 1);
        }
        assert_eq!(sheet.rows[5][2].text, "1", "time fractions on the final supported date remain valid");
        assert_eq!(sheet.rows[6][2].text, "2958465", "WORKDAY truncates a valid date-time serial to its date");
    }

    #[test]
    fn lookup_functions_return_not_available_for_missing_exact_matches() {
        let (mut workbook, idx) = new_sheet();
        {
            let sheet = &mut workbook.sheets[idx];
            set_value(sheet, 0, 0, "A");
            set_value(sheet, 0, 1, "10");
            set_value(sheet, 1, 0, "B");
            set_value(sheet, 1, 1, "20");
            set_formula(sheet, 0, 3, "=VLOOKUP(\"Z\",A1:B2,2,FALSE)");
            set_formula(sheet, 1, 3, "=MATCH(\"Z\",A1:A2,0)");
            set_formula(sheet, 2, 3, "=INDEX(B1:B2,3)");
        }

        recalculate_workbook(&mut workbook);
        let sheet = &workbook.sheets[idx];
        for row in 0..2 {
            assert_eq!(sheet.rows[row][3].kind, CellKind::Error);
            assert_eq!(sheet.rows[row][3].text, "#N/A", "lookup error mismatch at D{}", row + 1);
        }
        assert_eq!(sheet.rows[2][3].kind, CellKind::Error);
        assert_eq!(sheet.rows[2][3].text, "#REF!", "INDEX out-of-range should return #REF!");
    }
}


#[cfg(test)]
mod static_dependency_tests {
    use super::{
        recalculate_workbook_incremental, recalculate_workbook_with_graph,
        recalculate_workbook, FormulaDependencyGraph,
    };
    use crate::model::{CellKind, SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_bool(sheet: &mut SheetData, row: usize, col: usize, value: bool) {
        set_value(sheet, row, col, if value { "TRUE" } else { "FALSE" });
        sheet.rows[row][col].kind = CellKind::Bool;
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn if_unselected_scalar_branch_is_a_static_dependency() {
        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "S");
        set_value(&mut workbook.sheets[sheet], 0, 0, "1");
        set_value(&mut workbook.sheets[sheet], 0, 1, "2");
        set_value(&mut workbook.sheets[sheet], 0, 2, "3");
        set_formula(&mut workbook.sheets[sheet], 0, 3, "=IF(A1>0,B1,C1)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "2");

        set_value(&mut workbook.sheets[sheet], 0, 2, "99");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 0, 2);

        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "2");
        assert_eq!(graph.last_recalculated_count, 1, "C1 must invalidate D1 although IF selected B1");
    }

    #[test]
    fn if_range_dependency_survives_both_true_and_false_branches() {
        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "S");
        set_bool(&mut workbook.sheets[sheet], 0, 0, true);
        set_value(&mut workbook.sheets[sheet], 0, 1, "1");
        set_value(&mut workbook.sheets[sheet], 1, 1, "2");
        set_value(&mut workbook.sheets[sheet], 2, 1, "3");
        set_formula(&mut workbook.sheets[sheet], 0, 3, "=IF(A1,SUM(B1:B3),0)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "6");

        set_value(&mut workbook.sheets[sheet], 1, 1, "20");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 1, 1);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "24");
        assert_eq!(graph.last_recalculated_count, 1);

        set_bool(&mut workbook.sheets[sheet], 0, 0, false);
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 0, 0);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "0");

        set_value(&mut workbook.sheets[sheet], 1, 1, "30");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 1, 1);
        assert_eq!(workbook.sheets[sheet].rows[0][3].text, "0");
        assert_eq!(graph.last_recalculated_count, 1, "range dependency must remain active after switching to FALSE");
    }

    #[test]
    fn iferror_and_ifna_fallback_references_are_static_dependencies() {
        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "S");
        set_value(&mut workbook.sheets[sheet], 0, 0, "10");
        set_value(&mut workbook.sheets[sheet], 0, 1, "20");
        set_formula(&mut workbook.sheets[sheet], 0, 2, "=IFERROR(A1,B1)");
        set_formula(&mut workbook.sheets[sheet], 1, 2, "=IFNA(A2,B2)");
        set_value(&mut workbook.sheets[sheet], 1, 0, "11");
        set_value(&mut workbook.sheets[sheet], 1, 1, "21");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[sheet].rows[0][2].text, "10");
        assert_eq!(workbook.sheets[sheet].rows[1][2].text, "11");

        set_value(&mut workbook.sheets[sheet], 0, 1, "99");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 0, 1);
        assert_eq!(workbook.sheets[sheet].rows[0][2].text, "10");
        assert_eq!(graph.last_recalculated_count, 1);

        set_value(&mut workbook.sheets[sheet], 1, 1, "88");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sheet, 1, 1);
        assert_eq!(workbook.sheets[sheet].rows[1][2].text, "11");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn static_scanner_handles_absolute_cross_sheet_and_quoted_sheet_ranges() {
        let mut workbook = WorkbookData::default();
        let main = add_sheet(&mut workbook, "Main");
        let sales = add_sheet(&mut workbook, "销售 数据");
        set_value(&mut workbook.sheets[main], 0, 0, "1");
        set_value(&mut workbook.sheets[sales], 0, 0, "2");
        set_value(&mut workbook.sheets[sales], 1, 1, "3");
        set_formula(&mut workbook.sheets[main], 0, 2, "=IF(A1>0,$A$1,SUM('销售 数据'!$A$1:$B$2))");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[main].rows[0][2].text, "1");

        set_value(&mut workbook.sheets[sales], 1, 1, "30");
        recalculate_workbook_incremental(&mut workbook, &mut graph, sales, 1, 1);
        assert_eq!(workbook.sheets[main].rows[0][2].text, "1");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn static_scanner_tracks_unquoted_qualified_single_cell_references() {
        let mut workbook = WorkbookData::default();
        let main = add_sheet(&mut workbook, "Main");
        let data = add_sheet(&mut workbook, "Sheet2");
        set_value(&mut workbook.sheets[data], 2, 1, "7");
        set_formula(&mut workbook.sheets[main], 0, 0, "=IF(FALSE,Sheet2!B3,0)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[main].rows[0][0].text, "0");

        set_value(&mut workbook.sheets[data], 2, 1, "70");
        recalculate_workbook_incremental(&mut workbook, &mut graph, data, 2, 1);
        assert_eq!(workbook.sheets[main].rows[0][0].text, "0");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn scanner_does_not_treat_log10_as_a_cell_or_referror_as_a_dependency() {
        let mut workbook = WorkbookData::default();
        let sheet = add_sheet(&mut workbook, "S");
        set_formula(&mut workbook.sheets[sheet], 0, 0, "=LOG10(100)");
        set_formula(&mut workbook.sheets[sheet], 1, 0, "=#REF!");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let (log_row, log_col) = crate::theme::parse_excel_coord("LOG10").unwrap();
        assert!(!graph.dependents.contains_key(&(sheet, log_row, log_col)));
        assert!(graph.static_dependents.is_empty());
        assert!(graph.static_range_dependents.is_empty());
        assert!(graph.dependents.is_empty());
        assert!(graph.range_dependents.is_empty());
        assert_eq!(workbook.sheets[sheet].rows[0][0].text, "2");
    }

    #[test]
    fn incremental_and_full_recalculation_match_across_deterministic_random_changes() {
        let mut initial = WorkbookData::default();
        let sheet = add_sheet(&mut initial, "S");
        let other = add_sheet(&mut initial, "销售 数据");
        for (row, col, value) in [
            (0, 0, "1"), (0, 1, "2"), (1, 1, "3"), (2, 1, "4"),
            (0, 2, "5"), (0, 4, "6"), (0, 5, "7"), (0, 6, "8"),
        ] {
            set_value(&mut initial.sheets[sheet], row, col, value);
        }
        set_value(&mut initial.sheets[other], 0, 0, "9");
        set_formula(&mut initial.sheets[sheet], 0, 7, "=IF(A1>0,B1,C1)");
        set_formula(&mut initial.sheets[sheet], 1, 7, "=IF(A1,SUM(B1:B3),0)");
        set_formula(&mut initial.sheets[sheet], 2, 7, "=IFERROR(E1,F1)");
        set_formula(&mut initial.sheets[sheet], 3, 7, "=IFNA(G1,C1)");
        set_formula(&mut initial.sheets[sheet], 4, 7, "=IF(A1>0,'销售 数据'!$A$1,0)");
        set_formula(&mut initial.sheets[sheet], 5, 7, "=LOG10(100)+A1");

        let mut incremental = initial.clone();
        let mut full = initial;
        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut incremental, &mut graph);
        recalculate_workbook(&mut full);

        let inputs = [
            (sheet, 0, 0), (sheet, 0, 1), (sheet, 1, 1), (sheet, 2, 1),
            (sheet, 0, 2), (sheet, 0, 4), (sheet, 0, 5), (sheet, 0, 6),
            (other, 0, 0),
        ];
        let formulas = [(sheet, 0, 7), (sheet, 1, 7), (sheet, 2, 7),
            (sheet, 3, 7), (sheet, 4, 7), (sheet, 5, 7)];

        let mut seed = 0x5EED_u64;
        for _ in 0..128 {
            seed = seed.wrapping_mul(6364136223846793005).wrapping_add(1);
            let input_index = (seed as usize) % inputs.len();
            let (changed_sheet, row, col) = inputs[input_index];
            let value = ((seed >> 32) % 97 + 1).to_string();
            set_value(&mut incremental.sheets[changed_sheet], row, col, &value);
            set_value(&mut full.sheets[changed_sheet], row, col, &value);

            recalculate_workbook_incremental(
                &mut incremental, &mut graph, changed_sheet, row, col,
            );
            recalculate_workbook(&mut full);

            for &(formula_sheet, formula_row, formula_col) in &formulas {
                let actual = &incremental.sheets[formula_sheet].rows[formula_row][formula_col];
                let expected = &full.sheets[formula_sheet].rows[formula_row][formula_col];
                assert_eq!(
                    (actual.kind, actual.text.as_str()),
                    (expected.kind, expected.text.as_str()),
                    "incremental/full mismatch at ({formula_sheet},{formula_row},{formula_col}) after changing ({changed_sheet},{row},{col})"
                );
            }
        }
    }
}


#[cfg(test)]
mod formula_semantics_hardening_tests {
    use super::{
        apply_formula_results, recalculate_workbook, recalculate_workbook_incremental,
        recalculate_workbook_with_graph, tokenize, wildcard_match, FVal, FormulaDependencyGraph,
    };
    use crate::model::{CellKind, SheetData, WorkbookData};
    use std::collections::HashMap;
    use std::time::Instant;

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }
    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }
    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn compares_excel_scalar_types_in_excel_order() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=1<\"a\"");
        set_formula(&mut wb.sheets[s],0,1,"=\"a\"<TRUE");
        set_formula(&mut wb.sheets[s],0,2,"=1=\"1\"");
        recalculate_workbook(&mut wb);
        let row=&wb.sheets[s].rows[0];
        assert_eq!(row[0].text,"TRUE");
        assert_eq!(row[1].text,"TRUE");
        assert_eq!(row[2].text,"FALSE");
    }

    #[test]
    fn parses_excel_numeric_text_with_grouping_percent_and_exponent() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=\"1,000\"+1");
        set_formula(&mut wb.sheets[s],0,1,"=\"50%\"*2");
        set_formula(&mut wb.sheets[s],0,2,"=\"1e3\"+0");
        recalculate_workbook(&mut wb);
        let row=&wb.sheets[s].rows[0];
        assert_eq!(row[0].text,"1001");
        assert_eq!(row[1].text,"1");
        assert_eq!(row[2].text,"1000");
    }

    #[test]
    fn countif_can_match_error_codes_as_text_criteria() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_value(&mut wb.sheets[s],0,0,"#N/A");
        wb.sheets[s].rows[0][0].kind=CellKind::Error;
        set_value(&mut wb.sheets[s],1,0,"#DIV/0!");
        wb.sheets[s].rows[1][0].kind=CellKind::Error;
        set_formula(&mut wb.sheets[s],0,1,"=COUNTIF(A1:A2,\"#N/A\")");
        set_formula(&mut wb.sheets[s],1,1,"=COUNTIF(A1:A2,\"#DIV/0!\")");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][1].text,"1");
        assert_eq!(wb.sheets[s].rows[1][1].text,"1");
    }

    #[test]
    fn arithmetic_non_finite_results_are_error_cells() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=EXP(1000)");
        set_formula(&mut wb.sheets[s],0,1,"=1/0");
        set_formula(&mut wb.sheets[s],0,2,"=SUM(1e308,1e308)");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][0].text,"#NUM!");
        assert_eq!(wb.sheets[s].rows[0][0].kind,CellKind::Error);
        assert_eq!(wb.sheets[s].rows[0][1].text,"#DIV/0!");
        assert_eq!(wb.sheets[s].rows[0][1].kind,CellKind::Error);
        assert_eq!(wb.sheets[s].rows[0][2].text,"#NUM!");
        assert_eq!(wb.sheets[s].rows[0][2].kind,CellKind::Error);
    }

    #[test]
    fn empty_formula_result_is_written_as_empty_cell_not_numeric_zero() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        let mut cache=HashMap::new();
        cache.insert((s,0,0),Ok(FVal::Empty));
        apply_formula_results(&mut wb,&[(s,0,0)],&cache);
        assert_eq!(wb.sheets[s].rows[0][0].kind,CellKind::Empty);
        assert_eq!(wb.sheets[s].rows[0][0].text,"");
    }

    #[test]
    fn wildcard_escape_and_unicode_codepoint_matching() {
        assert!(wildcard_match("~*","*"));
        assert!(wildcard_match("~?","?"));
        assert!(wildcard_match("~~","~"));
        assert!(wildcard_match("中?","中文"));
        assert!(!wildcard_match("~*","anything"));
    }

    #[test]
    fn parser_rejects_extreme_parenthesis_nesting_without_panicking() {
        let expr=format!("{}1{}","(".repeat(10_000),")".repeat(10_000));
        assert!(tokenize(&expr).is_err());
    }

    #[test]
    fn sparse_sum_of_entire_column_visits_only_stored_cells() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_value(&mut wb.sheets[s],0,0,"1");
        set_value(&mut wb.sheets[s],1,0,"2");
        set_value(&mut wb.sheets[s],2,0,"3");
        set_formula(&mut wb.sheets[s],0,1,"=SUM(A1:A1048576)");
        let started=Instant::now();
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][1].text,"6");
        assert!(started.elapsed().as_millis()<100,"sparse SUM took {:?}",started.elapsed());
    }

    #[test]
    fn unicode_len_uses_current_codepoint_semantics_and_left_preserves_chinese() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=LEN(\"😀\")");
        set_formula(&mut wb.sheets[s],0,1,"=LEFT(\"中文测试\",2)");
        recalculate_workbook(&mut wb);
        // 当前引擎按 Unicode scalar value 计数；Excel 的 LEN 按 UTF-16 code unit 计数。
        assert_eq!(wb.sheets[s].rows[0][0].text,"1");
        assert_eq!(wb.sheets[s].rows[0][1].text,"中文");
    }

    #[test]
    fn absolute_reference_forms_are_resolved() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_value(&mut wb.sheets[s],0,0,"10");
        set_value(&mut wb.sheets[s],1,1,"20");
        set_value(&mut wb.sheets[s],2,2,"30");
        set_formula(&mut wb.sheets[s],3,3,"=$A$1+B$2+$C3");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[3][3].text,"60");
    }

    #[test]
    fn aggregate_error_propagates_and_iferror_handles_it() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_value(&mut wb.sheets[s],0,0,"1");
        set_value(&mut wb.sheets[s],1,0,"#N/A"); wb.sheets[s].rows[1][0].kind=CellKind::Error;
        set_value(&mut wb.sheets[s],2,0,"3");
        set_formula(&mut wb.sheets[s],0,1,"=SUM(A1:A3)");
        set_formula(&mut wb.sheets[s],1,1,"=IFERROR(SUM(A1:A3),0)");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][1].text,"#N/A");
        assert_eq!(wb.sheets[s].rows[1][1].text,"0");
    }

    #[test]
    fn common_math_and_statistics_functions_return_expected_values() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=CEILING(5.2,2)");
        set_formula(&mut wb.sheets[s],0,1,"=FLOOR(5.9,2)");
        set_formula(&mut wb.sheets[s],0,2,"=MROUND(5,2)");
        set_formula(&mut wb.sheets[s],0,3,"=GCD(12,18)");
        set_formula(&mut wb.sheets[s],0,4,"=LCM(4,6)");
        set_formula(&mut wb.sheets[s],0,5,"=FACT(5)");
        set_formula(&mut wb.sheets[s],0,6,"=COMBIN(5,2)");
        set_formula(&mut wb.sheets[s],0,7,"=PERMUT(5,2)");
        set_formula(&mut wb.sheets[s],0,8,"=EVEN(3)");
        set_formula(&mut wb.sheets[s],0,9,"=ODD(2)");
        set_formula(&mut wb.sheets[s],0,10,"=SUMSQ(3,4)");
        set_formula(&mut wb.sheets[s],0,11,"=STDEV.P(1,2,3)");
        set_formula(&mut wb.sheets[s],0,12,"=VAR.P(1,2,3)");
        set_formula(&mut wb.sheets[s],0,13,"=LARGE(A2:A4,1)");
        set_formula(&mut wb.sheets[s],0,14,"=SMALL(A2:A4,1)");
        set_formula(&mut wb.sheets[s],0,15,"=PERCENTILE.INC(A2:A4,0.5)");
        set_formula(&mut wb.sheets[s],0,16,"=QUARTILE.INC(A2:A4,2)");
        set_value(&mut wb.sheets[s],1,0,"1"); set_value(&mut wb.sheets[s],2,0,"2"); set_value(&mut wb.sheets[s],3,0,"3");
        recalculate_workbook(&mut wb);
        let row=&wb.sheets[s].rows[0];
        for (index,expected) in ["6","4","6","6","12","120","10","20","4","3","25","0.816496580927726","0.6666666666666666","3","1","2","2"].iter().enumerate() {
            let actual=row[index].text.parse::<f64>().unwrap();
            let wanted=expected.parse::<f64>().unwrap();
            assert!((actual-wanted).abs()<1e-9,"cell {index}: {actual} != {wanted}");
        }
    }

    #[test]
    fn lazy_ifs_switch_and_choose_do_not_evaluate_unselected_arguments() {
        let mut wb=WorkbookData::default(); let s=add_sheet(&mut wb,"S");
        set_formula(&mut wb.sheets[s],0,0,"=IFS(TRUE,11,UNKNOWN_FUNCTION(1),22)");
        set_formula(&mut wb.sheets[s],0,1,"=SWITCH(2,1,UNKNOWN_FUNCTION(1),2,33,UNKNOWN_FUNCTION(2))");
        set_formula(&mut wb.sheets[s],0,2,"=CHOOSE(2,UNKNOWN_FUNCTION(1),44,UNKNOWN_FUNCTION(2))");
        recalculate_workbook(&mut wb);
        assert_eq!(wb.sheets[s].rows[0][0].text,"11");
        assert_eq!(wb.sheets[s].rows[0][1].text,"33");
        assert_eq!(wb.sheets[s].rows[0][2].text,"44");
    }

    #[test]
    fn incremental_and_full_recalculation_match_after_deterministic_input_changes() {
        let mut incremental=WorkbookData::default(); let s=add_sheet(&mut incremental,"S");
        set_value(&mut incremental.sheets[s],0,0,"2");
        for row in 0..40 {
            let formula=if row==0 {"=A1+1".to_string()} else {format!("=B{}+{}",row,row%7+1)};
            set_formula(&mut incremental.sheets[s],row,1,&formula);
        }
        let mut full=incremental.clone();
        let mut graph=FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut incremental,&mut graph);
        set_value(&mut incremental.sheets[s],0,0,"17");
        set_value(&mut full.sheets[s],0,0,"17");
        recalculate_workbook_incremental(&mut incremental,&mut graph,s,0,0);
        recalculate_workbook(&mut full);
        for row in 0..40 {
            assert_eq!(incremental.sheets[s].rows[row][1].text,full.sheets[s].rows[row][1].text,"row {row}");
        }
    }
}


#[cfg(test)]
mod formula_change_kind_tests {
    use super::{recalculate_workbook_incremental_with_kind,recalculate_workbook_with_graph,ChangeKind,Evaluator,FVal,FormulaDependencyGraph,RangeIndex};
    use crate::model::{SheetData,WorkbookData};
    use std::collections::{HashMap, HashSet};
    fn sheet(w:&mut WorkbookData)->usize{let mut s=SheetData::default();s.name="S".into();w.sheets.push(s);0}
    fn val(s:&mut SheetData,r:usize,c:usize,v:&str){s.set_cell_text_preserve_style(r,c,v.into());}
    fn formula(s:&mut SheetData,r:usize,c:usize,v:&str){val(s,r,c,v);s.formulas.insert((r,c),v.into());}
    #[test]
    fn formula_change_forces_full_recalculation_and_dependency_rebuild(){
        let mut w=WorkbookData::default();let i=sheet(&mut w);val(&mut w.sheets[i],0,0,"1");formula(&mut w.sheets[i],0,1,"=A1+1");
        let mut g=FormulaDependencyGraph::default();recalculate_workbook_with_graph(&mut w,&mut g);
        formula(&mut w.sheets[i],0,1,"=A1+10");
        recalculate_workbook_incremental_with_kind(&mut w,&mut g,i,0,1,ChangeKind::Formula);
        assert_eq!(w.sheets[i].rows[0][1].text,"11");
        assert_eq!(g.last_recalculated_count,1);
    }
    #[test]
    fn ten_thousand_cell_dependency_chain_does_not_overflow_the_stack(){
        let mut w=WorkbookData::default();let i=sheet(&mut w);
        for row in 0..10_000 {
            let f=if row==9_999 {"=1".to_string()}else{format!("=A{}+1",row+2)};
            formula(&mut w.sheets[i],row,0,&f);
        }
        let mut g=FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut w,&mut g);
        assert!(matches!(w.sheets[i].rows[0][0].text.as_str(),"#NUM!"|"10000"));
    }

    #[test]
    fn formula_token_cache_is_shared_and_rebuilt_after_formula_changes() {
        let mut w = WorkbookData::default();
        let i = sheet(&mut w);
        formula(&mut w.sheets[i], 0, 0, "=1+1");
        formula(&mut w.sheets[i], 1, 0, "=1+1");
        let mut g = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut w, &mut g);
        assert_eq!(g.token_cache.len(), 1);
        assert!(g.token_cache.contains_key("1+1"));

        formula(&mut w.sheets[i], 0, 0, "=2+2");
        formula(&mut w.sheets[i], 1, 0, "=2+2");
        recalculate_workbook_incremental_with_kind(
            &mut w, &mut g, i, 0, 0, ChangeKind::Formula,
        );
        assert_eq!(g.token_cache.len(), 1);
        assert!(!g.token_cache.contains_key("1+1"));
        assert!(g.token_cache.contains_key("2+2"));
    }

    #[test]
    fn one_hundred_thousand_cell_dependency_chain_does_not_overflow_the_stack() {
        let mut w = WorkbookData::default();
        let i = sheet(&mut w);
        for row in 0..100_000 {
            let formula = if row == 99_999 {
                "=1".to_string()
            } else {
                format!("=A{}+1", row + 2)
            };
            w.sheets[i].formulas.insert((row, 0), formula);
        }

        // Evaluate the head directly: the workbook contains the full 100k
        // dependency chain, while the evaluator's explicit depth guard must
        // stop recursion safely before exhausting the Windows thread stack.
        let mut cache = HashMap::new();
        let mut token_cache = HashMap::new();
        let mut dependents = HashMap::new();
        let mut range_dependents = HashSet::new();
        let mut range_index = RangeIndex::new();
        let mut visiting = HashSet::new();
        let mut evaluator = Evaluator {
            workbook: &w,
            current_sheet_idx: 0,
            current_formula: None,
            cache: &mut cache,
            token_cache: &mut token_cache,
            dependents: &mut dependents,
            range_dependents: &mut range_dependents,
            range_index: &mut range_index,
            visiting: &mut visiting,
        };
        let result = evaluator.eval_cell(0, 0, 0).expect("depth limit returns a safe formula value");
        assert!(
            matches!(&result, FVal::Err("#NUM!")),
            "a 100k recursive dependency chain must stop at the explicit depth guard, got {result:?}"
        );
    }
}


#[cfg(test)]
mod extended_formula_function_tests {
    use super::recalculate_workbook;
    use crate::model::{SheetData,WorkbookData};
    fn make_sheet(w:&mut WorkbookData)->usize{let mut s=SheetData::default();s.name="S".into();w.sheets.push(s);0}
    fn val(s:&mut SheetData,r:usize,c:usize,v:&str){s.set_cell_text_preserve_style(r,c,v.into());}
    fn formula(s:&mut SheetData,r:usize,c:usize,v:&str){val(s,r,c,v);s.formulas.insert((r,c),v.into());}
    #[test]
    fn text_information_and_logical_functions_work(){
        let mut w=WorkbookData::default();let s=make_sheet(&mut w);
        formula(&mut w.sheets[s],0,0,"=TRUE()");
        formula(&mut w.sheets[s],0,1,"=FALSE()");
        formula(&mut w.sheets[s],0,2,"=TYPE(\"x\")");
        formula(&mut w.sheets[s],0,3,"=ERROR.TYPE(NA())");
        formula(&mut w.sheets[s],0,4,"=N(TRUE)");
        formula(&mut w.sheets[s],0,5,"=T(123)");
        formula(&mut w.sheets[s],0,6,"=TEXT(0.125,\"0.00%\")");
        formula(&mut w.sheets[s],0,7,"=TEXTJOIN(\"-\",TRUE,\"a\",\"\",\"b\")");
        formula(&mut w.sheets[s],0,8,"=NUMBERVALUE(\"1.234,56\",\",\",\".\")");
        formula(&mut w.sheets[s],0,9,"=CHAR(65)");
        formula(&mut w.sheets[s],0,10,"=UNICODE(\"😀\")");
        formula(&mut w.sheets[s],0,11,"=FIXED(1234.567,2,TRUE)");
        formula(&mut w.sheets[s],0,12,"=DBCS(\"ABC 123\")");
        formula(&mut w.sheets[s],0,13,"=ASC(\"ＡＢＣ　１２３\")");
        formula(&mut w.sheets[s],0,14,"=ISNONTEXT(42)");
        formula(&mut w.sheets[s],0,15,"=ISEVEN(4)");
        formula(&mut w.sheets[s],0,16,"=ISODD(5)");
        formula(&mut w.sheets[s],0,17,"=XOR(TRUE,FALSE,TRUE)");
        formula(&mut w.sheets[s],0,18,"=XOR(TRUE,FALSE,FALSE)");
        recalculate_workbook(&mut w);
        let row=&w.sheets[s].rows[0];
        let expected=["TRUE","FALSE","2","7","1","","12.50%","a-b","1234.56","A","128512","1234.57","ＡＢＣ　１２３","ABC 123","TRUE","TRUE","TRUE","FALSE","TRUE"];
        for (i,e) in expected.iter().enumerate(){assert_eq!(row[i].text,*e,"C{} mismatch",i+1);}
    }
    #[test]
    fn date_functions_and_international_weekends_work(){
        let mut w=WorkbookData::default();let s=make_sheet(&mut w);
        formula(&mut w.sheets[s],0,0,"=NETWORKDAYS.INTL(DATE(2026,1,1),DATE(2026,1,4),1)");
        formula(&mut w.sheets[s],0,1,"=TEXT(WORKDAY.INTL(DATE(2026,1,2),1,1),\"yyyy-mm-dd\")");
        formula(&mut w.sheets[s],0,2,"=DATEDIF(DATE(2020,1,1),DATE(2022,2,1),\"Y\")");
        formula(&mut w.sheets[s],0,3,"=DAYS360(DATE(2020,1,1),DATE(2020,2,1),FALSE)");
        formula(&mut w.sheets[s],0,4,"=YEARFRAC(DATE(2020,1,1),DATE(2021,1,1),3)");
        formula(&mut w.sheets[s],0,5,"=ISOWEEKNUM(DATE(2021,1,4))");
        recalculate_workbook(&mut w);
        let row=&w.sheets[s].rows[0];
        assert_eq!(row[0].text,"2");
        assert_eq!(row[1].text,"2026-01-05");
        assert_eq!(row[2].text,"2");
        assert_eq!(row[3].text,"30");
        assert!((row[4].text.parse::<f64>().unwrap()-1.002739726).abs()<1e-8);
        assert_eq!(row[5].text,"1");
    }
    #[test]
    fn xlookup_xmatch_and_lookup_handle_exact_and_approximate_matches(){
        let mut w=WorkbookData::default();let s=make_sheet(&mut w);
        for (r,key,value) in [(0,"1","one"),(1,"2","two"),(2,"3","three")] {val(&mut w.sheets[s],r,0,key);val(&mut w.sheets[s],r,1,value);}
        formula(&mut w.sheets[s],0,2,"=XLOOKUP(2,A1:A3,B1:B3,\"missing\")");
        formula(&mut w.sheets[s],1,2,"=XMATCH(3,A1:A3)");
        formula(&mut w.sheets[s],2,2,"=LOOKUP(2.5,A1:A3,B1:B3)");
        formula(&mut w.sheets[s],3,2,"=XLOOKUP(4,A1:A3,B1:B3,\"missing\")");
        recalculate_workbook(&mut w);
        assert_eq!(w.sheets[s].rows[0][2].text,"two");
        assert_eq!(w.sheets[s].rows[1][2].text,"3");
        assert_eq!(w.sheets[s].rows[2][2].text,"two");
        assert_eq!(w.sheets[s].rows[3][2].text,"missing");
    }
}


#[cfg(test)]
mod formula_diagnostic_tests {
    use super::{recalculate_workbook_with_diagnostics,FormulaDependencyGraph,FormulaError};
    use crate::model::{SheetData,WorkbookData};
    fn diagnose(formula: &str) -> FormulaError {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".into();
        sheet.set_cell_text_preserve_style(0, 0, "cached-value".into());
        sheet.formulas.insert((0, 0), formula.into());
        workbook.sheets.push(sheet);
        let mut graph = FormulaDependencyGraph::default();
        let diagnostics = recalculate_workbook_with_diagnostics(&mut workbook, &mut graph);
        assert_eq!(diagnostics.len(), 1);
        assert_eq!(workbook.sheets[0].rows[0][0].text, "cached-value");
        diagnostics[0].error.clone()
    }

    #[test]
    fn unsupported_unknown_function_is_reported_without_replacing_formula_cache() {
        assert!(matches!(
            diagnose("=UNKNOWN_FUNCTION(1)"),
            FormulaError::UnknownFunction { name } if name == "UNKNOWN_FUNCTION"
        ));
    }

    #[test]
    fn lexer_reports_the_exact_position_of_an_unsupported_character() {
        assert_eq!(
            diagnose("=SUM(1,@2)"),
            FormulaError::Lex { pos: 6, ch: '@' }
        );
    }

    #[test]
    fn unterminated_string_is_a_lexical_error() {
        assert_eq!(
            diagnose("=\"unterminated"),
            FormulaError::Lex { pos: 0, ch: '"' }
        );
    }

    #[test]
    fn parser_reports_a_missing_operand_with_its_token_position() {
        assert_eq!(
            diagnose("=1+"),
            FormulaError::Parse {
                pos: 2,
                expected: "值、引用或函数调用".to_string(),
            }
        );
    }

    #[test]
    fn indirect_r1c1_mode_is_reported_as_unsupported() {
        assert!(matches!(
            diagnose("=INDIRECT(\"R1C1\",FALSE)"),
            FormulaError::Unsupported { feature } if feature.contains("R1C1")
        ));
    }

    #[test]
    fn missing_function_closing_parenthesis_reports_parse_position() {
        assert_eq!(
            diagnose("=SUM(1"),
            FormulaError::Parse {
                pos: 3,
                expected: "右括号 ')'".to_string(),
            }
        );
    }

    #[test]
    fn unary_operator_recursion_is_rejected_before_parser_recursion() {
        let formula = format!("={}1", "-".repeat(129));
        assert!(matches!(
            diagnose(&formula),
            FormulaError::Unsupported { feature } if feature.contains("一元运算符")
        ));
    }

    #[test]
    fn power_operator_recursion_is_rejected_before_parser_recursion() {
        let formula = format!("=1{}", "^1".repeat(129));
        assert!(matches!(
            diagnose(&formula),
            FormulaError::Unsupported { feature } if feature.contains("幂运算")
        ));
    }
}


#[cfg(test)]
mod clean_float_precision_tests {
    use super::clean_float;

    #[test]
    fn preserves_f64_round_trip_precision_without_trailing_zero_noise() {
        for value in [1.234567890123, 0.000000000123456789, 123456789.12345679, -1.234567890123] {
            let rendered = clean_float(value);
            let parsed: f64 = rendered.parse().expect("clean_float must emit a parseable number");
            assert_eq!(parsed.to_bits(), value.to_bits(), "precision lost for {value}: {rendered}");
        }
        assert_eq!(clean_float(-0.0), "0");
        assert_eq!(clean_float(42.0), "42");
    }

    #[test]
    fn formula_cell_format_uses_excel_significant_precision_without_changing_cached_precision() {
        use super::format_formula_cell_number;
        assert_eq!(format_formula_cell_number(1.0 / 24.0), "0.0416666666666667");
        assert_eq!(format_formula_cell_number(std::f64::consts::PI), "3.14159265358979");
        assert_eq!(format_formula_cell_number(42.0), "42");
        assert_eq!(format_formula_cell_number(-0.0), "0");
        assert_eq!(format_formula_cell_number(1.0e-20), "0.00000000000000000001");
        assert_eq!(format_formula_cell_number(1.0e20), "100000000000000000000");
        assert_eq!(format_formula_cell_number(1.2345678901234567), "1.23456789012346");
        let precise = 1.234567890123_f64;
        assert_eq!(clean_float(precise).parse::<f64>().unwrap().to_bits(), precise.to_bits());
        assert_eq!(format_formula_cell_number(precise), "1.234567890123");
    }
}


#[cfg(test)]
mod formula_range_index_tests {
    use super::{index_range_dependency, query_range_index, RangeDependency, RangeIndex, SparseRangeIter};
    use crate::model::SheetData;

    #[test]
    fn range_index_filters_by_sheet_row_and_column() {
        let mut index = RangeIndex::new();
        let a: RangeDependency = ((0, 4, 2), 0, 1, 1, 8, 4);
        let b: RangeDependency = ((0, 5, 2), 0, 10, 0, 20, 10);
        let c: RangeDependency = ((1, 4, 2), 1, 0, 0, 20, 20);
        index_range_dependency(&mut index, a);
        index_range_dependency(&mut index, b);
        index_range_dependency(&mut index, c);

        assert_eq!(query_range_index(&index, 0, 4, 3), vec![(0, 4, 2)]);
        assert!(query_range_index(&index, 0, 9, 3).is_empty());
        assert_eq!(query_range_index(&index, 0, 12, 5), vec![(0, 5, 2)]);
        assert_eq!(query_range_index(&index, 1, 12, 5), vec![(1, 4, 2)]);
    }

    #[test]
    fn interval_tree_stores_long_ranges_in_logarithmic_nodes_and_queries_boundaries() {
        let mut index = RangeIndex::new();
        let full_sheet: RangeDependency = ((0, 0, 0), 0, 0, 0, 1_048_575, 16_383);
        let middle_rows: RangeDependency = ((0, 1, 0), 0, 250_000, 10, 750_000, 20);
        let single_row: RangeDependency = ((0, 2, 0), 0, 500_000, 0, 500_000, 100);
        index_range_dependency(&mut index, full_sheet);
        index_range_dependency(&mut index, middle_rows);
        index_range_dependency(&mut index, single_row);

        let stored_nodes: usize = index.get(&0).unwrap().values().map(Vec::len).sum();
        assert!(stored_nodes <= 42, "three ranges should use O(log N) segment nodes, got {stored_nodes}");
        assert_eq!(query_range_index(&index, 0, 0, 16_383), vec![(0, 0, 0)]);
        assert_eq!(
            query_range_index(&index, 0, 500_000, 15),
            vec![(0, 0, 0), (0, 1, 0), (0, 2, 0)],
        );
        assert_eq!(
            query_range_index(&index, 0, 750_000, 20),
            vec![(0, 0, 0), (0, 1, 0)],
        );
        assert_eq!(query_range_index(&index, 0, 750_001, 20), vec![(0, 0, 0)]);
        assert!(query_range_index(&index, 0, 1_048_576, 0).is_empty());
    }

    #[test]
    fn interval_tree_deduplicates_formula_hits_on_point_queries() {
        let mut index = RangeIndex::new();
        let formula: (usize, usize, usize) = (2, 9, 9);
        index_range_dependency(&mut index, (formula, 0, 10, 1, 100, 50));
        index_range_dependency(&mut index, (formula, 0, 20, 1, 90, 50));
        assert_eq!(query_range_index(&index, 0, 50, 25), vec![formula]);
    }

    #[test]
    fn sparse_range_iterator_clamps_full_column_end_to_stored_rows() {
        let mut sheet = SheetData::default();
        sheet.set_cell_text_preserve_style(2, 1, "kept".to_string());
        sheet.set_cell_text_preserve_style(5, 3, "also kept".to_string());

        let cells = SparseRangeIter::new(
            &sheet.rows,
            &sheet.formulas,
            (2, 0),
            (1_048_575, 16_383),
        )
        .collect::<Vec<_>>();

        assert_eq!(cells, vec![(2, 1), (5, 3)]);
    }

    #[test]
    fn sparse_range_iterator_returns_empty_when_start_is_beyond_stored_rows() {
        let mut sheet = SheetData::default();
        sheet.set_cell_text_preserve_style(1, 0, "earlier".to_string());

        let cells = SparseRangeIter::new(
            &sheet.rows,
            &sheet.formulas,
            (100_000, 0),
            (1_048_575, 16_383),
        )
        .collect::<Vec<_>>();

        assert!(cells.is_empty());
    }

    #[test]
    fn sparse_range_iterator_yields_only_stored_cells_in_bounds() {
        let mut sheet = SheetData::default();
        sheet.set_cell_text_preserve_style(0, 0, "outside-left".to_string());
        sheet.set_cell_text_preserve_style(0, 2, "inside".to_string());
        sheet.set_cell_text_preserve_style(2, 1, "inside".to_string());
        sheet.set_cell_text_preserve_style(3, 5, "outside-right".to_string());
        // A formula returning an empty value is still a non-blank cell for
        // COUNTA/ISBLANK semantics and must remain visible to the iterator.
        sheet.set_cell_text_preserve_style(1, 2, String::new());
        sheet.formulas.insert((1, 2), "=A1".to_string());

        let cells = SparseRangeIter::new(&sheet.rows, &sheet.formulas, (0, 1), (3, 3)).collect::<Vec<_>>();
        assert_eq!(cells, vec![(0, 2), (1, 2), (2, 1)]);
    }
}


#[cfg(test)]
mod address_function_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn address_supports_absolute_modes_r1c1_and_sheet_names() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Sheet 1".to_string();
        for (row, col, formula) in [
            (0, 0, "=ADDRESS(1,1)"),
            (1, 1, "=ADDRESS(3,4,4,FALSE)"),
            (2, 2, "=ADDRESS(2,3,1,FALSE)"),
            (3, 3, "=ADDRESS(1,1,1,TRUE,\"Sheet 1\")"),
            (4, 4, "=ADDRESS(1,1,4)"),
        ] {
            sheet.set_cell_text_preserve_style(row, col, formula.to_string());
            sheet.formulas.insert((row, col), formula.to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let rows = &workbook.sheets[0].rows;
        assert_eq!(rows[0][0].text, "$A$1");
        assert_eq!(rows[1][1].text, "R[1]C[2]");
        assert_eq!(rows[2][2].text, "R2C3");
        assert_eq!(rows[3][3].text, "'Sheet 1'!$A$1");
        assert_eq!(rows[4][4].text, "A1");
    }
}


#[cfg(test)]
mod reference_metadata_function_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn reference_functions_report_reference_and_range_metadata() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            (0, 0, "=1+1"),
            (0, 1, "=ISREF(A1)"),
            (0, 2, "=ISFORMULA(A1)"),
            (0, 3, "=ISFORMULA(A2)"),
            (0, 4, "=ROW(A1:B3)"),
            (0, 5, "=COLUMN(A1:B3)"),
            (0, 6, "=ROWS(A1:B3)"),
            (0, 7, "=COLUMNS(A1:B3)"),
            (1, 8, "=ROW()"),
            (1, 9, "=COLUMN()"),
            (0, 10, "=ISREF(123)"),
        ];
        for (row, col, formula) in formulas {
            sheet.set_cell_text_preserve_style(row, col, formula.to_string());
            sheet.formulas.insert((row, col), formula.to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let rows = &workbook.sheets[0].rows;
        assert_eq!(rows[0][1].text, "TRUE");
        assert_eq!(rows[0][2].text, "TRUE");
        assert_eq!(rows[0][3].text, "FALSE");
        assert_eq!(rows[0][4].text, "1");
        assert_eq!(rows[0][5].text, "1");
        assert_eq!(rows[0][6].text, "3");
        assert_eq!(rows[0][7].text, "2");
        assert_eq!(rows[1][8].text, "2");
        assert_eq!(rows[1][9].text, "10");
        assert_eq!(rows[0][10].text, "FALSE");
    }
}
#[cfg(test)]
mod text_format_compatibility_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn text_supports_common_date_time_currency_percent_and_scientific_formats() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            "=TEXT(45292,\"yyyy-mm-dd\")",
            "=TEXT(45292,\"mm/dd/yyyy\")",
            "=TEXT(0.5,\"h:mm AM/PM\")",
            "=TEXT(0.75,\"hh:mm:ss\")",
            "=TEXT(1234.5,\"$#,##0.00\")",
            "=TEXT(0.125,\"0.0%\")",
            "=TEXT(-1234.5,\"(#,##0.00)\")",
            "=TEXT(1234.5,\"0.00E+00\")",
            "=TEXT(-1234.5,\"$#,##0.00\")",
            "=TEXT(-1234.5,\"0.00E+00\")",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(0, col, (*formula).to_string());
            sheet.formulas.insert((0, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let row = &workbook.sheets[0].rows[0];
        let expected = [
            "2024-01-01",
            "01/01/2024",
            "12:00 PM",
            "18:00:00",
            "$1,234.50",
            "12.5%",
            "(1,234.50)",
            "1.23E+03",
            "-$1,234.50",
            "-1.23E+03",
        ];
        for (col, wanted) in expected.iter().enumerate() {
            assert_eq!(&row[col].text, wanted, "TEXT format result at column {col}");
        }
    }
}


#[cfg(test)]
mod whole_row_column_reference_tests {
    use super::{
        recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph,
        ChangeKind, FormulaDependencyGraph,
    };
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn whole_row_and_column_references_work_in_functions() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "1".to_string());
        sheet.set_cell_text_preserve_style(1, 0, "2".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "3".to_string());
        let formulas = [
            (0, 3, "=SUM(A:A)"),
            (2, 3, "=SUM(1:1)"),
            (3, 3, "=ROWS(A:A)"),
            (4, 3, "=COLUMNS(1:1)"),
            (5, 3, "=ISREF(A:A)"),
            (6, 3, "=ISREF(1:1)"),
            (7, 3, "=SUM(A:C)"),
            (8, 3, "=SUM(1:3)"),
        ];
        for (row, col, formula) in formulas {
            sheet.set_cell_text_preserve_style(row, col, formula.to_string());
            sheet.formulas.insert((row, col), formula.to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let rows = &workbook.sheets[0].rows;
        assert_eq!(rows[0][3].text, "3");
        assert_eq!(rows[2][3].text, "7");
        assert_eq!(rows[3][3].text, "1048576");
        assert_eq!(rows[4][3].text, "16384");
        assert_eq!(rows[5][3].text, "TRUE");
        assert_eq!(rows[6][3].text, "TRUE");
        assert_eq!(rows[7][3].text, "6");
        assert_eq!(rows[8][3].text, "16");

        workbook.sheets[0].set_cell_text_preserve_style(1, 0, "10".to_string());
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, 0, 1, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[0].rows[0][3].text, "11");
        assert_eq!(workbook.sheets[0].rows[2][3].text, "15");
        assert_eq!(workbook.sheets[0].rows[8][3].text, "40");
    }
}


#[cfg(test)]
mod array_constant_function_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn aggregate_functions_accept_rectangular_array_constants() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            "=SUM({1,2;3,4})",
            "=AVERAGE({1,2;3,4})",
            "=COUNT({1,\"x\";TRUE,4})",
            "=COUNTA({1,\"x\";TRUE,4})",
            "=SUM({1,2,3})",
            "=IF(FALSE,{1,2},0)",
            "=ROWS({1,2;3,4})",
            "=COLUMNS({1,2;3,4})",
            "=SUMPRODUCT({1,2;3,4},{1,1;1,1})",
            "=COUNTBLANK({1,\"\";TRUE,4})",
            "=TEXTJOIN(\"-\",TRUE,{\"a\",\"b\"})",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(0, col, (*formula).to_string());
            sheet.formulas.insert((0, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        let row = &workbook.sheets[0].rows[0];
        let expected = ["10", "2.5", "3", "4", "6", "0", "2", "2", "10", "1", "a-b"];
        for (col, wanted) in expected.iter().enumerate() {
            assert_eq!(&row[col].text, wanted, "array constant result at column {col}");
        }
    }

    #[test]
    fn ragged_array_constants_are_rejected_with_parse_diagnostics() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formula = "=SUM({1,2;3})";
        sheet.set_cell_text_preserve_style(0, 0, formula.to_string());
        sheet.formulas.insert((0, 0), formula.to_string());
        workbook.sheets.push(sheet);

        let mut graph = FormulaDependencyGraph::default();
        let diagnostics = super::recalculate_workbook_with_diagnostics(&mut workbook, &mut graph);
        assert!(diagnostics.iter().any(|diagnostic| {
            diagnostic.sheet_idx == 0
                && diagnostic.row == 0
                && diagnostic.col == 0
                && matches!(diagnostic.error, super::FormulaError::Parse { .. })
        }));
    }
}


#[cfg(test)]
mod defined_name_formula_tests {
    use super::{recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph, ChangeKind, FormulaDependencyGraph};
    use crate::model::{DefinedName, SheetData, WorkbookData};

    #[test]
    fn named_ranges_are_resolved_and_participate_in_incremental_dependencies() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "2".to_string());
        sheet.set_cell_text_preserve_style(1, 0, "3".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "=SUM(Revenue)".to_string());
        sheet.formulas.insert((0, 1), "=SUM(Revenue)".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.push(DefinedName {
            name: "Revenue".to_string(),
            formula: "S!$A$1:$A$2".to_string(),
            local_sheet_id: None,
            hidden: false,
        });

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "5");

        workbook.sheets[0].set_cell_text_preserve_style(1, 0, "10".to_string());
        recalculate_workbook_incremental_with_kind(&mut workbook, &mut graph, 0, 1, 0, ChangeKind::Value);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "12");
    }

    #[test]
    fn local_defined_name_takes_precedence_over_workbook_name() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "5".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "20".to_string());
        sheet.set_cell_text_preserve_style(0, 2, "=SUM(Rate)".to_string());
        sheet.formulas.insert((0, 2), "=SUM(Rate)".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.extend([
            DefinedName { name: "Rate".to_string(), formula: "S!$A$1".to_string(), local_sheet_id: None, hidden: false },
            DefinedName { name: "Rate".to_string(), formula: "S!$B$1".to_string(), local_sheet_id: Some(0), hidden: false },
        ]);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][2].text, "20");
    }

    #[test]
    fn literal_defined_names_work_in_scalar_expressions() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "=TaxRate*100".to_string());
        sheet.formulas.insert((0, 0), "=TaxRate*100".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.push(DefinedName {
            name: "TaxRate".to_string(),
            formula: "0.15".to_string(),
            local_sheet_id: None,
            hidden: false,
        });

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][0].text, "15");
    }
}


#[cfg(test)]
mod defined_name_lazy_dependency_tests {
    use super::{recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph, ChangeKind, FormulaDependencyGraph};
    use crate::model::{DefinedName, SheetData, WorkbookData};

    #[test]
    fn named_range_in_unselected_lazy_branch_still_invalidates_formula() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "2".to_string());
        sheet.set_cell_text_preserve_style(1, 0, "3".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "=IF(FALSE,SUM(Revenue),0)".to_string());
        sheet.formulas.insert((0, 1), "=IF(FALSE,SUM(Revenue),0)".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.push(DefinedName {
            name: "Revenue".to_string(),
            formula: "S!$A$1:$A$2".to_string(),
            local_sheet_id: None,
            hidden: false,
        });

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "0");

        workbook.sheets[0].set_cell_text_preserve_style(1, 0, "9".to_string());
        recalculate_workbook_incremental_with_kind(&mut workbook, &mut graph, 0, 1, 0, ChangeKind::Value);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "0");
        assert_eq!(graph.last_recalculated_count, 1,
            "static dependency expansion must retain named ranges in unselected IF branches");
    }
}


#[cfg(test)]
mod sumproduct_move_regression_tests {
    use super::recalculate_workbook;
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn sumproduct_preserves_array_and_scalar_broadcast_semantics() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            "=SUMPRODUCT({1,2;3,4},{1,1;1,1})",
            "=SUMPRODUCT({1,2;3,4},2)",
            "=SUMPRODUCT({1,2,3},{4,5,6})",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(0, col, (*formula).to_string());
            sheet.formulas.insert((0, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);
        recalculate_workbook(&mut workbook);
        let row = &workbook.sheets[0].rows[0];
        assert_eq!(row[0].text, "10");
        assert_eq!(row[1].text, "20");
        assert_eq!(row[2].text, "32");
    }
}


#[cfg(test)]
mod lookup_borrow_regression_tests {
    use super::recalculate_workbook;
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn lookup_and_criteria_functions_keep_results_after_borrowing_inputs() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        for (row, key, value) in [(0, "1", "one"), (1, "2", "two"), (2, "3", "three")] {
            sheet.set_cell_text_preserve_style(row, 0, key.to_string());
            sheet.set_cell_text_preserve_style(row, 1, value.to_string());
        }
        let formulas = [
            "=MATCH(2,A1:A3,0)",
            "=VLOOKUP(2,A1:B3,2,FALSE)",
            "=XLOOKUP(9,A1:A3,B1:B3,\"missing\")",
            "=SUMIF(A1:A3,\">1\")",
            "=AVERAGEIF(A1:A3,\">1\")",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(4, col, (*formula).to_string());
            sheet.formulas.insert((4, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);
        recalculate_workbook(&mut workbook);
        let row = &workbook.sheets[0].rows[4];
        let expected = ["2", "two", "missing", "5", "2.5"];
        for (col, wanted) in expected.iter().enumerate() {
            assert_eq!(row[col].text, *wanted, "lookup result at column {col}");
        }
    }
}


#[cfg(test)]
mod offset_indirect_reference_tests {
    use super::{
        recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph,
        ChangeKind, FormulaDependencyGraph,
    };
    use crate::model::{SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn offset_and_indirect_can_supply_ranges_to_aggregate_functions() {
        let mut workbook = WorkbookData::default();
        let data = add_sheet(&mut workbook, "Data");
        let other = add_sheet(&mut workbook, "Other Sheet");
        for (row, value) in ["1", "2", "3"].iter().enumerate() {
            set_value(&mut workbook.sheets[data], row, 0, value);
        }
        set_value(&mut workbook.sheets[data], 0, 1, "4");
        set_value(&mut workbook.sheets[data], 1, 1, "8");
        set_value(&mut workbook.sheets[other], 0, 0, "10");
        set_value(&mut workbook.sheets[other], 1, 0, "20");

        let formulas = [
            (0, 3, "=SUM(OFFSET(A1,1,0,2,1))", "5"),
            (1, 3, "=SUM(INDIRECT(\"A1:A3\"))", "6"),
            (2, 3, "=OFFSET(A1,1,1)", "8"),
            (3, 3, "=SUM(OFFSET(A1,0,0,2,2))", "15"),
        ];
        for (row, col, formula, _) in formulas {
            set_formula(&mut workbook.sheets[data], row, col, formula);
        }
        set_formula(&mut workbook.sheets[data], 4, 3, "=SUM(INDIRECT(\"'Other Sheet'!A1:A2\"))");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        for (row, col, _, expected) in formulas {
            assert_eq!(workbook.sheets[data].rows[row][col].text, expected);
        }
        assert_eq!(workbook.sheets[data].rows[4][3].text, "30");
    }

    #[test]
    fn dynamic_reference_dependencies_invalidate_on_value_changes() {
        let mut workbook = WorkbookData::default();
        let data = add_sheet(&mut workbook, "Data");
        set_value(&mut workbook.sheets[data], 0, 0, "1");
        set_value(&mut workbook.sheets[data], 1, 0, "2");
        set_value(&mut workbook.sheets[data], 2, 0, "3");
        set_formula(&mut workbook.sheets[data], 0, 3, "=SUM(OFFSET(A1,1,0,2,1))");
        set_formula(&mut workbook.sheets[data], 1, 3, "=SUM(INDIRECT(\"A1:A3\"))");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[data].rows[0][3].text, "5");
        assert_eq!(workbook.sheets[data].rows[1][3].text, "6");

        set_value(&mut workbook.sheets[data], 1, 0, "20");
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, data, 1, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[data].rows[0][3].text, "23");
        assert_eq!(workbook.sheets[data].rows[1][3].text, "24");
        assert_eq!(graph.last_recalculated_count, 2);
    }

    #[test]
    fn dynamic_reference_functions_return_excel_reference_errors_for_invalid_targets() {
        let mut workbook = WorkbookData::default();
        let data = add_sheet(&mut workbook, "Data");
        set_value(&mut workbook.sheets[data], 0, 0, "1");
        set_formula(&mut workbook.sheets[data], 0, 1, "=OFFSET(A1,-1,0)");
        set_formula(&mut workbook.sheets[data], 1, 1, "=INDIRECT(\"Missing!A1\")");
        set_formula(&mut workbook.sheets[data], 2, 1, "=OFFSET(A1,0,0,0,1)");

        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        assert_eq!(workbook.sheets[data].rows[0][1].text, "#REF!");
        assert_eq!(workbook.sheets[data].rows[1][1].text, "#REF!");
        assert_eq!(workbook.sheets[data].rows[2][1].text, "#VALUE!");
    }
}


#[cfg(test)]
mod dynamic_reference_metadata_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{DefinedName, SheetData, WorkbookData};

    #[test]
    fn reference_metadata_functions_preserve_dynamic_reference_identity() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "1".to_string());
        sheet.set_cell_text_preserve_style(1, 1, "2".to_string());
        sheet.set_cell_text_preserve_style(2, 1, "=1+1".to_string());
        sheet.formulas.insert((2, 1), "=1+1".to_string());
        let formulas = [
            (0, 3, "=ISREF(OFFSET(A1,1,1))", "TRUE"),
            (1, 3, "=ISREF(INDIRECT(\"A1\"))", "TRUE"),
            (2, 3, "=ROW(OFFSET(A1,1,1))", "2"),
            (3, 3, "=COLUMN(INDIRECT(\"B2\"))", "2"),
            (4, 3, "=ROWS(OFFSET(A1,0,0,2,3))", "2"),
            (5, 3, "=COLUMNS(INDIRECT(\"A1:B3\"))", "2"),
            (6, 3, "=ISFORMULA(INDIRECT(\"B3\"))", "TRUE"),
        ];
        for (row, col, formula, _) in formulas {
            sheet.set_cell_text_preserve_style(row, col, formula.to_string());
            sheet.formulas.insert((row, col), formula.to_string());
        }
        workbook.sheets.push(sheet);

        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        for (row, col, _, expected) in formulas {
            assert_eq!(workbook.sheets[0].rows[row][col].text, expected);
        }
    }

    #[test]
    fn indirect_resolves_defined_names_and_keeps_incremental_dependencies() {
        use super::{recalculate_workbook_incremental_with_kind, ChangeKind};
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        sheet.set_cell_text_preserve_style(0, 0, "2".to_string());
        sheet.set_cell_text_preserve_style(1, 0, "3".to_string());
        sheet.set_cell_text_preserve_style(0, 1, "=SUM(INDIRECT(\"Revenue\"))".to_string());
        sheet.formulas.insert((0, 1), "=SUM(INDIRECT(\"Revenue\"))".to_string());
        sheet.set_cell_text_preserve_style(1, 1, "=SUM(OFFSET(FirstCell,1,0))".to_string());
        sheet.formulas.insert((1, 1), "=SUM(OFFSET(FirstCell,1,0))".to_string());
        sheet.set_cell_text_preserve_style(2, 1, "=ISREF(INDIRECT(\"FirstCell\"))".to_string());
        sheet.formulas.insert((2, 1), "=ISREF(INDIRECT(\"FirstCell\"))".to_string());
        workbook.sheets.push(sheet);
        workbook.risk_info.defined_names.extend([
            DefinedName {
                name: "Revenue".to_string(),
                formula: "S!$A$1:$A$2".to_string(),
                local_sheet_id: None,
                hidden: false,
            },
            DefinedName {
                name: "FirstCell".to_string(),
                formula: "S!$A$1".to_string(),
                local_sheet_id: None,
                hidden: false,
            },
        ]);

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[0].rows[0][1].text, "5");
        assert_eq!(workbook.sheets[0].rows[1][1].text, "3");
        assert_eq!(workbook.sheets[0].rows[2][1].text, "TRUE");
        workbook.sheets[0].set_cell_text_preserve_style(1, 0, "10".to_string());
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, 0, 1, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[0].rows[0][1].text, "12");
        assert_eq!(workbook.sheets[0].rows[1][1].text, "10");
        assert_eq!(workbook.sheets[0].rows[2][1].text, "TRUE");
        assert_eq!(graph.last_recalculated_count, 2);
    }
}


#[cfg(test)]
mod three_dimensional_reference_tests {
    use super::{
        recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph,
        ChangeKind, FormulaDependencyGraph,
    };
    use crate::model::{SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn three_dimensional_references_aggregate_across_inclusive_sheet_span() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let middle = add_sheet(&mut workbook, "Middle Data");
        let last = add_sheet(&mut workbook, "Sheet3");
        set_value(&mut workbook.sheets[first], 0, 0, "1");
        set_value(&mut workbook.sheets[middle], 0, 0, "2");
        set_value(&mut workbook.sheets[last], 0, 0, "3");
        set_value(&mut workbook.sheets[first], 1, 1, "10");
        set_value(&mut workbook.sheets[middle], 1, 1, "20");
        set_value(&mut workbook.sheets[last], 1, 1, "30");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(&mut workbook.sheets[summary], 0, 0, "=SUM(Sheet1:Sheet3!A1)");
        set_formula(&mut workbook.sheets[summary], 1, 0, "=SUM(Sheet1:Sheet3!B2)");
        set_formula(&mut workbook.sheets[summary], 2, 0, "=AVERAGE(Sheet1:Sheet3!A1)");
        set_formula(&mut workbook.sheets[summary], 3, 0, "=COUNT(Sheet1:Sheet3!A1)");
        set_formula(&mut workbook.sheets[summary], 4, 0, "=COUNTBLANK(Sheet1:Sheet3!A1:B2)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "6");
        assert_eq!(workbook.sheets[summary].rows[1][0].text, "60");
        assert_eq!(workbook.sheets[summary].rows[2][0].text, "2");
        assert_eq!(workbook.sheets[summary].rows[3][0].text, "3");
        assert_eq!(workbook.sheets[summary].rows[4][0].text, "6");
    }

    #[test]
    fn three_dimensional_dependencies_invalidate_when_middle_sheet_changes() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let middle = add_sheet(&mut workbook, "Sheet2");
        let last = add_sheet(&mut workbook, "Sheet3");
        set_value(&mut workbook.sheets[first], 0, 0, "1");
        set_value(&mut workbook.sheets[middle], 0, 0, "2");
        set_value(&mut workbook.sheets[last], 0, 0, "3");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(&mut workbook.sheets[summary], 0, 0, "=SUM(Sheet1:Sheet3!A1)");

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "6");

        set_value(&mut workbook.sheets[middle], 0, 0, "20");
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, middle, 0, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "24");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn three_dimensional_reference_metadata_uses_first_sheet_and_range_shape() {
        let mut workbook = WorkbookData::default();
        add_sheet(&mut workbook, "Sheet1");
        add_sheet(&mut workbook, "Sheet2");
        add_sheet(&mut workbook, "Sheet3");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(&mut workbook.sheets[summary], 0, 0, "=ISREF(Sheet1:Sheet3!A1:B2)");
        set_formula(&mut workbook.sheets[summary], 1, 0, "=ROWS(Sheet1:Sheet3!A1:B2)");
        set_formula(&mut workbook.sheets[summary], 2, 0, "=COLUMNS(Sheet1:Sheet3!A1:B2)");
        set_formula(&mut workbook.sheets[summary], 3, 0, "=ROW(Sheet1:Sheet3!A1:B2)");
        set_formula(&mut workbook.sheets[summary], 4, 0, "=COLUMN(Sheet1:Sheet3!A1:B2)");

        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "TRUE");
        assert_eq!(workbook.sheets[summary].rows[1][0].text, "2");
        assert_eq!(workbook.sheets[summary].rows[2][0].text, "2");
        assert_eq!(workbook.sheets[summary].rows[3][0].text, "1");
        assert_eq!(workbook.sheets[summary].rows[4][0].text, "1");
    }

    #[test]
    fn three_dimensional_references_enforce_materialization_limit() {
        let mut workbook = WorkbookData::default();
        add_sheet(&mut workbook, "Sheet1");
        add_sheet(&mut workbook, "Sheet2");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(&mut workbook.sheets[summary], 0, 0, "=SUM(Sheet1:Sheet2!A:A)");
        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "#NUM!");
    }
}


#[cfg(test)]
mod quoted_three_dimensional_reference_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn quoted_sheet_span_names_with_spaces_are_supported() {
        let mut workbook = WorkbookData::default();
        for (name, value) in [("First Sheet", "1"), ("Middle Data", "2"), ("Last Sheet", "3")] {
            let mut sheet = SheetData::default();
            sheet.name = name.to_string();
            sheet.set_cell_text_preserve_style(0, 0, value.to_string());
            workbook.sheets.push(sheet);
        }
        let mut summary = SheetData::default();
        summary.name = "Summary".to_string();
        summary.set_cell_text_preserve_style(0, 0, "=SUM('First Sheet:Last Sheet'!A1)".to_string());
        summary.formulas.insert((0, 0), "=SUM('First Sheet:Last Sheet'!A1)".to_string());
        workbook.sheets.push(summary);

        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        assert_eq!(workbook.sheets[3].rows[0][0].text, "6");
    }
}


#[cfg(test)]
mod static_three_dimensional_dependency_tests {
    use super::{recalculate_workbook_incremental_with_kind, recalculate_workbook_with_graph, ChangeKind, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    fn add_sheet(workbook: &mut WorkbookData, name: &str) -> usize {
        let mut sheet = SheetData::default();
        sheet.name = name.to_string();
        workbook.sheets.push(sheet);
        workbook.sheets.len() - 1
    }

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn lazy_if_branch_registers_quoted_3d_dependencies_on_every_sheet() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "First Sheet");
        let middle = add_sheet(&mut workbook, "Middle Data");
        let last = add_sheet(&mut workbook, "Last Sheet");
        set_value(&mut workbook.sheets[first], 0, 0, "1");
        set_value(&mut workbook.sheets[middle], 0, 0, "2");
        set_value(&mut workbook.sheets[last], 0, 0, "3");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(
            &mut workbook.sheets[summary],
            0,
            0,
            "=IF(FALSE,SUM('First Sheet:Last Sheet'!A1),0)",
        );

        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "0");
        assert_eq!(graph.static_range_dependents.len(), 3);
        assert!(graph.static_range_dependents.iter().any(|entry| entry.1 == first));
        assert!(graph.static_range_dependents.iter().any(|entry| entry.1 == middle));
        assert!(graph.static_range_dependents.iter().any(|entry| entry.1 == last));

        set_value(&mut workbook.sheets[middle], 0, 0, "20");
        recalculate_workbook_incremental_with_kind(
            &mut workbook, &mut graph, middle, 0, 0, ChangeKind::Value,
        );
        assert_eq!(workbook.sheets[summary].rows[0][0].text, "0");
        assert_eq!(graph.last_recalculated_count, 1);
    }

    #[test]
    fn unquoted_3d_full_column_dependency_is_indexed_for_each_sheet() {
        let mut workbook = WorkbookData::default();
        let first = add_sheet(&mut workbook, "Sheet1");
        let middle = add_sheet(&mut workbook, "Sheet2");
        let last = add_sheet(&mut workbook, "Sheet3");
        let summary = add_sheet(&mut workbook, "Summary");
        set_formula(
            &mut workbook.sheets[summary],
            0,
            0,
            "=IF(FALSE,SUM(Sheet1:Sheet3!A:A),0)",
        );
        let mut graph = FormulaDependencyGraph::default();
        recalculate_workbook_with_graph(&mut workbook, &mut graph);
        assert_eq!(graph.static_range_dependents.len(), 3);
        assert!(graph.static_range_dependents.iter().all(|entry| {
            entry.2 == 0 && entry.3 == 0 && entry.4 == 1_048_575 && entry.5 == 0
        }));
        assert!([first, middle, last].iter().all(|sheet| {
            graph.static_range_dependents.iter().any(|entry| entry.1 == *sheet)
        }));
    }
}


#[cfg(test)]
mod implemented_function_registration_tests {
    use super::recalculate_workbook;
    use crate::model::{SheetData, WorkbookData};

    fn set_value(sheet: &mut SheetData, row: usize, col: usize, value: &str) {
        sheet.set_cell_text_preserve_style(row, col, value.to_string());
    }

    fn set_formula(sheet: &mut SheetData, row: usize, col: usize, formula: &str) {
        set_value(sheet, row, col, formula);
        sheet.formulas.insert((row, col), formula.to_string());
    }

    #[test]
    fn implemented_statistics_math_text_and_logical_functions_are_registered() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Functions".to_string();
        for (row, (criterion, value)) in [("red", "10"), ("blue", "20"), ("red", "30")].iter().enumerate() {
            set_value(&mut sheet, row, 0, criterion);
            set_value(&mut sheet, row, 1, value);
        }
        let formulas = [
            (0, 3, "=MEDIAN(1,3,2)", "2"),
            (1, 3, "=SIGN(-5)", "-1"),
            (2, 3, "=REPT(\"ab\",3)", "ababab"),
            (3, 3, "=EXACT(\"A\",\"a\")", "FALSE"),
            (4, 3, "=MAXIFS(B1:B3,A1:A3,\"red\")", "30"),
            (5, 3, "=MINIFS(B1:B3,A1:A3,\"red\")", "10"),
            (6, 3, "=AND(TRUE,1)", "TRUE"),
            (7, 3, "=OR(FALSE,TRUE)", "TRUE"),
            (8, 3, "=NOT(TRUE)", "FALSE"),
        ];
        for (row, col, formula, _) in formulas {
            set_formula(&mut sheet, row, col, formula);
        }
        workbook.sheets.push(sheet);

        recalculate_workbook(&mut workbook);
        for (row, col, formula, expected) in formulas {
            assert_eq!(
                workbook.sheets[0].rows[row][col].text,
                expected,
                "{formula} must dispatch to its implemented evaluator"
            );
        }
    }

    #[test]
    fn implemented_date_and_time_functions_are_registered() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "Dates".to_string();
        let formulas = [
            (0, 0, "=HOUR(TIME(12,30,0))", "12"),
            (1, 0, "=DAYS(DATE(2026,1,3),DATE(2026,1,1))", "2"),
            (2, 0, "=WEEKDAY(DATE(2026,1,4))", "1"),
            (3, 0, "=WEEKNUM(DATE(2026,1,4))", "2"),
            (4, 0, "=DAY(EDATE(DATE(2026,1,31),1))", "28"),
            (5, 0, "=DAY(EOMONTH(DATE(2026,1,15),1))", "28"),
        ];
        for (row, col, formula, _) in formulas {
            set_formula(&mut sheet, row, col, formula);
        }
        workbook.sheets.push(sheet);

        recalculate_workbook(&mut workbook);
        for (row, col, formula, expected) in formulas {
            assert_eq!(
                workbook.sheets[0].rows[row][col].text,
                expected,
                "{formula} must dispatch to its implemented evaluator"
            );
        }
    }
}


#[cfg(test)]
mod extended_text_format_tests {
    use super::{recalculate_workbook_with_graph, FormulaDependencyGraph};
    use crate::model::{SheetData, WorkbookData};

    #[test]
    fn text_supports_elapsed_time_locale_color_and_conditional_sections() {
        let mut workbook = WorkbookData::default();
        let mut sheet = SheetData::default();
        sheet.name = "S".to_string();
        let formulas = [
            "=TEXT(1.5,\"[h]:mm\")",
            "=TEXT(1.5,\"[mm]:ss\")",
            "=TEXT(1234.5,\"[Red]$#,##0.00\")",
            "=TEXT(1234.5,\"[$€-407]#,##0.00\")",
            "=TEXT(123,\"[>=100]0.0;[<100]0.00\")",
            "=TEXT(12,\"[>=100]0.0;[<100]0.00\")",
            "=TEXT(-12.5,\"0.00;[Red](0.00)\")",
        ];
        for (col, formula) in formulas.iter().enumerate() {
            sheet.set_cell_text_preserve_style(1, col, (*formula).to_string());
            sheet.formulas.insert((1, col), (*formula).to_string());
        }
        workbook.sheets.push(sheet);
        recalculate_workbook_with_graph(&mut workbook, &mut FormulaDependencyGraph::default());
        let row = &workbook.sheets[0].rows[1];
        let expected = ["36:00", "2160:00", "$1,234.50", "€1,234.50", "123.0", "12.00", "(12.50)"];
        for (col, wanted) in expected.iter().enumerate() {
            assert_eq!(&row[col].text, wanted, "extended TEXT format result at column {col}");
        }
    }
}

#[cfg(test)]
mod formula_operator_recursion_guard_tests {
    use super::{tokenize, FormulaError};

    #[test]
    fn unary_operator_chain_is_bounded_without_parentheses() {
        let formula = format!("{}1", "-".repeat(129));
        let error = tokenize(&formula).expect_err("129 unary operators must be rejected safely");
        assert!(matches!(error, FormulaError::Unsupported { feature } if feature.contains("一元运算符")));
    }

    #[test]
    fn power_operator_chain_is_bounded_without_parentheses() {
        let formula = format!("1{}", "^1".repeat(129));
        let error = tokenize(&formula).expect_err("129 power operators must be rejected safely");
        assert!(matches!(error, FormulaError::Unsupported { feature } if feature.contains("幂运算")));
    }
}
