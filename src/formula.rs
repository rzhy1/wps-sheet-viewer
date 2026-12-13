use crate::model::{CellKind, CellValue, SheetData};
use crate::theme::parse_excel_coord;
use std::collections::{HashMap, HashSet};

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
            FVal::Text(s) => s.trim().parse::<f64>().map_err(|_| "#VALUE!"),
            FVal::Err(e) => Err(e),
        }
    }

    fn as_bool(&self) -> Result<bool, &'static str> {
        match self {
            FVal::Bool(b) => Ok(*b),
            FVal::Num(n) => Ok(*n != 0.0),
            FVal::Empty => Ok(false),
            FVal::Text(s) => {
                if s.eq_ignore_ascii_case("true") {
                    Ok(true)
                } else if s.eq_ignore_ascii_case("false") {
                    Ok(false)
                } else {
                    Err("#VALUE!")
                }
            }
            FVal::Err(e) => Err(e),
        }
    }

    fn as_text(&self) -> String {
        match self {
            FVal::Num(n) => clean_float(*n),
            FVal::Text(s) => s.clone(),
            FVal::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
            FVal::Empty => String::new(),
            FVal::Err(e) => (*e).to_string(),
        }
    }

    fn is_non_empty(&self) -> bool {
        !matches!(self, FVal::Empty) && !(matches!(self, FVal::Text(s) if s.is_empty()))
    }
}

fn clean_float(f: f64) -> String {
    if f.is_nan() {
        return "#NUM!".to_string();
    }
    if f.is_infinite() {
        return "#DIV/0!".to_string();
    }
    if f.fract() == 0.0 && f.abs() < 1e15 {
        format!("{:.0}", f)
    } else {
        let s = format!("{:.10}", f);
        let trimmed = s.trim_end_matches('0').trim_end_matches('.');
        if trimmed == "-0" {
            "0".to_string()
        } else {
            trimmed.to_string()
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Num(f64),
    Str(String),
    Ident(String),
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
    Comma,
    Colon,
    RefError,
}

fn tokenize(expr: &str) -> Result<Vec<Tok>, ()> {
    let mut tokens = Vec::new();
    let chars: Vec<char> = expr.chars().collect();
    let mut i = 0;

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
            ',' | ';' => {
                tokens.push(Tok::Comma);
                i += 1;
            }
            ':' => {
                tokens.push(Tok::Colon);
                i += 1;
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
                i += 1;
                let mut s = String::new();
                while i < chars.len() {
                    if chars[i] == '"' {
                        if chars.get(i + 1) == Some(&'"') {
                            s.push('"');
                            i += 2;
                            continue;
                        }
                        i += 1;
                        break;
                    }
                    s.push(chars[i]);
                    i += 1;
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
                let n = s.parse::<f64>().map_err(|_| ())?;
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
            _ => return Err(()),
        }
    }
    Ok(tokens)
}

enum EvalArg {
    Val(FVal),
    Range((usize, usize), (usize, usize)),
}

enum EvalOutcome {
    Value(FVal),
    Unsupported,
}

struct Evaluator<'a> {
    sheet: &'a SheetData,
    cache: &'a mut HashMap<(usize, usize), Result<FVal, ()>>,
    visiting: &'a mut HashSet<(usize, usize)>,
}

impl<'a> Evaluator<'a> {
    fn eval_cell(&mut self, r: usize, c: usize) -> Result<FVal, ()> {
        if let Some(cached) = self.cache.get(&(r, c)) {
            return cached.clone();
        }
        if let Some(formula) = self.sheet.formulas.get(&(r, c)) {
            if !self.visiting.insert((r, c)) {
                return Ok(FVal::Err("#CYCLE!"));
            }
            let res = self.eval_formula_str(formula);
            self.visiting.remove(&(r, c));
            match res {
                EvalOutcome::Value(v) => {
                    self.cache.insert((r, c), Ok(v.clone()));
                    Ok(v)
                }
                EvalOutcome::Unsupported => {
                    // 遇到尚未支持的复杂函数，保留原缓存展示值
                    let fallback = self.raw_cell_to_fval(r, c);
                    self.cache.insert((r, c), Ok(fallback.clone()));
                    Err(())
                }
            }
        } else {
            Ok(self.raw_cell_to_fval(r, c))
        }
    }

    fn raw_cell_to_fval(&self, r: usize, c: usize) -> FVal {
        let Some(cell) = self.sheet.rows.get(r).and_then(|rw| rw.get(c)) else {
            return FVal::Empty;
        };
        match cell.kind {
            CellKind::Empty => FVal::Empty,
            CellKind::Number => match cell.text.trim().parse::<f64>() {
                Ok(n) => FVal::Num(n),
                Err(_) => FVal::Text(cell.text.clone()),
            },
            CellKind::Bool => FVal::Bool(cell.text.eq_ignore_ascii_case("true")),
            CellKind::Error => FVal::Err("#VALUE!"),
            CellKind::Text | CellKind::Date => {
                if cell.text.is_empty() {
                    FVal::Empty
                } else {
                    FVal::Text(cell.text.clone())
                }
            }
        }
    }

    fn eval_formula_str(&mut self, formula: &str) -> EvalOutcome {
        let expr = formula.trim().trim_start_matches('=');
        let Ok(tokens) = tokenize(expr) else {
            return EvalOutcome::Unsupported;
        };
        if tokens.is_empty() {
            return EvalOutcome::Value(FVal::Empty);
        }
        let mut pos = 0usize;
        match self.parse_cmp(&tokens, &mut pos) {
            Ok(v) if pos == tokens.len() => EvalOutcome::Value(v),
            _ => EvalOutcome::Unsupported,
        }
    }

    fn parse_cmp(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, ()> {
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

    fn parse_concat(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, ()> {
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

    fn parse_add_sub(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, ()> {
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
                (Ok(a), Ok(b)) => FVal::Num(if is_add { a + b } else { a - b }),
                (Err(e), _) | (_, Err(e)) => FVal::Err(e),
            };
        }
        Ok(left)
    }

    fn parse_mul_div(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, ()> {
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
                    if is_mul {
                        FVal::Num(a * b)
                    } else if b == 0.0 {
                        FVal::Err("#DIV/0!")
                    } else {
                        FVal::Num(a / b)
                    }
                }
                (Err(e), _) | (_, Err(e)) => FVal::Err(e),
            };
        }
        Ok(left)
    }

    fn parse_pow(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, ()> {
        let left = self.parse_unary(t, p)?;
        if t.get(*p) == Some(&Tok::Caret) {
            *p += 1;
            let right = self.parse_pow(t, p)?;
            return match (left.as_num(), right.as_num()) {
                (Ok(a), Ok(b)) => Ok(FVal::Num(a.powf(b))),
                (Err(e), _) | (_, Err(e)) => Ok(FVal::Err(e)),
            };
        }
        Ok(left)
    }

    fn parse_unary(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, ()> {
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

    fn parse_primary(&mut self, t: &[Tok], p: &mut usize) -> Result<FVal, ()> {
        let Some(tok) = t.get(*p).cloned() else {
            return Err(());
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
                if t.get(*p) != Some(&Tok::RParen) {
                    return Err(());
                }
                *p += 1;
                Ok(v)
            }
            Tok::Ident(name) => {
                *p += 1;
                if t.get(*p) == Some(&Tok::LParen) {
                    *p += 1;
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
                    if t.get(*p) != Some(&Tok::RParen) {
                        return Err(());
                    }
                    *p += 1;
                    self.eval_function(&name.to_ascii_uppercase(), args)
                } else if name.eq_ignore_ascii_case("TRUE") {
                    Ok(FVal::Bool(true))
                } else if name.eq_ignore_ascii_case("FALSE") {
                    Ok(FVal::Bool(false))
                } else if let Some((r, c)) = parse_excel_coord(&name) {
                    self.eval_cell(r, c)
                        .or_else(|_| Ok(self.raw_cell_to_fval(r, c)))
                } else {
                    Err(())
                }
            }
            _ => Err(()),
        }
    }

    fn parse_fn_arg(&mut self, t: &[Tok], p: &mut usize) -> Result<EvalArg, ()> {
        if let (Some(Tok::Ident(a)), Some(Tok::Colon), Some(Tok::Ident(b))) =
            (t.get(*p), t.get(*p + 1), t.get(*p + 2))
        {
            if let (Some((r0, c0)), Some((r1, c1))) = (parse_excel_coord(a), parse_excel_coord(b)) {
                *p += 3;
                return Ok(EvalArg::Range(
                    (r0.min(r1), c0.min(c1)),
                    (r0.max(r1), c0.max(c1)),
                ));
            }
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
                    FVal::Text(s) => {
                        if let Ok(n) = s.trim().parse::<f64>() {
                            nums.push(n);
                        }
                    }
                    FVal::Empty => {}
                    FVal::Err(e) => return Err(e),
                },
                EvalArg::Range((r0, c0), (r1, c1)) => {
                    let max_r = (*r1).min(self.sheet.rows.len().saturating_sub(1));
                    let max_c = (*c1).min(self.sheet.col_count.saturating_sub(1));
                    for r in *r0..=max_r {
                        for c in *c0..=max_c {
                            let v = self
                                .eval_cell(r, c)
                                .unwrap_or_else(|_| self.raw_cell_to_fval(r, c));
                            match v {
                                FVal::Num(n) => nums.push(n),
                                FVal::Err(e) => return Err(e),
                                _ => {}
                            }
                        }
                    }
                }
            }
        }
        Ok(nums)
    }

    fn collect_all_values(&mut self, args: &[EvalArg]) -> Vec<FVal> {
        let mut vals = Vec::new();
        for arg in args {
            match arg {
                EvalArg::Val(v) => vals.push(v.clone()),
                EvalArg::Range((r0, c0), (r1, c1)) => {
                    let max_r = (*r1).min(self.sheet.rows.len().saturating_sub(1));
                    let max_c = (*c1).min(self.sheet.col_count.saturating_sub(1));
                    for r in *r0..=max_r {
                        for c in *c0..=max_c {
                            let v = self
                                .eval_cell(r, c)
                                .unwrap_or_else(|_| self.raw_cell_to_fval(r, c));
                            vals.push(v);
                        }
                    }
                }
            }
        }
        vals
    }

    fn eval_function(&mut self, name: &str, args: Vec<EvalArg>) -> Result<FVal, ()> {
        match name {
            "SUM" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => FVal::Num(nums.into_iter().sum()),
                Err(e) => FVal::Err(e),
            }),
            "AVERAGE" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => {
                    if nums.is_empty() {
                        FVal::Err("#DIV/0!")
                    } else {
                        FVal::Num(nums.iter().sum::<f64>() / nums.len() as f64)
                    }
                }
                Err(e) => FVal::Err(e),
            }),
            "COUNT" => Ok(match self.collect_numbers(&args) {
                Ok(nums) => FVal::Num(nums.len() as f64),
                Err(e) => FVal::Err(e),
            }),
            "COUNTA" => {
                let vals = self.collect_all_values(&args);
                let cnt = vals.into_iter().filter(|v| v.is_non_empty()).count();
                Ok(FVal::Num(cnt as f64))
            }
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
                    (Ok(na), Ok(nb)) => FVal::Num(na % nb),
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
                let Some(EvalArg::Val(v)) = args.first() else {
                    return Ok(FVal::Err("#VALUE!"));
                };
                Ok(FVal::Text(v.as_text().trim().to_string()))
            }
            "CONCAT" | "CONCATENATE" => {
                let vals = self.collect_all_values(&args);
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
                let vals = self.collect_all_values(&args);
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
                let vals = self.collect_all_values(&args);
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
            _ => Err(()),
        }
    }
}

fn cmp_vals(a: &FVal, b: &FVal, op_code: u8) -> FVal {
    if let FVal::Err(e) = a {
        return FVal::Err(e);
    }
    if let FVal::Err(e) = b {
        return FVal::Err(e);
    }
    let ord = match (a, b) {
        (FVal::Num(na), FVal::Num(nb)) => na.partial_cmp(nb),
        (FVal::Num(na), FVal::Empty) => na.partial_cmp(&0.0),
        (FVal::Empty, FVal::Num(nb)) => 0.0f64.partial_cmp(nb),
        (FVal::Empty, FVal::Empty) => Some(std::cmp::Ordering::Equal),
        (FVal::Bool(ba), FVal::Bool(bb)) => Some(ba.cmp(bb)),
        _ => Some(a.as_text().to_lowercase().cmp(&b.as_text().to_lowercase())),
    };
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

/// 重新计算工作表内所有支持求值的公式单元格
pub fn recalculate_sheet(sheet: &mut SheetData) {
    if sheet.formulas.is_empty() {
        return;
    }
    let coords: Vec<(usize, usize)> = sheet.formulas.keys().copied().collect();
    let mut cache = HashMap::new();
    let mut visiting = HashSet::new();

    {
        let mut eval = Evaluator {
            sheet,
            cache: &mut cache,
            visiting: &mut visiting,
        };
        for &(r, c) in &coords {
            let _ = eval.eval_cell(r, c);
        }
    }

    for (r, c) in coords {
        if let Some(Ok(val)) = cache.get(&(r, c)) {
            if sheet.rows.len() <= r {
                sheet.rows.resize_with(r + 1, Vec::new);
            }
            if sheet.rows[r].len() <= c {
                sheet.rows[r].resize_with(c + 1, CellValue::default);
            }
            let style_idx = sheet.rows[r][c].style_idx;
            let (text, kind) = match val {
                FVal::Num(n) => (clean_float(*n), CellKind::Number),
                FVal::Text(s) => (
                    s.clone(),
                    if s.is_empty() {
                        CellKind::Empty
                    } else {
                        CellKind::Text
                    },
                ),
                FVal::Bool(b) => (
                    if *b { "TRUE" } else { "FALSE" }.to_string(),
                    CellKind::Bool,
                ),
                FVal::Empty => ("0".to_string(), CellKind::Number),
                FVal::Err(e) => ((*e).to_string(), CellKind::Error),
            };
            sheet.rows[r][c] = CellValue {
                text,
                kind,
                style_idx,
                date_serial: None,
            };
            sheet.col_count = sheet.col_count.max(c + 1);
        }
    }
}


#[cfg(test)]
mod ref_error_tests {
    use super::recalculate_sheet;
    use crate::model::{CellKind, SheetData};

    #[test]
    fn ref_error_is_evaluated_as_excel_error_value() {
        let mut sheet = SheetData::default();
        sheet.set_cell_text_preserve_style(0, 0, "=#REF!".to_string());
        sheet.formulas.insert((0, 0), "=#REF!".to_string());

        recalculate_sheet(&mut sheet);

        assert_eq!(sheet.rows[0][0].kind, CellKind::Error);
        assert_eq!(sheet.rows[0][0].text, "#REF!");
    }

    #[test]
    fn ref_error_propagates_through_arithmetic() {
        let mut sheet = SheetData::default();
        sheet.set_cell_text_preserve_style(0, 0, "=#REF!+1".to_string());
        sheet.formulas.insert((0, 0), "=#REF!+1".to_string());

        recalculate_sheet(&mut sheet);

        assert_eq!(sheet.rows[0][0].kind, CellKind::Error);
        assert_eq!(sheet.rows[0][0].text, "#REF!");
    }
}
