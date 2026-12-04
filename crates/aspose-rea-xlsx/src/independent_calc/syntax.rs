use super::{decimal, structured, CellCoord, Value, MAX_DEPTH};
use crate::independent_calc::CalculationError;
use anyhow::{bail, ensure, Context, Result};

#[derive(Debug)]
pub(super) struct Reference {
    pub sheet: Option<String>,
    pub cell: CellCoord,
}

#[derive(Debug)]
pub(super) enum Expr {
    Literal(Value),
    ArrayConstant(Vec<Vec<Value>>),
    OmittedArgument,
    Reference(Reference),
    StructuredReference(structured::Reference),
    Range(Box<Expr>, Box<Expr>),
    ThreeDimensionalReference {
        first_sheet: String,
        last_sheet: String,
        area: Box<Expr>,
    },
    Union(Vec<Expr>),
    Intersection(Box<Expr>, Box<Expr>),
    Name {
        sheet: Option<String>,
        label: String,
    },
    ReferenceOutsideGrid,
    Unary(Unary, Box<Expr>),
    Binary(Binary, Box<Expr>, Box<Expr>),
    Call(String, Vec<Expr>),
}

impl Expr {
    pub(super) fn is_literal_expression(&self) -> bool {
        match self {
            Self::Literal(_) => true,
            Self::Unary(_, inner) => inner.is_literal_expression(),
            Self::Binary(_, left, right) => {
                left.is_literal_expression() && right.is_literal_expression()
            }
            _ => false,
        }
    }

    fn can_be_reference(&self) -> bool {
        match self {
            Self::Reference(_)
            | Self::StructuredReference(_)
            | Self::Range(_, _)
            | Self::ThreeDimensionalReference { .. }
            | Self::Union(_)
            | Self::Intersection(_, _)
            | Self::Name { .. }
            | Self::ReferenceOutsideGrid => true,
            Self::Call(name, _) => matches!(
                name.as_str(),
                "INDEX" | "OFFSET" | "CHOOSE" | "XLOOKUP" | "_XLFN.XLOOKUP" | "ANCHORARRAY"
            ),
            _ => false,
        }
    }
}

#[derive(Clone, Copy, Debug)]
pub(super) enum Unary {
    Plus,
    Minus,
    Percent,
}

#[derive(Clone, Copy, Debug)]
pub(super) enum Binary {
    Add,
    Subtract,
    Multiply,
    Divide,
    Power,
    Concatenate,
    Equal,
    NotEqual,
    Less,
    LessEqual,
    Greater,
    GreaterEqual,
}

impl Binary {
    fn precedence(self) -> u8 {
        match self {
            Self::Power => 5,
            Self::Multiply | Self::Divide => 4,
            Self::Add | Self::Subtract => 3,
            Self::Concatenate => 2,
            _ => 1,
        }
    }
}

pub(super) fn parse(text: &str, offset: (i32, i32)) -> Result<Expr> {
    parse_cell_formula(text, offset).map(|(expr, _)| expr)
}

pub(super) fn parse_cell_formula(text: &str, offset: (i32, i32)) -> Result<(Expr, bool)> {
    parse_formula(text, offset, false)
}

pub(super) fn parse_defined_name(text: &str) -> Result<Expr> {
    parse_formula(text, (0, 0), true).map(|(expr, _)| expr)
}

fn parse_formula(text: &str, offset: (i32, i32), require_absolute: bool) -> Result<(Expr, bool)> {
    const MAX_FORMULA_BYTES: usize = 8192;
    ensure!(
        text.len() <= MAX_FORMULA_BYTES,
        "formula preview length limit"
    );
    let text = text.trim();
    let mut parser = Parser {
        tail: text.strip_prefix('=').unwrap_or(text),
        nodes_left: 512,
        offset,
        require_absolute,
        reference_operators: false,
        final_add_or_subtract: false,
    };
    let result = parser.expression(1, 0)?;
    ensure!(
        parser.tail.trim().is_empty(),
        "unsupported formula syntax near {:?}",
        parser.tail
    );
    Ok((result, parser.final_add_or_subtract))
}

struct Parser<'a> {
    tail: &'a str,
    nodes_left: usize,
    offset: (i32, i32),
    require_absolute: bool,
    reference_operators: bool,
    final_add_or_subtract: bool,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Axis {
    Row,
    Column,
}

struct AxisEndpoint {
    sheet: Option<String>,
    axis: Axis,
    index: u32,
    absolute: bool,
}

impl<'a> Parser<'a> {
    fn take(&mut self, token: &str) -> bool {
        let tail = self.tail.trim_start();
        if let Some(rest) = tail.strip_prefix(token) {
            self.tail = rest;
            true
        } else {
            // Keep whitespace available to the reference intersection parser.
            if !self.reference_operators {
                self.tail = tail;
            }
            false
        }
    }

    fn node(&mut self, expr: Expr) -> Result<Expr> {
        self.nodes_left = self
            .nodes_left
            .checked_sub(1)
            .context("formula preview node limit")?;
        Ok(expr)
    }

    fn expression(&mut self, precedence: u8, depth: usize) -> Result<Expr> {
        ensure!(depth < MAX_DEPTH, "formula nesting limit");
        let mut lhs = self.prefix(depth)?;
        loop {
            let Some((token, op)) = self.binary() else {
                break;
            };
            if op.precedence() < precedence {
                break;
            }
            self.tail = &self.tail[token.len()..];
            let rhs = self.expression(op.precedence() + 1, depth + 1)?;
            lhs = self.node(Expr::Binary(op, Box::new(lhs), Box::new(rhs)))?;
            if depth == 0 {
                self.final_add_or_subtract = matches!(op, Binary::Add | Binary::Subtract);
            }
        }
        Ok(lhs)
    }

    fn binary(&mut self) -> Option<(&'static str, Binary)> {
        self.tail = self.tail.trim_start();
        use Binary::*;
        [
            ("<>", NotEqual),
            ("<=", LessEqual),
            (">=", GreaterEqual),
            ("=", Equal),
            ("<", Less),
            (">", Greater),
            ("&", Concatenate),
            ("+", Add),
            ("-", Subtract),
            ("*", Multiply),
            ("/", Divide),
            ("^", Power),
        ]
        .into_iter()
        .find(|(token, _)| self.tail.starts_with(token))
    }

    fn prefix(&mut self, depth: usize) -> Result<Expr> {
        ensure!(depth < MAX_DEPTH, "formula nesting limit");
        if self.take("-") {
            let inner = self.prefix(depth + 1)?;
            return self.node(Expr::Unary(Unary::Minus, Box::new(inner)));
        }
        if self.take("+") {
            let inner = self.prefix(depth + 1)?;
            return self.node(Expr::Unary(Unary::Plus, Box::new(inner)));
        }
        let mut expr = self.reference_expression(depth)?;
        if self.reference_operators {
            while expr.can_be_reference() && self.take_intersection() {
                let right = self.reference_expression(depth)?;
                ensure!(
                    right.can_be_reference(),
                    "intersection needs two references"
                );
                expr = self.node(Expr::Intersection(Box::new(expr), Box::new(right)))?;
            }
        }
        while self.take("%") {
            expr = self.node(Expr::Unary(Unary::Percent, Box::new(expr)))?;
        }
        Ok(expr)
    }

    fn reference_expression(&mut self, depth: usize) -> Result<Expr> {
        let sheets = if self.reference_operators {
            self.sheet_span()
        } else {
            None
        };
        let mut expr = match self.whole_axis()? {
            Some(range) => range,
            None => {
                let start = self.atom(depth)?;
                if self.take(":") {
                    let end = self.atom(depth)?;
                    self.node(Expr::Range(Box::new(start), Box::new(end)))?
                } else {
                    start
                }
            }
        };
        if let Some((first_sheet, last_sheet)) = sheets {
            ensure!(expr.can_be_reference(), "3D sheet span needs a reference");
            expr = self.node(Expr::ThreeDimensionalReference {
                first_sheet,
                last_sheet,
                area: Box::new(expr),
            })?;
        }
        if self.take("#") {
            expr = self.node(Expr::Call("ANCHORARRAY".to_owned(), vec![expr]))?;
        }
        Ok(expr)
    }

    fn take_intersection(&mut self) -> bool {
        if !self.tail.starts_with(' ') {
            return false;
        }
        let rest = self.tail.trim_start();
        if rest.chars().next().is_some_and(|first| {
            first.is_alphanumeric() || matches!(first, '$' | '_' | '\'' | '[' | '(' | '\\')
        }) {
            self.tail = rest;
            true
        } else {
            false
        }
    }

    fn sheet_span(&mut self) -> Option<(String, String)> {
        let original = self.tail;
        let result = (|| {
            let first = self.sheet_token()?;
            let (first, last) = if let Some((first, last)) = first.split_once(':') {
                (first.to_owned(), last.to_owned())
            } else {
                self.take(":").then_some(())?;
                (first, self.sheet_token()?)
            };
            (!first.is_empty() && !last.is_empty() && self.take("!")).then_some((first, last))
        })();
        if result.is_none() {
            self.tail = original;
        }
        result
    }

    fn sheet_token(&mut self) -> Option<String> {
        if self.take("'") {
            self.quoted('\'').ok()
        } else {
            self.word().ok().map(str::to_owned)
        }
    }

    fn whole_axis(&mut self) -> Result<Option<Expr>> {
        let original = self.tail;
        let endpoints = (|| {
            let first = self.axis_endpoint()?;
            if !self.take(":") {
                return None;
            }
            let last = self.axis_endpoint()?;
            (first.axis == last.axis).then_some((first, last))
        })();
        let Some((first, last)) = endpoints else {
            self.tail = original;
            return Ok(None);
        };
        let axis = first.axis;
        let (limit, offset) = match axis {
            Axis::Row => (1_048_576, self.offset.0),
            Axis::Column => (16_384, self.offset.1),
        };
        if self.require_absolute {
            ensure!(
                first.absolute && last.absolute,
                "relative whole-axis defined-name reference"
            );
        }
        let shifted = |endpoint: &AxisEndpoint| {
            i64::from(endpoint.index)
                + if endpoint.absolute {
                    0
                } else {
                    i64::from(offset)
                }
        };
        let (start, end) = (shifted(&first), shifted(&last));
        if !(1..=limit).contains(&start) || !(1..=limit).contains(&end) {
            return self.node(Expr::ReferenceOutsideGrid).map(Some);
        }
        let (start, end) = (start as u32, end as u32);
        let (start, end) = match axis {
            Axis::Row => (
                CellCoord { row: start, col: 1 },
                CellCoord {
                    row: end,
                    col: 16_384,
                },
            ),
            Axis::Column => (
                CellCoord { row: 1, col: start },
                CellCoord {
                    row: 1_048_576,
                    col: end,
                },
            ),
        };
        let first = self.node(Expr::Reference(Reference {
            sheet: first.sheet,
            cell: start,
        }))?;
        let last = self.node(Expr::Reference(Reference {
            sheet: last.sheet,
            cell: end,
        }))?;
        self.node(Expr::Range(Box::new(first), Box::new(last)))
            .map(Some)
    }

    fn axis_endpoint(&mut self) -> Option<AxisEndpoint> {
        let (sheet, word) = if self.take("'") {
            let sheet = self.quoted('\'').ok()?;
            if !self.take("!") {
                return None;
            }
            (Some(sheet), self.word().ok()?)
        } else {
            let word = self.word().ok()?;
            if self.take("!") {
                (Some(word.to_owned()), self.word().ok()?)
            } else {
                (None, word)
            }
        };
        let (absolute, raw) = word
            .strip_prefix('$')
            .map_or((false, word), |raw| (true, raw));
        let (axis, index) = if raw.bytes().all(|byte| byte.is_ascii_digit()) {
            (Axis::Row, raw.parse().ok()?)
        } else if (1..=3).contains(&raw.len()) && raw.bytes().all(|byte| byte.is_ascii_alphabetic())
        {
            let column = raw.bytes().fold(0, |n, c| {
                n * 26 + u32::from(c.to_ascii_uppercase() - b'A' + 1)
            });
            (Axis::Column, column)
        } else {
            return None;
        };
        Some(AxisEndpoint {
            sheet,
            axis,
            index,
            absolute,
        })
    }

    fn array_constant(&mut self, depth: usize) -> Result<Expr> {
        let mut rows: Vec<Vec<Value>> = Vec::new();
        loop {
            let mut row = Vec::new();
            loop {
                let value = match self.prefix(depth + 1)? {
                    Expr::Literal(value) => value,
                    Expr::Unary(op @ (Unary::Plus | Unary::Minus), value) => match *value {
                        Expr::Literal(Value::Number(value)) => {
                            super::unary(op, Value::Number(value))
                        }
                        _ => bail!("array constant sign requires a number"),
                    },
                    _ => bail!("unsupported value in an array constant"),
                };
                row.push(value);
                if !self.take(",") {
                    break;
                }
            }
            ensure!(
                rows.first().is_none_or(|first| first.len() == row.len()),
                "array constant rows have unequal lengths"
            );
            rows.push(row);
            if self.take("}") {
                return self.node(Expr::ArrayConstant(rows));
            }
            ensure!(self.take(";"), "missing array constant delimiter");
        }
    }

    fn atom(&mut self, depth: usize) -> Result<Expr> {
        self.tail = self.tail.trim_start();
        if self.take("(") {
            let expr = self.expression(1, depth + 1)?;
            if self.reference_operators && self.take(",") {
                ensure!(
                    expr.can_be_reference(),
                    "reference union requires references"
                );
                let mut references = vec![expr];
                loop {
                    let reference = self.expression(1, depth + 1)?;
                    ensure!(
                        reference.can_be_reference(),
                        "reference union requires references"
                    );
                    references.push(reference);
                    if !self.take(",") {
                        break;
                    }
                }
                ensure!(self.take(")"), "missing closing parenthesis");
                return self.node(Expr::Union(references));
            }
            ensure!(self.take(")"), "missing closing parenthesis");
            return Ok(expr);
        }
        if self.take("{") {
            return self.array_constant(depth);
        }
        if self.take("\"") {
            let value = self.quoted('"')?;
            return self.node(Expr::Literal(Value::Text(value)));
        }
        if self.tail.starts_with('#') {
            for (token, error) in [
                ("#NULL!", CalculationError::Null),
                ("#SPILL!", CalculationError::Spill),
                ("#DIV/0!", CalculationError::Div0),
                ("#VALUE!", CalculationError::Value),
                ("#REF!", CalculationError::Ref),
                ("#NAME?", CalculationError::Name),
                ("#NUM!", CalculationError::Num),
                ("#N/A", CalculationError::NA),
            ] {
                if self.take(token) {
                    return self.node(Expr::Literal(Value::Error(error)));
                }
            }
            bail!("unsupported formula error literal near {:?}", self.tail);
        }
        if self
            .tail
            .as_bytes()
            .first()
            .is_some_and(|b| b.is_ascii_digit() || *b == b'.')
        {
            let number = self.number()?;
            return self.node(Expr::Literal(Value::Number(number)));
        }
        if self.take("'") {
            let name = self.quoted('\'')?;
            ensure!(
                self.take("!"),
                "quoted sheet name requires a cell reference"
            );
            let address = self.word()?;
            return self.reference(Some(name), address);
        }
        if self.tail.starts_with('[') {
            let reference = structured::parse(None, &mut self.tail)?;
            return self.node(Expr::StructuredReference(reference));
        }
        let word = self.word()?;
        if self.take("!") {
            let address = self.word()?;
            return self.reference(Some(word.to_owned()), address);
        }
        if self.tail.trim_start().starts_with('[') {
            let reference = structured::parse(Some(word.to_owned()), &mut self.tail)?;
            return self.node(Expr::StructuredReference(reference));
        }
        if self.take("(") {
            let mut args = Vec::new();
            if !self.take(")") {
                loop {
                    self.tail = self.tail.trim_start();
                    let arg = if self.tail.starts_with([',', ')']) {
                        self.node(Expr::OmittedArgument)?
                    } else {
                        let previous = self.reference_operators;
                        self.reference_operators |= word.eq_ignore_ascii_case("ROW")
                            || word.eq_ignore_ascii_case("COLUMN")
                            || word.eq_ignore_ascii_case("ROWS")
                            || word.eq_ignore_ascii_case("COLUMNS")
                            || (word.eq_ignore_ascii_case("SUBTOTAL") && !args.is_empty());
                        let argument = self.expression(1, depth + 1);
                        self.reference_operators = previous;
                        argument?
                    };
                    args.push(arg);
                    if self.take(")") {
                        break;
                    }
                    ensure!(self.take(","), "missing comma in formula arguments");
                }
            }
            return self.node(Expr::Call(word.to_ascii_uppercase(), args));
        }
        if word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE") {
            return self.node(Expr::Literal(Value::Boolean(
                word.eq_ignore_ascii_case("TRUE"),
            )));
        }
        self.reference(None, word)
    }

    fn reference(&mut self, sheet: Option<String>, address: &str) -> Result<Expr> {
        let value = address.strip_prefix('$').unwrap_or(address);
        let letters = value.bytes().take_while(u8::is_ascii_alphabetic).count();
        let (row, absolute_row) = match value[letters..].strip_prefix('$') {
            Some(row) => (row, true),
            None => (&value[letters..], false),
        };
        let cell = if letters != 0 && !row.is_empty() && row.bytes().all(|b| b.is_ascii_digit()) {
            match CellCoord::parse(address) {
                Ok(cell) => Some(cell),
                Err(error) if address.contains('$') => return Err(error),
                Err(_) => None,
            }
        } else {
            None
        };
        let Some(cell) = cell else {
            ensure!(!address.contains('$'), "invalid cell reference {address:?}");
            return self.node(Expr::Name {
                sheet,
                label: address.to_owned(),
            });
        };
        let absolute_col = address.starts_with('$');
        ensure!(
            !self.require_absolute || (absolute_row && absolute_col),
            "relative defined-name reference {address:?}"
        );
        let row = cell.row as i32 + if absolute_row { 0 } else { self.offset.0 };
        let col = cell.col as i32 + if absolute_col { 0 } else { self.offset.1 };
        self.node(
            if (1..=1_048_576).contains(&row) && (1..=16_384).contains(&col) {
                Expr::Reference(Reference {
                    sheet,
                    cell: CellCoord {
                        row: row as u32,
                        col: col as u32,
                    },
                })
            } else {
                Expr::ReferenceOutsideGrid
            },
        )
    }

    fn word(&mut self) -> Result<&'a str> {
        self.tail = self.tail.trim_start();
        let end = self
            .tail
            .char_indices()
            .find_map(|(index, c)| {
                (!c.is_alphanumeric() && !matches!(c, '_' | '$' | '.' | '\\')).then_some(index)
            })
            .unwrap_or(self.tail.len());
        ensure!(end > 0, "unsupported formula syntax near {:?}", self.tail);
        let (word, rest) = self.tail.split_at(end);
        self.tail = rest;
        Ok(word)
    }

    fn number(&mut self) -> Result<f64> {
        let original = self.tail;
        self.skip_digits();
        if let Some(rest) = self.tail.strip_prefix('.') {
            self.tail = rest;
            self.skip_digits();
        }
        if let Some(rest) = self.tail.strip_prefix(['e', 'E']) {
            self.tail = rest.strip_prefix(['+', '-']).unwrap_or(rest);
            self.skip_digits();
        }
        let literal = &original[..original.len() - self.tail.len()];
        let number = decimal::literal(literal)
            .with_context(|| format!("invalid numeric literal {literal:?}"))?;
        ensure!(number.is_finite(), "non-finite numeric literal");
        Ok(number)
    }

    fn skip_digits(&mut self) {
        self.tail = self.tail.trim_start_matches(|c: char| c.is_ascii_digit());
    }

    fn quoted(&mut self, quote: char) -> Result<String> {
        let mut text = String::new();
        loop {
            let Some((part, rest)) = self.tail.split_once(quote) else {
                bail!("unterminated quoted formula value");
            };
            text.push_str(part);
            if let Some(after_escape) = rest.strip_prefix(quote) {
                text.push(quote);
                self.tail = after_escape;
            } else {
                self.tail = rest;
                return Ok(text);
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::{parse, Expr};

    #[test]
    fn subtotal_reference_operators_keep_arguments_distinct() {
        let Expr::Call(_, arguments) =
            parse("SUBTOTAL(9,'First Region:Last Region'!B2:B7)", (0, 0)).unwrap()
        else {
            panic!("expected SUBTOTAL call");
        };
        let [_, Expr::ThreeDimensionalReference {
            first_sheet,
            last_sheet,
            area,
        }] = arguments.as_slice()
        else {
            panic!("expected a single three-dimensional reference argument");
        };
        assert_eq!(first_sheet, "First Region");
        assert_eq!(last_sheet, "Last Region");
        assert!(matches!(area.as_ref(), Expr::Range(_, _)));

        let Expr::Call(_, arguments) =
            parse("SUBTOTAL(9,(Data!B2:B3,Data!B6:B7))", (0, 0)).unwrap()
        else {
            panic!("expected SUBTOTAL call");
        };
        let [_, Expr::Union(areas)] = arguments.as_slice() else {
            panic!("expected a single union argument");
        };
        assert!(matches!(
            areas.as_slice(),
            [Expr::Range(_, _), Expr::Range(_, _)]
        ));

        let Expr::Call(_, arguments) =
            parse("SUBTOTAL(9,Data!B2:B5 Data!B3:B6, Data!C2:C6)", (0, 0)).unwrap()
        else {
            panic!("expected SUBTOTAL call");
        };
        let [_, Expr::Intersection(left, right), Expr::Range(_, _)] = arguments.as_slice() else {
            panic!("expected intersection and range as separate arguments");
        };
        assert!(matches!(left.as_ref(), Expr::Range(_, _)));
        assert!(matches!(right.as_ref(), Expr::Range(_, _)));
    }
}
