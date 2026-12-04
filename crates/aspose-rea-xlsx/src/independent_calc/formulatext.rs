use super::{formula_text, Calculation, CalculationError, Expr, Operand, Value};
use crate::formula_refs;
use anyhow::{Context, Result};
use std::{borrow::Cow, ops::Range};

impl Calculation {
    pub(super) fn formulatext(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let [argument] = args else {
            return Ok(Value::Error(CalculationError::NA));
        };
        let area = match self.formulatext_operand(sheet, argument, depth)? {
            Operand::Reference(area) => area,
            Operand::Scalar(Value::Error(error)) => return Ok(Value::Error(error)),
            Operand::Scalar(_) => return Ok(Value::Error(CalculationError::NA)),
        };
        let address = area.cells().next().context("empty FORMULATEXT reference")?;
        if self.cell_order.skipped_cells.contains(&address) {
            return Ok(Value::Error(CalculationError::NA));
        }
        let (sheet, position) = self
            .dynamic
            .legacy
            .members
            .get(&address)
            .map_or(address, |member| member.anchor);
        let Some(formula) = self.sheets[sheet].formulas.get(&position) else {
            return Ok(Value::Error(CalculationError::NA));
        };
        let source = formula_text(&formula.text)?;
        if source.trim().is_empty() {
            return Ok(Value::Error(CalculationError::NA));
        }
        let (row, col) = formula.offset;
        let source = if (row, col) == (0, 0) {
            source
        } else {
            Cow::Owned(formula_refs::rebase_formula(
                &source,
                i64::from(row),
                i64::from(col),
            )?)
        };
        Ok(Value::Text(display_formula(&source)))
    }

    fn formulatext_operand(
        &mut self,
        sheet: usize,
        argument: &Expr,
        depth: usize,
    ) -> Result<Operand> {
        self.visit(depth)?;
        let next = depth + 1;
        match argument {
            Expr::ReferenceOutsideGrid => Ok(Operand::Scalar(Value::Error(CalculationError::Ref))),
            Expr::OmittedArgument | Expr::ArrayConstant(_) => Ok(Operand::Scalar(Value::Blank)),
            Expr::Call(name, args) if name == "INDIRECT" => {
                self.indirect_operand(sheet, args, next)
            }
            _ => self.operand(sheet, argument, next),
        }
    }
}

const FUTURE_PREFIX: &str = "_xlfn.";

/// The byte spans of FORMULATEXT invocations and whether their token has the OOXML prefix.
pub(super) fn formulatext_calls(formula: &str) -> impl Iterator<Item = (Range<usize>, bool)> + '_ {
    formula_tokens(formula).filter_map(move |span| {
        let prefixed = call_kind(&formula[span.clone()], &formula[span.end..])?;
        Some((span, prefixed))
    })
}

fn call_kind(token: &str, remaining: &str) -> Option<bool> {
    if !remaining.trim_start().starts_with('(') {
        return None;
    }
    if token.eq_ignore_ascii_case("FORMULATEXT") {
        Some(false)
    } else if token.eq_ignore_ascii_case("_xlfn.FORMULATEXT") {
        Some(true)
    } else {
        None
    }
}

fn display_formula(source: &str) -> String {
    let source = source.trim().strip_prefix('=').unwrap_or(source.trim());
    let mut result = String::with_capacity(source.len() + 1);
    result.push('=');
    for span in formula_tokens(source) {
        let token = &source[span.clone()];
        let remaining = &source[span.end..];
        if token.as_bytes()[0].is_ascii_whitespace() {
            let left = source[..span.start].as_bytes().last().copied();
            let right = remaining.as_bytes().first().copied();
            if !insignificant_space(left, right) {
                result.push_str(token);
            }
        } else if call_kind(token, remaining) == Some(true) {
            result.push_str(&token[FUTURE_PREFIX.len()..]);
        } else {
            result.push_str(token);
        }
    }
    result
}

fn insignificant_space(left: Option<u8>, right: Option<u8>) -> bool {
    const SEPARATORS: &[u8] = b",:;!+-*/^&=<>";
    match (left, right) {
        (Some(left), Some(right)) => {
            SEPARATORS.contains(&left)
                || SEPARATORS.contains(&right)
                || matches!(left, b'(' | b'{' | b'%')
                || matches!(right, b')' | b'}' | b'%')
        }
        _ => true,
    }
}

fn formula_tokens(formula: &str) -> impl Iterator<Item = Range<usize>> + '_ {
    let bytes = formula.as_bytes();
    let mut cursor = 0;
    std::iter::from_fn(move || {
        let start = cursor;
        let byte = *bytes.get(cursor)?;
        cursor += 1;
        match byte {
            b'"' | b'\'' => skip_quoted(bytes, &mut cursor, byte),
            b'[' => skip_brackets(bytes, &mut cursor),
            byte if byte.is_ascii_whitespace() => {
                while bytes.get(cursor).is_some_and(u8::is_ascii_whitespace) {
                    cursor += 1;
                }
            }
            byte if is_word_byte(byte) => {
                while bytes.get(cursor).is_some_and(|&part| is_word_byte(part)) {
                    cursor += 1;
                }
            }
            _ => {}
        }
        Some(start..cursor)
    })
}

fn is_word_byte(byte: u8) -> bool {
    !byte.is_ascii() || byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'$' | b'.' | b'\\')
}

fn skip_quoted(bytes: &[u8], cursor: &mut usize, delimiter: u8) {
    while let Some(&byte) = bytes.get(*cursor) {
        *cursor += 1;
        if byte == delimiter {
            if bytes.get(*cursor) != Some(&delimiter) {
                break;
            }
            *cursor += 1;
        }
    }
}

fn skip_brackets(bytes: &[u8], cursor: &mut usize) {
    let mut nesting = 1;
    while let Some(&byte) = bytes.get(*cursor) {
        *cursor += 1;
        match byte {
            b'\'' if matches!(bytes.get(*cursor), Some(b'[' | b']' | b'\'' | b'#' | b'@')) => {
                *cursor += 1;
            }
            b'[' => nesting += 1,
            b']' => {
                nesting -= 1;
                if nesting == 0 {
                    break;
                }
            }
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::{display_formula, formulatext_calls};

    #[test]
    fn formulatext_tokens_preserve_formula_literals_and_reference_intersection() {
        let source = r#"IFERROR( _xlfn.FORMULATEXT(A1:B2 B1:C3), "_xlfn.FORMULATEXT( A1, ""B2"" )") & FORMULATEXT('_xlfn.FORMULATEXT('!A1)"#;
        let calls: Vec<_> = formulatext_calls(source)
            .map(|(span, prefixed)| (&source[span], prefixed))
            .collect();
        assert_eq!(calls, [("_xlfn.FORMULATEXT", true), ("FORMULATEXT", false)]);
        assert_eq!(
            display_formula(source),
            r#"=IFERROR(FORMULATEXT(A1:B2 B1:C3),"_xlfn.FORMULATEXT( A1, ""B2"" )")&FORMULATEXT('_xlfn.FORMULATEXT('!A1)"#,
        );
    }
}
