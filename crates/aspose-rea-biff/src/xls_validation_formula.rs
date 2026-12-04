//! DV expression text only; reuse the existing scanner/RPN text composer.
//! Relative origin and scalar spelling follow source/spec and reports88..90.
use crate::xls_3d_formula::{needs_quote, reference_expression, Links, Token};
use anyhow::{ensure, Context, Result};
use std::collections::BTreeMap;

fn word(raw: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([raw[at], raw[at + 1]])
}

fn reference(row: u16, col: u16, origin: (u16, u16), relative: bool) -> Result<String> {
    let row_relative = col & 0x8000 != 0;
    let col_relative = col & 0x4000 != 0;
    let row = if relative && row_relative {
        origin.0.wrapping_add(row)
    } else {
        row
    };
    let index = col & 0x3fff;
    let column = if relative && col_relative {
        let offset = ((col << 2) as i16) >> 2;
        ensure!((-255..=255).contains(&offset), "UNKNOWN: DV column offset");
        (i32::from(origin.1) + i32::from(offset)).rem_euclid(256) as u16
    } else {
        ensure!(index < 256, "UNKNOWN: DV absolute column outside BIFF8");
        index
    };
    Ok(format!(
        "{}{}{}{}",
        if col_relative { "" } else { "$" },
        crate::CellCoord::column_name(u32::from(column) + 1),
        if row_relative { "" } else { "$" },
        u32::from(row) + 1
    ))
}

pub(crate) fn render(
    raw: &[u8],
    origin: (u16, u16),
    literal_list: bool,
    names: &BTreeMap<u32, String>,
) -> Result<String> {
    render_expression(raw, origin, literal_list, names, false, None)
}

pub(crate) fn render_conditional(raw: &[u8], origin: (u16, u16)) -> Result<String> {
    render_classic_conditional(raw, origin, None)
}

pub(super) fn render_classic_conditional(
    raw: &[u8],
    origin: (u16, u16),
    links: Option<&Links>,
) -> Result<String> {
    render_expression(raw, origin, false, &BTreeMap::new(), true, links)
}

fn render_expression(
    raw: &[u8],
    origin: (u16, u16),
    literal_list: bool,
    names: &BTreeMap<u32, String>,
    conditional: bool,
    links: Option<&Links>,
) -> Result<String> {
    let mut tokens = crate::xls_3d_formula::scan_tokens(raw)
        .map_err(|failure| anyhow::anyhow!("UNKNOWN: DV tokens: {}", failure.reason))?;
    ensure!(!tokens.is_empty(), "empty validation expression");
    if let [attribute, argument, function] = tokens.as_slice() {
        // A volatile marker, a quoted string, and a one-argument Ftab
        // INDIRECT are the bound list form in the payroll workbook.
        if !conditional
            && !literal_list
            && attribute.kind == 0x19
            && argument.kind == 0x17
            && function.kind == 0x22
            && raw.get(..4) == Some(&[0x19, 0x01, 0, 0])
            && raw.get(function.start..) == Some(&[0x22, 0x01, 0x94, 0])
        {
            let text = reference_expression(raw, std::slice::from_ref(argument), &BTreeMap::new())
                .map_err(|reason| anyhow::anyhow!("UNKNOWN: INDIRECT argument: {reason}"))?;
            return Ok(format!("INDIRECT({text})"));
        }
    }
    if literal_list {
        ensure!(
            tokens.len() == 1 && tokens[0].kind == 0x17,
            "UNKNOWN: literal list is not one PtgStr"
        );
        let literal = tokens[0]
            .literal
            .as_mut()
            .context("DV list string missing")?;
        ensure!(
            !literal.chars().any(|c| c.is_control() && c != '\0'),
            "UNKNOWN: control characters in DV list"
        );
        *literal = literal.replace('\0', ",");
    }
    let mut operands = BTreeMap::new();
    for t in &mut tokens {
        let at = t.start;
        let text = match t.kind {
            0x24 | 0x2c => Some(reference(
                word(raw, at + 1),
                word(raw, at + 3),
                origin,
                t.kind == 0x2c,
            )?),
            0x25 | 0x2d => Some(format!(
                "{}:{}",
                reference(word(raw, at + 1), word(raw, at + 5), origin, t.kind == 0x2d)?,
                reference(word(raw, at + 3), word(raw, at + 7), origin, t.kind == 0x2d)?
            )),
            0x23 => {
                let index = u32::from_le_bytes(raw[at + 1..at + 5].try_into()?);
                Some(
                    names
                        .get(&index)
                        .with_context(|| format!("UNKNOWN: DV Lbl ordinal {index}"))?
                        .clone(),
                )
            }
            0x1f => Some(crate::xls_number_text::validation_literal(
                f64::from_le_bytes(raw[at + 1..at + 9].try_into()?),
            )?),
            0x3c if conditional => {
                let sheet = links
                    .context("conditional 3D error without workbook sheet links")?
                    .local_worksheet_for_chart(usize::from(word(raw, at + 1)))?;
                let label = if needs_quote(sheet) {
                    format!("'{}'", sheet.replace('\'', "''"))
                } else {
                    sheet.to_owned()
                };
                Some(format!("{label}!#REF!"))
            }
            0x3a | 0x3b => anyhow::bail!("UNKNOWN: DV 3D reference expression"),
            _ => None,
        };
        if let Some(text) = text {
            operands.insert(at, text);
            // An already bound atomic operand in the shared text composer.
            // Source bytes, token length, classes and caches are not modified.
            t.kind = 0x3a;
        }
    }
    if conditional {
        tokens = bind_conditional_functions(raw, tokens, &mut operands)?;
    }
    let field = if conditional { "conditional" } else { "DV" };
    reference_expression(raw, &tokens, &operands)
        .map_err(|reason| anyhow::anyhow!("UNKNOWN: {field} expression: {reason}"))
}

// Resolve the measured conditional-only ROW() and MOD(a,b) to atomic text.
// The existing expression composer still owns operator grouping and all
// argument text. No source token or workbook cache is changed.
fn bind_conditional_functions(
    raw: &[u8],
    tokens: Vec<Token>,
    operands: &mut BTreeMap<usize, String>,
) -> Result<Vec<Token>> {
    let mut reduced = Vec::with_capacity(tokens.len());
    for mut token in tokens {
        let start = token.start;
        let text = match token.kind {
            0x22 if raw[start + 1] == 0 && word(raw, start + 2) == 8 => Some("ROW()".into()),
            0x21 if word(raw, start + 1) == 39 => {
                let right = expression_start(raw, &reduced)?;
                let left = expression_start(raw, &reduced[..right])?;
                let render = |part: &[Token]| {
                    reference_expression(raw, part, operands)
                        .map_err(|error| anyhow::anyhow!("conditional argument: {error}"))
                };
                let text = format!(
                    "MOD({},{})",
                    render(&reduced[left..right])?,
                    render(&reduced[right..])?
                );
                reduced.truncate(left);
                Some(text)
            }
            _ => None,
        };
        if let Some(text) = text {
            operands.insert(start, text);
            token.kind = 0x3a;
        }
        reduced.push(token);
    }
    Ok(reduced)
}

fn expression_start(raw: &[u8], tokens: &[Token]) -> Result<usize> {
    let mut needed = 1;
    for (i, token) in tokens.iter().enumerate().rev() {
        let count = match token.kind {
            0x17 | 0x1d | 0x1e | 0x3a | 0x3b => 0,
            0x03..=0x06 | 0x09..=0x11 => 2,
            0x12..=0x15 => 1,
            0x22 => usize::from(raw[token.start + 1]),
            0x19 if raw[token.start + 1] == 0x10 => 1,
            0x29 => continue,
            0x19 if matches!(raw[token.start + 1], 0x01 | 0x02 | 0x04 | 0x08) => continue,
            kind => anyhow::bail!("unmeasured conditional argument token {kind:#04x}"),
        };
        needed = needed - 1 + count;
        if needed == 0 {
            return Ok(i);
        }
    }
    anyhow::bail!("conditional function argument underflow")
}
