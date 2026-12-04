//! Source-specific numeric conversion text, qualified against normal net48 output.
//! This formats existing values; it never evaluates or supplies a formula cache.
use crate::{biff_records, part_text, CellCoord, XlsxEditor, MAIN_NS};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::{collections::BTreeMap, path::Path};

// Rust rounds exact decimal midpoints to even. The net48 numeric formatting
// contract rounds them away from zero. Write x = odd * 2^binary_exponent.
// At decimal unit 10^scale, x/unit is half-integral exactly when its reduced
// power of two is -1 and no factor of five remains in the denominator.
// An odd numerator congruent to 1 mod4 has an even lower integer: only that
// tie needs an increment from Rust's already rounded requested significant digits.
fn even_lower_midpoint(value: f64, scale: i32) -> bool {
    let bits = value.to_bits();
    let exponent = ((bits >> 52) & 0x7ff) as i32;
    let mut odd = bits & ((1_u64 << 52) - 1);
    let mut binary_exponent = if exponent == 0 {
        -1074
    } else {
        odd |= 1_u64 << 52;
        exponent - 1023 - 52
    };
    let zeros = odd.trailing_zeros();
    odd >>= zeros;
    binary_exponent += zeros as i32;
    if scale < 0 {
        // 5^(-scale) is 1 mod4, so it cannot change the parity decision.
        return binary_exponent - scale == -1 && odd % 4 == 1;
    }
    if binary_exponent - scale != -1 {
        return false;
    }
    for _ in 0..scale {
        if odd % 5 != 0 {
            return false;
        }
        odd /= 5;
    }
    odd % 4 == 1
}

fn general(value: f64, precision: usize) -> Result<String> {
    ensure!(
        matches!(precision, 15 | 17),
        "unsupported numeric precision"
    );
    ensure!(
        value.is_finite(),
        "UNKNOWN: nonfinite numeric conversion text"
    );
    if value == 0.0 {
        return Ok("0".to_owned());
    }
    let scientific = format!("{:.*e}", precision - 1, value.abs());
    let (mantissa, exponent) = scientific
        .split_once('e')
        .context("numeric formatter lacks exponent")?;
    let mut exponent = exponent.parse::<i32>()?;
    let mut digits: Vec<u8> = mantissa.bytes().filter(|&b| b != b'.').collect();
    ensure!(
        digits.len() == precision && digits.iter().all(u8::is_ascii_digit),
        "numeric formatter did not produce requested significant digits"
    );
    if even_lower_midpoint(value.abs(), exponent - precision as i32 + 1) {
        let mut carry = true;
        for digit in digits.iter_mut().rev() {
            if *digit != b'9' {
                *digit += 1;
                carry = false;
                break;
            }
            *digit = b'0';
        }
        if carry {
            digits[0] = b'1';
            exponent += 1;
        }
    }
    while digits.len() > 1 && digits.last() == Some(&b'0') {
        digits.pop();
    }
    let digits = std::str::from_utf8(&digits)?;
    let mut output = String::new();
    if value.is_sign_negative() {
        output.push('-');
    }
    if (-4..precision as i32).contains(&exponent) {
        let integer_digits = exponent + 1;
        if integer_digits <= 0 {
            output.push_str("0.");
            output.extend(std::iter::repeat_n('0', (-integer_digits) as usize));
            output.push_str(digits);
        } else if integer_digits as usize >= digits.len() {
            output.push_str(digits);
            output.extend(std::iter::repeat_n(
                '0',
                integer_digits as usize - digits.len(),
            ));
        } else {
            let (integer, fraction) = digits.split_at(integer_digits as usize);
            output.push_str(integer);
            output.push('.');
            output.push_str(fraction);
        }
    } else {
        output.push_str(&digits[..1]);
        if digits.len() > 1 {
            output.push('.');
            output.push_str(&digits[1..]);
        }
        output.push_str(&format!("E{exponent:+03}"));
    }
    Ok(output)
}

pub(crate) fn g17(value: f64) -> Result<String> {
    general(value, 17)
}

/// Shared finite G15 spelling; each consumer qualifies its own value mapping.
pub(crate) fn g15(value: f64) -> Result<String> {
    general(value, 15)
}

/// Report90 finite DV literal spelling. This does not format cells or caches.
pub(crate) fn validation_literal(value: f64) -> Result<String> {
    ensure!(value.is_finite(), "UNKNOWN: nonfinite validation literal");
    if value.abs() < f64::MIN_POSITIVE {
        return Ok("0".to_owned());
    }
    let text = general(value, 15)?;
    let Some((coefficient, exponent)) = text.split_once('E') else {
        return Ok(text);
    };
    let (sign, coefficient) = coefficient
        .strip_prefix('-')
        .map_or(("", coefficient), |body| ("-", body));
    let exponent = exponent.parse::<i32>()?;
    let point = coefficient.find('.').unwrap_or(coefficient.len()) as i32 + exponent;
    let digits: String = coefficient.chars().filter(|c| *c != '.').collect();
    let mut decimal = sign.to_owned();
    if point <= 0 {
        decimal.push_str("0.");
        decimal.extend(std::iter::repeat_n('0', (-point) as usize));
        decimal.push_str(&digits);
    } else if point as usize >= digits.len() {
        decimal.push_str(&digits);
        decimal.extend(std::iter::repeat_n('0', point as usize - digits.len()));
    } else {
        let (integer, fraction) = digits.split_at(point as usize);
        decimal.push_str(integer);
        decimal.push('.');
        decimal.push_str(fraction);
    }
    Ok(if decimal.trim_start_matches('-').len() <= 21 {
        decimal
    } else {
        format!("{sign}{coefficient}E{exponent:+}")
    })
}

fn shift_hundredths(text: &str) -> Result<String> {
    let (coefficient, exponent) = text
        .split_once('E')
        .map_or((text, None), |(a, b)| (a, Some(b)));
    let (sign, coefficient) = coefficient
        .strip_prefix('-')
        .map_or(("", coefficient), |s| ("-", s));
    let point = coefficient.find('.').unwrap_or(coefficient.len()) as i32 - 2;
    let digits: String = coefficient.chars().filter(|&c| c != '.').collect();
    ensure!(
        digits.bytes().all(|b| b.is_ascii_digit()),
        "UNKNOWN: scaled nonfinite RK text"
    );
    let mut result = sign.to_owned();
    if point <= 0 {
        result.push_str("0.");
        result.extend(std::iter::repeat_n('0', (-point) as usize));
        result.push_str(&digits);
    } else {
        let (integer, fraction) = digits.split_at(point as usize);
        result.push_str(integer);
        result.push('.');
        result.push_str(fraction);
    }
    if let Some(exponent) = exponent {
        result.push('E');
        result.push_str(exponent);
    }
    Ok(result)
}

fn rk_value(word: u32) -> f64 {
    if word & 2 != 0 {
        f64::from((word as i32) >> 2)
    } else {
        f64::from_bits(u64::from(word & !3) << 32)
    }
}

fn rk_text(word: u32) -> Result<String> {
    let value = rk_value(word);
    if value == 0.0 {
        return Ok("0".to_owned());
    }
    let unscaled = if word & 2 != 0 {
        ((word as i32) >> 2).to_string()
    } else {
        general(value, 15)?
    };
    if word & 1 == 0 {
        Ok(unscaled)
    } else {
        shift_hundredths(&unscaled)
    }
}

#[derive(Clone, Copy)]
enum Representation {
    Binary64 { bits: u64, formula_cache: bool },
    Rk(u32),
}

type SheetNumbers = BTreeMap<(u32, u32), Representation>;

pub(crate) struct Numbers {
    sheets: BTreeMap<String, SheetNumbers>,
}

fn word(raw: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([raw[at], raw[at + 1]])
}

impl Numbers {
    pub(crate) fn read(input: &Path) -> Result<Self> {
        let data = biff_records::read_workbook_stream(input)?;
        let listing = biff_records::list_worksheet_root_records(&data)?;
        let mut sheets = BTreeMap::new();
        for (name, records) in listing.iter().skip(1) {
            let mut numbers = SheetNumbers::new();
            for &(id, offset, size) in records {
                if !matches!(id, 0x203 | 0x27e | 0xbd | 6) {
                    continue;
                }
                let raw = data
                    .get(offset + 4..offset + 4 + size)
                    .context("truncated numeric source record")?;
                ensure!(size >= 6, "truncated numeric source cell");
                let row = u32::from(word(raw, 0));
                let column = u32::from(word(raw, 2));
                let mut entries = Vec::new();
                match id {
                    0x203 => {
                        ensure!(size == 14, "malformed Number source");
                        entries.push((
                            column,
                            Representation::Binary64 {
                                bits: u64::from_le_bytes(raw[6..14].try_into()?),
                                formula_cache: false,
                            },
                        ));
                    }
                    6 => {
                        ensure!(size >= 22, "truncated numeric FORMULA source");
                        if raw[12..14] != [255, 255] {
                            entries.push((
                                column,
                                Representation::Binary64 {
                                    bits: u64::from_le_bytes(raw[6..14].try_into()?),
                                    formula_cache: true,
                                },
                            ));
                        }
                    }
                    0x27e => {
                        ensure!(size == 10, "malformed RK source");
                        entries.push((
                            column,
                            Representation::Rk(u32::from_le_bytes(raw[6..10].try_into()?)),
                        ));
                    }
                    0xbd => {
                        ensure!(size >= 12 && (size - 6) % 6 == 0, "malformed MulRK source");
                        let last = u32::from(word(raw, size - 2));
                        ensure!(
                            last >= column
                                && last < 256
                                && (last - column + 1) as usize == (size - 6) / 6,
                            "MulRK column mismatch"
                        );
                        for i in 0..(size - 6) / 6 {
                            let at = 6 + i * 6;
                            entries.push((
                                column + i as u32,
                                Representation::Rk(u32::from_le_bytes(raw[at..at + 4].try_into()?)),
                            ));
                        }
                    }
                    _ => unreachable!(),
                }
                for (slot, (column, representation)) in entries.into_iter().enumerate() {
                    ensure!(
                        column < 256 && numbers.insert((row, column), representation).is_none(),
                        "UNKNOWN: invalid/duplicate numeric source position"
                    );
                    if let Representation::Rk(raw_word) = representation {
                        ensure!(
                            rk_value(raw_word).is_finite(),
                            "UNSUPPORTED: nonfinite BIFF8 literal {name:?}!{} record=0x{id:04x} offset={offset} slot={slot} word=0x{raw_word:08x}",
                            CellCoord { row: row + 1, col: column + 1 }.reference()
                        );
                    }
                }
            }
            ensure!(
                sheets.insert(name.clone(), numbers).is_none(),
                "duplicate numeric source sheet"
            );
        }
        Ok(Self { sheets })
    }
}

fn rewrite(xml: &str, source: &SheetNumbers) -> Result<Option<String>> {
    let document = Document::parse(xml)?;
    let mut edits = Vec::new();
    for cell in document.descendants().filter(|n| {
        n.has_tag_name((MAIN_NS, "c"))
            && n.parent().is_some_and(|p| p.has_tag_name((MAIN_NS, "row")))
    }) {
        let mut values = cell.children().filter(|n| n.has_tag_name((MAIN_NS, "v")));
        let Some(value) = values.next() else {
            continue;
        };
        let at = CellCoord::parse(
            cell.attribute("r")
                .context("numeric output lacks coordinate")?,
        )?;
        let origin = source.get(&(at.row - 1, at.col - 1));
        if origin.is_none() && cell.attribute("t").is_some_and(|t| t != "n") {
            continue;
        }
        let origin = origin.context("UNKNOWN: numeric output lacks original representation")?;
        ensure!(
            values.next().is_none(),
            "UNKNOWN: duplicate numeric v nodes"
        );
        let mut children = value.children();
        let text_node = children.next().context("UNKNOWN: empty numeric v node")?;
        ensure!(
            text_node.is_text() && children.next().is_none(),
            "UNKNOWN: structured numeric v node"
        );
        let text = text_node.text().context("numeric text node lacks text")?;
        let range = text_node.range();
        ensure!(&xml[range.clone()] == text, "UNKNOWN: encoded numeric text");
        let new = match *origin {
            Representation::Binary64 {
                bits,
                formula_cache,
            } => {
                ensure!(
                    !cell.attribute("t").is_some_and(|t| t != "n"),
                    "UNKNOWN: binary64 source has nonnumeric output type"
                );
                ensure!(
                    cell.children().any(|n| n.has_tag_name((MAIN_NS, "f"))) == formula_cache,
                    "UNKNOWN: numeric source formula role changed"
                );
                let current = text
                    .parse::<f64>()
                    .context("invalid binary64 output text")?;
                ensure!(
                    current.to_bits() == bits,
                    "UNKNOWN: source binary64 differs from reader/writer value"
                );
                g17(f64::from_bits(bits))?
            }
            Representation::Rk(word) => {
                ensure!(
                    !cell.children().any(|n| n.has_tag_name((MAIN_NS, "f"))),
                    "UNKNOWN: literal RK output has a formula"
                );
                ensure!(
                    !cell.attribute("t").is_some_and(|t| t != "n"),
                    "UNKNOWN: finite RK became nonnumeric"
                );
                rk_text(word)?
            }
        };
        if new != text {
            edits.push((range, new));
        }
    }
    if edits.is_empty() {
        return Ok(None);
    }
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    for (range, text) in edits {
        ensure!(cursor <= range.start, "overlapping numeric text edits");
        output.push_str(&xml[cursor..range.start]);
        output.push_str(&text);
        cursor = range.end;
    }
    output.push_str(&xml[cursor..]);
    Ok(Some(output))
}

impl XlsxEditor {
    pub(crate) fn apply_conversion_numeric_text(&mut self, source: &Numbers) -> Result<()> {
        let sheets: Vec<_> = self
            .sheets
            .iter()
            .map(|s| (s.name.clone(), s.part.clone()))
            .collect();
        for (name, path) in sheets {
            let origins = source
                .sheets
                .get(&name)
                .context("numeric output sheet lacks source provenance")?;
            let xml = part_text(&self.parts, &path)?;
            if let Some(text) = rewrite(&xml, origins)? {
                self.set_part_text(&path, &text)?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn actual_source_bits_match_frozen_normal_net48_text() {
        let mut count = 0;
        for row in include_str!("../../fixtures/numeric-text-expected-002/g17.tsv")
            .lines()
            .skip(1)
        {
            let (bits, expected) = row.split_once('\t').unwrap();
            let mut bytes = [0; 8];
            for (i, byte) in bytes.iter_mut().enumerate() {
                *byte = u8::from_str_radix(&bits[i * 2..i * 2 + 2], 16).unwrap();
            }
            let value = f64::from_le_bytes(bytes);
            let actual = g17(value).unwrap();
            assert_eq!(actual, expected, "source bits {bits}");
            assert_eq!(actual.parse::<f64>().unwrap().to_bits(), value.to_bits());
            count += 1;
        }
        assert_eq!(count, 131);
    }

    #[test]
    fn packed_rk_words_match_frozen_normal_net48_text() {
        let mut count = 0;
        let mut rejected = 0;
        for row in include_str!("../../fixtures/numeric-text-expected-002/rk.tsv")
            .lines()
            .skip(1)
        {
            let (word, expected) = row.split_once('\t').unwrap();
            let word = u32::from_str_radix(word, 16).unwrap();
            if matches!(expected, "NaN" | "Infinity" | "-Infinity") {
                assert!(rk_text(word).is_err(), "RK word {word:08x}");
                assert!(rk_text(word | 1).is_err(), "scaled RK word {word:08x}");
                rejected += 1;
            } else {
                assert_eq!(rk_text(word).unwrap(), expected, "RK word {word:08x}");
                count += 1;
            }
        }
        assert_eq!(count, 36);
        assert_eq!(rejected, 4);
    }

    #[test]
    fn numeric_text_edit_keeps_formula_type_style_and_absent_caches_exact() {
        let xml = format!("<worksheet xmlns=\"{MAIN_NS}\"><sheetData><row r=\"1\"><c r=\"A1\" s=\"7\"><f>SUM(A2:A3)</f><v>372.42</v></c><c r=\"B1\" t=\"str\"><f>\"372.42\"</f><v>372.42</v></c><c r=\"C1\" t=\"e\"><v>#NUM!</v></c><c r=\"D1\"><f>A2</f></c></row></sheetData><extLst/></worksheet>");
        let expected = xml.replacen("<v>372.42</v>", "<v>372.42000000000002</v>", 1);
        let origins = SheetNumbers::from([(
            (0, 0),
            Representation::Binary64 {
                bits: 372.42_f64.to_bits(),
                formula_cache: true,
            },
        )]);
        let result = rewrite(&xml, &origins).unwrap().unwrap();
        assert_eq!(result, expected);
        assert!(rewrite(&result, &origins).unwrap().is_none());
    }
}
