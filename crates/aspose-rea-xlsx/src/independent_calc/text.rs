use super::{as_number, decimal, Value};
use crate::independent_calc::CalculationError;
use crate::{escape_text, escape_xstring};
use anyhow::{bail, ensure, Context, Result};
use std::cmp::Ordering;

pub(super) fn units(value: Value) -> Result<Vec<u16>, CalculationError> {
    let string = match value {
        Value::Blank => String::new(),
        Value::Text(text) => text,
        Value::Utf16Text(units) => return Ok(units),
        Value::Number(number) => decimal::general_text(number),
        Value::Boolean(value) => (if value { "TRUE" } else { "FALSE" }).to_owned(),
        Value::Error(error) => return Err(error),
    };
    Ok(string.encode_utf16().collect())
}

pub(super) fn value(units: &[u16]) -> Value {
    match String::from_utf16(units) {
        Ok(text) => Value::Text(text),
        Err(_) => Value::Utf16Text(units.to_vec()),
    }
}

pub(super) fn concatenated(left: Value, right: Value) -> Value {
    match (units(left), units(right)) {
        (Ok(mut left), Ok(right)) => {
            left.extend(right);
            value(&left)
        }
        (Err(error), _) | (_, Err(error)) => Value::Error(error),
    }
}

pub(super) fn trim_spaces(units: &[u16]) -> Value {
    let mut result = Vec::with_capacity(units.len());
    for part in units.split(|&unit| unit == u16::from(b' ')).filter(|part| !part.is_empty()) {
        if !result.is_empty() {
            result.push(u16::from(b' '));
        }
        result.extend_from_slice(part);
    }
    value(&result)
}

pub(super) fn substituted(source: &[u16], old: &[u16], new: &[u16], occurrence: Option<usize>) -> Value {
    if old.is_empty() {
        return value(source);
    }
    let mut result = Vec::with_capacity(source.len());
    let mut rest = source;
    let mut seen = 0;
    while let Some(index) = rest.windows(old.len()).position(|part| part == old) {
        seen += 1;
        result.extend_from_slice(&rest[..index]);
        rest = &rest[index + old.len()..];
        if occurrence.is_none_or(|target| target == seen) {
            result.extend_from_slice(new);
            if result.len() > 32_767 {
                return Value::Error(CalculationError::Value);
            }
            if occurrence.is_some() {
                break;
            }
        } else {
            result.extend_from_slice(old);
        }
    }
    result.extend_from_slice(rest);
    if result.len() > 32_767 {
        return Value::Error(CalculationError::Value);
    }
    value(&result)
}

pub(super) fn formatted(value: Value, format: Value) -> Result<Value> {
    let format = match format {
        Value::Text(format) => format,
        Value::Error(error) => return Ok(Value::Error(error)),
        _ => return Ok(Value::Error(CalculationError::Value)),
    };
    if let Value::Boolean(value) = value {
        return Ok(Value::Text(if value { "TRUE" } else { "FALSE" }.into()));
    }
    let number = match as_number(value.clone()) {
        Ok(number) => number,
        Err(_) if matches!(value, Value::Text(_) | Value::Utf16Text(_)) => return Ok(value),
        Err(error) => return Ok(Value::Error(error)),
    };
    let (positive, negative) = format
        .split_once(';')
        .map_or((format.as_str(), None), |(pos, neg)| (pos, Some(neg)));
    if positive.eq_ignore_ascii_case("General") && negative.is_none() {
        return Ok(Value::Text(decimal::general_text(number)));
    }
    let negative_number = number < 0.0;
    let (prefix, selected, suffix) = match (negative_number, negative) {
        (true, Some(code)) => {
            if let Some(inner) = code
                .strip_prefix('(')
                .and_then(|inner| inner.strip_suffix(')'))
            {
                ("(", inner, ")")
            } else if let Some(inner) = code.strip_prefix('-') {
                ("-", inner, "")
            } else {
                ("", code, "")
            }
        }
        (true, None) => ("-", positive, ""),
        (false, _) => ("", positive, ""),
    };
    let (currency, digits) = match selected.chars().next() {
        Some(symbol @ ('£' | '$' | '€' | '¥')) => selected.split_at(symbol.len_utf8()),
        Some(_) => ("", selected),
        None => bail!("unsupported function or arguments TEXT format {format:?}"),
    };
    if let Some((mantissa, exponent)) = digits.split_once("E+") {
        return scientific(number.abs(), prefix, currency, mantissa, exponent, suffix);
    }
    let percent = digits.ends_with('%');
    let digits = digits.strip_suffix('%').unwrap_or(digits);
    let magnitude = if percent { number.abs() * 100.0 } else { number.abs() };
    let (integer, decimal_part) = digits.split_once('.').unwrap_or((digits, ""));
    let grouping = integer == "#,##0";
    ensure!(
        (grouping || !integer.is_empty() && integer.bytes().all(|b| b == b'0'))
            && decimal_part.len() <= 15
            && decimal_part.bytes().all(|b| b == b'0'),
        "unsupported function or arguments TEXT format {format:?}"
    );
    let places = decimal_part.len();
    let rounded = match decimal::round(magnitude, places as f64, decimal::Rounding::Nearest) {
        Value::Number(rounded) => rounded,
        value => return Ok(value),
    };
    let fixed = format!("{rounded:.places$}");
    let (integer_part, rest) = fixed.split_once('.').unwrap_or((&fixed, ""));
    let mut output = String::from(prefix);
    output.push_str(currency);
    let min_width = if grouping { 1 } else { integer.len() };
    output.extend(std::iter::repeat_n(
        '0',
        min_width.saturating_sub(integer_part.len()),
    ));
    for (index, digit) in integer_part.bytes().enumerate() {
        if grouping && index > 0 && (integer_part.len() - index) % 3 == 0 {
            output.push(',');
        }
        output.push(char::from(digit));
    }
    if places > 0 {
        output.push('.');
        output.push_str(rest);
    }
    if percent {
        output.push('%');
    }
    output.push_str(suffix);
    Ok(Value::Text(output))
}

fn scientific(
    number: f64,
    prefix: &str,
    currency: &str,
    mantissa_format: &str,
    exponent_format: &str,
    suffix: &str,
) -> Result<Value> {
    let (integer, fraction) = mantissa_format.split_once('.').unwrap_or((mantissa_format, ""));
    ensure!(
        integer == "0"
            && fraction.len() <= 15
            && fraction.bytes().all(|byte| byte == b'0')
            && (1..=15).contains(&exponent_format.len())
            && exponent_format.bytes().all(|byte| byte == b'0'),
        "unsupported function or arguments TEXT scientific format"
    );
    let notation = format!("{number:E}");
    let (mantissa, exponent) = notation.split_once('E').context("invalid scientific value")?;
    let places = fraction.len();
    let mut mantissa = match decimal::round(mantissa.parse()?, places as f64, decimal::Rounding::Nearest) {
        Value::Number(value) => value,
        error => return Ok(error),
    };
    let mut exponent: i32 = exponent.parse()?;
    if mantissa >= 10.0 {
        mantissa /= 10.0;
        exponent += 1;
    }
    let sign = if exponent < 0 { '-' } else { '+' };
    let exponent = exponent.unsigned_abs();
    let width = exponent_format.len();
    Ok(Value::Text(format!(
        "{prefix}{currency}{mantissa:.places$}E{sign}{exponent:0width$}{suffix}"
    )))
}

pub(super) fn equal(left: Value, right: Value) -> Result<bool> {
    #[cfg(target_os = "linux")]
    if let (Some(a), Some(b)) = (comparison_text(&left), comparison_text(&right)) {
        if a == b {
            return Ok(true);
        }
        if a.chars().all(portable_equality_character) && b.chars().all(portable_equality_character) {
            return Ok(a
                .chars()
                .map(comparison_lowercase)
                .eq(b.chars().map(comparison_lowercase)));
        }
    }
    Ok(compare(left, right)?.is_eq())
}

#[cfg(target_os = "linux")]
fn comparison_text(value: &Value) -> Option<&str> {
    match value {
        Value::Text(text) => Some(text),
        Value::Blank => Some(""),
        _ => None,
    }
}

#[cfg(target_os = "linux")]
fn portable_equality_character(character: char) -> bool {
    // Excel and the Windows invariant collation agree on equality in this alphabet.
    // Keep ordering and unverified characters on the existing collation path.
    matches!(
        character,
        ' '..='~' | '\u{3000}' | '【' | '】' | '\u{4e00}'..='\u{9fff}' | '！'..='～'
    )
}

#[cfg(target_os = "linux")]
fn comparison_lowercase(character: char) -> char {
    if ('Ａ'..='Ｚ').contains(&character) {
        char::from_u32(u32::from(character) + 32).expect("fullwidth lowercase letter")
    } else {
        character.to_ascii_lowercase()
    }
}

pub(super) fn narrow_fullwidth_ascii(character: char) -> char {
    if ('！'..='～').contains(&character) {
        char::from_u32(u32::from(character) - 0xfee0).expect("ASCII equivalent of fullwidth form")
    } else {
        character
    }
}

pub(super) fn wildcard_units_equal(left: u16, right: u16) -> Result<bool> {
    #[cfg(target_os = "linux")]
    if let (Some(a), Some(b)) = (char::from_u32(left.into()), char::from_u32(right.into())) {
        if portable_equality_character(a) && portable_equality_character(b) {
            return Ok(comparison_lowercase(a) == comparison_lowercase(b));
        }
    }
    Ok(compare_units(&[left], &[right])?.is_eq())
}

pub(super) fn compare(left: Value, right: Value) -> Result<Ordering> {
    fn with_peer(value: Value, peer: &Value) -> Value {
        if !matches!(value, Value::Blank) {
            return value;
        }
        match peer {
            Value::Text(_) | Value::Utf16Text(_) => Value::Text(String::new()),
            Value::Boolean(_) => Value::Boolean(false),
            _ => Value::Number(0.0),
        }
    }
    fn rank(value: &Value) -> u8 {
        match value {
            Value::Blank | Value::Number(_) => 0,
            Value::Text(_) | Value::Utf16Text(_) => 1,
            Value::Boolean(_) => 2,
            Value::Error(_) => 3,
        }
    }
    let left = with_peer(left, &right);
    let right = with_peer(right, &left);
    let ordering = rank(&left).cmp(&rank(&right));
    if !ordering.is_eq() {
        return Ok(ordering);
    }
    match (left, right) {
        (Value::Number(left), Value::Number(right)) => Ok(left
            .partial_cmp(&right)
            .expect("finite comparison operands")),
        (Value::Boolean(left), Value::Boolean(right)) => Ok(left.cmp(&right)),
        (Value::Text(left), Value::Text(right)) if left == right => Ok(Ordering::Equal),
        (left, right) => {
            let left =
                units(left).map_err(|e| anyhow::anyhow!("invalid comparison operand: {e}"))?;
            let right =
                units(right).map_err(|e| anyhow::anyhow!("invalid comparison operand: {e}"))?;
            compare_units(&left, &right)
        }
    }
}

#[cfg(windows)]
pub(super) fn compare_units(left: &[u16], right: &[u16]) -> Result<Ordering> {
    use std::{ffi::c_void, ptr};
    #[link(name = "kernel32")]
    extern "system" {
        fn CompareStringEx(
            locale: *const u16,
            flags: u32,
            left: *const u16,
            left_len: i32,
            right: *const u16,
            right_len: i32,
            version: *const c_void,
            reserved: *const c_void,
            parameter: isize,
        ) -> i32;
    }
    const INVARIANT: [u16; 1] = [0];
    const IGNORE_CASE: u32 = 0x0000_0001;
    fn counted(text: &[u16]) -> Result<(*const u16, i32)> {
        if text.is_empty() {
            return Ok((INVARIANT.as_ptr(), -1));
        }
        Ok((text.as_ptr(), i32::try_from(text.len())?))
    }
    let (left, left_len) = counted(left)?;
    let (right, right_len) = counted(right)?;
    // The slices remain live through this call. Empty input uses a null-terminated buffer.
    let outcome = unsafe {
        CompareStringEx(
            INVARIANT.as_ptr(),
            IGNORE_CASE,
            left,
            left_len,
            right,
            right_len,
            ptr::null(),
            ptr::null(),
            0,
        )
    };
    match outcome {
        1 => Ok(Ordering::Less),
        2 => Ok(Ordering::Equal),
        3 => Ok(Ordering::Greater),
        _ => Err(std::io::Error::last_os_error().into()),
    }
}

#[cfg(not(windows))]
pub(super) fn compare_units(_left: &[u16], _right: &[u16]) -> Result<Ordering> {
    Err(super::TextCollationUnavailable.into())
}

pub(super) fn utf16_cache_markup(prefix: &str, units: &[u16]) -> String {
    fn flush(run: &mut String, escaped: &mut String) {
        for (index, piece) in run.split('\r').enumerate() {
            if index != 0 {
                escaped.push_str("_x000d_");
            }
            escaped.push_str(&escape_xstring(piece));
        }
        run.clear();
    }
    let preserve = |unit: &u16| matches!(*unit, 9 | 10 | 13 | 32);
    let space = if units.first().is_some_and(preserve) || units.last().is_some_and(preserve) {
        r#" xml:space="preserve""#
    } else {
        ""
    };
    let mut escaped = String::new();
    let mut decoded = String::new();
    let mut characters = char::decode_utf16(units.iter().copied()).peekable();
    while let Some(item) = characters.next() {
        match item {
            Ok(c) => decoded.push(c),
            Err(error) => {
                let surrogate = error.unpaired_surrogate();
                // The reference cache writer substitutes an unpaired high surrogate
                // before more text. A trailing high or isolated low unit is escaped.
                if (0xd800..=0xdbff).contains(&surrogate) && characters.peek().is_some() {
                    decoded.push(char::REPLACEMENT_CHARACTER);
                    continue;
                }
                flush(&mut decoded, &mut escaped);
                escaped.push_str(&format!("_x{surrogate:04X}_"));
            }
        }
    }
    flush(&mut decoded, &mut escaped);
    format!("<{prefix}v{space}>{}</{prefix}v>", escape_text(&escaped))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keeps_split_surrogates_and_joins_them_without_replacement() {
        let prefix = value(&[b'a'.into(), 0xd83d]);
        let suffix = value(&[0xde00, b'b'.into()]);
        assert_eq!(prefix, Value::Utf16Text(vec![97, 0xd83d]));
        assert_eq!(concatenated(prefix, suffix), Value::Text("a😀b".into()));

        let units: Vec<_> = [b' '.into(), 0xde00]
            .into_iter()
            .chain(" & _x0041_ ".encode_utf16())
            .collect();
        assert_eq!(
            utf16_cache_markup("m:", &units),
            r#"<m:v xml:space="preserve"> _xDE00_ &amp; _x005F_x0041_ </m:v>"#
        );
        assert_eq!(utf16_cache_markup("", &[97, 0xd83d]), "<v>a_xD83D_</v>");
        assert_eq!(utf16_cache_markup("", &[97, 0xd83d, 120]), "<v>a�x</v>");
    }
}
