use super::{numeric_result, Value};

const SIGNIFICANT_DIGITS: usize = 15;

pub(super) fn literal(text: &str) -> Result<f64, std::num::ParseFloatError> {
    let exponent_start = text.find(['e', 'E']).unwrap_or(text.len());
    let (mantissa, exponent) = text.split_at(exponent_start);
    let mut significant = 0;
    let omit = mantissa.bytes().position(|b| {
        if b.is_ascii_digit() && (b != b'0' || significant != 0) {
            significant += 1;
        }
        significant > SIGNIFICANT_DIGITS
    });
    let result = if let Some(offset) = omit {
        let mut bounded = String::from(&mantissa[..offset]);
        bounded.extend(
            mantissa[offset..]
                .chars()
                .map(|c| if c == '.' { c } else { '0' }),
        );
        bounded.push_str(exponent);
        bounded.parse::<f64>()?
    } else {
        text.parse::<f64>()?
    };
    Ok(if result.is_subnormal() { 0.0 } else { result })
}

fn significant(value: f64) -> (String, i32) {
    let scientific = format!("{:.14e}", value.abs());
    let (mantissa, exponent) = scientific.split_once('e').expect("scientific format");
    (
        mantissa.replace('.', ""),
        exponent.parse().expect("scientific exponent"),
    )
}

pub(super) fn general_text(value: f64) -> String {
    if value == 0.0 {
        return "0".into();
    }
    let (digits, exponent) = significant(value);
    let digits = digits.trim_end_matches('0');
    let point = exponent + 1;
    let length = digits.len() as i32;
    let fixed_length = if point <= 0 {
        2 - point + length
    } else if point < length {
        length + 1
    } else {
        point
    };
    let mut result = String::new();
    if value.is_sign_negative() {
        result.push('-');
    }
    if fixed_length > 20 {
        result.push_str(&digits[..1]);
        if digits.len() > 1 {
            result.push('.');
            result.push_str(&digits[1..]);
        }
        result.push_str(&format!("E{exponent:+}"));
    } else if point <= 0 {
        result.push_str("0.");
        result.extend(std::iter::repeat_n('0', (-point) as usize));
        result.push_str(digits);
    } else if point < length {
        let (before, after) = digits.split_at(point as usize);
        result.push_str(before);
        result.push('.');
        result.push_str(after);
    } else {
        result.push_str(digits);
        result.extend(std::iter::repeat_n('0', (point - length) as usize));
    }
    result
}

#[derive(Clone, Copy)]
pub(super) enum Rounding {
    Nearest,
    Away,
    Toward,
}

impl Rounding {
    pub(super) fn from_function(name: &str) -> Option<Self> {
        match name {
            "ROUND" => Some(Self::Nearest),
            "ROUNDUP" => Some(Self::Away),
            "ROUNDDOWN" => Some(Self::Toward),
            _ => None,
        }
    }
}

pub(super) fn round(value: f64, places: f64, mode: Rounding) -> Value {
    if value == 0.0 || places >= 324.0 {
        return Value::Number(value);
    }
    let places = places.trunc().max(-309.0) as i32;
    let (digits, exponent) = significant(value);
    let discarded = SIGNIFICANT_DIGITS as i32 - 1 - exponent - places;
    if discarded <= 0 {
        return Value::Number(value);
    }
    let coefficient: u64 = digits.parse().expect("scientific coefficient");
    let divisor = 10u64.pow(discarded.min(SIGNIFICANT_DIGITS as i32 + 1) as u32);
    let remaining = coefficient / divisor;
    let remainder = coefficient % divisor;
    let increment = match mode {
        Rounding::Nearest => remainder >= divisor / 2,
        Rounding::Away => remainder != 0,
        Rounding::Toward => false,
    };
    let rounded = remaining + u64::from(increment);
    let result: f64 = format!("{rounded}e{}", -places)
        .parse()
        .expect("rounded decimal value");
    numeric_result(result.copysign(value))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn literal_precision_and_decimal_midpoints_remain_distinct() {
        assert_eq!(literal("0.123456789012345678").unwrap(), 0.123456789012345);
        assert_eq!(general_text(2.0 / 3.0), "0.666666666666667");
        assert_eq!(general_text(1e-18), "0.000000000000000001");
        assert_eq!(general_text(1.2345e-17), "1.2345E-17");
        assert_eq!(round(1.005, 2.0, Rounding::Nearest), Value::Number(1.01));
        assert_eq!(round(-1.475, 2.0, Rounding::Nearest), Value::Number(-1.48));
    }
}
