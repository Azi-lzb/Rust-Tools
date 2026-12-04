//! Invariant 15-significant-digit metadata spelling, without floating scaling.
//!
//! Public .NET Framework G15 rules: fixed notation for exponents -4..14,
//! uppercase scientific notation otherwise, midpoint rounding away from zero.
//! Exact IEEE rational rounding avoids double rounding and subnormal underflow.
use anyhow::{ensure, Context, Result};
use std::cmp::Ordering;

#[derive(Clone, Debug, Eq, PartialEq)]
struct Natural(Vec<u32>);

impl Ord for Natural {
    fn cmp(&self, rhs: &Self) -> Ordering {
        self.0
            .len()
            .cmp(&rhs.0.len())
            .then_with(|| self.0.iter().rev().cmp(rhs.0.iter().rev()))
    }
}
impl PartialOrd for Natural {
    fn partial_cmp(&self, rhs: &Self) -> Option<Ordering> {
        Some(self.cmp(rhs))
    }
}

impl Natural {
    fn from_u64(value: u64) -> Self {
        let mut digits = vec![value as u32, (value >> 32) as u32];
        while digits.last() == Some(&0) {
            digits.pop();
        }
        Self(digits)
    }
    fn multiply_five(&mut self) {
        let mut carry = 0u64;
        for digit in &mut self.0 {
            let value = u64::from(*digit) * 5 + carry;
            *digit = value as u32;
            carry = value >> 32;
        }
        if carry != 0 {
            self.0.push(carry as u32);
        }
    }
    fn shift(&mut self, bits: usize) {
        if self.0.is_empty() {
            return;
        }
        let mut digits = vec![0; bits / 32];
        let shift = bits % 32;
        let mut carry = 0u64;
        for &digit in &self.0 {
            let value = (u64::from(digit) << shift) | carry;
            digits.push(value as u32);
            carry = value >> 32;
        }
        if carry != 0 {
            digits.push(carry as u32);
        }
        self.0 = digits;
    }
    fn bits(&self) -> usize {
        self.0.last().map_or(0, |digit| {
            (self.0.len() - 1) * 32 + (32 - digit.leading_zeros() as usize)
        })
    }
    fn subtract(&mut self, rhs: &Self) {
        debug_assert!(&*self >= rhs);
        let mut borrow = false;
        for (i, digit) in self.0.iter_mut().enumerate() {
            let (value, first) = digit.overflowing_sub(rhs.0.get(i).copied().unwrap_or(0));
            let (value, second) = value.overflowing_sub(u32::from(borrow));
            *digit = value;
            borrow = first || second;
        }
        debug_assert!(!borrow);
        while self.0.last() == Some(&0) {
            self.0.pop();
        }
    }
    fn divide(mut self, divisor: &Self) -> Result<(u64, Self)> {
        ensure!(!divisor.0.is_empty(), "zero metadata formatting divisor");
        if &self < divisor {
            return Ok((0, self));
        }
        let shift = self.bits() - divisor.bits();
        ensure!(shift < 64, "metadata formatting quotient overflow");
        let mut quotient = 0u64;
        for bit in (0..=shift).rev() {
            let mut shifted = divisor.clone();
            shifted.shift(bit);
            if self >= shifted {
                self.subtract(&shifted);
                quotient |= 1u64 << bit;
            }
        }
        Ok((quotient, self))
    }
}

pub(crate) fn delta(value: f64) -> Result<String> {
    ensure!(
        value.is_finite() && value >= 0.0,
        "invalid iteration threshold"
    );
    if value == 0.0 {
        return Ok("0".to_owned());
    }
    let scientific = format!("{value:e}");
    let (_, exponent) = scientific
        .rsplit_once('e')
        .context("missing metadata decimal exponent")?;
    let mut exponent: i32 = exponent
        .parse()
        .context("invalid metadata decimal exponent")?;
    let scale = 14 - exponent;
    let bits = value.to_bits();
    let stored_exponent = ((bits >> 52) & 0x7ff) as i32;
    let fraction = bits & ((1u64 << 52) - 1);
    let (mantissa, binary_exponent) = if stored_exponent == 0 {
        (fraction, -1074)
    } else {
        (fraction | (1u64 << 52), stored_exponent - 1075)
    };
    let mut numerator = Natural::from_u64(mantissa);
    let mut denominator = Natural::from_u64(1);
    if scale >= 0 {
        for _ in 0..scale {
            numerator.multiply_five();
        }
    } else {
        for _ in 0..-scale {
            denominator.multiply_five();
        }
    }
    let power = binary_exponent + scale;
    if power >= 0 {
        numerator.shift(power as usize);
    } else {
        denominator.shift((-power) as usize);
    }
    let (mut significant, mut remainder) = numerator.divide(&denominator)?;
    remainder.shift(1);
    if remainder >= denominator {
        significant += 1;
    }
    if significant == 1_000_000_000_000_000 {
        significant /= 10;
        exponent += 1;
    }
    ensure!(
        (100_000_000_000_000..1_000_000_000_000_000).contains(&significant),
        "metadata significant-digit range mismatch"
    );
    let digits = significant.to_string();
    let digits = digits.trim_end_matches('0');
    if (-4..15).contains(&exponent) {
        let point = exponent + 1;
        if point <= 0 {
            Ok(format!("0.{}{}", "0".repeat((-point) as usize), digits))
        } else if point as usize >= digits.len() {
            Ok(format!(
                "{}{}",
                digits,
                "0".repeat(point as usize - digits.len())
            ))
        } else {
            Ok(format!(
                "{}.{}",
                &digits[..point as usize],
                &digits[point as usize..]
            ))
        }
    } else {
        let mantissa = if digits.len() == 1 {
            digits.to_owned()
        } else {
            format!("{}.{}", &digits[..1], &digits[1..])
        };
        Ok(format!("{mantissa}E{exponent:+03}"))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn public_net48_controls_cover_midpoints_subnormals_and_exponent_carries() {
        let mut count = 0;
        for line in include_str!("../../fixtures/g15-controls-001/values.tsv")
            .lines()
            .skip(1)
        {
            let (bits, expected) = line.split_once('\t').unwrap();
            let value = f64::from_bits(u64::from_str_radix(bits, 16).unwrap());
            assert_eq!(delta(value).unwrap(), expected, "public G15 control {bits}");
            count += 1;
        }
        assert_eq!(count, 1044);
    }
    #[test]
    fn nonfinite_and_negative_thresholds_fail_instead_of_formatting() {
        for value in [f64::NAN, f64::INFINITY, -1.0] {
            assert!(delta(value).is_err());
        }
    }
}
