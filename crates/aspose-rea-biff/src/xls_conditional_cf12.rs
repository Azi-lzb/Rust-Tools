//! Shared BIFF8 CF12 header, threshold and color readers for direct rules.
use crate::{
    xls_number_text::{g15, validation_literal},
    xls_validation_formula::render_conditional,
};
use anyhow::{bail, ensure, Context, Result};

pub(super) struct Threshold {
    pub(super) kind: &'static str,
    pub(super) value: Option<String>,
}

enum ColorValue {
    Indexed(u32),
    Rgb([u8; 3]),
    Theme(u32),
}

pub(super) struct Color {
    value: ColorValue,
    tint: f64,
}

pub(super) fn take<'a>(bytes: &mut &'a [u8], size: usize) -> Result<&'a [u8]> {
    let (value, left) = bytes
        .split_at_checked(size)
        .context("truncated CF12 payload")?;
    *bytes = left;
    Ok(value)
}

pub(super) fn read_header(
    bytes: &mut &[u8],
    kind: u8,
    template: u8,
    zero_priority: Option<usize>,
) -> Result<usize> {
    let header = take(bytes, 48)?;
    ensure!(
        header[..2] == [0x7a, 8]
            && header[2..12] == [0; 10]
            && header[12] == kind
            && header[13..27] == [0; 14]
            && header[29..32] == [template, 0, 16]
            && header[32..48] == [0; 16],
        "unmeasured CF12 header, style, active formula or template"
    );
    match u16::from_le_bytes(header[27..29].try_into()?) {
        0 => zero_priority.context("CF12 zero priority outside measured direct rule ordering"),
        value => Ok(usize::from(value)),
    }
}

pub(super) fn number(bytes: &mut &[u8]) -> Result<f64> {
    let value = f64::from_le_bytes(take(bytes, 8)?.try_into()?);
    ensure!(value.is_finite(), "nonfinite CF12 value");
    Ok(value)
}

pub(super) fn threshold(bytes: &mut &[u8], origin: (u16, u16)) -> Result<Threshold> {
    let [kind, low, high] = take(bytes, 3)?.try_into()?;
    let size = u16::from_le_bytes([low, high]);
    let tokens = take(bytes, usize::from(size))?;
    let kind = match kind {
        1 => "num",
        2 => "min",
        3 => "max",
        4 => "percent",
        5 => "percentile",
        7 => "formula",
        _ => bail!("unmeasured CF12 threshold type {kind:#04x}"),
    };
    let value = match (kind, tokens.is_empty()) {
        ("num", true) => Some(validation_literal(number(bytes)?)?),
        ("min" | "max", true) => None,
        ("percent" | "percentile", true) => {
            let amount = number(bytes)?;
            ensure!(
                (0.0..=100.0).contains(&amount),
                "CF12 percentage outside measured bounds"
            );
            Some(validation_literal(amount)?)
        }
        ("num" | "percent" | "percentile" | "formula", false) => {
            Some(render_conditional(tokens, origin)?)
        }
        _ => bail!("unmeasured CF12 {kind} threshold formula"),
    };
    Ok(Threshold { kind, value })
}

impl Color {
    pub(super) fn read(bytes: &mut &[u8]) -> Result<Self> {
        let kind = u32::from_le_bytes(take(bytes, 4)?.try_into()?);
        let color = <[u8; 4]>::try_from(take(bytes, 4)?)?;
        let value = u32::from_le_bytes(color);
        let value = match kind {
            1 if value <= 65 => ColorValue::Indexed(value),
            2 => ColorValue::Rgb(color[..3].try_into()?),
            3 if value <= 11 => ColorValue::Theme(value),
            _ => bail!("unmeasured CF12 color kind or value {kind:#06x}"),
        };
        let tint = number(bytes)?;
        ensure!(
            (-1.0..=1.0).contains(&tint),
            "CF12 tint outside valid bounds"
        );
        // The reference rounds tint to five decimal places before narrowing it.
        let tint = f64::from(((tint * 100000.0 + 0.5).trunc() / 100000.0) as f32);
        Ok(Self { value, tint })
    }

    pub(super) fn attributes(&self) -> Result<String> {
        let mut attributes = match self.value {
            ColorValue::Indexed(index) => format!("indexed=\"{index}\""),
            ColorValue::Rgb([r, g, b]) => format!("rgb=\"FF{r:02X}{g:02X}{b:02X}\""),
            ColorValue::Theme(index) => format!("theme=\"{index}\""),
        };
        if self.tint != 0.0 {
            attributes.push_str(&format!(" tint=\"{}\"", g15(self.tint)?));
        }
        Ok(attributes)
    }
}
