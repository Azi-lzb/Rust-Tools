//! XFExtGradient layout from MS-XLS and frozen normal-API conversion policies.
use crate::biff_records::WorkbookStyles;
use anyhow::{bail, ensure, Result};

fn number(raw: &[u8], offset: usize) -> Result<f64> {
    let value = f64::from_le_bytes(raw[offset..offset + 8].try_into()?);
    ensure!(value.is_finite(), "nonfinite XFExt gradient number");
    Ok(value)
}

#[derive(Clone, Copy)]
struct Paint {
    kind: u16,
    value: u32,
    tint: f64,
}

impl Paint {
    fn attributes(self) -> Result<String> {
        let rgb = self.value.to_le_bytes();
        let mut attrs = match self.kind {
            // DYNAMIC: normal net48 omits the color child for automatic stops.
            // Its resulting reference-self-reopen failure remains separately open.
            0 | 4 => return Ok(String::new()),
            1 => match self.value {
                0 => "indexed=\"63\"".to_owned(),
                1..=7 => format!("indexed=\"{}\"", self.value + 8),
                8..=65 | 72 | 81 => format!("indexed=\"{}\"", self.value),
                _ => bail!("unmapped gradient color index {}", self.value),
            },
            2 => format!("rgb=\"FF{:02X}{:02X}{:02X}\"", rgb[0], rgb[1], rgb[2]),
            3 => {
                ensure!(self.value < 12, "invalid gradient theme color");
                format!("theme=\"{}\"", self.value)
            }
            _ => bail!("invalid gradient color type {}", self.kind),
        };
        let tint = f64::from(((self.tint * 100000.0 + 0.5).trunc() / 100000.0) as f32);
        if tint != 0.0 {
            let text = crate::xls_number_text::g15(tint)?;
            attrs.push_str(&format!(" tint=\"{text}\""));
        }
        Ok(attrs)
    }

    fn resolved_rgb(self, styles: &WorkbookStyles) -> Result<[u8; 3]> {
        let rgb = match self.kind {
            0 | 4 => return Ok([0; 3]),
            1 => {
                ensure!(
                    (8..=63).contains(&self.value),
                    "UNKNOWN: unqualified gradient indexed RGB {}",
                    self.value
                );
                let index = self.value as u16;
                styles
                    .palette
                    .get(&index)
                    .copied()
                    .or_else(|| crate::biff_records::builtin_palette(index))
                    .ok_or_else(|| {
                        anyhow::anyhow!("UNKNOWN: missing gradient palette RGB {index}")
                    })?
            }
            2 => {
                let raw = self.value.to_le_bytes();
                [raw[0], raw[1], raw[2]]
            }
            3 => crate::xls_xfext_conversion::theme_color_rgb(styles, self.value as usize)?
                .ok_or_else(|| {
                    anyhow::anyhow!("UNKNOWN: unresolved gradient theme RGB {}", self.value)
                })?,
            _ => bail!("invalid gradient color type {}", self.kind),
        };
        Ok(tinted_rgb(rgb, self.tint))
    }
}

// Independent HSL lightness math (public color-space definitions), qualified
// by frozen normal public RGB observations; no formula/cache evaluation.
fn tinted_rgb(rgb: [u8; 3], tint: f64) -> [u8; 3] {
    let tint = (tint * 100000.0 + 0.5).trunc() / 100000.0;
    if tint == 0.0 {
        return rgb;
    }
    let [r, g, b] = rgb.map(|v| f64::from(v) / 255.0);
    let maximum = r.max(g).max(b);
    let minimum = r.min(g).min(b);
    let lightness = (maximum + minimum) / 2.0;
    let changed = if tint < 0.0 {
        lightness * (1.0 + tint)
    } else {
        lightness * (1.0 - tint) + tint
    };
    let channel = |v: f64| (v * 255.0).round().clamp(0.0, 255.0) as u8;
    let delta = maximum - minimum;
    if delta == 0.0 {
        return [channel(changed); 3];
    }
    let saturation = if lightness <= 0.5 {
        delta / (maximum + minimum)
    } else {
        delta / (2.0 - maximum - minimum)
    };
    let hue = if maximum == r {
        ((g - b) / delta).rem_euclid(6.0)
    } else if maximum == g {
        (b - r) / delta + 2.0
    } else {
        (r - g) / delta + 4.0
    };
    // Public HLS two-bound interpolation (also used by Python colorsys).
    // Keep its operation boundaries: the chroma rearrangement changes the
    // measured brown quarter-tint channel at a floating-point half boundary.
    let upper = if changed < 0.5 {
        changed * (1.0 + saturation)
    } else {
        changed + saturation - changed * saturation
    };
    let lower = 2.0 * changed - upper;
    let sample = |position: f64| {
        let position = position.rem_euclid(1.0);
        if position < 1.0 / 6.0 {
            lower + (upper - lower) * 6.0 * position
        } else if position < 0.5 {
            upper
        } else if position < 2.0 / 3.0 {
            lower + (upper - lower) * (2.0 / 3.0 - position) * 6.0
        } else {
            lower
        }
    };
    [hue / 6.0 + 1.0 / 3.0, hue / 6.0, hue / 6.0 - 1.0 / 3.0]
        .map(|position| channel(sample(position)))
}

struct Stop {
    position: i64,
    color: Paint,
}

fn stop(raw: &[u8]) -> Result<Stop> {
    let position = number(raw, 6)?;
    let tint = number(raw, 14)?;
    ensure!(
        (0.0..=1.0).contains(&position),
        "invalid gradient stop position"
    );
    ensure!((-1.0..=1.0).contains(&tint), "invalid gradient stop tint");
    let color = Paint {
        kind: u16::from_le_bytes(raw[..2].try_into()?),
        value: u32::from_le_bytes(raw[2..6].try_into()?),
        tint,
    };
    // Keep validation of every declared stop, including colors not emitted.
    color.attributes()?;
    Ok(Stop {
        // DYNAMIC: source fraction -> public percent -> integer precision.
        // Keep operation boundaries distinguished by adjacent-double controls.
        position: (position * 100.0 * 1000.0 + 0.5).trunc() as i64,
        color,
    })
}

fn extended_color(raw: &[u8]) -> Result<Paint> {
    ensure!(raw.len() == 16, "invalid FullColorExt length");
    let kind = u16::from_le_bytes(raw[..2].try_into()?);
    let tint = i16::from_le_bytes(raw[2..4].try_into()?);
    ensure!(
        matches!(kind, 0 | 4) || tint != i16::MIN,
        "UNKNOWN: unqualified gradient FullColorExt tint -32768"
    );
    let color = Paint {
        kind,
        value: u32::from_le_bytes(raw[4..8].try_into()?),
        tint: f64::from(tint) / 32767.0,
    };
    color.attributes()?;
    Ok(color)
}

pub(crate) fn fill(styles: &WorkbookStyles, index: usize, p: &str) -> Result<Option<String>> {
    let Some(properties) = styles.xf_extensions.get(&(index as u16)) else {
        return Ok(None);
    };
    let mut gradients = properties
        .iter()
        .enumerate()
        .filter(|(_, property)| property.kind == 6);
    let Some((gradient_index, gradient)) = gradients.next() else {
        return Ok(None);
    };
    ensure!(gradients.next().is_none(), "duplicate XFExt gradient");
    let raw = &gradient.data;
    ensure!(raw.len() >= 48, "truncated XFExtGradient");
    let kind = u32::from_le_bytes(raw[..4].try_into()?);
    ensure!(kind <= 1, "invalid XFExt gradient type");
    let degree = number(raw, 4)?;
    let mut rectangle = [0.0; 4];
    for (side, value) in rectangle.iter_mut().enumerate() {
        *value = number(raw, 12 + side * 8)?;
        ensure!(
            (0.0..=1.0).contains(value),
            "invalid gradient rectangle coordinate"
        );
    }
    let count = u32::from_le_bytes(raw[44..48].try_into()?) as usize;
    ensure!(
        count <= 256 && raw.len() == 48 + count * 22,
        "invalid XFExtGradient stop count/length"
    );
    ensure!(count >= 2, "UNKNOWN_REFERENCE_INPUT: fewer than two gradient stops;fixed net48 linear controls reject these inputs");
    let stops: Vec<_> = raw[48..]
        .chunks_exact(22)
        .map(stop)
        .collect::<Result<_>>()?;
    let mut symmetric = false;
    let mut reverse = false;
    if kind == 0 && count == 3 {
        let positions = [stops[0].position, stops[1].position, stops[2].position];
        let pair = match positions {
            [0, 50000, 100000] => Some((0, 2)),
            [50000, 0, 100000] => Some((1, 2)),
            _ => None,
        };
        if let Some((first, last)) = pair {
            if stops[first].color.resolved_rgb(styles)? == stops[last].color.resolved_rgb(styles)? {
                reverse = first == 1;
                symmetric = first == 0;
            }
        }
    }
    let mut colors: Vec<_> = stops.iter().map(|stop| stop.color).collect();
    // DYNAMIC: later foreground/background properties replace the already
    // reduced style colors; they do not re-run three-stop recognition.
    for property in &properties[gradient_index + 1..] {
        if matches!(property.kind, 4 | 5) {
            colors[usize::from(property.kind - 4)] = extended_color(&property.data)?;
        }
    }
    if reverse {
        // OBSERVED: this source ordering writes an empty gradient in all
        // measured angle buckets. Reference loss/reopen policy stays open.
        return Ok(Some(format!("<{p}fill><{p}gradientFill/></{p}fill>")));
    }
    let mut attrs = String::new();
    if kind == 0 {
        // INFERENCE, qualified by frozen ULP/microgrid boundary observations:
        // discrete reference angle buckets, independent of the public unit.
        let ticks = (degree * 6000.0) as i64;
        let angle = match ticks {
            0 => 0,
            2_700_000 => 45,
            18_900_000 => 135,
            _ => 90,
        };
        if angle != 0 {
            attrs.push_str(&format!(" degree=\"{angle}\""));
        }
    } else {
        let ticks = rectangle.map(|value| (value * 100000.0) as i64);
        attrs.push_str(" type=\"path\"");
        if ticks[0] == 50000 && ticks[2] == 50000 && ticks[3] == 50000 {
            attrs.push_str(" left=\"0.5\" right=\"0.5\" top=\"0.5\" bottom=\"0.5\"");
        } else if ticks[0] == 0 || ticks[0] == 100000 {
            if ticks[0] == 100000 {
                attrs.push_str(" left=\"1\" right=\"1\"");
            }
            if ticks[2] != 0 {
                attrs.push_str(" top=\"1\" bottom=\"1\"");
            }
        }
    }
    let mut xml = format!("<{p}fill><{p}gradientFill{attrs}>");
    let positions = if symmetric {
        vec![("0", colors[0]), ("0.5", colors[1]), ("1", colors[0])]
    } else {
        vec![("0", colors[0]), ("1", colors[1])]
    };
    for (position, color) in positions {
        let color = color.attributes()?;
        if color.is_empty() {
            xml.push_str(&format!("<{p}stop position=\"{position}\"/>"));
        } else {
            xml.push_str(&format!(
                "<{p}stop position=\"{position}\"><{p}color {color}/></{p}stop>"
            ));
        }
    }
    xml.push_str(&format!("</{p}gradientFill></{p}fill>"));
    Ok(Some(xml))
}

#[cfg(test)]
mod tests {
    #[test]
    fn measured_nonprimary_gradient_rgb_matches_normal_public_getters() {
        let doc = roxmltree::Document::parse(include_str!(
            "../../validation/gradient-implementation-001/normal-gradient-rgb.xml"
        ))
        .unwrap();
        let rgb = |value: &str| -> [u8; 3] {
            value
                .split(',')
                .map(|v| v.parse::<u8>().unwrap())
                .collect::<Vec<_>>()
                .try_into()
                .unwrap()
        };
        let mut count = 0;
        for case in doc
            .root_element()
            .children()
            .filter(|n| n.has_tag_name("case"))
        {
            assert_eq!(
                super::tinted_rgb(
                    rgb(case.attribute("inputRGB").unwrap()),
                    case.attribute("tint").unwrap().parse().unwrap(),
                ),
                rgb(case.attribute("observedRGB").unwrap()),
                "{}",
                case.attribute("id").unwrap()
            );
            count += 1;
        }
        assert_eq!(count, 24);
    }
}
