//! BIFF8 CFGradient thresholds and colors.
use super::cf12::{number, read_header, take, threshold, Color, Threshold};
use crate::escape_attr;
use anyhow::{bail, ensure, Result};

pub(super) struct ColorScale {
    thresholds: Vec<Threshold>,
    colors: Vec<Color>,
}

impl ColorScale {
    pub(super) fn read(
        mut raw: &[u8],
        origin: (u16, u16),
        zero_priority: Option<usize>,
    ) -> Result<(usize, Self)> {
        let priority = read_header(&mut raw, 3, 2, zero_priority)?;
        let curve = take(&mut raw, 6)?;
        let positions: &[f64] = match curve[3..] {
            [2, 2, 2 | 3] => &[0.0, 1.0],
            [3, 3, 2 | 3] => &[0.0, 0.5, 1.0],
            _ => bail!("unmeasured CFGradient length or flags"),
        };
        ensure!(curve[2] == 0, "invalid CFGradient reserved byte");
        let mut thresholds = Vec::with_capacity(positions.len());
        for (index, &position) in positions.iter().enumerate() {
            let point = threshold(&mut raw, origin)?;
            ensure!(
                (point.kind != "min" || index == 0)
                    && (point.kind != "max" || index + 1 == positions.len()),
                "unmeasured CFGradient threshold position"
            );
            ensure!(
                number(&mut raw)? == position,
                "unmeasured CFGradient domain"
            );
            thresholds.push(point);
        }
        let mut colors = Vec::with_capacity(positions.len());
        for &position in positions {
            ensure!(number(&mut raw)? == position, "unmeasured CFGradient range");
            colors.push(Color::read(&mut raw)?);
        }
        ensure!(raw.is_empty(), "unmeasured trailing CFGradient data");
        Ok((priority, Self { thresholds, colors }))
    }

    pub(super) fn append_xml(&self, xml: &mut String, prefix: &str) -> Result<()> {
        xml.push_str(&format!("<{prefix}colorScale>"));
        for threshold in &self.thresholds {
            xml.push_str(&format!(
                "<{prefix}cfvo type=\"{}\" val=\"{}\"/>",
                threshold.kind,
                escape_attr(threshold.value.as_deref().unwrap_or("0"))
            ));
        }
        for color in &self.colors {
            let attributes = color.attributes()?;
            xml.push_str(&format!("<{prefix}color {attributes}/>"));
        }
        xml.push_str(&format!("</{prefix}colorScale>"));
        Ok(())
    }
}
