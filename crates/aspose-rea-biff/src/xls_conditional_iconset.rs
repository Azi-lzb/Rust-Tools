//! BIFF8 CFMultistate icon sets and ordered threshold comparisons.
use super::cf12::{read_header, take, threshold, Threshold};
use crate::escape_attr;
use anyhow::{ensure, Context, Result};

// Indexed by BIFF8 iIconSet, which differs from the public Aspose setter's enum.
const FAMILIES: [(&str, u8); 17] = [
    ("3Arrows", 3),
    ("3ArrowsGray", 3),
    ("3Flags", 3),
    ("3TrafficLights1", 3),
    ("3TrafficLights2", 3),
    ("3Signs", 3),
    ("3Symbols", 3),
    ("3Symbols2", 3),
    ("4Arrows", 4),
    ("4ArrowsGray", 4),
    ("4RedToBlack", 4),
    ("4Rating", 4),
    ("4TrafficLights", 4),
    ("5Arrows", 5),
    ("5ArrowsGray", 5),
    ("5Rating", 5),
    ("5Quarters", 5),
];

struct State {
    threshold: Threshold,
    includes_equal: bool,
}

pub(super) struct IconSet {
    family: &'static str,
    icon_only: bool,
    reverse: bool,
    states: Vec<State>,
}

impl IconSet {
    pub(super) fn read(
        mut raw: &[u8],
        origin: (u16, u16),
        zero_priority: Option<usize>,
    ) -> Result<(usize, Self)> {
        let priority = read_header(&mut raw, 6, 4, zero_priority)?;
        let [_, _, reserved, count, family, flags] = take(&mut raw, 6)?.try_into()?;
        let &(name, expected) = FAMILIES
            .get(usize::from(family))
            .context("unmeasured BIFF icon family")?;
        ensure!(
            reserved == 0 && flags & !5 == 0,
            "unmeasured CFMultistate flags"
        );
        // The legacy writer can map Boxes5 to family 0 while keeping all five states.
        ensure!(
            count == expected || (family == 0 && count == 5),
            "unmeasured CFMultistate state count"
        );
        let mut states = Vec::with_capacity(usize::from(count));
        for _ in 0..count {
            let threshold = threshold(&mut raw, origin)?;
            let comparison = take(&mut raw, 5)?[0];
            ensure!(comparison <= 1, "unmeasured CFMStateItem equality flag");
            states.push(State {
                threshold,
                includes_equal: comparison == 1,
            });
        }
        ensure!(raw.is_empty(), "unmeasured trailing CFMultistate bytes");
        Ok((
            priority,
            Self {
                family: name,
                icon_only: flags & 1 != 0,
                reverse: flags & 4 != 0,
                states,
            },
        ))
    }

    pub(super) fn append_xml(&self, xml: &mut String, prefix: &str) {
        xml.push_str(&format!("<{prefix}iconSet iconSet=\"{}\"", self.family));
        if self.icon_only {
            xml.push_str(" showValue=\"0\"");
        }
        if self.reverse {
            xml.push_str(" reverse=\"1\"");
        }
        xml.push('>');
        for state in &self.states {
            let point = &state.threshold;
            let compare = if state.includes_equal {
                ""
            } else {
                " gte=\"0\""
            };
            let value = escape_attr(point.value.as_deref().unwrap_or("0"));
            xml.push_str(&format!(
                "<{prefix}cfvo{compare} type=\"{}\" val=\"{value}\"/>",
                point.kind
            ));
        }
        xml.push_str(&format!("</{prefix}iconSet>"));
    }
}
