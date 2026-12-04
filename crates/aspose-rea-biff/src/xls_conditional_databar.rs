//! Measured BIFF8 data bars and their same-sheet XLSX x14 extensions.
use super::cf12::{read_header, take, threshold, Color, Threshold};
use crate::escape_attr;
use anyhow::{ensure, Result};
use std::collections::hash_map::RandomState;
use std::hash::BuildHasher;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";
const RULE_EXTENSION: &str = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
pub(super) const SHEET_EXTENSION: &str = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

pub(super) struct DataBar {
    thresholds: [Threshold; 2],
    color: Color,
    min_length: u8,
    max_length: u8,
    hidden_values: bool,
}

impl DataBar {
    pub(super) fn read(
        mut raw: &[u8],
        origin: (u16, u16),
        zero: Option<usize>,
    ) -> Result<(usize, Self)> {
        let priority = read_header(&mut raw, 4, 3, zero)?;
        let flags = take(&mut raw, 6)?;
        let (min_length, max_length) = (flags[4], flags[5]);
        ensure!(
            flags[2] == 0 && flags[3] & !3 == 0 && min_length < max_length && max_length <= 100,
            "unmeasured CFDatabar flags or lengths"
        );
        // The measured net48 XLS reader keeps visibility and leaves direction at its default.
        let hidden_values = flags[3] & 2 != 0;
        let color = Color::read(&mut raw)?;
        let low = threshold(&mut raw, origin)?;
        let high = threshold(&mut raw, origin)?;
        ensure!(
            low.kind != "max" && high.kind != "min" && raw.is_empty(),
            "unmeasured CFDatabar thresholds"
        );
        Ok((
            priority,
            Self {
                thresholds: [low, high],
                color,
                min_length,
                max_length,
                hidden_values,
            },
        ))
    }

    pub(super) fn append_base(&self, xml: &mut String, p: &str, id: &str) -> Result<()> {
        xml.push_str(&format!("<{p}dataBar"));
        if self.min_length != 10 {
            xml.push_str(&format!(" minLength=\"{}\"", self.min_length));
        }
        if self.max_length != 90 {
            xml.push_str(&format!(" maxLength=\"{}\"", self.max_length));
        }
        if self.hidden_values {
            xml.push_str(" showValue=\"0\"");
        }
        xml.push('>');
        for point in &self.thresholds {
            xml.push_str(&format!("<{p}cfvo type=\"{}\"", point.kind));
            if let Some(value) = &point.value {
                xml.push_str(&format!(" val=\"{}\"", escape_attr(value)));
            }
            xml.push_str("/>");
        }
        let attrs = self.color.attributes()?;
        xml.push_str(&format!(
            "<{p}color {attrs}/></{p}dataBar><{p}extLst><{p}ext uri=\"{RULE_EXTENSION}\"><x14:id xmlns:x14=\"{X14}\">{id}</x14:id></{p}ext></{p}extLst>"
        ));
        Ok(())
    }

    pub(super) fn append_extension(&self, xml: &mut String, id: &str) {
        xml.push_str(&format!(
            "<x14:cfRule type=\"dataBar\" id=\"{id}\"><x14:dataBar minLength=\"{}\" maxLength=\"{}\" negativeBarColorSameAsPositive=\"1\" axisPosition=\"none\"",
            self.min_length, self.max_length
        ));
        if self.hidden_values {
            xml.push_str(" showValue=\"0\"");
        }
        xml.push('>');
        for point in &self.thresholds {
            xml.push_str(&format!("<x14:cfvo type=\"{}\"", point.kind));
            if let Some(value) = &point.value {
                xml.push_str(&format!(
                    "><xm:f>{}</xm:f></x14:cfvo>",
                    crate::escape_text(value)
                ));
            } else {
                xml.push_str("/>");
            }
        }
        xml.push_str("<x14:axisColor rgb=\"FF000000\"/></x14:dataBar><x14:dxf/></x14:cfRule>");
    }
}

pub(super) fn link_id(salt: &RandomState, ordinal: usize) -> String {
    let high = salt.hash_one(ordinal);
    // The ordinal keeps the low 62 bits unique within this workbook.
    let low = salt.hash_one("CF12 data bar") ^ ordinal as u64;
    format!(
        "{{{:08X}-{:04X}-{:04X}-{:04X}-{:012X}}}",
        high >> 32,
        (high >> 16) & 0xffff,
        (high & 0x0fff) | 0x4000,
        ((low >> 48) & 0x3fff) | 0x8000,
        low & 0xffff_ffff_ffff
    )
}

pub(super) fn wrap_sheet_extensions(prefix: &str, groups: &str) -> String {
    format!(
        "<{prefix}ext uri=\"{SHEET_EXTENSION}\"><x14:conditionalFormattings xmlns:x14=\"{X14}\" xmlns:xm=\"{XM}\">{groups}</x14:conditionalFormattings></{prefix}ext>"
    )
}
