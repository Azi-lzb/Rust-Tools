//! Literal-zero root ROW policy001/report64; height does not imply hidden.
//! Positive-height rounding and every unrelated worksheet field stay separate.
use anyhow::{ensure, Context, Result};
use std::collections::{BTreeMap, BTreeSet};

use crate::xls_drawing_grid::{
    hidden_default_recovery_height_qualified, positive_chart_default_height_qualified,
};
use crate::{element_inner, replace_markup, MAIN_NS};

#[derive(Default)]
pub(super) struct ZeroHeightRows {
    rows: BTreeMap<u16, (bool, bool)>,
    seen: BTreeSet<u16>,
    duplicate: bool,
    undefined: bool,
    guts: bool,
    unqualified_outline: bool,
    default_count: usize,
    default: Option<(u16, u16)>,
    calibri_default_qualified: bool,
}

impl ZeroHeightRows {
    /// The caller supplies only worksheet-root records,never embedded charts.
    pub(super) fn observe(&mut self, id: u16, data: &[u8]) -> Result<()> {
        match id {
            0x0208 => {
                ensure!(data.len() == 16, "invalid zero-height ROW payload");
                let index = u16::from_le_bytes([data[0], data[1]]);
                let height = u16::from_le_bytes([data[6], data[7]]);
                self.duplicate |= !self.seen.insert(index);
                self.undefined |= height & 0x8000 != 0;
                if height == 0 {
                    self.rows
                        .insert(index, (data[12] & 32 != 0, data[12] & 64 != 0));
                    // Actual normal controls include default,level1,and
                    // collapsed level2. Broader zero/group combinations are
                    // not inferred from positive-height grouping acceptance.
                    self.unqualified_outline |= !matches!(data[12] & 31, 0 | 1 | 18);
                }
            }
            0x0225 => {
                ensure!(data.len() == 4, "invalid zero-height DEFAULTROWHEIGHT");
                self.default_count += 1;
                self.default = Some((
                    u16::from_le_bytes([data[0], data[1]]),
                    u16::from_le_bytes([data[2], data[3]]),
                ));
            }
            0x0080 => self.guts = true,
            _ => {}
        }
        Ok(())
    }

    pub(super) fn needs_calibri_default_profile(&self) -> bool {
        !self.rows.is_empty()
            && self.default_count == 1
            && (matches!(self.default, Some((0 | 2 | 3, 0)))
                || matches!(self.default, Some((0, height)) if positive_chart_default_height_qualified(height))
                || matches!(self.default, Some((flags, height)) if hidden_default_recovery_height_qualified(flags, height)))
    }

    pub(super) fn calibri_column_width_qualified(&self, width: u16) -> bool {
        self.default
            .is_some_and(|(_, height)| height == 0 || width == 2412)
    }

    pub(super) fn finish(&mut self, calibri_default_qualified: bool) -> Result<()> {
        self.calibri_default_qualified = calibri_default_qualified;
        self.validate()?;
        self.seen.clear();
        Ok(())
    }

    fn validate(&self) -> Result<()> {
        if self.rows.is_empty() {
            return Ok(());
        }
        ensure!(
            self.default_count == 1
                && (self.default == Some((1, 0))
                    || self.calibri_default_qualified && self.needs_calibri_default_profile()),
            "UNKNOWN: literal-zero ROW requires qualified zero DEFAULTROWHEIGHT flags and grid profile"
        );
        ensure!(
            !self.duplicate && !self.undefined && !self.guts && !self.unqualified_outline,
            "UNKNOWN: literal-zero ROW has unqualified duplicate/undefined/Guts/outline context"
        );
        Ok(())
    }

    pub(super) fn patch(&self, xml: &str) -> Result<String> {
        self.validate()?;
        if self.rows.is_empty() {
            return Ok(xml.to_owned());
        }
        let document = roxmltree::Document::parse(xml).context("parse zero-height worksheet")?;
        let root = document.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "worksheet")),
            "invalid zero-height worksheet"
        );
        let data = root
            .children()
            .filter(|n| n.has_tag_name((MAIN_NS, "sheetData")))
            .collect::<Vec<_>>();
        ensure!(
            data.len() == 1,
            "UNKNOWN: zero-height target requires unique sheetData"
        );
        let mut found = BTreeSet::new();
        let mut edits = Vec::new();
        for row in data[0]
            .children()
            .filter(|n| n.has_tag_name((MAIN_NS, "row")))
        {
            let index = row
                .attributes()
                .find(|a| a.namespace().is_none() && a.name() == "r")
                .context("row index absent")?
                .value()
                .parse::<u32>()
                .context("invalid zero-height row index")?;
            let source = index
                .checked_sub(1)
                .and_then(|n| u16::try_from(n).ok())
                .context("zero-height row outside BIFF8 bounds")?;
            let Some(&(hidden, manual)) = self.rows.get(&source) else {
                continue;
            };
            ensure!(
                found.insert(source),
                "UNKNOWN: duplicate generated zero-height row"
            );
            let mut attributes = BTreeMap::from([("ht".to_owned(), "0".to_owned())]);
            let mut removes = BTreeSet::new();
            for (set, key) in [(hidden, "hidden"), (manual, "customHeight")] {
                if set {
                    attributes.insert(key.to_owned(), "1".to_owned());
                } else {
                    removes.insert(key.to_owned());
                }
            }
            let inner = element_inner(xml, row)?;
            edits.push((
                row.range(),
                replace_markup(&xml[row.range()], &inner, &attributes, &removes)?,
            ));
        }
        ensure!(
            found.len() == self.rows.len(),
            "UNKNOWN: source zero-height row not materialized by existing writer"
        );
        let mut updated = String::with_capacity(xml.len());
        let mut cursor = 0;
        for (range, changed) in edits {
            updated.push_str(&xml[cursor..range.start]);
            updated.push_str(&changed);
            cursor = range.end;
        }
        updated.push_str(&xml[cursor..]);
        Ok(updated)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn row(index: u16, height: u16, flags: u8) -> [u8; 16] {
        let mut data = [0; 16];
        data[..2].copy_from_slice(&index.to_le_bytes());
        data[6..8].copy_from_slice(&height.to_le_bytes());
        data[12] = flags;
        data
    }

    fn qualified(flags: u8) -> ZeroHeightRows {
        let mut rows = ZeroHeightRows::default();
        rows.observe(0x225, &[1, 0, 0, 0]).unwrap();
        rows.observe(0x208, &row(0, 0, flags)).unwrap();
        rows.finish(false).unwrap();
        rows
    }

    #[test]
    fn zero_height_preserves_opaque_children_attributes_and_source_flags() {
        let xml = format!(
            r#"<m:worksheet xmlns:m="{MAIN_NS}" xmlns:q="urn:opaque"><m:sheetData><m:row q:r="99" r="1" q:ht="17" q:hidden="x" ht="12" hidden="1" customHeight="1" s="7" outlineLevel="2" collapsed="1"><m:c r="A1"><m:f>1+2</m:f><m:v>0</m:v></m:c><q:child/></m:row><m:row r="2" ht="15"><m:c r="A2" t="b"><m:v>0</m:v></m:c></m:row></m:sheetData></m:worksheet>"#
        );
        for hidden in [false, true] {
            for manual in [false, true] {
                let flags = (u8::from(hidden) * 32) | (u8::from(manual) * 64);
                let rows = qualified(flags);
                let changed = rows.patch(&xml).unwrap();
                let doc = roxmltree::Document::parse(&changed).unwrap();
                let actual = doc
                    .descendants()
                    .find(|n| n.has_tag_name((MAIN_NS, "row")))
                    .unwrap();
                let attr = |key| {
                    actual
                        .attributes()
                        .find(|a| a.namespace().is_none() && a.name() == key)
                        .map(|a| a.value())
                };
                assert_eq!(attr("ht"), Some("0"));
                assert_eq!(attr("hidden"), hidden.then_some("1"));
                assert_eq!(attr("customHeight"), manual.then_some("1"));
                assert_eq!(actual.attribute(("urn:opaque", "ht")), Some("17"));
                assert_eq!(actual.attribute(("urn:opaque", "hidden")), Some("x"));
                assert!(changed.contains(r#"s="7" outlineLevel="2" collapsed="1""#));
                assert!(
                    changed.contains(r#"<m:c r="A1"><m:f>1+2</m:f><m:v>0</m:v></m:c><q:child/>"#)
                );
                assert!(changed.contains(
                    r#"<m:row r="2" ht="15"><m:c r="A2" t="b"><m:v>0</m:v></m:c></m:row>"#
                ));
            }
        }
    }

    #[test]
    fn unqualified_source_and_missing_duplicate_output_are_explicit_errors() {
        for kind in 0..7 {
            let mut rows = qualified(64);
            match kind {
                0 => rows.default = None,
                1 => rows.default = Some((1, 255)),
                2 => rows.default = Some((0, 0)),
                3 => rows.duplicate = true,
                4 => rows.undefined = true,
                5 => rows.guts = true,
                _ => rows.unqualified_outline = true,
            }
            assert!(rows
                .finish(false)
                .unwrap_err()
                .to_string()
                .contains("UNKNOWN"));
        }
        let rows = qualified(64);
        for inner in ["", r#"<row r="1"/><row r="1"/>"#] {
            let xml = format!(
                r#"<worksheet xmlns="{MAIN_NS}"><sheetData>{inner}</sheetData></worksheet>"#
            );
            assert!(rows
                .patch(&xml)
                .unwrap_err()
                .to_string()
                .contains("UNKNOWN"));
        }
        let mut positive = ZeroHeightRows::default();
        positive.observe(0x208, &row(0, 255, 64)).unwrap();
        positive.observe(0x208, &row(0, 0x8000, 0)).unwrap();
        positive.observe(0x80, &[]).unwrap();
        positive.finish(false).unwrap();
        assert_eq!(
            positive.patch("opaque positive-only input").unwrap(),
            "opaque positive-only input"
        );
    }
}
