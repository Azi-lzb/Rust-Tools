//! Root-owned ROW/WSBOOL fields, independently derived from public BIFF bytes
//! and normal net48 observations (row-outline-reference-policy-002/report62).
//! Height,visibility,formula/cache and chart output are separate capabilities.
use anyhow::{ensure, Context, Result};
use roxmltree::Node;
use std::collections::{BTreeMap, BTreeSet};

use crate::{
    closing_tag_start, element_inner, element_prefix, insert_child_ordered, replace_markup,
    replace_range, sheet_order, MAIN_NS,
};

#[derive(Clone, Copy)]
struct Outline {
    level: u8,
    collapsed: bool,
}

#[derive(Default)]
pub(super) struct RowOutlines {
    rows: BTreeMap<u16, Outline>,
    maximum: u8,
    summary_below: Option<bool>,
    seen_rows: BTreeSet<u16>,
    duplicate_rows: bool,
    guts_present: bool,
}

impl RowOutlines {
    /// Call only for records already qualified as owned by the root worksheet.
    pub(super) fn observe(&mut self, id: u16, data: &[u8]) -> Result<()> {
        match id {
            0x0208 => {
                ensure!(data.len() == 16, "invalid outline ROW length");
                let index = u16::from_le_bytes([data[0], data[1]]);
                let level = data[12] & 15;
                let collapsed = data[12] & 16 != 0;
                ensure!(
                    level <= 8 || level == 15,
                    "UNKNOWN: ROW {index} outline level {level} is not qualified"
                );
                if level != 0 || collapsed {
                    ensure!(
                        data[7] & 0x80 == 0,
                        "UNKNOWN: grouped ROW {index} has an unqualified undefined-height marker"
                    );
                    // Observed8/15 source reserved bits are retained,not clamped
                    // to Office's0..7 limit. Office acceptance remains unknown.
                    self.rows.insert(index, Outline { level, collapsed });
                }
                self.maximum = self.maximum.max(level);
                self.duplicate_rows |= !self.seen_rows.insert(index);
            }
            0x0081 => {
                ensure!(
                    data.len() == 2,
                    "UNKNOWN: outline WSBOOL must have the qualified two-byte payload"
                );
                ensure!(
                    self.summary_below.is_none(),
                    "UNKNOWN: duplicate outline WSBOOL"
                );
                self.summary_below = Some(data[0] & 64 != 0);
            }
            // Do not interpret Guts raw counts as worksheet maximum levels.
            // Its active-group combinations need their own normal evidence.
            0x0080 => self.guts_present = true,
            _ => {}
        }
        Ok(())
    }

    pub(super) fn finish(&mut self) -> Result<()> {
        self.validate()?;
        // Only nondefault outline rows are needed by the writing step.
        self.seen_rows.clear();
        Ok(())
    }

    fn validate(&self) -> Result<()> {
        if !self.rows.is_empty() {
            ensure!(
                !self.duplicate_rows,
                "UNKNOWN: duplicate ROW with active outline data"
            );
            ensure!(
                !self.guts_present,
                "UNKNOWN: active ROW outline with Guts is not qualified by policy002"
            );
        }
        Ok(())
    }

    pub(super) fn patch(&self, xml: &str) -> Result<String> {
        self.validate()?;
        if self.rows.is_empty() && self.summary_below.is_none() {
            return Ok(xml.to_owned());
        }
        let document = roxmltree::Document::parse(xml).context("parse outline worksheet XML")?;
        let root = document.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "worksheet")),
            "outline target is not a worksheet"
        );
        let mut edits = Vec::new();
        if !self.rows.is_empty() {
            let data = unique_child(root, "sheetData")?
                .context("UNKNOWN: grouped worksheet has no sheetData")?;
            let mut found = BTreeSet::new();
            for row in data.children().filter(|n| n.has_tag_name((MAIN_NS, "row"))) {
                let index: u32 = unqualified(row, "r")
                    .context("row index absent")?
                    .parse()
                    .context("invalid row index")?;
                let source_index = index
                    .checked_sub(1)
                    .and_then(|v| u16::try_from(v).ok())
                    .context("row outside qualified BIFF8 range")?;
                let Some(outline) = self.rows.get(&source_index) else {
                    continue;
                };
                ensure!(
                    found.insert(source_index),
                    "UNKNOWN: duplicate generated outline row {index}"
                );
                let mut attributes = BTreeMap::new();
                let mut removes = BTreeSet::new();
                if outline.level == 0 {
                    removes.insert("outlineLevel".to_owned());
                } else {
                    attributes.insert("outlineLevel".to_owned(), outline.level.to_string());
                }
                if outline.collapsed {
                    attributes.insert("collapsed".to_owned(), "1".to_owned());
                } else {
                    removes.insert("collapsed".to_owned());
                }
                let inner = element_inner(xml, row)?;
                edits.push((
                    row.range(),
                    replace_markup(&xml[row.range()], &inner, &attributes, &removes)?,
                ));
            }
            ensure!(
                found.len() == self.rows.len(),
                "UNKNOWN: source outline row was not materialized by the existing writer"
            );
            let format = unique_child(root, "sheetFormatPr")?
                .context("UNKNOWN: outline target has no sheetFormatPr")?;
            let mut attributes = BTreeMap::new();
            let mut removes = BTreeSet::new();
            if self.maximum == 0 {
                removes.insert("outlineLevelRow".to_owned());
            } else {
                attributes.insert("outlineLevelRow".to_owned(), self.maximum.to_string());
            }
            let inner = element_inner(xml, format)?;
            edits.push((
                format.range(),
                replace_markup(&xml[format.range()], &inner, &attributes, &removes)?,
            ));
        }
        let mut create_properties = false;
        if let Some(below) = self.summary_below {
            if let Some(properties) = unique_child(root, "sheetPr")? {
                if let Some(outline) = unique_child(properties, "outlinePr")? {
                    let (attributes, removes) = if below {
                        (BTreeMap::new(), BTreeSet::from(["summaryBelow".to_owned()]))
                    } else {
                        (
                            BTreeMap::from([("summaryBelow".to_owned(), "0".to_owned())]),
                            BTreeSet::new(),
                        )
                    };
                    let inner = element_inner(xml, outline)?;
                    edits.push((
                        outline.range(),
                        replace_markup(&xml[outline.range()], &inner, &attributes, &removes)?,
                    ));
                } else if !below {
                    let prefix = prefix(xml, properties)?;
                    let child = format!("<{prefix}outlinePr summaryBelow=\"0\"/>");
                    let inner = element_inner(xml, properties)?;
                    let updated = if inner.is_empty() {
                        replace_markup(
                            &xml[properties.range()],
                            &child,
                            &BTreeMap::new(),
                            &BTreeSet::new(),
                        )?
                    } else {
                        let insertion = properties
                            .children()
                            .find(|n| n.has_tag_name((MAIN_NS, "pageSetUpPr")))
                            .map(|n| n.range().start - properties.range().start)
                            .unwrap_or(closing_tag_start(xml, properties)?);
                        replace_range(&xml[properties.range()], insertion..insertion, &child)
                    };
                    edits.push((properties.range(), updated));
                }
            } else {
                create_properties = !below;
            }
        }
        edits.sort_by_key(|(range, _)| range.start);
        let mut output = String::with_capacity(xml.len() + self.rows.len() * 40);
        let mut at = 0;
        for (range, changed) in edits {
            ensure!(range.start >= at, "overlapping outline XML edits");
            output.push_str(&xml[at..range.start]);
            output.push_str(&changed);
            at = range.end;
        }
        output.push_str(&xml[at..]);
        if create_properties {
            let prefix = prefix(xml, root)?;
            let child = format!(
                "<{prefix}sheetPr><{prefix}outlinePr summaryBelow=\"0\"/></{prefix}sheetPr>"
            );
            output = insert_child_ordered(&output, "worksheet", &child, None, sheet_order())?;
        }
        Ok(output)
    }
}

fn unique_child<'a, 'input>(
    node: Node<'a, 'input>,
    name: &str,
) -> Result<Option<Node<'a, 'input>>> {
    let mut nodes = node.children().filter(|n| n.has_tag_name((MAIN_NS, name)));
    let first = nodes.next();
    ensure!(
        nodes.next().is_none(),
        "UNKNOWN: duplicate generated {name}"
    );
    Ok(first)
}

fn prefix(xml: &str, node: Node<'_, '_>) -> Result<String> {
    let value = element_prefix(xml, node)?;
    Ok(if value.is_empty() {
        value
    } else {
        format!("{value}:")
    })
}

// roxmltree's string-name query matches local names in any namespace. OOXML
// attributes here are unqualified; a foreign same-name attribute stays opaque.
fn unqualified<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<&'a str> {
    node.attributes()
        .find(|a| a.namespace().is_none() && a.name() == name)
        .map(|a| a.value())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn row(index: u16, flags: u8) -> [u8; 16] {
        let mut data = [0; 16];
        data[..2].copy_from_slice(&index.to_le_bytes());
        data[12] = flags;
        data
    }

    #[test]
    fn patch_preserves_opaque_children_caches_and_unrelated_row_properties() {
        // Authored sentinels test byte preservation,not supplied formula answers.
        let inner = "<p:c r=\"A3\" t=\"b\"><p:v>0</p:v></p:c><p:c r=\"B3\"><p:f>1+2</p:f><p:v>0</p:v></p:c><u:cell>opaque</u:cell>";
        let xml = format!("<p:worksheet xmlns:p=\"{MAIN_NS}\" xmlns:u=\"urn:opaque\"><p:sheetPr u:keep=\"yes\"><p:tabColor rgb=\"FF123456\"/><p:outlinePr summaryRight=\"0\" summaryBelow=\"1\" u:x=\"y\"><u:child/></p:outlinePr><p:pageSetUpPr fitToPage=\"1\"/></p:sheetPr><p:sheetFormatPr defaultRowHeight=\"12.75\" u:keep=\"format\"/><p:sheetData><p:row r=\"3\" ht=\"0\" hidden=\"1\" customHeight=\"0\" s=\"67\" u:outlineLevel=\"opaque\">{inner}</p:row></p:sheetData><u:tail/></p:worksheet>");
        let mut source = RowOutlines::default();
        source.observe(0x208, &row(2, 0x12)).unwrap();
        source.observe(0x81, &[0, 0]).unwrap();
        source.finish().unwrap();
        let output = source.patch(&xml).unwrap();
        let doc = roxmltree::Document::parse(&output).unwrap();
        let r = doc
            .descendants()
            .find(|n| n.has_tag_name((MAIN_NS, "row")))
            .unwrap();
        for (name, value) in [
            ("outlineLevel", "2"),
            ("collapsed", "1"),
            ("ht", "0"),
            ("hidden", "1"),
            ("customHeight", "0"),
            ("s", "67"),
        ] {
            assert_eq!(unqualified(r, name), Some(value));
        }
        assert_eq!(r.attribute(("urn:opaque", "outlineLevel")), Some("opaque"));
        assert_eq!(element_inner(&output, r).unwrap(), inner);
        assert!(
            output.contains("<u:child/>")
                && output.contains("<u:tail/>")
                && output.contains("<p:tabColor rgb=\"FF123456\"/>")
        );
        let outline = doc
            .descendants()
            .find(|n| n.has_tag_name((MAIN_NS, "outlinePr")))
            .unwrap();
        assert_eq!(outline.attribute("summaryRight"), Some("0"));
        assert_eq!(outline.attribute("summaryBelow"), Some("0"));
        assert_eq!(outline.attribute(("urn:opaque", "x")), Some("y"));
        let mut level_zero = RowOutlines::default();
        level_zero.observe(0x208, &row(2, 16)).unwrap();
        level_zero.observe(0x81, &[64, 0]).unwrap();
        let output = level_zero.patch(&output).unwrap();
        let doc = roxmltree::Document::parse(&output).unwrap();
        let r = doc
            .descendants()
            .find(|n| n.has_tag_name((MAIN_NS, "row")))
            .unwrap();
        assert!(unqualified(r, "outlineLevel").is_none());
        assert_eq!(r.attribute("collapsed"), Some("1"));
        assert_eq!(element_inner(&output, r).unwrap(), inner);
        let outline = doc
            .descendants()
            .find(|n| n.has_tag_name((MAIN_NS, "outlinePr")))
            .unwrap();
        assert!(outline.attribute("summaryBelow").is_none());
        assert_eq!(outline.attribute("summaryRight"), Some("0"));
    }

    #[test]
    fn creates_summary_nodes_with_inherited_or_local_prefixes_without_losing_children() {
        for properties in ["".to_owned(), format!("<q:sheetPr xmlns:q=\"{MAIN_NS}\" xmlns:u=\"urn:opaque\" u:keep=\"yes\"/>"), format!("<q:sheetPr xmlns:q=\"{MAIN_NS}\"><q:tabColor rgb=\"FF123456\"/><q:pageSetUpPr fitToPage=\"1\"/></q:sheetPr>")] {
            let xml = format!("<p:worksheet xmlns:p=\"{MAIN_NS}\">{properties}<p:sheetFormatPr defaultRowHeight=\"12.75\"/><p:sheetData/></p:worksheet>");
            let mut source = RowOutlines::default(); source.observe(0x81, &[0, 0]).unwrap();
            let output = source.patch(&xml).unwrap(); let doc = roxmltree::Document::parse(&output).unwrap();
            let pr = unique_child(doc.root_element(), "sheetPr").unwrap().unwrap(); let outline = unique_child(pr, "outlinePr").unwrap().unwrap(); assert_eq!(outline.attribute("summaryBelow"), Some("0"));
            if properties.contains("u:keep") { assert_eq!(pr.attribute(("urn:opaque", "keep")), Some("yes")); }
            if properties.contains("pageSetUpPr") { let children: Vec<_> = pr.children().filter(|n| n.is_element()).map(|n| n.tag_name().name()).collect(); assert_eq!(children, ["tabColor", "outlinePr", "pageSetUpPr"]); }
        }
    }

    #[test]
    fn unqualified_sources_and_missing_or_duplicate_output_rows_fail_explicitly() {
        let xml = format!("<worksheet xmlns=\"{MAIN_NS}\"><sheetFormatPr defaultRowHeight=\"12.75\"/><sheetData/></worksheet>");
        let mut source = RowOutlines::default();
        source.observe(0x208, &row(2, 2)).unwrap();
        assert!(source.patch(&xml).is_err());
        let duplicate = xml.replace(
            "<sheetData/>",
            "<sheetData><row r=\"3\"/><row r=\"3\"/></sheetData>",
        );
        assert!(source.patch(&duplicate).is_err());
        for flags in 9..15 {
            assert!(RowOutlines::default()
                .observe(0x208, &row(0, flags))
                .is_err());
        }
        let mut undefined = row(2, 2);
        undefined[7] = 0x80;
        assert!(RowOutlines::default().observe(0x208, &undefined).is_err());
        assert!(RowOutlines::default().observe(0x208, &[0; 15]).is_err());
        assert!(RowOutlines::default().observe(0x81, &[0]).is_err());
        let mut duplicate = RowOutlines::default();
        duplicate.observe(0x208, &row(2, 2)).unwrap();
        duplicate.observe(0x208, &row(2, 2)).unwrap();
        assert!(duplicate.finish().is_err());
        let mut guts = RowOutlines::default();
        guts.observe(0x208, &row(2, 2)).unwrap();
        guts.observe(0x80, &[0; 8]).unwrap();
        assert!(guts.finish().is_err());
        let mut duplicate = RowOutlines::default();
        duplicate.observe(0x81, &[64, 0]).unwrap();
        assert!(duplicate.observe(0x81, &[64, 0]).is_err());
        // Do not change legacy nongrouped duplicate-height behavior.
        let mut ordinary = RowOutlines::default();
        ordinary.observe(0x208, &row(2, 0)).unwrap();
        ordinary.observe(0x208, &row(2, 0)).unwrap();
        ordinary.finish().unwrap();
        assert_eq!(ordinary.patch(&xml).unwrap(), xml);
    }
}
