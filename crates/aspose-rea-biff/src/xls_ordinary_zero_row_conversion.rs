//! Report86 explicit zero ROW tolerance with ordinary default heights.
//! A bounded source adapter;legacy zero-default/outline policy stays separate.
use anyhow::{ensure, Context, Result};
use std::collections::{BTreeMap, BTreeSet};

use crate::{element_inner, replace_node, xls_drawing_grid::WorkbookGrid, MAIN_NS};

#[derive(Clone, Copy)]
struct ZeroRow {
    index: u16,
    hidden: bool,
    manual: bool,
}

pub(super) struct OrdinaryZeroRow {
    row: ZeroRow,
}

fn word(data: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([data[at], data[at + 1]])
}

impl OrdinaryZeroRow {
    /// Take ownership only after validating the complete worksheet context.
    /// Returning None keeps the caller's legacy guard/diagnostics in force.
    pub(super) fn prepare(
        stream: &[u8],
        records: &[(u16, usize, usize)],
        sheet: &str,
    ) -> Result<Option<Self>> {
        let mut defaults = Vec::new();
        let mut seen = BTreeSet::new();
        let mut zeros = Vec::new();
        let (mut duplicate, mut high_bit, mut guts, mut unqualified_zero) =
            (false, false, false, false);
        let (mut depth, mut worksheet) = (0usize, false);
        for &(kind, at, len) in records {
            let data = &stream[at + 4..at + 4 + len];
            if kind == 0x0809 {
                depth += 1;
                if depth == 1 {
                    worksheet = len >= 4 && word(data, 0) == 0x600 && word(data, 2) == 0x10;
                }
            }
            if depth == 1 && worksheet {
                match kind {
                    0x0225 => {
                        if len != 4 {
                            return Ok(None);
                        }
                        defaults.push((word(data, 0), word(data, 2)));
                    }
                    0x0208 => {
                        if len != 16 {
                            return Ok(None);
                        }
                        let index = word(data, 0);
                        duplicate |= !seen.insert(index);
                        let raw = word(data, 6);
                        high_bit |= raw & 0x8000 != 0;
                        if raw == 0 {
                            let flags = u32::from_le_bytes(data[12..16].try_into()?);
                            // Only the observed declared-empty,outline0 profile.
                            // Other styles/border/phonetic contexts stay open.
                            unqualified_zero |= word(data, 2) != word(data, 4)
                                || word(data, 2) >= 256
                                || flags & (31 | 0x7000_0080) != 0;
                            zeros.push(ZeroRow {
                                index,
                                hidden: flags & 32 != 0,
                                manual: flags & 64 != 0,
                            });
                        }
                    }
                    0x0080 => guts = true,
                    _ => {}
                }
            }
            if kind == 0x000a && depth != 0 {
                depth -= 1;
            }
        }
        if zeros.is_empty() || defaults.as_slice() == [(1, 0)] {
            return Ok(None);
        }
        let eligible = zeros.len() == 1
            && defaults.len() == 1
            && defaults[0].0 <= 3
            && !duplicate
            && !high_bit
            && !guts
            && !unqualified_zero;
        if !eligible {
            eprintln!("unimplemented-source-feature feature=ordinary-zero-row sheet={sheet:?} status=UNKNOWN_SOURCE_CONTEXT");
            return Ok(None);
        }
        let grids = WorkbookGrid::parse(stream)?;
        if !grids.sheet(sheet)?.qualified_font() {
            eprintln!("unimplemented-source-feature feature=ordinary-zero-row sheet={sheet:?} status=UNKNOWN_FONT_DEFAULT_XF_PROFILE");
            return Ok(None);
        }
        Ok(Some(Self { row: zeros[0] }))
    }

    /// Change only the source-qualified row's height/visibility/manual flags.
    pub(super) fn patch(&self, xml: &str) -> Result<String> {
        let doc = roxmltree::Document::parse(xml)?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "worksheet")),
            "invalid ordinary-zero worksheet"
        );
        let sheet_data = root
            .children()
            .filter(|n| n.has_tag_name((MAIN_NS, "sheetData")))
            .collect::<Vec<_>>();
        ensure!(
            sheet_data.len() == 1,
            "UNKNOWN: ordinary-zero requires unique sheetData"
        );
        let index = (u32::from(self.row.index) + 1).to_string();
        let rows = sheet_data[0]
            .children()
            .filter(|n| {
                n.has_tag_name((MAIN_NS, "row")) && n.attribute("r") == Some(index.as_str())
            })
            .collect::<Vec<_>>();
        ensure!(
            rows.len() == 1,
            "UNKNOWN: ordinary-zero requires one materialized target row"
        );
        let row = rows[0];
        let mut attrs = BTreeMap::from([("ht".to_owned(), "0".to_owned())]);
        let mut removes = BTreeSet::new();
        for (set, key) in [
            (self.row.hidden, "hidden"),
            (self.row.manual, "customHeight"),
        ] {
            if set {
                attrs.insert(key.to_owned(), "1".to_owned());
            } else {
                removes.insert(key.to_owned());
            }
        }
        let inner = element_inner(xml, row).context("ordinary-zero row inner XML")?;
        replace_node(xml, row, &inner, &attrs, &removes)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::biff_records::{list_worksheet_root_records, read_workbook_stream};

    fn source() -> (Vec<u8>, Vec<(u16, usize, usize)>, usize, usize) {
        let path = std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/ordinary-zero-row-001/inputs/default-f0-h255-rowflags0.xls");
        let stream = read_workbook_stream(&path).unwrap();
        let records = list_worksheet_root_records(&stream)
            .unwrap()
            .into_iter()
            .find(|(n, _)| n == "Data")
            .unwrap()
            .1;
        let at = records
            .iter()
            .find(|&&(k, p, _)| k == 0x208 && word(&stream[p + 4..], 0) == 2)
            .unwrap()
            .1;
        let default = records.iter().find(|&&(k, _, _)| k == 0x225).unwrap().1;
        (stream, records, at, default)
    }

    #[test]
    fn source_qualification_keeps_legacy_and_unmeasured_contexts_separate() {
        let (stream, records, at, default) = source();
        assert!(OrdinaryZeroRow::prepare(&stream, &records, "Data")
            .unwrap()
            .is_some());
        for (offset, bytes) in [
            (default + 4, vec![1, 0, 0, 0]),
            (default + 4, vec![4, 0, 255, 0]),
            (at + 16, vec![1]),
            (at + 16, vec![128]),
            (at + 16, vec![0, 1, 15, 16]),
        ] {
            let mut changed = stream.clone();
            changed[offset..offset + bytes.len()].copy_from_slice(&bytes);
            assert!(OrdinaryZeroRow::prepare(&changed, &records, "Data")
                .unwrap()
                .is_none());
        }
        let mut duplicate = records.clone();
        let position = duplicate.iter().position(|&(k, _, _)| k == 0x208).unwrap();
        duplicate.insert(position, (0x208, at, 16));
        assert!(OrdinaryZeroRow::prepare(&stream, &duplicate, "Data")
            .unwrap()
            .is_none());
        let mut guts = records.clone();
        guts.insert(position, (0x80, at, 0));
        assert!(OrdinaryZeroRow::prepare(&stream, &guts, "Data")
            .unwrap()
            .is_none());
        let other = records
            .iter()
            .find(|&&(k, p, _)| k == 0x208 && p != at)
            .unwrap()
            .1;
        let mut high_bit = stream.clone();
        high_bit[other + 10..other + 12].copy_from_slice(&0x8000u16.to_le_bytes());
        assert!(OrdinaryZeroRow::prepare(&high_bit, &records, "Data")
            .unwrap()
            .is_none());
    }

    #[test]
    fn zero_patch_retains_opaque_row_cells_and_unrelated_bytes() {
        let (stream, records, _, _) = source();
        let qualified = OrdinaryZeroRow::prepare(&stream, &records, "Data")
            .unwrap()
            .unwrap();
        let xml = format!(
            r#"<s:worksheet xmlns:s="{MAIN_NS}" xmlns:u="urn:opaque"><s:sheetData><s:row r="1" ht="12.75"/><s:row r="3" ht="15" hidden="1" customHeight="1" u:flag="keep"><u:node/><s:c r="A3" t="b"><s:f>1+2</s:f><s:v>0</s:v></s:c></s:row></s:sheetData><u:tail/></s:worksheet>"#
        );
        let after = qualified.patch(&xml).unwrap();
        let doc = roxmltree::Document::parse(&after).unwrap();
        let row = doc
            .descendants()
            .find(|n| n.attribute("r") == Some("3"))
            .unwrap();
        assert_eq!(row.attribute("ht"), Some("0"));
        assert_eq!(row.attribute("hidden"), None);
        assert_eq!(row.attribute("customHeight"), None);
        assert_eq!(row.attribute(("urn:opaque", "flag")), Some("keep"));
        assert!(after.contains("<u:node/><s:c r=\"A3\" t=\"b\"><s:f>1+2</s:f><s:v>0</s:v></s:c>"));
        assert!(after.contains("<s:row r=\"1\" ht=\"12.75\"/>"));
        assert!(after.ends_with("<u:tail/></s:worksheet>"));
    }

    #[test]
    fn missing_or_duplicate_target_is_an_error_without_partial_mutation() {
        let (stream, records, _, _) = source();
        let qualified = OrdinaryZeroRow::prepare(&stream, &records, "Data")
            .unwrap()
            .unwrap();
        for data in ["<row r=\"1\"/>", "<row r=\"3\"/><row r=\"3\"/>"] {
            let xml =
                format!("<worksheet xmlns=\"{MAIN_NS}\"><sheetData>{data}</sheetData></worksheet>");
            let before = xml.clone();
            assert!(qualified.patch(&xml).is_err());
            assert_eq!(xml, before);
        }
    }
}
