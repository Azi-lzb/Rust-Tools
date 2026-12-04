//! Ordinary BIFF8 Selection records with one measured range per pane.
use crate::{cell_range_reference, element_inner, replace_node, start_tag_end, CellCoord, MAIN_NS};
use anyhow::{ensure, Context, Result};
use std::{
    collections::{BTreeMap, BTreeSet},
    fmt::Write,
};

#[derive(Default)]
pub(super) struct Selections {
    records: Vec<Selection>,
    unsupported: bool,
}

struct Selection {
    pane: &'static str,
    active: CellCoord,
    first: CellCoord,
    last: CellCoord,
}

pub(super) fn pane_name(index: u8) -> Option<&'static str> {
    ["bottomRight", "topRight", "bottomLeft", "topLeft"]
        .get(usize::from(index))
        .copied()
}

impl Selection {
    fn read(bytes: &[u8]) -> Option<Self> {
        let bytes: &[u8; 15] = bytes.try_into().ok()?;
        let word = |i| u16::from_le_bytes([bytes[i], bytes[i + 1]]);
        let pane = pane_name(bytes[0])?;
        if word(5) != 0 || word(7) != 1 || word(3) >= 256 {
            return None;
        }
        let coord = |row, col| CellCoord {
            row: u32::from(row) + 1,
            col: u32::from(col) + 1,
        };
        let active = coord(word(1), word(3));
        let first = coord(word(9), u16::from(bytes[13]));
        let last = coord(word(11), u16::from(bytes[14]));
        if !(first.row..=last.row).contains(&active.row)
            || !(first.col..=last.col).contains(&active.col)
        {
            return None;
        }
        Some(Self {
            pane,
            active,
            first,
            last,
        })
    }
}

impl Selections {
    pub(super) fn observe(&mut self, bytes: &[u8], sheet: &str, offset: usize) {
        if self.unsupported {
            return;
        }
        if let Some(record) = Selection::read(bytes) {
            if self.records.iter().all(|seen| seen.pane != record.pane) {
                self.records.push(record);
                return;
            }
        }
        self.unsupported = true;
        eprintln!(
            "unimplemented-source-feature feature=worksheet-selection sheet={sheet:?} offset={offset} \
             status=UNKNOWN_SOURCE_CONTEXT: expected one qualified rectangle per pane"
        );
    }

    pub(super) fn has_qualified_records(&self) -> bool {
        !self.unsupported && !self.records.is_empty()
    }

    pub(super) fn patch(
        &self,
        xml: String,
        attributes: &BTreeMap<String, String>,
        split_pane: Option<&str>,
    ) -> Result<String> {
        let patch_selection = self.has_qualified_records();
        if !patch_selection && attributes.is_empty() && split_pane.is_none() {
            return Ok(xml);
        }
        let doc = roxmltree::Document::parse(&xml)?;
        let mut views = doc
            .root_element()
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "sheetViews")))
            .flat_map(|node| node.children())
            .filter(|node| {
                node.has_tag_name((MAIN_NS, "sheetView"))
                    && node.attribute("workbookViewId") == Some("0")
            });
        let view = views
            .next()
            .context("generated worksheet has no primary view")?;
        ensure!(
            views.next().is_none(),
            "duplicate generated primary worksheet view"
        );
        ensure!(
            split_pane.is_none() || !view.children().any(|n| n.has_tag_name((MAIN_NS, "pane"))),
            "generated primary view already contains a pane"
        );
        let mut inner = element_inner(&xml, view)?;
        if !patch_selection {
            if let Some(split) = split_pane {
                inner.insert_str(0, split);
            }
            return replace_node(&xml, view, &inner, attributes, &BTreeSet::new());
        }
        let mut markup = String::new();
        for selection in &self.records {
            write!(
                markup,
                "<selection pane=\"{}\" activeCell=\"{}\" sqref=\"{}\"/>",
                selection.pane,
                selection.active.reference(),
                cell_range_reference(selection.first, selection.last),
            )?;
        }
        let start = start_tag_end(&xml, view.range().start)?;
        let mut existing = view
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "selection")));
        let mut updated = String::with_capacity(inner.len() + markup.len());
        if let Some(split) = split_pane {
            updated.push_str(split);
        }
        if let Some(first) = existing.next() {
            updated.push_str(&inner[..first.range().start - start]);
            updated.push_str(&markup);
            let mut cursor = first.range().end - start;
            for node in existing {
                updated.push_str(&inner[cursor..node.range().start - start]);
                cursor = node.range().end - start;
            }
            updated.push_str(&inner[cursor..]);
        } else {
            let position = view
                .children()
                .find(|node| node.has_tag_name((MAIN_NS, "pane")))
                .map_or(0, |node| node.range().end - start);
            updated.push_str(&inner[..position]);
            updated.push_str(&markup);
            updated.push_str(&inner[position..]);
        }
        replace_node(&xml, view, &updated, attributes, &BTreeSet::new())
    }
}
