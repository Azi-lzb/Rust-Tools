//! Import merge declarations independently of stored cell values and formats.
use crate::{
    direct_child, element_prefix, part_text, sheet_order, upsert_root_child, CellCoord, XlsxEditor,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Debug, Clone, Copy)]
pub(crate) struct MergeRegion {
    pub first_row: u32,
    pub last_row: u32,
    pub first_col: u32,
    pub last_col: u32,
}

impl MergeRegion {
    pub fn single_cell(self) -> bool {
        self.first_row == self.last_row && self.first_col == self.last_col
    }

    fn reference(self) -> String {
        format!(
            "{}{}:{}{}",
            CellCoord::column_name(self.first_col + 1),
            self.first_row + 1,
            CellCoord::column_name(self.last_col + 1),
            self.last_row + 1
        )
    }
}

pub(crate) fn validate(regions: &[MergeRegion]) -> Result<()> {
    let mut ordered = regions.to_vec();
    ordered.sort_by_key(|r| (r.first_row, r.first_col, r.last_row, r.last_col));
    // BIFF8 has only 256 columns. A row-ordered sweep needs one end row per
    // column, avoiding a scan of all cells for every merged region.
    let mut occupied_until = [None; 256];
    for r in ordered {
        ensure!(
            r.first_row <= r.last_row
                && r.first_col <= r.last_col
                && r.last_row < 65536
                && r.last_col < 256,
            "invalid BIFF8 merged range"
        );
        for col in r.first_col..=r.last_col {
            let end = &mut occupied_until[col as usize];
            ensure!(
                end.is_none_or(|last| last < r.first_row),
                "overlapping BIFF merged ranges"
            );
            *end = Some(r.last_row);
        }
    }
    Ok(())
}

impl XlsxEditor {
    /// Fresh conversion only: cells and caches are already imported. Do not
    /// synthesize blank cells or expand dimensions to the declared merge area.
    pub(crate) fn set_imported_merges(
        &mut self,
        sheet_name: &str,
        regions: &[MergeRegion],
    ) -> Result<()> {
        validate(regions)?;
        ensure!(
            !regions.iter().any(|r| r.single_cell()),
            "single-cell declarations must be classified before import"
        );
        if regions.is_empty() {
            return Ok(());
        }
        let sheet = self.sheet(sheet_name)?.clone();
        let xml = part_text(&self.parts, &sheet.part)?;
        let doc = Document::parse(&xml).context("parse worksheet before merge import")?;
        let root = doc.root_element();
        ensure!(
            direct_child(root, "mergeCells").is_none(),
            "merge import requires a fresh worksheet"
        );
        let prefix = element_prefix(&xml, root)?;
        let p = if prefix.is_empty() {
            String::new()
        } else {
            format!("{prefix}:")
        };
        let mut inner = String::new();
        for r in regions {
            inner.push_str(&format!("<{p}mergeCell ref=\"{}\"/>", r.reference()));
        }
        let changed = upsert_root_child(
            &xml,
            "mergeCells",
            &BTreeMap::from([("count".to_owned(), regions.len().to_string())]),
            &BTreeSet::new(),
            &inner,
            sheet_order(),
        )?;
        self.set_part_text(&sheet.part, &changed)?;
        Ok(())
    }
}
