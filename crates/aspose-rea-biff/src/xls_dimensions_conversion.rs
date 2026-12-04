//! BIFF8 ROW/PANE/WINDOW2 import. Public record layout, verified against
//! Aspose.Cells C++ 26.10.0 output; no SDK implementation is used.
//! Default row format uses the separately observed net48 policy 002.
#[path = "xls_ordinary_zero_row_conversion.rs"]
mod ordinary_zero;
#[path = "xls_row_outline_conversion.rs"]
mod row_outline;
#[path = "xls_selection_conversion.rs"]
mod selection;
#[path = "xls_worksheet_view.rs"]
mod worksheet_view;
#[path = "xls_zero_row_height_conversion.rs"]
mod zero_height;

use crate::biff_records::{list_worksheet_root_records, read_workbook_stream, BiffWorkbook};
use crate::{
    element_inner, format_number, part_text, replace_markup, sheet_order, start_tag_end,
    update_start_tag, upsert_root_child,
};
use anyhow::{ensure, Context, Result};
use rust_xlsxwriter::Worksheet;
use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
};

#[derive(Default)]
pub(crate) struct Dimensions {
    rows: Vec<RowDimension>,
    default_row: Option<DefaultRow>,
    pane: Option<Pane>,
    frozen: bool,
    selections: selection::Selections,
    view: worksheet_view::WorksheetView,
    outlines: row_outline::RowOutlines,
    zero_heights: zero_height::ZeroHeightRows,
    normalized_zero: BTreeSet<u16>,
    ordinary_zero: Option<ordinary_zero::OrdinaryZeroRow>,
    stored_row_borders: BTreeMap<u32, RowBorderFlags>,
    source_blank_columns: BTreeMap<u32, Vec<(u16, u16)>>,
    row_styles: BTreeMap<u32, u16>,
    column_styles: Vec<(u16, u16, u16)>,
}

#[derive(Clone, Copy)]
struct Pane {
    horizontal: u16,
    vertical: u16,
    top: u16,
    left: u16,
    active: u8,
}

impl Pane {
    fn split_xml(self) -> Option<String> {
        if (self.horizontal == 0 && self.vertical == 0)
            || self.horizontal > 32767
            || self.vertical > 32767
            || self.left >= 256
        {
            return None;
        }
        let active = selection::pane_name(self.active)?;
        let top_left = crate::CellCoord {
            row: u32::from(self.top) + 1,
            col: u32::from(self.left) + 1,
        };
        let mut xml = String::from("<pane");
        for (name, twips) in [("xSplit", self.horizontal), ("ySplit", self.vertical)] {
            if twips != 0 {
                xml.push_str(&format!(r#" {name}="{twips}""#));
            }
        }
        xml.push_str(&format!(
            r#" topLeftCell="{}" activePane="{active}" state="split"/>"#,
            top_left.reference()
        ));
        Some(xml)
    }
}

#[derive(Clone, Copy, Default)]
struct RowBorderFlags {
    top: bool,
    bottom: bool,
}

struct RowDimension {
    index: u16,
    height: f64,
    hidden: bool,
    custom_height: bool,
}

#[derive(Clone, Copy)]
struct DefaultRow {
    height_twips: u16,
    flags: u16,
}

impl DefaultRow {
    fn point_text(self) -> String {
        let whole = self.height_twips / 20;
        let fraction = (self.height_twips % 20) * 5;
        if fraction == 0 {
            whole.to_string()
        } else {
            format!("{whole}.{fraction:02}")
                .trim_end_matches('0')
                .to_owned()
        }
    }
}

fn word(data: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([data[offset], data[offset + 1]])
}

fn row_spans(columns: &mut [u32]) -> Option<String> {
    columns.sort_unstable();
    let (&first, &last) = (columns.first()?, columns.last()?);
    // Fixed net48 controls span a narrow row with one interval. Wider rows
    // start a new interval only across the measured gap threshold.
    if last - first <= 34 {
        return Some(format!("{first}:{last}"));
    }
    let mut spans = Vec::new();
    let (mut start, mut end) = (first, first);
    for &column in columns.iter().skip(1) {
        if column - end > 16 {
            spans.push(format!("{start}:{end}"));
            start = column;
        }
        end = column;
    }
    spans.push(format!("{start}:{end}"));
    Some(spans.join(" "))
}

pub(crate) fn read(path: &Path) -> Result<BTreeMap<String, Dimensions>> {
    let stream = read_workbook_stream(path)?;
    let mut result = BTreeMap::new();
    let mut zero_row_grid = None;
    for (name, records) in list_worksheet_root_records(&stream)? {
        let mut dimensions = Dimensions::default();
        dimensions.ordinary_zero =
            ordinary_zero::OrdinaryZeroRow::prepare(&stream, &records, &name)?;
        let mut depth = 0usize;
        let mut worksheet = false;
        for (id, offset, len) in records {
            let data = &stream[offset + 4..offset + 4 + len];
            if id == 0x0809 {
                depth += 1;
                if depth == 1 {
                    worksheet = len >= 4 && word(data, 0) == 0x0600 && word(data, 2) == 0x0010;
                }
            }
            if depth == 1 && worksheet {
                dimensions.outlines.observe(id, data)?;
                dimensions.zero_heights.observe(id, data)?;
                dimensions.view.observe(id, data, &name, offset);
            }
            match id {
                0x0225 if depth == 1 && worksheet => {
                    ensure!(
                        len == 4,
                        "UNKNOWN: DEFAULTROWHEIGHT requires the qualified four-byte BIFF8 payload"
                    );
                    ensure!(
                        dimensions.default_row.is_none(),
                        "UNKNOWN: duplicate worksheet DEFAULTROWHEIGHT policy"
                    );
                    let flags = word(data, 0);
                    ensure!(
                        flags & !15 == 0,
                        "UNKNOWN: unqualified DEFAULTROWHEIGHT flags {flags:#06x}"
                    );
                    // net48 also serializes the nonconforming 0xffff control
                    // as the raw unsigned word /20. Do not reinterpret it as a
                    // negative value or silently clamp to Excel's limits.
                    dimensions.default_row = Some(DefaultRow {
                        height_twips: word(data, 2),
                        flags,
                    });
                }
                0x0208 => {
                    ensure!(len == 16, "invalid BIFF8 ROW record");
                    // MS-XLS ROW fGhostDirty qualifies the twelve-bit row XF.
                    if depth == 1 && worksheet && data[12] & 0x80 != 0 {
                        let xf = word(data, 14) & 0x0fff;
                        dimensions.row_styles.insert(u32::from(word(data, 0)), xf);
                    }
                    // MS-XLS ROW fExAsc/fExDes are the high-word bits 12/13.
                    if depth == 1 && worksheet && data[15] & 0x30 != 0 {
                        dimensions.stored_row_borders.insert(
                            u32::from(word(data, 0)),
                            RowBorderFlags {
                                top: data[15] & 0x10 != 0,
                                bottom: data[15] & 0x20 != 0,
                            },
                        );
                    }
                    let raw = word(data, 6);
                    // Report82: observed stored-ROW mask/cap,not a default or
                    // undefined marker. Default row words follow their own policy.
                    let twips = crate::xls_drawing_grid::stored_row_twips(raw);
                    if raw != 0 && twips == 0 {
                        dimensions.normalized_zero.insert(word(data, 0));
                    }
                    dimensions.rows.push(RowDimension {
                        index: word(data, 0),
                        height: f64::from(twips) / 20.0,
                        hidden: data[12] & 0x20 != 0,
                        custom_height: data[12] & 0x40 != 0,
                    });
                }
                0x007d if depth == 1 && worksheet && len == 12 => {
                    let first = word(data, 0);
                    let last = word(data, 2);
                    if first <= last && last <= 256 {
                        dimensions.column_styles.push((first, last, word(data, 6)));
                    }
                }
                0x0201 | 0x00be if depth == 1 && worksheet => {
                    let (first, last) = if id == 0x0201 {
                        ensure!(len == 6, "invalid BIFF8 BLANK record");
                        let column = word(data, 2);
                        (column, column)
                    } else {
                        ensure!(len >= 8, "invalid BIFF8 MULBLANK record");
                        let first = word(data, 2);
                        let last = word(data, len - 2);
                        ensure!(
                            first <= last
                                && len == 6 + 2 * (usize::from(last) - usize::from(first) + 1),
                            "invalid BIFF8 MULBLANK column range"
                        );
                        (first, last)
                    };
                    ensure!(last < 256, "invalid BIFF8 blank column");
                    dimensions
                        .source_blank_columns
                        .entry(u32::from(word(data, 0)))
                        .or_default()
                        .push((first, last));
                }
                0x023e => {
                    ensure!(len >= 2, "truncated WINDOW2 record");
                    dimensions.frozen = word(data, 0) & 0x0008 != 0;
                }
                0x0041 => {
                    ensure!(len == 10, "invalid BIFF8 PANE record");
                    ensure!(dimensions.pane.is_none(), "duplicate PANE record");
                    dimensions.pane = Some(Pane {
                        horizontal: word(data, 0),
                        vertical: word(data, 2),
                        top: word(data, 4),
                        left: word(data, 6),
                        active: data[8],
                    });
                }
                0x001d if depth == 1 && worksheet => {
                    dimensions.selections.observe(data, &name, offset);
                }
                _ => {}
            }
            if id == 0x000a && depth != 0 {
                depth -= 1;
            }
        }
        dimensions.outlines.finish()?;
        if dimensions.ordinary_zero.is_none() {
            let calibri_default_qualified = dimensions.zero_heights.needs_calibri_default_profile()
                && zero_row_grid
                    .get_or_insert_with(|| crate::xls_drawing_grid::WorkbookGrid::parse(&stream))
                    .as_ref()
                    .ok()
                    .and_then(|grid| grid.sheet(&name).ok())
                    .and_then(crate::xls_drawing_grid::SheetGrid::calibri_standard_width)
                    .is_some_and(|width| {
                        dimensions
                            .zero_heights
                            .calibri_column_width_qualified(width)
                    });
            dimensions.zero_heights.finish(calibri_default_qualified)?;
        }
        ensure!(
            dimensions.normalized_zero.iter().all(|i| dimensions
                .rows
                .iter()
                .filter(|r| r.index == *i)
                .count()
                == 1),
            "UNKNOWN: duplicate normalized-zero ROW precedence"
        );
        result.insert(name, dimensions);
    }
    Ok(result)
}

impl Dimensions {
    pub(crate) fn has_view_layout(&self) -> bool {
        self.view.is_present() || self.selections.has_qualified_records() || self.pane.is_some()
    }

    /// Preserve a physical XF15 blank when omitting it would expose a
    /// source row or column format instead of the cell's explicit default.
    pub(crate) fn preserve_default_blank(&self, row: u32, column: u16) -> bool {
        let stored = self.source_blank_columns.get(&row).is_some_and(|ranges| {
            ranges
                .iter()
                .any(|&(first, last)| (first..=last).contains(&column))
        });
        if !stored {
            return false;
        }
        // A regular COLINFO range takes precedence over a default range
        // that ends at the BIFF8 sentinel column 256.
        let column_xf = self
            .column_styles
            .iter()
            .find(|&&(first, last, _)| last < 256 && (first..=last).contains(&column))
            .or_else(|| {
                self.column_styles
                    .iter()
                    .find(|&&(first, last, _)| last == 256 && first <= column)
            })
            .map_or(15, |&(_, _, xf)| xf);
        // Raw XF zero has the observed default meaning on ROW. On COLINFO
        // it still causes a stored XF15 blank to be kept by the reference.
        self.row_styles
            .get(&row)
            .is_some_and(|&xf| !matches!(xf, 0 | 15))
            || column_xf != 15
    }

    pub(crate) fn row_style_xfs(&self) -> impl Iterator<Item = u16> + '_ {
        self.row_styles.values().copied()
    }

    pub(crate) fn patch_row_layout(
        &self,
        editor: &mut crate::XlsxEditor,
        sheet: &str,
        workbook: Option<&BiffWorkbook>,
        layout_styles: &BTreeMap<u16, usize>,
        pending_bottom: bool,
    ) -> Result<bool> {
        let mut flags = self.stored_row_borders.clone();
        let mut next_bottom = false;
        if let Some(workbook) = workbook {
            if let Some((_, cells)) = workbook.cell_xfes.iter().find(|(name, _)| name == sheet) {
                for (&(row, _), &index) in cells {
                    let index = usize::from(crate::xls_style_conversion::cell_index(index));
                    let xf = workbook.styles.xfs.get(index).context("missing cell XF")?;
                    let [_, _, top, bottom, _] = xf.border_styles;
                    // Fixed net48 controls use the cell's direct edge, including
                    // styled BLANK records and clear border application bits.
                    // A parent edge without a direct edge does not set flags.
                    if matches!(top, 5 | 6) {
                        flags.entry(row).or_default().top = true;
                    }
                    if matches!(top, 2 | 5 | 6 | 8 | 10 | 12 | 13) {
                        if let Some(previous) = row.checked_sub(1) {
                            flags.entry(previous).or_default().bottom = true;
                        } else {
                            next_bottom = true;
                        }
                    }
                    if matches!(bottom, 2 | 5 | 6 | 8 | 10 | 12 | 13) {
                        flags.entry(row).or_default().bottom = true;
                    }
                    if matches!(bottom, 5 | 6) {
                        flags.entry(row + 1).or_default().top = true;
                    }
                }
            }
        }
        let part = editor.sheet(sheet)?.part.clone();
        let xml = part_text(&editor.parts, &part)?;
        let document = roxmltree::Document::parse(&xml)?;
        let rows = || {
            document
                .root_element()
                .children()
                .filter(|n| n.has_tag_name((crate::MAIN_NS, "sheetData")))
                .flat_map(|n| n.children())
                .filter(|n| n.has_tag_name((crate::MAIN_NS, "row")))
                .filter_map(|node| {
                    let row = node.attribute("r")?.parse::<u32>().ok()?.checked_sub(1)?;
                    Some((node, row))
                })
        };
        // The fixed net48 boundary controls mark the last existing row on
        // the next nonempty worksheet. A sheet with no rows passes the flag on.
        if pending_bottom {
            if let Some(last) = rows().map(|(_, row)| row).max() {
                flags.entry(last).or_default().bottom = true;
            } else {
                return Ok(true);
            }
        }

        let mut updated = String::with_capacity(xml.len());
        let mut cursor = 0;
        // Row metadata does not create a missing row or materialize a cell.
        for (node, row) in rows() {
            let mut attributes = BTreeMap::new();
            if let Some(source_xf) = self.row_styles.get(&row) {
                let target_xf = layout_styles.get(source_xf).with_context(|| {
                    format!(
                        "missing mapped layout XF {source_xf} for {sheet:?} row {}",
                        row + 1
                    )
                })?;
                attributes.insert("s".to_owned(), target_xf.to_string());
                attributes.insert("customFormat".to_owned(), "1".to_owned());
            }
            if let Some(flags) = flags.get(&row) {
                if flags.top && node.attribute("thickTop") != Some("1") {
                    attributes.insert("thickTop".to_owned(), "1".to_owned());
                }
                if flags.bottom && node.attribute("thickBot") != Some("1") {
                    attributes.insert("thickBot".to_owned(), "1".to_owned());
                }
            }

            let mut columns = Vec::new();
            for cell in node
                .children()
                .filter(|cell| cell.has_tag_name((crate::MAIN_NS, "c")))
            {
                let reference = cell.attribute("r").context("missing row cell reference")?;
                columns.push(crate::CellCoord::parse(reference)?.col);
            }
            if let Some(blanks) = self.source_blank_columns.get(&row) {
                for &(first, last) in blanks {
                    columns.extend((first..=last).map(|column| u32::from(column) + 1));
                }
            }
            let spans = row_spans(&mut columns);
            let mut removes = BTreeSet::new();
            if spans.as_deref() != node.attribute("spans") {
                if let Some(spans) = spans {
                    attributes.insert("spans".to_owned(), spans);
                } else {
                    removes.insert("spans".to_owned());
                }
            }
            if attributes.is_empty() && removes.is_empty() {
                continue;
            }
            let start = node.range().start;
            let end = start_tag_end(&xml, start)?;
            updated.push_str(&xml[cursor..start]);
            updated.push_str(&update_start_tag(&xml[start..end], &attributes, &removes)?);
            cursor = end;
        }
        if cursor != 0 {
            updated.push_str(&xml[cursor..]);
            editor.set_part_text(&part, &updated)?;
        }
        Ok(next_bottom)
    }

    pub(crate) fn patch_heights(&self, editor: &mut crate::XlsxEditor, sheet: &str) -> Result<()> {
        if let Some(default) = self.default_row {
            // Exact source point units; no font lookup or pixel quantization.
            // Normal net48 policy and its open domains: default-row-policy-002.
            let part = editor.sheet(sheet)?.part.clone();
            let xml = part_text(&editor.parts, &part)?;
            let document = roxmltree::Document::parse(&xml)?;
            let nodes = document
                .root_element()
                .children()
                .filter(|n| n.has_tag_name((crate::MAIN_NS, "sheetFormatPr")))
                .collect::<Vec<_>>();
            ensure!(nodes.len() <= 1, "duplicate sheetFormatPr");
            let inner = nodes
                .first()
                .map(|n| element_inner(&xml, *n))
                .transpose()?
                .unwrap_or_default();
            let mut attributes =
                BTreeMap::from([("defaultRowHeight".to_owned(), default.point_text())]);
            // Actual normal outputs omit the empty-row thick flags here.
            // Their complete rendering semantics remain a separate open item.
            let mut removes = BTreeSet::from(["thickTop".to_owned(), "thickBottom".to_owned()]);
            for (mask, name) in [(1, "customHeight"), (2, "zeroHeight")] {
                if default.flags & mask != 0 {
                    attributes.insert(name.to_owned(), "1".to_owned());
                } else {
                    removes.insert(name.to_owned());
                }
            }
            let updated = upsert_root_child(
                &xml,
                "sheetFormatPr",
                &attributes,
                &removes,
                &inner,
                sheet_order(),
            )?;
            editor.set_part_text(&part, &updated)?;
        }
        // The fresh writer rounds through pixels. Retain BIFF twip precision.
        self.patch_precision_heights(editor, sheet)?;
        // A positive point height may round to zero writer pixels, which sets
        // hidden independently of ht. Restore explicit source visibility after
        // the precision patch; retain source-hidden rows and every other field.
        let visible = self
            .rows
            .iter()
            .filter(|row| row.height > 0.0 && !row.hidden)
            .map(|row| u32::from(row.index) + 1)
            .collect::<BTreeSet<_>>();
        // Setting height in the fresh writer also sets customHeight. Keep
        // source automatic-height state without computing a new height.
        let automatic = self
            .rows
            .iter()
            .filter(|row| row.height > 0.0 && !row.custom_height)
            .map(|row| u32::from(row.index) + 1)
            .collect::<BTreeSet<_>>();
        if !visible.is_empty() || !automatic.is_empty() {
            let part = editor.sheet(sheet)?.part.clone();
            let xml = part_text(&editor.parts, &part)?;
            let document = roxmltree::Document::parse(&xml)?;
            let mut edits = Vec::new();
            for data in document
                .root_element()
                .children()
                .filter(|n| n.has_tag_name((crate::MAIN_NS, "sheetData")))
            {
                for node in data
                    .children()
                    .filter(|n| n.has_tag_name((crate::MAIN_NS, "row")))
                {
                    let Some(index) = node.attribute("r").and_then(|v| v.parse::<u32>().ok())
                    else {
                        continue;
                    };
                    let mut removes = BTreeSet::new();
                    if visible.contains(&index) && node.attribute("hidden").is_some() {
                        removes.insert("hidden".to_owned());
                    }
                    if automatic.contains(&index) && node.attribute("customHeight").is_some() {
                        removes.insert("customHeight".to_owned());
                    }
                    if !removes.is_empty() {
                        let range = node.range();
                        let inner = element_inner(&xml, node)?;
                        let changed = replace_markup(
                            &xml[range.clone()],
                            &inner,
                            &BTreeMap::new(),
                            &removes,
                        )?;
                        edits.push((range, changed));
                    }
                }
            }
            // Copy unaffected spans once, retaining every original child/cache
            // byte and avoiding repeated suffix copies for many source rows.
            let mut updated = String::with_capacity(xml.len());
            let mut cursor = 0;
            for (range, changed) in edits {
                updated.push_str(&xml[cursor..range.start]);
                updated.push_str(&changed);
                cursor = range.end;
            }
            updated.push_str(&xml[cursor..]);
            editor.set_part_text(&part, &updated)?;
        }
        let part = editor.sheet(sheet)?.part.clone();
        let xml = part_text(&editor.parts, &part)?;
        let height_updated = if let Some(ordinary) = &self.ordinary_zero {
            ordinary.patch(&xml)?
        } else {
            self.zero_heights.patch(&xml)?
        };
        let height_updated = self.patch_normalized_zero(&height_updated)?;
        let pane = if self.frozen {
            None
        } else {
            self.pane.and_then(Pane::split_xml)
        };
        if !self.frozen && self.pane.is_some() && pane.is_none() {
            eprintln!("worksheet-pane-unqualified sheet={sheet:?} reason=invalid split geometry");
        }
        let updated = self.selections.patch(
            self.outlines.patch(&height_updated)?,
            &self.view.attributes(),
            pane.as_deref(),
        )?;
        if updated != xml {
            editor.set_part_text(&part, &updated)?;
        }
        Ok(())
    }

    fn patch_normalized_zero(&self, xml: &str) -> Result<String> {
        if self.normalized_zero.is_empty() {
            return Ok(xml.to_owned());
        }
        let document = roxmltree::Document::parse(xml)?;
        let mut found = BTreeSet::new();
        let mut edits = Vec::new();
        for node in document
            .root_element()
            .children()
            .filter(|n| n.has_tag_name((crate::MAIN_NS, "sheetData")))
            .flat_map(|n| n.children())
            .filter(|n| n.has_tag_name((crate::MAIN_NS, "row")))
        {
            let Some(index) = node
                .attribute("r")
                .and_then(|s| s.parse::<u32>().ok())
                .and_then(|i| i.checked_sub(1))
                .and_then(|i| u16::try_from(i).ok())
            else {
                continue;
            };
            if !self.normalized_zero.contains(&index) {
                continue;
            }
            ensure!(
                found.insert(index),
                "UNKNOWN: duplicate generated normalized-zero ROW"
            );
            let source = self
                .rows
                .iter()
                .find(|r| r.index == index)
                .context("normalized-zero source row missing")?;
            let mut attrs = BTreeMap::from([("ht".to_owned(), "0".to_owned())]);
            let mut removes = BTreeSet::new();
            for (enabled, name) in [
                (source.hidden, "hidden"),
                (source.custom_height, "customHeight"),
            ] {
                if enabled {
                    attrs.insert(name.to_owned(), "1".to_owned());
                } else {
                    removes.insert(name.to_owned());
                }
            }
            let inner = element_inner(xml, node)?;
            edits.push((
                node.range(),
                replace_markup(&xml[node.range()], &inner, &attrs, &removes)?,
            ));
        }
        ensure!(
            found == self.normalized_zero,
            "UNKNOWN: normalized-zero source row not materialized"
        );
        let mut updated = String::with_capacity(xml.len());
        let mut cursor = 0;
        for (range, text) in edits {
            updated.push_str(&xml[cursor..range.start]);
            updated.push_str(&text);
            cursor = range.end;
        }
        updated.push_str(&xml[cursor..]);
        Ok(updated)
    }

    fn patch_precision_heights(&self, editor: &mut crate::XlsxEditor, sheet: &str) -> Result<()> {
        let mut heights = BTreeMap::new();
        for row in &self.rows {
            if row.height > 0.0 {
                ensure!(
                    row.height.is_finite() && row.height <= 409.5,
                    "invalid row height"
                );
                // Preserve the sequential setter's last positive height.
                heights.insert(u32::from(row.index) + 1, row.height);
            }
        }
        if heights.is_empty() {
            return Ok(());
        }
        let part = editor.sheet(sheet)?.part.clone();
        let xml = part_text(&editor.parts, &part)?;
        let document = roxmltree::Document::parse(&xml).context("parse worksheet XML")?;
        let data = document
            .root_element()
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "sheetData")
            .context("worksheet has no sheetData element")?;
        let mut found = BTreeSet::new();
        let mut edits = Vec::new();
        for node in data
            .children()
            .filter(|n| n.is_element() && n.tag_name().name() == "row")
        {
            let Some(row) = node.attribute("r").and_then(|v| v.parse::<u32>().ok()) else {
                continue;
            };
            let Some(&height) = heights.get(&row) else {
                continue;
            };
            // As with the original setter, only the first existing row matches.
            if !found.insert(row) {
                continue;
            }
            let inner = element_inner(&xml, node)?;
            let changed = replace_markup(
                &xml[node.range()],
                &inner,
                &BTreeMap::from([
                    ("ht".to_owned(), format_number(height)),
                    ("customHeight".to_owned(), "1".to_owned()),
                ]),
                &BTreeSet::new(),
            )?;
            edits.push((node.range(), changed));
        }
        // Keep the entire legacy path for missing rows, including insertion
        // order, duplicate updates and error/partial-memory behavior.
        if found.len() != heights.len() {
            for row in &self.rows {
                if row.height > 0.0 {
                    editor.set_row_height(sheet, u32::from(row.index) + 1, row.height)?;
                }
            }
            return Ok(());
        }
        if !edits.is_empty() {
            let mut updated = String::with_capacity(xml.len());
            let mut cursor = 0;
            for (range, changed) in edits {
                updated.push_str(&xml[cursor..range.start]);
                updated.push_str(&changed);
                cursor = range.end;
            }
            updated.push_str(&xml[cursor..]);
            editor.set_part_text(&part, &updated)?;
        }
        Ok(())
    }

    pub(crate) fn apply(&self, sheet: &mut Worksheet) -> Result<()> {
        for row in &self.rows {
            sheet.set_row_height(u32::from(row.index), row.height)?;
            if row.hidden {
                sheet.set_row_hidden(u32::from(row.index))?;
            }
        }
        if self.frozen {
            if let Some(pane) = self.pane {
                sheet.set_freeze_panes(u32::from(pane.vertical), pane.horizontal)?;
                sheet.set_freeze_panes_top_cell(u32::from(pane.top), pane.left)?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod batch_tests {
    use super::*;
    use std::{fs, path::PathBuf, time::SystemTime};

    fn scratch() -> PathBuf {
        let parent = std::env::var_os("CARGO_TARGET_DIR")
            .map(PathBuf::from)
            .unwrap_or_else(std::env::temp_dir);
        let path = parent.join(format!(
            "row-height-batch-{}-{}",
            std::process::id(),
            SystemTime::now()
                .duration_since(SystemTime::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        fs::create_dir(&path).unwrap();
        path
    }

    fn input(path: &Path) {
        let mut book = rust_xlsxwriter::Workbook::new();
        book.add_worksheet().set_name("Data").unwrap();
        book.save(path).unwrap();
    }

    fn height(index: u16, value: f64) -> RowDimension {
        RowDimension {
            index,
            height: value,
            hidden: false,
            custom_height: true,
        }
    }

    #[test]
    fn batch_precision_matches_sequential_setter_including_missing_and_duplicate_rows() {
        let scratch = scratch();
        let file = scratch.join("base.xlsx");
        input(&file);
        // Authored XML sentinels test opaque preservation, not formula answers.
        let fixtures = [
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1" hidden="1" customHeight="0"><c r="A1" t="b"><v>0</v></c><c r="B1" t="e"><v>#N/A</v></c></row><row r="3"><c r="A3"><f>1+2</f><v>0</v></c></row></sheetData></worksheet>"#,
            r#"<p:worksheet xmlns:p="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:u="urn:unknown"><p:sheetData><p:row r="1" u:keep="yes"><p:c r="A1" t="inlineStr"><p:is><p:t>Unicode 漢字</p:t></p:is></p:c></p:row><p:row r="1" u:keep="duplicate"/><p:row r="9"/></p:sheetData></p:worksheet>"#,
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
            r#"<p:worksheet xmlns:p="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:u="urn:unknown"><p:sheetData><p:row r="1" u:keep="yes"><p:c r="A1" t="inlineStr"><p:is><p:t>Unicode 漢字</p:t></p:is></p:c></p:row><p:row r="1" u:keep="duplicate"/><p:row r="3"/><p:row r="4"/><p:row r="6"/><p:row r="9"/></p:sheetData></p:worksheet>"#,
        ];
        for xml in fixtures {
            let mut actual = crate::XlsxEditor::open(&file).unwrap();
            let mut expected = crate::XlsxEditor::open(&file).unwrap();
            let part = actual.sheet("Data").unwrap().part.clone();
            actual.set_part_text(&part, xml).unwrap();
            expected.set_part_text(&part, xml).unwrap();
            let dimensions = Dimensions {
                rows: vec![
                    height(0, 22.35),
                    height(5, 33.05),
                    height(0, 13.2),
                    height(3, 28.0),
                    height(3, 10.05),
                    height(3, 0.0),
                    height(2, 409.5),
                ],
                ..Default::default()
            };
            let sequential = (|| -> Result<()> {
                for row in &dimensions.rows {
                    if row.height > 0.0 {
                        expected.set_row_height("Data", u32::from(row.index) + 1, row.height)?;
                    }
                }
                Ok(())
            })();
            let batched = dimensions.patch_precision_heights(&mut actual, "Data");
            assert_eq!(sequential.is_ok(), batched.is_ok());
            if let (Err(expected_error), Err(actual_error)) = (&sequential, &batched) {
                assert_eq!(format!("{expected_error:#}"), format!("{actual_error:#}"));
            }
            assert_eq!(
                part_text(&actual.parts, &part).unwrap(),
                part_text(&expected.parts, &part).unwrap(),
                "The complete XML, including unknown attributes, values and caches, must match"
            );
        }
        let resolved = scratch.canonicalize().unwrap();
        let parent = scratch.parent().unwrap().canonicalize().unwrap();
        assert!(resolved.starts_with(&parent) && resolved != parent);
        fs::remove_dir_all(resolved).unwrap();
    }

    #[test]
    fn batch_rejects_invalid_positive_height_without_mutating_the_part() {
        let scratch = scratch();
        let file = scratch.join("base.xlsx");
        input(&file);
        for value in [409.55, f64::INFINITY] {
            let mut editor = crate::XlsxEditor::open(&file).unwrap();
            let part = editor.sheet("Data").unwrap().part.clone();
            let before = part_text(&editor.parts, &part).unwrap();
            let dimensions = Dimensions {
                rows: vec![height(0, value)],
                ..Default::default()
            };
            assert!(dimensions
                .patch_precision_heights(&mut editor, "Data")
                .is_err());
            assert_eq!(part_text(&editor.parts, &part).unwrap(), before);
        }
        let resolved = scratch.canonicalize().unwrap();
        let parent = scratch.parent().unwrap().canonicalize().unwrap();
        assert!(resolved.starts_with(&parent) && resolved != parent);
        fs::remove_dir_all(resolved).unwrap();
    }
}
