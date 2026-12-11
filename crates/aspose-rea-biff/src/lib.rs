//! Narrow XLSX OOXML editing prototype.
//!
//! This deliberately edits selected XML package parts and copies every other
//! uncompressed ZIP member payload unchanged. It is not a full Excel object
//! model and does not calculate formulas.

std::thread_local! {
    static CONVERSION_DIAGNOSTICS_MUTED: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

// Keep the vendored diagnostics available to research callers, while the host
// can use its own logging without changing stderr for concurrent conversions.
macro_rules! eprintln {
    ($($arg:tt)*) => {
        if !crate::CONVERSION_DIAGNOSTICS_MUTED.get() {
            ::std::eprintln!($($arg)*);
        }
    };
}

pub mod biff_records;
mod calculation_lexical;
mod xls_3d_formula;
mod xls_alignment_conversion;
mod xls_array_conversion;
mod xls_border_conversion;
mod xls_calculation_conversion;
mod xls_chart_conversion;
mod xls_chart_layout;
pub mod xls_chart_source;
mod xls_chart_style;
mod xls_comment_conversion;
mod xls_comment_source;
pub mod xls_conversion;
mod xls_dimensions_conversion;
pub mod xls_drawing_grid;
pub mod xls_edit;
mod xls_fill_conversion;
mod xls_font_conversion;
mod xls_form_control_conversion;
pub mod xls_formula;
mod xls_formula_result;
mod xls_gradient_conversion;
mod xls_hyperlink_conversion;
mod xls_merge_conversion;
mod xls_number_text;
mod xls_numfmt_conversion;
mod xls_picture_conversion;
mod xls_picture_source;
mod xls_printer_conversion;
mod xls_rectangle_conversion;
mod xls_shared_conversion;
mod xls_sheet_identity;
pub mod xls_strings;
mod xls_style_conversion;
mod xls_text_conversion;
mod xls_upper_column_conversion;
mod xls_validation_conversion;
mod xls_validation_formula;
mod xls_xfext_conversion;
pub use biff_records::{BiffWorkbookLayout, SheetLayoutEntry, SheetPrintLayout};
pub use xls_3d_formula::read_qualified_criteria_formulas;
pub use xls_conversion::{convert_xls_to_xlsx, XlsConversionSummary};

/// Convert inside a host that owns standard error and structured logging.
pub fn convert_xls_to_xlsx_quiet(
    input: impl AsRef<std::path::Path>,
    output: impl AsRef<std::path::Path>,
) -> anyhow::Result<XlsConversionSummary> {
    struct RestoreDiagnostics(bool);
    impl Drop for RestoreDiagnostics {
        fn drop(&mut self) {
            CONVERSION_DIAGNOSTICS_MUTED.set(self.0);
        }
    }
    let _restore = RestoreDiagnostics(CONVERSION_DIAGNOSTICS_MUTED.replace(true));
    convert_xls_to_xlsx(input, output)
}

#[cfg(feature = "formula-calc")]
mod formula_calc;
mod formula_refs;
#[cfg(feature = "formula-calc")]
pub use formula_calc::FormulaRecalcSummary;

use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::{
    collections::{BTreeMap, BTreeSet},
    fs::{self, File},
    io::{Read, Write},
    ops::Range,
    path::{Path, PathBuf},
};
use zip::{write::SimpleFileOptions, CompressionMethod, ZipArchive, ZipWriter};

const OFFICE_REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

#[derive(Clone)]
struct Part {
    name: String,
    bytes: Vec<u8>,
    compression: CompressionMethod,
    is_dir: bool,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct SheetInfo {
    pub name: String,
    pub part: String,
    pub sheet_id: String,
}

#[derive(Clone, Debug, PartialEq)]
pub enum CellValue {
    Text(String),
    Number(String),
    Boolean(bool),
    /// One of the eight BIFF8/OOXML legacy error tokens, written with t="e".
    Error(String),
    Blank,
}

#[derive(Clone, Debug, PartialEq)]
pub struct CellRecord {
    pub formula: Option<String>,
    pub value: Option<String>,
    pub value_type: Option<String>,
}

#[derive(Clone, Debug, Default, Eq, PartialEq)]
pub struct FontPatch {
    pub bold: Option<bool>,
    /// RGB as `RRGGBB` or ARGB as `AARRGGBB`; alpha defaults to `FF`.
    pub color_argb: Option<String>,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct FillPatch {
    /// RGB as `RRGGBB` or ARGB as `AARRGGBB`; alpha defaults to `FF`.
    pub foreground_argb: String,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Margins {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

impl Default for Margins {
    fn default() -> Self {
        Self {
            left: 0.7,
            right: 0.7,
            top: 0.75,
            bottom: 0.75,
            header: 0.3,
            footer: 0.3,
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct PrintSettings {
    pub landscape: bool,
    pub fit_to_width: Option<u16>,
    pub fit_to_height: Option<u16>,
    pub scale_percent: Option<u16>,
    pub center_horizontally: bool,
    pub center_vertically: bool,
    pub print_area: Option<String>,
    pub title_rows: Option<String>,
    pub title_columns: Option<String>,
    pub header: Option<String>,
    pub footer: Option<String>,
    pub margins: Margins,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
struct CellCoord {
    row: u32,
    col: u32,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum DeletionAxis {
    Rows,
    Columns,
}

impl CellCoord {
    fn parse(input: &str) -> Result<Self> {
        let value = input.trim().replace('$', "");
        let split = value
            .find(|ch: char| !ch.is_ascii_alphabetic())
            .context("cell reference must be A1-style")?;
        let (letters, digits) = value.split_at(split);
        ensure!(
            !letters.is_empty() && !digits.is_empty(),
            "invalid A1 reference {input:?}"
        );
        ensure!(
            digits.bytes().all(|b| b.is_ascii_digit()),
            "invalid A1 reference {input:?}"
        );
        let mut col = 0u32;
        for byte in letters.bytes() {
            ensure!(byte.is_ascii_alphabetic(), "invalid A1 reference {input:?}");
            col = col
                .checked_mul(26)
                .and_then(|v| v.checked_add(u32::from(byte.to_ascii_uppercase() - b'A' + 1)))
                .context("column reference is too large")?;
        }
        let row: u32 = digits.parse().context("invalid A1 row number")?;
        ensure!(
            (1..=1_048_576).contains(&row),
            "row outside XLSX limits: {row}"
        );
        ensure!(
            (1..=16_384).contains(&col),
            "column outside XLSX limits: {col}"
        );
        Ok(Self { row, col })
    }

    fn column_name(mut col: u32) -> String {
        let mut chars = Vec::new();
        while col > 0 {
            let rem = (col - 1) % 26;
            chars.push(char::from(b'A' + rem as u8));
            col = (col - 1) / 26;
        }
        chars.iter().rev().collect()
    }

    fn reference(self) -> String {
        format!("{}{}", Self::column_name(self.col), self.row)
    }
}

/// Parse and canonicalize one in-bounds XLSX A1 cell reference.
pub fn normalize_cell_reference(input: &str) -> Result<String> {
    Ok(CellCoord::parse(input)?.reference())
}

pub struct XlsxEditor {
    source: PathBuf,
    parts: Vec<Part>,
    workbook_part: String,
    styles_part: Option<String>,
    shared_strings_part: Option<String>,
    sheets: Vec<SheetInfo>,
    dimension_bounds: BTreeMap<String, (CellCoord, CellCoord)>,
}

impl XlsxEditor {
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        Self::open_package(path.as_ref(), None)
    }

    fn open_generated(path: &Path, worksheet_names: &[String]) -> Result<Self> {
        let mut editor = Self::open_package(path, Some(worksheet_names))?;
        editor.rewrite_cr_defined_name_refs(false)?;
        Ok(editor)
    }

    fn open_package(path: &Path, generated_names: Option<&[String]>) -> Result<Self> {
        let source = path.to_path_buf();
        ensure!(
            source
                .extension()
                .and_then(|ext| ext.to_str())
                .is_some_and(|ext| ext.eq_ignore_ascii_case("xlsx")),
            "research prototype accepts .xlsx only"
        );
        let file = File::open(&source).with_context(|| format!("open {}", source.display()))?;
        let mut archive = ZipArchive::new(file).context("open OOXML ZIP package")?;
        let mut parts = Vec::with_capacity(archive.len());
        let mut seen = BTreeSet::new();
        for index in 0..archive.len() {
            let mut entry = archive
                .by_index(index)
                .context("read ZIP directory entry")?;
            let name = entry.name().to_owned();
            ensure!(seen.insert(name.clone()), "duplicate ZIP entry {name:?}");
            validate_package_path(&name)?;
            let compression = entry.compression();
            let is_dir = entry.is_dir();
            let mut bytes = Vec::with_capacity(entry.size() as usize);
            entry
                .read_to_end(&mut bytes)
                .with_context(|| format!("read package part {name}"))?;
            parts.push(Part {
                name,
                bytes,
                compression,
                is_dir,
            });
        }
        drop(archive);

        let root_rels = part_text(&parts, "_rels/.rels")?;
        let root_doc = Document::parse(&root_rels).context("parse package relationships")?;
        let workbook_target = root_doc
            .descendants()
            .find(|node| {
                node.is_element()
                    && node.tag_name().name() == "Relationship"
                    && node
                        .attribute("Type")
                        .is_some_and(|t| t.ends_with("/officeDocument"))
            })
            .and_then(|node| node.attribute("Target"))
            .context("package has no officeDocument relationship")?;
        let workbook_part = resolve_part_target("", workbook_target)?;
        let workbook_xml = part_text(&parts, &workbook_part)?;
        let workbook_doc = Document::parse(&workbook_xml).context("parse workbook.xml")?;
        let rels_part = relationships_part_path(&workbook_part);
        let rels_xml = part_text(&parts, &rels_part)?;
        let rels_doc = Document::parse(&rels_xml).context("parse workbook relationships")?;
        let mut by_id = BTreeMap::new();
        let mut styles_part = None;
        let mut shared_strings_part = None;
        for rel in rels_doc
            .descendants()
            .filter(|node| node.is_element() && node.tag_name().name() == "Relationship")
        {
            let (Some(id), Some(target), Some(kind)) = (
                rel.attribute("Id"),
                rel.attribute("Target"),
                rel.attribute("Type"),
            ) else {
                continue;
            };
            if kind.ends_with("/worksheet") {
                by_id.insert(id.to_owned(), resolve_part_target(&workbook_part, target)?);
            } else if kind.ends_with("/styles") {
                styles_part = Some(resolve_part_target(&workbook_part, target)?);
            } else if kind.ends_with("/sharedStrings") {
                shared_strings_part = Some(resolve_part_target(&workbook_part, target)?);
            }
        }
        let mut sheets = Vec::new();
        let mut names = BTreeSet::new();
        for sheet in workbook_doc
            .descendants()
            .filter(|node| node.is_element() && node.tag_name().name() == "sheet")
        {
            let parsed_name = sheet.attribute("name").context("sheet has no name")?;
            let relation_id = sheet
                .attributes()
                .find(|attr| attr.name() == "id" && attr.namespace() == Some(OFFICE_REL_NS))
                .map(|attr| attr.value())
                .context("sheet has no relationship id")?;
            let part = by_id
                .get(relation_id)
                .with_context(|| format!("unresolved worksheet relationship {relation_id}"))?
                .clone();
            let sheet_id = sheet.attribute("sheetId").unwrap_or("0").to_owned();
            let name = if let Some(generated_names) = generated_names {
                let index = sheets.len() + 1;
                let name = generated_names
                    .get(index - 1)
                    .context("generated package has an extra worksheet")?;
                // The pinned writer emits worksheet parts in insertion order.
                // XML attribute parsing folds its literal TAB and CR to spaces.
                ensure!(
                    sheet_id == index.to_string()
                        && relation_id == format!("rId{index}")
                        && part == format!("xl/worksheets/sheet{index}.xml")
                        && parsed_name == name.replace(['\t', '\r'], " "),
                    "generated worksheet {index} does not match source identity {name:?}"
                );
                name.clone()
            } else {
                parsed_name.to_owned()
            };
            ensure!(
                names.insert(name.clone()),
                "duplicate worksheet name {name:?}"
            );
            sheets.push(SheetInfo {
                name,
                part,
                sheet_id,
            });
        }
        if let Some(generated_names) = generated_names {
            ensure!(
                sheets.len() == generated_names.len(),
                "generated package is missing worksheets"
            );
        }
        ensure!(!sheets.is_empty(), "workbook has no worksheets");
        Ok(Self {
            source,
            parts,
            workbook_part,
            styles_part,
            shared_strings_part,
            sheets,
            dimension_bounds: BTreeMap::new(),
        })
    }

    pub fn sheets(&self) -> &[SheetInfo] {
        &self.sheets
    }

    pub fn read_cell(&self, sheet_name: &str, reference: &str) -> Result<Option<CellRecord>> {
        let sheet = self.sheet(sheet_name)?;
        let coord = CellCoord::parse(reference)?;
        let xml = part_text(&self.parts, &sheet.part)?;
        let document = Document::parse(&xml).context("parse worksheet XML")?;
        let cell = document.descendants().find(|node| {
            node.is_element()
                && node.tag_name().name() == "c"
                && node
                    .attribute("r")
                    .is_some_and(|r| CellCoord::parse(r).is_ok_and(|v| v == coord))
        });
        let Some(cell) = cell else { return Ok(None) };
        let formula = cell
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "f")
            .map(|n| n.text().unwrap_or_default().to_owned());
        let stored_value = cell
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "v")
            .map(|n| n.text().unwrap_or_default().to_owned());
        let value = match cell.attribute("t") {
            Some("inlineStr") => Some(
                cell.descendants()
                    .filter(|node| node.is_element() && node.tag_name().name() == "t")
                    .filter_map(|node| node.text())
                    .collect::<String>(),
            ),
            Some("s") => {
                let Some(index) = stored_value
                    .as_deref()
                    .and_then(|v| v.parse::<usize>().ok())
                else {
                    return Ok(Some(CellRecord {
                        formula,
                        value: stored_value,
                        value_type: cell.attribute("t").map(str::to_owned),
                    }));
                };
                let Some(part) = &self.shared_strings_part else {
                    return Ok(Some(CellRecord {
                        formula,
                        value: stored_value,
                        value_type: cell.attribute("t").map(str::to_owned),
                    }));
                };
                let strings_xml = part_text(&self.parts, part)?;
                let strings_doc =
                    Document::parse(&strings_xml).context("parse sharedStrings.xml")?;
                let item = strings_doc
                    .root_element()
                    .children()
                    .filter(|node| node.is_element() && node.tag_name().name() == "si")
                    .nth(index);
                item.map(|item| {
                    item.descendants()
                        .filter(|node| node.is_element() && node.tag_name().name() == "t")
                        .filter_map(|node| node.text())
                        .collect::<String>()
                })
            }
            _ => stored_value,
        };
        Ok(Some(CellRecord {
            formula,
            value,
            value_type: cell.attribute("t").map(str::to_owned),
        }))
    }

    /// Append a row after the last stored row, cell, or merged range.
    ///
    /// This writes literal values using the existing ordered cell insertion
    /// path. It does not copy styles or adjust formula references.
    pub fn append_row(&mut self, sheet_name: &str, values: &[CellValue]) -> Result<u32> {
        ensure!(!values.is_empty(), "cannot append an empty row");
        ensure!(
            values.len() <= 16_384,
            "appended row exceeds the XLSX column limit"
        );
        for value in values {
            if let CellValue::Error(error) = value {
                validate_error_token(error)?;
            }
            if let CellValue::Number(number) = value {
                ensure!(
                    number.parse::<f64>().is_ok_and(f64::is_finite),
                    "invalid numeric value {number:?}"
                );
            }
        }

        let sheet = self.sheet(sheet_name)?.clone();
        let xml = part_text(&self.parts, &sheet.part)?;
        let document = Document::parse(&xml).context("parse worksheet before appending row")?;
        let mut last_row = 0u32;

        for row in document
            .descendants()
            .filter(|node| node.is_element() && node.tag_name().name() == "row")
        {
            if let Some(reference) = row.attribute("r") {
                let row_number = reference
                    .parse::<u32>()
                    .with_context(|| format!("invalid worksheet row number {reference:?}"))?;
                ensure!(
                    (1..=1_048_576).contains(&row_number),
                    "worksheet row outside XLSX limits: {row_number}"
                );
                last_row = last_row.max(row_number);
            }
        }

        for cell in document
            .descendants()
            .filter(|node| node.is_element() && node.tag_name().name() == "c")
        {
            let reference = cell
                .attribute("r")
                .context("worksheet cell has no reference")?;
            last_row = last_row.max(CellCoord::parse(reference)?.row);
        }

        for merged in document
            .descendants()
            .filter(|node| node.is_element() && node.tag_name().name() == "mergeCell")
        {
            let reference = merged
                .attribute("ref")
                .context("merged cell range has no ref attribute")?;
            let (_, end) = parse_cell_range(reference)
                .with_context(|| format!("invalid merged cell range {reference:?}"))?;
            last_row = last_row.max(end.row);
        }

        let row = last_row
            .checked_add(1)
            .context("worksheet already reaches the XLSX row limit")?;
        ensure!(
            row <= 1_048_576,
            "worksheet already reaches the XLSX row limit"
        );

        for (index, value) in values.iter().enumerate() {
            let coord = CellCoord {
                row,
                col: index as u32 + 1,
            };
            self.set_cell_value(sheet_name, &coord.reference(), value.clone())?;
        }
        Ok(row)
    }

    /// Delete one or more rows and update supported A1 formula references.
    ///
    /// Formula cached values are cleared and the workbook is flagged for a full
    /// calculation on open. Shared/array formulas and unsupported package
    /// references are refused before the in-memory package is changed.
    /// `first_row` is one-based.
    pub fn delete_rows(&mut self, sheet_name: &str, first_row: u32, count: u32) -> Result<()> {
        self.delete_axis(sheet_name, DeletionAxis::Rows, first_row, count)
    }

    /// Delete one or more columns and update supported A1 formula references.
    ///
    /// Formula cached values are cleared and the workbook is flagged for a full
    /// calculation on open. Shared/array formulas and unsupported package
    /// references are refused before the in-memory package is changed.
    /// `first_column` is one-based (`A=1`, `B=2`, ...).
    pub fn delete_columns(
        &mut self,
        sheet_name: &str,
        first_column: u32,
        count: u32,
    ) -> Result<()> {
        self.delete_axis(sheet_name, DeletionAxis::Columns, first_column, count)
    }

    fn delete_axis(
        &mut self,
        sheet_name: &str,
        axis: DeletionAxis,
        first: u32,
        count: u32,
    ) -> Result<()> {
        let limit = match axis {
            DeletionAxis::Rows => 1_048_576,
            DeletionAxis::Columns => 16_384,
        };
        let (first, last) = validate_deletion_interval(first, count, limit)?;
        let sheet = self.sheet(sheet_name)?.clone();
        self.ensure_deletion_supported()?;

        let mut changed_parts = Vec::new();
        let mut workbook_xml = part_text(&self.parts, &self.workbook_part)?;
        workbook_xml = rewrite_defined_name_references(
            &workbook_xml,
            &self.sheets,
            &sheet.name,
            axis,
            first,
            last,
        )?;

        let mut formula_count = 0usize;
        for worksheet in &self.sheets {
            let xml = part_text(&self.parts, &worksheet.part)?;
            let (rewritten, count) = rewrite_worksheet_formula_references(
                &xml,
                &worksheet.name,
                &sheet.name,
                axis,
                first,
                last,
            )
            .with_context(|| format!("update formulas in worksheet {:?}", worksheet.name))?;
            formula_count += count;
            let rewritten = if worksheet.part == sheet.part {
                delete_axis_from_worksheet(&rewritten, axis, first, last)?
            } else {
                rewritten
            };
            if worksheet.part == sheet.part || rewritten != xml {
                changed_parts.push((worksheet.part.clone(), rewritten));
            }
        }

        if formula_count != 0 {
            workbook_xml = upsert_root_child(
                &workbook_xml,
                "calcPr",
                &BTreeMap::from([
                    ("calcMode".to_owned(), "auto".to_owned()),
                    ("fullCalcOnLoad".to_owned(), "1".to_owned()),
                    ("forceFullCalc".to_owned(), "1".to_owned()),
                ]),
                &BTreeSet::new(),
                "",
                workbook_order(),
            )?;
        }
        if workbook_xml != part_text(&self.parts, &self.workbook_part)? {
            changed_parts.push((self.workbook_part.clone(), workbook_xml));
        }

        // Validate every package target before the first mutation. All XML
        // transforms above are computed from immutable source parts.
        for (part, _) in &changed_parts {
            ensure!(
                self.parts.iter().any(|item| &item.name == part),
                "package part {part:?} disappeared during deletion preflight"
            );
        }
        for (name, text) in changed_parts {
            let part = self
                .parts
                .iter_mut()
                .find(|item| item.name == name)
                .unwrap();
            part.bytes = text.into_bytes();
        }
        self.dimension_bounds.remove(&sheet.part);
        Ok(())
    }

    fn ensure_deletion_supported(&self) -> Result<()> {
        ensure!(
            !self.parts.iter().any(|part| {
                part.name
                    .rsplit('/')
                    .next()
                    .is_some_and(|name| name.eq_ignore_ascii_case("calcChain.xml"))
            }),
            "row/column deletion is unsupported while a calculation chain exists"
        );

        for sheet in &self.sheets {
            let xml = part_text(&self.parts, &sheet.part)?;
            let document = Document::parse(&xml)
                .with_context(|| format!("parse worksheet {:?} before deletion", sheet.name))?;
            // A second worksheet may contain a chart, hyperlink, or other
            // reference into the edited sheet. Since this prototype doesn't
            // rewrite those cross-sheet references, keep the supported
            // workbook shape deliberately conservative.
            ensure_safe_deletion_worksheet(document.root_element())?;
        }
        Ok(())
    }

    pub fn set_cell_value(
        &mut self,
        sheet_name: &str,
        reference: &str,
        value: CellValue,
    ) -> Result<()> {
        let sheet = self.sheet(sheet_name)?.clone();
        let coord = CellCoord::parse(reference)?;
        let xml = part_text(&self.parts, &sheet.part)?;
        let xml = set_cell_markup(&xml, coord, |old, prefix| {
            let (markup, attributes) = match &value {
                CellValue::Text(text) => (
                    format!(
                        "<{prefix}is><{prefix}t>{}</{prefix}t></{prefix}is>",
                        escape_text(text)
                    ),
                    BTreeMap::from([("t".to_owned(), "inlineStr".to_owned())]),
                ),
                CellValue::Number(number) => {
                    ensure!(
                        number.parse::<f64>().is_ok_and(f64::is_finite),
                        "invalid numeric value {number:?}"
                    );
                    (
                        format!("<{prefix}v>{}</{prefix}v>", escape_text(number)),
                        BTreeMap::new(),
                    )
                }
                CellValue::Boolean(boolean) => (
                    format!(
                        "<{prefix}v>{}</{prefix}v>",
                        if *boolean { "1" } else { "0" }
                    ),
                    BTreeMap::from([("t".to_owned(), "b".to_owned())]),
                ),
                CellValue::Error(error) => {
                    validate_error_token(error)?;
                    (
                        format!("<{prefix}v>{}</{prefix}v>", escape_text(error)),
                        BTreeMap::from([("t".to_owned(), "e".to_owned())]),
                    )
                }
                CellValue::Blank => (String::new(), BTreeMap::new()),
            };
            let mut updates = attributes;
            if !matches!(
                &value,
                CellValue::Text(_) | CellValue::Boolean(_) | CellValue::Error(_)
            ) {
                updates.insert("t".to_owned(), String::new());
            }
            replace_or_create_cell(old, coord, &markup, &updates, &prefix)
        })?;
        self.update_dimension(&sheet.part, &xml, coord)
    }

    pub fn set_cell_formula(
        &mut self,
        sheet_name: &str,
        reference: &str,
        formula: &str,
    ) -> Result<()> {
        let sheet = self.sheet(sheet_name)?.clone();
        let coord = CellCoord::parse(reference)?;
        let formula = formula.strip_prefix('=').unwrap_or(formula);
        ensure!(!formula.trim().is_empty(), "formula cannot be empty");
        let xml = part_text(&self.parts, &sheet.part)?;
        let doc = Document::parse(&xml).context("parse worksheet before formula change")?;
        if let Some(cell) = find_cell(&doc, coord) {
            if let Some(existing) = cell
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "f")
            {
                if existing.attribute("t").is_some_and(|t| t != "normal") {
                    bail!("shared, array, and data-table formulas are unsupported for direct replacement");
                }
            }
        }
        let xml = set_cell_markup(&xml, coord, |old, prefix| {
            let markup = format!(
                "<{prefix}f>{}</{prefix}f><{prefix}v/>",
                escape_text(formula)
            );
            replace_or_create_cell(
                old,
                coord,
                &markup,
                &BTreeMap::from([("t".to_owned(), String::new())]),
                &prefix,
            )
        })?;
        self.update_dimension(&sheet.part, &xml, coord)?;
        self.request_full_recalculation()
    }

    /// Change a normal formula's explicitly typed cache without changing the
    /// formula, style, or recalculation settings. Text is never type-inferred.
    pub fn set_formula_cache(
        &mut self,
        sheet_name: &str,
        reference: &str,
        value: CellValue,
    ) -> Result<()> {
        let sheet = self.sheet(sheet_name)?.clone();
        let coord = CellCoord::parse(reference)?;
        let xml = part_text(&self.parts, &sheet.part)?;
        let doc = Document::parse(&xml).context("parse formula cache worksheet")?;
        let cell = find_cell(&doc, coord).context("formula cache target cell missing")?;
        let formula = cell
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "f")
            .context("cache target has no formula")?;
        ensure!(
            formula.attribute("t").is_none_or(|t| t == "normal"),
            "shared/array/data-table cache replacement requires separate evidence"
        );
        let cached: Vec<_> = cell
            .children()
            .filter(|n| n.is_element() && n.tag_name().name() == "v")
            .collect();
        ensure!(cached.len() <= 1, "duplicate formula cache values");
        let prefix = element_prefix(&xml, cell)?;
        let prefix = if prefix.is_empty() {
            String::new()
        } else {
            format!("{prefix}:")
        };
        let (kind, value) = match value {
            CellValue::Text(text) => (Some("str"), Some(text)),
            CellValue::Number(number) => {
                ensure!(
                    number.parse::<f64>().is_ok_and(f64::is_finite),
                    "invalid numeric cache"
                );
                (None, Some(number))
            }
            CellValue::Boolean(v) => (Some("b"), Some(if v { "1" } else { "0" }.to_owned())),
            CellValue::Error(error) => {
                validate_error_token(&error)?;
                (Some("e"), Some(error))
            }
            CellValue::Blank => (None, None),
        };
        let markup = value
            .map(|v| formula_cache_value_markup(&prefix, &v, kind))
            .unwrap_or_default();
        let inner_start = start_tag_end(&xml, cell.range().start)?;
        let inner = element_inner(&xml, cell)?;
        let range = cached
            .first()
            .map(|v| (v.range().start - inner_start)..(v.range().end - inner_start))
            .unwrap_or_else(|| {
                let at = formula.range().end - inner_start;
                at..at
            });
        let inner = replace_range(&inner, range, &markup);
        let updates = kind
            .map(|k| BTreeMap::from([("t".into(), k.into())]))
            .unwrap_or_default();
        let removes = if kind.is_none() {
            BTreeSet::from(["t".into()])
        } else {
            BTreeSet::new()
        };
        let xml = replace_node(&xml, cell, &inner, &updates, &removes)?;
        self.set_part_text(&sheet.part, &xml)
    }

    /// Set the date epoch without offsetting serial values or changing other
    /// workbook properties. False uses the default 1900 system.
    pub fn set_date_system_1904(&mut self, enabled: bool) -> Result<()> {
        let part = self.workbook_part.clone();
        let xml = part_text(&self.parts, &part)?;
        let document = Document::parse(&xml).context("parse date-system workbook properties")?;
        let existing = document.root_element().children().find(|n| {
            n.is_element()
                && n.tag_name().name() == "workbookPr"
                && n.tag_name().namespace() == document.root_element().tag_name().namespace()
        });
        if !enabled && existing.is_none() {
            return Ok(());
        }
        let inner = existing
            .map(|n| element_inner(&xml, n))
            .transpose()?
            .unwrap_or_default();
        let updates = if enabled {
            BTreeMap::from([("date1904".to_owned(), "1".to_owned())])
        } else {
            BTreeMap::new()
        };
        let removes = if enabled {
            BTreeSet::new()
        } else {
            BTreeSet::from(["date1904".to_owned()])
        };
        let xml = upsert_root_child(
            &xml,
            "workbookPr",
            &updates,
            &removes,
            &inner,
            workbook_order(),
        )?;
        self.set_part_text(&part, &xml)
    }

    /// Align workbook-level defaults observed in Aspose.Cells .NET 26.10.0.0
    /// XLS-to-XLSX output while retaining unrelated workbook metadata.
    pub(crate) fn align_aspose_conversion_metadata(&mut self) -> Result<()> {
        let part = self.workbook_part.clone();
        let xml = part_text(&self.parts, &part)?;
        let xml = align_aspose_conversion_workbook_xml(&xml)?;
        self.set_part_text(&part, &xml)
    }

    pub fn set_cell_font(
        &mut self,
        sheet_name: &str,
        reference: &str,
        patch: &FontPatch,
    ) -> Result<()> {
        ensure!(
            patch.bold.is_some() || patch.color_argb.is_some(),
            "font patch has no fields"
        );
        self.patch_cell_style(sheet_name, reference, Some(patch), None)
    }

    pub fn set_cell_fill(
        &mut self,
        sheet_name: &str,
        reference: &str,
        patch: &FillPatch,
    ) -> Result<()> {
        normalize_argb(&patch.foreground_argb)?;
        self.patch_cell_style(sheet_name, reference, None, Some(patch))
    }

    fn patch_cell_style(
        &mut self,
        sheet_name: &str,
        reference: &str,
        font_patch: Option<&FontPatch>,
        fill_patch: Option<&FillPatch>,
    ) -> Result<()> {
        let sheet = self.sheet(sheet_name)?.clone();
        let coord = CellCoord::parse(reference)?;
        let existing_style_id = {
            let worksheet_xml = part_text(&self.parts, &sheet.part)?;
            let worksheet_doc =
                Document::parse(&worksheet_xml).context("parse worksheet before style change")?;
            ensure_editable_merge_target(worksheet_doc.root_element(), coord)?;
            find_cell(&worksheet_doc, coord)
                .map(|cell| {
                    cell.attribute("s")
                        .unwrap_or("0")
                        .parse::<usize>()
                        .context("invalid cell style id")
                })
                .transpose()?
        };
        let style_id = if let Some(style_id) = existing_style_id {
            style_id
        } else {
            self.set_cell_value(sheet_name, reference, CellValue::Blank)?;
            0
        };
        let styles_part = self
            .styles_part
            .clone()
            .context("workbook has no styles relationship")?;
        let mut styles_xml = part_text(&self.parts, &styles_part)?;
        let (root_prefix, namespace, source_font, base_xf_markup, mut font_id, mut fill_id) = {
            let styles_doc = Document::parse(&styles_xml).context("parse styles.xml")?;
            let root = styles_doc.root_element();
            let root_prefix = element_prefix(&styles_xml, root)?;
            let namespace = root.tag_name().namespace().unwrap_or(MAIN_NS).to_owned();
            let fonts = direct_child(root, "fonts").context("styles.xml has no fonts table")?;
            let fills = direct_child(root, "fills").context("styles.xml has no fills table")?;
            let cell_xfs =
                direct_child(root, "cellXfs").context("styles.xml has no cellXfs table")?;
            let xfs: Vec<Node<'_, '_>> = cell_xfs
                .children()
                .filter(|n| n.is_element() && n.tag_name().name() == "xf")
                .collect();
            let base_xf = xfs
                .get(style_id)
                .context("cell style id exceeds cellXfs table")?;
            let font_id: usize = base_xf
                .attribute("fontId")
                .unwrap_or("0")
                .parse()
                .context("invalid fontId")?;
            let fill_id: usize = base_xf
                .attribute("fillId")
                .unwrap_or("0")
                .parse()
                .context("invalid fillId")?;
            let fonts: Vec<Node<'_, '_>> = fonts
                .children()
                .filter(|n| n.is_element() && n.tag_name().name() == "font")
                .collect();
            let fills: Vec<Node<'_, '_>> = fills
                .children()
                .filter(|n| n.is_element() && n.tag_name().name() == "fill")
                .collect();
            let base_font = fonts.get(font_id).context("fontId exceeds fonts table")?;
            let _base_fill = fills.get(fill_id).context("fillId exceeds fills table")?;
            (
                root_prefix,
                namespace,
                styles_xml[base_font.range()].to_owned(),
                styles_xml[base_xf.range()].to_owned(),
                font_id,
                fill_id,
            )
        };

        if let Some(patch) = font_patch {
            let patched = patch_font_fragment(&source_font, &root_prefix, &namespace, patch)?;
            styles_xml = append_style_entry(&styles_xml, "fonts", "font", &patched)?;
        }
        if let Some(patch) = fill_patch {
            let color = normalize_argb(&patch.foreground_argb)?;
            let q = |name: &str| {
                if root_prefix.is_empty() {
                    name.to_owned()
                } else {
                    format!("{root_prefix}:{name}")
                }
            };
            let fill = format!(
                "<{}><{} patternType=\"solid\"><{} rgb=\"{}\"/><{}/></{}></{}>",
                q("fill"),
                q("patternFill"),
                q("fgColor"),
                color,
                q("bgColor"),
                q("patternFill"),
                q("fill")
            );
            styles_xml = append_style_entry(&styles_xml, "fills", "fill", &fill)?;
        }

        if font_patch.is_some() {
            font_id = count_children(&styles_xml, "fonts", "font")? - 1;
        }
        if fill_patch.is_some() {
            fill_id = count_children(&styles_xml, "fills", "fill")? - 1;
        }
        let mut xf_attrs = BTreeMap::from([
            ("fontId".to_owned(), font_id.to_string()),
            ("fillId".to_owned(), fill_id.to_string()),
        ]);
        if font_patch.is_some() {
            xf_attrs.insert("applyFont".to_owned(), "1".to_owned());
        }
        if fill_patch.is_some() {
            xf_attrs.insert("applyFill".to_owned(), "1".to_owned());
        }
        let new_xf = replace_markup(&base_xf_markup, "", &xf_attrs, &BTreeSet::new())?;
        styles_xml = append_style_entry(&styles_xml, "cellXfs", "xf", &new_xf)?;
        let style_index = count_children(&styles_xml, "cellXfs", "xf")? - 1;
        self.set_part_text(&styles_part, &styles_xml)?;

        let mut sheet_xml = part_text(&self.parts, &sheet.part)?;
        let sheet_doc =
            Document::parse(&sheet_xml).context("parse worksheet while assigning style")?;
        let cell = find_cell(&sheet_doc, coord).context("styled cell disappeared")?;
        let inner = element_inner(&sheet_xml, cell)?;
        sheet_xml = replace_node(
            &sheet_xml,
            cell,
            &inner,
            &BTreeMap::from([("s".to_owned(), style_index.to_string())]),
            &BTreeSet::new(),
        )?;
        self.set_part_text(&sheet.part, &sheet_xml)
    }

    pub fn set_column_width(&mut self, sheet_name: &str, column: u32, width: f64) -> Result<()> {
        let sheet = self.sheet(sheet_name)?.clone();
        let xml = part_text(&self.parts, &sheet.part)?;
        let xml = Self::set_column_width_xml(&xml, column, width)?;
        self.set_part_text(&sheet.part, &xml)
    }

    fn set_column_width_xml(xml: &str, column: u32, width: f64) -> Result<String> {
        ensure!((1..=16_384).contains(&column), "column outside XLSX limits");
        ensure!(
            width.is_finite() && (0.0..=255.0).contains(&width),
            "invalid column width"
        );
        let doc = Document::parse(xml).context("parse worksheet XML")?;
        let root = doc.root_element();
        let prefix = element_prefix(xml, root)?;
        let cols = root
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "cols");
        let patched = if let Some(cols) = cols {
            if let Some(col) = cols.children().find(|n| {
                n.is_element()
                    && n.tag_name().name() == "col"
                    && n.attribute("min")
                        .and_then(|x| x.parse::<u32>().ok())
                        .is_some_and(|min| min <= column)
                    && n.attribute("max")
                        .and_then(|x| x.parse::<u32>().ok())
                        .is_some_and(|max| max >= column)
            }) {
                replace_node(
                    xml,
                    col,
                    "",
                    &BTreeMap::from([
                        ("width".to_owned(), format_number(width)),
                        ("customWidth".to_owned(), "1".to_owned()),
                    ]),
                    &BTreeSet::new(),
                )?
            } else {
                let child = format!("<{prefix}col min=\"{column}\" max=\"{column}\" width=\"{}\" customWidth=\"1\"/>", format_number(width));
                insert_child_ordered(xml, "cols", &child, Some("sheetData"), &["col"])?
            }
        } else {
            let child = format!("<{prefix}cols><{prefix}col min=\"{column}\" max=\"{column}\" width=\"{}\" customWidth=\"1\"/></{prefix}cols>", format_number(width));
            insert_root_child_before(xml, &child, "sheetData")?
        };
        Ok(patched)
    }

    pub fn set_row_height(&mut self, sheet_name: &str, row: u32, height: f64) -> Result<()> {
        ensure!((1..=1_048_576).contains(&row), "row outside XLSX limits");
        ensure!(
            height.is_finite() && (0.0..=409.5).contains(&height),
            "invalid row height"
        );
        let sheet = self.sheet(sheet_name)?.clone();
        let coord = CellCoord { row, col: 1 };
        let xml = part_text(&self.parts, &sheet.part)?;
        let xml = set_row_height_xml(&xml, coord, height)?;
        self.set_part_text(&sheet.part, &xml)
    }

    /// Upserts one attribute on the worksheet's `<pageSetup>` element. Used by
    /// the BIFF converter for `firstPageNumber`, which rust_xlsxwriter 0.101
    /// stores internally but never serializes.
    pub fn set_page_setup_attribute(
        &mut self,
        sheet_name: &str,
        attribute: &str,
        value: &str,
    ) -> Result<()> {
        let sheet = self.sheet(sheet_name)?.clone();
        let xml = part_text(&self.parts, &sheet.part)?;
        let attributes = BTreeMap::from([(attribute.to_owned(), value.to_owned())]);
        let xml = upsert_root_child(
            &xml,
            "pageSetup",
            &attributes,
            &BTreeSet::new(),
            "",
            sheet_order(),
        )?;
        self.set_part_text(&sheet.part, &xml)
    }

    pub fn set_print_settings(&mut self, sheet_name: &str, settings: &PrintSettings) -> Result<()> {
        ensure!(
            !(settings.scale_percent.is_some()
                && (settings.fit_to_width.is_some() || settings.fit_to_height.is_some())),
            "scale percent and fit-to-page cannot be selected together"
        );
        let sheet_index = self
            .sheets
            .iter()
            .position(|s| s.name == sheet_name)
            .with_context(|| format!("worksheet {sheet_name:?} not found"))?;
        let sheet = self.sheets[sheet_index].clone();
        let mut xml = part_text(&self.parts, &sheet.part)?;
        let mut page_setup = BTreeMap::from([
            ("paperSize".to_owned(), "9".to_owned()),
            (
                "orientation".to_owned(),
                if settings.landscape {
                    "landscape"
                } else {
                    "portrait"
                }
                .to_owned(),
            ),
        ]);
        let mut remove = BTreeSet::new();
        if let Some(width) = settings.fit_to_width {
            page_setup.insert("fitToWidth".to_owned(), width.to_string());
        } else {
            remove.insert("fitToWidth".to_owned());
        }
        if let Some(height) = settings.fit_to_height {
            page_setup.insert("fitToHeight".to_owned(), height.to_string());
        } else {
            remove.insert("fitToHeight".to_owned());
        }
        if let Some(scale) = settings.scale_percent {
            ensure!(
                (10..=400).contains(&scale),
                "scale percent outside Excel's supported range"
            );
            page_setup.insert("scale".to_owned(), scale.to_string());
        } else {
            remove.insert("scale".to_owned());
        }
        xml = upsert_root_child(&xml, "pageSetup", &page_setup, &remove, "", sheet_order())?;
        let page_flags = BTreeMap::from([(
            "fitToPage".to_owned(),
            if settings.fit_to_width.is_some() || settings.fit_to_height.is_some() {
                "1"
            } else {
                "0"
            }
            .to_owned(),
        )]);
        let xml = upsert_nested_child(
            &xml,
            "sheetPr",
            "pageSetUpPr",
            &page_flags,
            &BTreeSet::new(),
            "",
            sheet_order(),
        )?;
        let mut xml = xml;
        let margins = settings.margins;
        for value in [
            margins.left,
            margins.right,
            margins.top,
            margins.bottom,
            margins.header,
            margins.footer,
        ] {
            ensure!(
                value.is_finite() && value >= 0.0,
                "margins must be finite and nonnegative"
            );
        }
        let margin_attrs = BTreeMap::from([
            ("left".to_owned(), format_number(margins.left)),
            ("right".to_owned(), format_number(margins.right)),
            ("top".to_owned(), format_number(margins.top)),
            ("bottom".to_owned(), format_number(margins.bottom)),
            ("header".to_owned(), format_number(margins.header)),
            ("footer".to_owned(), format_number(margins.footer)),
        ]);
        xml = upsert_root_child(
            &xml,
            "pageMargins",
            &margin_attrs,
            &BTreeSet::new(),
            "",
            sheet_order(),
        )?;
        let print_options = BTreeMap::from([
            (
                "horizontalCentered".to_owned(),
                if settings.center_horizontally {
                    "1"
                } else {
                    "0"
                }
                .to_owned(),
            ),
            (
                "verticalCentered".to_owned(),
                if settings.center_vertically { "1" } else { "0" }.to_owned(),
            ),
        ]);
        xml = upsert_root_child(
            &xml,
            "printOptions",
            &print_options,
            &BTreeSet::new(),
            "",
            sheet_order(),
        )?;
        if settings.header.is_some() || settings.footer.is_some() {
            let document = Document::parse(&xml).context("parse worksheet header/footer")?;
            let root = document.root_element();
            let existing_header_footer = root
                .children()
                .find(|node| node.is_element() && node.tag_name().name() == "headerFooter");
            let preserved_inner = match existing_header_footer {
                Some(node) => element_inner(&xml, node)?,
                None => String::new(),
            };
            xml = upsert_root_child(
                &xml,
                "headerFooter",
                &BTreeMap::new(),
                &BTreeSet::new(),
                &preserved_inner,
                sheet_order(),
            )?;
            if let Some(header) = &settings.header {
                xml = upsert_nested_text_child(
                    &xml,
                    "headerFooter",
                    "oddHeader",
                    &center_header_footer(header),
                )?;
            }
            if let Some(footer) = &settings.footer {
                xml = upsert_nested_text_child(
                    &xml,
                    "headerFooter",
                    "oddFooter",
                    &center_header_footer(footer),
                )?;
            }
        }
        self.set_part_text(&sheet.part, &xml)?;

        if let Some(area) = &settings.print_area {
            let formula = defined_name_formula(sheet_name, area, false)?;
            self.set_defined_name("_xlnm.Print_Area", sheet_index, &formula)?;
        }
        let mut title_parts = Vec::new();
        if let Some(rows) = &settings.title_rows {
            validate_row_range(rows)?;
            title_parts.push(normalize_axis_range(rows)?);
        }
        if let Some(columns) = &settings.title_columns {
            validate_column_range(columns)?;
            title_parts.push(normalize_axis_range(columns)?);
        }
        if !title_parts.is_empty() {
            let formula = format!(
                "{}!{}",
                quoted_sheet_name(sheet_name),
                title_parts.join(",")
            );
            self.set_defined_name("_xlnm.Print_Titles", sheet_index, &formula)?;
        }
        Ok(())
    }

    pub fn save(&self, output: impl AsRef<Path>) -> Result<()> {
        let output = output.as_ref();
        ensure!(
            !same_path(&self.source, output)?,
            "refusing to overwrite the source workbook"
        );
        if let Some(parent) = output.parent() {
            fs::create_dir_all(parent).with_context(|| format!("create {}", parent.display()))?;
        }
        let file = File::create(output).with_context(|| format!("create {}", output.display()))?;
        let mut writer = ZipWriter::new(file);
        for part in &self.parts {
            if part.is_dir {
                writer.add_directory(&part.name, SimpleFileOptions::default())?;
            } else {
                let options = SimpleFileOptions::default().compression_method(part.compression);
                writer.start_file(&part.name, options)?;
                writer
                    .write_all(&part.bytes)
                    .with_context(|| format!("write package part {}", part.name))?;
            }
        }
        writer.finish().context("finish OOXML ZIP package")?;
        Ok(())
    }

    fn sheet(&self, name: &str) -> Result<&SheetInfo> {
        self.sheets
            .iter()
            .find(|sheet| sheet.name == name)
            .with_context(|| format!("worksheet {name:?} not found"))
    }

    fn set_part_text(&mut self, name: &str, text: &str) -> Result<()> {
        let part = self
            .parts
            .iter_mut()
            .find(|part| part.name == name)
            .with_context(|| format!("package part {name:?} not found"))?;
        part.bytes = text.as_bytes().to_vec();
        Ok(())
    }

    fn update_dimension(&mut self, part_name: &str, xml: &str, coord: CellCoord) -> Result<()> {
        let cached_bounds = self.dimension_bounds.get(part_name).copied();
        let (updated_xml, bounds) = expand_dimension(xml, coord, cached_bounds)?;
        self.dimension_bounds.insert(part_name.to_owned(), bounds);
        self.set_part_text(part_name, &updated_xml)
    }

    fn set_defined_name(
        &mut self,
        name: &str,
        local_sheet_index: usize,
        formula: &str,
    ) -> Result<()> {
        let mut xml = part_text(&self.parts, &self.workbook_part)?;
        let document = Document::parse(&xml).context("parse workbook.xml")?;
        let root = document.root_element();
        let defined_names = root
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "definedNames");
        let prefix = element_prefix(&xml, root)?;
        if let Some(container) = defined_names {
            let existing = container.children().find(|n| {
                n.is_element()
                    && n.tag_name().name() == "definedName"
                    && n.attribute("name") == Some(name)
                    && n.attribute("localSheetId")
                        .and_then(|v| v.parse::<usize>().ok())
                        == Some(local_sheet_index)
            });
            if let Some(existing) = existing {
                let attrs = BTreeMap::new();
                xml = replace_node(
                    &xml,
                    existing,
                    &escape_text(formula),
                    &attrs,
                    &BTreeSet::new(),
                )?;
            } else {
                let markup = format!("<{prefix}definedName name=\"{name}\" localSheetId=\"{local_sheet_index}\">{}</{prefix}definedName>", escape_text(formula));
                xml = insert_child_ordered(&xml, "definedNames", &markup, None, &["definedName"])?;
            }
        } else {
            let markup = format!("<{prefix}definedNames><{prefix}definedName name=\"{name}\" localSheetId=\"{local_sheet_index}\">{}</{prefix}definedName></{prefix}definedNames>", escape_text(formula));
            xml = insert_workbook_child(&xml, &markup)?;
        }
        self.set_part_text(&self.workbook_part.clone(), &xml)
    }

    fn request_full_recalculation(&mut self) -> Result<()> {
        let mut xml = part_text(&self.parts, &self.workbook_part)?;
        let attrs = BTreeMap::from([
            ("calcMode".to_owned(), "auto".to_owned()),
            ("fullCalcOnLoad".to_owned(), "1".to_owned()),
            ("forceFullCalc".to_owned(), "1".to_owned()),
        ]);
        xml = upsert_root_child(
            &xml,
            "calcPr",
            &attrs,
            &BTreeSet::new(),
            "",
            workbook_order(),
        )?;
        self.set_part_text(&self.workbook_part.clone(), &xml)
    }
}

fn part_text(parts: &[Part], name: &str) -> Result<String> {
    let part = parts
        .iter()
        .find(|part| part.name == name)
        .with_context(|| format!("package part {name:?} not found"))?;
    String::from_utf8(part.bytes.clone())
        .with_context(|| format!("package part {name:?} is not UTF-8 XML"))
}

fn validate_package_path(name: &str) -> Result<()> {
    ensure!(
        !name.starts_with('/') && !name.contains('\\'),
        "invalid package part path {name:?}"
    );
    ensure!(
        name.split('/').all(|part| part != ".."),
        "package path escapes its root: {name:?}"
    );
    Ok(())
}

fn relationships_part_path(source: &str) -> String {
    let (directory, name) = source.rsplit_once('/').unwrap_or(("", source));
    if directory.is_empty() {
        format!("_rels/{name}.rels")
    } else {
        format!("{directory}/_rels/{name}.rels")
    }
}

fn resolve_part_target(source_part: &str, target: &str) -> Result<String> {
    let mut parts: Vec<&str> = if target.starts_with('/') {
        Vec::new()
    } else {
        source_part
            .rsplit_once('/')
            .map(|(dir, _)| dir.split('/').collect())
            .unwrap_or_default()
    };
    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                ensure!(
                    parts.pop().is_some(),
                    "relationship target escapes the package root"
                );
            }
            value => parts.push(value),
        }
    }
    ensure!(!parts.is_empty(), "empty relationship target");
    Ok(parts.join("/"))
}

fn find_cell<'a, 'input>(
    document: &'a Document<'input>,
    coord: CellCoord,
) -> Option<Node<'a, 'input>> {
    document.descendants().find(|node| {
        node.is_element()
            && node.tag_name().name() == "c"
            && node
                .attribute("r")
                .and_then(|r| CellCoord::parse(r).ok())
                .is_some_and(|v| v == coord)
    })
}

fn direct_child<'a, 'input>(parent: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    parent
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == name)
}

fn count_children(xml: &str, parent_name: &str, child_name: &str) -> Result<usize> {
    let document = Document::parse(xml).context("parse XML while counting style records")?;
    let parent = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == parent_name)
        .with_context(|| format!("{parent_name} element not found"))?;
    Ok(parent
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == child_name)
        .count())
}

fn append_style_entry(
    xml: &str,
    parent_name: &str,
    child_name: &str,
    entry: &str,
) -> Result<String> {
    let mut changed = insert_child_ordered(xml, parent_name, entry, None, &[child_name])?;
    let document = Document::parse(&changed).context("parse styles after appending record")?;
    let parent = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == parent_name)
        .with_context(|| format!("{parent_name} element not found"))?;
    let count = parent
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == child_name)
        .count();
    let inner = element_inner(&changed, parent)?;
    changed = replace_node(
        &changed,
        parent,
        &inner,
        &BTreeMap::from([("count".to_owned(), count.to_string())]),
        &BTreeSet::new(),
    )?;
    Ok(changed)
}

fn patch_font_fragment(
    fragment: &str,
    prefix: &str,
    namespace: &str,
    patch: &FontPatch,
) -> Result<String> {
    let wrapper_start = if prefix.is_empty() {
        format!("<wrapper xmlns=\"{}\">", escape_attr(namespace))
    } else {
        format!("<wrapper xmlns:{prefix}=\"{}\">", escape_attr(namespace))
    };
    let mut changed = format!("{wrapper_start}{fragment}</wrapper>");
    if let Some(bold) = patch.bold {
        let document = Document::parse(&changed).context("parse source font")?;
        let font = document
            .root_element()
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "font")
            .context("font entry has no font element")?;
        if let Some(b_node) = direct_child(font, "b") {
            let current = b_node.attribute("val").unwrap_or("1");
            if (bold && current != "1") || (!bold && current != "0") {
                let inner = element_inner(&changed, b_node)?;
                changed = replace_node(
                    &changed,
                    b_node,
                    &inner,
                    &BTreeMap::from([("val".to_owned(), if bold { "1" } else { "0" }.to_owned())]),
                    &BTreeSet::new(),
                )?;
            }
        } else if bold {
            let q = if prefix.is_empty() {
                "b".to_owned()
            } else {
                format!("{prefix}:b")
            };
            changed = insert_child_ordered(
                &changed,
                "font",
                &format!("<{q}/>"),
                None,
                font_child_order(),
            )?;
        }
    }
    if let Some(color) = &patch.color_argb {
        let color = normalize_argb(color)?;
        let q = if prefix.is_empty() {
            "color".to_owned()
        } else {
            format!("{prefix}:color")
        };
        let document = Document::parse(&changed).context("parse font while updating color")?;
        let font = document
            .root_element()
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "font")
            .context("font entry has no font element")?;
        if let Some(node) = direct_child(font, "color") {
            changed = replace_node(
                &changed,
                node,
                "",
                &BTreeMap::from([("rgb".to_owned(), color)]),
                &BTreeSet::from([
                    "auto".to_owned(),
                    "indexed".to_owned(),
                    "theme".to_owned(),
                    "tint".to_owned(),
                ]),
            )?;
        } else {
            changed = insert_child_ordered(
                &changed,
                "font",
                &format!("<{q} rgb=\"{color}\"/>"),
                None,
                font_child_order(),
            )?;
        }
    }
    let start = wrapper_start.len();
    let end = changed
        .rfind("</wrapper>")
        .context("font wrapper closing tag missing")?;
    Ok(changed[start..end].to_owned())
}

fn font_child_order() -> &'static [&'static str] {
    &[
        "name",
        "charset",
        "family",
        "b",
        "i",
        "strike",
        "outline",
        "shadow",
        "condense",
        "extend",
        "color",
        "sz",
        "u",
        "vertAlign",
        "scheme",
    ]
}

fn expand_dimension(
    xml: &str,
    coord: CellCoord,
    cached_bounds: Option<(CellCoord, CellCoord)>,
) -> Result<(String, (CellCoord, CellCoord))> {
    let document = Document::parse(xml).context("parse worksheet before dimension update")?;
    let root = document.root_element();
    let dimension = root
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "dimension");
    let mut bounds = cached_bounds;
    if bounds.is_none() {
        if let Some(sheet_data) = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "sheetData")
        {
            for row in sheet_data
                .children()
                .filter(|node| node.is_element() && node.tag_name().name() == "row")
            {
                for cell in row
                    .children()
                    .filter(|node| node.is_element() && node.tag_name().name() == "c")
                {
                    let reference = cell
                        .attribute("r")
                        .context("worksheet cell has no r reference")?;
                    let cell = CellCoord::parse(reference).with_context(|| {
                        format!("invalid worksheet cell reference {reference:?}")
                    })?;
                    include_dimension_coord(&mut bounds, cell);
                }
            }
        }
        if let Some(merge_cells) = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "mergeCells")
        {
            for merged in merge_cells
                .children()
                .filter(|node| node.is_element() && node.tag_name().name() == "mergeCell")
            {
                let reference = merged
                    .attribute("ref")
                    .context("merged cell range has no ref attribute")?;
                let (start, end) = parse_cell_range(reference)
                    .with_context(|| format!("invalid merged cell range {reference:?}"))?;
                include_dimension_coord(&mut bounds, start);
                include_dimension_coord(&mut bounds, end);
            }
        }
    }
    include_dimension_coord(&mut bounds, coord);
    let (start, end) = bounds.expect("the edited cell always contributes to worksheet bounds");
    let first = start.reference();
    let last = end.reference();
    let updated = if first == last {
        first
    } else {
        format!("{first}:{last}")
    };
    let updated_xml = if let Some(dimension) = dimension {
        replace_node(
            xml,
            dimension,
            "",
            &BTreeMap::from([("ref".to_owned(), updated)]),
            &BTreeSet::new(),
        )
    } else {
        let prefix = element_prefix(xml, root)?;
        let tag = if prefix.is_empty() {
            "dimension".to_owned()
        } else {
            format!("{prefix}:dimension")
        };
        let markup = format!("<{tag} ref=\"{updated}\"/>");
        insert_child_ordered(xml, "worksheet", &markup, None, sheet_order())
    }?;
    Ok((updated_xml, (start, end)))
}

fn parse_cell_range(reference: &str) -> Result<(CellCoord, CellCoord)> {
    let mut parts = reference.split(':');
    let first = CellCoord::parse(parts.next().context("empty cell range")?)?;
    let second = match parts.next() {
        Some(value) => CellCoord::parse(value)?,
        None => first,
    };
    ensure!(parts.next().is_none(), "invalid cell range {reference:?}");
    Ok((
        CellCoord {
            row: first.row.min(second.row),
            col: first.col.min(second.col),
        },
        CellCoord {
            row: first.row.max(second.row),
            col: first.col.max(second.col),
        },
    ))
}

fn validate_deletion_interval(first: u32, count: u32, limit: u32) -> Result<(u32, u32)> {
    ensure!(
        first > 0,
        "deletion start is one-based and must be positive"
    );
    ensure!(count > 0, "deletion count must be positive");
    let last = first
        .checked_add(count - 1)
        .context("deletion interval exceeds the XLSX limit")?;
    ensure!(
        last <= limit,
        "deletion interval {first}..={last} exceeds XLSX limit {limit}"
    );
    Ok((first, last))
}

fn ensure_safe_deletion_worksheet(root: Node<'_, '_>) -> Result<()> {
    const UNSUPPORTED: &[&str] = &[
        "autoFilter",
        "sortState",
        "customSheetViews",
        "scenarios",
        "conditionalFormatting",
        "dataValidations",
        "hyperlinks",
        "rowBreaks",
        "colBreaks",
        "cellWatches",
        "ignoredErrors",
        "smartTags",
        "pivotTableParts",
        "drawing",
        "legacyDrawing",
        "legacyDrawingHF",
        "picture",
        "oleObjects",
        "controls",
        "tableParts",
        "webPublishItems",
        "extLst",
    ];
    for node in root.descendants().filter(|node| node.is_element()) {
        ensure!(
            !UNSUPPORTED.contains(&node.tag_name().name()),
            "row/column deletion is unsupported with worksheet feature {:?}",
            node.tag_name().name()
        );
    }
    Ok(())
}

fn delete_axis_from_worksheet(
    xml: &str,
    axis: DeletionAxis,
    first: u32,
    last: u32,
) -> Result<String> {
    let mut changed = shift_sheet_data(xml, axis, first, last)?;
    if axis == DeletionAxis::Columns {
        changed = shift_column_definitions(&changed, first, last)?;
    }
    changed = shift_merged_ranges(&changed, axis, first, last)?;
    changed = shift_view_references(&changed, axis, first, last)?;
    rebuild_dimension(&changed)
}

fn rewrite_defined_name_references(
    xml: &str,
    sheets: &[SheetInfo],
    target_sheet: &str,
    axis: DeletionAxis,
    first: u32,
    last: u32,
) -> Result<String> {
    let document = Document::parse(xml).context("parse workbook defined names")?;
    let mut edits = Vec::new();
    for name in document
        .descendants()
        .filter(|node| node.is_element() && node.tag_name().name() == "definedName")
    {
        let Some(formula) = name.text() else {
            continue;
        };
        if formula.is_empty() {
            continue;
        }
        let default_sheet = name
            .attribute("localSheetId")
            .map(|value| {
                let index = value
                    .parse::<usize>()
                    .with_context(|| format!("invalid defined-name localSheetId {value:?}"))?;
                sheets
                    .get(index)
                    .map(|sheet| sheet.name.as_str())
                    .with_context(|| format!("defined-name localSheetId {index} is out of range"))
            })
            .transpose()?;
        let rewritten =
            formula_refs::rewrite_formula(formula, default_sheet, target_sheet, axis, first, last)
                .with_context(|| {
                    format!(
                        "update defined name {:?}",
                        name.attribute("name").unwrap_or("<unnamed>")
                    )
                })?;
        if rewritten != formula {
            let range = name.range();
            let markup = &xml[range.clone()];
            let updated = replace_markup(
                markup,
                &escape_text(&rewritten),
                &BTreeMap::new(),
                &BTreeSet::new(),
            )?;
            edits.push((range, updated));
        }
    }
    Ok(apply_xml_edits(xml, edits))
}

fn rewrite_worksheet_formula_references(
    xml: &str,
    formula_sheet: &str,
    target_sheet: &str,
    axis: DeletionAxis,
    first: u32,
    last: u32,
) -> Result<(String, usize)> {
    let document = Document::parse(xml).context("parse worksheet formulas before deletion")?;
    let mut edits = Vec::new();
    let mut formula_count = 0usize;
    for cell in document
        .descendants()
        .filter(|node| node.is_element() && node.tag_name().name() == "c")
    {
        let Some(formula) = direct_child(cell, "f") else {
            continue;
        };
        formula_count += 1;
        let kind = formula.attribute("t").unwrap_or("normal");
        ensure!(
            kind == "normal"
                && formula.attribute("si").is_none()
                && formula.attribute("ref").is_none(),
            "shared, array, data-table, or range formulas are unsupported during row/column deletion"
        );
        let expression = formula
            .text()
            .context("formula cell has no formula text; shared formulas are unsupported")?;
        ensure!(!expression.is_empty(), "formula text is empty");
        let rewritten = formula_refs::rewrite_formula(
            expression,
            Some(formula_sheet),
            target_sheet,
            axis,
            first,
            last,
        )
        .with_context(|| {
            format!(
                "rewrite formula {formula_sheet}!{}",
                cell.attribute("r").unwrap_or("?")
            )
        })?;

        let cell_range = cell.range();
        let mut cell_markup = xml[cell_range.clone()].to_owned();
        let mut child_edits = Vec::new();
        if rewritten != expression {
            let range = formula.range();
            let local = range.start - cell_range.start..range.end - cell_range.start;
            let updated = replace_markup(
                &cell_markup[local.clone()],
                &escape_text(&rewritten),
                &BTreeMap::new(),
                &BTreeSet::new(),
            )?;
            child_edits.push((local, updated));
        }
        if let Some(cached_value) = direct_child(cell, "v") {
            let range = cached_value.range();
            let local = range.start - cell_range.start..range.end - cell_range.start;
            let updated = replace_markup(
                &cell_markup[local.clone()],
                "",
                &BTreeMap::new(),
                &BTreeSet::new(),
            )?;
            child_edits.push((local, updated));
        }
        let start_tag_end = start_tag_end(&cell_markup, 0)?;
        child_edits.push((
            0..start_tag_end,
            update_start_tag(
                &cell_markup[..start_tag_end],
                &BTreeMap::new(),
                &BTreeSet::from(["t".to_owned()]),
            )?,
        ));
        cell_markup = apply_xml_edits(&cell_markup, child_edits);
        edits.push((cell_range, cell_markup));
    }
    Ok((apply_xml_edits(xml, edits), formula_count))
}

fn shift_sheet_data(xml: &str, axis: DeletionAxis, first: u32, last: u32) -> Result<String> {
    let document = Document::parse(xml).context("parse worksheet before row/column deletion")?;
    let root = document.root_element();
    let data = direct_child(root, "sheetData").context("worksheet has no sheetData element")?;
    let count = last - first + 1;
    let mut row_edits = Vec::new();

    for row in data
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "row")
    {
        let old_row = row
            .attribute("r")
            .context("row/column deletion requires explicit row numbers")?
            .parse::<u32>()
            .context("invalid worksheet row number")?;
        if axis == DeletionAxis::Rows && (first..=last).contains(&old_row) {
            row_edits.push((row.range(), String::new()));
            continue;
        }

        let new_row = if axis == DeletionAxis::Rows {
            remap_index(old_row, first, last, count).expect("deleted rows handled above")
        } else {
            old_row
        };
        let row_range = row.range();
        let mut row_markup = xml[row_range.clone()].to_owned();
        let mut cell_edits = Vec::new();
        for cell in row
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "c")
        {
            let reference = cell
                .attribute("r")
                .context("row/column deletion requires explicit cell references")?;
            let old_coord = CellCoord::parse(reference)?;
            ensure!(
                old_coord.row == old_row,
                "cell reference {reference:?} disagrees with containing row {old_row}"
            );
            let old_axis_index = match axis {
                DeletionAxis::Rows => old_coord.row,
                DeletionAxis::Columns => old_coord.col,
            };
            let Some(new_axis_index) = remap_index(old_axis_index, first, last, count) else {
                cell_edits.push((
                    cell.range().start - row_range.start..cell.range().end - row_range.start,
                    String::new(),
                ));
                continue;
            };
            let new_coord = match axis {
                DeletionAxis::Rows => CellCoord {
                    row: new_axis_index,
                    col: old_coord.col,
                },
                DeletionAxis::Columns => CellCoord {
                    row: old_coord.row,
                    col: new_axis_index,
                },
            };
            if new_coord != old_coord {
                let cell_range = cell.range();
                let cell_markup = &xml[cell_range.clone()];
                let tag_end = start_tag_end(cell_markup, 0)?;
                let updated_tag = update_start_tag(
                    &cell_markup[..tag_end],
                    &BTreeMap::from([("r".to_owned(), new_coord.reference())]),
                    &BTreeSet::new(),
                )?;
                cell_edits.push((
                    cell_range.start - row_range.start
                        ..cell_range.start - row_range.start + tag_end,
                    updated_tag,
                ));
            }
        }

        cell_edits.sort_by(|left, right| right.0.start.cmp(&left.0.start));
        for (range, replacement) in cell_edits {
            row_markup.replace_range(range, &replacement);
        }
        let tag_end = start_tag_end(&row_markup, 0)?;
        let mut row_attrs = BTreeMap::new();
        let mut row_removes = BTreeSet::new();
        if new_row != old_row {
            row_attrs.insert("r".to_owned(), new_row.to_string());
        }
        if axis == DeletionAxis::Columns {
            // The old span is only a serialization hint and may include cells
            // removed or moved by the operation.
            row_removes.insert("spans".to_owned());
        }
        let updated_tag = update_start_tag(&row_markup[..tag_end], &row_attrs, &row_removes)?;
        row_markup.replace_range(0..tag_end, &updated_tag);
        row_edits.push((row_range, row_markup));
    }

    Ok(apply_xml_edits(xml, row_edits))
}

fn shift_column_definitions(xml: &str, first: u32, last: u32) -> Result<String> {
    let document = Document::parse(xml).context("parse worksheet column definitions")?;
    let root = document.root_element();
    let Some(cols) = direct_child(root, "cols") else {
        return Ok(xml.to_owned());
    };
    let count = last - first + 1;
    let mut edits = Vec::new();
    let mut remaining = 0usize;
    for col in cols
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "col")
    {
        let min = col
            .attribute("min")
            .context("column definition has no min")?
            .parse::<u32>()
            .context("invalid column definition min")?;
        let max = col
            .attribute("max")
            .context("column definition has no max")?
            .parse::<u32>()
            .context("invalid column definition max")?;
        ensure!(
            min > 0 && min <= max && max <= 16_384,
            "invalid column definition {min}..={max}"
        );
        let Some((new_min, new_max)) = transform_interval(min, max, first, last, count) else {
            edits.push((col.range(), String::new()));
            continue;
        };
        remaining += 1;
        if new_min != min || new_max != max {
            let range = col.range();
            let markup = &xml[range.clone()];
            let tag_end = start_tag_end(markup, 0)?;
            let updated = update_start_tag(
                &markup[..tag_end],
                &BTreeMap::from([
                    ("min".to_owned(), new_min.to_string()),
                    ("max".to_owned(), new_max.to_string()),
                ]),
                &BTreeSet::new(),
            )?;
            edits.push((range.start..range.start + tag_end, updated));
        }
    }
    let changed = apply_xml_edits(xml, edits);
    if remaining != 0 {
        return Ok(changed);
    }
    let changed_doc = Document::parse(&changed).context("parse empty column definitions")?;
    let changed_cols = direct_child(changed_doc.root_element(), "cols")
        .context("column definitions disappeared unexpectedly")?;
    Ok(replace_range(&changed, changed_cols.range(), ""))
}

fn shift_merged_ranges(xml: &str, axis: DeletionAxis, first: u32, last: u32) -> Result<String> {
    let document = Document::parse(xml).context("parse merged ranges before deletion")?;
    let root = document.root_element();
    let Some(merges) = direct_child(root, "mergeCells") else {
        return Ok(xml.to_owned());
    };
    let count = last - first + 1;
    let mut edits = Vec::new();
    for merge in merges
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "mergeCell")
    {
        let reference = merge.attribute("ref").context("merged range has no ref")?;
        let (start, end) = parse_cell_range(reference)?;
        let Some((new_start, new_end)) = transform_cell_range(start, end, axis, first, last, count)
        else {
            edits.push((merge.range(), String::new()));
            continue;
        };
        if new_start == new_end {
            edits.push((merge.range(), String::new()));
        } else if new_start != start || new_end != end {
            let range = merge.range();
            let markup = &xml[range.clone()];
            let tag_end = start_tag_end(markup, 0)?;
            let updated = update_start_tag(
                &markup[..tag_end],
                &BTreeMap::from([("ref".to_owned(), cell_range_reference(new_start, new_end))]),
                &BTreeSet::new(),
            )?;
            edits.push((range.start..range.start + tag_end, updated));
        }
    }
    let mut changed = apply_xml_edits(xml, edits);
    let changed_doc = Document::parse(&changed).context("parse merged ranges after deletion")?;
    if let Some(changed_merges) = direct_child(changed_doc.root_element(), "mergeCells") {
        let count = changed_merges
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "mergeCell")
            .count();
        let range = changed_merges.range();
        if count == 0 {
            return Ok(replace_range(&changed, range, ""));
        }
        let markup = &changed[range.clone()];
        let tag_end = start_tag_end(markup, 0)?;
        let updated = update_start_tag(
            &markup[..tag_end],
            &BTreeMap::from([("count".to_owned(), count.to_string())]),
            &BTreeSet::new(),
        )?;
        changed.replace_range(range.start..range.start + tag_end, &updated);
    }
    Ok(changed)
}

fn shift_view_references(xml: &str, axis: DeletionAxis, first: u32, last: u32) -> Result<String> {
    let document = Document::parse(xml).context("parse worksheet selection references")?;
    let count = last - first + 1;
    let mut edits = Vec::new();
    for node in document.descendants().filter(|node| node.is_element()) {
        let mut updates = BTreeMap::new();
        let mut removes = BTreeSet::new();
        if node.tag_name().name() == "selection" {
            if let Some(active) = node.attribute("activeCell") {
                let coord = CellCoord::parse(active)?;
                updates.insert(
                    "activeCell".to_owned(),
                    map_view_cell(coord, axis, first, last, count).reference(),
                );
            }
            if let Some(sqref) = node.attribute("sqref") {
                let mut mapped = Vec::new();
                for reference in sqref.split_ascii_whitespace() {
                    let (start, end) = parse_cell_range(reference)
                        .with_context(|| format!("unsupported selection range {reference:?}"))?;
                    if let Some((new_start, new_end)) =
                        transform_cell_range(start, end, axis, first, last, count)
                    {
                        mapped.push(cell_range_reference(new_start, new_end));
                    }
                }
                if mapped.is_empty() {
                    removes.insert("sqref".to_owned());
                } else {
                    updates.insert("sqref".to_owned(), mapped.join(" "));
                }
            }
        } else if node.tag_name().name() == "pane" {
            if let Some(top_left) = node.attribute("topLeftCell") {
                let coord = CellCoord::parse(top_left)?;
                updates.insert(
                    "topLeftCell".to_owned(),
                    map_view_cell(coord, axis, first, last, count).reference(),
                );
            }
        }
        if !updates.is_empty() || !removes.is_empty() {
            let range = node.range();
            let markup = &xml[range.clone()];
            let tag_end = start_tag_end(markup, 0)?;
            let updated = update_start_tag(&markup[..tag_end], &updates, &removes)?;
            edits.push((range.start..range.start + tag_end, updated));
        }
    }
    Ok(apply_xml_edits(xml, edits))
}

fn rebuild_dimension(xml: &str) -> Result<String> {
    let document = Document::parse(xml).context("parse worksheet while rebuilding dimension")?;
    let root = document.root_element();
    let mut bounds = None;
    if let Some(data) = direct_child(root, "sheetData") {
        for cell in data
            .descendants()
            .filter(|node| node.is_element() && node.tag_name().name() == "c")
        {
            let reference = cell.attribute("r").context("cell has no r reference")?;
            include_dimension_coord(&mut bounds, CellCoord::parse(reference)?);
        }
    }
    if let Some(merges) = direct_child(root, "mergeCells") {
        for merge in merges
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "mergeCell")
        {
            let reference = merge.attribute("ref").context("merged cell has no ref")?;
            let (start, end) = parse_cell_range(reference)?;
            include_dimension_coord(&mut bounds, start);
            include_dimension_coord(&mut bounds, end);
        }
    }
    let (start, end) =
        bounds.unwrap_or((CellCoord { row: 1, col: 1 }, CellCoord { row: 1, col: 1 }));
    let reference = cell_range_reference(start, end);
    if let Some(dimension) = direct_child(root, "dimension") {
        return replace_node(
            xml,
            dimension,
            "",
            &BTreeMap::from([("ref".to_owned(), reference)]),
            &BTreeSet::new(),
        );
    }
    let prefix = element_prefix(xml, root)?;
    let tag = if prefix.is_empty() {
        "dimension".to_owned()
    } else {
        format!("{prefix}:dimension")
    };
    insert_child_ordered(
        xml,
        "worksheet",
        &format!("<{tag} ref=\"{reference}\"/>"),
        None,
        sheet_order(),
    )
}

fn transform_cell_range(
    start: CellCoord,
    end: CellCoord,
    axis: DeletionAxis,
    first: u32,
    last: u32,
    count: u32,
) -> Option<(CellCoord, CellCoord)> {
    let (start_axis, end_axis) = match axis {
        DeletionAxis::Rows => (start.row, end.row),
        DeletionAxis::Columns => (start.col, end.col),
    };
    let (new_start, new_end) = transform_interval(start_axis, end_axis, first, last, count)?;
    let result = match axis {
        DeletionAxis::Rows => (
            CellCoord {
                row: new_start,
                col: start.col,
            },
            CellCoord {
                row: new_end,
                col: end.col,
            },
        ),
        DeletionAxis::Columns => (
            CellCoord {
                row: start.row,
                col: new_start,
            },
            CellCoord {
                row: end.row,
                col: new_end,
            },
        ),
    };
    Some(result)
}

fn transform_interval(
    low: u32,
    high: u32,
    first: u32,
    last: u32,
    count: u32,
) -> Option<(u32, u32)> {
    if high < first {
        return Some((low, high));
    }
    if low > last {
        return Some((low - count, high - count));
    }
    let new_low = if low < first { low } else { first };
    let new_high = if high > last {
        high - count
    } else {
        first.checked_sub(1)?
    };
    (new_low <= new_high).then_some((new_low, new_high))
}

fn remap_index(index: u32, first: u32, last: u32, count: u32) -> Option<u32> {
    if index < first {
        Some(index)
    } else if index <= last {
        None
    } else {
        Some(index - count)
    }
}

fn map_view_cell(
    coord: CellCoord,
    axis: DeletionAxis,
    first: u32,
    last: u32,
    count: u32,
) -> CellCoord {
    let old = match axis {
        DeletionAxis::Rows => coord.row,
        DeletionAxis::Columns => coord.col,
    };
    let mapped = remap_index(old, first, last, count).unwrap_or(first);
    match axis {
        DeletionAxis::Rows => CellCoord {
            row: mapped,
            col: coord.col,
        },
        DeletionAxis::Columns => CellCoord {
            row: coord.row,
            col: mapped,
        },
    }
}

fn cell_range_reference(start: CellCoord, end: CellCoord) -> String {
    if start == end {
        start.reference()
    } else {
        format!("{}:{}", start.reference(), end.reference())
    }
}

fn apply_xml_edits(xml: &str, mut edits: Vec<(Range<usize>, String)>) -> String {
    edits.sort_by(|left, right| right.0.start.cmp(&left.0.start));
    let mut changed = xml.to_owned();
    for (range, replacement) in edits {
        changed.replace_range(range, &replacement);
    }
    changed
}

fn include_dimension_coord(bounds: &mut Option<(CellCoord, CellCoord)>, coord: CellCoord) {
    *bounds = Some(match *bounds {
        Some((start, end)) => (
            CellCoord {
                row: start.row.min(coord.row),
                col: start.col.min(coord.col),
            },
            CellCoord {
                row: end.row.max(coord.row),
                col: end.col.max(coord.col),
            },
        ),
        None => (coord, coord),
    });
}

fn ensure_editable_merge_target(root: Node<'_, '_>, coord: CellCoord) -> Result<()> {
    let Some(merge_cells) = root
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "mergeCells")
    else {
        return Ok(());
    };
    for merged in merge_cells
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "mergeCell")
    {
        let reference = merged
            .attribute("ref")
            .context("merged cell range has no ref attribute")?;
        let (start, end) = parse_cell_range(reference)
            .with_context(|| format!("invalid merged cell range {reference:?}"))?;
        let inside = (start.row..=end.row).contains(&coord.row)
            && (start.col..=end.col).contains(&coord.col);
        ensure!(
            !inside || coord == start,
            "cannot edit non-anchor cell {} in merged range {reference}",
            coord.reference()
        );
    }
    Ok(())
}

fn set_cell_markup<F>(xml: &str, coord: CellCoord, make: F) -> Result<String>
where
    F: FnOnce(&str, String) -> Result<String>,
{
    let document = Document::parse(xml).context("parse worksheet XML")?;
    let root = document.root_element();
    ensure!(
        root.tag_name().name() == "worksheet",
        "unexpected worksheet root element"
    );
    ensure_editable_merge_target(root, coord)?;
    let prefix = element_prefix(xml, root)?;
    let cell_prefix = if prefix.is_empty() {
        String::new()
    } else {
        format!("{prefix}:")
    };
    let cell_name = format!("{cell_prefix}c");
    let ref_name = format!("{}{}", CellCoord::column_name(coord.col), coord.row);
    let data = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "sheetData")
        .context("worksheet has no sheetData element")?;
    if let Some(cell) = find_cell(&document, coord) {
        let range = cell_range(cell);
        let edited = make(&xml[range.clone()], cell_prefix)?;
        return Ok(replace_range(xml, range, &edited));
    }
    let data_range = data.range();
    let mut row_node = data.children().find(|n| {
        n.is_element()
            && n.tag_name().name() == "row"
            && n.attribute("r").and_then(|v| v.parse::<u32>().ok()) == Some(coord.row)
    });
    let empty_cell = format!("<{cell_name} r=\"{ref_name}\"/>");
    let new_cell = make(&empty_cell, cell_prefix.clone())?;
    let _ = data_range;
    if row_node.is_none() {
        let row_markup = format!(
            "<{cell_prefix}row r=\"{}\">{new_cell}</{cell_prefix}row>",
            coord.row
        );
        return insert_ordered_row(xml, data, coord.row, &row_markup);
    }
    let row = row_node.take().expect("checked Some");
    let row_xml_range = row.range();
    let row_xml = &xml[row_xml_range.clone()];
    let inherited_namespaces = root
        .namespaces()
        .filter_map(|namespace| {
            let attribute = match namespace.name() {
                Some("xml") => return None,
                Some(prefix) if !prefix.is_empty() => format!("xmlns:{prefix}"),
                _ => "xmlns".to_owned(),
            };
            Some((attribute, namespace.uri().to_owned()))
        })
        .collect::<BTreeMap<_, _>>();
    let standalone_row = if inherited_namespaces.is_empty() {
        row_xml.to_owned()
    } else {
        let row_start_end = start_tag_end(row_xml, 0)?;
        let updated_start = update_start_tag(
            &row_xml[..row_start_end],
            &inherited_namespaces,
            &BTreeSet::new(),
        )
        .with_context(|| {
            format!("add inherited namespace declarations to worksheet row {row_xml:?}")
        })?;
        format!("{updated_start}{}", &row_xml[row_start_end..])
    };
    let row_doc = Document::parse(&standalone_row).context("parse target row")?;
    let row_root = row_doc.root_element();
    let mut insertion = closing_tag_start(&standalone_row, row_root)?;
    for child in row_root
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "c")
    {
        let existing_ref = child.attribute("r").context("cell has no r reference")?;
        if CellCoord::parse(existing_ref)?.col > coord.col {
            insertion = child.range().start;
            break;
        }
    }
    let updated_row = replace_range(&standalone_row, insertion..insertion, &new_cell);
    Ok(replace_range(xml, row.range(), &updated_row))
}

/// Protect escape-looking underscores and characters XML cannot retain as-is.
pub(crate) fn escape_xstring(text: &str) -> String {
    let mut result = String::new();
    for (at, ch) in text.char_indices() {
        let tail = &text.as_bytes()[at..];
        if ch == '_'
            && tail.len() >= 7
            && tail[1] == b'x'
            && tail[2..6].iter().all(u8::is_ascii_hexdigit)
            && tail[6] == b'_'
        {
            result.push_str("_x005F_");
        } else if ch == '\r'
            || (ch < ' ' && ch != '\n' && ch != '\t')
            || matches!(ch, '\u{fffe}' | '\u{ffff}')
        {
            result.push_str(&format!("_x{:04X}_", u32::from(ch)));
        } else {
            result.push(ch);
        }
    }
    result
}

fn formula_cache_value_markup(prefix: &str, value: &str, kind: Option<&str>) -> String {
    if kind != Some("str") {
        return format!("<{prefix}v>{}</{prefix}v>", escape_text(value));
    }

    let space = if value.trim_matches([' ', '\t', '\n', '\r']).len() != value.len() {
        r#" xml:space="preserve""#
    } else {
        ""
    };
    // Excel uses xml:space on the value element. Net48 writes CR as _x000d_.
    let escaped = value
        .split('\r')
        .map(escape_xstring)
        .collect::<Vec<_>>()
        .join("_x000d_");
    format!("<{prefix}v{space}>{}</{prefix}v>", escape_text(&escaped))
}

fn validate_error_token(error: &str) -> Result<()> {
    ensure!(
        matches!(
            error,
            "#NULL!"
                | "#DIV/0!"
                | "#VALUE!"
                | "#REF!"
                | "#NAME?"
                | "#NUM!"
                | "#N/A"
                | "#GETTING_DATA"
        ),
        "invalid legacy error token {error:?}"
    );
    Ok(())
}

fn replace_or_create_cell(
    old_markup: &str,
    coord: CellCoord,
    inner: &str,
    updates: &BTreeMap<String, String>,
    _prefix: &str,
) -> Result<String> {
    let mut attrs = updates.clone();
    attrs.insert(
        "r".to_owned(),
        format!("{}{}", CellCoord::column_name(coord.col), coord.row),
    );
    let removes = attrs
        .iter()
        .filter(|(_, value)| value.is_empty())
        .map(|(key, _)| key.clone())
        .collect::<BTreeSet<_>>();
    replace_markup(old_markup, inner, &attrs, &removes)
}

fn insert_ordered_row(xml: &str, data: Node<'_, '_>, row: u32, markup: &str) -> Result<String> {
    let data_range = data.range();
    let data_xml = &xml[data_range.clone()];
    let data_doc = Document::parse(data_xml).context("parse sheetData")?;
    let root = data_doc.root_element();
    let mut insertion = closing_tag_start(data_xml, root)?;
    for existing in root
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "row")
    {
        if existing
            .attribute("r")
            .and_then(|v| v.parse::<u32>().ok())
            .is_some_and(|v| v > row)
        {
            insertion = existing.range().start;
            break;
        }
    }
    let changed = replace_range(data_xml, insertion..insertion, markup);
    Ok(replace_range(xml, data_range, &changed))
}

fn set_row_height_xml(xml: &str, coord: CellCoord, height: f64) -> Result<String> {
    let document = Document::parse(xml).context("parse worksheet XML")?;
    let root = document.root_element();
    let prefix = element_prefix(xml, root)?;
    let data = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "sheetData")
        .context("worksheet has no sheetData element")?;
    if let Some(row) = data.children().find(|n| {
        n.is_element()
            && n.tag_name().name() == "row"
            && n.attribute("r").and_then(|v| v.parse::<u32>().ok()) == Some(coord.row)
    }) {
        let inner = element_inner(xml, row)?;
        return replace_node(
            xml,
            row,
            &inner,
            &BTreeMap::from([
                ("ht".to_owned(), format_number(height)),
                ("customHeight".to_owned(), "1".to_owned()),
            ]),
            &BTreeSet::new(),
        );
    }
    let markup = format!(
        "<{prefix}row r=\"{}\" ht=\"{}\" customHeight=\"1\"/>",
        coord.row,
        format_number(height)
    );
    insert_ordered_row(xml, data, coord.row, &markup)
}

fn replace_node(
    xml: &str,
    node: Node<'_, '_>,
    inner: &str,
    updates: &BTreeMap<String, String>,
    removes: &BTreeSet<String>,
) -> Result<String> {
    let range = node.range();
    let markup = &xml[range.clone()];
    let changed = replace_markup(markup, inner, updates, removes)?;
    Ok(replace_range(xml, range, &changed))
}

fn replace_markup(
    markup: &str,
    inner: &str,
    updates: &BTreeMap<String, String>,
    removes: &BTreeSet<String>,
) -> Result<String> {
    let start_end = start_tag_end(markup, 0)?;
    let old_start = &markup[..start_end];
    let start = update_start_tag(old_start, updates, removes)?;
    let name = start_tag_name(old_start)?;
    let self_closing = old_start.trim_end().ends_with("/>");
    let changed = if self_closing {
        if inner.is_empty() {
            start
        } else {
            let open = start
                .strip_suffix("/>")
                .context("malformed self-closing XML tag")?;
            format!("{open}>{inner}</{name}>")
        }
    } else {
        let closing = format!("</{name}>");
        let close_start = markup
            .rfind(&closing)
            .context("element closing tag not found")?;
        format!("{start}{inner}{}", &markup[close_start..])
    };
    Ok(changed)
}

fn element_inner(xml: &str, node: Node<'_, '_>) -> Result<String> {
    let range = node.range();
    let markup = &xml[range];
    let start_end = start_tag_end(markup, 0)?;
    if markup[..start_end].trim_end().ends_with("/>") {
        return Ok(String::new());
    }
    let name = start_tag_name(&markup[..start_end])?;
    let closing = format!("</{name}>");
    let close_start = markup
        .rfind(&closing)
        .context("element closing tag not found")?;
    Ok(markup[start_end..close_start].to_owned())
}

fn upsert_root_child(
    xml: &str,
    child: &str,
    attrs: &BTreeMap<String, String>,
    removes: &BTreeSet<String>,
    inner: &str,
    order: &[&str],
) -> Result<String> {
    let document = Document::parse(xml).context("parse XML document")?;
    let root = document.root_element();
    let existing = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == child);
    if let Some(node) = existing {
        return replace_node(xml, node, inner, attrs, removes);
    }
    let prefix = element_prefix(xml, root)?;
    let qname = if prefix.is_empty() {
        child.to_owned()
    } else {
        format!("{prefix}:{child}")
    };
    let attributes = attrs
        .iter()
        .filter(|(_, v)| !v.is_empty())
        .map(|(k, v)| format!(" {k}=\"{}\"", escape_attr(v)))
        .collect::<String>();
    let markup = if inner.is_empty() {
        format!("<{qname}{attributes}/>")
    } else {
        format!("<{qname}{attributes}>{inner}</{qname}>")
    };
    insert_child_ordered(xml, root.tag_name().name(), &markup, None, order)
}

fn upsert_nested_child(
    xml: &str,
    parent: &str,
    child: &str,
    attrs: &BTreeMap<String, String>,
    removes: &BTreeSet<String>,
    _text: &str,
    root_order: &[&str],
) -> Result<String> {
    let document = Document::parse(xml).context("parse worksheet XML")?;
    let root = document.root_element();
    let prefix = element_prefix(xml, root)?;
    let parent_node = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == parent);
    if parent_node.is_none() {
        let child_q = if prefix.is_empty() {
            child.to_owned()
        } else {
            format!("{prefix}:{child}")
        };
        let parent_q = if prefix.is_empty() {
            parent.to_owned()
        } else {
            format!("{prefix}:{parent}")
        };
        let attr = attrs
            .iter()
            .map(|(k, v)| format!(" {k}=\"{}\"", escape_attr(v)))
            .collect::<String>();
        let markup = format!("<{parent_q}><{child_q}{attr}/></{parent_q}>");
        return insert_child_ordered(xml, root.tag_name().name(), &markup, None, root_order);
    }
    let parent_node = parent_node.unwrap();
    let nested = parent_node
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == child);
    let child_q = if prefix.is_empty() {
        child.to_owned()
    } else {
        format!("{prefix}:{child}")
    };
    let attr = attrs
        .iter()
        .map(|(k, v)| format!(" {k}=\"{}\"", escape_attr(v)))
        .collect::<String>();
    if let Some(node) = nested {
        return replace_node(xml, node, "", attrs, removes);
    }
    let child_markup = format!("<{child_q}{attr}/>");
    insert_child_ordered(xml, parent, &child_markup, None, &[child])
}

fn upsert_nested_text_child(xml: &str, parent: &str, child: &str, text: &str) -> Result<String> {
    let document = Document::parse(xml).context("parse XML before nested text update")?;
    let root = document.root_element();
    let parent_node = root
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == parent)
        .with_context(|| format!("element {parent:?} not found"))?;
    if let Some(node) = parent_node
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == child)
    {
        return replace_node(
            xml,
            node,
            &escape_text(text),
            &BTreeMap::new(),
            &BTreeSet::new(),
        );
    }
    let prefix = element_prefix(xml, root)?;
    let qname = if prefix.is_empty() {
        child.to_owned()
    } else {
        format!("{prefix}:{child}")
    };
    let markup = format!("<{qname}>{}</{qname}>", escape_text(text));
    insert_child_ordered(
        xml,
        parent,
        &markup,
        None,
        &[
            "oddHeader",
            "oddFooter",
            "evenHeader",
            "evenFooter",
            "firstHeader",
            "firstFooter",
        ],
    )
}

fn insert_child_ordered(
    xml: &str,
    parent_name: &str,
    child_markup: &str,
    _anchor: Option<&str>,
    order: &[&str],
) -> Result<String> {
    let document = Document::parse(xml).context("parse XML before insertion")?;
    let parent = document
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == parent_name)
        .with_context(|| format!("element {parent_name:?} not found"))?;
    let range = parent.range();
    let local = &xml[range.clone()];
    let start_end = start_tag_end(local, 0)?;
    if local[..start_end].trim_end().ends_with("/>") {
        let name = start_tag_name(&local[..start_end])?;
        let opening = local[..start_end]
            .trim_end()
            .strip_suffix("/>")
            .context("malformed empty element")?;
        let changed = format!("{opening}>{child_markup}</{name}>");
        return Ok(replace_range(xml, range, &changed));
    }
    let mut insertion = closing_tag_start(xml, parent)?;
    let child_rank = order
        .iter()
        .position(|name| name == &child_local_name(child_markup));
    if let Some(rank) = child_rank {
        for node in parent.children().filter(|n| n.is_element()) {
            if order
                .iter()
                .position(|name| *name == node.tag_name().name())
                .is_some_and(|existing| existing > rank)
            {
                insertion = node.range().start - range.start;
                break;
            }
        }
    }
    let changed = replace_range(local, insertion..insertion, child_markup);
    Ok(replace_range(xml, range, &changed))
}

fn insert_root_child_before(xml: &str, child_markup: &str, anchor_name: &str) -> Result<String> {
    let document = Document::parse(xml).context("parse XML before insertion")?;
    let root = document.root_element();
    let anchor = root
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == anchor_name)
        .with_context(|| format!("anchor {anchor_name:?} not found"))?;
    Ok(replace_range(
        xml,
        anchor.range().start..anchor.range().start,
        child_markup,
    ))
}

fn insert_workbook_child(xml: &str, child_markup: &str) -> Result<String> {
    let document = Document::parse(xml).context("parse workbook XML")?;
    let root = document.root_element();
    let rank = workbook_order()
        .iter()
        .position(|name| *name == "definedNames")
        .unwrap_or(0);
    let mut insertion = closing_tag_start(xml, root)?;
    for node in root.children().filter(|n| n.is_element()) {
        if workbook_order()
            .iter()
            .position(|name| *name == node.tag_name().name())
            .is_some_and(|existing| existing > rank)
        {
            insertion = node.range().start;
            break;
        }
    }
    Ok(replace_range(xml, insertion..insertion, child_markup))
}

fn sheet_order() -> &'static [&'static str] {
    &[
        "sheetPr",
        "dimension",
        "sheetViews",
        "sheetFormatPr",
        "cols",
        "sheetData",
        "sheetCalcPr",
        "sheetProtection",
        "protectedRanges",
        "scenarios",
        "autoFilter",
        "sortState",
        "dataConsolidate",
        "customSheetViews",
        "mergeCells",
        "phoneticPr",
        "conditionalFormatting",
        "dataValidations",
        "hyperlinks",
        "printOptions",
        "pageMargins",
        "pageSetup",
        "headerFooter",
        "rowBreaks",
        "colBreaks",
        "customProperties",
        "cellWatches",
        "ignoredErrors",
        "smartTags",
        "drawing",
        "legacyDrawing",
        "legacyDrawingHF",
        "picture",
        "oleObjects",
        "controls",
        "webPublishItems",
        "extLst",
    ]
}

fn workbook_order() -> &'static [&'static str] {
    &[
        "fileVersion",
        "fileSharing",
        "workbookPr",
        "workbookProtection",
        "bookViews",
        "sheets",
        "functionGroups",
        "externalReferences",
        "definedNames",
        "calcPr",
        "oleSize",
        "customWorkbookViews",
        "pivotCaches",
        "smartTagPr",
        "smartTagTypes",
        "webPublishing",
        "fileRecoveryPr",
        "webPublishObjects",
        "extLst",
    ]
}

fn align_aspose_conversion_workbook_xml(xml: &str) -> Result<String> {
    const ASPOSE_DOTNET_26_10_RUP_BUILD: &str = "9302";

    let document = Document::parse(xml).context("parse workbook metadata for Aspose alignment")?;
    let root = document.root_element();
    let file_version = root
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "fileVersion");
    let file_version_inner = file_version
        .map(|node| element_inner(xml, node))
        .transpose()?
        .unwrap_or_default();
    let file_version_attrs = BTreeMap::from([
        ("appName".to_owned(), "xl".to_owned()),
        ("lastEdited".to_owned(), "4".to_owned()),
        ("lowestEdited".to_owned(), "4".to_owned()),
        (
            "rupBuild".to_owned(),
            ASPOSE_DOTNET_26_10_RUP_BUILD.to_owned(),
        ),
    ]);
    let mut updated = upsert_root_child(
        xml,
        "fileVersion",
        &file_version_attrs,
        &BTreeSet::new(),
        &file_version_inner,
        workbook_order(),
    )?;

    let document =
        Document::parse(&updated).context("parse workbook properties for Aspose alignment")?;
    let root = document.root_element();
    let workbook_properties = root
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "workbookPr");
    let workbook_properties_inner = workbook_properties
        .map(|node| element_inner(&updated, node))
        .transpose()?
        .unwrap_or_default();
    updated = upsert_root_child(
        &updated,
        "workbookPr",
        &BTreeMap::new(),
        &BTreeSet::from(["defaultThemeVersion".to_owned()]),
        &workbook_properties_inner,
        workbook_order(),
    )?;

    let document = Document::parse(&updated).context("check workbook defined-name collection")?;
    let has_defined_names = document
        .root_element()
        .children()
        .any(|node| node.is_element() && node.tag_name().name() == "definedNames");
    if !has_defined_names {
        updated = upsert_root_child(
            &updated,
            "definedNames",
            &BTreeMap::new(),
            &BTreeSet::new(),
            "",
            workbook_order(),
        )?;
    }
    Ok(updated)
}

fn child_local_name(markup: &str) -> &str {
    let start = markup.find('<').unwrap_or(0) + 1;
    let end = markup[start..]
        .find(|ch: char| ch.is_whitespace() || ch == '/' || ch == '>')
        .map(|v| start + v)
        .unwrap_or(markup.len());
    markup[start..end].rsplit(':').next().unwrap_or("")
}

fn element_prefix(xml: &str, node: Node<'_, '_>) -> Result<String> {
    let range = node.range();
    let end = start_tag_end(xml, range.start)?;
    let name = start_tag_name(&xml[range.start..end])?;
    Ok(name
        .rsplit_once(':')
        .map(|(prefix, _)| prefix.to_owned())
        .unwrap_or_default())
}

fn start_tag_name(tag: &str) -> Result<String> {
    ensure!(tag.starts_with('<'), "invalid XML start tag");
    let start = 1;
    let end = tag[start..]
        .find(|ch: char| ch.is_whitespace() || ch == '/' || ch == '>')
        .map(|v| v + start)
        .context("XML tag has no name")?;
    Ok(tag[start..end].to_owned())
}

fn start_tag_end(xml: &str, start: usize) -> Result<usize> {
    let bytes = xml.as_bytes();
    let mut quote = None;
    for index in start..bytes.len() {
        let byte = bytes[index];
        match (quote, byte) {
            (Some(q), b) if q == b => quote = None,
            (None, b'\'' | b'"') => quote = Some(byte),
            (None, b'>') => return Ok(index + 1),
            _ => {}
        }
    }
    bail!("unterminated XML start tag")
}

fn closing_tag_start(xml: &str, node: Node<'_, '_>) -> Result<usize> {
    let range = node.range();
    let local = &xml[range.clone()];
    let start_end = start_tag_end(local, 0)?;
    if local[..start_end].trim_end().ends_with("/>") {
        return Ok(range.end - range.start);
    }
    let name = start_tag_name(&local[..start_end])?;
    let close = format!("</{name}");
    let pos = local.rfind(&close).context("XML closing tag not found")?;
    Ok(pos)
}

fn update_start_tag(
    tag: &str,
    updates: &BTreeMap<String, String>,
    removes: &BTreeSet<String>,
) -> Result<String> {
    let name = start_tag_name(tag)?;
    let tag_end = tag.rfind('>').context("XML start tag has no >")?;
    let self_close = tag[..tag_end].trim_end().ends_with('/');
    let attr_end = if self_close {
        tag[..tag_end].trim_end().len() - 1
    } else {
        tag_end
    };
    let mut cursor = 1 + name.len();
    let mut result = String::from(&tag[..cursor]);
    let mut found = BTreeSet::new();
    while cursor < attr_end {
        let whitespace = cursor;
        while cursor < attr_end && tag.as_bytes()[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        if cursor >= attr_end {
            break;
        }
        let key_start = cursor;
        while cursor < attr_end
            && !tag.as_bytes()[cursor].is_ascii_whitespace()
            && !matches!(tag.as_bytes()[cursor], b'=' | b'/' | b'>')
        {
            cursor += 1;
        }
        let key_end = cursor;
        let key = &tag[key_start..key_end];
        while cursor < attr_end && tag.as_bytes()[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        if cursor >= attr_end || tag.as_bytes()[cursor] != b'=' {
            bail!("invalid XML attribute {key:?}");
        }
        cursor += 1;
        while cursor < attr_end && tag.as_bytes()[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        let quote = *tag
            .as_bytes()
            .get(cursor)
            .context("XML attribute has no quoted value")?;
        ensure!(
            quote == b'\'' || quote == b'"',
            "XML attribute value is not quoted"
        );
        cursor += 1;
        while cursor < attr_end && tag.as_bytes()[cursor] != quote {
            cursor += 1;
        }
        ensure!(cursor < attr_end, "unterminated XML attribute value");
        cursor += 1;
        if removes.contains(key) {
            continue;
        }
        result.push_str(&tag[whitespace..key_start]);
        if let Some(value) = updates.get(key) {
            found.insert(key.to_owned());
            if value.is_empty() {
                continue;
            }
            result.push_str(key);
            result.push('=');
            result.push(char::from(quote));
            result.push_str(&escape_attr_for_quote(value, char::from(quote)));
            result.push(char::from(quote));
        } else {
            result.push_str(&tag[key_start..cursor]);
        }
    }
    for (key, value) in updates {
        if !found.contains(key) && !removes.contains(key) && !value.is_empty() {
            result.push(' ');
            result.push_str(key);
            result.push_str("=\"");
            result.push_str(&escape_attr(value));
            result.push('"');
        }
    }
    if self_close {
        result.push_str("/>");
    } else {
        result.push('>');
    }
    Ok(result)
}

fn cell_range(node: Node<'_, '_>) -> Range<usize> {
    node.range()
}

fn replace_range(text: &str, range: Range<usize>, replacement: &str) -> String {
    let mut output =
        String::with_capacity(text.len() - (range.end - range.start) + replacement.len());
    output.push_str(&text[..range.start]);
    output.push_str(replacement);
    output.push_str(&text[range.end..]);
    output
}

fn escape_text(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn center_header_footer(text: &str) -> String {
    if ["&L", "&C", "&R"]
        .iter()
        .any(|position| text.starts_with(position))
    {
        text.to_owned()
    } else {
        format!("&C{text}")
    }
}

fn escape_attr(text: &str) -> String {
    escape_attr_for_quote(text, '"')
}

fn escape_attr_for_quote(text: &str, quote: char) -> String {
    let text = escape_text(text);
    if quote == '"' {
        text.replace('"', "&quot;")
    } else {
        text.replace('\'', "&apos;")
    }
}

fn format_number(value: f64) -> String {
    let mut value = format!("{value:.8}");
    while value.contains('.') && value.ends_with('0') {
        value.pop();
    }
    if value.ends_with('.') {
        value.pop();
    }
    value
}

fn normalize_argb(value: &str) -> Result<String> {
    let value = value.trim().trim_start_matches('#');
    ensure!(
        (value.len() == 6 || value.len() == 8)
            && value.bytes().all(|byte| byte.is_ascii_hexdigit()),
        "color must be RRGGBB or AARRGGBB"
    );
    let value = value.to_ascii_uppercase();
    Ok(if value.len() == 6 {
        format!("FF{value}")
    } else {
        value
    })
}

fn same_path(source: &Path, output: &Path) -> Result<bool> {
    let source =
        fs::canonicalize(source).with_context(|| format!("canonicalize {}", source.display()))?;
    let output = if output.exists() {
        fs::canonicalize(output)?
    } else {
        let parent = output.parent().unwrap_or_else(|| Path::new("."));
        fs::canonicalize(parent)?.join(output.file_name().context("output path has no filename")?)
    };
    Ok(source == output)
}

fn defined_name_formula(sheet: &str, range: &str, whole_rows: bool) -> Result<String> {
    let range = range.trim();
    if whole_rows {
        validate_row_range(range)?;
    } else {
        validate_cell_range(range)?;
    }
    Ok(format!(
        "{}!{}",
        quoted_sheet_name(sheet),
        normalize_range(range)
    ))
}

fn quoted_sheet_name(name: &str) -> String {
    format!("'{}'", name.replace('\'', "''"))
}

fn normalize_range(range: &str) -> String {
    range
        .split(':')
        .map(|part| {
            CellCoord::parse(part.trim())
                .map(|coord| {
                    let column = CellCoord::column_name(coord.col);
                    let row = coord.row.to_string();
                    format!("{}{}{}{}", "$", column, "$", row)
                })
                .unwrap_or_else(|_| part.trim().to_owned())
        })
        .collect::<Vec<_>>()
        .join(":")
}

fn normalize_axis_range(range: &str) -> Result<String> {
    range
        .split(':')
        .map(|part| {
            let part = part.trim().trim_matches('$');
            if part.bytes().all(|byte| byte.is_ascii_digit()) {
                let row: u32 = part.parse()?;
                Ok(format!("{}{}", "$", row))
            } else {
                Ok(format!("{}{}", "$", part.to_ascii_uppercase()))
            }
        })
        .collect::<Result<Vec<_>>>()
        .map(|parts| parts.join(":"))
}

fn validate_cell_range(range: &str) -> Result<()> {
    let mut parts = range.split(':');
    let first = parts.next().unwrap_or_default();
    let second = parts.next().unwrap_or(first);
    ensure!(parts.next().is_none(), "invalid cell range {range:?}");
    CellCoord::parse(first)?;
    CellCoord::parse(second)?;
    Ok(())
}

fn validate_row_range(range: &str) -> Result<()> {
    let mut parts = range.split(':');
    let first = parts.next().unwrap_or_default().trim_matches('$');
    let second = parts.next().unwrap_or(first).trim_matches('$');
    ensure!(
        parts.next().is_none() && !first.is_empty() && !second.is_empty(),
        "invalid row range {range:?}"
    );
    let a: u32 = first.parse()?;
    let b: u32 = second.parse()?;
    ensure!(
        (1..=1_048_576).contains(&a) && (1..=1_048_576).contains(&b) && a <= b,
        "invalid row range {range:?}"
    );
    Ok(())
}

fn validate_column_range(range: &str) -> Result<()> {
    let mut parts = range.split(':');
    let first = parts.next().unwrap_or_default().trim_matches('$');
    let second = parts.next().unwrap_or(first).trim_matches('$');
    ensure!(parts.next().is_none(), "invalid column range {range:?}");
    for value in [first, second] {
        ensure!(
            !value.is_empty() && value.bytes().all(|b| b.is_ascii_alphabetic()),
            "invalid column range {range:?}"
        );
        ensure!(
            CellCoord::parse(&format!("{value}1")).is_ok(),
            "column outside XLSX limits"
        );
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_a1_references_and_absolute_refs() {
        assert_eq!(
            CellCoord::parse("$AA$37").unwrap(),
            CellCoord { row: 37, col: 27 }
        );
        assert!(CellCoord::parse("A0").is_err());
        assert!(CellCoord::parse("XFE1").is_err());
    }

    #[test]
    fn dimension_uses_existing_cells_and_merged_ranges() {
        let worksheet = concat!(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<sheetData><row r=\"1\"><c r=\"A1\"/></row>",
            "<row r=\"150000\"><c r=\"B150000\"/></row></sheetData>",
            "<mergeCells count=\"1\"><mergeCell ref=\"D150000:F150001\"/>",
            "</mergeCells></worksheet>"
        );
        let (updated, _) =
            expand_dimension(worksheet, CellCoord::parse("A1").unwrap(), None).unwrap();
        let document = Document::parse(&updated).unwrap();
        let dimension = document
            .root_element()
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "dimension")
            .unwrap();
        assert_eq!(dimension.attribute("ref"), Some("A1:F150001"));
    }

    #[test]
    fn dimension_replaces_stale_declared_extent() {
        let worksheet = concat!(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<dimension ref=\"A1:B1\"/><sheetData>",
            "<row r=\"1\"><c r=\"A1\"/></row>",
            "<row r=\"150000\"><c r=\"B150000\"/></row>",
            "</sheetData></worksheet>"
        );
        let (updated, _) =
            expand_dimension(worksheet, CellCoord::parse("A1").unwrap(), None).unwrap();
        let document = Document::parse(&updated).unwrap();
        let dimension = document
            .root_element()
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "dimension")
            .unwrap();
        assert_eq!(dimension.attribute("ref"), Some("A1:B150000"));
    }

    #[test]
    fn cached_dimension_bounds_expand_on_later_cell_edits() {
        let worksheet = concat!(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<sheetData><row r=\"1\"><c r=\"A1\"/></row></sheetData></worksheet>"
        );
        let (first, bounds) =
            expand_dimension(worksheet, CellCoord::parse("A1").unwrap(), None).unwrap();
        let (second, _) =
            expand_dimension(&first, CellCoord::parse("G9").unwrap(), Some(bounds)).unwrap();
        let document = Document::parse(&second).unwrap();
        let dimension = document
            .root_element()
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "dimension")
            .unwrap();
        assert_eq!(dimension.attribute("ref"), Some("A1:G9"));
    }

    #[test]
    fn merged_ranges_only_allow_edits_to_the_anchor_cell() {
        let worksheet = Document::parse(
            "<worksheet><mergeCells><mergeCell ref=\"A1:C2\"/></mergeCells></worksheet>",
        )
        .unwrap();
        assert!(ensure_editable_merge_target(
            worksheet.root_element(),
            CellCoord::parse("A1").unwrap()
        )
        .is_ok());
        assert!(ensure_editable_merge_target(
            worksheet.root_element(),
            CellCoord::parse("B1").unwrap()
        )
        .unwrap_err()
        .to_string()
        .contains("non-anchor cell B1"));
    }

    #[test]
    fn deletion_removes_merges_that_collapse_to_one_cell() {
        let worksheet = concat!(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<sheetData><row r=\"1\"><c r=\"C1\"/></row></sheetData>",
            "<mergeCells count=\"1\"><mergeCell ref=\"C1:D1\"/></mergeCells></worksheet>"
        );
        let updated = shift_merged_ranges(worksheet, DeletionAxis::Columns, 4, 4).unwrap();
        let document = Document::parse(&updated).unwrap();
        assert!(!document
            .descendants()
            .any(|node| node.is_element() && node.tag_name().name() == "mergeCells"));
    }

    #[test]
    fn deletion_shifts_view_selections_and_frozen_pane_origin() {
        let worksheet = concat!(
            "<worksheet><sheetViews><sheetView>",
            "<pane topLeftCell=\"B5\"/>",
            "<selection activeCell=\"A4\" sqref=\"A4:C6 D8\"/>",
            "</sheetView></sheetViews></worksheet>"
        );
        let updated = shift_view_references(worksheet, DeletionAxis::Rows, 3, 4).unwrap();
        let document = Document::parse(&updated).unwrap();
        let pane = document
            .descendants()
            .find(|node| node.is_element() && node.tag_name().name() == "pane")
            .unwrap();
        assert_eq!(pane.attribute("topLeftCell"), Some("B3"));
        let selection = document
            .descendants()
            .find(|node| node.is_element() && node.tag_name().name() == "selection")
            .unwrap();
        assert_eq!(selection.attribute("activeCell"), Some("A3"));
        assert_eq!(selection.attribute("sqref"), Some("A3:C4 D6"));
    }

    #[test]
    fn inserts_cells_in_rows_with_inherited_namespace_prefixes() {
        let worksheet = concat!(
            "<x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
            "<x:sheetData><x:row r=\"1\" r:id=\"row1\"><x:c r=\"A1\"><x:v>1</x:v>",
            "</x:c></x:row></x:sheetData></x:worksheet>"
        );
        let coord = CellCoord::parse("B1").unwrap();
        let updated = set_cell_markup(worksheet, coord, |old, prefix| {
            replace_or_create_cell(
                old,
                coord,
                &format!("<{prefix}v>7</{prefix}v>"),
                &BTreeMap::new(),
                &prefix,
            )
        })
        .unwrap();
        let document = Document::parse(&updated).unwrap();
        let cell = find_cell(&document, coord).unwrap();
        assert_eq!(
            cell.children()
                .find(|node| node.is_element() && node.tag_name().name() == "v")
                .unwrap()
                .text(),
            Some("7")
        );
        let row = document
            .descendants()
            .find(|node| node.is_element() && node.tag_name().name() == "row")
            .unwrap();
        assert_eq!(
            row.attribute((
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                "id"
            )),
            Some("row1")
        );
    }

    #[test]
    fn updates_attributes_without_reordering_unrelated_attributes() {
        let xml = "<c r='A1' s=\"3\" cm=\"7\"/>";
        let updated = update_start_tag(
            xml,
            &BTreeMap::from([("t".into(), "inlineStr".into())]),
            &BTreeSet::new(),
        )
        .unwrap();
        assert!(updated.starts_with("<c r='A1' s=\"3\" cm=\"7\" t=\"inlineStr\""));
        assert!(updated.ends_with("/>"));
    }

    #[test]
    fn printable_ranges_are_quoted_and_absolute() {
        assert_eq!(
            defined_name_formula("Q1 'summary'", "A1:D20", false).unwrap(),
            "'Q1 ''summary'''!$A$1:$D$20"
        );
        assert!(validate_cell_range("A0:B2").is_err());
        assert!(validate_row_range("1:4").is_ok());
        assert!(validate_column_range("A:C").is_ok());
    }

    #[test]
    fn aligns_aspose_conversion_workbook_metadata_and_preserves_names() {
        let xml = concat!(
            "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<fileVersion appName=\"xl\" lastEdited=\"4\" lowestEdited=\"4\" rupBuild=\"4505\"/>",
            "<workbookPr defaultThemeVersion=\"124226\" date1904=\"1\"/>",
            "<sheets><sheet name=\"Sheet1\" sheetId=\"1\"/></sheets>",
            "<calcPr fullCalcOnLoad=\"1\"/>",
            "</workbook>"
        );
        let updated = align_aspose_conversion_workbook_xml(xml).unwrap();
        let document = Document::parse(&updated).unwrap();
        let root = document.root_element();
        let file_version = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "fileVersion")
            .unwrap();
        assert_eq!(file_version.attribute("appName"), Some("xl"));
        assert_eq!(file_version.attribute("lastEdited"), Some("4"));
        assert_eq!(file_version.attribute("lowestEdited"), Some("4"));
        assert_eq!(file_version.attribute("rupBuild"), Some("9302"));

        let workbook_properties = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "workbookPr")
            .unwrap();
        assert_eq!(workbook_properties.attribute("defaultThemeVersion"), None);
        assert_eq!(workbook_properties.attribute("date1904"), Some("1"));

        let defined_names = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "definedNames")
            .unwrap();
        assert_eq!(
            defined_names
                .children()
                .filter(|node| node.is_element())
                .count(),
            0
        );
        assert_eq!(
            root.children()
                .filter(|node| node.is_element())
                .map(|node| node.tag_name().name())
                .collect::<Vec<_>>(),
            [
                "fileVersion",
                "workbookPr",
                "sheets",
                "definedNames",
                "calcPr"
            ]
        );
        assert_eq!(
            root.children()
                .find(|node| node.is_element() && node.tag_name().name() == "calcPr")
                .unwrap()
                .attribute("fullCalcOnLoad"),
            Some("1")
        );

        let named_xml = concat!(
            "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<sheets><sheet name=\"Sheet1\" sheetId=\"1\"/></sheets>",
            "<definedNames><definedName name=\"KeepMe\">Sheet1!$A$1</definedName></definedNames>",
            "</workbook>"
        );
        let named_updated = align_aspose_conversion_workbook_xml(named_xml).unwrap();
        let named_document = Document::parse(&named_updated).unwrap();
        let name = named_document
            .descendants()
            .find(|node| node.is_element() && node.tag_name().name() == "definedName")
            .unwrap();
        assert_eq!(name.attribute("name"), Some("KeepMe"));
        assert_eq!(name.text(), Some("Sheet1!$A$1"));
    }
}
