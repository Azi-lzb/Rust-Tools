use crate::{
    append_style_entry, apply_xml_edits, formula_cache_value_markup, formula_refs,
    parse_cell_range, part_text, read_cell_record, relationships_part_path, resolve_part_target,
    rich_string_payload, shared_formula_edit, start_tag_end, string_items, update_start_tag,
    validate_error_token,
    xlsx_cell_style::{cell_format, number_format},
    xlsx_date_value::{date_format, iso_date_serial},
    xlsx_differential_styles::qualified_prefix,
    xlsx_number_format_edit::{select_number_format, XlsxNumberFormat},
    xlsx_worker_import_layout::{fit_static_print_columns, ImportedLayout},
    xlsx_worker_import_styles::{import_worker_styles, validate_import_worker_style_environment},
    CellCoord, CellRecord, CellValue, WorksheetAxis, XlsxAppendCell, XlsxAppendValue, XlsxEditor,
    MAIN_NS,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use serde::Deserialize;
use std::{
    collections::{BTreeMap, BTreeSet},
    path::PathBuf,
};

const MAX_TRANSFER_CELLS: u64 = 2_000_000;

#[derive(Clone, Copy, Default, Deserialize, Eq, PartialEq)]
#[serde(rename_all = "snake_case")]
pub(crate) enum RangeStyle {
    #[default]
    None,
    Basic,
    Full,
}

#[derive(Clone, Copy, Default, Deserialize, Eq, PartialEq)]
#[serde(rename_all = "snake_case")]
pub(crate) enum TransferProfile {
    #[default]
    Standard,
    OpenpyxlStaticPrint,
}

impl TransferProfile {
    pub(super) fn is_static_print(self) -> bool {
        matches!(self, Self::OpenpyxlStaticPrint)
    }
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct WorkerImportRange {
    pub(crate) source_workbook: PathBuf,
    pub(crate) source_sheet: String,
    pub(crate) source_range: String,
    pub(crate) target_sheet: String,
    pub(crate) target_start: String,
    pub(crate) copy_values: bool,
    pub(crate) copy_formulas: bool,
    pub(crate) style_mode: RangeStyle,
    pub(crate) copy_comments: bool,
    pub(crate) copy_merges: bool,
    pub(crate) copy_row_heights: bool,
    pub(crate) copy_column_widths: bool,
    #[serde(default)]
    pub(crate) copy_row_hidden: bool,
    #[serde(default)]
    pub(crate) copy_column_hidden: bool,
    #[serde(default)]
    pub(crate) copy_outline_levels: bool,
    #[serde(default)]
    pub(crate) copy_all_row_dimensions: bool,
    #[serde(default)]
    pub(crate) copy_all_column_dimensions: bool,
    #[serde(default)]
    pub(crate) materialize_blank_cells: bool,
    #[serde(default)]
    pub(crate) transfer_profile: TransferProfile,
    pub(crate) hide_zero: bool,
}

impl WorkerImportRange {
    pub(crate) fn covers_styles_only(&self) -> bool {
        self.style_mode != RangeStyle::None
            && self.transfer_profile == TransferProfile::Standard
            && !self.copy_values
            && !self.copy_formulas
            && !self.copy_comments
            && !self.copy_merges
            && !self.copy_row_heights
            && !self.copy_column_widths
            && !self.copy_row_hidden
            && !self.copy_column_hidden
            && !self.copy_outline_levels
            && !self.copy_all_row_dimensions
            && !self.copy_all_column_dimensions
            && !self.hide_zero
    }
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct WorkerCopyRange {
    pub(crate) source_sheet: String,
    pub(crate) source_range: String,
    pub(crate) target_sheet: String,
    pub(crate) target_start: String,
    pub(crate) copy_values: bool,
    pub(crate) copy_formulas: bool,
    pub(crate) copy_styles: bool,
    pub(crate) copy_comments: bool,
}

#[derive(Clone, Copy)]
struct TransferOptions {
    values: bool,
    formulas: bool,
    styles: bool,
    blanks: bool,
    hide_zero: bool,
    profile: TransferProfile,
}

struct ImportFormulaScope<'a> {
    source: &'a XlsxEditor,
    targets: Vec<String>,
    preserve_caches: bool,
}

struct TransferCell {
    value: XlsxAppendCell,
    style: Option<usize>,
    cache: Option<CellValue>,
}

struct SourceTypes<'a, 'input> {
    strings: Option<&'a [Node<'a, 'input>]>,
    styles: Option<Node<'a, 'input>>,
    shared: Option<shared_formula_edit::MemberFormulaIndex>,
    date_1904: bool,
}

impl XlsxEditor {
    /// Read cross-workbook data from an already opened, read-only source snapshot.
    pub(crate) fn apply_worker_import(
        &mut self,
        source: &XlsxEditor,
        edits: &[WorkerImportRange],
        declared_sheets: &[String],
        preserve_caches: bool,
    ) -> Result<(usize, usize)> {
        ensure!(
            date_1904(source)? == date_1904(self)?,
            "cross-workbook range transfer between different date systems is unsupported"
        );
        let formula_scope = ImportFormulaScope {
            source,
            targets: self
                .sheets()
                .iter()
                .map(|sheet| sheet.name.clone())
                .chain(declared_sheets.iter().cloned())
                .collect(),
            preserve_caches,
        };
        let mut cells = Vec::new();
        let mut layouts = Vec::with_capacity(edits.len());
        let use_target_theme = edits
            .first()
            .is_some_and(|edit| edit.transfer_profile.is_static_print());
        let static_basic = use_target_theme
            && edits
                .first()
                .is_some_and(|edit| edit.style_mode == RangeStyle::Basic);
        for edit in edits {
            layouts.push((
                edit.target_sheet.as_str(),
                ImportedLayout::capture(source, edit)?,
            ));
            let options = TransferOptions {
                values: edit.copy_values,
                formulas: edit.copy_formulas,
                styles: !matches!(edit.style_mode, RangeStyle::None),
                blanks: edit.materialize_blank_cells,
                hide_zero: edit.hide_zero,
                profile: edit.transfer_profile,
            };
            cells.extend(snapshot_cells(
                source,
                &edit.source_sheet,
                &edit.source_range,
                &edit.target_sheet,
                &edit.target_start,
                options,
                Some(&formula_scope),
            )?);
            ensure!(
                cells.len() as u64 <= MAX_TRANSFER_CELLS,
                "range batch exceeds cell budget"
            );
        }
        let styles = cells
            .iter()
            .filter_map(|cell| cell.style)
            .collect::<BTreeSet<_>>();
        if !styles.is_empty() {
            let origin = source
                .styles_part
                .as_deref()
                .context("source has no styles part")?;
            let destination = self
                .styles_part
                .clone()
                .context("destination has no styles part")?;
            let input = part_text(&source.parts, origin)?;
            let target = part_text(&self.parts, &destination)?;
            let source_theme = theme_xml(source)?;
            let target_theme = theme_xml(self)?;
            validate_import_worker_style_environment(
                &input,
                &target,
                &styles,
                source_theme.as_deref(),
                target_theme.as_deref(),
                use_target_theme,
            )?;
            let (updated, imported) = import_worker_styles(&input, &target, &styles, static_basic)?;
            for cell in &mut cells {
                if let Some(style) = cell.style {
                    cell.style = Some(*imported.get(&style).context("missing imported style")?);
                }
            }
            self.set_part_text(&destination, &updated)?;
        }
        let cached = cells.iter().filter(|cell| cell.cache.is_some()).count();
        let written = self.write_transferred_cells(cells)?;
        for (sheet, layout) in layouts {
            layout.apply(self, sheet)?;
        }
        if static_basic {
            let sheets = edits
                .iter()
                .map(|edit| edit.target_sheet.as_str())
                .collect::<BTreeSet<_>>();
            for sheet in sheets {
                fit_static_print_columns(self, sheet)?;
            }
        }
        Ok((written, cached))
    }

    pub(crate) fn apply_worker_copy(&mut self, edit: &WorkerCopyRange) -> Result<usize> {
        let notes = if edit.copy_comments {
            ImportedLayout::notes_only(
                self,
                &edit.source_sheet,
                &edit.source_range,
                &edit.target_start,
            )?
        } else {
            ImportedLayout::default()
        };
        let options = TransferOptions {
            values: edit.copy_values,
            formulas: edit.copy_formulas,
            styles: edit.copy_styles,
            blanks: false,
            hide_zero: false,
            profile: TransferProfile::Standard,
        };
        let cells = snapshot_cells(
            self,
            &edit.source_sheet,
            &edit.source_range,
            &edit.target_sheet,
            &edit.target_start,
            options,
            None,
        )?;
        let copied = self.write_transferred_cells(cells)?;
        notes.apply(self, &edit.target_sheet)?;
        Ok(copied)
    }

    fn write_transferred_cells(&mut self, mut cells: Vec<TransferCell>) -> Result<usize> {
        self.assign_transfer_date_formats(&mut cells)?;
        let mut metadata =
            BTreeMap::<String, BTreeMap<String, (Option<usize>, Option<CellValue>)>>::new();
        let mut values = Vec::with_capacity(cells.len());
        for cell in cells {
            if cell.style.is_some() || cell.cache.is_some() {
                metadata
                    .entry(cell.value.sheet.clone())
                    .or_default()
                    .insert(cell.value.address.clone(), (cell.style, cell.cache));
            }
            values.push(cell.value);
        }
        self.apply_append_batch(&values)?;
        for (sheet, mut pending) in metadata {
            let part = self.sheet(&sheet)?.part.clone();
            let xml = part_text(&self.parts, &part)?;
            let document = Document::parse(&xml)?;
            let grid =
                child(document.root_element(), "sheetData").context("missing destination grid")?;
            let mut patches = Vec::new();
            for cell in grid
                .descendants()
                .filter(|node| node.has_tag_name((MAIN_NS, "c")))
            {
                let Some(address) = cell.attribute("r") else {
                    continue;
                };
                if let Some((style, cache)) = pending.remove(address) {
                    let start = cell.range().start;
                    let end = start_tag_end(&xml, start)?;
                    let mut attributes = BTreeMap::new();
                    if let Some(style) = style {
                        attributes.insert("s".to_owned(), style.to_string());
                    }
                    if let Some(cache) = cache {
                        let (kind, text) = match cache {
                            CellValue::Number(text) => (None, text),
                            CellValue::Text(text) => (Some("str"), text),
                            CellValue::Boolean(value) => {
                                (Some("b"), if value { "1" } else { "0" }.to_owned())
                            }
                            CellValue::Error(text) => {
                                validate_error_token(&text)?;
                                (Some("e"), text)
                            }
                            CellValue::Blank => unreachable!("blank caches were excluded"),
                        };
                        if let Some(kind) = kind {
                            attributes.insert("t".to_owned(), kind.to_owned());
                        }
                        let prefixed = qualified_prefix(&xml, cell)?;
                        let value =
                            child(cell, "v").context("transferred formula has no cache element")?;
                        patches.push((
                            value.range(),
                            formula_cache_value_markup(&prefixed, &text, kind),
                        ));
                    }
                    patches.push((
                        start..end,
                        update_start_tag(&xml[start..end], &attributes, &BTreeSet::new())?,
                    ));
                }
            }
            ensure!(
                pending.is_empty(),
                "transferred destination metadata targets are missing"
            );
            self.set_part_text(&part, &apply_xml_edits(&xml, patches))?;
        }
        Ok(values.len())
    }

    fn assign_transfer_date_formats(&mut self, cells: &mut [TransferCell]) -> Result<()> {
        let mut dates = cells
            .iter_mut()
            .filter(|cell| {
                cell.style.is_none() && matches!(cell.value.value, XlsxAppendValue::DateTime { .. })
            })
            .peekable();
        if dates.peek().is_none() {
            return Ok(());
        }
        let part = self
            .styles_part
            .clone()
            .context("date transfer requires workbook styles")?;
        let mut xml = part_text(&self.parts, &part)?;
        let mut known = BTreeMap::new();
        for cell in dates {
            let XlsxAppendValue::DateTime {
                serial,
                number_format,
            } = &cell.value.value
            else {
                unreachable!();
            };
            let index = if let Some(&index) = known.get(number_format) {
                index
            } else {
                let (index, styles) = plain_date_format(&xml, number_format)?;
                known.insert(number_format.clone(), index);
                xml = styles;
                index
            };
            cell.style = Some(index);
            cell.value.value = XlsxAppendValue::Literal(CellValue::Number(serial.clone()));
        }
        self.set_part_text(&part, &xml)
    }
}

fn plain_date_format(xml: &str, format: &str) -> Result<(usize, String)> {
    let (id, xml) = select_number_format(xml, XlsxNumberFormat::Custom(format))?;
    let doc = Document::parse(&xml)?;
    let xfs = child(doc.root_element(), "cellXfs").context("workbook lacks cellXfs")?;
    let id = id.to_string();
    let records = xfs
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "xf")));
    if let Some(index) = records.clone().position(|node| {
        !node.children().any(|child| child.is_element())
            && node.attribute("numFmtId") == Some(id.as_str())
            && ["fontId", "fillId", "borderId", "xfId"]
                .iter()
                .all(|&field| matches!(node.attribute(field), None | Some("0")))
            && node.attributes().all(|attribute| {
                matches!(
                    attribute.name(),
                    "numFmtId" | "fontId" | "fillId" | "borderId" | "xfId" | "applyNumberFormat"
                )
            })
    }) {
        return Ok((index, xml));
    }
    let prefix = qualified_prefix(&xml, xfs)?;
    let entry = format!(
        r#"<{prefix}xf numFmtId="{id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#
    );
    let index = records.count();
    Ok((index, append_style_entry(&xml, "cellXfs", "xf", &entry)?))
}

/// A cache can be carried when every cell that could affect it is reproduced
/// at the same address and the destination sheets start out empty.
pub(crate) fn closed_import_caches(
    source: &XlsxEditor,
    target: &XlsxEditor,
    imports: &[&WorkerImportRange],
    new_sheets: &[String],
) -> Result<bool> {
    for editor in [source, target] {
        let workbook = part_text(&editor.parts, &editor.workbook_part)?;
        let document = Document::parse(&workbook)?;
        if child(document.root_element(), "calcPr").is_some_and(|node| {
            matches!(node.attribute("iterate"), Some("1" | "true"))
                || matches!(node.attribute("fullPrecision"), Some("0" | "false"))
        }) {
            return Ok(false);
        }
    }
    let imported = |name: &str| {
        imports
            .iter()
            .any(|edit| edit.target_sheet.eq_ignore_ascii_case(name))
    };
    let mut seen = BTreeSet::new();
    for edit in imports {
        if !(edit.copy_values && edit.copy_formulas)
            || edit.hide_zero
            || edit.style_mode != RangeStyle::None
            || edit.transfer_profile.is_static_print()
            || !edit.source_sheet.eq_ignore_ascii_case(&edit.target_sheet)
            || !new_sheets
                .iter()
                .any(|name| name.eq_ignore_ascii_case(&edit.target_sheet))
            || !seen.insert(edit.target_sheet.to_ascii_lowercase())
        {
            return Ok(false);
        }
        let bounds = parse_cell_range(&edit.source_range)?;
        if CellCoord::parse(&edit.target_start)? != bounds.0 {
            return Ok(false);
        }
        let part = &source.sheet(&edit.source_sheet)?.part;
        let xml = part_text(&source.parts, part)?;
        let doc = Document::parse(&xml)?;
        let grid =
            child(doc.root_element(), "sheetData").context("source has no worksheet grid")?;
        let index = shared_formula_edit::MemberFormulaIndex::from_worksheet(&doc)?;
        for cell in grid
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "c")))
        {
            let formula = child(cell, "f");
            if formula.is_none() && child(cell, "v").is_none() && child(cell, "is").is_none() {
                continue;
            }
            let addr = CellCoord::parse(cell.attribute("r").context("cell has no address")?)?;
            if !(bounds.0.row..=bounds.1.row).contains(&addr.row)
                || !(bounds.0.col..=bounds.1.col).contains(&addr.col)
            {
                return Ok(false);
            }
            if let Some(formula) = formula {
                let text = match formula.attribute("t") {
                    Some("shared") => index.formula(addr)?,
                    None | Some("normal") => formula.text().unwrap_or("").to_owned(),
                    _ => return Ok(false),
                };
                let sheets = formula_refs::transfer_sheet_names(&text)?;
                if sheets.iter().any(|name| !imported(name)) {
                    return Ok(false);
                }
            }
        }
    }
    Ok(true)
}

fn snapshot_cells(
    editor: &XlsxEditor,
    sheet: &str,
    range: &str,
    target: &str,
    start: &str,
    options: TransferOptions,
    formula_scope: Option<&ImportFormulaScope<'_>>,
) -> Result<Vec<TransferCell>> {
    let bounds = parse_cell_range(range)?;
    let origin = CellCoord::parse(start)?;
    let rows = bounds.1.row - bounds.0.row;
    let columns = bounds.1.col - bounds.0.col;
    ensure!(
        origin.row + rows <= WorksheetAxis::Rows.limit()
            && origin.col + columns <= WorksheetAxis::Columns.limit(),
        "destination range exceeds worksheet bounds"
    );
    ensure!(
        (u64::from(rows) + 1) * (u64::from(columns) + 1) <= MAX_TRANSFER_CELLS,
        "range exceeds cell budget"
    );
    let part = &editor.sheet(sheet)?.part;
    let xml = part_text(&editor.parts, part)?;
    let document = Document::parse(&xml).context("parse source worksheet")?;
    let grid =
        child(document.root_element(), "sheetData").context("source has no worksheet grid")?;
    let strings_xml = editor
        .shared_strings_part
        .as_ref()
        .map(|name| part_text(&editor.parts, name))
        .transpose()?;
    let strings_doc = strings_xml.as_deref().map(Document::parse).transpose()?;
    let strings = strings_doc
        .as_ref()
        .map(|doc| string_items(doc).collect::<Vec<_>>());
    let styles_xml = if options.values {
        editor
            .styles_part
            .as_ref()
            .map(|part| part_text(&editor.parts, part))
            .transpose()?
    } else {
        None
    };
    let styles_doc = styles_xml.as_deref().map(Document::parse).transpose()?;
    let types = SourceTypes {
        strings: strings.as_deref(),
        styles: styles_doc.as_ref().map(Document::root_element),
        shared: options
            .formulas
            .then(|| shared_formula_edit::MemberFormulaIndex::from_worksheet(&document))
            .transpose()?,
        date_1904: date_1904(editor)?,
    };
    let mut cells = BTreeMap::new();
    for row in grid
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "row")))
    {
        let number: u32 = row.attribute("r").context("row has no address")?.parse()?;
        if !(bounds.0.row..=bounds.1.row).contains(&number) {
            continue;
        }
        for cell in row
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "c")))
        {
            let coord = CellCoord::parse(cell.attribute("r").context("cell has no address")?)?;
            if !(bounds.0.col..=bounds.1.col).contains(&coord.col) {
                continue;
            }
            ensure!(coord.row == number, "inconsistent source cell address");
            ensure!(
                cells.insert((coord.row, coord.col), cell).is_none(),
                "duplicate source cell"
            );
        }
    }
    let mut snapshots = Vec::new();
    for row in bounds.0.row..=bounds.1.row {
        for col in bounds.0.col..=bounds.1.col {
            let source_cell = cells.get(&(row, col)).copied();
            let destination = CellCoord {
                row: origin.row + row - bounds.0.row,
                col: origin.col + col - bounds.0.col,
            };
            let Some(snapshot) = transfer_cell(
                source_cell,
                &types,
                CellCoord { row, col },
                destination,
                options,
                formula_scope,
            )?
            else {
                continue;
            };
            snapshots.push(TransferCell {
                value: XlsxAppendCell {
                    sheet: target.to_owned(),
                    address: destination.reference(),
                    value: snapshot.0,
                },
                style: snapshot.1,
                cache: snapshot.2,
            });
        }
    }
    Ok(snapshots)
}

fn transfer_cell(
    cell: Option<Node<'_, '_>>,
    types: &SourceTypes<'_, '_>,
    source: CellCoord,
    target: CellCoord,
    options: TransferOptions,
    formula_scope: Option<&ImportFormulaScope<'_>>,
) -> Result<Option<(XlsxAppendValue, Option<usize>, Option<CellValue>)>> {
    let style = if options.styles && (!options.profile.is_static_print() || cell.is_some()) {
        Some(
            cell.and_then(|node| node.attribute("s"))
                .map(str::parse::<usize>)
                .transpose()?
                .unwrap_or(0),
        )
    } else {
        None
    };
    let mut cache = None;
    let value = if let Some(cell) = cell {
        let formula = child(cell, "f");
        ensure!(
            (cell.attribute("cm").is_none() || (!options.formulas && formula.is_some()))
                && cell.attribute("vm").is_none()
                && child(cell, "extLst").is_none(),
            "unsupported source cell metadata at {}",
            source.reference()
        );
        ensure!(
            !options.formulas
                || formula
                    .and_then(|value| value.attribute("t"))
                    .is_none_or(|kind| matches!(kind, "normal" | "shared")),
            "unsupported array or data table transfer at {}",
            source.reference()
        );
        let record = read_cell_record(
            cell,
            || match &types.shared {
                Some(shared) => shared.formula(source),
                None => Ok(String::new()),
            },
            |index, _| {
                Ok(Some(rich_string_payload(
                    *types
                        .strings
                        .and_then(|items| items.get(index))
                        .context("source shared string missing")?,
                )?))
            },
        )?;
        match record.formula.as_deref() {
            Some(formula) if options.formulas => {
                if let Some(scope) = formula_scope {
                    for name in formula_refs::transfer_sheet_names(formula)? {
                        ensure!(
                            scope.source.sheet(&name).is_ok()
                                && scope
                                    .targets
                                    .iter()
                                    .any(|sheet| sheet.eq_ignore_ascii_case(&name)),
                            "unresolved worksheet {name:?} in cross-workbook formula transfer"
                        );
                    }
                }
                let copied = formula_refs::copy_formula(
                    formula,
                    i64::from(target.row) - i64::from(source.row),
                    i64::from(target.col) - i64::from(source.col),
                )?;
                if formula_scope.is_some_and(|scope| scope.preserve_caches) {
                    let typed = transfer_value(record, options)?;
                    if !matches!(typed, CellValue::Blank) {
                        cache = Some(typed);
                    }
                }
                XlsxAppendValue::Formula(copied)
            }
            _ if options.values => transfer_payload(record, cell, types, options)?,
            _ => XlsxAppendValue::Literal(CellValue::Blank),
        }
    } else {
        XlsxAppendValue::Literal(CellValue::Blank)
    };
    if matches!(value, XlsxAppendValue::Literal(CellValue::Blank))
        && style.is_none()
        && !options.blanks
    {
        return Ok(None);
    }
    Ok(Some((value, style, cache)))
}

fn transfer_payload(
    record: CellRecord,
    source: Node<'_, '_>,
    types: &SourceTypes<'_, '_>,
    options: TransferOptions,
) -> Result<XlsxAppendValue> {
    if options.profile.is_static_print()
        && record.formula.is_some()
        && record.value.as_deref() == Some("")
    {
        return Ok(XlsxAppendValue::Literal(CellValue::Blank));
    }
    let kind = record.value_type.as_deref();
    if let Some(value) = record.value.as_deref().filter(|value| !value.is_empty()) {
        let iso_date = kind == Some("d");
        let is_numeric = matches!(kind, None | Some("n"));
        let is_date = if is_numeric && !options.styles {
            if let Some(root) = types.styles {
                let index = source
                    .attribute("s")
                    .map(str::parse::<usize>)
                    .transpose()?
                    .unwrap_or(0);
                let (id, code) = number_format(root, cell_format(root, index)?)?;
                date_format(id, code)
            } else {
                false
            }
        } else {
            false
        };
        if iso_date || is_date {
            let serial = if iso_date {
                iso_date_serial(value, types.date_1904)?
                    .context("unsupported ISO date")?
                    .to_string()
            } else {
                value.to_owned()
            };
            let format = if iso_date && !value.contains(['T', ' ']) {
                "yyyy-mm-dd"
            } else if !iso_date && (0.0..1.0).contains(&value.parse::<f64>()?) {
                "h:mm:ss"
            } else {
                "yyyy-mm-dd h:mm:ss"
            };
            return Ok(XlsxAppendValue::DateTime {
                serial,
                number_format: format.to_owned(),
            });
        }
    }
    Ok(XlsxAppendValue::Literal(transfer_value(record, options)?))
}

fn transfer_value(record: CellRecord, options: TransferOptions) -> Result<CellValue> {
    let Some(value) = record.value else {
        return Ok(CellValue::Blank);
    };
    Ok(match record.value_type.as_deref() {
        None | Some("n") if value.is_empty() => CellValue::Blank,
        None | Some("n") => {
            let number: f64 = value.parse().context("invalid source numeric cell")?;
            ensure!(number.is_finite(), "nonfinite numeric source cell");
            if options.hide_zero && number == 0.0 {
                CellValue::Blank
            } else {
                CellValue::Number(if options.profile.is_static_print() {
                    format!("{number:.15e}")
                } else {
                    value
                })
            }
        }
        Some("inlineStr" | "s" | "str") => CellValue::Text(value),
        Some("b") if value == "1" || value == "true" => CellValue::Boolean(true),
        Some("b") if value == "0" || value == "false" => {
            if options.hide_zero && !options.profile.is_static_print() {
                CellValue::Blank
            } else {
                CellValue::Boolean(false)
            }
        }
        Some("e") => CellValue::Error(value),
        kind => bail!("unsupported source cell value type {kind:?}"),
    })
}

fn child<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    node.children()
        .find(|child| child.has_tag_name((MAIN_NS, name)))
}

fn date_1904(editor: &XlsxEditor) -> Result<bool> {
    let xml = part_text(&editor.parts, &editor.workbook_part)?;
    let doc = Document::parse(&xml)?;
    Ok(matches!(
        child(doc.root_element(), "workbookPr").and_then(|node| node.attribute("date1904")),
        Some("1" | "true")
    ))
}

fn theme_xml(editor: &XlsxEditor) -> Result<Option<String>> {
    let relations = part_text(
        &editor.parts,
        &relationships_part_path(&editor.workbook_part),
    )?;
    let doc = Document::parse(&relations)?;
    let mut themes = doc.root_element().children().filter(|node| {
        node.has_tag_name("Relationship")
            && node
                .attribute("Type")
                .is_some_and(|kind| kind.ends_with("/theme"))
    });
    let Some(theme) = themes.next() else {
        return Ok(None);
    };
    ensure!(
        themes.next().is_none() && theme.attribute("TargetMode") != Some("External"),
        "unsupported workbook theme relationships"
    );
    let target = theme.attribute("Target").context("theme path is missing")?;
    let part = resolve_part_target(&editor.workbook_part, target)?;
    Ok(Some(part_text(&editor.parts, &part)?))
}
