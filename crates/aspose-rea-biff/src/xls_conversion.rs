//! Limited BIFF8-to-OOXML conversion using the project's pinned open source
//! Calamine reader and rust_xlsxwriter writer.
//!
//! This exports values, formula text/results, merge declarations independently
//! of stored anchor/child values, sheet names, and workbook-scoped defined names. Print setup
//! (paper size, orientation, scale/fit, page start, margins, header, footer),
//! column widths, and hidden columns are carried over by the BIFF8 record
//! reader in [`crate::biff_records`]. Basic cell styles are mapped separately;
//! complete style inheritance and other record-level fidelity
//! remain unverified. Policies still inherited from Spire are explicitly marked;
//! typed text caches follow the separately frozen Aspose 26.10.0 matrix.

use crate::biff_records::{self, PageSetupRecord, SheetPrintLayout};
use crate::{CellValue, XlsxEditor};
use anyhow::{ensure, Context, Result};
use calamine::{CellErrorType, Data, Reader, Xls};
use rust_xlsxwriter::{Format, Formula, Workbook, Worksheet};
use std::{
    collections::{BTreeMap, BTreeSet},
    fmt::Write,
    io::Cursor,
    path::Path,
};

#[path = "xls_calculation_chain.rs"]
mod calculation_chain;

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct XlsConversionSummary {
    pub source_comments: usize,
    pub written_comments: usize,
    pub comment_gap_fields: usize,
    pub source_pictures: usize,
    pub written_pictures: usize,
    pub picture_gap_fields: usize,
    pub source_embedded_charts: usize,
    pub written_embedded_charts: usize,
    pub unimplemented_embedded_charts: usize,
    pub date_system_1904: bool,
    pub converted_font_cells: usize,
    pub source_font_records: usize,
    pub converted_font_xfs: usize,
    pub converted_fill_cells: usize,
    pub converted_fill_records: usize,
    pub styled_blank_cells: usize,
    pub converted_border_cells: usize,
    pub converted_border_records: usize,
    pub converted_alignment_cells: usize,
    pub source_extended_font_xfs: usize,
    pub theme_colors_mapped: bool,
    pub sheet_count: usize,
    pub value_cell_count: usize,
    pub formula_cell_count: usize,
    pub merged_range_count: usize,
    pub ignored_single_cell_merges: usize,
    pub error_cells_written_as_text: usize,
    pub error_cells_written_as_errors: usize,
    /// Spire 16.7.0 literal BOOLERR 0x2B conversion policy, observed separately
    /// from formula caches. Keep the count visible instead of silently losing it.
    pub getting_data_errors_mapped_to_blank: usize,
    pub formula_cache_patches: usize,
    pub formula_text_caches_mapped_to_errors: usize,
    pub getting_data_formula_caches_mapped_to_blank: usize,
    pub datetime_cells_written_as_serial: usize,
    pub sheets_with_print_config: usize,
    pub column_width_entries: usize,
    pub print_area_count: usize,
    pub print_title_count: usize,
    pub skipped_builtin_names: usize,
    pub source_shared_string_entries: usize,
    pub source_rich_string_entries: usize,
    pub mapped_shared_string_cells: usize,
    pub rebound_shared_string_cells: usize,
    pub rich_text_cells: usize,
    pub omitted_phonetic_string_entries: usize,
    pub shared_formula_groups: usize,
    pub shared_formula_cells: usize,
    pub array_formula_groups: usize,
    pub array_formula_cells: usize,
    pub ordinary_3d_cells: usize,
    pub ordinary_3d_tokens: usize,
    pub ordinary_3d_independent_texts: usize,
    pub ordinary_3d_unqualified: usize,
    pub ordinary_3d_shared_skipped: usize,
    pub ordinary_literal_text_overrides: usize,
    pub ordinary_3d_biff8: bool,
}

/// Convert basic BIFF8 workbook content into a new `.xlsx` file.
///
/// The destination must not already exist. This is a format-conversion
/// prototype, not a fidelity-preserving workbook editor.
pub fn convert_xls_to_xlsx(
    input: impl AsRef<Path>,
    output: impl AsRef<Path>,
) -> Result<XlsConversionSummary> {
    let input = input.as_ref();
    let output = output.as_ref();
    ensure!(
        input
            .extension()
            .and_then(|value| value.to_str())
            .is_some_and(|value| value.eq_ignore_ascii_case("xls")),
        "BIFF8 converter accepts .xls input only"
    );
    ensure!(
        output
            .extension()
            .and_then(|value| value.to_str())
            .is_some_and(|value| value.eq_ignore_ascii_case("xlsx")),
        "BIFF8 converter requires a .xlsx output path"
    );
    ensure!(
        !output.exists(),
        "refusing to overwrite existing output {}",
        output.display()
    );

    let mut ordinary = crate::xls_3d_formula::Ordinary3d::prepare(input).with_context(|| {
        format!(
            "prepare independent 3D formula text for {}",
            input.display()
        )
    })?;
    ensure!(
        ordinary.workbook_before.len() == ordinary.workbook_after.len(),
        "3D adapter changed Workbook stream size"
    );
    for issue in &ordinary.unqualified {
        eprintln!(
            "ordinary-formula-unqualified sheet={:?} row={} col={} reason={:?}",
            issue.sheet,
            issue.row + 1,
            issue.col + 1,
            issue.reason
        );
    }
    // The memory adapter changes only expression-reader operands. FormulaValue,
    // styles and all non-token bytes remain the original source bytes. No
    // scratch XLS is saved and no formula calculation occurs.
    let mut source: Xls<_> = Xls::new(Cursor::new(std::mem::take(&mut ordinary.reader_bytes)))
        .with_context(|| {
            format!(
                "open source caches and adapted formula text for {}",
                input.display()
            )
        })?;
    let sheet_names = source.sheet_names();
    ensure!(!sheet_names.is_empty(), "BIFF8 workbook has no worksheets");

    let workbook_data = biff_records::read_workbook(input)
        .with_context(|| format!("read BIFF8 workbook records from {}", input.display()))?;
    let mut charts = if workbook_data
        .as_ref()
        .is_some_and(|data| !data.embedded_charts.is_empty())
    {
        match crate::xls_chart_source::read(input) {
            Ok(charts) => Some(charts),
            Err(error) => {
                eprintln!("chart-open reason={error:#}");
                None
            }
        }
    } else {
        None
    };
    let calculation_settings = crate::xls_calculation_conversion::read(input)
        .context("read source calculation settings without changing formula caches")?;
    let sheet_identities = crate::xls_sheet_identity::read(input)
        .context("read source worksheet identities and tab state")?;
    let workbook_tabs = sheet_identities
        .as_ref()
        .and_then(|identities| identities.workbook_tabs(&sheet_names));
    if let Some(data) = &workbook_data {
        crate::xls_font_conversion::validate(data)?;
        crate::xls_fill_conversion::validate(&data.styles)?;
        crate::xls_border_conversion::validate(&data.styles)?;
        crate::xls_alignment_conversion::validate(&data.styles)?;
        crate::xls_xfext_conversion::validate(&data.styles)?;
        crate::xls_numfmt_conversion::prepare(&data.styles, "")?;
        crate::xls_style_conversion::validate(&data.styles)?;
        crate::xls_text_conversion::validate(data)?;
    }
    let layout = workbook_data.as_ref().map(|workbook| &workbook.layout);
    let arrays = crate::xls_array_conversion::Arrays::prepare(input)?;
    let shared = crate::xls_shared_conversion::SharedFormulas::prepare(input, &arrays)?;
    let formula_results = crate::xls_formula_result::FormulaResults::read(input)?;
    let numeric_text = crate::xls_number_text::Numbers::read(input)?;
    let hyperlinks =
        crate::xls_hyperlink_conversion::Hyperlinks::read(input, workbook_data.as_ref())?;
    let custom_names = ordinary.defined_names()?;
    let imported_columns = crate::xls_upper_column_conversion::ImportedColumns::read(input)?;
    let pictures = crate::xls_picture_source::Pictures::read(
        input,
        &imported_columns,
        workbook_data.as_ref().map(|data| &data.styles),
    )?;
    let comments = crate::xls_comment_source::Comments::read(input, workbook_data.as_ref())?;
    let form_controls = crate::xls_form_control_conversion::FormControls::read(
        input,
        workbook_data.as_ref().map(|data| &data.styles),
    )?;
    let column_xfs = imported_columns.default_tail_xfs();
    ensure!(
        column_xfs.is_empty() || workbook_data.is_some(),
        "COLINFO default tail requires BIFF cell style data"
    );
    let validations =
        crate::xls_validation_conversion::Validations::read(input, workbook_data.as_ref())?;
    let mut format_cache: std::collections::BTreeMap<u16, Format> =
        std::collections::BTreeMap::new();

    // Qualified BIFF8 names use original Lbl bytes, including compound print
    // titles and source ordering. Keep the existing string-based print path
    // only for inputs without that source adapter.
    let mut print_areas: Vec<(String, String)> = Vec::new();
    let mut print_title_rows: Vec<(String, String)> = Vec::new();
    let mut print_title_cols: Vec<(String, String)> = Vec::new();
    let mut skipped_builtin_names = 0usize;
    for (name, formula) in source
        .defined_names()
        .iter()
        .filter(|_| custom_names.is_none())
    {
        let formula = formula.strip_prefix('=').unwrap_or(formula);
        let builtin = name.chars().next().is_some_and(|c| c.is_control());
        if !builtin {
            continue;
        }
        match name.as_str() {
            BIFF_NAME_PRINT_AREA => match sheet_scoped_range(formula) {
                Some((sheet, range)) if !range.contains(',') => {
                    print_areas.push((sheet.to_owned(), range.to_owned()));
                }
                _ => skipped_builtin_names += 1,
            },
            BIFF_NAME_PRINT_TITLES => {
                let scoped = sheet_scoped_range(formula);
                let Some((sheet, rest)) = scoped else {
                    skipped_builtin_names += 1;
                    continue;
                };
                let mut mapped = false;
                for part in rest.split(',') {
                    let part = part.trim();
                    let range = part
                        .rsplit_once('!')
                        .map(|(_, range)| range)
                        .unwrap_or(part);
                    match classify_title_range(range) {
                        Some(TitleRange::Rows(rows)) => {
                            print_title_rows.push((sheet.to_owned(), rows));
                            mapped = true;
                        }
                        Some(TitleRange::Cols(cols)) => {
                            print_title_cols.push((sheet.to_owned(), cols));
                            mapped = true;
                        }
                        None => {}
                    }
                }
                if !mapped {
                    skipped_builtin_names += 1;
                }
            }
            _ => skipped_builtin_names += 1,
        }
    }

    let mut destination = Workbook::new();
    if let Some(identities) = &sheet_identities {
        identities.write_custom_properties(&mut destination);
    }
    let dimensions = crate::xls_dimensions_conversion::read(input)?;
    let row_xfs = dimensions
        .values()
        .flat_map(|layout| layout.row_style_xfs())
        .collect::<BTreeSet<_>>();
    ensure!(
        row_xfs.is_empty() || workbook_data.is_some(),
        "ROW styles require BIFF cell style data"
    );
    let mut summary = XlsConversionSummary {
        sheet_count: sheet_names.len(),
        date_system_1904: layout.is_some_and(|layout| layout.date_1904),
        ordinary_3d_cells: ordinary.patched_cells,
        ordinary_3d_tokens: ordinary.patched_tokens,
        ordinary_3d_independent_texts: ordinary.independently_rendered_cells,
        ordinary_3d_unqualified: ordinary.unqualified_formulas,
        ordinary_3d_shared_skipped: ordinary.shared_formulas_skipped,
        ordinary_literal_text_overrides: ordinary.literal_overrides,
        ordinary_3d_biff8: ordinary.is_biff8,
        ..XlsConversionSummary::default()
    };
    summary.skipped_builtin_names = skipped_builtin_names;
    (summary.shared_formula_groups, summary.shared_formula_cells) = shared.counts();
    (summary.array_formula_groups, summary.array_formula_cells) = arrays.counts();
    if let Some(data) = &workbook_data {
        summary.source_shared_string_entries = data.shared_strings.strings.len();
        summary.source_embedded_charts = data.embedded_charts.len();
        summary.unimplemented_embedded_charts = data.embedded_charts.len();
        summary.source_rich_string_entries = data
            .shared_strings
            .strings
            .iter()
            .filter(|s| s.runs.as_ref().is_some_and(|r| !r.is_empty()))
            .count();
        summary.omitted_phonetic_string_entries = data
            .shared_strings
            .strings
            .iter()
            .filter(|s| s.extension.as_ref().is_some_and(|r| !r.is_empty()))
            .count();
    }
    // Preserve imported page setup and exact column widths after native writing.
    let mut print_settings = Vec::new();
    let mut explicit_default_blanks = BTreeMap::<&str, BTreeSet<(u32, u32)>>::new();
    let mut column_width_patches: Vec<(String, u32, f64)> = Vec::new();
    let mut error_patches: Vec<(String, String, String)> = Vec::new();
    let mut formula_cache_patches: Vec<(String, String, CellValue)> = Vec::new();
    let mut scalar_xlookups: BTreeMap<String, Vec<(crate::CellCoord, String)>> = BTreeMap::new();
    let mut merge_patches = Vec::new();

    for (sheet_index, sheet_name) in sheet_names.iter().enumerate() {
        let values = source
            .worksheet_range(sheet_name)
            .with_context(|| format!("read BIFF8 values from worksheet {sheet_name:?}"))?;
        if let Some(charts) = &mut charts {
            charts.classify_categories(sheet_name, &values);
        }
        let formulas = source
            .worksheet_formula(sheet_name)
            .with_context(|| format!("read BIFF8 formulas from worksheet {sheet_name:?}"))?;
        let merges = source
            .merge_cells_by_sheet_name(sheet_name)
            .with_context(|| format!("read BIFF8 merged ranges from worksheet {sheet_name:?}"))?;

        let worksheet = destination.add_worksheet();
        worksheet
            .set_name(sheet_name)
            .with_context(|| format!("create output worksheet {sheet_name:?}"))?;
        if let Some(tabs) = &workbook_tabs {
            worksheet.set_selected(tabs.selected[sheet_index]);
            worksheet.set_active(tabs.active == sheet_index);
        }
        let layout_entry = layout.as_ref().and_then(|layout| layout.find(sheet_name));
        let cell_xfes = workbook_data.as_ref().and_then(|workbook| {
            workbook
                .cell_xfes
                .iter()
                .find(|(name, _)| name == sheet_name)
                .map(|(_, map)| map)
        });
        let shared_string_refs = workbook_data.as_ref().and_then(|data| {
            data.cell_shared_string_refs
                .iter()
                .find(|(name, _)| name == sheet_name)
                .map(|(_, refs)| refs)
        });
        for (sheet, range) in &print_areas {
            if sheet == sheet_name {
                if let Some((first_row, first_col, last_row, last_col)) = parse_area_range(range) {
                    worksheet
                        .set_print_area(first_row, first_col, last_row, last_col)
                        .with_context(|| {
                            format!("set print area {range:?} on worksheet {sheet_name:?}")
                        })?;
                    summary.print_area_count += 1;
                }
            }
        }
        for (sheet, rows) in &print_title_rows {
            if sheet == sheet_name {
                if let Some((first_row, last_row)) = parse_row_range(rows) {
                    worksheet
                        .set_repeat_rows(first_row, last_row)
                        .with_context(|| {
                            format!("set repeat rows {rows:?} on worksheet {sheet_name:?}")
                        })?;
                    summary.print_title_count += 1;
                }
            }
        }
        for (sheet, cols) in &print_title_cols {
            if sheet == sheet_name {
                if let Some((first_col, last_col)) = parse_col_range(cols) {
                    worksheet
                        .set_repeat_columns(first_col, last_col)
                        .with_context(|| {
                            format!("set repeat columns {cols:?} on worksheet {sheet_name:?}")
                        })?;
                    summary.print_title_count += 1;
                }
            }
        }
        if let Some(names) = &custom_names {
            let (areas, titles) = names.write_print_settings(sheet_name, worksheet)?;
            summary.print_area_count += areas;
            summary.print_title_count += titles;
        }
        if let Some(entry) = layout_entry {
            let width_patches = apply_biff_print_layout(
                worksheet,
                &entry.print,
                !imported_columns.imports_sheet(sheet_name),
            )
            .with_context(|| format!("apply BIFF print layout to worksheet {sheet_name:?}"))?;
            summary.column_width_entries += entry.print.columns.len();
            if entry.print.setup.is_some() || !entry.print.columns.is_empty() {
                summary.sheets_with_print_config += 1;
            }
            if entry.print.setup.is_some()
                || entry.print.print_gridlines
                || entry.print.print_headings
                || needs_header_footer_overlay(&entry.print)
                || entry
                    .print
                    .row_breaks
                    .as_ref()
                    .is_some_and(|breaks| !breaks.is_empty())
                || entry
                    .print
                    .column_breaks
                    .as_ref()
                    .is_some_and(|breaks| !breaks.is_empty())
            {
                print_settings.push((sheet_name.as_str(), &entry.print));
            }
            for (column, width) in width_patches {
                column_width_patches.push((sheet_name.clone(), column, width));
            }
        }

        let mut imported_merges: Vec<_> = merges
            .iter()
            .map(|r| crate::xls_merge_conversion::MergeRegion {
                first_row: r.start.0,
                first_col: r.start.1,
                last_row: r.end.0,
                last_col: r.end.1,
            })
            .collect();
        crate::xls_merge_conversion::validate(&imported_merges)?;
        // DYNAMIC: Spire drops one-cell markers but keeps their stored values.
        summary.ignored_single_cell_merges +=
            imported_merges.iter().filter(|r| r.single_cell()).count();
        imported_merges.retain(|r| !r.single_cell());
        summary.merged_range_count += imported_merges.len();
        if !imported_merges.is_empty() {
            merge_patches.push((sheet_name.clone(), imported_merges));
        }

        let mut positions = BTreeSet::new();
        let value_start = values.start().unwrap_or((0, 0));
        positions.extend(
            values
                .used_cells()
                .map(|(row, col, _)| (value_start.0 + row as u32, value_start.1 + col as u32)),
        );
        let formula_start = formulas.start().unwrap_or((0, 0));
        positions.extend(
            formulas
                .used_cells()
                .filter(|(_, _, formula)| !formula.is_empty())
                .map(|(row, col, _)| (formula_start.0 + row as u32, formula_start.1 + col as u32)),
        );

        if let Some(map) = cell_xfes {
            positions.extend(map.keys().copied());
        }
        positions.extend(arrays.positions(sheet_name));
        for (row, col) in positions {
            if arrays.contains(sheet_name, row, col) {
                let column = u16::try_from(col).context("array column exceeds XLSX limits")?;
                let format = cell_format(
                    workbook_data.as_ref(),
                    cell_xfes,
                    &mut format_cache,
                    row,
                    column,
                );
                // Keep the cell style in this placeholder. The bound array
                // declaration and its source cache are written together later.
                worksheet.write_blank(row, column, &format)?;
                summary.formula_cell_count += 1;
                continue;
            }
            let formula = shared
                .formulas
                .get(sheet_name)
                .and_then(|m| m.get(&(row, col)))
                .or_else(|| formulas.get_value((row, col)))
                .filter(|value| !value.is_empty());
            let empty = Data::Empty;
            let value = values.get_value((row, col)).unwrap_or(&empty);
            let col = u16::try_from(col).context("cell column index exceeds XLSX limits")?;
            let independent_formula = formula
                .map(|text| ordinary.resolve_for_xlsx(sheet_name, row, u32::from(col), text))
                .transpose()?;
            if let Some(formula) = independent_formula {
                let formula = formula.strip_prefix('=').unwrap_or(&formula);
                ensure!(
                    !(formula == "#GETTING_DATA" && matches!(value, Data::Error(CellErrorType::GettingData))),
                    "UNSUPPORTED: scalar PtgErr 0x2B is not preserved by Spire 16.7.0 (formula becomes '='); refusing that invalid mapping"
                );
                ensure!(
                    !formula.starts_with('{') && !formula.contains("{Ptg"),
                    "array or unresolved BIFF formula at {}!R{}C{} is unsupported",
                    sheet_name,
                    row + 1,
                    col + 1
                );
                let result = formula_result(value, &mut summary);
                let cache =
                    if formula_results.is_source_blank(sheet_name, row, u32::from(col), value)? {
                        Some(CellValue::Blank)
                    } else {
                        aspose_formula_cache_patch(value, &mut summary)
                    };
                if let Some(cache) = cache {
                    formula_cache_patches.push((
                        sheet_name.clone(),
                        format!(
                            "{}{}",
                            crate::CellCoord::column_name(u32::from(col) + 1),
                            row + 1
                        ),
                        cache,
                    ));
                    summary.formula_cache_patches += 1;
                }
                let format = cell_format(
                    workbook_data.as_ref(),
                    cell_xfes,
                    &mut format_cache,
                    row,
                    col,
                );
                // XlsxWriter classifies XLOOKUP as a dynamic array. The
                // source FORMULA is scalar, so reserve a normal <f> and
                // change only its text on the generated workbook.
                let writer_formula = if ordinary.is_scalar_xlookup(sheet_name, row, u32::from(col))
                {
                    scalar_xlookups
                        .entry(sheet_name.clone())
                        .or_default()
                        .push((
                            crate::CellCoord {
                                row: row + 1,
                                col: u32::from(col) + 1,
                            },
                            formula.to_owned(),
                        ));
                    "0"
                } else {
                    formula
                };
                worksheet
                    .write_formula_with_format(
                        row,
                        col,
                        Formula::new(writer_formula).set_result(result),
                        &format,
                    )
                    .with_context(|| {
                        format!("write formula {sheet_name}!R{}C{}", row + 1, col + 1)
                    })?;
                summary.formula_cell_count += 1;
                continue;
            }

            let format = cell_format(
                workbook_data.as_ref(),
                cell_xfes,
                &mut format_cache,
                row,
                col,
            );
            // Preserve physical LABELSST identity, including an explicit empty
            // string. Rich runs and UTF-16 serialization are rebound after save.
            if let Some(&index) =
                shared_string_refs.and_then(|refs| refs.get(&(row, u32::from(col))))
            {
                let text = &workbook_data.as_ref().unwrap().shared_strings.strings[index as usize];
                worksheet.write_string_with_format(
                    row,
                    col,
                    String::from_utf16_lossy(&text.units),
                    &format,
                )?;
                summary.mapped_shared_string_cells += 1;
                summary.value_cell_count += 1;
                continue;
            }
            let written = match value {
                Data::Empty => {
                    if cell_xfes.and_then(|m| m.get(&(row, u32::from(col)))) == Some(&15) {
                        if !dimensions
                            .get(sheet_name)
                            .is_some_and(|layout| layout.preserve_default_blank(row, col))
                        {
                            continue;
                        }
                        explicit_default_blanks
                            .entry(sheet_name.as_str())
                            .or_default()
                            .insert((row, u32::from(col)));
                    }
                    worksheet.write_blank(row, col, &format)?;
                    summary.styled_blank_cells += 1;
                    false
                }
                Data::Int(value) => {
                    worksheet.write_number_with_format(row, col, *value as f64, &format)?;
                    true
                }
                Data::Float(value) => {
                    worksheet.write_number_with_format(row, col, *value, &format)?;
                    true
                }
                Data::String(value) => {
                    worksheet.write_string_with_format(row, col, value, &format)?;
                    true
                }
                Data::Bool(value) => {
                    worksheet.write_boolean_with_format(row, col, *value, &format)?;
                    true
                }
                Data::DateTime(value) => {
                    worksheet.write_number_with_format(row, col, value.as_f64(), &format)?;
                    summary.datetime_cells_written_as_serial += 1;
                    true
                }
                Data::DateTimeIso(value) | Data::DurationIso(value) => {
                    worksheet.write_string_with_format(row, col, value, &format)?;
                    true
                }
                Data::Error(value) => {
                    worksheet.write_blank(row, col, &format)?;
                    if *value == CellErrorType::GettingData {
                        // DYNAMIC: Aspose 26.10.0 maps literal BIFF 0x2B to #VALUE!.
                        error_patches.push((
                            sheet_name.clone(),
                            format!(
                                "{}{}",
                                crate::CellCoord::column_name(u32::from(col) + 1),
                                row + 1
                            ),
                            "#VALUE!".to_owned(),
                        ));
                        summary.error_cells_written_as_errors += 1;
                    } else {
                        error_patches.push((
                            sheet_name.clone(),
                            format!(
                                "{}{}",
                                crate::CellCoord::column_name(u32::from(col) + 1),
                                row + 1
                            ),
                            value.to_string(),
                        ));
                        summary.error_cells_written_as_errors += 1;
                    }
                    true
                }
            };
            summary.value_cell_count += usize::from(written);
        }
        // Apply row metadata after writing cells. rust_xlsxwriter's row-height
        // setter expands its current dimensions using the current minimum
        // column; before the first cell that minimum is column A, even when the
        // BIFF used range starts later.
        if let Some(dimensions) = dimensions.get(sheet_name) {
            dimensions.apply(worksheet)?;
        }
    }

    // The source adapter writes custom names and verifies the complete table,
    // including native print names generated by worksheet print settings.
    if let Some(names) = &custom_names {
        names.write(&mut destination)?;
    } else {
        for (name, formula) in source.defined_names() {
            if name.chars().next().is_some_and(|c| c.is_control()) {
                continue;
            }
            let formula = formula.strip_prefix('=').unwrap_or(formula);
            destination
                .define_name(name, formula)
                .with_context(|| format!("write defined name {name:?}"))?;
        }
    }

    if let Err(error) = destination.save(output) {
        let _ = std::fs::remove_file(output);
        return Err(error).with_context(|| format!("save converted workbook {}", output.display()));
    }

    if !validations.is_empty()
        || comments.source_count != 0
        || !hyperlinks.is_empty()
        || pictures.source_count != 0
        || !pictures.media.is_empty()
        || !pictures.shapes.is_empty()
        || !print_settings.is_empty()
        || !column_width_patches.is_empty()
        || !imported_columns.is_empty()
        || !error_patches.is_empty()
        || !formula_cache_patches.is_empty()
        || summary.date_system_1904
        || workbook_data.is_some()
        || !merge_patches.is_empty()
        || dimensions.values().any(|layout| layout.has_view_layout())
        || summary.value_cell_count != 0
        || summary.formula_cell_count != 0
        || custom_names.as_ref().is_some_and(|names| !names.is_empty())
    {
        // Resolve the output path before reopening; the editor saves the
        // patched package beside it.
        let output = output.canonicalize().with_context(|| {
            format!(
                "resolve converted workbook {} for layout patch",
                output.display()
            )
        })?;
        let mut editor = XlsxEditor::open_generated(&output, &sheet_names)
            .with_context(|| format!("reopen {} for layout patch", output.display()))?;
        if let Some(settings) = &calculation_settings {
            editor.preserve_calculation_settings(settings)?;
        }
        if let Some(identities) = &sheet_identities {
            editor.preserve_sheet_identities(identities)?;
            editor.preserve_workbook_options(identities, workbook_tabs)?;
        }
        for (sheet, dimensions) in &dimensions {
            if sheet_names.contains(sheet) {
                dimensions.patch_heights(&mut editor, sheet)?;
            }
        }
        if summary.date_system_1904 {
            editor.set_date_system_1904(true)?;
        }
        for (sheet_name, reference, token) in &error_patches {
            editor.set_cell_value(sheet_name, reference, CellValue::Error(token.clone()))?;
        }
        for (sheet, patches) in scalar_xlookups {
            patch_scalar_xlookups(&mut editor, &sheet, patches)?;
        }
        for (sheet_name, reference, cache) in &formula_cache_patches {
            editor.set_formula_cache(sheet_name, reference, cache.clone())?;
        }
        patch_print_and_column_layout(
            &mut editor,
            &sheet_names,
            &print_settings,
            &column_width_patches,
            &imported_columns,
        )?;
        imported_columns.apply(&mut editor)?;
        let mut layout_styles = BTreeMap::new();
        if let Some(data) = &workbook_data {
            let (fonts, styles) = editor.apply_biff_cell_styles(
                data,
                &column_xfs,
                &row_xfs,
                &explicit_default_blanks,
            )?;
            imported_columns.apply_default_tails(&mut editor, &styles)?;
            layout_styles = styles;
            summary.converted_font_cells = fonts.cells;
            summary.source_font_records = fonts.fonts;
            summary.converted_font_xfs = fonts.xfs;
            summary.converted_fill_cells = fonts.cells;
            summary.converted_fill_records = fonts.fills;
            summary.converted_border_cells = fonts.cells;
            summary.converted_border_records = fonts.borders;
            summary.converted_alignment_cells = fonts.cells;
            summary.source_extended_font_xfs = fonts.extended_font_xfs;
            summary.theme_colors_mapped = editor.import_biff_theme_colors(&data.styles)?;
            let strings = editor.apply_biff_shared_strings(data)?;
            summary.rebound_shared_string_cells = strings.rebound_cells;
            summary.rich_text_cells = strings.rich_cells;
            data.protection.apply(&mut editor)?;
        }
        // Declarations follow value/cache edits; existing-file merge guards
        // remain unchanged, including protection against non-anchor edits.
        for (sheet, regions) in &merge_patches {
            editor.set_imported_merges(sheet, regions)?;
        }
        shared.apply(&mut editor)?;
        // The numeric patch checks scalar formula identity by its f element.
        // Write array caches afterwards, using their validated PtgExp bindings.
        editor.apply_conversion_numeric_text(&numeric_text)?;
        arrays.apply(&mut editor)?;
        formula_results.apply_calculate_cells(&mut editor)?;
        ordinary.apply_external_graph(&mut editor)?;
        if let Some(names) = &custom_names {
            names.apply(&mut editor)?;
        }
        hyperlinks.apply(&mut editor)?;
        validations.apply(&mut editor)?;
        let picture_summary = pictures.apply(&mut editor, &imported_columns)?;
        summary.source_pictures = picture_summary.source;
        summary.written_pictures = picture_summary.written;
        if let Some(charts) = &charts {
            summary.written_embedded_charts =
                crate::xls_chart_conversion::write(&mut editor, charts, &picture_summary.drawings)?;
            summary.unimplemented_embedded_charts = summary
                .source_embedded_charts
                .saturating_sub(summary.written_embedded_charts);
        }
        summary.picture_gap_fields = picture_summary.gaps;
        let comment_summary = comments.apply(&mut editor)?;
        summary.source_comments = comment_summary.source;
        summary.written_comments = comment_summary.written;
        summary.comment_gap_fields = comment_summary.gaps;
        let mut pending_bottom = false;
        for sheet in &sheet_names {
            if let Some(dimensions) = dimensions.get(sheet) {
                pending_bottom = dimensions.patch_row_layout(
                    &mut editor,
                    sheet,
                    workbook_data.as_ref(),
                    &layout_styles,
                    pending_bottom,
                )?;
            }
        }
        // The editor refuses to overwrite its own source path; write the
        // patched package beside it and move it into place atomically.
        let patched = output.with_extension("xlsx.patched");
        let _ = std::fs::remove_file(&patched);
        form_controls.apply(&mut editor, &picture_summary.drawings)?;
        crate::xls_printer_conversion::write(&mut editor, &print_settings)?;
        editor.rewrite_cr_defined_name_refs(true)?;
        if ordinary.is_biff8 {
            calculation_chain::write(&mut editor, &formula_results, &arrays)?;
        }
        editor.align_aspose_conversion_metadata()?;
        editor
            .save(&patched)
            .with_context(|| format!("save layout patch to {}", patched.display()))?;
        std::fs::rename(&patched, &output).with_context(|| {
            format!(
                "move patched workbook {} over {}",
                patched.display(),
                output.display()
            )
        })?;
    }
    Ok(summary)
}

/// Applies BIFF8 print setup, centering, and hidden-column flags to a freshly
/// created output worksheet, returning the column widths that must be patched
/// after save for exact passthrough. Values follow the published record
/// layouts; the writer's fit-to-page and scale modes are mutually exclusive,
/// matching BIFF semantics via the WSBOOL `fFitToPage` flag.
fn apply_biff_print_layout(
    worksheet: &mut Worksheet,
    print: &SheetPrintLayout,
    write_legacy_columns: bool,
) -> Result<Vec<(u32, f64)>> {
    if let Some(setup) = &print.setup {
        if !setup.printer_settings_undefined() {
            ensure!(
                setup.paper_size <= u8::MAX.into(),
                "UNSUPPORTED: configured printer paper index {} needs a qualified printer setting",
                setup.paper_size
            );
        }
        if print.fit_to_page == Some(true) {
            worksheet.set_print_fit_to_pages(setup.fit_to_width, setup.fit_to_height);
        }
    }
    if let Some(margins) = print.margins {
        let (header, footer) = print.setup.as_ref().map_or((0.3, 0.3), |setup| {
            (setup.header_margin_in, setup.footer_margin_in)
        });
        worksheet.set_margins(
            margins.left,
            margins.right,
            margins.top,
            margins.bottom,
            header,
            footer,
        );
    }
    if let Some(header) = print.header.as_deref().filter(|header| !header.is_empty()) {
        // DYNAMIC: the fixed Aspose net48 conversion omits the Data-sheet
        // headerFooter element for the corresponding empty BIFF HEADER record.
        worksheet.set_header(header_with_default_section(header));
    }
    if let Some(footer) = print.footer.as_deref().filter(|footer| !footer.is_empty()) {
        // DYNAMIC: match the fixed Aspose output for an empty BIFF FOOTER
        // record; do not let the writer synthesize a centered blank string.
        worksheet.set_footer(header_with_default_section(footer));
    }
    if print.center_horizontally == Some(true) {
        worksheet.set_print_center_horizontally(true);
    }
    if print.center_vertically == Some(true) {
        worksheet.set_print_center_vertically(true);
    }
    let mut width_patches = Vec::new();
    if !write_legacy_columns {
        return Ok(width_patches);
    }
    for column in &print.columns {
        for index in column.first..=column.last {
            if column.hidden {
                worksheet
                    .set_column_hidden(index)
                    .with_context(|| format!("hide column {index}"))?;
            }
            if column.width_chars_256 > 0 {
                width_patches.push((
                    u32::from(index) + 1,
                    f64::from(column.width_chars_256) / 256.0,
                ));
            }
        }
    }
    Ok(width_patches)
}

fn needs_header_footer_overlay(print: &SheetPrintLayout) -> bool {
    if let Some(extended) = &print.extended_header_footer {
        extended.different_odd_even
            || extended.different_first
            || !extended.scale_with_doc
            || !extended.align_with_margins
    } else {
        // The fixed net48 XLS conversion uses alignWithMargins=0 for the
        // legacy record pair when either holds text and there is no extension.
        [&print.header, &print.footer]
            .into_iter()
            .any(|value| value.as_ref().is_some_and(|text| !text.is_empty()))
    }
}

// Print and width edits operate on worksheet metadata. Remove the unchanged
// sheetData payload while applying them so each edit only parses the layout.
fn patch_print_and_column_layout(
    editor: &mut XlsxEditor,
    sheet_names: &[String],
    print_settings: &[(&str, &SheetPrintLayout)],
    widths: &[(String, u32, f64)],
    imported_columns: &crate::xls_upper_column_conversion::ImportedColumns,
) -> Result<()> {
    let mut by_sheet = BTreeMap::<&str, Vec<(u32, f64)>>::new();
    for (sheet_name, column, width) in widths {
        if !imported_columns.contains_upper(sheet_name, *column) {
            by_sheet
                .entry(sheet_name)
                .or_default()
                .push((*column, *width));
        }
    }
    for sheet in sheet_names {
        let print = print_settings
            .iter()
            .find_map(|(name, layout)| (*name == sheet).then_some(*layout));
        let widths = by_sheet
            .get(sheet.as_str())
            .map(Vec::as_slice)
            .unwrap_or_default();
        if print.is_none() && widths.is_empty() {
            continue;
        }
        let part = editor.sheet(sheet)?.part.clone();
        let xml = crate::part_text(&editor.parts, &part)?;
        let data = worksheet_data_inner(&xml)?;
        let mut layout_xml = crate::replace_range(&xml, data.clone(), "");
        if let Some(print) = print {
            if let Some(setup) = &print.setup {
                layout_xml = write_print_setup(&layout_xml, setup)
                    .with_context(|| format!("preserve print settings on worksheet {sheet:?}"))?;
            }
            layout_xml = write_manual_page_breaks(&layout_xml, print)
                .with_context(|| format!("preserve manual page breaks on worksheet {sheet:?}"))?;
            layout_xml = write_print_display_options(&layout_xml, print).with_context(|| {
                format!("preserve print options and header/footer on worksheet {sheet:?}")
            })?;
        }
        for &(column, width) in widths {
            layout_xml = XlsxEditor::set_column_width_xml(&layout_xml, column, width)
                .with_context(|| format!("set column width on worksheet {sheet:?}"))?;
        }
        let empty = worksheet_data_inner(&layout_xml)?;
        ensure!(
            empty.is_empty(),
            "layout edit unexpectedly added worksheet data"
        );
        let patched = crate::replace_range(&layout_xml, empty, &xml[data]);
        editor.set_part_text(&part, &patched)?;
    }
    Ok(())
}

fn worksheet_data_inner(xml: &str) -> Result<std::ops::Range<usize>> {
    let document = roxmltree::Document::parse(xml).context("parse generated worksheet layout")?;
    let data = document
        .root_element()
        .children()
        .find(|node| node.has_tag_name((crate::MAIN_NS, "sheetData")))
        .context("generated worksheet has no sheetData")?;
    let span = data.range();
    let start = crate::start_tag_end(xml, span.start)?;
    if start == span.end {
        return Ok(start..start); // Self-closing sheetData in a sheet with no rows.
    }
    let end = start
        + xml[start..span.end]
            .rfind("</")
            .context("missing sheetData end tag")?;
    Ok(start..end)
}

/// Overlay qualified print options without causing the writer to create an
/// unrelated pageSetup record. The writer already supplies the legacy text.
fn write_print_display_options(xml: &str, print: &SheetPrintLayout) -> Result<String> {
    let adjust_header_footer = needs_header_footer_overlay(print);
    let mut xml = xml.to_owned();
    if print.print_headings || print.print_gridlines {
        let attrs = [
            ("headings", print.print_headings),
            ("gridLines", print.print_gridlines),
        ]
        .into_iter()
        .filter(|(_, enabled)| *enabled)
        .map(|(name, _)| (name.to_owned(), "1".to_owned()))
        .collect();
        xml = crate::upsert_root_child(
            &xml,
            "printOptions",
            &attrs,
            &BTreeSet::new(),
            "",
            crate::sheet_order(),
        )?;
    }
    if adjust_header_footer {
        xml = write_extended_header_footer(&xml, print)?;
    }
    Ok(xml)
}

fn write_extended_header_footer(xml: &str, print: &SheetPrintLayout) -> Result<String> {
    let document = roxmltree::Document::parse(xml).context("parse generated worksheet")?;
    let root = document.root_element();
    let header_footer = root
        .children()
        .find(|node| node.has_tag_name((crate::MAIN_NS, "headerFooter")));
    let mut inner = header_footer
        .map(|node| crate::element_inner(xml, node))
        .transpose()?
        .unwrap_or_default();
    let mut attrs = BTreeMap::new();
    if let Some(extended) = &print.extended_header_footer {
        for (name, emit, value) in [
            ("differentOddEven", extended.different_odd_even, "1"),
            ("differentFirst", extended.different_first, "1"),
            ("scaleWithDoc", !extended.scale_with_doc, "0"),
            ("alignWithMargins", !extended.align_with_margins, "0"),
        ] {
            if emit {
                attrs.insert(name.to_owned(), value.to_owned());
            }
        }
        let prefix = crate::element_prefix(xml, root)?;
        for (name, text) in [
            ("evenHeader", &extended.even_header),
            ("evenFooter", &extended.even_footer),
            ("firstHeader", &extended.first_header),
            ("firstFooter", &extended.first_footer),
        ] {
            if text.is_empty() {
                continue;
            }
            let tag = if prefix.is_empty() {
                name.to_owned()
            } else {
                format!("{prefix}:{name}")
            };
            let text = crate::escape_text(&crate::escape_xstring(text));
            write!(&mut inner, "<{tag}>{text}</{tag}>")?;
        }
    } else {
        attrs.insert("alignWithMargins".to_owned(), "0".to_owned());
    }
    crate::upsert_root_child(
        xml,
        "headerFooter",
        &attrs,
        &BTreeSet::new(),
        &inner,
        crate::sheet_order(),
    )
}

/// Replace generated page setup using the source flags and qualified defaults.
fn write_print_setup(xml: &str, setup: &PageSetupRecord) -> Result<String> {
    const NO_COLOR: u16 = 0x0008;
    const DRAFT: u16 = 0x0010;
    const PRINT_NOTES: u16 = 0x0020;
    const USE_FIRST_PAGE: u16 = 0x0080;
    const NOTES_AT_END: u16 = 0x0200;

    let mut attributes = BTreeMap::new();
    for (name, pages) in [
        ("fitToWidth", setup.fit_to_width),
        ("fitToHeight", setup.fit_to_height),
    ] {
        if pages != 1 {
            attributes.insert(name.to_owned(), pages.to_string());
        }
    }
    for (name, enabled) in [("blackAndWhite", NO_COLOR), ("draft", DRAFT)] {
        if setup.flags & enabled != 0 {
            attributes.insert(name.to_owned(), "1".to_owned());
        }
    }
    if setup.over_then_down {
        attributes.insert("pageOrder".to_owned(), "overThenDown".to_owned());
    }
    if setup.flags & PRINT_NOTES != 0 {
        let comments = if setup.flags & NOTES_AT_END == 0 {
            "asDisplayed"
        } else {
            "atEnd"
        };
        attributes.insert("cellComments".to_owned(), comments.to_owned());
    }
    if setup.flags & USE_FIRST_PAGE != 0 {
        // BIFF's first page is signed. Excel's worksheet schema carries
        // negative starts as their sign-extended unsigned 32-bit form.
        let page = i32::from(setup.page_start as i16) as u32;
        attributes.insert("firstPageNumber".to_owned(), page.to_string());
        attributes.insert("useFirstPageNumber".to_owned(), "1".to_owned());
    }
    let print_errors = ["displayed", "blank", "dash", "NA"];
    let errors = usize::from((setup.flags >> 10) & 3);
    if errors != 0 {
        attributes.insert("errors".to_owned(), print_errors[errors].to_owned());
    }

    if !setup.printer_settings_undefined() {
        add_printer_fields(&mut attributes, setup);
    } else if !attributes.is_empty() {
        attributes.insert("orientation".to_owned(), "portrait".to_owned());
    }

    let mut xml = xml.to_owned();
    let document = roxmltree::Document::parse(&xml).context("parse generated worksheet")?;
    let existing = document
        .root_element()
        .children()
        .find(|node| node.has_tag_name((crate::MAIN_NS, "pageSetup")))
        .map(|node| node.range());
    if let Some(range) = existing {
        xml.replace_range(range, "");
    }
    if !attributes.is_empty() {
        xml = crate::upsert_root_child(
            &xml,
            "pageSetup",
            &attributes,
            &BTreeSet::new(),
            "",
            crate::sheet_order(),
        )?;
    }
    Ok(xml)
}

fn write_manual_page_breaks(xml: &str, layout: &SheetPrintLayout) -> Result<String> {
    let rows = layout.row_breaks.as_deref().unwrap_or_default();
    let columns = layout.column_breaks.as_deref().unwrap_or_default();
    let mut xml = xml.to_owned();
    for (element, breaks) in [("rowBreaks", rows), ("colBreaks", columns)] {
        if breaks.is_empty() {
            continue;
        }
        let count = breaks.len().to_string();
        let attributes = BTreeMap::from([
            ("count".to_owned(), count.clone()),
            ("manualBreakCount".to_owned(), count),
        ]);
        let mut body = String::new();
        for page_break in breaks {
            body.push_str(&format!("<brk id=\"{}\"", page_break.index));
            if page_break.start != 0 {
                body.push_str(&format!(" min=\"{}\"", page_break.start));
            }
            body.push_str(&format!(" max=\"{}\" man=\"1\"/>", page_break.end));
        }
        xml = crate::upsert_root_child(
            &xml,
            element,
            &attributes,
            &BTreeSet::new(),
            &body,
            crate::sheet_order(),
        )?;
    }
    Ok(xml)
}

fn add_printer_fields(attributes: &mut BTreeMap<String, String>, setup: &PageSetupRecord) {
    const NO_ORIENTATION: u16 = 0x0040;
    const A4: u16 = 9;
    let paper = if setup.paper_size == 0 {
        A4
    } else {
        setup.paper_size
    };
    attributes.insert("paperSize".to_owned(), paper.to_string());
    let orientation = if setup.portrait || setup.flags & NO_ORIENTATION != 0 {
        "portrait"
    } else {
        "landscape"
    };
    attributes.insert("orientation".to_owned(), orientation.to_owned());
    for (key, source_dpi) in [
        ("horizontalDpi", setup.horizontal_dpi),
        ("verticalDpi", setup.vertical_dpi),
    ] {
        if source_dpi != 600 {
            let dpi = if source_dpi == 0 { 300 } else { source_dpi };
            attributes.insert(key.to_owned(), dpi.to_string());
        }
    }
    if (10..=400).contains(&setup.scale) && setup.scale != 100 {
        attributes.insert("scale".to_owned(), setup.scale.to_string());
    }
    if setup.copies > 1 {
        attributes.insert("copies".to_owned(), setup.copies.to_string());
    }
}

/// Returns the writer format for one cell from the BIFF style tables, or an
/// empty default when the cell carries no XF. Formats are cached per XF
/// index; font name and color are only applied when they differ from the
/// workbook's first (default) font entry.
fn cell_format(
    workbook: Option<&biff_records::BiffWorkbook>,
    cell_xfes: Option<&biff_records::CellXfMap>,
    cache: &mut std::collections::BTreeMap<u16, Format>,
    row: u32,
    col: u16,
) -> Format {
    let (workbook, cell_xfes) = match (workbook, cell_xfes) {
        (Some(workbook), Some(cell_xfes)) => (workbook, cell_xfes),
        _ => return Format::default(),
    };
    let xf_index = match cell_xfes.get(&(u32::from(row), u32::from(col))) {
        Some(index) => crate::xls_style_conversion::cell_index(*index),
        None => return Format::default(),
    };
    if let Some(existing) = cache.get(&xf_index) {
        return existing.clone();
    }
    let mut format = Format::new();
    if let Some(xf) = workbook.styles.xfs.get(usize::from(xf_index)) {
        // Temporary non-default format keeps physical blanks materialized.
        // All direct number-format references/flags are replaced after save;
        // source format strings never pass through the fresh writer's lexer.
        format = format.set_num_format_index(1);
        // FontIndex 0..3 is zero-based; 4 is reserved; above 4 is one-based.
        let font = crate::xls_font_conversion::font_index(xf.font)
            .ok()
            .and_then(|index| workbook.styles.fonts.get(index));
        if let Some(font) = font {
            format = if font.bold { format.set_bold() } else { format };
            format = if font.italic {
                format.set_italic()
            } else {
                format
            };
            format = format.set_font_size(crate::xls_font_conversion::height(font));
            format = format
                .set_font_name(&font.name)
                .set_font_family(font.family);
            if font.color_index != biff_records::FONT_COLOR_AUTO {
                let rgb = workbook
                    .styles
                    .palette
                    .get(&font.color_index)
                    .copied()
                    .or_else(|| biff_records::builtin_palette(font.color_index));
                if let Some([red, green, blue]) = rgb {
                    if (red, green, blue) != (0, 0, 0) {
                        format = format.set_font_color(rust_xlsxwriter::Color::RGB(
                            u32::from(red) << 16 | u32::from(green) << 8 | u32::from(blue),
                        ));
                    }
                }
            }
        }
    }
    cache.insert(xf_index, format.clone());
    format
}

/// BIFF8 built-in defined-name ids as Calamine surfaces them (single control
/// characters; MS-XLS `BuiltInName` 0x06 = Print_Area, 0x07 = Print_Titles).
const BIFF_NAME_PRINT_AREA: &str = "\u{6}";
const BIFF_NAME_PRINT_TITLES: &str = "\u{7}";

/// Splits a sheet-prefixed formula like `Sheet1!$A$1:$C$10` into the sheet
/// name and range part, accepting quoted sheet names.
fn sheet_scoped_range(formula: &str) -> Option<(&str, &str)> {
    let (sheet, range) = formula.rsplit_once('!')?;
    let sheet = sheet.trim_matches('\'');
    Some((sheet, range.trim()))
}

/// Classifies a print-titles range as row or column repeats.
fn classify_title_range(range: &str) -> Option<TitleRange> {
    let (start, end) = range.split_once(':')?;
    let start_body = start.trim().replace('$', "");
    let end_body = end.trim().replace('$', "");
    // Pure row range like $1:$2.
    if start_body
        .chars()
        .next()
        .is_some_and(|c| c.is_ascii_digit())
    {
        return Some(TitleRange::Rows(range.to_owned()));
    }
    // Pure column range like $A:$B (letters only on both sides).
    let pure_letters =
        |text: &str| !text.is_empty() && text.chars().all(|c| c.is_ascii_alphabetic());
    if pure_letters(&start_body) && pure_letters(&end_body) {
        return Some(TitleRange::Cols(range.to_owned()));
    }
    // Calamine renders row/column title areas as full-width or full-height
    // cell ranges (e.g. $A$1:$IV$2 for repeat rows 1:2 in a BIFF8 workbook);
    // recover the span when one dimension covers the whole sheet.
    if let Some((first_row, first_col, last_row, last_col)) = parse_area_range(range) {
        if first_col == 0 && u32::from(last_col) >= 255 {
            return Some(TitleRange::Rows(format!(
                "${}:${}",
                first_row + 1,
                last_row + 1
            )));
        }
        if first_row == 0 && last_row >= 65535 {
            return Some(TitleRange::Cols(format!(
                "${}:${}",
                col_letter(first_col),
                col_letter(last_col)
            )));
        }
    }
    None
}

/// Renders a zero-based column index as spreadsheet letters.
fn col_letter(col: u16) -> String {
    let mut index = u32::from(col) + 1;
    let mut letters = Vec::new();
    while index > 0 {
        letters.push(char::from(b'A' + ((index - 1) % 26) as u8));
        index = (index - 1) / 26;
    }
    letters.reverse();
    letters.into_iter().collect()
}

enum TitleRange {
    Rows(String),
    Cols(String),
}

/// Parses one A1-style cell reference like `$C$10` into zero-based
/// (row, column), tolerating absolute markers.
fn parse_cell_ref(text: &str) -> Option<(u32, u16)> {
    // Strip every absolute marker; $A$1 carries one before the row too.
    let text = text.trim().replace('$', "");
    let digit_at = text.find(|c: char| c.is_ascii_digit())?;
    let (letters, digits) = text.split_at(digit_at);
    if letters.is_empty() || letters.chars().any(|c| !c.is_ascii_alphabetic()) {
        return None;
    }
    let mut col = 0u32;
    for c in letters.chars() {
        col = col * 26 + (c.to_ascii_uppercase() as u32 - 'A' as u32 + 1);
    }
    let col = u16::try_from(col.checked_sub(1)?).ok()?;
    let row = digits.parse::<u32>().ok()?.checked_sub(1)?;
    Some((row, col))
}

/// Parses a print-area range like `$A$1:$C$10` into zero-based bounds.
fn parse_area_range(range: &str) -> Option<(u32, u16, u32, u16)> {
    let (start, end) = range.split_once(':')?;
    let (first_row, first_col) = parse_cell_ref(start)?;
    let (last_row, last_col) = parse_cell_ref(end)?;
    Some((first_row, first_col, last_row, last_col))
}

/// Parses a row-repeat range like `$1:$2` into zero-based row bounds.
fn parse_row_range(range: &str) -> Option<(u32, u32)> {
    let (start, end) = range.split_once(':')?;
    let first = start.trim().trim_start_matches('$').parse::<u32>().ok()?;
    let last = end.trim().trim_start_matches('$').parse::<u32>().ok()?;
    Some((first.checked_sub(1)?, last.checked_sub(1)?))
}

/// Parses a column-repeat range like `$A:$B` into zero-based column bounds.
fn parse_col_range(range: &str) -> Option<(u16, u16)> {
    let (start, end) = range.split_once(':')?;
    let (_, first) = parse_cell_ref(&format!("{start}$1"))?;
    let (_, last) = parse_cell_ref(&format!("{end}$1"))?;
    Some((first, last))
}

/// BIFF header text may omit `&L`/`&C`/`&R` section codes; Excel renders such
/// text in the center section, so make that explicit for the writer.
fn header_with_default_section(raw: &str) -> String {
    if raw.contains("&L") || raw.contains("&C") || raw.contains("&R") {
        raw.to_owned()
    } else {
        format!("&C{raw}")
    }
}

fn patch_scalar_xlookups(
    editor: &mut XlsxEditor,
    sheet: &str,
    patches: Vec<(crate::CellCoord, String)>,
) -> Result<()> {
    let part = editor.sheet(sheet)?.part.clone();
    let mut xml = crate::part_text(&editor.parts, &part)?;
    let document = roxmltree::Document::parse(&xml).context("parse scalar XLOOKUP worksheet")?;
    let mut edits = Vec::with_capacity(patches.len());
    for (coord, formula) in patches {
        let cell = crate::find_cell(&document, coord)
            .with_context(|| format!("scalar XLOOKUP missing at {sheet}!{}", coord.reference()))?;
        let element = crate::direct_child(cell, "f").context("scalar XLOOKUP formula missing")?;
        ensure!(
            element.attribute("t").is_none_or(|kind| kind == "normal")
                && element.text() == Some("0"),
            "unexpected scalar XLOOKUP placeholder"
        );
        let element_start = element.range().start;
        let start = crate::start_tag_end(&xml, element_start)?;
        let end = element_start + crate::closing_tag_start(&xml, element)?;
        ensure!(start <= end, "invalid scalar XLOOKUP formula element");
        edits.push((start..end, crate::escape_text(&formula)));
    }
    edits.sort_by_key(|(range, _)| range.start);
    ensure!(
        edits
            .windows(2)
            .all(|pair| pair[0].0.end <= pair[1].0.start),
        "overlapping scalar XLOOKUP formula patches"
    );
    for (range, formula) in edits.into_iter().rev() {
        xml.replace_range(range, &formula);
    }
    editor.set_part_text(&part, &xml)
}

fn formula_result(value: &Data, summary: &mut XlsConversionSummary) -> String {
    match value {
        Data::Int(value) => value.to_string(),
        Data::Float(value) => value.to_string(),
        Data::String(value) => value.clone(),
        Data::Bool(true) => "TRUE".to_owned(),
        Data::Bool(false) => "FALSE".to_owned(),
        Data::DateTime(value) => {
            summary.datetime_cells_written_as_serial += 1;
            value.as_f64().to_string()
        }
        Data::DateTimeIso(value) | Data::DurationIso(value) => value.clone(),
        Data::Error(value) => value.to_string(),
        Data::Empty => String::new(),
    }
}

fn aspose_formula_cache_patch(
    value: &Data,
    summary: &mut XlsConversionSummary,
) -> Option<CellValue> {
    match value {
        Data::Empty => Some(CellValue::Blank),
        Data::Error(CellErrorType::GettingData) => {
            summary.getting_data_formula_caches_mapped_to_blank += 1;
            Some(CellValue::Blank)
        }
        // DYNAMIC: Aspose 26.10.0 retains source STRING cache types, even
        // empty strings and text that spells an error token. Content is not
        // a type tag; a literal '#N/A' result must remain distinct from BErr.
        Data::String(value) => Some(CellValue::Text(value.clone())),
        _ => None,
    }
}
