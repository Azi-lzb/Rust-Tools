mod auto_filter;
mod biff;
mod biff_links;
mod biff_names;
mod charts;
mod conditional;
mod formula_groups;
mod gradient;
mod hyperlinks;
mod layout;
mod metro_shape;
mod notes;
mod office_art;
mod ooxml_links;
mod package;
mod phonetics;
mod pictures;
mod pivot_cache;
mod pivot_view;
mod protection;
mod publish;
mod recovery;
mod security_descriptor;
mod shared_rich_strings;
mod style;
mod style_ext;
mod table_package;
mod tables;
mod theme;
mod validation;
mod vba;

#[cfg(test)]
mod betteroffice_cases;

use anyhow::{bail, ensure, Context, Result};
use biff::{CalcMode, Position};
use calamine::{Data, Reader, Xls};
use package::{Cache, CellPatch};
use rust_xlsxwriter::{
    utility::{quote_sheet_name, row_col_to_cell},
    CalculationMode, Format, Workbook, Worksheet,
};
use std::collections::{BTreeMap, BTreeSet};
use std::ffi::OsStr;
use std::fs::{self, OpenOptions};
use std::io::{Cursor, Write};
use std::path::Path;

/// Converts one BIFF8 workbook into a new XLSX and returns conversion notices.
pub fn convert_file(source: &Path, output: &Path) -> Result<Vec<String>> {
    convert_with_profile(source, output, false, &BTreeMap::new())
}

/// Converts with the extended BIFF8 profile, preserving supported VBA in XLSM.
pub fn convert_extended_file(source: &Path, output: &Path) -> Result<Vec<String>> {
    convert_extended_file_with_source_formulas(source, output, &BTreeMap::new())
}

/// Source-verified formula text to use for the corresponding BIFF Formula records.
pub type SourceFormulaOverrides = BTreeMap<String, BTreeMap<(u32, u32), String>>;

pub fn convert_extended_file_with_source_formulas(
    source: &Path, output: &Path, formulas: &SourceFormulaOverrides,
) -> Result<Vec<String>> {
    convert_with_profile(source, output, true, formulas)
}

/// Restore validated BIFF8 table definitions to a private conversion candidate.
pub fn attach_legacy_tables(source: &Path, candidate: &Path) -> Result<usize> {
    let tables = biff::read_tables(&fs::read(source)?)?;
    if tables.is_empty() {
        return Ok(0);
    }
    let count = tables.iter().map(|(_, tables)| tables.len()).sum();
    let output = table_package::attach_tables(&fs::read(candidate)?, &tables)?;
    fs::write(candidate, output)?;
    Ok(count)
}

/// Read pairs of legacy and corrected BIFF8 formula text for exact comparison
/// with an older converter's output. Group, external and name tokens are excluded.
pub fn legacy_formula_corrections(
    source: &Path,
) -> Result<BTreeMap<String, BTreeMap<String, (String, String)>>> {
    let mut options = calamine::XlsOptions::default();
    options.compare_legacy_biff8_formulas = true;
    let workbook = Xls::new_with_options(fs::File::open(source)?, options)?;
    let mut corrections = BTreeMap::new();
    for sheet in workbook.sheet_names() {
        let cells = workbook
            .legacy_biff8_formula_corrections(&sheet)
            .map(|((row, col), legacy, corrected)| {
                (
                    row_col_to_cell(row, col as u16),
                    (legacy.to_owned(), corrected.to_owned()),
                )
            })
            .collect::<BTreeMap<_, _>>();
        if !cells.is_empty() {
            corrections.insert(sheet, cells);
        }
    }
    Ok(corrections)
}

/// Restores a validated BIFF8 VBA project to a converted workbook whose
/// workbook and worksheet code names already match the source.
pub fn attach_vba_project(source: &Path, workbook: &Path, candidate: &Path) -> Result<Vec<String>> {
    require_extension(workbook, "xlsx")?;
    let (_, prepared) =
        preserve_source_vba(source, workbook, candidate, package::attach_vba_project)?;
    Ok(vba_notices(prepared))
}

pub struct VbaConversionSource {
    pub sheets: Vec<VbaConversionSheet>,
    pub notices: Vec<String>,
}

pub struct VbaConversionSheet {
    pub name: String,
    pub formulas: BTreeMap<String, String>,
    pub comments: BTreeMap<String, String>,
}

/// Read BIFF8 notes independently of the converted workbook.
pub fn read_biff8_comments(source: &Path) -> Result<BTreeMap<String, BTreeMap<String, String>>> {
    biff::read_comment_texts(&fs::read(source)?)
}

/// Decode formulas from the source BIFF8 inventory, including shared members
/// expanded in a private reader copy.
pub fn read_biff8_formulas(
    source: &Path,
    workbook: &Path,
) -> Result<BTreeMap<String, BTreeMap<String, String>>> {
    let bytes = fs::read(source)?;
    let prepared = biff::prepare(&bytes, true, |link| {
        ooxml_links::resolved_target(link, source, workbook, true)
    })?;
    let mut reader = Xls::new(Cursor::new(
        prepared.decoding_copy.as_deref().unwrap_or(&bytes),
    ))?;
    prepared
        .sheets
        .iter()
        .map(|sheet| {
            Ok((
                sheet.name.clone(),
                read_prepared_formulas(&mut reader, sheet)?,
            ))
        })
        .collect()
}

pub struct Biff8FormulaValidation {
    pub formulas: BTreeMap<String, BTreeMap<String, String>>,
    pub array_ranges: BTreeMap<String, Vec<String>>,
}

/// Read the source formula inventory for validating a BIFF8-to-OOXML SaveAs.
/// Array result cells are represented by their verified range and anchor.
pub fn read_biff8_formula_validation(
    source: &Path,
    workbook: &Path,
) -> Result<Biff8FormulaValidation> {
    read_biff8_formula_validation_with_source_formulas(source, workbook, &BTreeMap::new())
}

pub fn read_biff8_formula_validation_with_source_formulas(
    source: &Path, workbook: &Path, overrides: &SourceFormulaOverrides,
) -> Result<Biff8FormulaValidation> {
    let bytes = fs::read(source)?;
    let prepared = biff::prepare_formula_validation(&bytes, |link| {
        ooxml_links::resolved_target(link, source, workbook, true)
    })?;
    let mut reader = Xls::new(Cursor::new(
        prepared.decoding_copy.as_deref().unwrap_or(&bytes),
    ))?;
    let mut formulas = BTreeMap::new();
    let mut array_ranges = BTreeMap::new();
    for sheet in &prepared.sheets {
        let mut array_members = BTreeSet::new();
        let mut ranges = Vec::new();
        for (&anchor, group) in &sheet.formulas.groups {
            if group.is_array() {
                ranges.push(group.range.address());
                array_members.extend(group.range.positions().filter(|&cell| cell != anchor));
            }
        }
        if !ranges.is_empty() {
            array_ranges.insert(sheet.name.clone(), ranges);
        }
        let decoded = reader.worksheet_formula(&sheet.name)?;
        let mut inventory = BTreeMap::new();
        for &(row, col) in sheet.formulas.all.difference(&array_members) {
            let address = row_col_to_cell(row, col as u16);
            if let Some(formula) = overrides.get(&sheet.name).and_then(|cells| cells.get(&(row, col))) {
                inventory.insert(address, formula.clone());
                continue;
            }
            let literal = sheet.formulas.groups.get(&(row, col)).and_then(|group| {
                match &group.kind {
                    formula_groups::GroupKind::Array { literal } => literal.as_deref(),
                    _ => None,
                }
            });
            let formula = literal.or_else(|| decoded.get_value((row, col)).map(String::as_str))
                .filter(|text| !text.trim().is_empty() && !sheet.formulas.omitted.contains(&(row, col)))
                .with_context(|| format!("无法核验源 XLS 公式：{}!{address}", sheet.name))?;
            let formula = match formula.strip_prefix("User(").and_then(|args| args.split_once(',')) {
                Some((label, args)) => {
                    let name = biff_names::future_function_xlsx_name(label)
                        .with_context(|| format!("无法核验源 XLS 扩展函数：{}!{address}", sheet.name))?;
                    format!("{name}({args}")
                }
                None => formula.to_owned(),
            };
            inventory.insert(address, formula);
        }
        formulas.insert(sheet.name.clone(), inventory);
    }
    Ok(Biff8FormulaValidation { formulas, array_ranges })
}

/// Restore all source VBA streams in a native XLSM candidate after checking
/// the package bindings. Return BIFF formulas and comments for host validation.
pub fn restore_saved_vba_project(
    source: &Path,
    workbook: &Path,
    candidate: &Path,
) -> Result<VbaConversionSource> {
    require_extension(workbook, "xlsm")?;
    let (bytes, prepared) = preserve_source_vba(
        source,
        workbook,
        candidate,
        package::restore_saved_vba_project,
    )?;
    let mut fallback_comments = if prepared
        .omitted
        .iter()
        .any(|notice| notice.contains("批注未迁移"))
    {
        biff::read_comment_texts(&bytes)?
    } else {
        BTreeMap::new()
    };
    // The private BIFF stream expands shared formulas before Calamine reads
    // them. Validate against the record inventory to exclude placeholders.
    let mut reader = Xls::new(Cursor::new(
        prepared.decoding_copy.as_deref().unwrap_or(&bytes),
    ))?;
    let mut sheets = Vec::with_capacity(prepared.sheets.len());
    for sheet in &prepared.sheets {
        sheets.push(VbaConversionSheet {
            name: sheet.name.clone(),
            formulas: read_prepared_formulas(&mut reader, sheet)?,
            comments: fallback_comments
                .remove(&sheet.name)
                .unwrap_or_else(|| sheet.layout.notes.cell_texts()),
        });
    }
    Ok(VbaConversionSource {
        sheets,
        notices: vba_notices(prepared),
    })
}

fn read_prepared_formulas(
    reader: &mut Xls<Cursor<&[u8]>>,
    sheet: &biff::Sheet,
) -> Result<BTreeMap<String, String>> {
    // Only actual BIFF Formula records count. The private reader also
    // contains placeholders for formulas it could not faithfully decode.
    let decoded = reader.worksheet_formula(&sheet.name)?;
    sheet
        .formulas
        .all
        .iter()
        .map(|&(row, col)| {
            let address = row_col_to_cell(row, col as u16);
            let formula = decoded
                .get_value((row, col))
                .filter(|formula| {
                    !formula.trim().is_empty() && !sheet.formulas.omitted.contains(&(row, col))
                })
                .with_context(|| format!("无法核验源 XLS 公式：{}!{address}", sheet.name))?;
            Ok((address, formula.clone()))
        })
        .collect()
}

fn preserve_source_vba(
    source: &Path,
    workbook: &Path,
    candidate: &Path,
    update: fn(&[u8], &str, &[biff::Sheet], &[u8]) -> Result<Vec<u8>>,
) -> Result<(Vec<u8>, biff::Prepared)> {
    require_extension(source, "xls")?;
    require_extension(candidate, "xlsm")?;
    let bytes = fs::read(source).with_context(|| source.display().to_string())?;
    let prepared = biff::prepare(&bytes, true, |link| {
        ooxml_links::resolved_target(link, source, workbook, true)
    })
    .context("无法验证源工作簿的 VBA 项目")?;
    let project = prepared.vba_project.as_deref().with_context(|| {
        prepared
            .omitted
            .iter()
            .find(|notice| notice.starts_with("VBA 未迁移"))
            .cloned()
            .unwrap_or_else(|| "未发现可迁移的 VBA 项目".into())
    })?;
    let result = update(
        &fs::read(workbook)?,
        prepared
            .vba_name
            .as_deref()
            .context("VBA 工作簿代码名缺失")?,
        &prepared.sheets,
        project,
    )
    .context("无法安全生成保留 VBA 的 XLSM")?;
    publish::write_new_file(candidate, &result)?;
    Ok((bytes, prepared))
}

fn vba_notices(prepared: biff::Prepared) -> Vec<String> {
    prepared
        .omitted
        .into_iter()
        .filter(|notice| notice.contains("VBA 项目签名") || notice.contains("VBA 签名"))
        .collect()
}

/// Chooses the output extension from the BIFF8 globals and VBA storage.
pub fn extended_output_extension(source: &Path) -> Result<&'static str> {
    require_extension(source, "xls")?;
    biff8_output_extension(source)
}

/// Chooses the output extension for a BIFF8 container with an alternate suffix.
pub fn biff8_output_extension(source: &Path) -> Result<&'static str> {
    let file = fs::File::open(source).with_context(|| format!("open XLS {}", source.display()))?;
    let mut container = cfb::CompoundFile::open(file)
        .with_context(|| format!("read XLS container {}", source.display()))?;
    biff::output_extension(&mut container).with_context(|| source.display().to_string())
}

/// Check the workbook BOF without reading the remaining BIFF records.
pub fn has_biff8_workbook_header(source: &Path) -> Result<bool> {
    let file = fs::File::open(source)?;
    let Ok(mut container) = cfb::CompoundFile::open(file) else {
        return Ok(false);
    };
    Ok(biff::has_workbook_header(&mut container))
}

/// Reject a truncated scalar RK in the automatic conversion route. Other
/// source-read errors are handled by the existing format and engine checks.
pub fn reject_truncated_rk(source: &Path) -> Result<()> {
    let file = fs::File::open(source)?;
    let finding = cfb::CompoundFile::open(file)
        .ok()
        .and_then(|mut container| biff::find_short_rk_record(&mut container).ok().flatten());
    if let Some((sheet, position)) = finding {
        let address = position
            .filter(|(_, col)| *col < 256)
            .map(|(row, col)| format!("的 {}", row_col_to_cell(row, col as u16)))
            .unwrap_or_default();
        bail!("XLS 文件损坏：工作表「{sheet}」{address} 的 RK 数值记录不完整");
    }
    Ok(())
}

fn convert_with_profile(source: &Path, output: &Path, extended: bool, overrides: &SourceFormulaOverrides) -> Result<Vec<String>> {
    if !extended {
        require_extension(output, "xlsx")?;
    }
    require_extension(source, "xls")?;
    let (result, notices) = convert_with_source_formulas(
        &fs::read(source).with_context(|| source.display().to_string())?,
        source,
        output,
        extended,
        overrides,
    )
    .with_context(|| source.display().to_string())?;
    if extended {
        publish::write_new_file(output, &result)?;
    } else {
        OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(output)
            .with_context(|| format!("create new output {}", output.display()))?
            .write_all(&result)?;
    }
    Ok(notices)
}

fn require_extension(path: &Path, extension: &str) -> Result<()> {
    ensure!(
        path.extension()
            .and_then(OsStr::to_str)
            .is_some_and(|value| value.eq_ignore_ascii_case(extension)),
        "expected .{extension}: {}",
        path.display()
    );
    Ok(())
}

#[cfg(test)]
fn convert(bytes: &[u8], source_path: &Path, output_path: &Path, extended: bool) -> Result<(Vec<u8>, Vec<String>)> {
    convert_with_source_formulas(bytes, source_path, output_path, extended, &BTreeMap::new())
}

fn convert_with_source_formulas(
    bytes: &[u8],
    source_path: &Path,
    output_path: &Path,
    extended: bool,
    overrides: &SourceFormulaOverrides,
) -> Result<(Vec<u8>, Vec<String>)> {
    let prepared = biff::prepare(bytes, extended, |link| {
        ooxml_links::resolved_target(link, source_path, output_path, extended)
    });
    let mut prepared = match prepared {
        Ok(prepared) => prepared,
        Err(error) if extended && overrides.is_empty() => {
            // Keep the BIFF8/encryption and macro-format gates even on recovery.
            let mut container = cfb::CompoundFile::open(Cursor::new(bytes))?;
            let extension = biff::output_extension(&mut container)?;
            require_extension(output_path, extension)?;
            return recovery::value_copy(bytes, None, extension == "xlsm", error);
        }
        Err(error) => return Err(error),
    };
    if extended
        && prepared.links.iter().any(|link| {
            matches!(
                link.target,
                biff_links::ExternalTarget::SourceRelative { .. }
            ) && link
                .resolved_target
                .as_ref()
                .is_some_and(|target| !target.starts_with("file:"))
        })
    {
        prepared
            .omitted
            .push("外部工作簿使用源相对目标，未生成源 XLS 未记录的备用地址".into());
    }
    if extended {
        require_extension(
            output_path,
            if prepared.macro_enabled {
                "xlsm"
            } else {
                "xlsx"
            },
        )?;
    }
    match convert_prepared(bytes, source_path, output_path, extended, &mut prepared, overrides) {
        Err(error) if extended && overrides.is_empty() => recovery::value_copy(
            bytes,
            prepared.decoding_copy.as_deref(),
            prepared.macro_enabled,
            error,
        ),
        result => result,
    }
}

fn convert_prepared(
    bytes: &[u8],
    source_path: &Path,
    output_path: &Path,
    extended: bool,
    prepared: &mut biff::Prepared,
    overrides: &SourceFormulaOverrides,
) -> Result<(Vec<u8>, Vec<String>)> {
    if !overrides.is_empty() {
        let restored: BTreeSet<_> = overrides.iter().flat_map(|(sheet, cells)| {
            cells.keys().map(move |&(row, col)| format!("{sheet}!{}", row_col_to_cell(row, col as u16)))
        }).collect();
        prepared.omitted.retain(|notice| {
            !notice.split_once(" 的公式未迁移，仅保留可读取的原缓存：")
                .is_some_and(|(cell, _)| restored.contains(cell))
        });
    }
    for sheet in &mut prepared.sheets {
        sheet
            .layout
            .hyperlinks
            .prepare_for_output(source_path, output_path, |notice| {
                prepared
                    .omitted
                    .push(format!("工作表「{}」的{notice}", sheet.name));
            });
    }
    let project = prepared.vba_project.as_deref();
    let mut source = Xls::new(Cursor::new(
        prepared.decoding_copy.as_deref().unwrap_or(bytes),
    ))?;
    let date_1904 = source.has_1904_epoch();
    ensure!(extended || !date_1904, "UNSUPPORTED: 1904 date system");
    let names = source.sheet_names();
    ensure!(
        names
            .iter()
            .map(String::as_str)
            .eq(prepared.sheets.iter().map(|sheet| sheet.name.as_str())),
        "UNSUPPORTED: BIFF and Calamine disagree on sheet names or order"
    );
    let mut chart_formula_inputs = charts::FormulaInputs::new();
    let mut skipped_charts = Vec::new();
    for (index, original) in prepared.sheets.iter().enumerate() {
        let skipped = original.layout.charts.collect_formula_inputs(
            &prepared.sheets,
            &original.layout,
            |name| Ok(source.worksheet_range(name)?),
            &mut chart_formula_inputs,
            |record, error| {
                prepared.omitted.push(format!(
                    "工作表「{}」的嵌入图表（BIFF 记录 {record}）未迁移：{error:#}",
                    original.name
                ));
            },
        );
        if !skipped.is_empty() {
            skipped_charts.push((index, skipped));
        }
    }
    for (index, skipped) in skipped_charts {
        prepared.sheets[index]
            .layout
            .charts
            .remove_skipped(&skipped);
    }
    let inventory = &prepared.sheets;

    let mut output = Workbook::new();
    if project.is_some() {
        let mut names = std::collections::BTreeSet::new();
        let name = prepared
            .vba_name
            .as_deref()
            .context("missing VBA workbook CodeName")?;
        names.insert(name.to_uppercase());
        output.set_vba_name(name)?;
        for sheet in inventory {
            if sheet.vba_module_tab
                || (sheet.layout.static_macro_sheet && sheet.layout.vba_name.is_none())
            {
                continue;
            }
            let code_name = sheet
                .layout
                .vba_name
                .as_deref()
                .filter(|name| !name.is_empty())
                .with_context(|| format!("missing VBA CodeName for worksheet {}", sheet.name))?;
            ensure!(
                names.insert(code_name.to_uppercase()),
                "duplicate VBA CodeName"
            );
        }
    }
    if extended {
        // The full profile preserves BIFF calculation policy while leaving the saved caches intact.
        output.set_calculation_mode(match prepared.calculation_mode {
            CalcMode::Automatic => CalculationMode::Automatic,
            CalcMode::Manual => CalculationMode::Manual,
            CalcMode::AutomaticExceptTables => CalculationMode::Partial,
        });
    } else {
        // Keep the original simple probe's no-recalculation behavior.
        output.set_calculation_mode(CalculationMode::Manual);
    }
    output.set_default_format(&prepared.formats[&0], 15, 64)?;
    let first_visible = inventory
        .iter()
        .position(|sheet| sheet.visibility == 0)
        .or_else(|| extended.then_some(inventory.len()))
        .context("UNSUPPORTED: XLS has no visible worksheet")?;
    let add_visible_tab = first_visible == inventory.len();
    let mut active = first_visible;
    let mut first_tab = add_visible_tab.then_some(first_visible);
    let mut selected_tabs = None;
    if let Some(view) = prepared.view.filter(|_| !add_visible_tab) {
        let visible = |index: usize| {
            inventory
                .get(index)
                .is_some_and(|sheet| sheet.visibility == 0)
        };
        if visible(view.active) {
            active = view.active;
        } else {
            prepared
                .notices
                .insert("源工作簿活动页无效或隐藏，已选用第一个可见工作表");
        }
        if visible(view.first_tab) {
            first_tab = Some(view.first_tab);
        } else {
            first_tab = Some(first_visible);
            prepared
                .notices
                .insert("源工作簿首个显示标签无效或隐藏，已选用第一个可见工作表");
        }
        if view.selected_count > 1 {
            let flags: Option<Vec<bool>> = inventory
                .iter()
                .map(|sheet| sheet.layout.selected_tabs.get(view.ordinal).copied())
                .collect();
            selected_tabs = flags.filter(|flags| {
                active == view.active
                    && flags[active]
                    && flags.iter().filter(|&&selected| selected).count() == view.selected_count
                    && flags
                        .iter()
                        .enumerate()
                        .all(|(index, &selected)| !selected || visible(index))
            });
            if selected_tabs.is_none() {
                prepared
                    .notices
                    .insert("源工作簿的成组选中记录不一致，输出仅选中活动页");
            }
        }
    }
    let mut patches = BTreeMap::new();
    let mut omitted_tables = BTreeMap::<usize, BTreeSet<usize>>::new();
    let mut used_names: BTreeSet<_> = prepared
        .names
        .iter()
        .filter(|name| name.scope.is_none())
        .map(|name| name.name.to_uppercase())
        .collect();
    for (index, original) in inventory.iter().enumerate() {
        let sheet = output.add_worksheet().set_name(&original.name)?;
        if let (Some(_), Some(name)) = (project, &original.layout.vba_name) {
            sheet.set_vba_name(name.as_str())?;
        }
        match original.visibility {
            1 => {
                sheet.set_hidden(true);
            }
            2 => {
                sheet.set_very_hidden(true);
            }
            _ if index == active => {
                sheet.set_active(true);
            }
            _ => {}
        }
        if selected_tabs.as_ref().is_some_and(|tabs| tabs[index]) {
            sheet.set_selected(true);
        }
        original
            .layout
            .apply(sheet, &prepared.formats, &mut prepared.notices, extended)
            .with_context(|| format!("worksheet {} layout", original.name))?;
        original
            .layout
            .notes
            .apply(sheet, &prepared.note_fonts)
            .with_context(|| format!("worksheet {} notes", original.name))?;
        original
            .layout
            .charts
            .apply(&original.layout, sheet)
            .with_context(|| format!("worksheet {} charts", original.name))?;
        let format_at = |position: Position| {
            &prepared.formats[original.layout.cells.get(&position).unwrap_or(&0)]
        };
        let values = source.worksheet_range(&original.name)?;
        let formulas = source.worksheet_formula(&original.name)?;
        let merges = source.merge_cells_by_sheet_name(&original.name)?;
        let cells: BTreeMap<Position, &Data> = values
            .start()
            .into_iter()
            .flat_map(|(row, col)| {
                values
                    .used_cells()
                    .map(move |(r, c, value)| (absolute(row, col, r, c), value))
            })
            .collect();
        let mut decoded_formulas = formulas
            .start()
            .into_iter()
            .flat_map(|(row, col)| {
                formulas
                    .used_cells()
                    .map(move |(r, c, formula)| (absolute(row, col, r, c), formula))
            })
            .collect::<BTreeMap<_, _>>();
        let verified_formulas = overrides.get(&original.name);
        if let Some(verified_formulas) = verified_formulas {
            for (&(row, col), formula) in verified_formulas {
                ensure!(original.formulas.all.contains(&(row, col)),
                    "source-verified formula missing from {} BIFF inventory", original.name);
                decoded_formulas.insert((row, col), formula);
            }
        }
        // Keep the worksheet value map intact. Removing only the formula-map
        // entry lets the ordinary cell writer emit its readable saved cache.
        reconcile_decoded_formula_inventory(
            &mut decoded_formulas,
            &original.formulas.all,
            &original.name,
            extended,
            &mut prepared.omitted,
        )?;
        ensure!(
            extended || decoded_formulas.len() == original.formulas.all.len(),
            "UNSUPPORTED: {}: incomplete Calamine formula inventory",
            original.name
        );
        if extended {
            for &position in &original.formulas.all {
                if verified_formulas.is_some_and(|formulas| formulas.contains_key(&position)) {
                    continue;
                }
                if original.formulas.omitted.contains(&position) {
                    decoded_formulas.remove(&position);
                    continue;
                }
                if decoded_formulas.get(&position).is_none_or(|formula| {
                    formula.is_empty() || formula.starts_with("Unrecognised formula ")
                }) {
                    decoded_formulas.remove(&position);
                    let address = row_col_to_cell(position.0, position.1 as u16);
                    prepared.omitted.push(format!(
                        "{}!{address} 的公式无法解码，仅保留可读取的原缓存",
                        original.name
                    ));
                }
            }
        }
        let mut sheet_patches = BTreeMap::new();
        let mut grouped_cells = BTreeSet::new();
        for group in original.formulas.groups.values() {
            let anchor = group.range.anchor;
            if original.layout.tables.iter().any(|table| {
                let (last_row, last_col) = group.range.end;
                table.overlaps([
                    anchor.0 as u16,
                    last_row as u16,
                    anchor.1 as u16,
                    last_col as u16,
                ])
            }) {
                decoded_formulas.remove(&anchor);
                prepared.omitted.push(format!(
                    "{}!{} 的公式组与 Excel 表格重叠，仅保留可读取的原缓存",
                    original.name,
                    group.range.address()
                ));
                continue;
            }
            let text = match &group.kind {
                formula_groups::GroupKind::Array { literal } => {
                    let Some(text) = literal
                        .as_deref()
                        .or_else(|| decoded_formulas.get(&anchor).map(|s| s.as_str()))
                    else {
                        // The formula inventory already reports the decode failure.
                        continue;
                    };
                    let text = if let Some(ranges) =
                        original.formulas.external_area_references.get(&anchor)
                    {
                        match add_implicit_intersection_to_external_areas(text, ranges) {
                            Ok(text) => text,
                            Err(error) => {
                                decoded_formulas.remove(&anchor);
                                prepared.omitted.push(format!(
                                    "{}!{} 的数组公式未迁移，仅保留可读取的原缓存：{error:#}",
                                    original.name,
                                    group.range.address()
                                ));
                                continue;
                            }
                        }
                    } else {
                        text.to_owned()
                    };
                    Some(text)
                }
                formula_groups::GroupKind::Table { .. } => None,
            };
            let definition = match package::group_formula_xml(group, text.as_deref()) {
                Ok(definition) => definition,
                Err(error) => {
                    decoded_formulas.remove(&anchor);
                    prepared.omitted.push(format!(
                        "{}!{} 的公式组未迁移，仅保留可读取的原缓存：{error:#}",
                        original.name,
                        group.range.address()
                    ));
                    continue;
                }
            };
            for position @ (row, col) in group.range.positions() {
                grouped_cells.insert(position);
                decoded_formulas.remove(&position);
                let column = col as u16;
                let address = row_col_to_cell(row, column);
                let cache = Cache::from_xls(cells.get(&position).copied().unwrap_or(&Data::Empty));
                let cache = match cache {
                    Ok(cache) if cache.render().is_ok() => Some(cache),
                    _ => {
                        prepared.omitted.push(format!(
                            "{}!{address} 的公式组缓存缺失或无法迁移，已保留定义并留空",
                            original.name
                        ));
                        None
                    }
                };
                let format = format_at(position);
                if let Some(cache) = &cache {
                    write_group_cache_input(sheet, row, column, cache, format)?;
                } else if position == anchor {
                    // This private placeholder ensures the anchor is serialized
                    // even when there is no format and no cache.
                    sheet.write_formula_with_format(row, column, "0", format)?;
                } else {
                    sheet.write_blank(row, column, format)?;
                    continue;
                }
                sheet_patches.insert(
                    address,
                    CellPatch::GroupResult {
                        definition: (position == anchor).then(|| definition.clone()),
                        cache,
                    },
                );
            }
        }
        let mut merged_columns = BTreeMap::new();
        for area in merges {
            let valid =
                area.start.0 <= area.end.0 && area.start.1 <= area.end.1 && area.end.1 < 256;
            if !valid && extended {
                prepared.omitted.push(format!(
                    "工作表「{}」的合并范围 {:?} 坐标无效，已略过（行列从 0 开始）",
                    original.name, area,
                ));
                continue;
            }
            ensure!(valid, "invalid merge on {}", original.name);
            let interior_has_content = cells
                .range(area.start..=area.end)
                .any(|(&(r, c), _)| (r, c) != area.start && area.contains(r, c))
                || original
                    .formulas
                    .all
                    .range(area.start..=area.end)
                    .any(|&(r, c)| (r, c) != area.start && area.contains(r, c));
            let columns = area.start.1..=area.end.1;
            if extended {
                let reason = if interior_has_content {
                    Some("非左上角单元格有数据或公式")
                } else if grouped_cells
                    .range(area.start..=area.end)
                    .any(|&(row, col)| area.contains(row, col))
                {
                    Some("与数组公式或模拟运算表结果区重叠")
                } else if area.start == area.end {
                    Some("范围只有一个单元格")
                } else if original.layout.tables.iter().any(|table| {
                    table.overlaps([
                        area.start.0 as u16,
                        area.end.0 as u16,
                        area.start.1 as u16,
                        area.end.1 as u16,
                    ])
                }) {
                    Some("与 Excel 表格区域重叠")
                } else if columns.clone().any(|col| {
                    merged_columns
                        .range((col, 0)..=(col, area.end.0))
                        .next_back()
                        .is_some_and(|(_, end_row)| *end_row >= area.start.0)
                }) {
                    Some("与前面的合并范围重叠")
                } else {
                    None
                };
                if let Some(reason) = reason {
                    let first = row_col_to_cell(area.start.0, area.start.1 as u16);
                    let last = row_col_to_cell(area.end.0, area.end.1 as u16);
                    prepared
                        .omitted
                        .push(format!("{}!{first}:{last} 未合并：{reason}", original.name));
                    continue;
                }
            }
            ensure!(
                !interior_has_content,
                "UNSUPPORTED: {}: populated non-anchor merged cell",
                original.name
            );
            sheet.merge_range(
                area.start.0,
                area.start.1 as u16,
                area.end.0,
                area.end.1 as u16,
                "",
                format_at(area.start),
            )?;
            if extended {
                for col in columns {
                    merged_columns.insert((col, area.start.0), area.end.0);
                }
            }
        }
        for (table_index, table) in original.layout.tables.iter().enumerate() {
            match table.writer_table(&cells, &decoded_formulas, &used_names) {
                Ok(writer_table) => {
                    table
                        .write_table(sheet, &writer_table)
                        .with_context(|| format!("worksheet {} Excel table", original.name))?;
                    used_names.insert(table.name.to_uppercase());
                }
                Err(error) => {
                    omitted_tables.entry(index).or_default().insert(table_index);
                    prepared.omitted.push(format!(
                        "工作表「{}」的 Excel 表格「{}」未迁移：{error:#}",
                        original.name, table.name
                    ));
                }
            }
        }
        for (&(row, col), value) in &cells {
            if decoded_formulas.contains_key(&(row, col)) || grouped_cells.contains(&(row, col)) {
                continue;
            }
            let column = u16::try_from(col)?;
            let address = row_col_to_cell(row, column);
            let format = format_at((row, col));
            match value {
                Data::Int(value) => {
                    sheet.write_number_with_format(row, column, *value as f64, format)?;
                }
                Data::Float(value) => {
                    sheet.write_number_with_format(row, column, finite(*value)?, format)?;
                }
                Data::DateTime(value) => {
                    sheet.write_number_with_format(row, column, finite(value.as_f64())?, format)?;
                }
                Data::String(value) if value.is_empty() => {
                    sheet.write_number_with_format(row, column, 0, format)?;
                    sheet_patches.insert(address, CellPatch::EmptyString);
                }
                Data::String(value) => {
                    if let Some(runs) = original.layout.rich_labels.get(&(row, col)) {
                        let segments: Vec<_> = runs
                            .iter()
                            .map(|(font, text)| (font, text.as_str()))
                            .collect();
                        if segments
                            .iter()
                            .flat_map(|(_, text)| text.bytes())
                            .eq(value.bytes())
                        {
                            match sheet
                                .write_rich_string_with_format(row, column, &segments, format)
                            {
                                Ok(_) => continue,
                                Err(error) => prepared.omitted.push(format!(
                                    "{}!{address} 的字符格式无法写入，已保留文本：{error}",
                                    original.name
                                )),
                            }
                        } else {
                            prepared.omitted.push(format!(
                                "{}!{address} 的富文本与读取到的值不一致，已保留读取到的文本",
                                original.name
                            ));
                        }
                    }
                    sheet.write_string_with_format(row, column, value, format)?;
                }
                Data::Bool(value) => {
                    sheet.write_boolean_with_format(row, column, *value, format)?;
                }
                Data::Error(value) => {
                    // The package patch must replace this placeholder before output is written.
                    sheet.write_number_with_format(row, column, 0, format)?;
                    sheet_patches.insert(address, CellPatch::Error(package::error_token(value)));
                }
                Data::Empty => {}
                other => bail!(
                    "UNSUPPORTED: {}!{address}: BIFF8 value {other:?}",
                    original.name
                ),
            }
        }
        for &(row, col) in &original.layout.blanks {
            if cells.contains_key(&(row, col))
                || decoded_formulas.contains_key(&(row, col))
                || grouped_cells.contains(&(row, col))
            {
                continue;
            }
            let column = u16::try_from(col)?;
            if extended {
                // A numeric placeholder would leak into the chart cache before
                // the later OOXML patch restores this physical blank cell.
                sheet.write_blank(row, column, format_at((row, col)))?;
            } else {
                sheet.write_number_with_format(row, column, 0, format_at((row, col)))?;
            }
            sheet_patches.insert(row_col_to_cell(row, column), CellPatch::Blank);
        }
        for ((row, col), formula) in decoded_formulas {
            let column = u16::try_from(col)?;
            let address = row_col_to_cell(row, column);
            ensure!(
                !formula.is_empty() && !formula.starts_with("Unrecognised formula "),
                "UNSUPPORTED: {}!{address}: Calamine could not decode formula",
                original.name
            );
            let formula_text = if let Some(ranges) =
                original.formulas.external_area_references.get(&(row, col))
            {
                match add_implicit_intersection_to_external_areas(formula, ranges) {
                    Ok(formula) => formula,
                    Err(error) if extended => {
                        prepared.omitted.push(format!(
                            "{}!{address} 的旧式外部区域公式无法映射 Excel 隐式交集，保留原公式文本：{error:#}",
                            original.name
                        ));
                        formula.clone()
                    }
                    Err(error) => {
                        return Err(error)
                            .with_context(|| format!("UNSUPPORTED: {}!{address}", original.name));
                    }
                }
            } else {
                formula.clone()
            };
            let value = cells.get(&(row, col)).copied().unwrap_or(&Data::Empty);
            let cache = if extended {
                match Cache::from_xls(value) {
                    Ok(cache) => Some(cache),
                    Err(error) => {
                        prepared.omitted.push(format!(
                            "{}!{address} 的公式缓存无法迁移，已保留公式且不写入缓存：{error:#}",
                            original.name
                        ));
                        None
                    }
                }
            } else {
                Some(
                    Cache::from_xls(value)
                        .with_context(|| format!("UNSUPPORTED: {}!{address}", original.name))?,
                )
            };
            let format = format_at((row, col));
            let patch = if chart_formula_inputs
                .get(&original.name)
                .is_some_and(|positions| positions.contains(&(row, col)))
            {
                let cache = cache.context("missing validated chart formula cache")?;
                // rust_xlsxwriter 0.101 ignores formulas when building chart caches.
                // Feed its chart writer the saved value and restore the typed formula in the package.
                ensure!(
                    !formula.starts_with('='),
                    "UNSUPPORTED: unexpected chart formula syntax at {address}"
                );
                match &cache {
                    Cache::Number(value) => {
                        sheet.write_number_with_format(
                            row,
                            column,
                            value.parse::<f64>()?,
                            format,
                        )?;
                    }
                    Cache::Text(value) => {
                        sheet.write_string_with_format(row, column, value, format)?;
                    }
                    _ => bail!(
                        "UNSUPPORTED: {}!{address}: invalid chart formula cache type",
                        original.name
                    ),
                }
                CellPatch::ChartFormula {
                    text: formula_text.clone(),
                    cache,
                }
            } else {
                sheet.write_formula_with_format(row, column, formula_text.as_str(), format)?;
                CellPatch::Formula {
                    text: formula_text,
                    cache,
                }
            };
            sheet_patches.insert(address, patch);
        }
        if !sheet_patches.is_empty() {
            patches.insert(
                format!("xl/worksheets/sheet{}.xml", index + 1),
                sheet_patches,
            );
        }
    }
    for name in prepared
        .names
        .iter()
        .filter(|name| !name.is_builtin() && name.vba.is_none())
    {
        let scoped = match name.scope {
            Some(index) => format!("{}!{}", quote_sheet_name(&inventory[index].name), name.name),
            None => name.name.clone(),
        };
        output
            .define_name(scoped, &name.formula)
            .context("UNSUPPORTED: cannot write defined name")?;
    }
    if add_visible_tab {
        // Keep source tabs hidden and retain their original indices. A visible
        // information tab gives Excel a valid active sheet when it opens the copy.
        let base = "转换说明";
        let mut title = base.to_owned();
        let mut suffix = 2;
        while inventory
            .iter()
            .any(|sheet| sheet.name.eq_ignore_ascii_case(&title))
        {
            title = format!("{base}{suffix}");
            suffix += 1;
        }
        let tab = output.add_worksheet().set_name(&title)?;
        tab.set_active(true);
        tab.write_string(
            0,
            0,
            "源工作簿的所有工作表均为隐藏状态。原有工作表和隐藏状态已保留。",
        )?;
        prepared.omitted.push(format!(
            "源工作簿没有可见工作表，保留各表的隐藏状态，并新增可见活动页「{title}」"
        ));
    }
    for (index, omitted) in omitted_tables {
        let tables = &mut prepared.sheets[index].layout.tables;
        for table_index in omitted.into_iter().rev() {
            tables.remove(table_index);
        }
    }
    let inventory = &prepared.sheets;
    let links = ooxml_links::PackageLinks::build(&prepared.links, source_path, output_path)?;
    let bytes = package::patch(
        &output.save_to_buffer()?,
        patches,
        &prepared.names,
        &prepared.function_groups,
        &links,
        inventory,
        prepared.macro_enabled,
        project,
        &prepared.protection,
        &prepared.pictures,
        first_tab.filter(|&index| index > 0),
        date_1904,
        &prepared.style_xml,
        std::mem::take(&mut prepared.pivots),
        &mut prepared.omitted,
    )?;
    Ok((
        bytes,
        std::mem::take(&mut prepared.notices)
            .into_iter()
            .map(str::to_owned)
            .chain(std::mem::take(&mut prepared.omitted))
            .collect(),
    ))
}

fn absolute(row: u32, col: u32, r: usize, c: usize) -> Position {
    (row + r as u32, col + c as u32)
}

fn add_implicit_intersection_to_external_areas(
    formula: &str,
    ranges: &BTreeSet<String>,
) -> Result<String> {
    if ranges.is_empty() {
        return Ok(formula.to_owned());
    }

    let bytes = formula.as_bytes();
    let mut insertions = BTreeSet::new();
    let mut matched = BTreeSet::new();
    let mut index = 0;
    while index < bytes.len() {
        match bytes[index] {
            b'"' => index = skip_formula_string(bytes, index)?,
            b'\'' => {
                if let Some(end) = quoted_formula_name_end(bytes, index) {
                    let bang = end + 1;
                    if bytes.get(bang) == Some(&b'!') && formula[index + 1..end].contains('[') {
                        if let Some(range) = external_range_after_bang(formula, bang, ranges) {
                            matched.insert(range.to_owned());
                            if index == 0 || bytes[index - 1] != b'@' {
                                insertions.insert(index);
                            }
                        }
                    }
                    index = bang + usize::from(bytes.get(bang) == Some(&b'!'));
                } else {
                    index += 1;
                }
            }
            b'[' => {
                if let Some(bang) = unquoted_external_bang(bytes, index) {
                    if let Some(range) = external_range_after_bang(formula, bang, ranges) {
                        matched.insert(range.to_owned());
                        if index == 0 || bytes[index - 1] != b'@' {
                            insertions.insert(index);
                        }
                    }
                    index = bang + 1;
                } else {
                    index += 1;
                }
            }
            _ => index += formula[index..].chars().next().map_or(1, char::len_utf8),
        }
    }

    ensure!(
        matched == *ranges,
        "could not locate all BIFF external area references in formula text"
    );
    let mut output = formula.to_owned();
    for index in insertions.into_iter().rev() {
        output.insert(index, '@');
    }
    Ok(output)
}

fn skip_formula_string(bytes: &[u8], start: usize) -> Result<usize> {
    let mut index = start + 1;
    while index < bytes.len() {
        if bytes[index] == b'"' {
            if bytes.get(index + 1) == Some(&b'"') {
                index += 2;
            } else {
                return Ok(index + 1);
            }
        } else {
            index += 1;
        }
    }
    bail!("unterminated string literal in formula")
}

fn quoted_formula_name_end(bytes: &[u8], start: usize) -> Option<usize> {
    let mut index = start + 1;
    while index < bytes.len() {
        if bytes[index] == b'\'' {
            if bytes.get(index + 1) == Some(&b'\'') {
                index += 2;
            } else {
                return Some(index);
            }
        } else {
            index += 1;
        }
    }
    None
}

fn unquoted_external_bang(bytes: &[u8], start: usize) -> Option<usize> {
    let mut index = start + 1;
    while index < bytes.len() {
        match bytes[index] {
            b'!' => return Some(index),
            b'(' | b')' | b',' | b';' | b'+' | b'-' | b'*' | b'/' | b'^' | b'&' | b'"' => {
                return None;
            }
            _ => index += 1,
        }
    }
    None
}

fn external_range_after_bang<'a>(
    formula: &'a str,
    bang: usize,
    ranges: &'a BTreeSet<String>,
) -> Option<&'a str> {
    let start = bang + 1;
    ranges.iter().find_map(|range| {
        let end = start.checked_add(range.len())?;
        if formula.get(start..end)? != range {
            return None;
        }
        let next = formula.as_bytes().get(end).copied();
        let boundary = next.is_none_or(|byte| {
            !byte.is_ascii_alphanumeric() && !matches!(byte, b'_' | b'$' | b':')
        });
        boundary.then_some(range.as_str())
    })
}

fn reconcile_decoded_formula_inventory(
    decoded_formulas: &mut BTreeMap<Position, &String>,
    biff_formulas: &BTreeSet<Position>,
    sheet_name: &str,
    extended: bool,
    omitted: &mut Vec<String>,
) -> Result<()> {
    let outside_inventory = decoded_formulas
        .keys()
        .filter(|position| !biff_formulas.contains(position))
        .copied()
        .collect::<Vec<_>>();
    ensure!(
        extended || outside_inventory.is_empty(),
        "UNSUPPORTED: {sheet_name}: Calamine found formulas outside the BIFF inventory"
    );
    for position in outside_inventory {
        decoded_formulas.remove(&position);
        let address = row_col_to_cell(position.0, position.1 as u16);
        omitted.push(format!(
            "{sheet_name}!{address} 的公式无法与 BIFF 记录对应，未迁移公式文本；将保留可读取的单元格缓存"
        ));
    }
    Ok(())
}

fn write_group_cache_input(
    sheet: &mut Worksheet,
    row: u32,
    column: u16,
    cache: &Cache,
    format: &Format,
) -> Result<()> {
    match cache {
        // A literal lets charts read the saved result before the XML patch.
        Cache::Number(value) => {
            sheet.write_number_with_format(row, column, value.parse::<f64>()?, format)?
        }
        Cache::Boolean(value) => sheet.write_boolean_with_format(row, column, *value, format)?,
        Cache::Text(value) if !value.is_empty() => {
            sheet.write_string_with_format(row, column, value, format)?
        }
        Cache::Text(_) | Cache::Error(_) => {
            sheet.write_formula_with_format(row, column, "0", format)?
        }
    };
    Ok(())
}

fn finite(value: f64) -> Result<f64> {
    ensure!(value.is_finite(), "UNSUPPORTED: non-finite XLS number");
    Ok(value)
}

#[cfg(test)]
mod formula_inventory_tests {
    use super::*;

    #[test]
    fn external_area_formula_adds_implicit_intersection_without_touching_strings() -> Result<()> {
        let ranges = BTreeSet::from(["$A$1:B1".to_owned()]);
        let formula = r#"=SUM('C:\Reports\[source.xls]O''Brien data'!$A$1:B1)+"!$A$1:B1""#;

        assert_eq!(
            add_implicit_intersection_to_external_areas(formula, &ranges)?,
            r#"=SUM(@'C:\Reports\[source.xls]O''Brien data'!$A$1:B1)+"!$A$1:B1""#
        );
        Ok(())
    }

    #[test]
    fn external_area_formula_does_not_double_prefix_or_match_partial_ranges() -> Result<()> {
        let ranges = BTreeSet::from(["$A$1:B1".to_owned()]);
        let prefixed = r#"=SUM(@'[1]Data'!$A$1:B1)"#;
        let partial = r#"=SUM('[1]Data'!$A$1:B10)"#;

        assert_eq!(
            add_implicit_intersection_to_external_areas(prefixed, &ranges)?,
            prefixed
        );
        assert!(add_implicit_intersection_to_external_areas(partial, &ranges).is_err());
        Ok(())
    }

    #[test]
    fn unquoted_external_area_formula_is_supported() -> Result<()> {
        let ranges = BTreeSet::from(["A1:B1".to_owned()]);
        assert_eq!(
            add_implicit_intersection_to_external_areas("=SUM([Book.xls]Data!A1:B1)", &ranges)?,
            "=SUM(@[Book.xls]Data!A1:B1)"
        );
        Ok(())
    }

    #[test]
    fn extended_profile_downgrades_formula_outside_biff_inventory() -> Result<()> {
        let known_formula = "=1+1".to_owned();
        let unmapped_formula = "=2+2".to_owned();
        let mut decoded = BTreeMap::from([((0, 0), &known_formula), ((9, 26), &unmapped_formula)]);
        let biff = BTreeSet::from([(0, 0)]);
        let mut omitted = Vec::new();

        reconcile_decoded_formula_inventory(&mut decoded, &biff, "Sales", true, &mut omitted)?;

        assert_eq!(decoded, BTreeMap::from([((0, 0), &known_formula)]));
        assert_eq!(omitted.len(), 1);
        assert!(omitted[0].contains("Sales!AA10"));
        assert!(omitted[0].contains("保留可读取的单元格缓存"));
        Ok(())
    }

    #[test]
    fn original_profile_keeps_formula_inventory_rejection() {
        let known_formula = "=1+1".to_owned();
        let unmapped_formula = "=2+2".to_owned();
        let mut decoded = BTreeMap::from([((0, 0), &known_formula), ((9, 26), &unmapped_formula)]);
        let biff = BTreeSet::from([(0, 0)]);
        let mut omitted = Vec::new();

        let error =
            reconcile_decoded_formula_inventory(&mut decoded, &biff, "Sales", false, &mut omitted)
                .unwrap_err();

        assert!(error.to_string().contains("outside the BIFF inventory"));
        assert_eq!(decoded.len(), 2);
        assert!(omitted.is_empty());
    }
}
