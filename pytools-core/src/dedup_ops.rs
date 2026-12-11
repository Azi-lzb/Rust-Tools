//! Duplicate detection and edit-plan construction for menu 2.

use crate::config::DedupTask;
use anyhow::{bail, ensure, Context, Result};
use excel_aspose::{
    AsposeWorkerBackend, CandidateWorkbook, ModifyEngine, ModifyRequest, WorkbookOperation,
    WorkbookRequest,
};
use excel_editor::{
    inspect_xlsx_profile, CellValue, EditExecutionReport, EditOperation, EngineId, ExcelEditPlan,
    OutputValidator, PreservationRequirement, WorkbookFeature, WorkbookFormat,
};
use excel_reader::{
    read_defined_names, read_ooxml_comments, read_selected_workbook_cells, read_sheet_names,
    read_value_columns_with_iso_dates, read_workbook, read_workbook_sheets, read_xlsx_effective_cell_number_formats,
    CellNumberFormatRequest, CellValue as ReaderCellValue, DefinedNameParseStatus,
    DefinedNameRecord, SelectedWorkbookCells, SheetDump, WorkbookDump,
};
use serde::{Deserialize, Serialize};
use std::{
    collections::{BTreeMap, BTreeSet, HashMap, HashSet},
    fs,
    path::{Path, PathBuf},
    sync::atomic::{AtomicU64, Ordering},
    time::{Instant, SystemTime, UNIX_EPOCH},
};

type DateIsoMap = std::collections::HashMap<(String, String), String>;
static DUPLICATE_RESULT_TEMP_SEQUENCE: AtomicU64 = AtomicU64::new(0);

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum DuplicateAction {
    Check,
    Mark,
    Delete,
}

#[derive(Clone, Debug, Default, Serialize)]
pub struct DuplicatePlanSummary {
    pub workbook: Option<PathBuf>,
    pub hit_sheets: usize,
    pub duplicate_rows: usize,
    pub merged_tasks: usize,
    pub skipped_tasks: usize,
    pub plan: Option<ExcelEditPlan>,
}

#[derive(Clone, Debug, Default, Serialize)]
pub struct DuplicatePrecheck {
    pub ok: usize,
    pub warn: usize,
    pub fail: usize,
    pub issues: Vec<String>,
}

/// A serialized 2-5 append plan. Existing target workbooks are edited through
/// ExcelEditPlan; a missing target is created as a new XLSX with the shared
/// writer. Both paths produce a candidate file and leave configured targets
/// untouched until the caller chooses to replace them.
#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct AppendTargetPlan {
    pub target: PathBuf,
    pub candidate: PathBuf,
    pub target_existed: bool,
    /// SHA-256 of an existing target when the plan was created. Execution
    /// uses it as an optimistic concurrency check before replacing the file.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub target_sha256: Option<String>,
    pub task_ok: usize,
    pub task_skipped: usize,
    pub appended_rows: usize,
    pub duplicate_rows_filtered: usize,
    pub merged_tasks: usize,
    pub issues: Vec<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub config_results: Vec<AppendConfigResult>,
    pub edit_plan: Option<ExcelEditPlan>,
    pub new_workbook: Option<NewAppendWorkbook>,
    /// Replacement sheets for PT-1-3/PT-1-4. The workbook-level edit plan
    /// imports these into an existing target while preserving other sheets.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub replacement_workbook: Option<NewAppendWorkbook>,
    /// .xls 目标的 COM 追加操作（序列化的工作表和类型化单元格操作）；
    /// .xlsx 目标为 None（走 edit_plan openpyxl 路径）。
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub xls_operations: Option<Vec<serde_json::Value>>,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct AppendConfigResult {
    pub row_no: usize,
    pub target_sheet: String,
    pub planning_elapsed_ms: u128,
    #[serde(flatten)]
    pub outcome: AppendConfigOutcome,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(tag = "planning_status", rename_all = "snake_case")]
pub enum AppendConfigOutcome {
    Ready {
        planned_appended_rows: usize,
        duplicate_rows_filtered: usize,
    },
    Skipped {
        reason: String,
    },
    Merged {
        original_row: usize,
    },
}

impl AppendTargetPlan {
    fn record_config(&mut self, task: &DedupTask, started: Instant, outcome: AppendConfigOutcome) {
        self.config_results.push(AppendConfigResult {
            row_no: task.row_no,
            target_sheet: task.target_ws.clone(),
            planning_elapsed_ms: started.elapsed().as_millis(),
            outcome,
        });
    }

    fn skip_config(&mut self, task: &DedupTask, started: Instant, reason: &str, issue: String) {
        self.task_skipped += 1;
        self.issues.push(format!("row {}: {issue}", task.row_no));
        self.record_config(
            task,
            started,
            AppendConfigOutcome::Skipped {
                reason: reason.to_owned(),
            },
        );
    }
}

#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct NewAppendWorkbook {
    pub sheets: Vec<NewAppendSheet>,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct NewAppendSheet {
    pub name: String,
    /// Rows include the header at index zero.
    pub rows: Vec<Vec<AppendCell>>,
    /// Match the legacy wide-summary DataFrame header style on row zero.
    #[serde(default)]
    pub style_header_row: bool,
    /// Match pandas/openpyxl's default bold table header without adding the
    /// wide-summary borders and alignment.
    #[serde(default)]
    pub header_bold: bool,
    /// Apply the legacy data-date number format to this zero-based column.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub data_date_column: Option<usize>,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(tag = "kind", content = "value", rename_all = "snake_case")]
pub enum AppendCell {
    Value(CellValue),
    Formula(String),
    Number {
        serial: String,
        number_format: String,
    },
    DateTime {
        serial: String,
        number_format: String,
    },
}

/// Build a plan for the two comment-based duplicate actions.
pub fn build_comment_duplicate_plan(
    input: &Path,
    output: &Path,
    action: DuplicateAction,
) -> Result<DuplicatePlanSummary> {
    ensure_xlsx(input, output)?;
    let dump = read_workbook(input).with_context(|| format!("read {}", input.display()))?;
    let date_values = date_iso_map(input, &dump.sheets)?;
    let profile = inspect_xlsx_profile(input)?;
    let mut operations = Vec::new();
    let mut hit_sheets = 0;
    let mut duplicate_rows = 0;
    for sheet in &dump.sheets {
        let a1 = sheet
            .comments
            .get("A1")
            .map(|value| normalize(value))
            .unwrap_or_default();
        if !a1.contains("源数据") {
            continue;
        }
        hit_sheets += 1;
        let key_cols = comment_key_columns(sheet);
        let duplicate = duplicate_rows_for_sheet(sheet, &key_cols, &date_values);
        duplicate_rows += duplicate.len();
        append_duplicate_operations(&mut operations, sheet, duplicate, action);
    }
    let mut plan = make_plan(input, output, profile, operations, "comment-duplicate")?;
    if let Some(plan) = plan.as_mut() {
        plan.preserve = duplicate_preservation(action);
    }
    Ok(DuplicatePlanSummary {
        workbook: Some(input.to_path_buf()),
        hit_sheets,
        duplicate_rows,
        merged_tasks: 0,
        skipped_tasks: 0,
        plan,
    })
}

/// Build a combined plan for config-driven check/delete tasks. Duplicate
/// definitions with the same source sheet and key columns are applied once.
pub fn build_config_duplicate_plan(
    tasks: &[DedupTask],
    output_by_input: &BTreeMap<PathBuf, PathBuf>,
    action: DuplicateAction,
) -> Result<Vec<DuplicatePlanSummary>> {
    let mut groups = BTreeMap::<PathBuf, Vec<&DedupTask>>::new();
    let mut seen = HashSet::new();
    let mut merged = 0usize;
    let mut skipped = 0usize;
    for task in tasks.iter().filter(|task| task.enabled) {
        let Some(input) = task.source_wb.as_ref() else {
            skipped += 1;
            continue;
        };
        if !input.is_file()
            || !task.source_wb.as_ref().is_some_and(|p| is_xlsx(p))
            || task.source_ws.trim().is_empty()
        {
            skipped += 1;
            continue;
        }
        let signature = (input.clone(), task.source_ws.clone(), task.key_cols.clone());
        if !seen.insert(signature) {
            merged += 1;
            continue;
        }
        groups.entry(input.clone()).or_default().push(task);
    }
    let mut summaries = Vec::new();
    for (input, grouped) in groups {
        let output = output_by_input
            .get(&input)
            .with_context(|| format!("missing output mapping for {}", input.display()))?;
        let dump = read_workbook(&input).with_context(|| format!("read {}", input.display()))?;
        let date_values = date_iso_map(&input, &dump.sheets)?;
        let profile = inspect_xlsx_profile(&input)?;
        let mut operations = Vec::new();
        let mut hit_sheets = 0;
        let mut duplicate_count = 0;
        let mut surviving_rows_by_sheet = BTreeMap::<String, Vec<usize>>::new();
        for task in grouped {
            let Some(sheet) = dump
                .sheets
                .iter()
                .find(|sheet| sheet.name == task.source_ws)
            else {
                skipped += 1;
                continue;
            };
            hit_sheets += 1;
            let key_cols = if task.key_cols.is_empty() {
                (1..=used_column_count(sheet)).collect()
            } else {
                task.key_cols.clone()
            };
            // Python applies config rows sequentially to the already-mutated
            // worksheet. For delete mode, later tasks therefore see row
            // numbers after earlier deletions. Keep a virtual row map so each
            // planned DeleteRows operation uses the same intermediate
            // coordinates that Python would see.
            let duplicate = if action == DuplicateAction::Delete {
                let last_row = used_row_count(sheet);
                let surviving = surviving_rows_by_sheet
                    .entry(sheet.name.clone())
                    .or_insert_with(|| (1..=last_row).collect());
                duplicate_rows_for_surviving_rows(sheet, &key_cols, surviving, &date_values)
            } else {
                duplicate_rows_for_sheet(sheet, &key_cols, &date_values)
            };
            duplicate_count += duplicate.len();
            append_duplicate_operations(&mut operations, sheet, duplicate.clone(), action);
            if action == DuplicateAction::Delete && !duplicate.is_empty() {
                if let Some(surviving) = surviving_rows_by_sheet.get_mut(&sheet.name) {
                    let duplicate_positions = duplicate.into_iter().collect::<BTreeSet<_>>();
                    let mut current_row = 1usize;
                    surviving.retain(|_| {
                        let keep = !duplicate_positions.contains(&current_row);
                        current_row += 1;
                        keep
                    });
                }
            }
        }
        let mut plan = make_plan(&input, output, profile, operations, "config-duplicate")?;
        if let Some(plan) = plan.as_mut() {
            plan.preserve = duplicate_preservation(action);
        }
        summaries.push(DuplicatePlanSummary {
            workbook: Some(input),
            hit_sheets,
            duplicate_rows: duplicate_count,
            merged_tasks: merged,
            skipped_tasks: skipped,
            plan,
        });
    }
    Ok(summaries)
}

/// Create a new data-only duplicate result workbook.
/// The source is never opened for writing; unsupported workbook features fail closed.
pub fn write_config_duplicate_check_candidate(
    input: &Path,
    output: &Path,
    plan: Option<&ExcelEditPlan>,
) -> Result<PathBuf> {
    write_config_duplicate_result_candidate(input, output, plan, DuplicateAction::Check)
}

/// Create a new, data-only workbook with configured duplicate rows removed.
/// The source is never opened for writing; unsupported workbook features fail closed.
pub fn write_config_duplicate_delete_candidate(
    input: &Path,
    output: &Path,
    plan: Option<&ExcelEditPlan>,
) -> Result<PathBuf> {
    write_config_duplicate_result_candidate(input, output, plan, DuplicateAction::Delete)
}

fn write_config_duplicate_result_candidate(
    input: &Path,
    output: &Path,
    plan: Option<&ExcelEditPlan>,
    action: DuplicateAction,
) -> Result<PathBuf> {
    anyhow::ensure!(
        matches!(action, DuplicateAction::Check | DuplicateAction::Delete),
        "unsupported configured duplicate output action"
    );
    ensure_xlsx(input, output)?;
    anyhow::ensure!(
        !output.exists(),
        "refusing to overwrite {}",
        output.display()
    );
    if let Some(plan) = plan {
        anyhow::ensure!(plan.input == input, "duplicate plan input changed");
        anyhow::ensure!(plan.output == output, "duplicate plan output changed");
    }

    let source = read_workbook(input).with_context(|| format!("read {}", input.display()))?;
    let input_number_formats = read_numeric_cell_formats(input, &source)?;
    let mut duplicate_rows = BTreeMap::<String, BTreeSet<usize>>::new();
    let mut current_rows_by_sheet = BTreeMap::<String, Vec<usize>>::new();
    if action == DuplicateAction::Delete {
        for sheet in &source.sheets {
            current_rows_by_sheet.insert(sheet.name.clone(), (1..=used_row_count(sheet)).collect());
        }
    }
    if let Some(plan) = plan {
        for operation in &plan.operations {
            match (action, operation) {
                (DuplicateAction::Check, EditOperation::SetCellFillColor { sheet, cell, argb }) => {
                    anyhow::ensure!(
                        argb.eq_ignore_ascii_case("FFFF0000"),
                        "unexpected duplicate check fill color {argb:?}"
                    );
                    let (row, _) = parse_a1(cell)
                        .with_context(|| format!("invalid duplicate mark cell {cell:?}"))?;
                    anyhow::ensure!(
                        source
                            .sheets
                            .iter()
                            .any(|candidate| candidate.name == *sheet),
                        "duplicate mark targets unknown worksheet {sheet:?}"
                    );
                    duplicate_rows.entry(sheet.clone()).or_default().insert(row);
                }
                (
                    DuplicateAction::Delete,
                    EditOperation::DeleteRows {
                        sheet,
                        first_row,
                        count,
                    },
                ) => {
                    let rows = current_rows_by_sheet.get_mut(sheet).with_context(|| {
                        format!("delete plan targets unknown worksheet {sheet:?}")
                    })?;
                    let start = usize::try_from(*first_row)
                        .context("duplicate deletion start row exceeds usize")?
                        .checked_sub(1)
                        .context("duplicate deletion row must be 1-based")?;
                    let end = start
                        .checked_add(usize::try_from(*count).context("row count exceeds usize")?)
                        .context("duplicate deletion range overflows")?;
                    anyhow::ensure!(
                        end <= rows.len(),
                        "duplicate deletion range exceeds current worksheet rows"
                    );
                    rows.drain(start..end);
                }
                _ => anyhow::bail!(
                    "duplicate plan contains an operation incompatible with {action:?}"
                ),
            }
        }
    }
    let output_rows_by_sheet = if action == DuplicateAction::Delete {
        current_rows_by_sheet
            .into_iter()
            .map(|(sheet, source_rows)| {
                let output_rows = source_rows
                    .into_iter()
                    .enumerate()
                    .map(|(output_index, source_row)| (source_row, output_index + 1))
                    .collect::<BTreeMap<_, _>>();
                (sheet, output_rows)
            })
            .collect::<BTreeMap<_, _>>()
    } else {
        BTreeMap::new()
    };

    let red_fill =
        excel_writer::Format::new().set_background_color(excel_writer::Color::RGB(0xFF_00_00));
    let mut number_formats = BTreeMap::<String, excel_writer::Format>::new();
    let mut red_number_formats = BTreeMap::<String, excel_writer::Format>::new();
    let mut expected_number_formats = BTreeMap::<String, BTreeMap<String, String>>::new();
    let mut workbook = excel_writer::Workbook::new();
    for sheet in &source.sheets {
        anyhow::ensure!(
            sheet.formula_status == "read_by_calamine",
            "formula metadata unavailable for duplicate output worksheet {:?}",
            sheet.name
        );
        anyhow::ensure!(
            sheet.formulas.is_empty(),
            "pure-data duplicate output does not support formula cells in worksheet {:?}",
            sheet.name
        );
        anyhow::ensure!(
            sheet.comments_status == "read_by_namespace_aware_ooxml_supplement"
                && sheet.comments.is_empty(),
            "pure-data duplicate output cannot preserve comments in worksheet {:?}",
            sheet.name
        );
        anyhow::ensure!(
            sheet.merge_status == "read_by_calamine" && sheet.merges.is_empty(),
            "pure-data duplicate output cannot preserve merged cells in worksheet {:?}",
            sheet.name
        );
        anyhow::ensure!(
            sheet.conditional_formatting_status == "read_by_namespace_aware_ooxml_supplement"
                && sheet.conditional_formatting.is_empty(),
            "pure-data duplicate output cannot preserve conditional formatting in worksheet {:?}",
            sheet.name
        );
        anyhow::ensure!(
            sheet.data_validations_status == "read_by_namespace_aware_ooxml_supplement"
                && sheet.data_validations.is_empty(),
            "pure-data duplicate output cannot preserve data validations in worksheet {:?}",
            sheet.name
        );
        anyhow::ensure!(
            !sheet.values.values().any(|value| {
                value.get("type").and_then(serde_json::Value::as_str) == Some("error")
            }),
            "typed Excel error cells cannot be written by the duplicate output engine in worksheet {:?}",
            sheet.name
        );

        let marked_rows = duplicate_rows.get(&sheet.name);
        let max_row = used_row_count(sheet);
        let max_column = used_column_count(sheet);
        let worksheet = workbook.add_worksheet();
        worksheet.set_name(&sheet.name)?;
        for (address, value) in &sheet.values {
            let Some((row, column)) = parse_a1(address) else {
                anyhow::bail!("invalid source cell address {address:?}");
            };
            let output_row = if action == DuplicateAction::Delete {
                output_rows_by_sheet
                    .get(&sheet.name)
                    .and_then(|rows| rows.get(&row))
                    .copied()
            } else {
                Some(row)
            };
            let Some(output_row) = output_row else {
                continue;
            };
            let row_index = u32::try_from(output_row.saturating_sub(1))
                .context("worksheet row exceeds XLSX limit")?;
            let column_index = u16::try_from(column.saturating_sub(1))
                .context("worksheet column exceeds XLSX limit")?;
            let marked = action == DuplicateAction::Check
                && marked_rows.is_some_and(|rows| rows.contains(&row));
            let value = ReaderCellValue::from_probe_json(value)
                .with_context(|| format!("decode {}/{}", sheet.name, address))?;
            let number_format = match &value {
                ReaderCellValue::Number(_)
                | ReaderCellValue::Integer(_)
                | ReaderCellValue::DateTimeSerial(_) => Some(
                    input_number_formats
                        .get(&sheet.name)
                        .and_then(|formats| formats.get(address))
                        .map(String::as_str)
                        .with_context(|| {
                            format!("number format metadata missing at {}!{address}", sheet.name)
                        })?,
                ),
                _ => None,
            };
            if let Some(number_format) = number_format {
                expected_number_formats
                    .entry(sheet.name.clone())
                    .or_default()
                    .insert(cell_address(output_row, column), number_format.to_owned());
            }
            match value {
                ReaderCellValue::Empty => {
                    if marked {
                        worksheet.write_blank(row_index, column_index, &red_fill)?;
                    }
                }
                ReaderCellValue::Text(value) => {
                    if marked {
                        worksheet.write_string_with_format(
                            row_index,
                            column_index,
                            &value,
                            &red_fill,
                        )?;
                    } else {
                        worksheet.write_string(row_index, column_index, &value)?;
                    }
                }
                ReaderCellValue::Number(value) => {
                    anyhow::ensure!(
                        value.is_finite(),
                        "non-finite value at {}/{}",
                        sheet.name,
                        address
                    );
                    let number_format = number_format.expect("numeric value has a number format");
                    if marked {
                        let format = red_number_formats
                            .entry(number_format.to_owned())
                            .or_insert_with(|| {
                                excel_writer::Format::new()
                                    .set_background_color(excel_writer::Color::RGB(0xFF_00_00))
                                    .set_num_format(number_format)
                            });
                        worksheet.write_number_with_format(
                            row_index,
                            column_index,
                            value,
                            format,
                        )?;
                    } else {
                        let format = number_formats
                            .entry(number_format.to_owned())
                            .or_insert_with(|| {
                                excel_writer::Format::new().set_num_format(number_format)
                            });
                        worksheet.write_number_with_format(
                            row_index,
                            column_index,
                            value,
                            format,
                        )?;
                    }
                }
                ReaderCellValue::Integer(value) => {
                    let number = value as f64;
                    anyhow::ensure!(
                        number as i128 == value as i128,
                        "integer value at {}/{} cannot be represented without precision loss",
                        sheet.name,
                        address
                    );
                    let number_format = number_format.expect("integer value has a number format");
                    if marked {
                        let format = red_number_formats
                            .entry(number_format.to_owned())
                            .or_insert_with(|| {
                                excel_writer::Format::new()
                                    .set_background_color(excel_writer::Color::RGB(0xFF_00_00))
                                    .set_num_format(number_format)
                            });
                        worksheet.write_number_with_format(
                            row_index,
                            column_index,
                            number,
                            format,
                        )?;
                    } else {
                        let format = number_formats
                            .entry(number_format.to_owned())
                            .or_insert_with(|| {
                                excel_writer::Format::new().set_num_format(number_format)
                            });
                        worksheet.write_number_with_format(
                            row_index,
                            column_index,
                            number,
                            format,
                        )?;
                    }
                }
                ReaderCellValue::Boolean(value) => {
                    if marked {
                        worksheet.write_boolean_with_format(
                            row_index,
                            column_index,
                            value,
                            &red_fill,
                        )?;
                    } else {
                        worksheet.write_boolean(row_index, column_index, value)?;
                    }
                }
                ReaderCellValue::DateTimeSerial(value) => {
                    anyhow::ensure!(
                        value.is_finite(),
                        "non-finite date at {}/{}",
                        sheet.name,
                        address
                    );
                    let number_format = number_format.expect("date serial has a number format");
                    if marked {
                        let format = red_number_formats
                            .entry(number_format.to_owned())
                            .or_insert_with(|| {
                                excel_writer::Format::new()
                                    .set_background_color(excel_writer::Color::RGB(0xFF_00_00))
                                    .set_num_format(number_format)
                            });
                        worksheet.write_number_with_format(
                            row_index,
                            column_index,
                            value,
                            format,
                        )?;
                    } else {
                        let format = number_formats
                            .entry(number_format.to_owned())
                            .or_insert_with(|| {
                                excel_writer::Format::new().set_num_format(number_format)
                            });
                        worksheet.write_number_with_format(
                            row_index,
                            column_index,
                            value,
                            format,
                        )?;
                    }
                }
                ReaderCellValue::DateTimeIso(_) | ReaderCellValue::DurationIso(_) => {
                    anyhow::bail!(
                        "ISO-typed date or duration at {}/{} cannot be preserved by the duplicate output engine",
                        sheet.name,
                        address
                    );
                }
                ReaderCellValue::Error(value) => {
                    anyhow::bail!(
                        "typed Excel error at {}/{} cannot be written as a duplicate result value: {value}",
                        sheet.name,
                        address
                    );
                }
            }
        }

        if action == DuplicateAction::Check {
            if let Some(marked_rows) = marked_rows {
                for row in marked_rows {
                    for column in 1..=max_column {
                        let address = cell_address(*row, column);
                        if !sheet.values.contains_key(&address) {
                            let row_index = u32::try_from(row.saturating_sub(1))
                                .context("worksheet row exceeds XLSX limit")?;
                            let column_index = u16::try_from(column.saturating_sub(1))
                                .context("worksheet column exceeds XLSX limit")?;
                            worksheet.write_blank(row_index, column_index, &red_fill)?;
                        }
                    }
                }
            }
        }
        anyhow::ensure!(
            max_row <= 1_048_576 && max_column <= 16_384,
            "source worksheet {:?} exceeds XLSX dimensions",
            sheet.name
        );
    }

    let profile = inspect_xlsx_profile(input)?;
    anyhow::ensure!(
        profile.inventory_complete,
        "duplicate output cannot rebuild a workbook with unknown OOXML parts"
    );
    let unsupported_features = profile
        .features_present
        .iter()
        .filter(|feature| **feature != WorkbookFeature::Relationships)
        .map(|feature| format!("{feature:?}"))
        .collect::<Vec<_>>();
    anyhow::ensure!(
        unsupported_features.is_empty(),
        "duplicate output cannot rebuild workbook with unsupported features: {}",
        unsupported_features.join(", ")
    );
    let defined_names = excel_reader::read_defined_names(input)?;
    anyhow::ensure!(
        defined_names.is_empty(),
        "duplicate output cannot preserve workbook defined names"
    );

    let parent = output
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    fs::create_dir_all(parent)?;
    let candidate = reserve_duplicate_result_temp(output)?;
    let validation = (|| -> Result<()> {
        workbook
            .save(&candidate)
            .with_context(|| format!("write duplicate result candidate {}", candidate.display()))?;
        let reopened = read_workbook(&candidate).with_context(|| {
            format!("reopen duplicate result candidate {}", candidate.display())
        })?;
        anyhow::ensure!(
            reopened.sheets.len() == source.sheets.len(),
            "duplicate result output worksheet count changed"
        );
        for (expected, actual) in source.sheets.iter().zip(&reopened.sheets) {
            anyhow::ensure!(
                expected.name == actual.name,
                "duplicate result output worksheet order/name changed"
            );
            let expected_values = if action == DuplicateAction::Delete {
                let rows = output_rows_by_sheet
                    .get(&expected.name)
                    .context("duplicate deletion output row map is missing")?;
                let mut values = BTreeMap::new();
                for (address, value) in &expected.values {
                    let (source_row, column) = parse_a1(address)
                        .with_context(|| format!("invalid source cell address {address:?}"))?;
                    if let Some(output_row) = rows.get(&source_row) {
                        values.insert(cell_address(*output_row, column), value.clone());
                    }
                }
                values
            } else {
                expected.values.clone()
            };
            anyhow::ensure!(
                expected_values == actual.values,
                "duplicate result output values/types differ in worksheet {:?}",
                expected.name
            );
            anyhow::ensure!(
                actual.formulas.is_empty() && actual.comments.is_empty(),
                "duplicate result output unexpectedly contains formulas or comments"
            );
        }
        let actual_number_formats = read_numeric_cell_formats(&candidate, &reopened)?;
        anyhow::ensure!(
            expected_number_formats == actual_number_formats,
            "duplicate result output numeric number formats differ from the source rows"
        );
        Ok(())
    })();
    if let Err(error) = validation {
        let _ = fs::remove_file(&candidate);
        return Err(error);
    }
    if let Err(error) = crate::file_commit::create_target_from_candidate(&candidate, output) {
        let _ = fs::remove_file(&candidate);
        return Err(error);
    }
    let _ = fs::remove_file(&candidate);
    Ok(output.to_path_buf())
}

type NumberFormatsBySheet = BTreeMap<String, BTreeMap<String, String>>;

fn read_numeric_cell_formats(
    path: &Path,
    workbook: &excel_reader::WorkbookDump,
) -> Result<NumberFormatsBySheet> {
    let requests = workbook
        .sheets
        .iter()
        .flat_map(|sheet| {
            sheet.values.iter().filter_map(move |(address, value)| {
                matches!(
                    value.get("type").and_then(serde_json::Value::as_str),
                    Some("number" | "integer" | "datetime_serial")
                )
                .then(|| CellNumberFormatRequest {
                    sheet_name: sheet.name.clone(),
                    cell_reference: address.clone(),
                })
            })
        })
        .collect::<Vec<_>>();
    let metadata = read_xlsx_effective_cell_number_formats(path, &requests)
        .with_context(|| format!("read numeric cell formats from {}", path.display()))?;
    anyhow::ensure!(
        metadata.len() == requests.len(),
        "number-format reader returned incomplete metadata for {}",
        path.display()
    );
    let mut formats = NumberFormatsBySheet::new();
    for info in metadata {
        let format_code = info.format_code.with_context(|| {
            format!(
                "unsupported built-in number format id {} at {}!{}",
                info.number_format_id, info.sheet_name, info.cell_reference
            )
        })?;
        formats
            .entry(info.sheet_name)
            .or_default()
            .insert(info.cell_reference, format_code);
    }
    Ok(formats)
}

fn reserve_duplicate_result_temp(output: &Path) -> Result<PathBuf> {
    let parent = output
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let stem = output
        .file_stem()
        .and_then(|stem| stem.to_str())
        .unwrap_or("duplicate-result");
    for _ in 0..1000 {
        let sequence = DUPLICATE_RESULT_TEMP_SEQUENCE.fetch_add(1, Ordering::Relaxed);
        let candidate = parent.join(format!(
            ".{stem}.pytools-dedup-{}-{sequence}.tmp.xlsx",
            std::process::id()
        ));
        match fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&candidate)
        {
            Ok(file) => {
                drop(file);
                return Ok(candidate);
            }
            Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(error) => {
                return Err(error).with_context(|| {
                    format!("reserve duplicate result candidate {}", candidate.display())
                });
            }
        }
    }
    bail!(
        "cannot reserve a unique duplicate result candidate beside {}",
        output.display()
    )
}

fn duplicate_preservation(action: DuplicateAction) -> BTreeSet<PreservationRequirement> {
    // Match the contract to the operation. Marking changes targeted fills;
    // deleting rows must also move surviving row-attached objects and
    // references. Rewriting the XLSX package means byte-identical package
    // parts are not a valid requirement for either operation.
    match action {
        DuplicateAction::Check | DuplicateAction::Mark => BTreeSet::from([
            PreservationRequirement::CellValuesAndTypes,
            PreservationRequirement::FormulaText,
            PreservationRequirement::CommentsAndPositions,
            PreservationRequirement::Styles,
            PreservationRequirement::MergedRanges,
            PreservationRequirement::SheetIdentityAndOrder,
        ]),
        DuplicateAction::Delete => BTreeSet::from([
            PreservationRequirement::CellValuesAndTypes,
            PreservationRequirement::FormulaText,
            PreservationRequirement::CommentsAndPositions,
            PreservationRequirement::Styles,
            PreservationRequirement::MergedRanges,
            PreservationRequirement::DefinedNames,
            PreservationRequirement::RowAndColumnDimensions,
            PreservationRequirement::Relationships,
            PreservationRequirement::SheetIdentityAndOrder,
        ]),
    }
}

pub fn precheck_dedup_tasks(tasks: &[DedupTask]) -> DuplicatePrecheck {
    let mut result = DuplicatePrecheck::default();
    let mut source_sheets_by_path =
        BTreeMap::<PathBuf, std::result::Result<BTreeSet<String>, String>>::new();
    for task in tasks.iter().filter(|task| task.enabled) {
        let mut errors = Vec::new();
        let Some(input) = task.source_wb.as_ref() else {
            errors.push("source workbook is empty".to_owned());
            result.fail += 1;
            result.issues.extend(
                errors
                    .into_iter()
                    .map(|e| format!("row {}: {e}", task.row_no)),
            );
            continue;
        };
        if !input.is_file() {
            errors.push(format!(
                "source workbook does not exist: {}",
                input.display()
            ));
        }
        // .xlsx 与 .xls 源均支持（Calamine 直读）；目标格式另行限制。
        if task.source_ws.trim().is_empty() {
            errors.push("source worksheet is empty".to_owned());
        }
        if !errors.is_empty() {
            result.fail += 1;
            result.issues.extend(
                errors
                    .into_iter()
                    .map(|e| format!("row {}: {e}", task.row_no)),
            );
            continue;
        }
        let sheet_names = source_sheets_by_path
            .entry(input.clone())
            .or_insert_with(|| {
                read_workbook(input)
                    .with_context(|| format!("read {}", input.display()))
                    .map(|workbook| {
                        workbook
                            .sheets
                            .into_iter()
                            .map(|sheet| sheet.name)
                            .collect::<BTreeSet<_>>()
                    })
                    .map_err(|error| format!("{error:#}"))
            });
        match sheet_names {
            Ok(sheets) if sheets.contains(&task.source_ws) => {
                result.ok += 1;
                if task.key_cols.is_empty() {
                    result.warn += 1;
                    result.issues.push(format!("row {}: key columns are empty; the complete used row will form the duplicate key",task.row_no));
                }
            }
            Ok(_) => {
                result.fail += 1;
                result.issues.push(format!(
                    "row {}: worksheet {:?} not found",
                    task.row_no, task.source_ws
                ));
            }
            Err(error) => {
                result.fail += 1;
                result.issues.push(format!("row {}: {error}", task.row_no));
            }
        }
    }
    result
}

/// Prepare menu 2-5 as one candidate per target workbook. Config duplicates
/// are merged in source order. Existing targets become evidence-gated edit
/// plans; absent targets become new-workbook payloads for rust_xlsxwriter.
pub fn build_append_by_config_plans(
    tasks: &[DedupTask],
    output_dir: &Path,
) -> Result<Vec<AppendTargetPlan>> {
    let mut seen = HashMap::new();
    let mut merged = 0usize;
    let mut grouped = BTreeMap::<PathBuf, Vec<(&DedupTask, Option<usize>)>>::new();
    for task in tasks.iter().filter(|task| task.enabled) {
        let (Some(source), Some(target)) = (&task.source_wb, &task.target_wb) else {
            continue;
        };
        if !target.exists() {
            ensure_new_append_target_format(target)
                .with_context(|| format!("配置第 {} 行：新建追加目标格式无效", task.row_no))?;
        }
        let signature = (
            source.clone(),
            task.source_ws.clone(),
            target.clone(),
            task.target_ws.clone(),
            task.key_cols.clone(),
        );
        let duplicate_of = match seen.entry(signature) {
            std::collections::hash_map::Entry::Occupied(entry) => Some(*entry.get()),
            std::collections::hash_map::Entry::Vacant(entry) => {
                entry.insert(task.row_no);
                None
            }
        };
        merged += usize::from(duplicate_of.is_some());
        grouped
            .entry(target.clone())
            .or_default()
            .push((task, duplicate_of));
    }

    // A configured target must not also be a source for any enabled task:
    // committing it would otherwise modify an input workbook.
    for target in grouped.keys().filter(|target| target.is_file()) {
        let target_identity = fs::canonicalize(target)
            .with_context(|| format!("resolve append target {}", target.display()))?;
        for task in tasks.iter().filter(|task| task.enabled) {
            let Some(source) = task.source_wb.as_ref().filter(|source| source.is_file()) else {
                continue;
            };
            if fs::canonicalize(source).ok().as_ref() == Some(&target_identity) {
                bail!(
                    "配置第 {} 行的源工作簿同时是目标工作簿；为保护源文件，未执行追加：{}",
                    task.row_no,
                    source.display()
                );
            }
        }
    }

    let mut reports = Vec::new();
    for (target, target_tasks) in grouped {
        let target_ext = target
            .extension()
            .and_then(|ext| ext.to_str())
            .map(str::to_ascii_lowercase)
            .unwrap_or_default();
        anyhow::ensure!(
            matches!(target_ext.as_str(), "xlsx" | "xlsm" | "xls"),
            "2-5 Rust append targets accept .xlsx, .xlsm or .xls: {}",
            target.display()
        );
        let target_existed = target.is_file();
        if target.exists() && !target_existed {
            anyhow::bail!(
                "target path exists but is not a regular file: {}",
                target.display()
            );
        }
        let target_sha256 = if target_existed {
            Some(crate::file_commit::sha256_file(&target)?)
        } else {
            None
        };
        let target_cells = if target_existed {
            let selected = target_tasks
                .iter()
                .filter(|(_, duplicate_of)| duplicate_of.is_none())
                .map(|(task, _)| task.target_ws.as_str())
                .collect();
            Some(
                read_selected_workbook_cells(&target, &selected)
                    .with_context(|| format!("read append target {}", target.display()))?,
            )
        } else {
            None
        };
        let is_xls_target = target_ext == "xls";
        let empty_dates = DateIsoMap::default();
        let target_date_values = target_cells
            .as_ref()
            .map_or(&empty_dates, |cells| &cells.iso_dates);
        let target_1904 = target_cells.as_ref().is_some_and(|cells| cells.date_1904);
        let candidate = append_candidate_path(&target, output_dir);
        let mut state = BTreeMap::<String, AppendSheetState>::new();
        let mut operations = Vec::new();
        let mut new_sheets = Vec::<NewAppendSheet>::new();
        let mut report = AppendTargetPlan {
            target: target.clone(),
            candidate: candidate.clone(),
            target_existed,
            target_sha256: target_sha256.clone(),
            task_ok: 0,
            task_skipped: 0,
            appended_rows: 0,
            duplicate_rows_filtered: 0,
            merged_tasks: merged,
            issues: Vec::new(),
            config_results: Vec::new(),
            edit_plan: None,
            new_workbook: None,
            replacement_workbook: None,
            xls_operations: None,
        };

        let mut source_sheets = BTreeMap::<&Path, (BTreeSet<&str>, usize)>::new();
        for (index, &(task, duplicate_of)) in target_tasks.iter().enumerate() {
            if duplicate_of.is_some() || task.target_ws.trim().is_empty() {
                continue;
            }
            if let Some(path) = task.source_wb.as_deref() {
                let (sheets, last_use) = source_sheets.entry(path).or_default();
                sheets.insert(&task.source_ws);
                *last_use = index;
            }
        }
        let mut loaded_sources = BTreeMap::new();
        // Keep the original task order: the first accepted version of a key
        // wins. Release each loaded workbook after its last task for this target.
        for (index, (task, duplicate_of)) in target_tasks.into_iter().enumerate() {
            let task_started = Instant::now();
            if let Some(original_row) = duplicate_of {
                report.record_config(
                    task,
                    task_started,
                    AppendConfigOutcome::Merged { original_row },
                );
                continue;
            }
            let Some(source_path) = task.source_wb.as_ref() else {
                continue;
            };
            let target_sheet_name = &task.target_ws;
            if target_sheet_name.trim().is_empty() {
                report.skip_config(
                    task,
                    task_started,
                    "未配置目标工作表",
                    "target worksheet is empty".into(),
                );
                continue;
            }
            if !source_path.is_file() || !is_append_source(source_path) {
                report.skip_config(
                    task,
                    task_started,
                    "源工作簿不存在或格式不支持",
                    format!(
                        "source workbook is missing or unsupported: {}",
                        source_path.display()
                    ),
                );
                continue;
            }
            let source_name = task.source_ws.as_str();
            let (names, last_use) = &source_sheets[source_path.as_path()];
            let owned;
            let batch = if index == *last_use {
                owned = loaded_sources
                    .remove(source_path.as_path())
                    .unwrap_or_else(|| read_selected_workbook_cells(source_path, names));
                &owned
            } else {
                loaded_sources
                    .entry(source_path.as_path())
                    .or_insert_with(|| read_selected_workbook_cells(source_path, names))
            };
            // A bad worksheet must not cause other tasks from the same book to skip.
            let retry;
            let result = if names.len() > 1 && batch.is_err() {
                retry = read_selected_workbook_cells(source_path, &BTreeSet::from([source_name]));
                retry.as_ref()
            } else {
                batch.as_ref()
            };
            let source = match result {
                Ok(source) => source,
                Err(error) => {
                    report.skip_config(
                        task,
                        task_started,
                        "源工作簿无法读取",
                        format!("source read failed: {error:#}"),
                    );
                    continue;
                }
            };
            let Some(source_sheet) = source
                .sheets
                .iter()
                .find(|sheet| sheet.name == task.source_ws)
            else {
                report.skip_config(
                    task,
                    task_started,
                    "找不到源工作表",
                    format!("source worksheet {:?} not found", task.source_ws),
                );
                continue;
            };
            let source_date_values = &source.iso_dates;
            let source_1904 = source.date_1904;
            let source_cols = used_column_count(source_sheet);
            let key_cols = if task.key_cols.is_empty() {
                (1..=source_cols).collect::<Vec<_>>()
            } else {
                task.key_cols.clone()
            };
            if key_cols.contains(&0) {
                report.skip_config(
                    task,
                    task_started,
                    "标识列必须从 1 开始",
                    "key column numbers must be positive and one-based".into(),
                );
                continue;
            }

            if !state.contains_key(target_sheet_name) {
                let target_sheet = target_cells.as_ref().and_then(|dump| {
                    dump.sheets
                        .iter()
                        .find(|sheet| sheet.name == *target_sheet_name)
                });
                state.insert(
                    target_sheet_name.clone(),
                    AppendSheetState::new(target_sheet, target_date_values),
                );
            }
            let sheet_state = state
                .get_mut(target_sheet_name)
                .expect("append target state was inserted");
            // PyTools 2-5 compares the source columns by position and ignores
            // trailing target columns. Keep the existing target headers intact.
            let source_headers = (1..=source_cols)
                .map(|column| cell_text(source_sheet, 1, column, source_date_values))
                .collect::<Vec<_>>();
            if !sheet_state.is_new_sheet
                && !sheet_state.is_empty_sheet
                && !source_headers
                    .iter()
                    .map(|header| normalize(header))
                    .eq(sheet_state
                        .headers
                        .iter()
                        .take(source_cols)
                        .map(|header| normalize(header)))
            {
                report.skip_config(
                    task,
                    task_started,
                    "源与目标表头不一致",
                    format!("header_mismatch on target worksheet {target_sheet_name:?}"),
                );
                continue;
            }

            if sheet_state.is_empty_sheet && !sheet_state.header_written {
                let header_row = (1..=source_cols)
                    .map(|column| append_cell(source_sheet, 1, column, source_1904, target_1904))
                    .collect::<Result<Vec<_>>>()?;
                if target_existed {
                    if sheet_state.is_new_sheet {
                        operations.push(EditOperation::CreateSheet {
                            name: target_sheet_name.clone(),
                        });
                    }
                    for (column, value) in header_row.iter().enumerate() {
                        push_append_operation(
                            &mut operations,
                            target_sheet_name,
                            1,
                            column + 1,
                            value.clone(),
                        );
                    }
                } else {
                    let target_sheet = get_or_add_new_sheet(&mut new_sheets, target_sheet_name);
                    target_sheet.rows.push(header_row);
                }
                sheet_state.header_written = true;
                sheet_state.headers = source_headers.clone();
                sheet_state.is_new_sheet = false;
                sheet_state.is_empty_sheet = false;
                sheet_state.next_row = 2;
            }

            let existing_sheet = target_cells.as_ref().and_then(|dump| {
                dump.sheets
                    .iter()
                    .find(|sheet| sheet.name == *target_sheet_name)
            });
            let mut seen_keys = sheet_state
                .keys_by_columns
                .remove(&key_cols)
                .unwrap_or_else(|| {
                    let mut keys = HashSet::new();
                    if let Some(existing_sheet) = existing_sheet {
                        for existing_row in 2..=used_row_count(existing_sheet) {
                            let key = key_cols
                                .iter()
                                .map(|column| {
                                    normalize(&cell_text(
                                        existing_sheet,
                                        existing_row,
                                        *column,
                                        target_date_values,
                                    ))
                                })
                                .collect::<Vec<_>>();
                            if key.iter().any(|value| !value.is_empty()) {
                                keys.insert(key);
                            }
                        }
                    }
                    // Python mutates its in-memory target after every append task.
                    // Seed a new selector from rows accepted by earlier tasks too.
                    for row in &sheet_state.appended_rows {
                        let key = key_cols
                            .iter()
                            .map(|column| {
                                row.get(column.saturating_sub(1))
                                    .map(|value| normalize(value))
                                    .unwrap_or_default()
                            })
                            .collect::<Vec<_>>();
                        if key.iter().any(|value| !value.is_empty()) {
                            keys.insert(key);
                        }
                    }
                    keys
                });

            let mut newly_appended_rows = Vec::<Vec<String>>::new();
            let filtered_before = report.duplicate_rows_filtered;
            for row in 2..=used_row_count(source_sheet) {
                let key = key_cols
                    .iter()
                    .map(|column| {
                        normalize(&cell_text(source_sheet, row, *column, source_date_values))
                    })
                    .collect::<Vec<_>>();
                if key.iter().all(String::is_empty) {
                    // Python's append path keeps rows with blank key columns.
                } else if !seen_keys.insert(key) {
                    report.duplicate_rows_filtered += 1;
                    continue;
                }
                let values = (1..=source_cols)
                    .map(|column| append_cell(source_sheet, row, column, source_1904, target_1904))
                    .collect::<Result<Vec<_>>>()?;
                newly_appended_rows.push(
                    (1..=source_cols)
                        .map(|column| {
                            normalize(&cell_text(source_sheet, row, column, source_date_values))
                        })
                        .collect(),
                );
                let destination_row = sheet_state.next_row.max(2);
                if target_existed {
                    for (column, value) in values.into_iter().enumerate() {
                        push_append_operation(
                            &mut operations,
                            target_sheet_name,
                            destination_row,
                            column + 1,
                            value,
                        );
                    }
                } else {
                    get_or_add_new_sheet(&mut new_sheets, target_sheet_name)
                        .rows
                        .push(values);
                }
                sheet_state.next_row = destination_row + 1;
                report.appended_rows += 1;
            }
            sheet_state
                .keys_by_columns
                .insert(key_cols.clone(), seen_keys);
            // Keep every selector cache in sync with rows appended by this task.
            // A later task may use a different key-column combination.
            for (columns, keys) in &mut sheet_state.keys_by_columns {
                for row in &newly_appended_rows {
                    let key = columns
                        .iter()
                        .map(|column| {
                            row.get(column.saturating_sub(1))
                                .map(|value| normalize(value))
                                .unwrap_or_default()
                        })
                        .collect::<Vec<_>>();
                    if key.iter().any(|value| !value.is_empty()) {
                        keys.insert(key);
                    }
                }
            }
            report.record_config(
                task,
                task_started,
                AppendConfigOutcome::Ready {
                    planned_appended_rows: newly_appended_rows.len(),
                    duplicate_rows_filtered: report.duplicate_rows_filtered - filtered_before,
                },
            );
            sheet_state.appended_rows.extend(newly_appended_rows);
            report.task_ok += 1;
        }

        if target_existed && target_ext == "xls" && !operations.is_empty() {
            // .xls 目标：跳过 EditPlan（inspect_xlsx_profile 仅支持 .xlsx），
            // 操作由 Windows 专用 COM 路径执行。
            report.xls_operations = Some(
                operations
                    .iter()
                    .map(serde_json::to_value)
                    .collect::<Result<_, _>>()?,
            );
        } else if target_existed && !operations.is_empty() {
            let profile = excel_editor::inspect_ooxml_workbook_profile(&target)?;
            // Object-model writers may reserialize known OOXML parts. Require
            // semantic preservation of the listed workbook features rather
            // than byte-identical package-part preservation; unknown parts are
            // rejected by the selected backend's preflight.
            let preserve = BTreeSet::from([
                PreservationRequirement::CellValuesAndTypes,
                PreservationRequirement::FormulaText,
                PreservationRequirement::CommentsAndPositions,
                PreservationRequirement::MergedRanges,
                PreservationRequirement::DefinedNames,
                PreservationRequirement::PageSettings,
                PreservationRequirement::HeaderFooterText,
                PreservationRequirement::Relationships,
                PreservationRequirement::SheetIdentityAndOrder,
            ]);
            let plan = ExcelEditPlan {
                request_id: format!(
                    "pytools-dedup-append-{}",
                    target.file_stem().unwrap_or_default().to_string_lossy()
                ),
                input: target.clone(),
                output: candidate.clone(),
                format: profile.format,
                workbook: profile,
                operations,
                preserve,
                drop_allowed: Default::default(),
            };
            plan.validate().context("validate dedup append edit plan")?;
            report.edit_plan = Some(plan);
        } else if !target_existed && !new_sheets.is_empty() {
            report.new_workbook = Some(NewAppendWorkbook { sheets: new_sheets });
        }
        crate::file_commit::verify_planning_snapshot(&target, target_sha256.as_deref())
            .with_context(|| format!("verify append target snapshot {}", target.display()))?;
        reports.push(report);
    }
    Ok(reports)
}

/// Build and verify an existing-target candidate for the explicitly requested
/// direct 2-3 append route. Existing XLSX workbooks are edited by openpyxl;
/// the configured target is never modified until the caller publishes it.
pub fn write_existing_append_candidate(plan: &AppendTargetPlan) -> Result<PathBuf> {
    write_existing_append_candidate_with_engine(plan).map(|(candidate, _)| candidate)
}

pub fn write_existing_append_candidate_with_engine(
    plan: &AppendTargetPlan,
) -> Result<(PathBuf, EngineId)> {
    let execution = write_existing_append_candidate_with_execution(plan)?;
    Ok((execution.output, execution.engine))
}

#[doc(hidden)]
pub fn write_existing_append_candidate_with_execution(
    plan: &AppendTargetPlan,
) -> Result<EditExecutionReport> {
    let (snapshot, edit_plan) = prepare_existing_xlsx_append(plan)?;
    let mut stable_plan = edit_plan.clone();
    stable_plan.input = snapshot.path().to_path_buf();
    let edit_plan = &stable_plan;

    let result = (|| -> Result<EditExecutionReport> {
        let scoped_route = crate::aspose_edit::route_override();
        let routed = scoped_route.is_some()
            || std::env::var_os(crate::excel_edit_router::ROUTE_ENV).is_some();
        let execution = crate::edit_plan::with_append_formula_policy(|| {
            if routed {
                let route_config = scoped_route
                    .map(Ok)
                    .unwrap_or_else(crate::excel_edit_router::RouteConfig::from_environment)?;
                crate::excel_edit_router::execute_candidate_with_route_config(
                    edit_plan,
                    &route_config,
                )
                .context("按 ExcelEditPlan 路由生成目标追加候选文件失败")
            } else {
                let capability =
                    crate::inplace_edit::openpyxl_worker_capability_for_plan(edit_plan);
                crate::edit_plan::apply_plan(
                    edit_plan,
                    &[capability],
                    &crate::inplace_edit::platform_id(),
                )
                .context("openpyxl 修改目标候选文件失败")
            }
        })?;
        if execution.engine == EngineId::OpenpyxlWorker
            || !crate::result_validation::check_content()
        {
            return Ok(execution);
        }
        let before = read_workbook(snapshot.path()).context("读取目标工作簿失败")?;
        if routed {
            let after = read_workbook(&plan.candidate).context("重新读取目标候选文件失败")?;
            let array_results = excel_editor::ArrayFormulaResults::read(snapshot.path())?;
            validate_append_candidate(
                &edit_plan.operations,
                &before,
                &after,
                &array_results,
                edit_plan
                    .preserve
                    .contains(&PreservationRequirement::Styles),
                None,
                None,
            )?;
        }
        validate_append_preservation(edit_plan, snapshot.path(), &plan.candidate, &before, false)?;
        Ok(execution)
    })();
    let execution = match result {
        Ok(execution) => execution,
        Err(error) => {
            let error = crate::review_output::retain_validation_error(
                &plan.target,
                &plan.candidate,
                &edit_plan.request_id,
                error,
            );
            if plan.candidate.exists() {
                if let Err(cleanup_error) = fs::remove_file(&plan.candidate) {
                    return Err(error.context(format!(
                        "清理未通过校验的候选文件失败：{}；{cleanup_error}",
                        plan.candidate.display()
                    )));
                }
            }
            return Err(error);
        }
    };
    Ok(execution)
}

fn prepare_existing_xlsx_append(
    plan: &AppendTargetPlan,
) -> Result<(crate::file_commit::InputWorkbookSnapshot, &ExcelEditPlan)> {
    anyhow::ensure!(
        plan.target_existed,
        "direct append requires an existing target"
    );
    anyhow::ensure!(
        plan.replacement_workbook.is_none(),
        "direct append cannot replace a target worksheet"
    );
    let expected_hash = plan
        .target_sha256
        .as_deref()
        .context("目标快照缺失，请重新读取配置后再追加")?;
    crate::file_commit::verify_planning_snapshot(&plan.target, Some(expected_hash))
        .context("目标工作簿在去重期间发生变化，未执行追加")?;
    let edit_plan = plan.edit_plan.as_ref().context("已有目标缺少追加操作")?;
    anyhow::ensure!(
        edit_plan.input == plan.target && edit_plan.output == plan.candidate,
        "追加计划的目标或候选路径不一致"
    );
    edit_plan.validate().context("校验目标追加操作失败")?;
    anyhow::ensure!(
        matches!(
            edit_plan.format,
            WorkbookFormat::Xlsx | WorkbookFormat::Xlsm
        ),
        "直接追加要求已有 .xlsx 或 .xlsm 目标工作簿"
    );
    // 结构清单必须完整：未知部件无法确认保真，任何引擎都不应改写。
    anyhow::ensure!(
        edit_plan.workbook.inventory_complete,
        "目标工作簿包含无法确认的结构，未执行追加"
    );

    let snapshot = crate::file_commit::snapshot_workbook(&plan.target, expected_hash)?;
    let selected_sheets = edit_plan
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::SetCellValue { sheet, .. }
            | EditOperation::SetFormulaText { sheet, .. } => Some(sheet.as_str()),
            _ => None,
        })
        .collect();
    let selected = read_selected_workbook_cells(snapshot.path(), &selected_sheets)
        .context("读取追加目标工作表失败")?;
    validate_append_scope(&edit_plan.operations, &selected.sheets)?;

    if let Some(parent) = plan
        .candidate
        .parent()
        .filter(|path| !path.as_os_str().is_empty())
    {
        fs::create_dir_all(parent)
            .with_context(|| format!("创建候选目录失败：{}", parent.display()))?;
    }
    anyhow::ensure!(
        !plan.candidate.exists(),
        "拒绝覆盖已有候选文件：{}",
        plan.candidate.display()
    );

    Ok((snapshot, edit_plan))
}

fn validate_append_preservation(
    edit_plan: &ExcelEditPlan,
    snapshot: &Path,
    candidate: &Path,
    before: &WorkbookDump,
    allow_calc_chain_removal: bool,
) -> Result<()> {
    let before_names = read_defined_names(snapshot)?;
    let before_comments = read_ooxml_comments(snapshot)?;
    let actual_names = read_defined_names(candidate)?;
    anyhow::ensure!(
        comparable_defined_names(&before_names)? == comparable_defined_names(&actual_names)?,
        "目标工作簿名称定义发生变化"
    );
    let after_comments = read_ooxml_comments(candidate)?;
    for sheet in &before.sheets {
        anyhow::ensure!(
            before_comments.get(&sheet.name) == after_comments.get(&sheet.name),
            "目标工作表 {:?} 的批注或作者发生变化",
            sheet.name
        );
    }
    let candidate_profile = excel_editor::inspect_ooxml_workbook_profile(candidate)?;
    let missing: Vec<_> = edit_plan
        .workbook
        .features_present
        .difference(&candidate_profile.features_present)
        .filter(|feature| !allow_calc_chain_removal || **feature != WorkbookFeature::CalcChain)
        .collect();
    anyhow::ensure!(
        missing.is_empty(),
        "目标候选文件丢失了原工作簿结构：{missing:?}"
    );
    Ok(())
}

pub const ASPOSE_RUST_APPEND_ENGINE: &str = "aspose_rust";
pub const ASPOSE_RUST_APPEND_WORKER_ENV: &str = "RUSTTOOLS_ASPOSE_RUST_APPEND_WORKER_EXE";

/// One linked backend per menu run, shared by eligible targets.
pub struct AsposeRustAppendPilot {
    run_id: String,
    diagnostics_dir: PathBuf,
    worker: Option<AsposeWorkerBackend>,
}

impl AsposeRustAppendPilot {
    pub fn new(run_id: String, log_dir: &Path) -> Self {
        Self {
            diagnostics_dir: log_dir.join("aspose-rust-append").join(&run_id),
            run_id,
            worker: None,
        }
    }

    pub fn supports(plan: &AppendTargetPlan) -> bool {
        plan.target_existed
            && plan.replacement_workbook.is_none()
            && plan.edit_plan.as_ref().is_some_and(|edit| {
                matches!(edit.format, WorkbookFormat::Xlsx | WorkbookFormat::Xlsm)
                    && edit.workbook.inventory_complete
                    && !edit.operations.is_empty()
                    && edit.operations.iter().all(|op| {
                        matches!(
                            op,
                            EditOperation::SetCellValue { .. }
                                | EditOperation::SetFormulaText { .. }
                        ) || (edit.format == WorkbookFormat::Xlsx
                            && matches!(op, EditOperation::CreateSheet { .. }))
                    })
            })
    }

    pub fn supports_auto(plan: &AppendTargetPlan) -> bool {
        use WorkbookFeature::*;
        Self::supports(plan)
            && plan.edit_plan.as_ref().is_some_and(|edit| {
                edit.workbook.features_present.iter().all(|feature| {
                    matches!(
                        feature,
                        Comments
                            | MergedCells
                            | DefinedNames
                            | Formulas
                            | Relationships
                            | HeadersFooters
                            | FreezePanes
                            | AutoFilter
                            | CellMetadata
                            | CalcChain
                            | ConditionalFormatting
                            | Macros
                    )
                }) && (!edit
                    .workbook
                    .features_present
                    .contains(&ConditionalFormatting)
                    || append_leaves_conditional_formatting_sheets_untouched(edit).unwrap_or(false))
            })
    }

    pub fn preflight(&mut self) -> Result<()> {
        self.worker().map(|_| ())
    }

    fn worker(&mut self) -> Result<&mut AsposeWorkerBackend> {
        if self.worker.is_none() {
            self.worker = Some(crate::rea_workbook::start_linked(&self.diagnostics_dir)?);
        }
        Ok(self.worker.as_mut().expect("verified worker initialized"))
    }

    pub fn append(
        &mut self,
        plan: &AppendTargetPlan,
    ) -> Result<(
        CandidateWorkbook,
        crate::file_commit::TargetCommitReport,
        u128,
        u128,
    )> {
        let started = Instant::now();
        let (outcome, candidate_hash, validation_elapsed_ms) = self
            .write_candidate(plan)
            .context("stage=rea_append_candidate")?;
        let candidate_elapsed_ms = started.elapsed().as_millis();
        let expected_hash = plan.target_sha256.as_deref().context("目标快照缺失")?;
        let commit = crate::file_commit::commit_validated_candidate_with_sha256(
            &outcome.path,
            &plan.target,
            expected_hash,
            &candidate_hash,
        )
        .context("stage=target_commit")?;
        Ok((outcome, commit, candidate_elapsed_ms, validation_elapsed_ms))
    }

    fn write_candidate(&mut self, plan: &AppendTargetPlan) -> Result<(CandidateWorkbook, String, u128)> {
        ensure!(Self::supports(plan), "追加计划超出 ASPOSE RUST 试点范围");
        let (snapshot, edit_plan) = prepare_existing_xlsx_append(plan)?;
        let parent = fs::canonicalize(plan.candidate.parent().context("候选缺少父目录")?)?;
        let stamp = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let scratch = parent.join(format!(".rea-append-{}-{stamp}", std::process::id()));
        fs::create_dir(&scratch).context("创建 ASPOSE RUST 隔离候选目录失败")?;
        let _scratch_guard = crate::conversion_engine::TempDirGuard(scratch.clone());
        let candidate = scratch
            .join("candidate")
            .with_extension(edit_plan.format.extension());
        let operations = edit_plan
            .operations
            .iter()
            .map(|operation| {
                Ok(WorkbookOperation::EditPlanOperation {
                    write_mode: None,
                    operation: serde_json::to_value(operation)?,
                })
            })
            .collect::<Result<Vec<_>>>()?;
        let request = ModifyRequest {
            workbook: WorkbookRequest {
                run_id: self.run_id.clone(),
                input: snapshot.path().to_owned(),
                candidate: candidate.clone(),
            },
            operations,
        };
        let mut outcome = self
            .worker()?
            .modify(&request)
            .context("ASPOSE RUST 追加失败")?;
        let validation_started = Instant::now();
        let candidate_hash = crate::file_commit::sha256_file(&candidate)?;
        let checked = (|| -> Result<()> {
            ensure!(
                !outcome.evaluation_output
                    && outcome.source_active_index == outcome.output_active_index,
                "ASPOSE RUST 候选的评估标记或活动工作表异常"
            );
            let adds_formulas = edit_plan
                .operations
                .iter()
                .any(|op| matches!(op, EditOperation::SetFormulaText { .. }));
            let edited_parts = validate_rea_append_package(
                snapshot.path(),
                &candidate,
                &edit_plan.operations,
                adds_formulas,
                edit_plan
                    .workbook
                    .features_present
                    .contains(&WorkbookFeature::ConditionalFormatting),
            )?;
            let sheets = edit_plan
                .operations
                .iter()
                .map(|op| match op {
                    EditOperation::SetCellValue { sheet, .. } => Some(sheet.as_str()),
                    _ => None,
                })
                .collect::<Option<BTreeSet<_>>>();
            let scope = sheets.as_ref().filter(|_| edited_parts.is_some());
            let roster = scope
                .map(|_| read_sheet_names(snapshot.path()))
                .transpose()?;
            let read = |path: &Path| match scope {
                Some(sheets) => read_workbook_sheets(path, sheets),
                None => read_workbook(path),
            };
            let before = read(snapshot.path()).context("读回追加前快照失败")?;
            let after = read(&candidate).context("读回 ASPOSE RUST 候选失败")?;
            let array_results = match scope {
                Some(sheets) => {
                    excel_editor::ArrayFormulaResults::read_sheets(snapshot.path(), sheets)?
                }
                None => excel_editor::ArrayFormulaResults::read(snapshot.path())?,
            };
            validate_append_candidate(
                &edit_plan.operations,
                &before,
                &after,
                &array_results,
                true,
                None,
                roster.as_deref(),
            )?;
            let scoped_inventory_matches = if let (Some(_), Some(parts)) = (scope, &edited_parts) {
                // The package comparison proves that names, comment parts,
                // relationships and every unedited worksheet are unchanged.
                let inventory = |path| {
                    excel_editor::inspect_ooxml_workbook_profile_for_parts(
                        path,
                        edit_plan.format,
                        parts,
                    )
                };
                let original = inventory(snapshot.path())?;
                let saved = inventory(&candidate)?;
                saved.inventory_complete
                    && original.features_present.is_subset(&saved.features_present)
            } else {
                false
            };
            if !scoped_inventory_matches {
                validate_append_preservation(
                    edit_plan,
                    snapshot.path(),
                    &candidate,
                    &before,
                    adds_formulas,
                )?;
            }
            validate_rea_append_date_formats(&candidate, &edit_plan.operations)?;
            validate_rea_original_formula_caches(&before, &after)?;
            crate::file_commit::verify_planning_snapshot(&candidate, Some(&candidate_hash))
                .context("ASPOSE RUST 候选在校验期间发生变化")?;
            Ok(())
        })();
        if let Err(error) = checked {
            return Err(crate::review_output::retain_validation_error(
                &plan.target,
                &candidate,
                &edit_plan.request_id,
                error,
            ));
        }
        let validation_elapsed_ms = validation_started.elapsed().as_millis();
        fs::hard_link(&candidate, &plan.candidate).context("发布已校验的 ASPOSE RUST 候选失败")?;
        outcome.path = plan.candidate.clone();
        Ok((outcome, candidate_hash, validation_elapsed_ms))
    }
}

fn append_leaves_conditional_formatting_sheets_untouched(edit: &ExcelEditPlan) -> Result<bool> {
    use std::io::Read;

    let edited_sheets: HashSet<_> = edit
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::SetCellValue { sheet, .. }
            | EditOperation::SetFormulaText { sheet, .. } => Some(sheet.as_str()),
            _ => None,
        })
        .collect();
    let parts = ooxml_patch::strict_sheet_parts(&edit.input)?;
    let mut package = zip::ZipArchive::new(fs::File::open(&edit.input)?)?;
    for (_, part) in parts
        .iter()
        .filter(|(sheet, _)| edited_sheets.contains(sheet.as_str()))
    {
        let mut xml = String::new();
        package.by_name(part)?.read_to_string(&mut xml)?;
        let sheet = roxmltree::Document::parse(&xml)?;
        if sheet.descendants().any(|node| {
            node.is_element()
                && matches!(
                    node.tag_name().name(),
                    "conditionalFormatting" | "conditionalFormattings"
                )
        }) {
            return Ok(false);
        }
    }
    Ok(true)
}

fn validate_rea_original_formula_caches(before: &WorkbookDump, after: &WorkbookDump) -> Result<()> {
    // The append validator already established identical order and existing formulas.
    for (original, saved) in before.sheets.iter().zip(&after.sheets) {
        for cell in original.formulas.keys() {
            let left = original.values.get(cell);
            let right = saved.values.get(cell);
            ensure!(
                left == right || left.zip(right).is_some_and(|(a, b)| same_probe_value(a, b)),
                "ASPOSE RUST 候选的原有公式缓存发生变化：{}!{cell}",
                original.name
            );
        }
    }
    Ok(())
}

fn validate_rea_append_package(
    input: &Path,
    output: &Path,
    edits: &[EditOperation],
    adds_formulas: bool,
    has_conditional_formatting: bool,
) -> Result<Option<BTreeSet<String>>> {
    use std::io::Read;

    let edited_sheets: HashSet<_> = edits
        .iter()
        .filter_map(|op| match op {
            EditOperation::SetCellValue { sheet, .. }
            | EditOperation::SetFormulaText { sheet, .. } => Some(sheet.as_str()),
            _ => None,
        })
        .collect();
    let new_sheets: HashSet<_> = edits
        .iter()
        .filter_map(|op| match op {
            EditOperation::CreateSheet { name } => Some(name.as_str()),
            _ => None,
        })
        .collect();
    let before_sheets: BTreeMap<_, _> = ooxml_patch::strict_sheet_parts(input)?
        .into_iter()
        .collect();
    let after_sheets: BTreeMap<_, _> = ooxml_patch::strict_sheet_parts(output)?
        .into_iter()
        .collect();
    ensure!(
        before_sheets
            .iter()
            .all(|(sheet, part)| after_sheets.get(sheet) == Some(part))
            && after_sheets.len() == before_sheets.len() + new_sheets.len()
            && new_sheets
                .iter()
                .all(|name| after_sheets.contains_key(*name)),
        "ASPOSE RUST 候选的工作表部件映射超出追加范围"
    );
    let editable_parts: HashSet<_> = before_sheets
        .iter()
        .filter_map(|(sheet, part)| {
            edited_sheets
                .contains(sheet.as_str())
                .then_some(part.as_str())
        })
        .collect();
    let expected_additions: BTreeSet<_> = new_sheets
        .iter()
        .filter_map(|name| after_sheets.get(*name))
        .cloned()
        .collect();
    let has_dates = edits.iter().any(|op| {
        matches!(
            op,
            EditOperation::SetCellValue {
                value: CellValue::DateTime { .. },
                ..
            }
        )
    });
    let mut before = zip::ZipArchive::new(fs::File::open(input)?)?;
    let mut after = zip::ZipArchive::new(fs::File::open(output)?)?;
    let before_parts: BTreeSet<_> = before.file_names().map(str::to_owned).collect();
    let after_parts: BTreeSet<_> = after.file_names().map(str::to_owned).collect();
    let removed_chain = adds_formulas && before_parts.contains("xl/calcChain.xml");
    ensure!(
        before_parts.len() == before.len()
            && after_parts.len() == after.len()
            && after_parts
                .difference(&before_parts)
                .eq(expected_additions.iter())
            && before_parts
                .difference(&after_parts)
                .all(|part| removed_chain && part == "xl/calcChain.xml")
            && (!removed_chain || !after_parts.contains("xl/calcChain.xml")),
        "ASPOSE RUST 候选的包部件清单超出追加范围"
    );

    let mut left_bytes = vec![0; 64 * 1024];
    let mut right_bytes = vec![0; 64 * 1024];
    let mut preserves_existing_styles = true;
    for part in after_parts {
        if has_dates && part == "xl/styles.xml" {
            let mut source = String::new();
            let mut candidate = String::new();
            before.by_name(&part)?.read_to_string(&mut source)?;
            after.by_name(&part)?.read_to_string(&mut candidate)?;
            preserves_existing_styles = excel_editor::style_tables_have_original_prefix(
                &source, &candidate, &["numFmts", "cellXfs"],
            ).unwrap_or(false);
            if has_conditional_formatting {
                validate_append_date_style_tables(&source, &candidate)?;
            }
            continue;
        }
        if expected_additions.contains(&part)
            || editable_parts.contains(part.as_str())
            || (!new_sheets.is_empty()
                && matches!(
                    part.as_str(),
                    "xl/workbook.xml"
                        | "docProps/app.xml"
                        | "[Content_Types].xml"
                        | "xl/_rels/workbook.xml.rels"
                ))
            || (removed_chain
                && matches!(
                    part.as_str(),
                    "[Content_Types].xml" | "xl/_rels/workbook.xml.rels"
                ))
        {
            continue;
        }
        let mut left = before.by_name(&part)?;
        let mut right = after.by_name(&part)?;
        let mut remaining = left.size();
        ensure!(
            remaining == right.size(),
            "ASPOSE RUST 候选改动了未编辑部件：{part}"
        );
        while remaining != 0 {
            let bytes = remaining.min(left_bytes.len() as u64) as usize;
            left.read_exact(&mut left_bytes[..bytes])?;
            right.read_exact(&mut right_bytes[..bytes])?;
            ensure!(
                left_bytes[..bytes] == right_bytes[..bytes],
                "ASPOSE RUST 候选改动了未编辑部件：{part}"
            );
            remaining -= bytes as u64;
        }
    }
    Ok(preserves_existing_styles.then(|| editable_parts.into_iter().map(str::to_owned).collect()))
}

fn validate_append_date_style_tables(source: &str, candidate: &str) -> Result<()> {
    let source_doc = roxmltree::Document::parse(source)?;
    let candidate_doc = roxmltree::Document::parse(candidate)?;
    let source_root = source_doc.root_element();
    let candidate_root = candidate_doc.root_element();
    let can_extend = |name: &str| matches!(name, "numFmts" | "cellXfs");
    let unchanged =
        |node: &roxmltree::Node<'_, '_>| node.is_element() && !can_extend(node.tag_name().name());
    ensure!(
        source_root
            .children()
            .filter(unchanged)
            .map(|node| &source[node.range()])
            .eq(candidate_root
                .children()
                .filter(unchanged)
                .map(|node| &candidate[node.range()])),
        "ASPOSE RUST 日期追加改动了原有样式部件（含条件格式差异样式）"
    );
    for table in ["numFmts", "cellXfs"] {
        let Some(source_table) = source_root.children().find(|node| node.has_tag_name(table))
        else {
            continue;
        };
        let candidate_table = candidate_root
            .children()
            .find(|node| node.has_tag_name(table))
            .with_context(|| format!("ASPOSE RUST 日期追加候选缺少原样式表 {table}"))?;
        let source_entries = source_table.children().filter(roxmltree::Node::is_element);
        let candidate_entries = candidate_table
            .children()
            .filter(roxmltree::Node::is_element);
        ensure!(
            source_entries
                .clone()
                .map(|node| &source[node.range()])
                .eq(candidate_entries
                    .take(source_entries.count())
                    .map(|node| &candidate[node.range()])),
            "ASPOSE RUST 日期追加改动了原样式表 {table} 的既有条目"
        );
    }
    Ok(())
}

fn validate_rea_append_date_formats(candidate: &Path, operations: &[EditOperation]) -> Result<()> {
    let mut expected = BTreeMap::new();
    let mut requests = Vec::new();
    for op in operations {
        if let EditOperation::SetCellValue {
            sheet,
            cell,
            value: CellValue::DateTime { number_format, .. },
        } = op
        {
            expected.insert((sheet.as_str(), cell.as_str()), number_format.as_str());
            requests.push(CellNumberFormatRequest {
                sheet_name: sheet.clone(),
                cell_reference: cell.clone(),
            });
        }
    }
    if requests.is_empty() {
        return Ok(());
    }
    let actual = read_xlsx_effective_cell_number_formats(candidate, &requests)?;
    ensure!(
        actual.len() == expected.len(),
        "ASPOSE RUST 候选的日期格式校验不完整"
    );
    for info in actual {
        ensure!(
            expected
                .get(&(info.sheet_name.as_str(), info.cell_reference.as_str()))
                .copied()
                == info.format_code.as_deref()
                && info.format_code.is_some(),
            "追加日期的数字格式回读不一致：{}!{}",
            info.sheet_name,
            info.cell_reference
        );
    }
    Ok(())
}

pub fn write_existing_xls_append_candidate(
    plan: &AppendTargetPlan,
) -> Result<(PathBuf, serde_json::Value)> {
    ensure!(
        cfg!(windows),
        "2-3 追加到既有 XLS 需要 Windows Excel/WPS COM，原目标未修改"
    );
    ensure!(
        plan.target_existed
            && plan
                .target
                .extension()
                .is_some_and(|ext| ext.eq_ignore_ascii_case("xls"))
            && plan.edit_plan.is_none()
            && plan.replacement_workbook.is_none()
            && plan.new_workbook.is_none(),
        "既有 XLS 追加计划不一致，请重新生成"
    );
    let candidate = plan.candidate.with_extension("xls");
    ensure!(
        fs::symlink_metadata(&candidate)
            .is_err_and(|error| error.kind() == std::io::ErrorKind::NotFound),
        "拒绝覆盖已有候选文件：{}",
        candidate.display()
    );
    let expected_hash = plan
        .target_sha256
        .as_deref()
        .context("目标快照缺失，请重新生成追加计划")?;
    crate::file_commit::verify_planning_snapshot(&plan.target, Some(expected_hash))
        .context("目标工作簿在去重期间发生变化，未执行追加")?;
    let operations = plan
        .xls_operations
        .as_ref()
        .context("已有 XLS 目标缺少追加操作")?
        .iter()
        .cloned()
        .map(serde_json::from_value)
        .collect::<Result<Vec<EditOperation>, _>>()?;
    ensure!(!operations.is_empty(), "已有 XLS 目标缺少追加操作");
    let original = crate::file_commit::snapshot_workbook(&plan.target, expected_hash)?;
    let before = read_workbook(original.path()).context("读取既有 XLS 目标快照失败")?;
    validate_append_scope(&operations, &before.sheets)?;
    validate_xls_append_scope(&operations, &before)?;

    let staging = crate::file_commit::snapshot_workbook(&plan.target, expected_hash)?;
    let mut runtime = crate::conversion_engine::ConversionRuntime::default();
    let mut response = runtime.append_xls_operations(staging.path(), &operations)?;
    let validate = || -> Result<()> {
        ensure!(
            response["verified"] == true,
            "XLS 保存后工作簿校验未通过：{}",
            response["validation_issue"]
                .as_str()
                .map(str::to_owned)
                .unwrap_or_else(|| response["structure_differences"].to_string())
        );
        let planned_cells = operations
            .iter()
            .filter(|operation| !matches!(operation, EditOperation::CreateSheet { .. }))
            .count();
        ensure!(
            response["cells"].as_u64() == Some(planned_cells as u64),
            "追加操作回读不一致：COM 未报告完整的单元格写入回执"
        );
        if !crate::result_validation::check_content() {
            return Ok(());
        }
        let after = read_workbook(staging.path()).context("重新读取 XLS 候选失败")?;
        let original_formula_sites: BTreeMap<String, HashSet<String>> =
            serde_json::from_value(response["original_formula_sites"].clone())
                .context("追加公式位置回读不一致：COM 未返回原有公式位置")?;
        validate_append_candidate(
            &operations,
            &before,
            &after,
            &Default::default(),
            false,
            Some(&original_formula_sites),
            None,
        )?;
        for operation in &operations {
            if let EditOperation::SetCellValue {
                sheet,
                cell,
                value: CellValue::DateTime { .. },
            } = operation
            {
                let saved = after
                    .sheets
                    .iter()
                    .find(|item| item.name == *sheet)
                    .and_then(|item| item.values.get(cell));
                ensure!(
                    saved.is_some_and(|value| value["type"] == "datetime_serial"),
                    "追加日期 {sheet:?}!{cell} 回读时失去日期格式"
                );
            }
        }
        let cells = operations
            .iter()
            .filter_map(|operation| match operation {
                EditOperation::SetCellValue { sheet, cell, .. }
                | EditOperation::SetFormulaText { sheet, cell, .. } => {
                    Some((sheet.as_str(), cell.as_str()))
                }
                _ => None,
            })
            .collect::<HashSet<_>>();
        for sheet in &after.sheets {
            let original_sheet = before.sheets.iter().find(|old| old.name == sheet.name);
            for cell in sheet.values.keys() {
                ensure!(
                    cells.contains(&(sheet.name.as_str(), cell.as_str()))
                        || original_formula_sites
                            .get(&sheet.name)
                            .is_some_and(|old| old.contains(cell))
                        || original_sheet
                            .is_some_and(|old| old.values.contains_key(cell)
                                || old.formulas.contains_key(cell)),
                    "XLS 候选出现计划外的单元格 {:?}!{cell}",
                    sheet.name
                );
            }
        }
        Ok(())
    };
    validate().map_err(|error| {
        crate::review_output::retain_validation_error(
            &plan.target,
            staging.path(),
            "dedup-append-xls",
            error,
        )
    })?;
    crate::file_commit::create_target_from_candidate(staging.path(), &candidate)
        .context("发布已校验的 XLS 追加候选失败")?;
    if let Some(receipt) = response.as_object_mut() {
        receipt.remove("original_formula_sites");
    }
    Ok((candidate, response))
}

fn validate_xls_append_scope(operations: &[EditOperation], before: &WorkbookDump) -> Result<()> {
    let mut boundaries = BTreeMap::new();
    for sheet in &before.sheets {
        boundaries.insert(sheet.name.as_str(), used_row_count(sheet));
    }
    for operation in operations {
        let (sheet, cell) = match operation {
            EditOperation::CreateSheet { name } => {
                ensure!(
                    !boundaries
                        .keys()
                        .any(|other| other.to_lowercase() == name.to_lowercase()),
                    "XLS 计划新增的工作表 {name:?} 与已有工作表重名"
                );
                boundaries.insert(name.as_str(), 0);
                continue;
            }
            EditOperation::SetCellValue { sheet, cell, value } => {
                match value {
                    CellValue::Text(text) => ensure!(
                        !text.is_empty(),
                        "XLS 追加不支持将空字符串与空白区分：{sheet:?}!{cell}"
                    ),
                    CellValue::Error(_) => {
                        bail!("XLS 追加不支持直接写入 Excel 错误值：{sheet:?}!{cell}")
                    }
                    CellValue::Decimal(number) | CellValue::DateTime { serial: number, .. } => {
                        ensure!(
                            number.parse::<f64>().is_ok_and(f64::is_finite),
                            "XLS 追加数值无效：{sheet:?}!{cell}"
                        );
                    }
                    CellValue::Blank | CellValue::Boolean(_) => {}
                }
                (sheet, cell)
            }
            EditOperation::SetFormulaText {
                sheet,
                cell,
                formula,
            } => {
                ensure!(
                    !formula.trim().trim_start_matches('=').trim().is_empty(),
                    "XLS 追加公式为空：{sheet:?}!{cell}"
                );
                (sheet, cell)
            }
            _ => bail!("XLS 追加不支持操作 {:?}", operation.kind()),
        };
        let (row, _) = parse_a1(cell)
            .filter(|&(row, col)| {
                (1..=65_536).contains(&row)
                    && (1..=256).contains(&col)
                    && cell_address(row, col) == *cell
            })
            .with_context(|| format!("无效的 BIFF8 单元格地址：{sheet:?}!{cell}"))?;
        let last_row = boundaries
            .get(sheet.as_str())
            .with_context(|| format!("XLS 计划引用未知工作表 {sheet:?}"))?;
        ensure!(
            row > *last_row,
            "追加位置 {sheet:?}!{cell} 位于原有数据区域（第 {last_row} 行内）"
        );
    }
    Ok(())
}

fn validate_append_scope(operations: &[EditOperation], sheets: &[SheetDump]) -> Result<()> {
    let mut target_sheets = HashMap::new();
    for sheet in sheets {
        let mut merges = Vec::with_capacity(sheet.merges.len());
        for range in &sheet.merges {
            let (start, end) = range.split_once(':').unwrap_or((range, range));
            let first = parse_a1(start).context("解析合并区域起点失败")?;
            let last = parse_a1(end).context("解析合并区域终点失败")?;
            merges.push((last, first, range));
        }
        // Appends usually start below every merged cell. Skip those ranges
        // without parsing and comparing them for each cell in the source rows.
        merges.sort_unstable_by_key(|(last, _, _)| *last);
        target_sheets.insert(sheet.name.as_str(), (sheet, merges));
    }
    let mut touched = HashSet::new();
    for operation in operations {
        let (sheet_name, cell) = match operation {
            EditOperation::CreateSheet { .. } => continue,
            EditOperation::SetCellValue { sheet, cell, .. }
            | EditOperation::SetFormulaText { sheet, cell, .. } => (sheet, cell),
            _ => bail!("直接追加不支持操作 {:?}", operation.kind()),
        };
        anyhow::ensure!(
            touched.insert((sheet_name.clone(), cell.to_ascii_uppercase())),
            "目标工作表 {sheet_name:?} 的单元格 {cell} 被重复写入"
        );
        let Some((sheet, merges)) = target_sheets.get(sheet_name.as_str()) else {
            continue;
        };
        anyhow::ensure!(
            !sheet.formulas.contains_key(cell)
                && sheet.values.get(cell).is_none_or(probe_value_is_blank),
            "追加位置 {sheet_name:?}!{cell} 已有数据或公式，未覆盖"
        );
        if merges.is_empty() {
            continue;
        }
        let (row, column) = parse_a1(cell).context("解析追加单元格地址失败")?;
        let first = merges.partition_point(|((last_row, _), _, _)| *last_row < row);
        for &((_, last_column), (first_row, first_column), merged) in &merges[first..] {
            anyhow::ensure!(
                row < first_row || column < first_column || column > last_column,
                "追加位置 {sheet_name:?}!{cell} 位于既有合并区域 {merged} 内"
            );
        }
    }
    Ok(())
}

fn probe_value_is_blank(value: &serde_json::Value) -> bool {
    value
        .get("value")
        .is_none_or(|value| value.is_null() || value.as_str().is_some_and(str::is_empty))
}

fn same_probe_value(expected: &serde_json::Value, actual: &serde_json::Value) -> bool {
    if expected == actual {
        return true;
    }
    let numeric = |value: &serde_json::Value| {
        matches!(value["type"].as_str(), Some("number" | "integer"))
            .then(|| value["value"].as_f64())
            .flatten()
    };
    numeric(expected)
        .zip(numeric(actual))
        .is_some_and(|(left, right)| left == right)
}

fn sorted_json_values(values: &[serde_json::Value]) -> Result<Vec<String>> {
    let mut result = values
        .iter()
        .map(serde_json::to_string)
        .collect::<std::result::Result<Vec<_>, _>>()?;
    result.sort();
    Ok(result)
}

fn comparable_defined_names(names: &[DefinedNameRecord]) -> Result<Vec<String>> {
    let mut result = Vec::with_capacity(names.len());
    for name in names {
        let mut name = name.clone();
        // For fully parsed areas, scope and resolved references carry the meaning;
        // ignore harmless quoting differences in the raw sheet reference.
        if name.parse_status == DefinedNameParseStatus::Areas {
            name.raw_reference.clear();
        }
        result.push(serde_json::to_string(&name)?);
    }
    result.sort();
    Ok(result)
}

fn validate_append_candidate(
    operations: &[EditOperation],
    before: &WorkbookDump,
    after: &WorkbookDump,
    array_results: &excel_editor::ArrayFormulaResults,
    preserve_styles: bool,
    com_formula_sites: Option<&BTreeMap<String, HashSet<String>>>,
    formula_sheet_names: Option<&[String]>,
) -> Result<()> {
    let mut expected_sheets = before
        .sheets
        .iter()
        .map(|sheet| sheet.name.clone())
        .collect::<Vec<_>>();
    for operation in operations {
        if let EditOperation::CreateSheet { name } = operation {
            expected_sheets.push(name.clone());
        }
    }
    let actual_sheets = after
        .sheets
        .iter()
        .map(|sheet| sheet.name.clone())
        .collect::<Vec<_>>();
    anyhow::ensure!(
        expected_sheets == actual_sheets,
        "目标工作表名称或顺序发生变化"
    );
    let names: Vec<_> = formula_sheet_names.unwrap_or(&actual_sheets).iter().map(String::as_str).collect();
    let saved_sheets: HashMap<_, _> = after
        .sheets
        .iter()
        .map(|sheet| (sheet.name.as_str(), sheet))
        .collect();

    let touched = operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::SetCellValue { sheet, cell, .. }
            | EditOperation::SetFormulaText { sheet, cell, .. } => {
                Some((sheet.as_str(), cell.as_str()))
            }
            _ => None,
        })
        .collect::<HashSet<_>>();
    for (original, saved) in before.sheets.iter().zip(&after.sheets) {
        if com_formula_sites.is_none() {
            anyhow::ensure!(
                original.formula_status == "read_by_calamine"
                    && saved.formula_status == "read_by_calamine",
                "无法校验工作表 {:?} 的公式",
                original.name
            );
        }
        for (cell, expected) in &original.values {
            let is_formula = match com_formula_sites {
                Some(sites) => sites
                    .get(&original.name)
                    .is_some_and(|cells| cells.contains(cell)),
                None => original.formulas.contains_key(cell),
            };
            if is_formula || array_results.contains(&original.name, cell)? {
                continue;
            }
            if touched.contains(&(original.name.as_str(), cell.as_str()))
                && probe_value_is_blank(expected)
            {
                continue;
            }
            let actual = saved
                .values
                .get(cell)
                .with_context(|| format!("原有单元格 {:?}!{cell} 未保留", original.name))?;
            anyhow::ensure!(
                (com_formula_sites.is_some() || !saved.formulas.contains_key(cell))
                    && (same_probe_value(expected, actual)
                        || (!preserve_styles
                            && matches!(
                                expected["type"].as_str(),
                                Some("number" | "integer" | "datetime_serial")
                            )
                            && matches!(
                                actual["type"].as_str(),
                                Some("number" | "integer" | "datetime_serial")
                            )
                            && expected["value"]
                                .as_f64()
                                .zip(actual["value"].as_f64())
                                .is_some_and(|(a, b)| a == b))),
                "原有单元格 {:?}!{cell} 的值或类型发生变化",
                original.name
            );
        }
        if com_formula_sites.is_none() {
            for (cell, formula) in &original.formulas {
                anyhow::ensure!(
                    saved.formulas.get(cell).is_some_and(|actual| {
                        actual == formula
                            || excel_reader::canonicalize_formula_for_same_format(actual, &names)
                                == excel_reader::canonicalize_formula_for_same_format(
                                    formula, &names,
                                )
                    }),
                    "原有公式 {:?}!{cell} 发生变化",
                    original.name
                );
            }
        }
        let mut original_merges = original.merges.clone();
        let mut saved_merges = saved.merges.clone();
        original_merges.sort();
        saved_merges.sort();
        anyhow::ensure!(
            original_merges == saved_merges && original.comments == saved.comments,
            "工作表 {:?} 的合并区域或批注发生变化",
            original.name
        );
        anyhow::ensure!(
            sorted_json_values(&original.conditional_formatting)?
                == sorted_json_values(&saved.conditional_formatting)?
                && sorted_json_values(&original.data_validations)?
                    == sorted_json_values(&saved.data_validations)?,
            "工作表 {:?} 的条件格式或数据验证发生变化",
            original.name
        );
    }
    for operation in operations {
        match operation {
            EditOperation::SetCellValue { sheet, cell, value } => {
                let saved = saved_sheets
                    .get(sheet.as_str())
                    .with_context(|| format!("目标工作表 {sheet:?} 不存在"))?;
                anyhow::ensure!(
                    (com_formula_sites.is_some() || !saved.formulas.contains_key(cell))
                        && appended_value_matches(value, saved.values.get(cell)),
                    "追加单元格 {sheet:?}!{cell} 回读不一致"
                );
            }
            EditOperation::SetFormulaText {
                sheet,
                cell,
                formula,
            } => {
                if com_formula_sites.is_some() {
                    continue; // The same COM host verified the saved R1C1 formula.
                }
                let saved = saved_sheets
                    .get(sheet.as_str())
                    .with_context(|| format!("目标工作表 {sheet:?} 不存在"))?;
                anyhow::ensure!(
                    saved.formulas.get(cell).is_some_and(|actual| {
                        excel_reader::canonicalize_formula_for_same_format(actual, &names)
                            == excel_reader::canonicalize_formula_for_same_format(formula, &names)
                    }),
                    "追加公式 {sheet:?}!{cell} 回读不一致"
                );
            }
            EditOperation::CreateSheet { .. } => {}
            _ => bail!("直接追加不支持操作 {:?}", operation.kind()),
        }
    }
    Ok(())
}

pub(crate) fn appended_value_matches(
    expected: &CellValue,
    actual: Option<&serde_json::Value>,
) -> bool {
    match expected {
        CellValue::Blank => actual.is_none_or(probe_value_is_blank),
        CellValue::Text(text) if text.is_empty() => actual.is_none_or(probe_value_is_blank),
        CellValue::Text(text) => actual.is_some_and(|value| {
            value["type"] == "string" && value["value"].as_str() == Some(text.as_str())
        }),
        CellValue::Decimal(number) | CellValue::DateTime { serial: number, .. } => {
            number.parse::<f64>().ok().is_some_and(|expected| {
                actual.is_some_and(|value| {
                    matches!(
                        value["type"].as_str(),
                        Some("number" | "integer" | "datetime_serial")
                    ) && value["value"].as_f64() == Some(expected)
                })
            })
        }
        CellValue::Boolean(expected) => actual.is_some_and(|value| {
            value["type"] == "boolean" && value["value"].as_bool() == Some(*expected)
        }),
        CellValue::Error(expected) => actual.is_some_and(|value| {
            value["type"] == "error" && value["value"].as_str() == Some(expected.as_str())
        }),
    }
}

fn ensure_new_append_target_format(target: &Path) -> Result<()> {
    anyhow::ensure!(
        target
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case("xlsx")),
        "新建追加目标只支持 XLSX，请将目标扩展名改为 .xlsx：{}",
        target.display()
    );
    Ok(())
}

/// Execute a serialized append payload only when it describes a new workbook.
/// Existing workbooks use a separate candidate-editing route.
pub fn write_new_append_candidate(plan: &AppendTargetPlan) -> Result<PathBuf> {
    anyhow::ensure!(
        !plan.target_existed,
        "new-workbook candidate writer cannot edit an existing target"
    );
    ensure_new_append_target_format(&plan.target)?;
    let workbook_plan = plan
        .new_workbook
        .as_ref()
        .context("append plan has no new workbook payload")?;
    anyhow::ensure!(
        !plan.target.exists(),
        "append target appeared after planning; regenerate the plan: {}",
        plan.target.display()
    );
    anyhow::ensure!(
        !plan.candidate.exists(),
        "refusing to overwrite {}",
        plan.candidate.display()
    );
    write_append_workbook_payload(workbook_plan, &plan.candidate)
}

/// Write a workbook payload to a fresh XLSX path and verify the reopened cell
/// count and sheet order. Used for both new append targets and replacement
/// sources staged for an ExcelEditPlan.
pub fn write_append_workbook_payload(
    workbook_plan: &NewAppendWorkbook,
    output_path: &Path,
) -> Result<PathBuf> {
    anyhow::ensure!(
        !workbook_plan
            .sheets
            .iter()
            .flat_map(|sheet| &sheet.rows)
            .flatten()
            .any(|cell| matches!(cell, AppendCell::Value(CellValue::Error(_)))),
        "rust_xlsxwriter candidate does not expose a typed error-cell writer; refusing to convert error values to text"
    );
    anyhow::ensure!(
        !output_path.exists(),
        "refusing to overwrite {}",
        output_path.display()
    );
    let header_format = excel_writer::Format::new()
        .set_bold()
        .set_border(excel_writer::FormatBorder::Thin)
        .set_align(excel_writer::FormatAlign::Center)
        .set_align(excel_writer::FormatAlign::Top);
    let basic_header_format = excel_writer::Format::new().set_bold();
    let data_date_format = excel_writer::Format::new().set_num_format("yyyy/m/d");
    let mut number_formats = HashMap::new();
    let mut workbook = excel_writer::Workbook::new();
    for planned_sheet in &workbook_plan.sheets {
        if planned_sheet.style_header_row {
            anyhow::ensure!(
                planned_sheet.rows.first().is_some_and(|row| {
                    !row.is_empty()
                        && row
                            .iter()
                            .all(|cell| matches!(cell, AppendCell::Value(CellValue::Text(_))))
                }),
                "styled append header row must contain text cells"
            );
        }
        if let Some(column) = planned_sheet.data_date_column {
            anyhow::ensure!(
                planned_sheet
                    .rows
                    .first()
                    .and_then(|row| row.get(column))
                    .is_some_and(|cell| matches!(cell, AppendCell::Value(CellValue::Text(value)) if value == "数据日期")),
                "data-date format column must refer to the 数据日期 header"
            );
        }
        let worksheet = workbook.add_worksheet();
        worksheet.set_name(&planned_sheet.name)?;
        for (row_index, row) in planned_sheet.rows.iter().enumerate() {
            for (column_index, cell) in row.iter().enumerate() {
                let row_index =
                    u32::try_from(row_index).context("worksheet row exceeds XLSX limit")?;
                let column_index =
                    u16::try_from(column_index).context("worksheet column exceeds XLSX limit")?;
                let is_data_date =
                    row_index > 0 && planned_sheet.data_date_column == Some(column_index as usize);
                match cell {
                    AppendCell::Formula(formula) => {
                        if is_data_date {
                            worksheet.write_formula_with_format(
                                row_index,
                                column_index,
                                formula.as_str(),
                                &data_date_format,
                            )?;
                        } else {
                            worksheet.write_formula(row_index, column_index, formula.as_str())?;
                        }
                    }
                    AppendCell::Value(CellValue::Text(value)) => {
                        if planned_sheet.style_header_row && row_index == 0 {
                            worksheet.write_string_with_format(
                                row_index,
                                column_index,
                                value,
                                &header_format,
                            )?;
                        } else if planned_sheet.header_bold && row_index == 0 {
                            worksheet.write_string_with_format(
                                row_index,
                                column_index,
                                value,
                                &basic_header_format,
                            )?;
                        } else if is_data_date {
                            worksheet.write_string_with_format(
                                row_index,
                                column_index,
                                value,
                                &data_date_format,
                            )?;
                        } else {
                            worksheet.write_string(row_index, column_index, value)?;
                        }
                    }
                    AppendCell::Value(CellValue::Decimal(value)) => {
                        let number = value.parse::<f64>().with_context(|| {
                            format!("numeric cell {value:?} is not representable as XLSX number")
                        })?;
                        anyhow::ensure!(number.is_finite(), "numeric cell must be finite");
                        if is_data_date {
                            worksheet.write_number_with_format(
                                row_index,
                                column_index,
                                number,
                                &data_date_format,
                            )?;
                        } else {
                            worksheet.write_number(row_index, column_index, number)?;
                        }
                    }
                    AppendCell::Value(CellValue::Boolean(value)) => {
                        if is_data_date {
                            worksheet.write_boolean_with_format(
                                row_index,
                                column_index,
                                *value,
                                &data_date_format,
                            )?;
                        } else {
                            worksheet.write_boolean(row_index, column_index, *value)?;
                        }
                    }
                    AppendCell::Number {
                        serial,
                        number_format,
                    } => {
                        let number = serial.parse::<f64>().context("parse numeric serial")?;
                        anyhow::ensure!(number.is_finite(), "numeric serial must be finite");
                        let format = if is_data_date {
                            &data_date_format
                        } else {
                            number_formats
                                .entry(number_format.as_str())
                                .or_insert_with(|| {
                                    excel_writer::Format::new().set_num_format(number_format)
                                })
                        };
                        worksheet.write_number_with_format(
                            row_index,
                            column_index,
                            number,
                            format,
                        )?;
                    }
                    AppendCell::DateTime {
                        serial,
                        number_format,
                    }
                    | AppendCell::Value(CellValue::DateTime {
                        serial,
                        number_format,
                    }) => {
                        let serial = serial.parse::<f64>().context("parse date/time serial")?;
                        anyhow::ensure!(serial.is_finite(), "date/time serial must be finite");
                        let format = if is_data_date {
                            &data_date_format
                        } else {
                            number_formats
                                .entry(number_format.as_str())
                                .or_insert_with(|| {
                                    excel_writer::Format::new().set_num_format(number_format)
                                })
                        };
                        if serial < 0.0 {
                            // Keep pre-1900 values as their stored Excel serial. Python/openpyxl
                            // preserves these numbers with a date number format, while
                            // ExcelDateTime rejects them before rust_xlsxwriter can write them.
                            worksheet.write_number_with_format(
                                row_index,
                                column_index,
                                serial,
                                format,
                            )?;
                        } else {
                            let datetime =
                                excel_writer::ExcelDateTime::from_serial_datetime(serial)?;
                            worksheet.write_datetime_with_format(
                                row_index,
                                column_index,
                                &datetime,
                                format,
                            )?;
                        }
                    }
                    AppendCell::Value(CellValue::Error(_)) => {
                        unreachable!("typed error values were rejected above")
                    }
                    AppendCell::Value(CellValue::Blank) => {
                        if is_data_date {
                            worksheet.write_blank(row_index, column_index, &data_date_format)?;
                        }
                    }
                }
            }
        }
    }
    if let Some(parent) = output_path.parent() {
        fs::create_dir_all(parent)?;
    }
    fs::OpenOptions::new()
        .write(true)
        .create_new(true)
        .open(output_path)
        .with_context(|| format!("reserve append workbook output {}", output_path.display()))?;
    let validation = (|| -> Result<()> {
        workbook
            .save(output_path)
            .with_context(|| format!("write append workbook {}", output_path.display()))?;
        let reopened = read_workbook(output_path)
            .with_context(|| format!("reopen append workbook {}", output_path.display()))?;
        anyhow::ensure!(
            reopened.sheets.len() == workbook_plan.sheets.len(),
            "append workbook worksheet count does not match its plan"
        );
        for (planned, actual) in workbook_plan.sheets.iter().zip(&reopened.sheets) {
            anyhow::ensure!(
                planned.name == actual.name,
                "append workbook worksheet order/name differs: expected {:?}, found {:?}",
                planned.name,
                actual.name
            );
            let expected = planned
                .rows
                .iter()
                .flatten()
                .filter(|cell| match cell {
                    AppendCell::Formula(_) => true,
                    AppendCell::Number { .. } => true,
                    AppendCell::DateTime { .. } => true,
                    AppendCell::Value(CellValue::Blank) => false,
                    AppendCell::Value(_) => true,
                })
                .count();
            let actual_count = actual.values.len()
                + actual
                    .formulas
                    .keys()
                    .filter(|address| !actual.values.contains_key(*address))
                    .count();
            anyhow::ensure!(
                expected == actual_count,
                "append workbook non-empty cell count differs in {:?}: expected {expected}, found {actual_count}",
                planned.name
            );
        }
        Ok(())
    })();
    if let Err(error) = validation {
        let _ = fs::remove_file(output_path);
        return Err(error);
    }
    Ok(output_path.to_path_buf())
}

#[derive(Default)]
struct AppendSheetState {
    is_new_sheet: bool,
    is_empty_sheet: bool,
    header_written: bool,
    headers: Vec<String>,
    next_row: usize,
    keys_by_columns: HashMap<Vec<usize>, HashSet<Vec<String>>>,
    appended_rows: Vec<Vec<String>>,
}

impl AppendSheetState {
    fn new(sheet: Option<&SheetDump>, date_values: &DateIsoMap) -> Self {
        let Some(sheet) = sheet else {
            return Self {
                is_new_sheet: true,
                is_empty_sheet: true,
                next_row: 1,
                ..Self::default()
            };
        };
        let rows = used_row_count(sheet);
        let headers: Vec<String> = (1..=used_column_count(sheet))
            .map(|column| cell_text(sheet, 1, column, date_values))
            .collect();
        let is_empty_sheet = rows <= 1 && headers.iter().all(String::is_empty);
        let next_row = rows.saturating_add(1).max(2);
        Self {
            is_new_sheet: false,
            is_empty_sheet,
            header_written: false,
            headers,
            next_row,
            keys_by_columns: std::collections::HashMap::new(),
            appended_rows: Vec::new(),
        }
    }
}

fn append_candidate_path(target: &Path, output_dir: &Path) -> PathBuf {
    let stamp = chrono::Local::now().format("%Y%m%d_%H%M%S");
    let stem = target.file_stem().unwrap_or_default().to_string_lossy();
    use std::hash::{Hash, Hasher};
    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    target.hash(&mut hasher);
    let path_key = hasher.finish();
    let extension = target
        .extension()
        .and_then(|ext| ext.to_str())
        .filter(|ext| ext.eq_ignore_ascii_case("xls") || ext.eq_ignore_ascii_case("xlsm"))
        .unwrap_or("xlsx");
    let mut candidate = output_dir.join(format!(
        "{stem}_dedup_candidate_{stamp}_{path_key:08x}.{extension}"
    ));
    let mut suffix = 1usize;
    while candidate.exists() {
        candidate = output_dir.join(format!(
            "{stem}_dedup_candidate_{stamp}_{path_key:08x}_{suffix}.{extension}"
        ));
        suffix += 1;
    }
    candidate
}

fn is_append_source(path: &Path) -> bool {
    path.extension()
        .and_then(|ext| ext.to_str())
        .is_some_and(|ext| matches!(ext.to_ascii_lowercase().as_str(), "xlsx" | "xlsm"))
}

fn get_or_add_new_sheet<'a>(
    sheets: &'a mut Vec<NewAppendSheet>,
    name: &str,
) -> &'a mut NewAppendSheet {
    if let Some(index) = sheets.iter().position(|sheet| sheet.name == name) {
        return &mut sheets[index];
    }
    sheets.push(NewAppendSheet {
        name: name.to_owned(),
        rows: Vec::new(),
        style_header_row: false,
        header_bold: false,
        data_date_column: None,
    });
    sheets.last_mut().expect("new sheet was just pushed")
}

fn append_cell(
    sheet: &SheetDump,
    row: usize,
    column: usize,
    source_1904: bool,
    target_1904: bool,
) -> Result<AppendCell> {
    let address = cell_address(row, column);
    if let Some(formula) = sheet.formulas.get(&address) {
        return Ok(AppendCell::Formula(format!(
            "={}",
            formula.trim_start_matches('=')
        )));
    }
    let value = sheet
        .values
        .get(&address)
        .unwrap_or(&serde_json::Value::Null);
    let cell = match value.get("type").and_then(serde_json::Value::as_str) {
        Some("string" | "duration_iso") => CellValue::Text(
            value
                .get("value")
                .and_then(serde_json::Value::as_str)
                .unwrap_or_default()
                .to_owned(),
        ),
        Some("datetime_iso") => {
            let iso = value
                .get("value")
                .and_then(serde_json::Value::as_str)
                .unwrap_or_default();
            let serial = iso_datetime_to_excel_serial(iso, target_1904)
                .with_context(|| format!("unsupported ISO datetime value {iso:?}"))?;
            return Ok(AppendCell::DateTime {
                serial: serial.to_string(),
                number_format: "yyyy-mm-dd h:mm:ss".to_owned(),
            });
        }
        Some("number" | "integer") => CellValue::Decimal(
            value
                .get("value")
                .map(ToString::to_string)
                .unwrap_or_else(|| "0".into()),
        ),
        Some("datetime_serial") => {
            let serial = value
                .get("value")
                .and_then(serde_json::Value::as_f64)
                .unwrap_or(0.0);
            let adjusted = match (source_1904, target_1904) {
                (true, false) => serial + 1462.0,
                (false, true) => serial - 1462.0,
                _ => serial,
            };
            return Ok(AppendCell::DateTime {
                serial: adjusted.to_string(),
                number_format: "yyyy-mm-dd h:mm:ss".to_owned(),
            });
        }
        Some("boolean") => CellValue::Boolean(
            value
                .get("value")
                .and_then(serde_json::Value::as_bool)
                .unwrap_or(false),
        ),
        Some("error") => CellValue::Error(
            value
                .get("value")
                .and_then(serde_json::Value::as_str)
                .unwrap_or_default()
                .to_owned(),
        ),
        _ => CellValue::Blank,
    };
    Ok(AppendCell::Value(cell))
}

fn push_append_operation(
    operations: &mut Vec<EditOperation>,
    sheet: &str,
    row: usize,
    column: usize,
    value: AppendCell,
) {
    let cell = cell_address(row, column);
    match value {
        AppendCell::Formula(formula) => operations.push(EditOperation::SetFormulaText {
            sheet: sheet.to_owned(),
            cell,
            formula,
        }),
        AppendCell::Value(value) => operations.push(EditOperation::SetCellValue {
            sheet: sheet.to_owned(),
            cell,
            value,
        }),
        AppendCell::Number {
            serial,
            number_format,
        }
        | AppendCell::DateTime {
            serial,
            number_format,
        } => operations.push(EditOperation::SetCellValue {
            sheet: sheet.to_owned(),
            cell,
            value: CellValue::DateTime {
                serial,
                number_format,
            },
        }),
    }
}

fn append_duplicate_operations(
    operations: &mut Vec<EditOperation>,
    sheet: &SheetDump,
    rows: Vec<usize>,
    action: DuplicateAction,
) {
    match action {
        // The source menu's "check" action marks duplicate rows red and saves
        // the workbook. Keep that behavior while the CLI exposes the action
        // name used by the product menu.
        DuplicateAction::Check | DuplicateAction::Mark => {
            let last_col = used_column_count(sheet);
            for row in rows {
                for col in 1..=last_col {
                    operations.push(EditOperation::SetCellFillColor {
                        sheet: sheet.name.clone(),
                        cell: cell_address(row, col),
                        argb: "FFFF0000".to_owned(),
                    });
                }
            }
        }
        DuplicateAction::Delete => {
            let mut runs = Vec::new();
            let mut iter = rows.into_iter().rev().peekable();
            while let Some(end) = iter.next() {
                let mut start = end;
                while iter.peek().is_some_and(|next| *next + 1 == start) {
                    start = iter.next().expect("peeked duplicate row");
                }
                runs.push((start, end));
            }
            for (start, end) in runs {
                operations.push(EditOperation::DeleteRows {
                    sheet: sheet.name.clone(),
                    first_row: start as u32,
                    count: (end - start + 1) as u32,
                });
            }
        }
    }
}

fn append_unique_duplicate_marks(
    operations: &mut Vec<EditOperation>,
    marked_rows: &mut BTreeMap<String, BTreeSet<usize>>,
    sheet: &SheetDump,
    mut duplicates: Vec<usize>,
) -> usize {
    let task_rows = duplicates.len();
    let rows = marked_rows.entry(sheet.name.clone()).or_default();
    duplicates.retain(|row| rows.insert(*row));
    append_duplicate_operations(operations, sheet, duplicates, DuplicateAction::Check);
    task_rows
}

fn duplicate_rows_for_surviving_rows(
    sheet: &SheetDump,
    key_cols: &[usize],
    surviving_original_rows: &[usize],
    date_values: &DateIsoMap,
) -> Vec<usize> {
    if key_cols.is_empty() || surviving_original_rows.len() <= 1 {
        return Vec::new();
    }
    let mut seen = BTreeSet::new();
    let mut duplicate_current_rows = Vec::new();
    for (current_index, original_row) in surviving_original_rows.iter().copied().enumerate().skip(1)
    {
        let key = key_cols
            .iter()
            .map(|column| normalize(&cell_text(sheet, original_row, *column, date_values)))
            .collect::<Vec<_>>();
        if key.iter().all(String::is_empty) {
            continue;
        }
        if !seen.insert(key) {
            duplicate_current_rows.push(current_index + 1);
        }
    }
    duplicate_current_rows
}

fn duplicate_rows_for_sheet(
    sheet: &SheetDump,
    key_cols: &[usize],
    date_values: &DateIsoMap,
) -> Vec<usize> {
    if key_cols.is_empty() {
        return Vec::new();
    }
    let last_row = used_row_count(sheet);
    let mut seen = BTreeSet::new();
    let mut duplicate = Vec::new();
    for row in 2..=last_row {
        let key = key_cols
            .iter()
            .map(|col| normalize(&cell_text(sheet, row, *col, date_values)))
            .collect::<Vec<_>>();
        if key.iter().all(String::is_empty) {
            continue;
        }
        if !seen.insert(key) {
            duplicate.push(row);
        }
    }
    duplicate
}

fn comment_key_columns(sheet: &SheetDump) -> Vec<usize> {
    let marked = sheet
        .comments
        .iter()
        .filter_map(|(address, text)| {
            (parse_a1(address).is_some_and(|(row, _)| row == 1)
                && normalize(text).contains("标识列"))
            .then(|| parse_a1(address).map(|(_, col)| col))
            .flatten()
        })
        .collect::<Vec<_>>();
    if marked.is_empty() {
        (1..=used_column_count(sheet)).collect()
    } else {
        marked
    }
}

fn cell_text(sheet: &SheetDump, row: usize, col: usize, date_values: &DateIsoMap) -> String {
    let address = cell_address(row, col);
    if let Some(formula) = sheet.formulas.get(&address) {
        return format!("={formula}");
    }
    if let Some(value) = date_values.get(&(sheet.name.clone(), address.clone())) {
        return value.get(..10).unwrap_or(value).to_owned();
    }
    let Some(value) = sheet.values.get(&address) else {
        return String::new();
    };
    match value.get("type").and_then(serde_json::Value::as_str) {
        Some("string" | "datetime_iso" | "duration_iso" | "error") => value
            .get("value")
            .and_then(serde_json::Value::as_str)
            .unwrap_or_default()
            .to_owned(),
        Some("number" | "integer" | "datetime_serial") => value
            .get("value")
            .map(ToString::to_string)
            .unwrap_or_default(),
        Some("boolean") => value
            .get("value")
            .and_then(serde_json::Value::as_bool)
            .map(|value| if value { "True" } else { "False" }.to_owned())
            .unwrap_or_default(),
        _ => String::new(),
    }
}

fn normalize(value: &str) -> String {
    let text = value.trim();
    normalize_python_date_text(text).unwrap_or_else(|| text.to_owned())
}

fn normalize_python_date_text(text: &str) -> Option<String> {
    let chars = text.chars().collect::<Vec<_>>();
    if chars.len() < 8 || chars[0] != '2' || chars[1] != '0' {
        return None;
    }
    let year = chars
        .get(..4)?
        .iter()
        .collect::<String>()
        .parse::<i32>()
        .ok()?;
    let mut cursor = 4;
    if !matches!(*chars.get(cursor)?, '年' | '-' | '.' | '/') {
        return None;
    }
    cursor += 1;
    let month_start = cursor;
    while chars.get(cursor).is_some_and(|ch| ch.is_ascii_digit()) && cursor - month_start < 2 {
        cursor += 1;
    }
    if cursor == month_start || !matches!(*chars.get(cursor)?, '月' | '-' | '.' | '/') {
        return None;
    }
    let month = chars[month_start..cursor]
        .iter()
        .collect::<String>()
        .parse::<u32>()
        .ok()?;
    cursor += 1;
    let day_start = cursor;
    while chars.get(cursor).is_some_and(|ch| ch.is_ascii_digit()) && cursor - day_start < 2 {
        cursor += 1;
    }
    if cursor == day_start {
        return None;
    }
    let day = chars[day_start..cursor]
        .iter()
        .collect::<String>()
        .parse::<u32>()
        .ok()?;
    if chars.get(cursor) == Some(&'日') {
        cursor += 1;
    }
    if cursor < chars.len() {
        if !matches!(chars[cursor], ' ' | 'T') {
            return None;
        }
        let time = chars[cursor + 1..].iter().collect::<String>();
        if !valid_python_time_suffix(&time) {
            return None;
        }
    }
    let date = chrono::NaiveDate::from_ymd_opt(year, month, day)?;
    Some(date.format("%Y-%m-%d").to_string())
}

fn valid_python_time_suffix(time: &str) -> bool {
    let Some((hour, rest)) = time.split_once(':') else {
        return false;
    };
    if !(1..=2).contains(&hour.len()) || !hour.bytes().all(|byte| byte.is_ascii_digit()) {
        return false;
    }
    let (minute, seconds) = match rest.split_once(':') {
        Some((minute, seconds)) => (minute, Some(seconds)),
        None => (rest, None),
    };
    if minute.len() != 2 || !minute.bytes().all(|byte| byte.is_ascii_digit()) {
        return false;
    }
    let Some(seconds) = seconds else {
        return true;
    };
    let whole_seconds = match seconds.split_once('.') {
        Some((whole, fraction))
            if !fraction.is_empty() && fraction.bytes().all(|byte| byte.is_ascii_digit()) =>
        {
            whole
        }
        Some(_) => return false,
        None => seconds,
    };
    whole_seconds.len() == 2 && whole_seconds.bytes().all(|byte| byte.is_ascii_digit())
}

fn date_iso_map(path: &Path, sheets: &[SheetDump]) -> Result<DateIsoMap> {
    let has_date_serial = sheets.iter().any(|sheet| {
        sheet.values.values().any(|value| {
            value.get("type").and_then(serde_json::Value::as_str) == Some("datetime_serial")
        })
    });
    if !has_date_serial {
        return Ok(DateIsoMap::default());
    }
    let max_columns = sheets
        .iter()
        .map(used_column_count)
        .max()
        .unwrap_or(1)
        .max(1);
    let mut dates = DateIsoMap::default();
    for sheet in read_value_columns_with_iso_dates(path, max_columns)? {
        for (address, value) in sheet.values {
            if let ReaderCellValue::DateTimeIso(value) = value {
                dates.insert((sheet.name.clone(), address), value);
            }
        }
    }
    Ok(dates)
}

fn iso_datetime_to_excel_serial(value: &str, date_1904: bool) -> Option<f64> {
    use chrono::Timelike;
    let datetime = chrono::NaiveDateTime::parse_from_str(value, "%Y-%m-%dT%H:%M:%S%.f")
        .ok()
        .or_else(|| chrono::NaiveDateTime::parse_from_str(value, "%Y-%m-%d %H:%M:%S%.f").ok())
        .or_else(|| {
            chrono::NaiveDate::parse_from_str(value, "%Y-%m-%d")
                .ok()
                .and_then(|date| date.and_hms_opt(0, 0, 0))
        })?;
    let epoch = if date_1904 {
        chrono::NaiveDate::from_ymd_opt(1904, 1, 1)?
    } else {
        chrono::NaiveDate::from_ymd_opt(1899, 12, 30)?
    };
    let days = datetime.date().signed_duration_since(epoch).num_days();
    let seconds = datetime.time().num_seconds_from_midnight() as f64;
    let fraction = datetime.time().nanosecond() as f64 / 86_400_000_000_000.0;
    Some(days as f64 + seconds / 86_400.0 + fraction)
}

fn make_plan(
    input: &Path,
    output: &Path,
    profile: excel_editor::WorkbookProfile,
    operations: Vec<EditOperation>,
    request: &str,
) -> Result<Option<ExcelEditPlan>> {
    if operations.is_empty() {
        return Ok(None);
    }
    let preserve = BTreeSet::from([
        PreservationRequirement::CellValuesAndTypes,
        PreservationRequirement::FormulaText,
        PreservationRequirement::CommentsAndPositions,
        PreservationRequirement::Styles,
        PreservationRequirement::MergedRanges,
        PreservationRequirement::DefinedNames,
        PreservationRequirement::RowAndColumnDimensions,
        PreservationRequirement::PageSettings,
        PreservationRequirement::HeaderFooterText,
        PreservationRequirement::Relationships,
        PreservationRequirement::UnmodifiedPackageParts,
        PreservationRequirement::SheetIdentityAndOrder,
    ]);
    let plan = ExcelEditPlan {
        request_id: format!("pytools-{request}"),
        input: input.to_path_buf(),
        output: output.to_path_buf(),
        format: profile.format,
        workbook: profile,
        operations,
        preserve,
        drop_allowed: Default::default(),
    };
    plan.validate().context("validate duplicate edit plan")?;
    Ok(Some(plan))
}

fn ensure_xlsx(input: &Path, output: &Path) -> Result<()> {
    if !input.is_file() {
        bail!("input workbook does not exist: {}", input.display());
    }
    if !is_xlsx(input) || !is_xlsx(output) {
        bail!("duplicate edit plans currently accept .xlsx only");
    }
    if input.canonicalize().ok() == output.canonicalize().ok() && output.exists() {
        bail!("edit plans cannot overwrite the original workbook");
    }
    Ok(())
}
fn is_xlsx(path: &Path) -> bool {
    path.extension()
        .and_then(|value| value.to_str())
        .is_some_and(|value| value.eq_ignore_ascii_case("xlsx"))
}
fn used_row_count(sheet: &SheetDump) -> usize {
    let cell_rows = sheet
        .values
        .keys()
        .chain(sheet.formulas.keys())
        .filter_map(|address| parse_a1(address).map(|x| x.0))
        .max()
        .unwrap_or(0);
    cell_rows.max(
        sheet
            .merges
            .iter()
            .filter_map(|range| merged_range_extent(range).map(|(_, max_row, _, _)| max_row))
            .max()
            .unwrap_or(0),
    )
}
fn used_column_count(sheet: &SheetDump) -> usize {
    let cell_columns = sheet
        .values
        .keys()
        .chain(sheet.formulas.keys())
        .filter_map(|address| parse_a1(address).map(|x| x.1))
        .max()
        .unwrap_or(1);
    cell_columns.max(
        sheet
            .merges
            .iter()
            .filter_map(|range| merged_range_extent(range).map(|(_, _, _, max_column)| max_column))
            .max()
            .unwrap_or(1),
    )
}
fn merged_range_extent(range: &str) -> Option<(usize, usize, usize, usize)> {
    let (start, end) = range.split_once(':').unwrap_or((range, range));
    let (start_row, start_column) = parse_a1(&start.replace('$', ""))?;
    let (end_row, end_column) = parse_a1(&end.replace('$', ""))?;
    Some((
        start_row.min(end_row),
        start_row.max(end_row),
        start_column.min(end_column),
        start_column.max(end_column),
    ))
}
fn parse_a1(value: &str) -> Option<(usize, usize)> {
    let split = value.find(|c: char| c.is_ascii_digit())?;
    if split == 0
        || !value[..split]
            .bytes()
            .all(|byte| byte.is_ascii_alphabetic())
    {
        return None;
    }
    let col = value[..split].bytes().try_fold(0usize, |acc, byte| {
        acc.checked_mul(26)?
            .checked_add((byte.to_ascii_uppercase() - b'A' + 1) as usize)
    })?;
    Some((value[split..].parse().ok()?, col))
}
fn cell_address(row: usize, mut col: usize) -> String {
    let mut letters = String::new();
    while col > 0 {
        letters.insert(0, (b'A' + ((col - 1) % 26) as u8) as char);
        col = (col - 1) / 26;
    }
    format!("{letters}{row}")
}

#[cfg(test)]
mod tests {
    #[test]
    fn append_scope_checks_merge_boundaries_with_unsorted_ranges() -> anyhow::Result<()> {
        use super::*;
        let sheet = SheetDump {
            name: "Data".into(),
            values: BTreeMap::new(),
            formulas: BTreeMap::new(),
            formula_status: String::new(),
            merges: vec!["B10:D12".into(), "A1:C2".into(), "E5:F18".into()],
            merge_status: String::new(),
            comments: BTreeMap::new(),
            comments_status: String::new(),
            conditional_formatting: Vec::new(),
            conditional_formatting_status: String::new(),
            data_validations: Vec::new(),
            data_validations_status: String::new(),
        };
        let write = |cell: &str| EditOperation::SetCellValue {
            sheet: "Data".into(),
            cell: cell.into(),
            value: CellValue::Decimal("42".into()),
        };
        let sheets = std::slice::from_ref(&sheet);
        validate_append_scope(&[write("B13"), write("G11"), write("E19")], sheets)?;
        for (cell, range) in [("C2", "A1:C2"), ("D12", "B10:D12"), ("F18", "E5:F18")] {
            let failure = validate_append_scope(&[write(cell)], sheets).unwrap_err();
            assert!(failure.to_string().contains(range));
        }
        Ok(())
    }

    #[test]
    fn append_validation_ignores_formula_results_but_keeps_literal_values_and_formulas(
    ) -> anyhow::Result<()> {
        use super::*;
        let nonce = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let root = std::env::temp_dir().join(format!(
            "append-content-contract-{}-{nonce}",
            std::process::id()
        ));
        fs::create_dir_all(&root)?;
        let path = root.join("source.xlsx");
        let mut book = rust_xlsxwriter::Workbook::new();
        let sheet = book.add_worksheet();
        sheet.set_name("Data")?;
        sheet.write_number(0, 0, 7)?;
        sheet.write_formula(8, 3, rust_xlsxwriter::Formula::new("A1+1").set_result("8"))?;
        sheet.write_array_formula(
            8,
            4,
            9,
            4,
            rust_xlsxwriter::Formula::new("A1:A2*2").set_result("14"),
        )?;
        book.save(&path)?;
        let original = fs::read(&path)?;
        let before = read_workbook(&path)?;
        let mut after = read_workbook(&path)?;
        after.sheets[0].values.remove("D9");
        after.sheets[0].values.insert(
            "E9".into(),
            serde_json::json!({"type":"error","value":"#VALUE!"}),
        );
        after.sheets[0].values.insert(
            "E10".into(),
            serde_json::json!({"type":"number","value":123.0}),
        );
        let index = excel_editor::ArrayFormulaResults::read(&path)?;
        let plan = ExcelEditPlan {
            request_id: "append-content-contract".into(),
            input: path.clone(),
            output: root.join("candidate.xlsx"),
            format: WorkbookFormat::Xlsx,
            workbook: inspect_xlsx_profile(&path)?,
            operations: vec![],
            preserve: [
                PreservationRequirement::CellValuesAndTypes,
                PreservationRequirement::FormulaText,
            ]
            .into_iter()
            .collect(),
            drop_allowed: BTreeMap::new(),
        };
        validate_append_candidate(&plan.operations, &before, &after, &index, false, None, None)?;
        after.sheets[0].values.insert(
            "A1".into(),
            serde_json::json!({"type":"string","value":"7"}),
        );
        assert!(
            validate_append_candidate(&plan.operations, &before, &after, &index, false, None, None)
                .is_err()
        );
        after.sheets[0]
            .values
            .insert("A1".into(), before.sheets[0].values["A1"].clone());
        after.sheets[0].formulas.insert("D9".into(), "A1+2".into());
        assert!(
            validate_append_candidate(&plan.operations, &before, &after, &index, false, None, None)
                .is_err()
        );
        assert_eq!(fs::read(&path)?, original);
        assert!(!plan.output.exists());
        Ok(())
    }

    use super::{iso_datetime_to_excel_serial, normalize, precheck_dedup_tasks};
    use crate::config::DedupTask;
    use std::{
        fs,
        path::PathBuf,
        time::{SystemTime, UNIX_EPOCH},
    };

    #[test]
    fn date_keys_match_python_date_and_datetime_normalization() {
        for input in [
            "2026-1-31",
            "2026/01/31",
            "2026年1月31日",
            "2026-01-31 9:02",
            "2026-01-31T12:30:45.25",
        ] {
            assert_eq!(normalize(input), "2026-01-31", "{input}");
        }
        assert_eq!(normalize("2026-02-31"), "2026-02-31");
        assert_eq!(normalize("2026-01-31Tnot-a-time"), "2026-01-31Tnot-a-time");
    }

    #[test]
    fn excel_date_epochs_differ_by_1462_days() {
        let date = "2026-01-31T12:30:45.000";
        let serial_1900 = iso_datetime_to_excel_serial(date, false).unwrap();
        let serial_1904 = iso_datetime_to_excel_serial(date, true).unwrap();
        assert!((serial_1900 - serial_1904 - 1462.0).abs() < 1e-12);
    }

    #[test]
    fn dedup_precheck_validates_enabled_rows_sharing_one_source_workbook() -> anyhow::Result<()> {
        let nonce = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let root = std::env::temp_dir().join(format!(
            "pytools-dedup-precheck-{}-{nonce}",
            std::process::id()
        ));
        fs::create_dir_all(&root)?;
        let _cleanup = TestDirectory(root.clone());
        let source = root.join("source.xlsx");
        let mut workbook = rust_xlsxwriter::Workbook::new();
        workbook.add_worksheet().set_name("Data")?;
        workbook.save(&source)?;

        let task = |row_no, enabled, source_ws: &str, key_cols| DedupTask {
            config_sheet_name: "去重追加数据配置".to_owned(),
            row_no,
            enabled,
            task_name: format!("task-{row_no}"),
            source_wb: Some(source.clone()),
            source_ws: source_ws.to_owned(),
            key_cols,
            target_wb: None,
            target_ws: String::new(),
            write_mode: String::new(),
        };
        let tasks = [
            task(2, true, "Data", vec![1]),
            task(3, true, "Data", Vec::new()),
            task(4, false, "Missing", vec![1]),
        ];

        let report = precheck_dedup_tasks(&tasks);
        assert_eq!(report.ok, 2);
        assert_eq!(report.warn, 1);
        assert_eq!(report.fail, 0);
        assert!(report.issues.iter().any(|issue| issue.contains("row 3")));
        assert!(!report.issues.iter().any(|issue| issue.contains("row 4")));
        Ok(())
    }

    struct TestDirectory(PathBuf);

    impl Drop for TestDirectory {
        fn drop(&mut self) {
            let _ = fs::remove_dir_all(&self.0);
        }
    }
}

/// 2-2 按配置删除重复：在源工作簿上就地删除重复行（保留首次出现）。
/// 语义对齐旧 PyTools `dedup_311.py::_delete_duplicates`：按标识列复合键判断，
/// 标识列全空的行保留；删除后保存回源文件。
#[derive(Debug, Default)]
pub struct DeleteDuplicatesRun {
    pub task_ok: usize,
    pub task_skipped: usize,
    pub task_failed: usize,
    pub deleted_rows: usize,
    pub conflict_copy_rows: usize,
    pub conflict_copy_count: usize,
    pub saved_books: Vec<PathBuf>,
    pub issues: Vec<String>,
    pub events: Vec<crate::engine_diag::DiagEvent>,
}

fn read_duplicate_task_sheets(path: &Path, group: &[&DedupTask]) -> Result<SelectedWorkbookCells> {
    let names = group.iter().map(|task| task.source_ws.as_str()).collect();
    read_selected_workbook_cells(path, &names)
}

fn snapshot_duplicate_edit(
    path: &Path,
    group: &[&DedupTask],
    planned: &SelectedWorkbookCells,
) -> Result<String> {
    // A read-only scan does not need a file snapshot. For an edit, read the
    // same selected sheets again after taking the hash to bind row positions
    // to the exact source version checked by the commit.
    let original_hash = crate::file_commit::sha256_file(path)?;
    let observed = read_duplicate_task_sheets(path, group)?;
    ensure!(
        planned.sheets.len() == observed.sheets.len()
            && planned.iso_dates == observed.iso_dates
            && planned.date_1904 == observed.date_1904
            && planned
                .sheets
                .iter()
                .zip(&observed.sheets)
                .all(|(before, after)| {
                    before.name == after.name
                        && before.values == after.values
                        && before.formulas == after.formulas
                        && before.formula_status == after.formula_status
                        && before.merges == after.merges
                }),
        "本次处理的工作表在去重期间发生变化，请重新运行"
    );
    Ok(original_hash)
}

pub fn delete_duplicates_in_place(tasks: &[DedupTask]) -> Result<DeleteDuplicatesRun> {
    delete_duplicates_in_place_with_progress(tasks, |_| {})
}

pub fn delete_duplicates_in_place_with_progress<F>(
    tasks: &[DedupTask],
    mut on_task_start: F,
) -> Result<DeleteDuplicatesRun>
where
    F: FnMut(&DedupTask),
{
    let mut run = DeleteDuplicatesRun::default();
    let enabled: Vec<&DedupTask> = tasks.iter().filter(|task| task.enabled).collect();
    anyhow::ensure!(
        !enabled.is_empty(),
        "未找到启用的去重任务，请检查“去重追加数据配置”工作表和“是否启用”列"
    );
    let mut grouped = std::collections::BTreeMap::<PathBuf, Vec<&DedupTask>>::new();
    for task in enabled {
        let Some(source) = task.source_wb.as_ref() else {
            on_task_start(task);
            run.task_skipped += 1;
            run.issues
                .push(format!("第 {} 行：源工作簿为空", task.row_no));
            continue;
        };
        grouped.entry(source.clone()).or_default().push(task);
    }
    for (path, group) in grouped {
        for task in &group {
            on_task_start(task);
        }
        let read_started = std::time::Instant::now();
        let extension = path
            .extension()
            .and_then(|ext| ext.to_str())
            .unwrap_or_default()
            .to_ascii_lowercase();
        if extension == "xls" {
            if crate::aspose_edit::xlsx_only_selection() {
                run.task_failed += group.len();
                run.issues.push(format!(
                    "{}：所选修改引擎仅支持 XLSX，未调用 COM",
                    path.display()
                ));
                continue;
            }
            #[cfg(windows)]
            handle_legacy_xls_duplicate_delete(&path, &group, &mut run);
            #[cfg(not(windows))]
            {
                run.task_skipped += group.len();
                run.issues.push(format!(
                    "{}：.xls 的就地删除需要 Windows Excel/WPS COM",
                    path.display()
                ));
            }
            continue;
        }
        if extension != "xlsx" {
            run.task_skipped += group.len();
            let message = if extension == "xlsm" {
                "xlsm 就地删除暂不支持，已跳过".to_owned()
            } else {
                format!("不支持的源扩展名 .{extension}")
            };
            run.events.push(
                crate::engine_diag::DiagEvent::new(
                    "openpyxl",
                    crate::engine_diag::DiagStage::ModifyWorkbook,
                    crate::engine_diag::DiagOutcome::Skipped,
                )
                .with_file(path.to_string_lossy().into_owned())
                .with_message(message.clone()),
            );
            run.issues.push(format!("{}：{message}", path.display()));
            continue;
        }
        let dump = match read_duplicate_task_sheets(&path, &group)
            .with_context(|| format!("calamine 读取 {}", path.display()))
        {
            Ok(dump) => dump,
            Err(error) => {
                run.task_failed += group.len();
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "calamine",
                        crate::engine_diag::DiagStage::ReadSource,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_file(path.to_string_lossy().into_owned())
                    .with_message(format!("{error:#}")),
                );
                run.issues.push(format!(
                    "{}：calamine 读取源工作簿失败：{error:#}",
                    path.display()
                ));
                continue;
            }
        };
        run.events.push(
            crate::engine_diag::DiagEvent::new(
                "calamine",
                crate::engine_diag::DiagStage::ReadSource,
                crate::engine_diag::DiagOutcome::Ok,
            )
            .with_file(path.to_string_lossy().into_owned())
            .with_elapsed_ms(read_started.elapsed().as_millis())
            .with_message("源工作簿读取完成"),
        );

        let date_values = &dump.iso_dates;
        let mut operations = Vec::new();
        let mut task_failures = 0usize;
        let mut task_duplicate_rows = Vec::new();
        let mut surviving_rows_by_sheet = BTreeMap::<String, Vec<usize>>::new();
        for task in &group {
            let task_started = Instant::now();
            let Some(sheet) = dump
                .sheets
                .iter()
                .find(|sheet| sheet.name == task.source_ws)
            else {
                task_failures += 1;
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "calamine",
                        crate::engine_diag::DiagStage::ReadSource,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_row(task.row_no)
                    .with_file(path.to_string_lossy().into_owned())
                    .with_sheet(task.source_ws.clone())
                    .with_message("源工作簿中不存在该工作表"),
                );
                run.issues.push(format!(
                    "第 {} 行：源工作簿 {} 中不存在工作表 {:?}",
                    task.row_no,
                    path.display(),
                    task.source_ws
                ));
                continue;
            };
            let key_cols = if task.key_cols.is_empty() {
                (1..=used_column_count(sheet).max(1)).collect::<Vec<_>>()
            } else {
                task.key_cols.clone()
            };
            let surviving = surviving_rows_by_sheet
                .entry(sheet.name.clone())
                .or_insert_with(|| (1..=used_row_count(sheet)).collect());
            let duplicate =
                duplicate_rows_for_surviving_rows(sheet, &key_cols, surviving, date_values);
            let duplicate_count = duplicate.len();
            append_duplicate_operations(
                &mut operations,
                sheet,
                duplicate.clone(),
                DuplicateAction::Delete,
            );
            if !duplicate.is_empty() {
                let duplicate_positions = duplicate.into_iter().collect::<BTreeSet<_>>();
                let mut current_row = 1usize;
                surviving.retain(|_| {
                    let keep = !duplicate_positions.contains(&current_row);
                    current_row += 1;
                    keep
                });
            }
            task_duplicate_rows.push((
                task.row_no,
                sheet.name.clone(),
                duplicate_count,
                task_started.elapsed(),
            ));
        }

        let deleted_rows = task_duplicate_rows
            .iter()
            .map(|(_, _, count, _)| *count)
            .sum::<usize>();
        let mut edit_engine = None;
        if !operations.is_empty() {
            let preflight = snapshot_duplicate_edit(&path, &group, &dump)
                .and_then(|hash| Ok((hash, inspect_xlsx_profile(&path)?)));
            let (original_hash, profile) = match preflight {
                Ok(snapshot) => snapshot,
                Err(error) => {
                    run.task_failed += group.len().saturating_sub(task_failures);
                    run.events.push(
                        crate::engine_diag::DiagEvent::new(
                            "pytools-core",
                            crate::engine_diag::DiagStage::ModifyWorkbook,
                            crate::engine_diag::DiagOutcome::Failed,
                        )
                        .with_file(path.to_string_lossy().into_owned())
                        .with_message(format!("准备去重写入失败：{error:#}")),
                    );
                    run.issues
                        .push(format!("{}：准备去重写入失败：{error:#}", path.display()));
                    continue;
                }
            };
            let mut plan = match make_plan(
                &path,
                &path,
                profile,
                operations,
                "config-duplicate-in-place",
            ) {
                Ok(Some(plan)) => plan,
                Ok(None) => unreachable!("non-empty duplicate operations returned no plan"),
                Err(error) => {
                    run.task_failed += group.len().saturating_sub(task_failures);
                    run.events.push(
                        crate::engine_diag::DiagEvent::new(
                            "pytools-core",
                            crate::engine_diag::DiagStage::ModifyWorkbook,
                            crate::engine_diag::DiagOutcome::Failed,
                        )
                        .with_file(path.to_string_lossy().into_owned())
                        .with_message(format!("生成删除计划失败：{error:#}")),
                    );
                    run.issues
                        .push(format!("{}：生成删除计划失败：{error:#}", path.display()));
                    continue;
                }
            };
            plan.preserve = duplicate_preservation(DuplicateAction::Delete);
            let candidate =
                append_candidate_path(&path, path.parent().unwrap_or_else(|| Path::new(".")));
            plan.output = candidate.clone();
            if let Err(error) = plan.validate() {
                run.task_failed += group.len().saturating_sub(task_failures);
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "openpyxl",
                        crate::engine_diag::DiagStage::ModifyWorkbook,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_file(path.to_string_lossy().into_owned())
                    .with_message(format!("校验 Openpyxl 删除计划失败：{error:#}")),
                );
                run.issues.push(format!(
                    "{}：校验 Openpyxl 删除计划失败：{error:#}",
                    path.display()
                ));
                continue;
            }
            if let Err(error) =
                crate::file_commit::verify_planning_snapshot(&path, Some(original_hash.as_str()))
            {
                run.task_failed += group.len().saturating_sub(task_failures);
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "sha256",
                        crate::engine_diag::DiagStage::ModifyWorkbook,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_file(path.to_string_lossy().into_owned())
                    .with_message(format!("源工作簿在规划期间发生变化：{error:#}")),
                );
                run.issues.push(format!(
                    "{}：源工作簿在规划期间发生变化，未执行删除：{error:#}",
                    path.display()
                ));
                continue;
            }
            match crate::inplace_edit::execute_candidate(
                &plan,
                crate::inplace_edit::InPlaceEngine::Openpyxl,
            ) {
                Ok(execution) => match crate::file_commit::commit_edit_execution(
                    &execution,
                    &path,
                    &original_hash,
                ) {
                    Ok(commit) => {
                        edit_engine = Some(execution.engine.to_string());
                        run.saved_books.push(commit.target.clone());
                        if let Some(notice) = commit.conflict_notice() {
                            run.issues.push(notice);
                        }
                        run.events.push(
                            crate::engine_diag::DiagEvent::new(
                                edit_engine.as_deref().unwrap_or("openpyxl"),
                                crate::engine_diag::DiagStage::SaveOutput,
                                crate::engine_diag::DiagOutcome::Ok,
                            )
                            .with_file(path.to_string_lossy().into_owned())
                            .with_details(serde_json::to_value(&commit).unwrap_or_default())
                            .with_message(
                                commit.conflict_notice().unwrap_or_else(|| {
                                    format!("已就地删除重复行 {deleted_rows} 行")
                                }),
                            ),
                        );
                        let _ = fs::remove_file(&candidate);
                    }
                    Err(error) => {
                        let _ = fs::remove_file(&candidate);
                        run.task_failed += group.len().saturating_sub(task_failures);
                        run.events.push(
                            crate::engine_diag::DiagEvent::new(
                                "openpyxl",
                                crate::engine_diag::DiagStage::SaveOutput,
                                crate::engine_diag::DiagOutcome::Failed,
                            )
                            .with_file(path.to_string_lossy().into_owned())
                            .with_message(format!("安全替换源工作簿失败：{error:#}")),
                        );
                        run.issues.push(format!(
                            "{}：安全替换源工作簿失败，原文件未提交：{error:#}",
                            path.display()
                        ));
                        continue;
                    }
                },
                Err(error) => {
                    let _ = fs::remove_file(&candidate);
                    run.task_failed += group.len().saturating_sub(task_failures);
                    run.events.push(
                        crate::engine_diag::DiagEvent::new(
                            "openpyxl",
                            crate::engine_diag::DiagStage::ModifyWorkbook,
                            crate::engine_diag::DiagOutcome::Failed,
                        )
                        .with_file(path.to_string_lossy().into_owned())
                        .with_message(format!("openpyxl 就地删除失败：{error:#}")),
                    );
                    run.issues.push(format!(
                        "{}：openpyxl 就地删除失败，源文件未提交：{error:#}",
                        path.display()
                    ));
                    continue;
                }
            }
        }
        run.task_failed += task_failures;
        run.task_ok += task_duplicate_rows.len();
        run.deleted_rows += deleted_rows;
        for (row_no, sheet, duplicate_count, elapsed) in task_duplicate_rows {
            run.events.push(
                crate::engine_diag::DiagEvent::new(
                    edit_engine.as_deref().unwrap_or("calamine"),
                    crate::engine_diag::DiagStage::ModifyWorkbook,
                    crate::engine_diag::DiagOutcome::Ok,
                )
                .with_row(row_no)
                .with_file(path.to_string_lossy().into_owned())
                .with_sheet(sheet)
                .with_elapsed_ms(elapsed.as_millis())
                .with_message(format!(
                    "发现重复行 {duplicate_count} 行{}",
                    if edit_engine.is_some() {
                        "，已就地删除"
                    } else {
                        "，未修改工作簿"
                    }
                )),
            );
        }
    }
    Ok(run)
}

/// 2-2 的 .xls 路由：Calamine 规划删行 → 隔离 .xls 候选 → Excel/WPS COM
/// 删行 → 快照校验后原子替换源文件。多任务沿用 xlsx 路径的顺序语义
/// （后一个任务看到前一个任务删除后的行布局）。
#[cfg(windows)]
fn handle_legacy_xls_duplicate_delete(
    path: &Path,
    group: &[&DedupTask],
    run: &mut DeleteDuplicatesRun,
) {
    if std::env::var_os("PYTOOLS_CONVERT_ENGINES_DISABLED").is_some() {
        run.task_skipped += group.len();
        run.issues.push(format!(
            "{}：已禁用外部引擎（PYTOOLS_CONVERT_ENGINES_DISABLED），.xls 就地删除跳过",
            path.display()
        ));
        return;
    }
    let dump = match read_duplicate_task_sheets(path, group) {
        Ok(dump) => dump,
        Err(error) => {
            run.task_failed += group.len();
            run.issues.push(format!(
                "{}：calamine 读取源工作簿失败：{error:#}",
                path.display()
            ));
            return;
        }
    };
    let mut surviving_by_sheet: std::collections::BTreeMap<String, Vec<usize>> =
        std::collections::BTreeMap::new();
    let mut operations = Vec::new();
    let mut task_duplicate_rows = Vec::new();
    let mut task_failures = 0usize;
    for task in group {
        let task_started = Instant::now();
        let Some(sheet) = dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == task.source_ws)
        else {
            task_failures += 1;
            run.issues.push(format!(
                "第 {} 行：源工作簿 {} 中不存在工作表 {:?}",
                task.row_no,
                path.display(),
                task.source_ws
            ));
            continue;
        };
        let key_cols = if task.key_cols.is_empty() {
            (1..=used_column_count(sheet)).collect::<Vec<_>>()
        } else {
            task.key_cols.clone()
        };
        let last_row = used_row_count(sheet);
        let surviving = surviving_by_sheet
            .entry(sheet.name.clone())
            .or_insert_with(|| (1..=last_row).collect());
        let duplicate =
            duplicate_rows_for_surviving_rows(sheet, &key_cols, surviving, &DateIsoMap::new());
        append_duplicate_operations(
            &mut operations,
            sheet,
            duplicate.clone(),
            DuplicateAction::Delete,
        );
        let duplicate_positions: std::collections::BTreeSet<usize> =
            duplicate.into_iter().collect();
        let mut current_row = 1usize;
        surviving.retain(|_| {
            let keep = !duplicate_positions.contains(&current_row);
            current_row += 1;
            keep
        });
        task_duplicate_rows.push((
            task.row_no,
            sheet.name.clone(),
            duplicate_positions.len(),
            task_started.elapsed(),
        ));
    }
    let deletions: Vec<(String, u32, u32)> = operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::DeleteRows {
                sheet,
                first_row,
                count,
            } => Some((sheet.clone(), *first_row, *count)),
            _ => None,
        })
        .collect();
    let deleted_rows: usize = deletions.iter().map(|(_, _, count)| *count as usize).sum();
    let mut changed = false;
    let mut conflict_copy = false;
    if !deletions.is_empty() {
        let original_hash = match snapshot_duplicate_edit(path, group, &dump) {
            Ok(hash) => hash,
            Err(error) => {
                run.task_failed += task_duplicate_rows.len() + task_failures;
                run.issues.push(format!(
                    "{}：读取源工作簿快照失败：{error:#}",
                    path.display()
                ));
                return;
            }
        };
        let candidate = match legacy_xls_candidate_path(path) {
            Ok(candidate) => candidate,
            Err(error) => {
                run.task_failed += task_duplicate_rows.len() + task_failures;
                run.issues
                    .push(format!("{}：创建 .xls 候选失败：{error:#}", path.display()));
                return;
            }
        };
        let copy_result = (|| -> Result<crate::file_commit::TargetCommitReport> {
            fs::copy(path, &candidate)
                .with_context(|| format!("复制 .xls 候选 {}", candidate.display()))?;
            crate::file_commit::verify_planning_snapshot(&candidate, Some(original_hash.as_str()))?;
            crate::file_commit::verify_planning_snapshot(path, Some(original_hash.as_str()))?;
            let mut runtime = crate::conversion_engine::ConversionRuntime::default();
            let result = runtime.delete_report_rows_com(&candidate, &deletions)?;
            if result["verified"] != true
                || result["deleted_rows"].as_u64() != Some(deleted_rows as u64)
            {
                let error = anyhow::anyhow!(
                    "{}",
                    result["validation_issue"]
                        .as_str()
                        .unwrap_or("Excel/WPS COM 删行结果与计划不符")
                );
                if result["saved"] == true {
                    let _origin =
                        crate::review_output::ReviewOriginScope::enter(path, &original_hash);
                    return Err(crate::review_output::retain_validation_error(
                        path,
                        &candidate,
                        "dedup-delete-xls",
                        error,
                    ));
                }
                return Err(error);
            }
            crate::file_commit::commit_validated_candidate(&candidate, path, &original_hash)
        })();
        let _ = fs::remove_file(&candidate);
        match copy_result {
            Ok(commit) => {
                conflict_copy = commit.is_conflict_copy();
                changed = !conflict_copy;
                if conflict_copy {
                    run.conflict_copy_count += 1;
                    run.conflict_copy_rows += deleted_rows;
                }
                run.saved_books.push(commit.target.clone());
                if let Some(notice) = commit.conflict_notice() {
                    run.issues.push(notice);
                }
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "Excel/WPS COM",
                        crate::engine_diag::DiagStage::SaveOutput,
                        crate::engine_diag::DiagOutcome::Ok,
                    )
                    .with_file(commit.target.to_string_lossy().into_owned())
                    .with_details(serde_json::to_value(&commit).unwrap_or_default())
                    .with_message(
                        commit
                            .conflict_notice()
                            .unwrap_or_else(|| "工作簿修改已提交".to_owned()),
                    ),
                );
            }
            Err(error) => {
                run.task_failed += task_duplicate_rows.len() + task_failures;
                run.issues.push(format!(
                    "{}：.xls COM 就地删除失败：{error:#}",
                    path.display()
                ));
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "Excel/WPS COM",
                        crate::engine_diag::DiagStage::ModifyWorkbook,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_file(path.to_string_lossy().into_owned())
                    .with_message(format!("XLS 删行未写回：{error:#}")),
                );
                return;
            }
        }
    }
    run.task_failed += task_failures;
    run.task_ok += task_duplicate_rows.len();
    if changed {
        run.deleted_rows += deleted_rows;
    }
    for (row_no, sheet, duplicate_count, elapsed) in task_duplicate_rows {
        run.events.push(
            crate::engine_diag::DiagEvent::new(
                if changed || conflict_copy {
                    "excel_com"
                } else {
                    "calamine"
                },
                crate::engine_diag::DiagStage::ModifyWorkbook,
                crate::engine_diag::DiagOutcome::Ok,
            )
            .with_row(row_no)
            .with_file(path.to_string_lossy().into_owned())
            .with_sheet(sheet)
            .with_elapsed_ms(elapsed.as_millis())
            .with_message(format!(
                "发现重复行 {duplicate_count} 行{}",
                if changed {
                    "，已通过 Excel/WPS COM 就地删除"
                } else if conflict_copy {
                    "，处理结果已另存冲突副本"
                } else {
                    "，未修改工作簿"
                }
            )),
        );
    }
}

/// 2-1 的 .xls 路由：Calamine 规划红色标记 → 隔离 .xls 候选 → Excel/WPS COM
/// 填充 → 快照校验后原子替换源文件。
#[cfg(windows)]
fn handle_legacy_xls_duplicate_mark(
    path: &Path,
    group: &[&DedupTask],
    run: &mut MarkDuplicatesRun,
) {
    if std::env::var_os("PYTOOLS_CONVERT_ENGINES_DISABLED").is_some() {
        run.task_skipped += group.len();
        run.issues.push(format!(
            "{}：已禁用外部引擎（PYTOOLS_CONVERT_ENGINES_DISABLED），.xls 就地标记跳过",
            path.display()
        ));
        return;
    }
    let dump = match read_duplicate_task_sheets(path, group) {
        Ok(dump) => dump,
        Err(error) => {
            run.task_failed += group.len();
            run.issues.push(format!(
                "{}：calamine 读取源工作簿失败：{error:#}",
                path.display()
            ));
            return;
        }
    };
    let mut operations = Vec::new();
    let mut marked_rows = BTreeMap::new();
    let mut task_duplicate_rows = Vec::new();
    let mut task_failures = 0usize;
    for task in group {
        let Some(sheet) = dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == task.source_ws)
        else {
            task_failures += 1;
            run.issues.push(format!(
                "第 {} 行：源工作簿 {} 中不存在工作表 {:?}",
                task.row_no,
                path.display(),
                task.source_ws
            ));
            continue;
        };
        let key_cols = if task.key_cols.is_empty() {
            (1..=used_column_count(sheet)).collect::<Vec<_>>()
        } else {
            task.key_cols.clone()
        };
        let duplicate = duplicate_rows_for_sheet(sheet, &key_cols, &DateIsoMap::new());
        let marked =
            append_unique_duplicate_marks(&mut operations, &mut marked_rows, sheet, duplicate);
        task_duplicate_rows.push((task.row_no, sheet.name.clone(), marked));
    }
    let marks: Vec<(String, String)> = operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::SetCellFillColor { sheet, cell, .. } => {
                Some((sheet.clone(), cell.clone()))
            }
            _ => None,
        })
        .collect();
    let mut changed = false;
    if !marks.is_empty() {
        let original_hash = match snapshot_duplicate_edit(path, group, &dump) {
            Ok(hash) => hash,
            Err(error) => {
                run.task_failed += task_duplicate_rows.len() + task_failures;
                run.issues.push(format!(
                    "{}：读取源工作簿快照失败：{error:#}",
                    path.display()
                ));
                return;
            }
        };
        let candidate = match legacy_xls_candidate_path(path) {
            Ok(candidate) => candidate,
            Err(error) => {
                run.task_failed += task_duplicate_rows.len() + task_failures;
                run.issues
                    .push(format!("{}：创建 .xls 候选失败：{error:#}", path.display()));
                return;
            }
        };
        let copy_result = (|| -> Result<crate::file_commit::TargetCommitReport> {
            fs::copy(path, &candidate)
                .with_context(|| format!("复制 .xls 候选 {}", candidate.display()))?;
            crate::file_commit::verify_planning_snapshot(path, Some(original_hash.as_str()))?;
            let mut runtime = crate::conversion_engine::ConversionRuntime::default();
            let result = runtime.duplicate_mark_com(&candidate, &marks)?;
            if let Some(issue) = result["validation_issue"].as_str() {
                let _origin = crate::review_output::ReviewOriginScope::enter(path, &original_hash);
                return Err(crate::review_output::retain_validation_error(
                    path,
                    &candidate,
                    "dedup-mark-xls",
                    anyhow::anyhow!("{issue}"),
                ));
            }
            ensure!(
                result["verified"].as_bool() == Some(true),
                "Excel/WPS COM 标记未通过校验"
            );
            crate::file_commit::commit_validated_candidate(&candidate, path, &original_hash)
        })();
        let _ = fs::remove_file(&candidate);
        match copy_result {
            Ok(commit) => {
                changed = true;
                run.saved_books.push(commit.target.clone());
                if let Some(notice) = commit.conflict_notice() {
                    run.issues.push(notice);
                }
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "Excel/WPS COM",
                        crate::engine_diag::DiagStage::SaveOutput,
                        crate::engine_diag::DiagOutcome::Ok,
                    )
                    .with_file(commit.target.to_string_lossy().into_owned())
                    .with_details(serde_json::to_value(&commit).unwrap_or_default())
                    .with_message(
                        commit
                            .conflict_notice()
                            .unwrap_or_else(|| "工作簿修改已提交".to_owned()),
                    ),
                );
            }
            Err(error) => {
                run.task_failed += task_duplicate_rows.len() + task_failures;
                run.issues.push(format!(
                    "{}：.xls COM 就地标记失败：{error:#}",
                    path.display()
                ));
                return;
            }
        }
    }
    run.task_failed += task_failures;
    run.task_ok += task_duplicate_rows.len();
    if changed {
        run.marked_rows += marked_rows.values().map(BTreeSet::len).sum::<usize>();
    }
    for (row_no, sheet, duplicate_count) in task_duplicate_rows {
        run.events.push(
            crate::engine_diag::DiagEvent::new(
                if changed { "excel_com" } else { "calamine" },
                crate::engine_diag::DiagStage::ModifyWorkbook,
                crate::engine_diag::DiagOutcome::Ok,
            )
            .with_row(row_no)
            .with_file(path.to_string_lossy().into_owned())
            .with_sheet(sheet)
            .with_message(format!(
                "发现重复行 {duplicate_count} 行{}",
                if changed {
                    "，已通过 Excel/WPS COM 就地标记"
                } else {
                    "，未修改工作簿"
                }
            )),
        );
    }
}

fn date_iso_empty() -> std::collections::BTreeMap<String, std::collections::BTreeMap<String, String>>
{
    std::collections::BTreeMap::new()
}

/// 与 xlsx 路径的 append_candidate_path 对应，但保留 .xls 扩展名。
fn legacy_xls_candidate_path(target: &Path) -> Result<PathBuf> {
    let parent = target.parent().context("源工作簿没有父目录")?;
    let stem = target.file_stem().unwrap_or_default().to_string_lossy();
    use std::hash::{Hash, Hasher};
    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    target.hash(&mut hasher);
    let stamp = chrono::Local::now().format("%Y%m%d_%H%M%S");
    let mut candidate = parent.join(format!(
        "{stem}_xls_com_candidate_{stamp}_{:08x}.xls",
        hasher.finish()
    ));
    let mut suffix = 1usize;
    while candidate.exists() {
        candidate = parent.join(format!(
            "{stem}_xls_com_candidate_{stamp}_{:08x}_{suffix}.xls",
            hasher.finish()
        ));
        suffix += 1;
    }
    Ok(candidate)
}

/// 2-1 按配置检查重复：在源工作簿上就地标记重复行（整行红色填充）。
/// 语义对齐旧 PyTools `dedup_311.py::_mark_duplicates`：首次出现不标记，
/// 后续重复行从第 1 列标到已用列；标识列全部为空的行跳过；标记后保存回源文件。
/// 仅支持 .xlsx 源（.xlsm 就地保存涉及宏保留，暂不支持并如实跳过）。
#[derive(Debug, Default)]
pub struct MarkDuplicatesRun {
    pub task_ok: usize,
    pub task_skipped: usize,
    pub task_failed: usize,
    pub marked_rows: usize,
    pub saved_books: Vec<PathBuf>,
    pub issues: Vec<String>,
    pub events: Vec<crate::engine_diag::DiagEvent>,
}

pub fn mark_duplicates_in_place(tasks: &[DedupTask]) -> Result<MarkDuplicatesRun> {
    mark_duplicates_in_place_with_progress(tasks, |_| {})
}

pub fn mark_duplicates_in_place_with_progress<F>(
    tasks: &[DedupTask],
    on_task_start: F,
) -> Result<MarkDuplicatesRun>
where
    F: FnMut(&DedupTask),
{
    mark_duplicates_with_fill_worker(tasks, None, false, on_task_start)
}

pub const ASPOSE_RUST_FILL_WORKER_ENV: &str = "RUSTTOOLS_ASPOSE_RUST_FILL_WORKER_EXE";
// REA report 593, Windows default Release.

pub struct AsposeRustFillPilot {
    run_id: String,
    diagnostics: PathBuf,
    worker: Option<AsposeWorkerBackend>,
    allow_fallback: bool,
}

impl AsposeRustFillPilot {
    pub fn new(run_id: &str, log_dir: &Path, allow_fallback: bool) -> Self {
        Self {
            run_id: run_id.to_owned(),
            diagnostics: log_dir.join("aspose-rust-fill").join(run_id),
            worker: None,
            allow_fallback,
        }
    }

    fn worker(&mut self) -> Result<&mut AsposeWorkerBackend> {
        if self.worker.is_none() {
            self.worker = Some(crate::rea_workbook::start_linked(&self.diagnostics)?);
        }
        Ok(self
            .worker
            .as_mut()
            .expect("verified fill worker initialized"))
    }

    fn execute(
        &mut self,
        plan: &ExcelEditPlan,
        original_hash: &str,
    ) -> Result<(crate::file_commit::TargetCommitReport, serde_json::Value)> {
        ensure!(
            matches!(plan.format, WorkbookFormat::Xlsx | WorkbookFormat::Xlsm)
                && plan.workbook.inventory_complete,
            "ASPOSE RUST 填色要求结构清单完整的 XLSX 或 XLSM"
        );
        let operations = plan
            .operations
            .iter()
            .map(|operation| {
                ensure!(
                    matches!(operation, EditOperation::SetCellFillColor { .. }),
                    "ASPOSE RUST 填色试点仅支持单元格填色"
                );
                Ok(WorkbookOperation::EditPlanOperation {
                    operation: serde_json::to_value(operation)?,
                    write_mode: None,
                })
            })
            .collect::<Result<Vec<_>>>()?;
        let run_id = self.run_id.clone();
        let worker = self
            .worker()
            .context(crate::rea_overwrite::ReaWorkerUnavailable)?;
        let snapshot = crate::file_commit::snapshot_workbook(&plan.input, original_hash)?;
        let parent = plan
            .output
            .parent()
            .filter(|p| !p.as_os_str().is_empty())
            .unwrap_or_else(|| Path::new("."))
            .canonicalize()?;
        let stamp = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let scratch = parent.join(format!(".rea-fill-{}-{stamp}", std::process::id()));
        fs::create_dir(&scratch).context("创建 ASPOSE RUST 填色候选目录失败")?;
        let _scratch = crate::conversion_engine::TempDirGuard(scratch.clone());
        let candidate = scratch
            .join("candidate")
            .with_extension(plan.format.extension());
        let request = ModifyRequest {
            workbook: WorkbookRequest {
                run_id,
                input: snapshot.path().to_owned(),
                candidate: candidate.clone(),
            },
            operations,
        };
        let outcome = worker
            .modify(&request)
            .context("ASPOSE RUST 填色写入失败")?;
        let sheet_count = outcome.output_sheets.len();
        let receipt = outcome.fill.context("ASPOSE RUST 填色回执缺失")?;
        let validated = (|| -> Result<()> {
            ensure!(
                outcome.source_active_index == outcome.output_active_index,
                "填色改变了活动工作表"
            );
            let mut readback_plan = plan.clone();
            readback_plan.input = snapshot.path().to_owned();
            excel_editor::OpenpyxlXlsxValidator.validate_fill_with_cached_values(
                &readback_plan,
                &candidate,
                sheet_count,
            )?;
            crate::file_commit::verify_planning_snapshot(
                &candidate,
                Some(&receipt.candidate_sha256.to_ascii_lowercase()),
            )
        })();
        validated.map_err(|error| {
            crate::review_output::retain_validation_error(
                &plan.input,
                &candidate,
                &plan.request_id,
                error,
            )
            .context("ASPOSE RUST 填色候选校验失败")
        })?;
        let commit = crate::file_commit::commit_validated_candidate_with_sha256(
            &candidate,
            &plan.input,
            original_hash,
            &receipt.candidate_sha256.to_ascii_lowercase(),
        )
        .context("ASPOSE RUST 填色安全提交失败")?;
        Ok((
            commit,
            serde_json::json!({
                "fill_cells": receipt.fill_cells,
                "formula_cache": receipt.formula_cache,
                "worker_pid": outcome.worker_pid,
                "worker_validation_ms": receipt.validation_ms,
            }),
        ))
    }
}

pub fn mark_duplicates_with_fill_worker<F>(
    tasks: &[DedupTask],
    mut fill_worker: Option<&mut AsposeRustFillPilot>,
    openpyxl_only: bool,
    mut on_task_start: F,
) -> Result<MarkDuplicatesRun>
where
    F: FnMut(&DedupTask),
{
    let mark_engine = if fill_worker.is_some() {
        "aspose_rust"
    } else if !openpyxl_only && crate::aspose_edit::aspose_selected() {
        "aspose_worker"
    } else {
        "openpyxl"
    };
    let mut run = MarkDuplicatesRun::default();
    let enabled: Vec<&DedupTask> = tasks.iter().filter(|task| task.enabled).collect();
    anyhow::ensure!(
        !enabled.is_empty(),
        "未找到启用的去重任务，请检查“去重追加数据配置”工作表和“是否启用”列"
    );
    let mut grouped = std::collections::BTreeMap::<PathBuf, Vec<&DedupTask>>::new();
    for task in enabled {
        let Some(source) = task.source_wb.as_ref() else {
            on_task_start(task);
            run.task_skipped += 1;
            run.events.push(
                crate::engine_diag::DiagEvent::new(
                    mark_engine,
                    crate::engine_diag::DiagStage::ReadSource,
                    crate::engine_diag::DiagOutcome::Skipped,
                )
                .with_row(task.row_no)
                .with_message("配置的源工作簿路径为空"),
            );
            run.issues
                .push(format!("第 {} 行：源工作簿为空", task.row_no));
            continue;
        };
        grouped.entry(source.clone()).or_default().push(task);
    }
    for (path, group) in grouped {
        for task in &group {
            on_task_start(task);
        }
        let book_read_started = std::time::Instant::now();
        let extension = path
            .extension()
            .and_then(|ext| ext.to_str())
            .unwrap_or_default()
            .to_ascii_lowercase();
        let explicit_rust = fill_worker
            .as_ref()
            .is_some_and(|worker| !worker.allow_fallback);
        if (explicit_rust
            || openpyxl_only
            || (fill_worker.is_none() && crate::aspose_edit::xlsx_only_selection()))
            && !matches!(extension.as_str(), "xlsx" | "xlsm")
        {
            run.task_skipped += group.len();
            let message = "所选修改模式仅支持 XLSX；未回退 COM，原文件未修改";
            run.issues.push(format!("{}：{message}", path.display()));
            run.events.push(
                crate::engine_diag::DiagEvent::new(
                    mark_engine,
                    crate::engine_diag::DiagStage::ModifyWorkbook,
                    crate::engine_diag::DiagOutcome::Skipped,
                )
                .with_file(path.to_string_lossy().into_owned())
                .with_message(message),
            );
            continue;
        }
        if extension == "xls" {
            #[cfg(windows)]
            handle_legacy_xls_duplicate_mark(&path, &group, &mut run);
            #[cfg(not(windows))]
            {
                run.task_skipped += group.len();
                run.issues.push(format!(
                    "{}：.xls 的就地标记需要 Windows Excel/WPS COM",
                    path.display()
                ));
            }
            continue;
        }
        if !matches!(extension.as_str(), "xlsx" | "xlsm") {
            run.task_skipped += group.len();
            let message = if extension == "xlsm" {
                "xlsm 就地标记暂不支持，已跳过".to_owned()
            } else {
                format!("不支持的源扩展名 .{extension}")
            };
            run.events.push(
                crate::engine_diag::DiagEvent::new(
                    mark_engine,
                    crate::engine_diag::DiagStage::ModifyWorkbook,
                    crate::engine_diag::DiagOutcome::Skipped,
                )
                .with_file(path.to_string_lossy().into_owned())
                .with_message(message.clone()),
            );
            run.issues.push(format!("{}：{message}", path.display()));
            continue;
        }
        let dump = match read_duplicate_task_sheets(&path, &group)
            .with_context(|| format!("calamine 读取 {}", path.display()))
        {
            Ok(dump) => dump,
            Err(error) => {
                run.task_failed += group.len();
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "calamine",
                        crate::engine_diag::DiagStage::ReadSource,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_file(path.to_string_lossy().into_owned())
                    .with_message(format!("{error:#}")),
                );
                run.issues.push(format!(
                    "{}：calamine 读取源工作簿失败：{error:#}",
                    path.display()
                ));
                continue;
            }
        };
        run.events.push(
            crate::engine_diag::DiagEvent::new(
                "calamine",
                crate::engine_diag::DiagStage::ReadSource,
                crate::engine_diag::DiagOutcome::Ok,
            )
            .with_row(group[0].row_no)
            .with_file(path.to_string_lossy().into_owned())
            .with_elapsed_ms(book_read_started.elapsed().as_millis())
            .with_message("源工作簿读取完成"),
        );
        let date_values = &dump.iso_dates;
        let mut operations = Vec::new();
        let mut marked_rows = BTreeMap::new();
        let mut task_failures = 0usize;
        let mut task_duplicate_rows = Vec::new();
        for task in &group {
            let task_started = std::time::Instant::now();
            let Some(sheet) = dump
                .sheets
                .iter()
                .find(|sheet| sheet.name == task.source_ws)
            else {
                task_failures += 1;
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "calamine",
                        crate::engine_diag::DiagStage::ReadSource,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_row(task.row_no)
                    .with_file(path.to_string_lossy().into_owned())
                    .with_sheet(task.source_ws.clone())
                    .with_message("源工作表中不存在该工作表"),
                );
                run.issues.push(format!(
                    "第 {} 行：源工作簿 {} 中不存在工作表 {:?}",
                    task.row_no,
                    path.display(),
                    task.source_ws
                ));
                continue;
            };
            let key_cols = if task.key_cols.is_empty() {
                (1..=used_column_count(sheet).max(1)).collect::<Vec<_>>()
            } else {
                task.key_cols.clone()
            };
            let duplicate = duplicate_rows_for_sheet(sheet, &key_cols, date_values);
            let marked =
                append_unique_duplicate_marks(&mut operations, &mut marked_rows, sheet, duplicate);
            task_duplicate_rows.push((
                task.row_no,
                sheet.name.clone(),
                marked,
                task_started.elapsed(),
            ));
        }

        let marked_rows = marked_rows.values().map(BTreeSet::len).sum::<usize>();
        let mut edit_engine = None;
        if !operations.is_empty() {
            let preflight = snapshot_duplicate_edit(&path, &group, &dump)
                .and_then(|hash| Ok((hash, excel_editor::inspect_ooxml_workbook_profile(&path)?)));
            let (original_hash, profile) = match preflight {
                Ok(snapshot) => snapshot,
                Err(error) => {
                    run.task_failed += task_duplicate_rows.len() + task_failures;
                    run.events.push(
                        crate::engine_diag::DiagEvent::new(
                            "pytools-core",
                            crate::engine_diag::DiagStage::ModifyWorkbook,
                            crate::engine_diag::DiagOutcome::Failed,
                        )
                        .with_file(path.to_string_lossy().into_owned())
                        .with_message(format!("准备去重写入失败：{error:#}")),
                    );
                    run.issues
                        .push(format!("{}：准备去重写入失败：{error:#}", path.display()));
                    continue;
                }
            };
            let mut plan = match make_plan(
                &path,
                &path,
                profile,
                operations,
                "config-duplicate-in-place",
            ) {
                Ok(Some(plan)) => plan,
                Ok(None) => unreachable!("non-empty duplicate operations returned no plan"),
                Err(error) => {
                    run.task_failed += task_duplicate_rows.len() + task_failures;
                    run.events.push(
                        crate::engine_diag::DiagEvent::new(
                            "pytools-core",
                            crate::engine_diag::DiagStage::ModifyWorkbook,
                            crate::engine_diag::DiagOutcome::Failed,
                        )
                        .with_file(path.to_string_lossy().into_owned())
                        .with_message(format!("生成标记计划失败：{error:#}")),
                    );
                    run.issues
                        .push(format!("{}：生成标记计划失败：{error:#}", path.display()));
                    continue;
                }
            };
            plan.preserve = duplicate_preservation(DuplicateAction::Check);
            let candidate =
                append_candidate_path(&path, path.parent().unwrap_or_else(|| Path::new(".")));
            plan.output = candidate.clone();
            if let Err(error) = plan.validate() {
                run.task_failed += task_duplicate_rows.len() + task_failures;
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        mark_engine,
                        crate::engine_diag::DiagStage::ModifyWorkbook,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_file(path.to_string_lossy().into_owned())
                    .with_message(format!("校验标记计划失败：{error:#}")),
                );
                run.issues
                    .push(format!("{}：校验标记计划失败：{error:#}", path.display()));
                continue;
            }
            if let Err(error) =
                crate::file_commit::verify_planning_snapshot(&path, Some(&original_hash))
            {
                run.task_failed += task_duplicate_rows.len() + task_failures;
                run.events.push(
                    crate::engine_diag::DiagEvent::new(
                        "sha256",
                        crate::engine_diag::DiagStage::ModifyWorkbook,
                        crate::engine_diag::DiagOutcome::Failed,
                    )
                    .with_file(path.to_string_lossy().into_owned())
                    .with_message(format!("源工作簿在规划期间发生变化：{error:#}")),
                );
                run.issues.push(format!(
                    "{}：源工作簿在规划期间发生变化，未执行标记：{error:#}",
                    path.display()
                ));
                continue;
            }
            use crate::engine_diag::{DiagEvent, DiagOutcome, DiagStage};
            let rust_result = fill_worker.as_deref_mut().and_then(|worker| {
                match worker.execute(&plan, &original_hash) {
                    Err(error)
                        if worker.allow_fallback
                            && plan.format == WorkbookFormat::Xlsx
                            && crate::rea_overwrite::can_fallback(&error) =>
                    {
                        run.events.push(
                            DiagEvent::new(
                                "aspose_rust",
                                DiagStage::ModifyWorkbook,
                                DiagOutcome::Skipped,
                            )
                            .with_file(path.to_string_lossy().into_owned())
                            .with_details(serde_json::json!({"fallback": "openpyxl"}))
                            .with_message(format!("ASPOSE RUST 未写入，切换 Openpyxl：{error:#}")),
                        );
                        None
                    }
                    result => Some(
                        result
                            .map(|(commit, details)| {
                                (commit, "aspose_rust".to_owned(), Some(details))
                            })
                            .map_err(|error| (DiagStage::ModifyWorkbook, error)),
                    ),
                }
            });
            let attempted_engine =
                if rust_result.is_none() && (fill_worker.is_some() || openpyxl_only) {
                    "openpyxl"
                } else {
                    mark_engine
                };
            let result = if let Some(result) = rust_result {
                result
            } else if fill_worker.is_some() || openpyxl_only {
                crate::inplace_edit::execute_openpyxl_at_snapshot(&plan, &original_hash)
                    .map(|outcome| (outcome.commit, outcome.execution.engine.to_string(), None))
                    .map_err(|error| (DiagStage::ModifyWorkbook, error))
            } else {
                let result = crate::inplace_edit::execute_candidate(
                    &plan,
                    crate::inplace_edit::InPlaceEngine::Openpyxl,
                )
                .map_err(|error| (DiagStage::ModifyWorkbook, error))
                .and_then(|execution| {
                    crate::file_commit::commit_edit_execution(&execution, &path, &original_hash)
                        .map(|commit| (commit, execution.engine.to_string(), None))
                        .map_err(|error| (DiagStage::SaveOutput, error))
                });
                let _ = fs::remove_file(&candidate);
                result
            };
            match result {
                Ok((commit, engine, worker_details)) => {
                    let mut details = serde_json::to_value(&commit).unwrap_or_default();
                    if let Some(worker_details) = worker_details {
                        details["worker"] = worker_details;
                    }
                    run.events.push(
                        DiagEvent::new(&engine, DiagStage::SaveOutput, DiagOutcome::Ok)
                            .with_file(path.to_string_lossy().into_owned())
                            .with_details(details)
                            .with_message(
                                commit.conflict_notice().unwrap_or_else(|| {
                                    format!("已就地标记重复行 {marked_rows} 行")
                                }),
                            ),
                    );
                    if let Some(notice) = commit.conflict_notice() {
                        run.issues.push(notice);
                    }
                    run.saved_books.push(commit.target);
                    edit_engine = Some(engine);
                }
                Err((stage, error)) => {
                    let (code, label) = match stage {
                        DiagStage::SaveOutput => {
                            ("dedup_mark_commit_failed", "安全替换源工作簿失败")
                        }
                        _ => ("dedup_mark_modify_failed", "修改引擎执行标记失败"),
                    };
                    run.task_failed += task_duplicate_rows.len() + task_failures;
                    run.events.push(
                        DiagEvent::new(attempted_engine, stage, DiagOutcome::Failed)
                            .with_file(path.to_string_lossy().into_owned())
                            .with_details(serde_json::json!({ "code": code }))
                            .with_message(format!("{label}：{error:#}")),
                    );
                    run.issues.push(format!(
                        "{}：{label}，源文件未提交：{error:#}",
                        path.display()
                    ));
                    continue;
                }
            }
        }
        let succeeded_tasks = task_duplicate_rows.len();
        run.task_failed += task_failures;
        run.task_ok += succeeded_tasks;
        run.marked_rows += marked_rows;
        for (row_no, sheet, count, elapsed) in task_duplicate_rows {
            run.events.push(
                crate::engine_diag::DiagEvent::new(
                    edit_engine.as_deref().unwrap_or("calamine"),
                    crate::engine_diag::DiagStage::ModifyWorkbook,
                    crate::engine_diag::DiagOutcome::Ok,
                )
                .with_row(row_no)
                .with_file(path.to_string_lossy().into_owned())
                .with_sheet(sheet)
                .with_elapsed_ms(elapsed.as_millis())
                .with_message(format!(
                    "发现重复行 {count} 行{}",
                    if edit_engine.is_some() {
                        "，已就地标记"
                    } else {
                        "，未修改工作簿"
                    }
                )),
            );
        }
    }
    Ok(run)
}
