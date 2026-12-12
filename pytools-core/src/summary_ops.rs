//! Worksheet used-range and comment-template summary workflows.

use crate::conversion_engine::{
    named_validation_calculation_engine, recalculate_named_validation_with_rust,
    AsposeRustRecalcRefusal, ConversionRuntime, NamedValidationRegionRequest,
};
use anyhow::{Context, Result};
use chrono::Local;
use excel_reader::{
    read_defined_names, read_value_columns_with_iso_dates, read_workbook,
    read_workbook_with_unknown_error_tokens_as_text, read_xls_worksheet_extents,
    read_xlsx_effective_cell_number_formats, read_xlsx_worksheet_extents, CellNumberFormatRequest,
    CellNumberFormatSource, CellValue, DefinedNameParseStatus, DefinedNameRecord,
    EffectiveCellNumberFormatInfo, SheetDump, WorkbookDump, WorksheetExtent,
};
use excel_writer::{Format, Workbook, Worksheet};
use serde::Serialize;
use std::{
    collections::{BTreeMap, BTreeSet},
    fs::{self, OpenOptions},
    io::{Read, Write},
    path::{Path, PathBuf},
    time::{Duration, Instant, SystemTime, UNIX_EPOCH},
};
use zip::{write::SimpleFileOptions, ZipArchive, ZipWriter};

const SPREADSHEET_MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const OFFICE_REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const COMMENT_READ_COMPONENTS: &[&str] = &[
    "pytools-core",
    "excel-reader",
    "calamine",
    "namespace-aware OOXML supplement",
];
const COMMENT_TEMPLATE_READ_COMPONENTS: &[&str] = &[
    "pytools-core",
    "excel-reader",
    "calamine",
    "Calamine ISO date projection",
    "namespace-aware OOXML supplement",
    "template elapsed-time format metadata",
];
const USED_RANGE_READ_COMPONENTS: &[&str] = &["pytools-core", "excel-reader", "calamine"];
const USED_RANGE_COMPAT_READ_COMPONENTS: &[&str] = &[
    "pytools-core",
    "excel-reader",
    "calamine",
    "OOXML error-token normalization",
];

#[derive(Clone, Debug, Serialize)]
pub struct SummaryResult {
    pub saved: bool,
    pub rows: usize,
    pub files: usize,
    pub path: Option<PathBuf>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub execution: Option<SummaryExecution>,
}

#[derive(Clone, Debug, Serialize)]
pub struct SummaryExecution {
    pub reader_engine: Option<&'static str>,
    pub writer_engine: Option<&'static str>,
    pub read_elapsed_ms: u128,
    pub write_elapsed_ms: u128,
    pub total_elapsed_ms: u128,
    pub ooxml_error_cells_patched: usize,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub unknown_error_token_cells_normalized: usize,
}

fn is_zero(value: &usize) -> bool {
    *value == 0
}

#[derive(Clone, Debug, Default, Serialize)]
pub struct SummaryProgress {
    pub total_inputs: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub current_input_index: Option<usize>,
    pub total_files: usize,
    pub current_file: Option<usize>,
    pub processed_files: usize,
    pub completed_files: usize,
    pub failed_files: usize,
    pub processed_rows: usize,
    pub total_rows: usize,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub processed_sheets: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub current_sheet: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub current_config_row: Option<usize>,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub sheets_discovered: usize,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub sheets_attempted: usize,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub sheets_succeeded: usize,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub sheets_failed: usize,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub sheets_skipped: usize,
}

#[derive(Clone, Debug, Serialize)]
pub struct SummaryRunEvent {
    pub sequence: usize,
    pub timestamp: String,
    pub phase: String,
    pub status: String,
    pub user_message: String,
    pub progress: SummaryProgress,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub file_name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stage_elapsed_ms: Option<u128>,
    pub total_elapsed_ms: u128,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub components: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub actual_engine: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub error_type: Option<String>,
}

/// 循环内已准备好的待算副本：公式已复制进工作副本，计算尚未执行。
struct PendingValidationCalculation {
    input_index: usize,
    source: PathBuf,
    file_name: String,
    source_copy: PathBuf,
    regions: Vec<NamedValidationRegionRequest>,
    routes: BTreeMap<String, (String, String)>,
    prepared: crate::conversion_engine::PreparedValidationCopy,
    routed_sheets: Vec<String>,
    validation_started: Instant,
}

/// 自动档先尝试 ASPOSE RUST，再把计算能力不适用的副本交给 BetterOffice 批量重算。
/// BetterOffice 的拒绝仍按全局配置决定是否调用平台引擎。
fn run_pending_validation_calculations(
    runtime: &mut ConversionRuntime,
    template_path: &Path,
    pending: &mut Vec<PendingValidationCalculation>,
    emitter: &mut SummaryProgressEmitter<'_>,
    progress: &mut SummaryProgress,
    output_rows: &mut Vec<NamedValidationOutputRow>,
    files_processed: &mut usize,
    platform_default_engine: &str,
) -> Result<()> {
    let bo_config = runtime.validation_bo_config();
    let mut aspose_results = BTreeMap::new();
    if runtime.validation_prefers_aspose_rust(bo_config.enabled) {
        for (index, item) in pending.iter().enumerate() {
            let started = Instant::now();
            match recalculate_named_validation_with_rust(
                &item.source_copy,
                &item.regions,
                &item.prepared,
            ) {
                Err(error) if error.is::<AsposeRustRecalcRefusal>() => {
                    progress.current_input_index = Some(item.input_index + 1);
                    progress.current_sheet = None;
                    emitter.emit(
                        "validation_calculation",
                        "warning",
                        format!("ASPOSE RUST 无法重算该工作簿，转用 BetterOffice：{error:#}"),
                        progress,
                        Some(&item.source),
                        Some(started.elapsed()),
                        &["pytools-core", "ASPOSE RUST"],
                        Some("ASPOSE RUST"),
                        Some("aspose_rust_calculation_refused"),
                    );
                }
                result => {
                    aspose_results.insert(index, result);
                }
            }
        }
    }
    let mut successes: BTreeMap<usize, crate::bo_calc::BoCalcOutcome> = BTreeMap::new();
    let mut refusals: BTreeMap<usize, String> = BTreeMap::new();
    if bo_config.enabled && aspose_results.len() < pending.len() {
        let remaining: Vec<_> = (0..pending.len())
            .filter(|index| !aspose_results.contains_key(index))
            .collect();
        let copies: Vec<_> = remaining
            .iter()
            .map(|&index| {
                (
                    pending[index].source_copy.clone(),
                    pending[index].regions.clone(),
                )
            })
            .collect();
        let started = Instant::now();
        progress.current_input_index = None;
        progress.current_sheet = None;
        let results = crate::bo_calc_batch::recalculate_parallel(&copies, &bo_config);
        let batch_elapsed = started.elapsed();
        for (batch_index, outcome, _elapsed) in results {
            let index = remaining[batch_index];
            match outcome {
                crate::bo_calc_batch::BatchOutcome::Succeeded(outcome) => {
                    successes.insert(index, outcome);
                }
                crate::bo_calc_batch::BatchOutcome::Refused { reason } => {
                    refusals.insert(index, reason);
                }
            }
        }
        emitter.emit(
            "validation_calculation",
            "succeeded",
            format!(
                "组级批量重算完成：betteroffice 成功 {} 本、拒绝 {} 本；耗时 {} ms",
                successes.len(),
                refusals.len(),
                batch_elapsed.as_millis()
            ),
            progress,
            None,
            Some(batch_elapsed),
            &["pytools-core", "betteroffice (pure Rust)"],
            Some("betteroffice (pure Rust)"),
            None,
        );
    }

    for (index, item) in pending.drain(..).enumerate() {
        let file_name = item.file_name.clone();
        let source = item.source.clone();
        progress.current_input_index = Some(item.input_index + 1);
        progress.current_sheet = None;
        emitter.emit(
            "validation_calculation",
            "started",
            format!(
                "正在通过 {platform_default_engine} 路由重算「{file_name}」的校验区域（{} 个区域）；最终引擎见完成事件",
                item.regions.len()
            ),
            progress,
            Some(&source),
            None,
            &["pytools-core"],
            Some(platform_default_engine),
            None,
        );
        let calculation = if let Some(result) = aspose_results.remove(&index) {
            result
        } else if let Some(outcome) = successes.get(&index) {
            match ConversionRuntime::calculation_from_batch_success(
                &item.source_copy,
                &item.regions,
                &item.prepared,
                outcome,
            ) {
                Err(error) if bo_config.fallback_available() => runtime.compute_prepared_copy(
                    &item.source_copy,
                    &item.regions,
                    &item.prepared,
                    Some(format!("betteroffice 回读（{error:#}）")),
                ),
                result => result
                    .with_context(|| format!("读取「{file_name}」的 betteroffice 批量重算结果")),
            }
        } else {
            match refusals.get(&index) {
                Some(reason) if !bo_config.fallback_available() => Err(anyhow::anyhow!(
                    "betteroffice 校验区域重算不可采用且禁止回退：{reason}"
                )),
                refusal => runtime.compute_prepared_copy(
                    &item.source_copy,
                    &item.regions,
                    &item.prepared,
                    refusal.map(|reason| format!("betteroffice 回退（{reason}）")),
                ),
            }
        };
        let calculation = match calculation {
            Ok(calculation) => calculation,
            Err(error) => {
                progress.failed_files += 1;
                let cause = error.root_cause().to_string();
                emitter.emit(
                    "validation_calculation",
                    "failed",
                    format!(
                        "公式重算校验区域失败：「{file_name}」/「{}」；原因：{cause}",
                        item.routed_sheets.join("、")
                    ),
                    progress,
                    Some(&source),
                    Some(item.validation_started.elapsed()),
                    &["pytools-core"],
                    Some(platform_default_engine),
                    Some("named_validation_calculation_error"),
                );
                return Err(error).with_context(|| format!("重算「{file_name}」的命名校验区域"));
            }
        };

        let workbook_name = source
            .file_stem()
            .unwrap_or_default()
            .to_string_lossy()
            .into_owned();
        let matched = calculation
            .cells
            .iter()
            .filter_map(|cell| {
                if let Some(issue) = cell.calculation_issue {
                    return Some((
                        cell,
                        NamedValidationOutputRow {
                            workbook: workbook_name.clone(),
                            worksheet: cell.sheet.clone(),
                            route: String::new(),
                            template: String::new(),
                            address: cell.address.clone(),
                            error_type: issue.to_owned(),
                            texts: [cell.value.clone(), String::new(), String::new()],
                            numbers: Default::default(),
                        },
                    ));
                }
                parse_named_validation_result(
                    &workbook_name,
                    &cell.sheet,
                    &cell.address,
                    &cell.value,
                )
                .map(|row| (cell, row))
            })
            .map(|(cell, mut row)| {
                let (route, template) = item
                    .routes
                    .get(&cell.sheet)
                    .with_context(|| format!("校验结果工作表 {:?} 缺少模板路由记录", cell.sheet))?;
                row.route = route.clone();
                row.template = template.clone();
                Ok(row)
            })
            .collect::<Result<Vec<_>>>()?;
        let hit_count = matched.len();
        output_rows.extend(matched);
        progress.completed_files += 1;
        *files_processed += 1;
        let copied_sheets = if calculation.copied_template_sheets.is_empty() {
            String::new()
        } else {
            format!(
                "；已从模板补装公式引用的工作表：{}（{} 个）",
                calculation.copied_template_sheets.join("、"),
                calculation.copied_template_sheets.len()
            )
        };
        let calculation_application = calculation.application.clone();
        let (calculation_engine, success_components): (&str, &[&str]) =
            if calculation_application.starts_with("betteroffice") {
                (
                    "betteroffice (pure Rust)",
                    &["pytools-core", "betteroffice (pure Rust)"],
                )
            } else if calculation_application == "ASPOSE RUST" {
                ("ASPOSE RUST", &["pytools-core", "ASPOSE RUST"])
            } else if calculation_application.starts_with("Aspose") {
                ("Aspose.Cells .NET", &["pytools-core", "Aspose.Cells .NET"])
            } else if calculation_application.starts_with("LibreOffice") {
                ("LibreOffice Calc", &["pytools-core", "LibreOffice Calc"])
            } else {
                (
                    platform_default_engine,
                    &["pytools-core", "pywin32", "Excel/WPS COM"],
                )
            };
        emitter.emit(
            "validation_calculation",
            "succeeded",
            format!(
                "校验区域重算完成：「{file_name}」/「{}」；计算引擎：{}；校验公式/辅助表复制：{}；提取命中结果 {hit_count} 条{copied_sheets}",
                item.routed_sheets.join("、"),
                calculation_application,
                calculation.dependency_copy_engine
            ),
            progress,
            Some(&source),
            Some(item.validation_started.elapsed()),
            success_components,
            Some(calculation_engine),
            None,
        );
    }
    Ok(())
}

struct SummaryProgressEmitter<'a> {
    started: Instant,
    sequence: usize,
    callback: Option<&'a mut dyn FnMut(SummaryRunEvent)>,
}

impl SummaryProgressEmitter<'_> {
    fn emit(
        &mut self,
        phase: &str,
        status: &str,
        user_message: impl Into<String>,
        progress: &SummaryProgress,
        file: Option<&Path>,
        stage_elapsed: Option<Duration>,
        components: &[&str],
        actual_engine: Option<&str>,
        error_type: Option<&str>,
    ) {
        let Some(callback) = self.callback.as_mut() else {
            return;
        };
        self.sequence += 1;
        let raw_message = user_message.into();
        let user_message = crate::run_logging::workbook_sheet_context_message(
            &raw_message,
            file,
            progress.current_sheet.as_deref(),
        );
        let event = SummaryRunEvent {
            sequence: self.sequence,
            timestamp: Local::now().to_rfc3339(),
            phase: phase.to_owned(),
            status: status.to_owned(),
            user_message,
            progress: progress.clone(),
            file_name: file
                .and_then(Path::file_name)
                .map(|name| name.to_string_lossy().into_owned()),
            stage_elapsed_ms: stage_elapsed.map(|elapsed| elapsed.as_millis()),
            total_elapsed_ms: self.started.elapsed().as_millis(),
            components: components
                .iter()
                .map(|component| (*component).to_owned())
                .collect(),
            actual_engine: actual_engine.map(str::to_owned),
            error_type: error_type.map(str::to_owned),
        };
        (**callback)(event);
    }
}

#[derive(Clone, Debug)]
pub(crate) struct PendingErrorCell {
    pub(crate) sheet_name: String,
    pub(crate) address: String,
    pub(crate) reader_value: String,
    pub(crate) excel_value: &'static str,
}

pub fn summarize_used_ranges(sources: &[PathBuf], output_dir: &Path) -> Result<SummaryResult> {
    summarize_used_ranges_inner(sources, output_dir, None)
}

pub fn summarize_used_ranges_with_progress<F>(
    sources: &[PathBuf],
    output_dir: &Path,
    mut on_event: F,
) -> Result<SummaryResult>
where
    F: FnMut(SummaryRunEvent),
{
    summarize_used_ranges_inner(sources, output_dir, Some(&mut on_event))
}

fn summarize_used_ranges_inner(
    sources: &[PathBuf],
    output_dir: &Path,
    callback: Option<&mut dyn FnMut(SummaryRunEvent)>,
) -> Result<SummaryResult> {
    let started = Instant::now();
    let mut emitter = SummaryProgressEmitter {
        started,
        sequence: 0,
        callback,
    };
    let mut progress = SummaryProgress {
        total_inputs: sources.len(),
        total_files: sources
            .iter()
            .filter(|path| supported(path) && path.is_file())
            .count(),
        ..SummaryProgress::default()
    };
    emitter.emit(
        "run",
        "started",
        format!(
            "开始按使用区域汇总：{} 个输入，{} 个可用工作簿",
            progress.total_inputs, progress.total_files
        ),
        &progress,
        None,
        None,
        &["pytools-core"],
        None,
        None,
    );
    if let Err(error) = fs::create_dir_all(output_dir) {
        emitter.emit(
            "prepare_output",
            "failed",
            format!(
                "无法创建汇总输出目录「{}」：{error}",
                crate::run_logging::portable_file_name(output_dir)
            ),
            &progress,
            None,
            None,
            &["pytools-core"],
            None,
            Some("output_directory_error"),
        );
        return Err(error)
            .with_context(|| format!("create summary output directory {}", output_dir.display()));
    }
    let mut workbooks = Vec::new();
    let mut max_col = 0usize;
    let mut rows_written = 0usize;
    let mut files = 0usize;
    let mut read_elapsed = Duration::ZERO;
    for (input_index, path) in sources.iter().enumerate() {
        progress.current_input_index = Some(input_index + 1);
        if !supported(path) {
            emitter.emit(
                "input_filter",
                "skipped",
                format!("忽略不支持的输入 [{}/{}]", input_index + 1, sources.len()),
                &progress,
                Some(path),
                None,
                &["pytools-core"],
                None,
                None,
            );
            continue;
        }
        if !path.is_file() {
            emitter.emit(
                "input_filter",
                "skipped",
                format!("忽略不存在的输入 [{}/{}]", input_index + 1, sources.len()),
                &progress,
                Some(path),
                None,
                &["pytools-core"],
                None,
                None,
            );
            continue;
        }
        let current_file = files + 1;
        let file_name = path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default();
        progress.current_file = Some(current_file);
        let stage_started = Instant::now();
        let legacy_xls = is_legacy_xls(path);
        let extent_engine = if legacy_xls {
            "calamine"
        } else {
            "excel-reader::read_xlsx_worksheet_extents"
        };
        emitter.emit(
            "extent_scan",
            "started",
            format!(
                "正在扫描工作簿范围 [{current_file}/{}]：{file_name}",
                progress.total_files
            ),
            &progress,
            Some(path),
            None,
            &["pytools-core", "excel-reader"],
            Some(extent_engine),
            None,
        );
        let read_started = Instant::now();
        let extents = if legacy_xls {
            read_xls_worksheet_extents(path)
        } else {
            read_xlsx_worksheet_extents(path)
        };
        let extents = match extents {
            Ok(extents) => extents,
            Err(error) => {
                progress.failed_files += 1;
                emitter.emit(
                    "extent_scan",
                    "failed",
                    format!(
                        "工作簿范围扫描失败 [{current_file}/{}]：{file_name}",
                        progress.total_files
                    ),
                    &progress,
                    Some(path),
                    Some(stage_started.elapsed()),
                    &["pytools-core", "excel-reader"],
                    Some(extent_engine),
                    Some("extent_scan_error"),
                );
                return Err(error).with_context(|| {
                    format!("read used-range summary extents {}", path.display())
                });
            }
        };
        let bounds_by_sheet = extents
            .iter()
            .map(|extent| (extent.name.clone(), summary_bounds(extent)))
            .collect::<BTreeMap<_, _>>();
        progress.sheets_discovered += bounds_by_sheet.len();
        read_elapsed += read_started.elapsed();
        emitter.emit(
            "extent_scan",
            "succeeded",
            format!(
                "范围扫描完成 [{current_file}/{}]：{file_name}",
                progress.total_files
            ),
            &progress,
            Some(path),
            Some(stage_started.elapsed()),
            &["pytools-core", "excel-reader"],
            Some(extent_engine),
            None,
        );
        files += 1;
        for (min_row, _min_col, max_row, max_col_sheet) in bounds_by_sheet.values() {
            max_col = max_col.max(*max_col_sheet);
            if *min_row > 0 {
                rows_written += max_row.saturating_sub(*min_row) + 1;
            }
        }
        progress.processed_files = files;
        progress.total_rows = rows_written;
        workbooks.push((input_index + 1, path.clone(), bounds_by_sheet));
    }
    if files == 0 || rows_written == 0 || max_col == 0 {
        let result = SummaryResult {
            saved: false,
            rows: 0,
            files,
            path: None,
            execution: Some(SummaryExecution {
                reader_engine: None,
                writer_engine: None,
                read_elapsed_ms: read_elapsed.as_millis(),
                write_elapsed_ms: 0,
                total_elapsed_ms: started.elapsed().as_millis(),
                ooxml_error_cells_patched: 0,
                unknown_error_token_cells_normalized: 0,
            }),
        };
        emitter.emit(
            "run",
            "skipped",
            "没有可汇总的工作簿或使用区域",
            &progress,
            None,
            None,
            &["pytools-core"],
            None,
            None,
        );
        return Ok(result);
    }
    fs::create_dir_all(output_dir)?;
    let path = unique_output(
        output_dir,
        &format!(
            "{}_按使用区域汇总（全量）",
            Local::now().format("%Y%m%d_%H%M%S")
        ),
    )?;
    let write_started = std::time::Instant::now();
    emitter.emit(
        "output_workbook",
        "started",
        "正在创建汇总工作簿",
        &progress,
        None,
        None,
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("汇总")?;
    let header_format = Format::new().set_bold();
    sheet.write_string_with_format(0, 0, "工作簿", &header_format)?;
    sheet.write_string_with_format(0, 1, "工作表", &header_format)?;
    sheet.write_string_with_format(0, 2, "行号", &header_format)?;
    // Stored worksheet extents can include far-right style-only cells.
    // Generate labels after reading values, up to the last non-empty column.
    let mut last_data_column = 0usize;
    sheet.set_freeze_panes(1, 0)?;
    sheet.set_margins(0.75, 0.75, 1.0, 1.0, 0.5, 0.5);
    let mut out_row = 1u32;
    let mut error_cells = Vec::new();
    let mut unknown_error_token_cells_normalized = 0usize;
    let mut read_elapsed_during_write = Duration::ZERO;
    for (file_index, (input_index, path, bounds_by_sheet)) in workbooks.into_iter().enumerate() {
        let current_file = file_index + 1;
        progress.current_input_index = Some(input_index);
        let file_name = path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default();
        progress.current_file = Some(current_file);
        let stage_started = Instant::now();
        emitter.emit(
            "value_read",
            "started",
            format!(
                "正在读取工作簿数据 [{current_file}/{}]：{file_name}",
                progress.total_files
            ),
            &progress,
            Some(&path),
            None,
            &["pytools-core", "excel-reader", "calamine"],
            Some("calamine"),
            None,
        );
        let read_started = Instant::now();
        let read_result = match read_workbook_with_unknown_error_tokens_as_text(&path) {
            Ok(read_result) => read_result,
            Err(error) => {
                progress.failed_files += 1;
                emitter.emit(
                    "value_read",
                    "failed",
                    format!(
                        "工作簿读取失败 [{current_file}/{}]：{file_name}",
                        progress.total_files
                    ),
                    &progress,
                    Some(&path),
                    Some(stage_started.elapsed()),
                    USED_RANGE_READ_COMPONENTS,
                    Some("calamine"),
                    Some("value_read_error"),
                );
                return Err(error)
                    .with_context(|| format!("read used-range summary source {}", path.display()));
            }
        };
        let compatibility_normalization_used = read_result.compatibility_normalization_used;
        let normalized_cell_count = read_result.normalized_cell_count;
        let mut dump = read_result.workbook;
        let compatibility_started = Instant::now();
        let dates_normalized = match if is_legacy_xls(&path) {
            Ok(0)
        } else {
            normalize_unknown_datetime_formats_for_openpyxl(&path, &mut dump)
        } {
            Ok(normalized) => normalized,
            Err(error) => {
                progress.failed_files += 1;
                emitter.emit(
                    "value_type_compatibility",
                    "failed",
                    "无法按 PyCode 数值语义解释日期样式单元格",
                    &progress,
                    Some(&path),
                    Some(compatibility_started.elapsed()),
                    &[
                        "pytools-core",
                        "calamine",
                        "namespace-aware OOXML number-format supplement",
                    ],
                    Some("Calamine + OOXML number-format compatibility"),
                    Some("number_format_compatibility_error"),
                );
                return Err(error).with_context(|| {
                    format!(
                        "normalize used-range dates to PyCode/OpenPyXL value semantics for {}",
                        path.display()
                    )
                });
            }
        };
        let compatibility_elapsed = compatibility_started.elapsed();
        read_elapsed_during_write += compatibility_elapsed;
        if dates_normalized > 0 {
            emitter.emit(
                "value_type_compatibility",
                "succeeded",
                format!("按 PyCode 数值口径保留 {dates_normalized} 个 Calamine 日期样式值"),
                &progress,
                Some(&path),
                Some(compatibility_elapsed),
                &[
                    "pytools-core",
                    "calamine",
                    "namespace-aware OOXML number-format supplement",
                ],
                Some("Calamine + OOXML number-format compatibility"),
                None,
            );
        }
        if excel_reader::uses_1904_date_system(&path)? {
            shift_datetime_serials_to_1900_epoch(&mut dump);
        }
        read_elapsed_during_write += read_started.elapsed();
        let (reader_components, reader_engine) = if compatibility_normalization_used {
            unknown_error_token_cells_normalized += normalized_cell_count;
            emitter.emit(
                "value_read_compatibility",
                "succeeded",
                format!("已按文本兼容读取 {normalized_cell_count} 个未知错误值"),
                &progress,
                Some(&path),
                Some(read_started.elapsed()),
                USED_RANGE_COMPAT_READ_COMPONENTS,
                Some("calamine + OOXML error-token normalization"),
                None,
            );
            (
                USED_RANGE_COMPAT_READ_COMPONENTS,
                "calamine + OOXML error-token normalization",
            )
        } else {
            (USED_RANGE_READ_COMPONENTS, "calamine")
        };
        emitter.emit(
            "value_read",
            "succeeded",
            format!(
                "工作簿读取完成 [{current_file}/{}]：{file_name}",
                progress.total_files
            ),
            &progress,
            Some(&path),
            Some(stage_started.elapsed()),
            reader_components,
            Some(reader_engine),
            None,
        );
        let row_stage_started = Instant::now();
        let base = path
            .file_stem()
            .map(|s| s.to_string_lossy().into_owned())
            .unwrap_or_default();
        let mut seen_sheets = BTreeSet::new();
        for ws in &dump.sheets {
            progress.current_sheet = Some(ws.name.clone());
            progress.sheets_attempted += 1;
            emitter.emit(
                "sheet_process",
                "started",
                format!("正在汇总工作表 {} 的使用区域", ws.name),
                &progress,
                Some(&path),
                None,
                &["pytools-core"],
                None,
                None,
            );
            let (min_row, min_col, max_row, max_col) =
                *bounds_by_sheet.get(&ws.name).with_context(|| {
                    format!("worksheet {:?} is missing from the extent scan", ws.name)
                })?;
            let merged_ranges = parse_merged_ranges(&ws.merges)
                .with_context(|| format!("parse merge regions for worksheet {:?}", ws.name))?;
            seen_sheets.insert(ws.name.clone());
            if min_row == 0 || max_row < min_row || max_col < min_col {
                progress.sheets_skipped += 1;
                emitter.emit(
                    "sheet_process",
                    "skipped",
                    "工作表没有可汇总的使用区域",
                    &progress,
                    Some(&path),
                    None,
                    &["pytools-core"],
                    None,
                    None,
                );
                continue;
            }
            for row in min_row..=max_row {
                sheet.write_string(out_row, 0, &base)?;
                sheet.write_string(out_row, 1, &ws.name)?;
                sheet.write_number(out_row, 2, row as f64)?;
                for col in 1..=max_col {
                    if col >= min_col {
                        let address = format!("{}{}", column_letters(col), row);
                        if let Some(value) = ws.values.get(&address) {
                            if is_merged_non_anchor(&merged_ranges, row, col) {
                                continue;
                            }
                            if value
                                .get("value")
                                .is_some_and(|value| !value.is_null() && value.as_str() != Some(""))
                            {
                                last_data_column = last_data_column.max(col);
                            }
                            if value.get("type").and_then(serde_json::Value::as_str)
                                == Some("error")
                            {
                                let reader_value = value
                                    .get("value")
                                    .and_then(serde_json::Value::as_str)
                                    .unwrap_or_default()
                                    .to_owned();
                                error_cells.push(PendingErrorCell {
                                    sheet_name: "汇总".to_owned(),
                                    address: format!("{}{}", column_letters(col + 3), out_row + 1),
                                    excel_value: excel_error_value(&reader_value)?,
                                    reader_value,
                                });
                            } else {
                                write_probe_value(sheet, out_row, (col + 2) as u16, value)?;
                            }
                        }
                    }
                }
                out_row += 1;
                progress.processed_rows = out_row.saturating_sub(1) as usize;
                if progress.processed_rows > 0 && progress.processed_rows % 5_000 == 0 {
                    emitter.emit(
                        "row_write",
                        "running",
                        format!(
                            "已汇总 {} / {} 行",
                            progress.processed_rows, progress.total_rows
                        ),
                        &progress,
                        Some(&path),
                        Some(row_stage_started.elapsed()),
                        &["pytools-core", "rust_xlsxwriter"],
                        Some("rust_xlsxwriter"),
                        None,
                    );
                }
            }
            progress.sheets_succeeded += 1;
            emitter.emit(
                "sheet_process",
                "succeeded",
                format!("工作表 {} 的使用区域已汇总", ws.name),
                &progress,
                Some(&path),
                None,
                &["pytools-core"],
                None,
                None,
            );
        }
        progress.current_sheet = None;
        anyhow::ensure!(
            seen_sheets.len() == bounds_by_sheet.len(),
            "worksheet set changed between extent scan and value read for {}",
            path.display()
        );
        progress.completed_files += 1;
        emitter.emit(
            "row_write",
            "succeeded",
            format!(
                "工作簿汇总完成 [{current_file}/{}]：{file_name}",
                progress.total_files
            ),
            &progress,
            Some(&path),
            Some(row_stage_started.elapsed()),
            &["pytools-core", "rust_xlsxwriter"],
            Some("rust_xlsxwriter"),
            None,
        );
    }
    for col in 1..=last_data_column {
        sheet.write_string_with_format(0, (col + 2) as u16, &format!("列{col}"), &header_format)?;
    }
    if error_cells.is_empty() {
        let save_started = Instant::now();
        emitter.emit(
            "output_save",
            "started",
            "正在保存汇总工作簿",
            &progress,
            None,
            None,
            &["rust_xlsxwriter"],
            Some("rust_xlsxwriter"),
            None,
        );
        if let Err(error) = workbook.save(&path) {
            emitter.emit(
                "output_save",
                "failed",
                "汇总工作簿保存失败",
                &progress,
                None,
                Some(save_started.elapsed()),
                &["rust_xlsxwriter"],
                Some("rust_xlsxwriter"),
                Some("output_save_error"),
            );
            return Err(error)
                .with_context(|| format!("save used-range summary {}", path.display()));
        }
        emitter.emit(
            "output_save",
            "succeeded",
            "汇总工作簿已保存",
            &progress,
            None,
            Some(save_started.elapsed()),
            &["rust_xlsxwriter"],
            Some("rust_xlsxwriter"),
            None,
        );
    } else {
        let save_started = Instant::now();
        emitter.emit(
            "output_save",
            "started",
            format!("正在保存汇总结果和 {} 个错误单元格", error_cells.len()),
            &progress,
            None,
            None,
            &["rust_xlsxwriter"],
            Some("rust_xlsxwriter"),
            None,
        );
        let staging_path = staging_path_for(&path)?;
        if let Err(error) = workbook.save(&staging_path) {
            let _ = fs::remove_file(&staging_path);
            emitter.emit(
                "output_save",
                "failed",
                "汇总工作簿保存失败",
                &progress,
                None,
                Some(save_started.elapsed()),
                &["rust_xlsxwriter"],
                Some("rust_xlsxwriter"),
                Some("output_save_error"),
            );
            return Err(error).with_context(|| {
                format!("save staged used-range summary {}", staging_path.display())
            });
        }
        emitter.emit(
            "output_save",
            "succeeded",
            "汇总工作簿已保存",
            &progress,
            None,
            Some(save_started.elapsed()),
            &["rust_xlsxwriter"],
            Some("rust_xlsxwriter"),
            None,
        );
        let patch_started = Instant::now();
        emitter.emit(
            "ooxml_error_patch",
            "started",
            format!("正在保留 {} 个 Excel 错误值", error_cells.len()),
            &progress,
            None,
            None,
            &["ooxml-patch"],
            Some("OOXML Patch"),
            None,
        );
        let patch_result = patch_error_cells(&staging_path, &path, &error_cells);
        let _ = fs::remove_file(&staging_path);
        if let Err(error) = patch_result {
            emitter.emit(
                "ooxml_error_patch",
                "failed",
                "Excel 错误值保留失败",
                &progress,
                None,
                Some(patch_started.elapsed()),
                &["ooxml-patch"],
                Some("OOXML Patch"),
                Some("ooxml_patch_error"),
            );
            return Err(error).with_context(|| {
                format!("preserve Excel error values in summary {}", path.display())
            });
        }
        emitter.emit(
            "ooxml_error_patch",
            "succeeded",
            "Excel 错误值已保留",
            &progress,
            None,
            Some(patch_started.elapsed()),
            &["ooxml-patch"],
            Some("OOXML Patch"),
            None,
        );
    }
    let read_elapsed_ms = (read_elapsed + read_elapsed_during_write).as_millis();
    let write_elapsed = write_started
        .elapsed()
        .saturating_sub(read_elapsed_during_write);
    emitter.emit(
        "output_workbook",
        "succeeded",
        "汇总工作簿生成完成",
        &progress,
        None,
        Some(write_elapsed),
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    let write_elapsed_ms = write_elapsed.as_millis();
    let result = SummaryResult {
        saved: true,
        rows: out_row.saturating_sub(1) as usize,
        files,
        path: Some(path),
        execution: Some(SummaryExecution {
            reader_engine: Some(if unknown_error_token_cells_normalized > 0 {
                "calamine + OOXML error-token normalization"
            } else {
                "calamine"
            }),
            writer_engine: Some("rust_xlsxwriter"),
            read_elapsed_ms,
            write_elapsed_ms,
            total_elapsed_ms: started.elapsed().as_millis(),
            ooxml_error_cells_patched: error_cells.len(),
            unknown_error_token_cells_normalized,
        }),
    };
    emitter.emit(
        "run",
        "succeeded",
        format!(
            "按使用区域汇总完成：{} 个工作簿，{} 行",
            result.files, result.rows
        ),
        &progress,
        None,
        Some(started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );
    Ok(result)
}
#[derive(Default)]
struct TemplateSpec {
    row_ranges: Vec<(usize, usize, usize, usize)>,
    col_ranges: Vec<(usize, usize, usize, usize)>,
    set_names: Vec<String>,
    set_addresses: Vec<String>,
    headers: Vec<String>,
}

#[derive(Clone, Debug, Serialize)]
pub struct NamedRangeSourceSkip {
    pub file_name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sheet_name: Option<String>,
    pub reason: String,
}

#[derive(Clone, Debug, Serialize)]
pub struct NamedRangeSummaryResult {
    pub saved: bool,
    pub rows: usize,
    pub files: usize,
    pub skipped_sources: Vec<NamedRangeSourceSkip>,
    pub path: Option<PathBuf>,
    pub execution: Option<SummaryExecution>,
}

#[derive(Clone, Debug, Serialize)]
pub struct NamedValidationExtractResult {
    pub saved: bool,
    pub rows: usize,
    pub files: usize,
    pub skipped_sources: Vec<NamedRangeSourceSkip>,
    pub path: Option<PathBuf>,
    pub execution: Option<SummaryExecution>,
}

#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
enum NamedRegionKind {
    Header,
    FixedRows,
    AnyRows,
}

#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
enum NamedSummaryMode {
    AnyRows,
    FixedRows,
}

#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
struct NamedRegionBounds {
    start_row: usize,
    start_column: usize,
    end_row: usize,
    end_column: usize,
}

impl NamedRegionBounds {
    fn from_reference(reference: &str) -> Result<Self> {
        let normalized = reference.replace('$', "");
        let (start, end) = normalized
            .split_once(':')
            .unwrap_or((normalized.as_str(), normalized.as_str()));
        let (start_row, start_column) =
            parse_a1(start).with_context(|| format!("invalid named-range start {start:?}"))?;
        let (end_row, end_column) =
            parse_a1(end).with_context(|| format!("invalid named-range end {end:?}"))?;
        anyhow::ensure!(
            start_row >= 1
                && start_column >= 1
                && start_row <= end_row
                && start_column <= end_column
                && end_row <= 1_048_576
                && end_column <= 16_384,
            "命名区域坐标无效或超出 Excel 范围：{reference:?}"
        );
        Ok(Self {
            start_row,
            start_column,
            end_row,
            end_column,
        })
    }

    fn intersect_columns(self, other: Self) -> Option<Self> {
        let start_column = self.start_column.max(other.start_column);
        let end_column = self.end_column.min(other.end_column);
        (start_column <= end_column).then_some(Self {
            start_row: other.start_row,
            start_column,
            end_row: other.end_row,
            end_column,
        })
    }
}

#[derive(Clone, Debug, Default)]
struct NamedRegionGroupBuilder {
    header: Option<NamedRegionBounds>,
    fixed_rows: Option<NamedRegionBounds>,
    any_rows: Option<NamedRegionBounds>,
}

#[derive(Clone, Debug)]
struct NamedRegionGroup {
    id: String,
    order: usize,
    // Template-only header area used to construct output labels.
    header: NamedRegionBounds,
    headers_by_column: BTreeMap<usize, String>,
    fixed_rows: Option<NamedRegionBounds>,
    any_rows: Option<NamedRegionBounds>,
}

#[derive(Clone, Debug)]
struct NamedSheetSpec {
    template_sheet: String,
    output_key: String,
    mode: NamedSummaryMode,
    fallback_output: bool,
    // Optional source-layout validation areas; header bounds are not checks.
    structure: Vec<NamedRegionBounds>,
    groups: Vec<NamedRegionGroup>,
    field_positions: BTreeMap<(String, usize), usize>,
    output_headers: Vec<String>,
    extra_fields: Vec<NamedSummaryField>,
    rows: Vec<NamedSummaryRow>,
}

/// 路由阶段只需要模板结构（表头/分组/字段位置），不需要已累积的汇总行。
///
/// `sheet_specs` 会随每个源文件把新行追加进 `spec.rows`；路由时若整体 clone，
/// 第 k 个文件就要复制前 k-1 个文件的全部行，整批变成 O(N²)。实测 198 个源
/// 文件时这占掉一半以上耗时（约 1.5 秒 / 2 秒），所以这里显式清空 `rows`。
fn route_only_clone(spec: &NamedSheetSpec) -> NamedSheetSpec {
    NamedSheetSpec {
        template_sheet: spec.template_sheet.clone(),
        output_key: spec.output_key.clone(),
        mode: spec.mode,
        fallback_output: spec.fallback_output,
        structure: spec.structure.clone(),
        groups: spec.groups.clone(),
        field_positions: spec.field_positions.clone(),
        output_headers: spec.output_headers.clone(),
        extra_fields: spec.extra_fields.clone(),
        rows: Vec::new(),
    }
}

#[derive(Clone, Debug)]
struct NamedValidationSheetSpec {
    template_sheet: String,
    structure: Vec<NamedRegionBounds>,
    validation_regions: Vec<NamedRegionBounds>,
}

#[derive(Clone, Debug)]
struct NamedSummaryRow {
    group_order: usize,
    values: Vec<serde_json::Value>,
}

#[derive(Clone, Debug)]
struct NamedSummaryField {
    name: String,
    sheet: String,
    bounds: NamedRegionBounds,
    global: bool,
}

#[derive(Clone, Debug)]
struct NamedValidationOutputRow {
    workbook: String,
    worksheet: String,
    route: String,
    template: String,
    address: String,
    error_type: String,
    texts: [String; 3],
    numbers: [String; 3],
}

pub fn summarize_by_named_ranges(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
) -> Result<NamedRangeSummaryResult> {
    summarize_by_named_ranges_inner(template_path, sources, output_dir, None)
}

pub fn summarize_by_named_ranges_with_progress<F>(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
    mut on_event: F,
) -> Result<NamedRangeSummaryResult>
where
    F: FnMut(SummaryRunEvent),
{
    summarize_by_named_ranges_inner(template_path, sources, output_dir, Some(&mut on_event))
}

pub fn extract_named_validation_regions_with_progress<F>(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
    mut on_event: F,
) -> Result<NamedValidationExtractResult>
where
    F: FnMut(SummaryRunEvent),
{
    extract_named_validation_regions_inner(
        template_path,
        sources,
        output_dir,
        crate::aspose_integration::ValidationExecution::default(),
        Some(&mut on_event),
    )
}

pub fn extract_named_validation_regions_with_execution<F>(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
    execution: crate::aspose_integration::ValidationExecution,
    mut on_event: F,
) -> Result<NamedValidationExtractResult>
where
    F: FnMut(SummaryRunEvent),
{
    execution.mode.preflight()?;
    extract_named_validation_regions_inner(
        template_path,
        sources,
        output_dir,
        execution,
        Some(&mut on_event),
    )
}

pub fn summarize_by_comments(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
) -> Result<SummaryResult> {
    summarize_by_comments_inner(template_path, sources, output_dir, None)
}

pub fn summarize_by_comments_with_progress<F>(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
    mut on_event: F,
) -> Result<SummaryResult>
where
    F: FnMut(SummaryRunEvent),
{
    summarize_by_comments_inner(template_path, sources, output_dir, Some(&mut on_event))
}

fn summarize_by_comments_inner(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
    callback: Option<&mut dyn FnMut(SummaryRunEvent)>,
) -> Result<SummaryResult> {
    let started = Instant::now();
    let mut emitter = SummaryProgressEmitter {
        started,
        sequence: 0,
        callback,
    };
    let mut progress = SummaryProgress {
        total_inputs: sources.len(),
        total_files: sources
            .iter()
            .filter(|path| supported(path) && path.is_file())
            .count(),
        ..SummaryProgress::default()
    };
    emitter.emit(
        "run",
        "started",
        format!(
            "开始按批注汇总：{} 个输入，{} 个可用工作簿",
            progress.total_inputs, progress.total_files
        ),
        &progress,
        None,
        None,
        &["pytools-core"],
        None,
        None,
    );

    let output_started = Instant::now();
    emitter.emit(
        "prepare_output",
        "started",
        "正在准备汇总输出目录",
        &progress,
        None,
        None,
        &["pytools-core"],
        None,
        None,
    );
    if let Err(error) = fs::create_dir_all(output_dir) {
        emitter.emit(
            "prepare_output",
            "failed",
            format!(
                "无法创建汇总输出目录「{}」：{error}",
                crate::run_logging::portable_file_name(output_dir)
            ),
            &progress,
            None,
            Some(output_started.elapsed()),
            &["pytools-core"],
            None,
            Some("output_directory_error"),
        );
        return Err(error)
            .with_context(|| format!("create summary output directory {}", output_dir.display()));
    }
    emitter.emit(
        "prepare_output",
        "succeeded",
        "汇总输出目录已准备",
        &progress,
        None,
        Some(output_started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );

    let validation_started = Instant::now();
    emitter.emit(
        "template_validation",
        "started",
        "正在检查批注汇总模板格式",
        &progress,
        Some(template_path),
        None,
        &["pytools-core"],
        None,
        None,
    );
    if !is_xlsx_or_xlsm(template_path) {
        emitter.emit(
            "template_validation",
            "failed",
            "批注汇总模板格式不受支持",
            &progress,
            Some(template_path),
            Some(validation_started.elapsed()),
            &["pytools-core"],
            None,
            Some("template_format_error"),
        );
        anyhow::bail!("summary template must be .xlsx or .xlsm");
    }
    emitter.emit(
        "template_validation",
        "succeeded",
        "批注汇总模板格式检查完成",
        &progress,
        Some(template_path),
        Some(validation_started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );

    let mut read_elapsed = Duration::ZERO;
    let template_read_started = Instant::now();
    emitter.emit(
        "template_read",
        "started",
        "正在读取批注汇总模板",
        &progress,
        Some(template_path),
        None,
        COMMENT_TEMPLATE_READ_COMPONENTS,
        Some("calamine + namespace-aware OOXML supplement"),
        None,
    );
    let (template, elapsed_time_cells) =
        match read_workbook(template_path).and_then(|mut template| {
            overlay_template_iso_dates(template_path, &mut template.sheets)?;
            let elapsed_time_cells = read_elapsed_time_cells(template_path, &template.sheets)?;
            Ok((template, elapsed_time_cells))
        }) {
            Ok(template) => template,
            Err(error) => {
                let reason = crate::run_logging::summarize_error_message(&format!("{error:#}"));
                emitter.emit(
                    "template_read",
                    "failed",
                    format!("批注汇总模板读取失败：{reason}"),
                    &progress,
                    Some(template_path),
                    Some(template_read_started.elapsed()),
                    COMMENT_TEMPLATE_READ_COMPONENTS,
                    Some("calamine + namespace-aware OOXML supplement"),
                    Some("template_read_error"),
                );
                return Err(error)
                    .with_context(|| format!("read summary template {}", template_path.display()));
            }
        };
    read_elapsed += template_read_started.elapsed();
    emitter.emit(
        "template_read",
        "succeeded",
        "批注汇总模板读取完成",
        &progress,
        Some(template_path),
        Some(template_read_started.elapsed()),
        COMMENT_TEMPLATE_READ_COMPONENTS,
        Some("calamine + namespace-aware OOXML supplement"),
        None,
    );

    let rules_started = Instant::now();
    emitter.emit(
        "template_rules",
        "started",
        "正在解析模板中的行列区域和表头",
        &progress,
        Some(template_path),
        None,
        &["pytools-core"],
        None,
        None,
    );
    let mut specs = BTreeMap::new();
    let mut spec_order = Vec::new();
    let mut unusable_sheets = BTreeMap::new();
    for sheet in &template.sheets {
        let comments = &sheet.comments;
        let mut issues = Vec::new();
        let row_ranges = parse_comment_ranges(comments, "行区域", &mut issues);
        let col_ranges = parse_comment_ranges(comments, "列区域", &mut issues);
        let usable = !row_ranges.is_empty() && !col_ranges.is_empty();
        if !usable {
            let reason = match (row_ranges.is_empty(), col_ranges.is_empty()) {
                (true, true) => "没有成对的行区域和列区域批注",
                (true, false) => "没有成对的行区域批注",
                _ => "没有成对的列区域批注",
            };
            unusable_sheets.insert(sheet.name.as_str(), reason);
            if !row_ranges.is_empty() || !col_ranges.is_empty() || !issues.is_empty() {
                issues.insert(0, reason.to_owned());
            }
        }
        if !issues.is_empty() {
            progress.current_sheet = Some(sheet.name.clone());
            emitter.emit(
                "template_rules",
                "warning",
                issues.join("；"),
                &progress,
                Some(template_path),
                Some(rules_started.elapsed()),
                &["pytools-core"],
                None,
                Some("incomplete_comment_region"),
            );
            progress.current_sheet = None;
        }
        if !usable {
            continue;
        }
        let mut spec = TemplateSpec {
            row_ranges,
            col_ranges,
            ..Default::default()
        };
        for (addr, text) in ordered_comments(comments) {
            if let Some(name) = parse_set_name(text) {
                spec.set_names.push(name);
                spec.set_addresses.push(addr.to_owned());
            }
        }
        spec.headers =
            build_column_headers(sheet, &spec.col_ranges, elapsed_time_cells.get(&sheet.name));
        spec_order.push(sheet.name.clone());
        specs.insert(sheet.name.clone(), spec);
    }
    if specs.is_empty() {
        emitter.emit(
            "template_rules",
            "failed",
            "模板中没有可用工作表；同一张表须同时包含成对的行区域N/#N和列区域N/#N批注",
            &progress,
            Some(template_path),
            Some(rules_started.elapsed()),
            &["pytools-core"],
            None,
            Some("template_rules_error"),
        );
        anyhow::bail!("模板未识别到可用批注区域（需包含 行区域N/#N 与 列区域N/#N）。");
    }
    let mut data: BTreeMap<String, Vec<Vec<serde_json::Value>>> = BTreeMap::new();
    let mut headers_by_sheet = BTreeMap::new();
    let mut total_rows = 0;
    for name in &spec_order {
        let spec = &specs[name];
        let set_headers = disambiguate(&spec.set_names);
        let col_headers = disambiguate(&spec.headers);
        let mut header = vec!["工作簿".to_owned(), "工作表".to_owned()];
        header.extend(set_headers);
        header.extend(col_headers);
        header.push("行号".into());
        headers_by_sheet.insert(name.clone(), header);
        data.insert(name.clone(), Vec::new());
    }
    emitter.emit(
        "template_rules",
        "succeeded",
        format!("模板区域解析完成：{} 个工作表", spec_order.len()),
        &progress,
        Some(template_path),
        Some(rules_started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );
    let mut files_hit = 0usize;
    let mut unknown_error_token_cells_normalized = 0usize;
    for (input_index, source) in sources.iter().enumerate() {
        progress.current_input_index = Some(input_index + 1);
        progress.current_sheet = None;
        progress.current_config_row = None;
        if !supported(source) || !source.is_file() {
            let reason = if supported(source) {
                "输入文件不存在"
            } else {
                "输入格式不受支持"
            };
            emitter.emit(
                "input_filter",
                "skipped",
                format!("跳过{reason} [{}/{}]", input_index + 1, sources.len()),
                &progress,
                Some(source),
                None,
                &["pytools-core"],
                None,
                None,
            );
            continue;
        }
        let current_file = files_hit + progress.failed_files + 1;
        progress.current_file = Some(current_file);
        let source_read_started = Instant::now();
        let (source_components, source_engine) = if is_legacy_xls(source) {
            (USED_RANGE_READ_COMPONENTS, "calamine")
        } else {
            (
                COMMENT_READ_COMPONENTS,
                "calamine + namespace-aware OOXML supplement",
            )
        };
        emitter.emit(
            "source_read",
            "started",
            format!(
                "正在读取源工作簿 [{current_file}/{}]：{}",
                progress.total_files,
                source.file_name().unwrap_or_default().to_string_lossy()
            ),
            &progress,
            Some(source),
            None,
            source_components,
            Some(source_engine),
            None,
        );
        let read_started = Instant::now();
        let read_result = match read_workbook_with_unknown_error_tokens_as_text(source) {
            Ok(read_result) => read_result,
            Err(error) => {
                progress.failed_files += 1;
                let reason = crate::run_logging::summarize_error_message(&format!("{error:#}"));
                emitter.emit(
                    "source_read",
                    "failed",
                    format!(
                        "源工作簿读取失败 [{current_file}/{}]：{reason}",
                        progress.total_files
                    ),
                    &progress,
                    Some(source),
                    Some(source_read_started.elapsed()),
                    source_components,
                    Some(source_engine),
                    Some("source_read_error"),
                );
                return Err(error)
                    .with_context(|| format!("read comment-summary source {}", source.display()));
            }
        };
        let compatibility_normalization_used = read_result.compatibility_normalization_used;
        let normalized_cell_count = read_result.normalized_cell_count;
        let mut dump = read_result.workbook;
        if excel_reader::uses_1904_date_system(source)? {
            shift_datetime_serials_to_1900_epoch(&mut dump);
        }
        read_elapsed += read_started.elapsed();
        let (reader_components, reader_engine) = if compatibility_normalization_used {
            unknown_error_token_cells_normalized += normalized_cell_count;
            emitter.emit(
                "source_read_compatibility",
                "succeeded",
                format!("已按文本兼容读取 {normalized_cell_count} 个未知错误值"),
                &progress,
                Some(source),
                Some(read_started.elapsed()),
                USED_RANGE_COMPAT_READ_COMPONENTS,
                Some("calamine + OOXML error-token normalization"),
                None,
            );
            (
                USED_RANGE_COMPAT_READ_COMPONENTS,
                "calamine + OOXML error-token normalization",
            )
        } else {
            (source_components, source_engine)
        };
        files_hit += 1;
        progress.processed_files = files_hit;
        emitter.emit(
            "source_read",
            "succeeded",
            format!(
                "源工作簿读取完成 [{current_file}/{}]：{}",
                progress.total_files,
                source.file_name().unwrap_or_default().to_string_lossy()
            ),
            &progress,
            Some(source),
            Some(source_read_started.elapsed()),
            reader_components,
            Some(reader_engine),
            None,
        );

        let row_stage_started = Instant::now();
        emitter.emit(
            "row_extract",
            "started",
            format!(
                "正在按模板匹配并提取区域数据 [{current_file}/{}]",
                progress.total_files
            ),
            &progress,
            Some(source),
            None,
            &["pytools-core"],
            None,
            None,
        );
        let mut applicable_sheets = Vec::new();
        let mut unmatched_sheets = Vec::new();
        for sheet in &dump.sheets {
            if specs.contains_key(&sheet.name) {
                applicable_sheets.push((sheet, sheet.name.as_str()));
            } else if specs.contains_key("模板") {
                applicable_sheets.push((sheet, "模板"));
            } else {
                let reason = unusable_sheets
                    .get(sheet.name.as_str())
                    .copied()
                    .unwrap_or("模板工作簿没有同名工作表");
                unmatched_sheets.push((sheet.name.as_str(), reason));
            }
        }
        progress.sheets_discovered += dump.sheets.len();
        progress.sheets_skipped += unmatched_sheets.len();
        if applicable_sheets.is_empty() || !unmatched_sheets.is_empty() {
            let fallback_reason = match unusable_sheets.get("模板") {
                Some(reason) => format!("兜底工作表「模板」{reason}"),
                None => "模板工作簿没有名为「模板」的兜底工作表".to_owned(),
            };
            let message = if unmatched_sheets.is_empty() {
                "源工作簿没有可用于批注汇总的工作表".to_owned()
            } else {
                let sheets = unmatched_sheets
                    .iter()
                    .map(|(name, reason)| format!("「{name}」{reason}"))
                    .collect::<Vec<_>>()
                    .join("；");
                format!(
                    "跳过 {} 张未匹配的工作表：{sheets}；{fallback_reason}",
                    unmatched_sheets.len()
                )
            };
            if let [(name, _)] = unmatched_sheets.as_slice() {
                progress.current_sheet = Some((*name).to_owned());
            }
            emitter.emit(
                "row_extract",
                if applicable_sheets.is_empty() {
                    "skipped"
                } else {
                    "warning"
                },
                message,
                &progress,
                Some(source),
                Some(row_stage_started.elapsed()),
                &["pytools-core"],
                None,
                Some("no_matching_comment_sheet"),
            );
            progress.current_sheet = None;
            if applicable_sheets.is_empty() {
                continue;
            }
        }
        let matched_sheet_count = applicable_sheets.len();
        let source_row_count = applicable_sheets
            .iter()
            .map(|(_, spec_key)| {
                specs[*spec_key]
                    .row_ranges
                    .iter()
                    .map(|(start, end, _, _)| end.saturating_sub(*start) + 1)
                    .sum::<usize>()
            })
            .sum::<usize>();
        progress.total_rows += source_row_count;
        let book_name = source
            .file_stem()
            .map(|s| s.to_string_lossy().into_owned())
            .unwrap_or_default();
        for (sheet, spec_key) in applicable_sheets {
            progress.current_sheet = Some(sheet.name.clone());
            progress.sheets_attempted += 1;
            let spec = &specs[spec_key];
            let values = data
                .get_mut(spec_key)
                .expect("spec output table initialized");
            for (start, end, _, _) in &spec.row_ranges {
                for row in *start..=*end {
                    let mut output = vec![
                        serde_json::Value::String(book_name.clone()),
                        serde_json::Value::String(sheet.name.clone()),
                    ];
                    for address in &spec.set_addresses {
                        output.push(cell_at_or_merged(sheet, address));
                    }
                    for (_, _, start_col, end_col) in &spec.col_ranges {
                        for col in *start_col..=*end_col {
                            output.push(cell_at_or_merged(
                                sheet,
                                &format!("{}{}", column_letters(col), row),
                            ));
                        }
                    }
                    output.push(serde_json::Value::from(row as u64));
                    values.push(output);
                    total_rows += 1;
                    progress.processed_rows += 1;
                    if progress.processed_rows > 0 && progress.processed_rows % 5_000 == 0 {
                        emitter.emit(
                            "row_extract",
                            "running",
                            format!(
                                "已提取 {} / {} 行",
                                progress.processed_rows, progress.total_rows
                            ),
                            &progress,
                            Some(source),
                            Some(row_stage_started.elapsed()),
                            &["pytools-core"],
                            None,
                            None,
                        );
                    }
                }
            }
            progress.sheets_succeeded += 1;
        }
        progress.current_sheet = None;
        progress.completed_files += 1;
        emitter.emit(
            "row_extract",
            "succeeded",
            format!(
                "源工作簿区域提取完成 [{current_file}/{}]：{matched_sheet_count} 张工作表，{source_row_count} 行",
                progress.total_files
            ),
            &progress,
            Some(source),
            Some(row_stage_started.elapsed()),
            &["pytools-core"],
            None,
            None,
        );
    }
    if total_rows == 0 {
        let result = SummaryResult {
            saved: false,
            rows: 0,
            files: files_hit,
            path: None,
            execution: Some(SummaryExecution {
                reader_engine: Some(if unknown_error_token_cells_normalized > 0 {
                    "calamine + OOXML error-token normalization"
                } else {
                    "calamine"
                }),
                writer_engine: None,
                read_elapsed_ms: read_elapsed.as_millis(),
                write_elapsed_ms: 0,
                total_elapsed_ms: started.elapsed().as_millis(),
                ooxml_error_cells_patched: 0,
                unknown_error_token_cells_normalized,
            }),
        };
        emitter.emit(
            "run",
            "skipped",
            "没有可汇总的批注区域数据",
            &progress,
            None,
            Some(started.elapsed()),
            &["pytools-core"],
            None,
            None,
        );
        return Ok(result);
    }
    let output_prepare_started = Instant::now();
    emitter.emit(
        "output_prepare",
        "started",
        "正在准备汇总工作簿输出位置",
        &progress,
        None,
        None,
        &["pytools-core"],
        None,
        None,
    );
    if let Err(error) = fs::create_dir_all(output_dir) {
        emitter.emit(
            "output_prepare",
            "failed",
            "无法准备汇总工作簿输出位置",
            &progress,
            None,
            Some(output_prepare_started.elapsed()),
            &["pytools-core"],
            None,
            Some("output_directory_error"),
        );
        return Err(error)
            .with_context(|| format!("create summary output directory {}", output_dir.display()));
    }
    let path = match unique_output(
        output_dir,
        &format!(
            "{}_按批注汇总（模板+源文件）",
            Local::now().format("%Y%m%d_%H%M%S")
        ),
    ) {
        Ok(path) => path,
        Err(error) => {
            emitter.emit(
                "output_prepare",
                "failed",
                "无法生成汇总工作簿文件名",
                &progress,
                None,
                Some(output_prepare_started.elapsed()),
                &["pytools-core"],
                None,
                Some("output_path_error"),
            );
            return Err(error);
        }
    };
    emitter.emit(
        "output_prepare",
        "succeeded",
        "汇总工作簿输出位置已准备",
        &progress,
        None,
        Some(output_prepare_started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );

    let write_started = Instant::now();
    emitter.emit(
        "output_workbook",
        "started",
        "正在生成批注汇总工作簿",
        &progress,
        None,
        None,
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    let output_sheet_names = comment_summary_sheet_names(&spec_order);
    let mut error_cells = Vec::new();
    let workbook_result = (|| -> Result<Workbook> {
        let mut workbook = Workbook::new();
        let header_format = Format::new().set_bold();
        for (name, sheet_name) in spec_order.iter().zip(&output_sheet_names) {
            let rows = &data[name];
            let ws = workbook.add_worksheet();
            ws.set_name(sheet_name)?;
            ws.set_margins(0.75, 0.75, 1.0, 1.0, 0.5, 0.5);
            ws.set_formula_result_default("");
            for (col, header) in headers_by_sheet[name].iter().enumerate() {
                if header.starts_with('=') {
                    ws.write_formula_with_format(0, col as u16, header.as_str(), &header_format)?;
                } else {
                    ws.write_string_with_format(0, col as u16, header, &header_format)?;
                }
            }
            for (row, values) in rows.iter().enumerate() {
                for (col, value) in values.iter().enumerate() {
                    if value.get("type").and_then(serde_json::Value::as_str) == Some("error") {
                        let reader_value = value
                            .get("value")
                            .and_then(serde_json::Value::as_str)
                            .unwrap_or_default()
                            .to_owned();
                        error_cells.push(PendingErrorCell {
                            sheet_name: sheet_name.clone(),
                            address: format!("{}{}", column_letters(col + 1), row + 2),
                            excel_value: excel_error_value(&reader_value)?,
                            reader_value,
                        });
                        continue;
                    }
                    write_json(ws, (row + 1) as u32, col as u16, value)?;
                }
            }
            if !rows.is_empty() {
                ws.set_freeze_panes(1, 0)?;
            }
        }
        Ok(workbook)
    })();
    let mut workbook = match workbook_result {
        Ok(workbook) => workbook,
        Err(error) => {
            emitter.emit(
                "output_workbook",
                "failed",
                "批注汇总工作簿生成失败",
                &progress,
                None,
                Some(write_started.elapsed()),
                &["pytools-core", "excel-writer"],
                Some("rust_xlsxwriter"),
                Some("output_workbook_error"),
            );
            return Err(error).context("build comment summary workbook");
        }
    };
    emitter.emit(
        "output_workbook",
        "succeeded",
        "批注汇总工作簿已生成",
        &progress,
        None,
        Some(write_started.elapsed()),
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );

    let save_started = Instant::now();
    emitter.emit(
        "output_save",
        "started",
        "正在保存批注汇总工作簿",
        &progress,
        None,
        None,
        &["rust_xlsxwriter"],
        Some("rust_xlsxwriter"),
        None,
    );
    let staging_path = if error_cells.is_empty() {
        None
    } else {
        Some(staging_path_for(&path)?)
    };
    let save_path = staging_path.as_deref().unwrap_or(&path);
    if let Err(error) = workbook.save(save_path) {
        if let Some(staging_path) = &staging_path {
            let _ = fs::remove_file(staging_path);
        }
        emitter.emit(
            "output_save",
            "failed",
            format!(
                "批注汇总工作簿保存失败：{}",
                crate::run_logging::summarize_error_message(&error.to_string())
            ),
            &progress,
            Some(&path),
            Some(save_started.elapsed()),
            &["rust_xlsxwriter"],
            Some("rust_xlsxwriter"),
            Some("output_save_error"),
        );
        return Err(error).with_context(|| format!("save comment summary {}", save_path.display()));
    }
    emitter.emit(
        "output_save",
        "succeeded",
        "批注汇总工作簿已保存",
        &progress,
        None,
        Some(save_started.elapsed()),
        &["rust_xlsxwriter"],
        Some("rust_xlsxwriter"),
        None,
    );

    if let Some(staging_path) = staging_path {
        let patch_started = Instant::now();
        emitter.emit(
            "ooxml_error_patch",
            "started",
            format!("正在保留 {} 个 Excel 错误值", error_cells.len()),
            &progress,
            None,
            None,
            &["ooxml-patch"],
            Some("OOXML Patch"),
            None,
        );
        let patch_result = patch_error_cells(&staging_path, &path, &error_cells);
        let _ = fs::remove_file(&staging_path);
        if let Err(error) = patch_result {
            emitter.emit(
                "ooxml_error_patch",
                "failed",
                "Excel 错误值保留失败",
                &progress,
                None,
                Some(patch_started.elapsed()),
                &["ooxml-patch"],
                Some("OOXML Patch"),
                Some("ooxml_patch_error"),
            );
            return Err(error).with_context(|| {
                format!(
                    "preserve Excel error values in comment summary {}",
                    path.display()
                )
            });
        }
        emitter.emit(
            "ooxml_error_patch",
            "succeeded",
            "Excel 错误值已保留",
            &progress,
            None,
            Some(patch_started.elapsed()),
            &["ooxml-patch"],
            Some("OOXML Patch"),
            None,
        );
    }

    progress.processed_rows = total_rows;
    let write_elapsed = write_started.elapsed();
    let result = SummaryResult {
        saved: true,
        rows: total_rows,
        files: files_hit,
        path: Some(path),
        execution: Some(SummaryExecution {
            reader_engine: Some(if unknown_error_token_cells_normalized > 0 {
                "calamine + OOXML error-token normalization"
            } else {
                "calamine"
            }),
            writer_engine: Some(if error_cells.is_empty() {
                "rust_xlsxwriter"
            } else {
                "rust_xlsxwriter + OOXML Patch"
            }),
            read_elapsed_ms: read_elapsed.as_millis(),
            write_elapsed_ms: write_elapsed.as_millis(),
            total_elapsed_ms: started.elapsed().as_millis(),
            ooxml_error_cells_patched: error_cells.len(),
            unknown_error_token_cells_normalized,
        }),
    };
    emitter.emit(
        "run",
        "succeeded",
        format!(
            "按批注汇总完成：{} 个工作簿，{} 行",
            result.files, result.rows
        ),
        &progress,
        None,
        Some(started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );
    Ok(result)
}

fn extract_named_validation_regions_inner(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
    execution: crate::aspose_integration::ValidationExecution,
    callback: Option<&mut dyn FnMut(SummaryRunEvent)>,
) -> Result<NamedValidationExtractResult> {
    let started = Instant::now();
    let mut emitter = SummaryProgressEmitter {
        started,
        sequence: 0,
        callback,
    };
    let mut progress = SummaryProgress {
        total_inputs: sources.len(),
        total_files: sources
            .iter()
            .filter(|path| named_validation_source_supported(path) && path.is_file())
            .count(),
        ..SummaryProgress::default()
    };
    emitter.emit(
        "run",
        "started",
        format!("开始按模板校验区域提取校验：{} 个输入", sources.len()),
        &progress,
        None,
        None,
        &["pytools-core"],
        None,
        None,
    );

    let template_started = Instant::now();
    let template_name = template_path
        .file_name()
        .unwrap_or_default()
        .to_string_lossy()
        .into_owned();
    emitter.emit(
        "template_read",
        "started",
        format!("正在读取校验区域模板「{template_name}」"),
        &progress,
        Some(template_path),
        None,
        &["pytools-core", "excel-reader"],
        None,
        None,
    );
    if !is_xlsx_or_xlsm(template_path) {
        let error = anyhow::anyhow!("校验区域模板必须是 .xlsx 或 .xlsm 文件");
        emitter.emit(
            "template_validation",
            "failed",
            error.to_string(),
            &progress,
            Some(template_path),
            Some(template_started.elapsed()),
            &["pytools-core"],
            None,
            Some("template_format_unsupported"),
        );
        return Err(error);
    }
    if !template_path.is_file() {
        let error = anyhow::anyhow!("校验区域模板文件不存在或不可访问：{template_name}");
        emitter.emit(
            "template_read",
            "failed",
            error.to_string(),
            &progress,
            Some(template_path),
            Some(template_started.elapsed()),
            &["pytools-core"],
            None,
            Some("template_file_missing"),
        );
        return Err(error);
    }
    let template = match read_workbook(template_path) {
        Ok(template) => template,
        Err(error) => {
            let cause = error
                .root_cause()
                .to_string()
                .replace(&template_path.display().to_string(), &template_name);
            emitter.emit(
                "template_read",
                "failed",
                format!("读取校验区域模板「{template_name}」失败：{cause}"),
                &progress,
                Some(template_path),
                Some(template_started.elapsed()),
                &["pytools-core", "excel-reader", "calamine"],
                Some("calamine"),
                Some("template_read_error"),
            );
            return Err(error).with_context(|| format!("读取校验区域模板「{template_name}」"));
        }
    };
    let definitions = match read_defined_names(template_path) {
        Ok(definitions) => definitions,
        Err(error) => {
            let cause = error
                .root_cause()
                .to_string()
                .replace(&template_path.display().to_string(), &template_name);
            emitter.emit(
                "template_read",
                "failed",
                format!("读取校验区域模板「{template_name}」的定义名称失败：{cause}"),
                &progress,
                Some(template_path),
                Some(template_started.elapsed()),
                &["pytools-core", "namespace-aware OOXML supplement"],
                Some("namespace-aware OOXML supplement"),
                Some("template_defined_names_read_error"),
            );
            return Err(error)
                .with_context(|| format!("读取校验区域模板「{template_name}」的定义名称"));
        }
    };
    let validation_specs = match build_named_validation_sheet_specs(&template.sheets, &definitions)
    {
        Ok(specs) => specs,
        Err(error) => {
            let cause = error.root_cause().to_string();
            emitter.emit(
                "template_validation",
                "failed",
                format!("校验区域模板「{template_name}」配置无效：{cause}"),
                &progress,
                Some(template_path),
                Some(template_started.elapsed()),
                &["pytools-core"],
                None,
                Some("template_validation_config_invalid"),
            );
            return Err(error).context("解析校验区域模板");
        }
    };
    if validation_specs.is_empty() {
        let error = anyhow::anyhow!("校验区域模板「{template_name}」没有配置任何校验区域");
        emitter.emit(
            "template_validation",
            "failed",
            error.to_string(),
            &progress,
            Some(template_path),
            Some(template_started.elapsed()),
            &["pytools-core"],
            None,
            Some("template_validation_region_missing"),
        );
        return Err(error);
    }
    let template_sheets = template
        .sheets
        .iter()
        .map(|sheet| (sheet.name.clone(), sheet))
        .collect::<BTreeMap<_, _>>();
    let audit_fallbacks = validation_specs
        .iter()
        .filter(|spec| spec.template_sheet == "兜底模板")
        .cloned()
        .collect::<Vec<_>>();
    let direct_validation_specs = validation_specs
        .iter()
        .filter(|spec| spec.template_sheet != "兜底模板")
        .cloned()
        .collect::<Vec<_>>();
    let configured_regions = validation_specs
        .iter()
        .flat_map(|spec| {
            spec.validation_regions.iter().map(move |bounds| {
                (
                    spec.template_sheet.to_lowercase(),
                    named_region_address(*bounds),
                )
            })
        })
        .collect::<BTreeSet<_>>()
        .len();
    anyhow::ensure!(
        configured_regions > 0,
        "模板没有配置校验区域或校验区域未能匹配模板工作表"
    );
    emitter.emit(
        "template_read",
        "succeeded",
        format!(
            "校验区域模板读取完成：配置校验区域 {configured_regions} 个；计算将在临时副本上进行"
        ),
        &progress,
        Some(template_path),
        Some(template_started.elapsed()),
        &[
            "pytools-core",
            "excel-reader",
            "namespace-aware OOXML supplement",
        ],
        Some("calamine + namespace-aware OOXML supplement"),
        None,
    );

    let mut runtime = ConversionRuntime::default();
    runtime.set_validation_execution(execution.clone());
    let mut output_rows = Vec::<NamedValidationOutputRow>::new();
    let mut skipped_sources = Vec::new();
    let mut files_seen = 0usize;
    let mut files_processed = 0usize;
    let mut read_elapsed = Duration::ZERO;
    let mut normalized_cells = 0usize;
    // 组级批量编排：循环内只准备副本（复制模板校验公式），计算推迟到循环后
    // 用 rayon 并行跑 betteroffice，只把拒绝项交给平台引擎。
    let mut pending_calculations = Vec::<PendingValidationCalculation>::new();
    // 引擎名在重算返回后才最终确定；此处只保留平台默认作为占位与日志前缀。
    let platform_default_engine =
        if runtime.validation_prefers_aspose_rust(runtime.validation_bo_config().enabled) {
            "ASPOSE RUST → BetterOffice"
        } else if execution.mode == crate::aspose_integration::ValidationCalcMode::Auto {
            named_validation_calculation_engine()
        } else {
            execution.mode.label()
        };
    for (input_index, source) in sources.iter().enumerate() {
        progress.current_input_index = Some(input_index + 1);
        progress.current_sheet = None;
        if !named_validation_source_supported(source) || !source.is_file() {
            let file_name = source
                .file_name()
                .unwrap_or_default()
                .to_string_lossy()
                .into_owned();
            let reason = if named_validation_source_supported(source) {
                "输入文件不存在".to_owned()
            } else if cfg!(target_os = "linux") && is_legacy_xls(source) {
                "Linux 1-5 校验需要 XLSX/XLSM；请先用 4-4 的自动路由或 ASPOSE RUST 转换".to_owned()
            } else {
                let ext = source
                    .extension()
                    .and_then(|ext| ext.to_str())
                    .map(|ext| format!(".{ext}"))
                    .unwrap_or_else(|| "（无扩展名）".to_owned());
                if cfg!(target_os = "linux") {
                    format!("输入格式 {ext} 不受支持；本功能支持 .xlsx、.xlsm")
                } else {
                    format!("输入格式 {ext} 不受支持；本功能支持 .xls、.xlsx、.xlsm")
                }
            };
            skipped_sources.push(NamedRangeSourceSkip {
                file_name: file_name.clone(),
                sheet_name: None,
                reason: reason.clone(),
            });
            emitter.emit(
                "input_filter",
                "skipped",
                format!("跳过源文件「{file_name}」：{reason}"),
                &progress,
                Some(source),
                None,
                &["pytools-core"],
                None,
                Some("input_unsupported"),
            );
            continue;
        }

        files_seen += 1;
        progress.current_file = Some(files_seen);
        let file_name = source
            .file_name()
            .unwrap_or_default()
            .to_string_lossy()
            .into_owned();
        let legacy_xls = source
            .extension()
            .and_then(|ext| ext.to_str())
            .is_some_and(|ext| ext.eq_ignore_ascii_case("xls"));
        let reader_engine = if legacy_xls {
            "calamine (.xls)"
        } else {
            "calamine + OOXML"
        };
        let source_started = Instant::now();
        emitter.emit(
            "source_read",
            "started",
            format!("正在读取源工作簿 [{files_seen}/{}]", progress.total_files),
            &progress,
            Some(source),
            None,
            &["pytools-core", "excel-reader", "calamine"],
            Some(reader_engine),
            None,
        );
        let read_result = match read_workbook_with_unknown_error_tokens_as_text(source) {
            Ok(read) => read,
            Err(error) => {
                progress.failed_files += 1;
                let cause = error
                    .root_cause()
                    .to_string()
                    .replace(&source.display().to_string(), &file_name);
                emitter.emit(
                    "source_read",
                    "failed",
                    format!("读取源工作簿「{file_name}」失败：{cause}"),
                    &progress,
                    Some(source),
                    Some(source_started.elapsed()),
                    &["pytools-core", "excel-reader", "calamine"],
                    Some(if legacy_xls {
                        "calamine (.xls)"
                    } else {
                        "calamine"
                    }),
                    Some("source_read_error"),
                );
                return Err(error).with_context(|| format!("读取校验源工作簿「{file_name}」"));
            }
        };
        let mut source_dump = read_result.workbook;
        if excel_reader::uses_1904_date_system(source)? {
            shift_datetime_serials_to_1900_epoch(&mut source_dump);
        }
        if read_result.compatibility_normalization_used {
            normalized_cells += read_result.normalized_cell_count;
        }
        read_elapsed += source_started.elapsed();
        progress.processed_files += 1;
        emitter.emit(
            "source_read",
            "succeeded",
            "源工作簿读取完成",
            &progress,
            Some(source),
            Some(source_started.elapsed()),
            &["pytools-core", "excel-reader", "calamine"],
            Some(reader_engine),
            None,
        );

        let route_started = Instant::now();
        let mut file_requests = Vec::<NamedValidationRegionRequest>::new();
        let mut file_routes = BTreeMap::<String, (String, String)>::new();
        let mut skipped_sheet_reasons = BTreeMap::<String, BTreeSet<String>>::new();
        for source_sheet in &source_dump.sheets {
            progress.current_sheet = Some(source_sheet.name.clone());
            progress.sheets_discovered += 1;
            progress.sheets_attempted += 1;
            let direct_spec = direct_validation_specs.iter().find(|spec| {
                named_direct_template_matches(&spec.template_sheet, &source_sheet.name)
            });
            let fallback_spec = audit_fallbacks.first();
            let mut routes = Vec::<(&NamedValidationSheetSpec, bool)>::new();
            if let Some(spec) = direct_spec {
                routes.push((spec, false));
            }
            if let Some(spec) = fallback_spec {
                routes.push((spec, true));
            }
            if routes.is_empty() {
                let reason = "未找到同名模板工作表，也未配置可用兜底模板";
                skipped_sheet_reasons
                    .entry(source_sheet.name.clone())
                    .or_default()
                    .insert(reason.to_owned());
                progress.sheets_skipped += 1;
                emitter.emit(
                    "validation_route",
                    "skipped",
                    format!("未提取：{reason}"),
                    &progress,
                    Some(source),
                    Some(route_started.elapsed()),
                    &["pytools-core"],
                    None,
                    Some("validation_route_skipped"),
                );
                continue;
            }

            let mut route_checks = BTreeMap::<(String, bool), Option<String>>::new();
            for (spec, is_fallback) in &routes {
                let key = (spec.template_sheet.clone(), *is_fallback);
                if route_checks.contains_key(&key) {
                    continue;
                }
                let Some(template_sheet) = template_sheets.get(&spec.template_sheet) else {
                    progress.failed_files += 1;
                    let error =
                        anyhow::anyhow!("校验区域模板缺少工作表「{}」", spec.template_sheet);
                    emitter.emit(
                        "validation_route",
                        "failed",
                        error.to_string(),
                        &progress,
                        Some(source),
                        Some(route_started.elapsed()),
                        &["pytools-core"],
                        None,
                        Some("template_sheet_missing"),
                    );
                    return Err(error);
                };
                let check =
                    match named_validation_structure_check(spec, template_sheet, source_sheet) {
                        Ok(check) => check,
                        Err(error) => {
                            progress.failed_files += 1;
                            let cause = error.root_cause().to_string();
                            emitter.emit(
                                "validation_route",
                                "failed",
                                format!(
                                    "校验「{file_name}」工作表「{}」的表结构区域失败：{cause}",
                                    source_sheet.name
                                ),
                                &progress,
                                Some(source),
                                Some(route_started.elapsed()),
                                &["pytools-core", "calamine"],
                                Some("calamine"),
                                Some("structure_preflight_error"),
                            );
                            return Err(error).with_context(|| {
                                format!(
                                    "校验「{file_name}」工作表「{}」的表结构区域",
                                    source_sheet.name
                                )
                            });
                        }
                    };
                route_checks.insert(key, check);
            }
            let direct_passed = direct_spec.is_some_and(|spec| {
                route_checks
                    .get(&(spec.template_sheet.clone(), false))
                    .is_some_and(Option::is_none)
            });
            let mut route_failures = BTreeSet::new();
            let mut matched_regions = 0usize;
            for (spec, is_fallback) in &routes {
                if *is_fallback && direct_passed {
                    continue;
                }
                if let Some(Some(reason)) =
                    route_checks.get(&(spec.template_sheet.clone(), *is_fallback))
                {
                    route_failures.insert(format!("模板「{}」：{reason}", spec.template_sheet));
                    continue;
                }
                if !spec.validation_regions.is_empty() {
                    let route = named_validation_route_kind(*is_fallback);
                    file_routes.insert(
                        source_sheet.name.clone(),
                        (route.to_owned(), spec.template_sheet.clone()),
                    );
                }
                for bounds in &spec.validation_regions {
                    let request = NamedValidationRegionRequest {
                        template_sheet: spec.template_sheet.clone(),
                        source_sheet: source_sheet.name.clone(),
                        address: named_region_address(*bounds),
                    };
                    if !file_requests.iter().any(|existing| {
                        existing.template_sheet == request.template_sheet
                            && existing.source_sheet == request.source_sheet
                            && existing.address == request.address
                    }) {
                        file_requests.push(request);
                        matched_regions += 1;
                    }
                }
            }
            if matched_regions > 0 {
                progress.sheets_succeeded += 1;
                progress.processed_sheets += 1;
                emitter.emit(
                    "validation_route",
                    "succeeded",
                    format!(
                        "源工作表「{}」已通过路由和表结构校验，匹配校验区域 {matched_regions} 个",
                        source_sheet.name
                    ),
                    &progress,
                    Some(source),
                    Some(route_started.elapsed()),
                    &["pytools-core", "calamine"],
                    Some("calamine"),
                    None,
                );
            } else {
                progress.sheets_skipped += 1;
                let reason = if route_failures.is_empty() {
                    "路由通过，但模板未配置校验区域".to_owned()
                } else {
                    route_failures.into_iter().collect::<Vec<_>>().join("；")
                };
                skipped_sheet_reasons
                    .entry(source_sheet.name.clone())
                    .or_default()
                    .insert(reason.clone());
                emitter.emit(
                    "validation_route",
                    "skipped",
                    format!("未提取工作表「{}」：{reason}", source_sheet.name),
                    &progress,
                    Some(source),
                    Some(route_started.elapsed()),
                    &["pytools-core", "calamine"],
                    Some("calamine"),
                    Some("validation_route_skipped"),
                );
            }
        }
        for (sheet_name, reasons) in &skipped_sheet_reasons {
            skipped_sources.push(NamedRangeSourceSkip {
                file_name: file_name.clone(),
                sheet_name: Some(sheet_name.clone()),
                reason: reasons.iter().cloned().collect::<Vec<_>>().join("；"),
            });
        }
        if file_requests.is_empty() {
            let reason = if skipped_sheet_reasons.is_empty() {
                "工作簿中没有匹配模板的工作表".to_owned()
            } else {
                skipped_sheet_reasons
                    .iter()
                    .map(|(sheet, reasons)| {
                        format!(
                            "{sheet}：{}",
                            reasons.iter().cloned().collect::<Vec<_>>().join("；")
                        )
                    })
                    .collect::<Vec<_>>()
                    .join("；")
            };
            emitter.emit(
                "source_validation",
                "skipped",
                format!("跳过源工作簿「{file_name}」：没有可重算的校验区域；{reason}"),
                &progress,
                Some(source),
                Some(route_started.elapsed()),
                &["pytools-core"],
                None,
                Some("validation_regions_not_routed"),
            );
            continue;
        }

        let validation_started = Instant::now();
        let routed_sheets = file_requests
            .iter()
            .map(|region| region.source_sheet.clone())
            .collect::<BTreeSet<_>>()
            .into_iter()
            .collect::<Vec<_>>();
        emitter.emit("validation_copy", "started",
            format!("正在为「{file_name}」创建校验副本（保留在「副本」文件夹）；计算引擎仅处理副本，原文件不变"),
            &progress, Some(source), None, &["pytools-core"], None, None);
        let mut source_copy_created = false;
        let calculation = (|runtime: &mut ConversionRuntime| -> Result<_> {
            // 校验副本保留在输出目录的“副本/”下（用户要求）：便于事后
            // 核对公式重算时实际读取的数据；同名副本按序号追加。
            let retained_dir = output_dir.join("副本");
            fs::create_dir_all(&retained_dir)
                .with_context(|| format!("创建副本目录失败：{}", retained_dir.display()))?;
            // The template formulas are copied into this working copy over
            // OOXML, which needs an OOXML package. Legacy `.xls` sources are
            // BIFF, so the copy is converted first - the same route 4-4 uses.
            let needs_conversion = !source
                .extension()
                .and_then(|extension| extension.to_str())
                .is_some_and(|extension| {
                    extension.eq_ignore_ascii_case("xlsx") || extension.eq_ignore_ascii_case("xlsm")
                });
            let copy_name = source.file_name().context("源工作簿路径缺少文件名")?;
            let mut source_copy = if needs_conversion {
                let stem = source
                    .file_stem()
                    .map(|stem| stem.to_string_lossy().into_owned())
                    .unwrap_or_else(|| "copy".to_owned());
                retained_dir.join(format!("{stem}.xlsx"))
            } else {
                retained_dir.join(copy_name)
            };
            let copy_extension = source_copy
                .extension()
                .and_then(|ext| ext.to_str())
                .unwrap_or("xlsx")
                .to_owned();
            let mut copy_index = 1;
            while source_copy.exists() {
                let stem = source_copy
                    .file_stem()
                    .map(|stem| stem.to_string_lossy().into_owned())
                    .unwrap_or_else(|| "copy".to_owned());
                source_copy = retained_dir.join(format!("{stem}_{copy_index}.{copy_extension}"));
                copy_index += 1;
            }
            if needs_conversion {
                let conversion_started = Instant::now();
                emitter.emit(
                    "validation_conversion",
                    "started",
                    format!(
                        "源工作簿为旧版格式，正在转换为可复算的 .xlsx 副本；\
                         若已用 4-4 转换过该文件，直接选择 .xlsx 源可跳过这一步"
                    ),
                    &progress,
                    Some(source),
                    None,
                    &["pytools-core", "pywin32", "Excel/WPS COM"],
                    Some("pywin32 Excel/WPS COM"),
                    None,
                );
                crate::conversion::convert_one_with_runtime(
                    source,
                    &source_copy,
                    "xlsx",
                    "auto",
                    runtime,
                )
                .with_context(|| format!("把「{file_name}」转换为可复算的 .xlsx 副本失败"))?;
                emitter.emit(
                    "validation_conversion",
                    "succeeded",
                    format!(
                        "已转换为 .xlsx 副本，耗时 {} ms",
                        conversion_started.elapsed().as_millis()
                    ),
                    &progress,
                    Some(source),
                    Some(conversion_started.elapsed()),
                    &["pytools-core", "pywin32", "Excel/WPS COM"],
                    Some("pywin32 Excel/WPS COM"),
                    None,
                );
            } else {
                fs::copy(source, &source_copy)
                    .with_context(|| format!("创建校验副本失败：{file_name}"))?;
            }
            source_copy_created = true;
            emitter.emit(
                "validation_copy",
                "succeeded",
                format!(
                    "校验副本已生成并保留：「{}」；原件未修改",
                    source_copy.display()
                ),
                &progress,
                Some(source),
                None,
                &["pytools-core"],
                None,
                None,
            );
            emitter.emit(
                "validation_calculation",
                "started",
                format!(
                    "正在通过 {platform_default_engine} 路由重算「{file_name}」的校验区域（{} 个区域）；最终引擎见完成事件",
                    file_requests.len()
                ),
                &progress,
                Some(source),
                None,
                &["pytools-core"],
                Some(platform_default_engine),
                None,
            );
            let prepared = ConversionRuntime::prepare_named_validation_copy(
                template_path,
                &source_copy,
                &file_requests,
            )?;
            Ok::<_, anyhow::Error>((source_copy, prepared))
        })(&mut runtime);
        let (source_copy, prepared) = match calculation {
            Ok(prepared_pair) => prepared_pair,
            Err(error) => {
                progress.failed_files += 1;
                let cause = error.root_cause().to_string();
                if source_copy_created {
                    emitter.emit(
                        "validation_calculation",
                        "failed",
                        format!(
                            "公式重算校验区域失败：「{file_name}」/「{}」；原因：{cause}",
                            routed_sheets.join("、")
                        ),
                        &progress,
                        Some(source),
                        Some(validation_started.elapsed()),
                        &["pytools-core", "pywin32", "Excel/WPS COM"],
                        Some(platform_default_engine),
                        Some("named_validation_calculation_error"),
                    );
                } else {
                    emitter.emit(
                        "validation_copy",
                        "failed",
                        format!("创建校验副本失败：「{file_name}」；原因：{cause}"),
                        &progress,
                        Some(source),
                        Some(validation_started.elapsed()),
                        &["pytools-core"],
                        None,
                        Some("validation_copy_error"),
                    );
                }
                let context = if source_copy_created {
                    format!("重算「{file_name}」的命名校验区域")
                } else {
                    format!("创建「{file_name}」的校验副本")
                };
                return Err(error).context(context);
            }
        };
        // 计算推迟到循环之后：这里只登记待算副本，由组级批量编排统一处理。
        pending_calculations.push(PendingValidationCalculation {
            input_index,
            source: (*source).clone(),
            file_name: file_name.clone(),
            source_copy,
            regions: file_requests,
            routes: file_routes,
            prepared,
            routed_sheets,
            validation_started,
        });
    }

    // ── 组级批量编排：[1] 全部副本并行跑 betteroffice；[2] 只把拒绝项交给平台引擎 ──
    if !pending_calculations.is_empty() {
        run_pending_validation_calculations(
            &mut runtime,
            template_path,
            &mut pending_calculations,
            &mut emitter,
            &mut progress,
            &mut output_rows,
            &mut files_processed,
            platform_default_engine,
        )?;
    }

    anyhow::ensure!(
        files_processed > 0,
        "没有源工作簿匹配模板校验区域；请检查工作表路由和表结构区域"
    );
    progress.current_input_index = None;
    progress.current_sheet = None;
    let output_started = Instant::now();
    if let Err(error) = fs::create_dir_all(output_dir) {
        emitter.emit(
            "output_prepare",
            "failed",
            format!("创建校验结果输出目录失败：{error}"),
            &progress,
            None,
            Some(output_started.elapsed()),
            &["pytools-core"],
            None,
            Some("output_directory_error"),
        );
        return Err(error)
            .with_context(|| format!("创建校验结果输出目录 {}", output_dir.display()));
    }
    let output_path = unique_output(
        output_dir,
        &format!(
            "{}_按模板校验区域提取校验",
            Local::now().format("%Y%m%d_%H%M%S")
        ),
    )?;
    emitter.emit(
        "output_prepare",
        "succeeded",
        "校验结果输出位置已准备",
        &progress,
        Some(&output_path),
        Some(output_started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );
    let candidate = unique_output(output_dir, ".named-validation-candidate")?;
    let write_started = Instant::now();
    emitter.emit(
        "output_workbook",
        "started",
        "正在生成校验结果工作簿",
        &progress,
        Some(&output_path),
        None,
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    let header_format = Format::new().set_bold();
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("校验结果")?;
    sheet.set_freeze_panes(1, 0)?;
    let headers = [
        "工作簿名",
        "工作表名",
        "路由方式",
        "使用的模板",
        "定位单元格",
        "错误类型",
        "文本1",
        "文本2",
        "文本3",
        "数字1",
        "数字2",
        "数字3",
    ];
    for (column, header) in headers.iter().enumerate() {
        sheet.write_string_with_format(0, column as u16, *header, &header_format)?;
    }
    for (row_index, row) in output_rows.iter().enumerate() {
        let values = [
            &row.workbook,
            &row.worksheet,
            &row.route,
            &row.template,
            &row.address,
            &row.error_type,
            &row.texts[0],
            &row.texts[1],
            &row.texts[2],
            &row.numbers[0],
            &row.numbers[1],
            &row.numbers[2],
        ];
        for (column, value) in values.into_iter().enumerate() {
            sheet.write_string((row_index + 1) as u32, column as u16, value)?;
        }
    }
    sheet.autofilter(0, 0, output_rows.len() as u32, 11)?;
    emitter.emit(
        "output_workbook",
        "succeeded",
        "校验结果工作簿已生成",
        &progress,
        Some(&output_path),
        Some(write_started.elapsed()),
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    emitter.emit(
        "output_save",
        "started",
        "正在校验并保存校验结果工作簿",
        &progress,
        Some(&output_path),
        None,
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    let reserved = OpenOptions::new()
        .write(true)
        .create_new(true)
        .open(&candidate)
        .with_context(|| format!("创建校验结果候选文件失败：{}", candidate.display()))?;
    drop(reserved);
    if let Err(error) = workbook.save(&candidate) {
        let _ = fs::remove_file(&candidate);
        emitter.emit(
            "output_save",
            "failed",
            format!("保存校验结果候选文件失败：{error}"),
            &progress,
            Some(&output_path),
            Some(write_started.elapsed()),
            &["pytools-core", "excel-writer"],
            Some("rust_xlsxwriter"),
            Some("output_save_error"),
        );
        return Err(error).with_context(|| format!("保存校验结果候选文件 {}", candidate.display()));
    }
    let publish = (|| -> Result<()> {
        crate::result_validation::check_saved_sheets(&["校验结果".to_owned()], &candidate)?;
        crate::file_commit::create_target_from_candidate(&candidate, &output_path)
            .context("发布校验结果工作簿失败")?;
        Ok(())
    })();
    if let Err(error) = publish {
        let error = error.context(format!("已保存候选保留在 {}", candidate.display()));
        emitter.emit(
            "output_save",
            "failed",
            format!("校验结果候选校验或发布失败：{error:#}"),
            &progress,
            Some(&output_path),
            Some(write_started.elapsed()),
            &["pytools-core", "excel-reader"],
            Some("calamine"),
            Some("output_save_error"),
        );
        return Err(error);
    }
    let _ = fs::remove_file(&candidate);
    emitter.emit(
        "output_save",
        "succeeded",
        "校验结果工作簿已保存",
        &progress,
        Some(&output_path),
        Some(write_started.elapsed()),
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    let result = NamedValidationExtractResult {
        saved: true,
        rows: output_rows.len(),
        files: files_processed,
        skipped_sources,
        path: Some(output_path.clone()),
        execution: Some(SummaryExecution {
            reader_engine: Some("calamine + namespace-aware OOXML supplement"),
            writer_engine: Some("rust_xlsxwriter"),
            read_elapsed_ms: read_elapsed.as_millis(),
            write_elapsed_ms: write_started.elapsed().as_millis(),
            total_elapsed_ms: started.elapsed().as_millis(),
            ooxml_error_cells_patched: 0,
            unknown_error_token_cells_normalized: normalized_cells,
        }),
    };
    let calculation_engine = named_validation_calculation_engine();
    let mut run_components = vec!["pytools-core", calculation_engine, "rust_xlsxwriter"];
    if cfg!(windows) {
        run_components.push("pywin32");
    }
    let summary_engine = format!("{calculation_engine} + rust_xlsxwriter");
    emitter.emit(
        "run",
        "succeeded",
        format!(
            "按模板校验区域提取校验完成：{} 个工作簿，命中结果 {} 条，跳过 {} 个工作表项",
            result.files,
            result.rows,
            result.skipped_sources.len()
        ),
        &progress,
        Some(&output_path),
        Some(started.elapsed()),
        &run_components,
        Some(&summary_engine),
        None,
    );
    Ok(result)
}

fn summarize_by_named_ranges_inner(
    template_path: &Path,
    sources: &[PathBuf],
    output_dir: &Path,
    callback: Option<&mut dyn FnMut(SummaryRunEvent)>,
) -> Result<NamedRangeSummaryResult> {
    let started = Instant::now();
    let mut emitter = SummaryProgressEmitter {
        started,
        sequence: 0,
        callback,
    };
    let mut progress = SummaryProgress {
        total_inputs: sources.len(),
        total_files: sources
            .iter()
            .filter(|path| named_range_source_supported(path) && path.is_file())
            .count(),
        ..SummaryProgress::default()
    };
    emitter.emit(
        "run",
        "started",
        format!("开始按模板命名区域汇总：{} 个输入", sources.len()),
        &progress,
        None,
        None,
        &["pytools-core"],
        None,
        None,
    );

    let template_started = Instant::now();
    emitter.emit(
        "template_read",
        "started",
        "正在读取命名区域模板和定义名称",
        &progress,
        Some(template_path),
        None,
        &[
            "pytools-core",
            "excel-reader",
            "calamine",
            "namespace-aware OOXML supplement",
        ],
        Some("calamine + namespace-aware OOXML supplement"),
        None,
    );
    if !is_xlsx_or_xlsm(template_path) {
        emitter.emit(
            "template_read",
            "failed",
            "命名区域模板只支持 XLSX/XLSM",
            &progress,
            Some(template_path),
            Some(template_started.elapsed()),
            &["pytools-core"],
            None,
            Some("template_format_error"),
        );
        anyhow::bail!("named-range summary template must be .xlsx or .xlsm");
    }
    if !template_path.is_file() {
        let error = anyhow::anyhow!("模板文件不存在或不可访问");
        emitter.emit(
            "template_read",
            "failed",
            "读取命名区域模板失败：模板文件不存在或不可访问",
            &progress,
            Some(template_path),
            Some(template_started.elapsed()),
            &["pytools-core"],
            None,
            Some("template_file_missing"),
        );
        return Err(error)
            .with_context(|| format!("read named-range template {}", template_path.display()));
    }
    let template = match read_workbook(template_path) {
        Ok(template) => template,
        Err(error) => {
            let cause = error.root_cause().to_string();
            emitter.emit(
                "template_read",
                "failed",
                format!("Calamine 读取命名区域模板失败：{cause}"),
                &progress,
                Some(template_path),
                Some(template_started.elapsed()),
                &["pytools-core", "excel-reader", "calamine"],
                Some("calamine"),
                Some("template_workbook_read_error"),
            );
            return Err(error)
                .with_context(|| format!("read named-range template {}", template_path.display()));
        }
    };
    let definitions = match read_defined_names(template_path) {
        Ok(definitions) => definitions,
        Err(error) => {
            let cause = error.root_cause().to_string();
            emitter.emit(
                "template_read",
                "failed",
                format!("读取模板定义名称失败：{cause}"),
                &progress,
                Some(template_path),
                Some(template_started.elapsed()),
                &[
                    "pytools-core",
                    "excel-reader",
                    "namespace-aware OOXML supplement",
                ],
                Some("namespace-aware OOXML supplement"),
                Some("template_defined_names_read_error"),
            );
            return Err(error)
                .with_context(|| format!("read defined names from {}", template_path.display()));
        }
    };
    let (mut sheet_specs, skipped_template_sheets) =
        match build_named_sheet_specs(&template.sheets, &definitions) {
            Ok(specs) => specs,
            Err(error) => {
                let cause = error.root_cause().to_string();
                emitter.emit(
                    "template_validation",
                    "failed",
                    format!("模板命名区域配置校验失败：{cause}"),
                    &progress,
                    Some(template_path),
                    Some(template_started.elapsed()),
                    &["pytools-core", "excel-reader"],
                    Some("calamine + namespace-aware OOXML supplement"),
                    Some("template_named_region_invalid"),
                );
                return Err(error).context("parse named-range summary template");
            }
        };
    if sheet_specs.is_empty() {
        let error =
            anyhow::anyhow!("模板中没有可用命名区域；请配置表头区域和固定行或任意行汇总区域");
        emitter.emit(
            "template_validation",
            "failed",
            error.to_string(),
            &progress,
            Some(template_path),
            Some(template_started.elapsed()),
            &["pytools-core", "excel-reader"],
            Some("namespace-aware OOXML supplement"),
            Some("template_named_region_missing"),
        );
        return Err(error);
    }
    let template_spec_names = sheet_specs
        .iter()
        .map(|spec| spec.template_sheet.clone())
        .collect::<BTreeSet<_>>();
    let template_sheets = template_spec_names
        .iter()
        .filter_map(|name| template.sheets.iter().find(|sheet| &sheet.name == name))
        .map(|sheet| (sheet.name.clone(), sheet))
        .collect::<BTreeMap<_, _>>();
    let audit_fallbacks = sheet_specs
        .iter()
        .filter(|spec| spec.template_sheet == "兜底模板")
        .cloned()
        .collect::<Vec<_>>();
    if !audit_fallbacks.is_empty() {
        let header_count = definitions
            .iter()
            .filter(|definition| {
                matches!(
                    parse_named_region_name(&definition.name),
                    Ok(Some((NamedRegionKind::Header, _)))
                )
            })
            .flat_map(|definition| &definition.areas)
            .filter(|area| area.sheet_name == "兜底模板")
            .map(|area| area.reference.replace('$', "").to_ascii_uppercase())
            .collect::<BTreeSet<_>>()
            .len();
        anyhow::ensure!(
            header_count == 1 && audit_fallbacks.iter().all(|spec| spec.groups.len() == 1),
            "兜底模板须配置一个表头区域，每种汇总方式最多配置一个汇总区域"
        );
        sheet_specs.retain(|spec| spec.template_sheet != "兜底模板");
    }
    let skipped_template_message = if skipped_template_sheets.is_empty() {
        String::new()
    } else {
        format!(
            "；跳过未配置表头区域的工作表：{}",
            skipped_template_sheets.join("、")
        )
    };
    emitter.emit(
        "template_read",
        "succeeded",
        format!(
            "命名区域模板读取完成：{} 个汇总工作表、{} 个定义名称{}",
            sheet_specs.len(),
            definitions.len(),
            skipped_template_message
        ),
        &progress,
        Some(template_path),
        Some(template_started.elapsed()),
        &[
            "pytools-core",
            "excel-reader",
            "calamine",
            "namespace-aware OOXML supplement",
        ],
        Some("calamine + namespace-aware OOXML supplement"),
        None,
    );

    let mut skipped_sources = Vec::new();
    let mut files_hit = 0usize;
    let mut total_rows = 0usize;
    let mut read_elapsed = template_started.elapsed();
    let mut unknown_error_token_cells_normalized = 0usize;
    for (input_index, source) in sources.iter().enumerate() {
        progress.current_input_index = Some(input_index + 1);
        progress.current_sheet = None;
        if !named_range_source_supported(source) || !source.is_file() {
            let file_name = source
                .file_name()
                .unwrap_or_default()
                .to_string_lossy()
                .into_owned();
            let reason = if named_range_source_supported(source) {
                "输入文件不存在".to_owned()
            } else {
                let extension = source
                    .extension()
                    .and_then(|extension| extension.to_str())
                    .map(|extension| format!(".{extension}"))
                    .unwrap_or_else(|| "（无扩展名）".to_owned());
                format!("输入格式 {extension} 不受支持；本功能支持 .xls、.xlsx、.xlsm")
            };
            skipped_sources.push(NamedRangeSourceSkip {
                file_name: file_name.clone(),
                sheet_name: None,
                reason: reason.clone(),
            });
            emitter.emit(
                "input_filter",
                "skipped",
                format!(
                    "跳过源文件「{file_name}」：{reason} [{}/{}]",
                    input_index + 1,
                    sources.len()
                ),
                &progress,
                Some(source),
                None,
                &["pytools-core"],
                None,
                None,
            );
            continue;
        }

        let source_file_name = source
            .file_name()
            .unwrap_or_default()
            .to_string_lossy()
            .into_owned();
        let source_is_legacy_xls = source
            .extension()
            .and_then(|extension| extension.to_str())
            .is_some_and(|extension| extension.eq_ignore_ascii_case("xls"));
        let source_read_components: &[&str] = if source_is_legacy_xls {
            &["pytools-core", "excel-reader", "calamine (.xls)"]
        } else {
            &[
                "pytools-core",
                "excel-reader",
                "calamine",
                "namespace-aware OOXML supplement",
            ]
        };
        let source_read_engine = if source_is_legacy_xls {
            "calamine (.xls)"
        } else {
            "calamine + namespace-aware OOXML supplement"
        };
        let current_file = files_hit + progress.failed_files + 1;
        progress.current_file = Some(current_file);
        let source_started = Instant::now();
        emitter.emit(
            "source_read",
            "started",
            format!("正在读取源工作簿 [{current_file}/{}]", progress.total_files),
            &progress,
            Some(source),
            None,
            source_read_components,
            Some(source_read_engine),
            None,
        );
        let read_result = match read_workbook_with_unknown_error_tokens_as_text(source) {
            Ok(result) => result,
            Err(error) => {
                progress.failed_files += 1;
                let source_path_display = source.display().to_string();
                let read_error = error.root_cause().to_string();
                let read_error = read_error.replace(&source_path_display, &source_file_name);
                emitter.emit(
                    "source_read",
                    "failed",
                    format!(
                        "Calamine 读取源工作簿失败：「{source_file_name}」；原因：{read_error}"
                    ),
                    &progress,
                    Some(source),
                    Some(source_started.elapsed()),
                    source_read_components,
                    Some(if source_is_legacy_xls {
                        "calamine (.xls)"
                    } else {
                        "calamine"
                    }),
                    Some("source_read_error"),
                );
                return Err(error)
                    .with_context(|| format!("read named-range source {}", source.display()));
            }
        };
        let mut dump = read_result.workbook;
        if excel_reader::uses_1904_date_system(source)? {
            shift_datetime_serials_to_1900_epoch(&mut dump);
        }
        if read_result.compatibility_normalization_used {
            unknown_error_token_cells_normalized += read_result.normalized_cell_count;
        }
        read_elapsed += source_started.elapsed();
        files_hit += 1;
        progress.processed_files = files_hit;
        emitter.emit(
            "source_read",
            "succeeded",
            "源工作簿读取完成",
            &progress,
            Some(source),
            Some(source_started.elapsed()),
            source_read_components,
            Some(if read_result.compatibility_normalization_used {
                "calamine + OOXML error-token normalization"
            } else {
                source_read_engine
            }),
            None,
        );

        let extract_started = Instant::now();
        let mut skipped_sheet_reasons = BTreeMap::<String, BTreeSet<String>>::new();
        let mut validation_group_count = 0usize;
        let mut validation_group_passed = 0usize;
        let mut rows_for_file: BTreeMap<(NamedSummaryMode, String), Vec<NamedSummaryRow>> =
            BTreeMap::new();
        let mut pending_fallback_specs =
            BTreeMap::<(NamedSummaryMode, String), NamedSheetSpec>::new();
        for source_sheet in &dump.sheets {
            progress.current_sheet = Some(source_sheet.name.clone());
            progress.sheets_discovered += 1;
            progress.sheets_attempted += 1;
            let direct_specs = sheet_specs
                .iter()
                .filter(|spec| {
                    !spec.fallback_output
                        && named_direct_template_matches(&spec.template_sheet, &source_sheet.name)
                })
                .map(route_only_clone)
                .collect::<Vec<_>>();
            let mut specs = direct_specs
                .iter()
                .map(|spec| (route_only_clone(spec), false))
                .collect::<Vec<_>>();
            for fallback in &audit_fallbacks {
                // Check the explicit fallback after a direct route fails too.
                // Selection happens after both routes have been preflighted.
                specs.push((route_only_clone(fallback), true));
            }
            if specs.is_empty() {
                let reason = "未找到同名模板工作表，也未配置可用兜底模板".to_owned();
                skipped_sheet_reasons
                    .entry(source_sheet.name.clone())
                    .or_default()
                    .insert(reason.clone());
                progress.sheets_skipped += 1;
                emitter.emit(
                    "sheet_routing",
                    "skipped",
                    format!("未汇总源工作表「{}」：{reason}", source_sheet.name),
                    &progress,
                    Some(source),
                    Some(extract_started.elapsed()),
                    &["pytools-core"],
                    None,
                    Some("named_template_route_missing"),
                );
                continue;
            }
            // Validate each template route against this source sheet so a
            // mismatch cannot discard unrelated sheets from the workbook.
            // Header regions only produce output labels; structure regions
            // are the only content-based validation here.
            let mut route_checks = BTreeMap::<(String, bool), Option<String>>::new();
            for (spec, is_audit_fallback) in &specs {
                let key = (spec.template_sheet.clone(), *is_audit_fallback);
                if route_checks.contains_key(&key) {
                    continue;
                }
                let route_specs = specs
                    .iter()
                    .filter(|(candidate, candidate_fallback)| {
                        candidate.template_sheet == key.0 && *candidate_fallback == key.1
                    })
                    .map(|(candidate, _)| candidate.clone())
                    .collect::<Vec<_>>();
                let Some(template_sheet) = template_sheets.get(&spec.template_sheet) else {
                    let error = anyhow::anyhow!("模板工作表「{}」不存在", spec.template_sheet);
                    progress.failed_files += 1;
                    emitter.emit(
                        "template_validation",
                        "failed",
                        error.to_string(),
                        &progress,
                        Some(source),
                        Some(extract_started.elapsed()),
                        &["pytools-core"],
                        None,
                        Some("template_sheet_missing"),
                    );
                    return Err(error).with_context(|| {
                        format!(
                            "工作簿 {} 的工作表 {} 无法匹配模板工作表 {}",
                            source.display(),
                            source_sheet.name,
                            spec.template_sheet
                        )
                    });
                };
                let reason =
                    match named_summary_structure_check(&route_specs, template_sheet, source_sheet)
                    {
                        Ok(reason) => reason,
                        Err(error) => {
                            progress.failed_files += 1;
                            let cause = error.root_cause().to_string();
                            emitter.emit(
                                "sheet_validation",
                                "failed",
                                format!(
                                    "模板「{}」的表结构校验执行失败：{cause}",
                                    spec.template_sheet
                                ),
                                &progress,
                                Some(source),
                                Some(extract_started.elapsed()),
                                &["pytools-core", "excel-reader", "calamine"],
                                Some("calamine"),
                                Some("structure_preflight_error"),
                            );
                            return Err(error).with_context(|| {
                                format!(
                                    "检查工作簿 {} 的工作表 {} 与模板 {} 的表结构区域",
                                    source.display(),
                                    source_sheet.name,
                                    spec.template_sheet
                                )
                            });
                        }
                    };
                route_checks.insert(key, reason);
            }
            let direct_passed_modes = direct_specs
                .iter()
                .filter(|spec| {
                    route_checks
                        .get(&(spec.template_sheet.clone(), false))
                        .is_some_and(Option::is_none)
                })
                .map(|spec| spec.mode)
                .collect::<BTreeSet<_>>();
            let fallback_passed_modes = audit_fallbacks
                .iter()
                .filter(|spec| {
                    !direct_passed_modes.contains(&spec.mode)
                        && route_checks
                            .get(&(spec.template_sheet.clone(), true))
                            .is_some_and(Option::is_none)
                })
                .map(|spec| spec.mode)
                .collect::<BTreeSet<_>>();
            let source_sheet_has_valid_route =
                !direct_passed_modes.is_empty() || !fallback_passed_modes.is_empty();
            if !source_sheet_has_valid_route {
                progress.sheets_skipped += 1;
            }

            let mut route_order = route_checks.keys().cloned().collect::<Vec<_>>();
            route_order.sort_by_key(|(_, is_fallback)| *is_fallback);
            for (template_name, is_fallback) in route_order {
                let Some(reason) = route_checks.get(&(template_name.clone(), is_fallback)) else {
                    continue;
                };
                let route_specs = specs
                    .iter()
                    .filter(|(spec, candidate_fallback)| {
                        spec.template_sheet == template_name && *candidate_fallback == is_fallback
                    })
                    .map(|(spec, _)| spec)
                    .collect::<Vec<_>>();
                let route_modes = route_specs
                    .iter()
                    .map(|spec| spec.mode)
                    .collect::<BTreeSet<_>>();
                let is_direct_route = !is_fallback
                    && direct_specs
                        .iter()
                        .any(|spec| spec.template_sheet == template_name);
                let active_modes = route_modes
                    .iter()
                    .filter(|mode| !is_fallback || !direct_passed_modes.contains(mode))
                    .copied()
                    .collect::<Vec<_>>();
                if active_modes.is_empty() {
                    continue;
                }
                validation_group_count += active_modes.len();
                if reason.is_none() {
                    validation_group_passed += active_modes.len();
                    let structure_count = route_specs
                        .iter()
                        .flat_map(|spec| spec.structure.iter().copied())
                        .collect::<BTreeSet<_>>()
                        .len();
                    let route_description = if is_fallback {
                        "兜底模板".to_owned()
                    } else {
                        format!("直接模板「{template_name}」")
                    };
                    let route_message = if structure_count == 0 {
                        format!(
                            "源工作表「{}」已路由至{route_description}；未配置表结构区域，跳过结构校验",
                            source_sheet.name
                        )
                    } else {
                        format!(
                            "源工作表「{}」已路由至{route_description}；表结构校验通过（{structure_count} 个区域）",
                            source_sheet.name
                        )
                    };
                    emitter.emit(
                        "sheet_validation",
                        "succeeded",
                        route_message,
                        &progress,
                        Some(source),
                        Some(extract_started.elapsed()),
                        &["pytools-core", "excel-reader", "calamine"],
                        Some("calamine"),
                        None,
                    );
                    continue;
                }

                let reason = reason.as_deref().unwrap_or_default();
                let mut recovered_modes = Vec::new();
                let mut fallback_available = false;
                for mode in &active_modes {
                    fallback_available |= audit_fallbacks.iter().any(|spec| spec.mode == *mode);
                    if is_direct_route && fallback_passed_modes.contains(mode) {
                        recovered_modes.push(*mode);
                    } else {
                        skipped_sheet_reasons
                            .entry(source_sheet.name.clone())
                            .or_default()
                            .insert(format!("模板 {template_name}：{reason}"));
                    }
                }
                let (status, message) = if is_fallback {
                    (
                        "skipped",
                        format!(
                            "兜底模板的表结构校验未通过，未接收源工作表「{}」：{}；该工作表未汇总",
                            source_sheet.name, reason
                        ),
                    )
                } else if !recovered_modes.is_empty() {
                    (
                        "warning",
                        format!(
                            "源工作表「{}」未通过直接模板「{}」的表结构校验：{}；继续检查兜底模板",
                            source_sheet.name, template_name, reason
                        ),
                    )
                } else if is_direct_route && fallback_available {
                    (
                        "warning",
                        format!(
                            "源工作表「{}」未通过直接模板「{}」的表结构校验：{}；正在检查兜底模板",
                            source_sheet.name, template_name, reason
                        ),
                    )
                } else {
                    (
                        "skipped",
                        format!(
                            "源工作表「{}」未通过模板「{}」的表结构校验：{}；未找到可用兜底路由",
                            source_sheet.name, template_name, reason
                        ),
                    )
                };
                emitter.emit(
                    "sheet_validation",
                    status,
                    message,
                    &progress,
                    Some(source),
                    Some(extract_started.elapsed()),
                    &["pytools-core", "excel-reader", "calamine"],
                    Some("calamine"),
                    (status == "skipped").then_some("source_sheet_structure_mismatch"),
                );
            }
            let mut source_sheet_rows_added = false;
            for (spec, is_audit_fallback) in specs {
                if is_audit_fallback && direct_passed_modes.contains(&spec.mode) {
                    continue;
                }
                if route_checks
                    .get(&(spec.template_sheet.clone(), is_audit_fallback))
                    .is_some_and(|reason| reason.is_some())
                {
                    continue;
                }
                let workbook_name = source
                    .file_stem()
                    .map(|stem| stem.to_string_lossy().into_owned())
                    .unwrap_or_default();
                let placeholder_fields = vec![serde_json::Value::Null; spec.extra_fields.len()];
                let mode_name = match spec.mode {
                    NamedSummaryMode::AnyRows => "任意行",
                    NamedSummaryMode::FixedRows => "固定行",
                };
                let summary_read_started = Instant::now();
                emitter.emit(
                    "summary_region_read",
                    "started",
                    format!(
                        "开始读取模板「{}」的{mode_name}汇总区域（{} 组）",
                        spec.template_sheet,
                        spec.groups.len()
                    ),
                    &progress,
                    Some(source),
                    None,
                    &["pytools-core", "calamine"],
                    Some("calamine"),
                    None,
                );
                let mut rows =
                    match extract_named_sheet_rows(
                        &spec,
                        source_sheet,
                        &workbook_name,
                        &placeholder_fields,
                    ) {
                        Ok(rows) => rows,
                        Err(error) => {
                            progress.failed_files += 1;
                            let cause = error.root_cause().to_string();
                            emitter.emit(
                                "summary_region_read",
                                "failed",
                                format!(
                                    "读取模板「{}」的{mode_name}汇总区域失败：{cause}",
                                    spec.template_sheet
                                ),
                                &progress,
                                Some(source),
                                Some(summary_read_started.elapsed()),
                                &["pytools-core", "calamine"],
                                Some("calamine"),
                                Some("named_summary_region_read_error"),
                            );
                            return Err(error).with_context(|| {
                                format!(
                                "读取工作簿 {} 的工作表 {} 对应模板 {} 的{mode_name}汇总区域失败",
                                source.display(), source_sheet.name, spec.template_sheet
                            )
                            });
                        }
                    };
                if rows.is_empty() {
                    emitter.emit(
                        "summary_region_read",
                        "skipped",
                        format!(
                            "模板「{}」的{mode_name}汇总区域没有有效数据行；本区域未写入结果",
                            spec.template_sheet
                        ),
                        &progress,
                        Some(source),
                        Some(summary_read_started.elapsed()),
                        &["pytools-core", "calamine"],
                        Some("calamine"),
                        Some("named_summary_region_empty"),
                    );
                    continue;
                }
                if !spec.extra_fields.is_empty() {
                    emitter.emit(
                        "cell_field_read",
                        "started",
                        format!("正在读取 {} 个单元格汇总字段", spec.extra_fields.len()),
                        &progress,
                        Some(source),
                        None,
                        &["pytools-core", "calamine"],
                        Some("calamine"),
                        None,
                    );
                }
                let (extra_values, missing_fields) = match read_named_summary_fields(
                    &spec,
                    &dump,
                    source_sheet,
                    spec.template_sheet != source_sheet.name,
                ) {
                    Ok(fields) => fields,
                    Err(error) => {
                        progress.failed_files += 1;
                        let cause = error.root_cause().to_string();
                        emitter.emit(
                            "cell_field_read",
                            "failed",
                            format!("读取单元格汇总字段失败：{cause}"),
                            &progress,
                            Some(source),
                            Some(summary_read_started.elapsed()),
                            &["pytools-core", "calamine"],
                            Some("calamine"),
                            Some("named_cell_field_read_error"),
                        );
                        return Err(error).with_context(|| {
                            format!(
                                "读取工作簿 {} 的工作表 {} 的单元格汇总字段失败",
                                source.display(),
                                source_sheet.name
                            )
                        });
                    }
                };
                if !spec.extra_fields.is_empty() {
                    emitter.emit(
                        "cell_field_read",
                        "succeeded",
                        format!("单元格汇总字段读取完成：{} 项", extra_values.len()),
                        &progress,
                        Some(source),
                        Some(summary_read_started.elapsed()),
                        &["pytools-core", "calamine"],
                        Some("calamine"),
                        None,
                    );
                }
                if !missing_fields.is_empty() {
                    emitter.emit(
                        "metadata",
                        "warning",
                        format!(
                            "源文件 {} 的附加字段所在工作表缺失，已留空：{}",
                            source.file_name().unwrap_or_default().to_string_lossy(),
                            missing_fields.join("、")
                        ),
                        &progress,
                        Some(source),
                        None,
                        &["pytools-core", "excel-reader"],
                        Some("calamine"),
                        Some("metadata_sheet_missing"),
                    );
                }
                for row in &mut rows {
                    row.values[2..2 + extra_values.len()].clone_from_slice(&extra_values);
                }
                // All fallback-routed source sheets belong to one output tab.
                // The source sheet name remains in the data rows for traceability.
                let output_name = if is_audit_fallback {
                    "兜底模板".to_owned()
                } else {
                    spec.output_key.clone()
                };
                let key = (spec.mode, output_name.to_lowercase());
                if is_audit_fallback {
                    let mut output_spec = spec.clone();
                    output_spec.output_key = output_name;
                    output_spec.fallback_output = true;
                    pending_fallback_specs
                        .entry(key.clone())
                        .or_insert(output_spec);
                }
                let extracted_row_count = rows.len();
                progress.total_rows += extracted_row_count;
                progress.processed_rows += extracted_row_count;
                total_rows += extracted_row_count;
                source_sheet_rows_added = true;
                rows_for_file.entry(key).or_default().extend(rows);
                emitter.emit(
                    "summary_region_read",
                    "succeeded",
                    format!(
                        "模板「{}」的{mode_name}汇总区域读取完成，提取 {extracted_row_count} 行",
                        spec.template_sheet
                    ),
                    &progress,
                    Some(source),
                    Some(summary_read_started.elapsed()),
                    &["pytools-core", "calamine"],
                    Some("calamine"),
                    None,
                );
            }
            if source_sheet_rows_added {
                progress.sheets_succeeded += 1;
                progress.processed_sheets += 1;
            } else if source_sheet_has_valid_route {
                progress.sheets_skipped += 1;
                let reason = "模板路由和表结构校验通过，但所有汇总区域均没有有效数据行".to_owned();
                skipped_sheet_reasons
                    .entry(source_sheet.name.clone())
                    .or_default()
                    .insert(reason.clone());
                // Emit here as well: without this a workbook where some sheets
                // succeed and one is skipped produced no per-sheet line, so the
                // final "跳过 N 项" count could not be traced back to a sheet.
                emitter.emit(
                    "summary_region_read",
                    "skipped",
                    format!(
                        "跳过源工作表「{}」的汇总区域读取：{reason}",
                        source_sheet.name
                    ),
                    &progress,
                    Some(source),
                    None,
                    &["pytools-core", "calamine"],
                    Some("calamine"),
                    Some("summary_region_empty"),
                );
            }
        }
        progress.current_sheet = None;
        let file_name = source
            .file_name()
            .unwrap_or_default()
            .to_string_lossy()
            .into_owned();
        for (sheet_name, reasons) in &skipped_sheet_reasons {
            skipped_sources.push(NamedRangeSourceSkip {
                file_name: file_name.clone(),
                sheet_name: Some(sheet_name.clone()),
                reason: reasons.iter().cloned().collect::<Vec<_>>().join("；"),
            });
        }
        if validation_group_passed == 0 && !skipped_sheet_reasons.is_empty() {
            let details = skipped_sheet_reasons
                .iter()
                .map(|(sheet, reasons)| {
                    format!(
                        "{sheet}：{}",
                        reasons.iter().cloned().collect::<Vec<_>>().join("；")
                    )
                })
                .collect::<Vec<_>>()
                .join("；");
            let skip_message = if validation_group_count == 0 {
                format!(
                    "源工作簿 {file_name} 没有工作表匹配模板或兜底路由；跳过该工作簿：{details}"
                )
            } else {
                format!(
                    "源工作簿 {file_name} 的所有候选模板表结构校验均未通过；跳过该工作簿：{details}"
                )
            };
            emitter.emit(
                "source_structure",
                "skipped",
                skip_message,
                &progress,
                Some(source),
                Some(extract_started.elapsed()),
                &["pytools-core", "excel-reader", "calamine"],
                Some("calamine"),
                Some("source_structure_mismatch"),
            );
            continue;
        }
        let file_row_count = rows_for_file.values().map(Vec::len).sum::<usize>();
        for ((mode, name), spec) in pending_fallback_specs {
            if !sheet_specs
                .iter()
                .any(|existing| existing.mode == mode && existing.output_key.to_lowercase() == name)
            {
                sheet_specs.push(spec);
            }
        }
        for spec in &mut sheet_specs {
            if let Some(rows) = rows_for_file.remove(&(spec.mode, spec.output_key.to_lowercase())) {
                spec.rows.extend(rows);
            }
        }
        progress.completed_files += 1;
        emitter.emit(
            "row_extract",
            "succeeded",
            format!("源工作簿命名区域提取完成：{file_row_count} 行"),
            &progress,
            Some(source),
            Some(extract_started.elapsed()),
            &["pytools-core"],
            None,
            None,
        );
    }

    anyhow::ensure!(
        progress.completed_files > 0,
        "没有可汇总的源工作簿；请检查输入文件、工作表名称路由和表结构区域配置"
    );
    merge_named_fallback_outputs(&mut sheet_specs)?;
    progress.current_input_index = None;
    progress.current_sheet = None;

    let output_started = Instant::now();
    if let Err(error) = fs::create_dir_all(output_dir) {
        emitter.emit(
            "output_prepare",
            "failed",
            "无法准备命名区域汇总输出目录",
            &progress,
            None,
            Some(output_started.elapsed()),
            &["pytools-core"],
            None,
            Some("output_directory_error"),
        );
        return Err(error)
            .with_context(|| format!("create summary output directory {}", output_dir.display()));
    }
    let path = unique_output(
        output_dir,
        &format!(
            "{}_按模板命名区域汇总",
            Local::now().format("%Y%m%d_%H%M%S")
        ),
    )?;
    emitter.emit(
        "output_prepare",
        "succeeded",
        "命名区域汇总输出位置已准备",
        &progress,
        Some(&path),
        Some(output_started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );

    let write_started = Instant::now();
    emitter.emit(
        "output_workbook",
        "started",
        "正在生成命名区域汇总工作簿",
        &progress,
        Some(&path),
        None,
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    let header_format = Format::new().set_bold();
    let mut error_cells = Vec::new();
    let mut workbook = Workbook::new();
    if sheet_specs.is_empty() {
        workbook.add_worksheet().set_name("汇总")?;
    }
    sheet_specs.sort_by_key(|spec| (spec.mode, spec.fallback_output, spec.groups[0].order));
    for spec in &mut sheet_specs {
        spec.rows.sort_by_key(|row| row.group_order);
    }
    let mut used_sheet_names = BTreeSet::new();
    let output_names = sheet_specs
        .iter()
        .map(|spec| named_summary_output_sheet_name(&spec.output_key, &mut used_sheet_names))
        .collect::<Vec<_>>();
    for (spec, output_name) in sheet_specs.iter().zip(&output_names).rev() {
        let ws = workbook.add_worksheet();
        ws.set_name(output_name)?;
        ws.set_margins(0.75, 0.75, 1.0, 1.0, 0.5, 0.5);
        ws.set_formula_result_default("");
        let mut headers = vec!["来源文件".to_owned(), "来源工作表".to_owned()];
        headers.extend(spec.extra_fields.iter().map(|field| field.name.clone()));
        headers.extend(spec.output_headers.clone());
        for (column, header) in headers.iter().enumerate() {
            ws.write_string_with_format(0, column as u16, header, &header_format)?;
        }
        for (row_index, row) in spec.rows.iter().enumerate() {
            for (column, value) in row.values.iter().enumerate() {
                if value.get("type").and_then(serde_json::Value::as_str) == Some("error") {
                    let reader_value = value
                        .get("value")
                        .and_then(serde_json::Value::as_str)
                        .unwrap_or_default()
                        .to_owned();
                    error_cells.push(PendingErrorCell {
                        sheet_name: output_name.clone(),
                        address: format!("{}{}", column_letters(column + 1), row_index + 2),
                        excel_value: excel_error_value(&reader_value)?,
                        reader_value,
                    });
                    continue;
                }
                write_json(ws, (row_index + 1) as u32, column as u16, value)?;
            }
        }
        if !spec.rows.is_empty() {
            ws.set_freeze_panes(1, 0)?;
        }
        ws.autofilter(0, 0, spec.rows.len() as u32, (headers.len() - 1) as u16)?;
    }
    emitter.emit(
        "output_workbook",
        "succeeded",
        "命名区域汇总工作簿已生成",
        &progress,
        Some(&path),
        Some(write_started.elapsed()),
        &["pytools-core", "excel-writer"],
        Some("rust_xlsxwriter"),
        None,
    );
    let save_started = Instant::now();
    let raw_candidate = unique_output(output_dir, ".named-summary-candidate")?;
    let reserved = OpenOptions::new()
        .write(true)
        .create_new(true)
        .open(&raw_candidate)
        .with_context(|| format!("创建汇总候选文件失败：{}", raw_candidate.display()))?;
    drop(reserved);
    if let Err(error) = workbook.save(&raw_candidate) {
        let _ = fs::remove_file(&raw_candidate);
        emitter.emit(
            "output_save",
            "failed",
            "命名区域汇总工作簿保存失败",
            &progress,
            Some(&path),
            Some(save_started.elapsed()),
            &["rust_xlsxwriter"],
            Some("rust_xlsxwriter"),
            Some("output_save_error"),
        );
        return Err(error).with_context(|| {
            format!(
                "save named-range summary candidate {}",
                raw_candidate.display()
            )
        });
    }
    let (candidate, patch_started) = if !error_cells.is_empty() {
        let patch_started = Instant::now();
        let patched_candidate = unique_output(output_dir, ".named-summary-patched")?;
        if let Err(error) = write_error_cell_patch(&raw_candidate, &patched_candidate, &error_cells)
        {
            let _ = fs::remove_file(&raw_candidate);
            emitter.emit(
                "ooxml_error_patch",
                "failed",
                "命名区域汇总的 Excel 错误值保留失败",
                &progress,
                Some(&path),
                Some(patch_started.elapsed()),
                &["ooxml-patch"],
                Some("OOXML Patch"),
                Some("ooxml_patch_error"),
            );
            return Err(error).with_context(|| {
                format!(
                    "preserve Excel errors in named-range summary {}",
                    path.display()
                )
            });
        }
        let _ = fs::remove_file(&raw_candidate);
        (patched_candidate, Some(patch_started))
    } else {
        (raw_candidate, None)
    };
    let publication = (|| -> Result<()> {
        let candidate_hash = crate::file_commit::sha256_file(&candidate)?;
        let saved = read_workbook(&candidate).context("重新读取汇总候选工作簿失败")?;
        if let Some(patch_started) = patch_started {
            validate_error_cells(&saved, &error_cells)
                .context("校验汇总候选文件中的 Excel 错误值失败")?;
            emitter.emit(
                "ooxml_error_patch",
                "succeeded",
                format!("已保留 {} 个 Excel 错误值", error_cells.len()),
                &progress,
                Some(&path),
                Some(patch_started.elapsed()),
                &["ooxml-patch"],
                Some("OOXML Patch"),
                None,
            );
        }
        validate_named_summary_output(&saved, &sheet_specs, &output_names)?;
        crate::file_commit::create_target_from_validated_candidate(
            &candidate,
            &path,
            &candidate_hash,
        )
        .context("发布命名区域汇总工作簿失败")?;
        Ok(())
    })();
    if let Err(error) = publication {
        let _ = fs::remove_file(&candidate);
        emitter.emit(
            "output_save",
            "failed",
            "命名区域汇总候选校验或保存失败",
            &progress,
            Some(&path),
            Some(save_started.elapsed()),
            &["pytools-core", "excel-reader"],
            Some("calamine"),
            Some("output_save_error"),
        );
        return Err(error);
    }
    let _ = fs::remove_file(&candidate);
    emitter.emit(
        "output_save",
        "succeeded",
        "命名区域汇总工作簿已保存",
        &progress,
        Some(&path),
        Some(save_started.elapsed()),
        &["rust_xlsxwriter"],
        Some("rust_xlsxwriter"),
        None,
    );
    let result = NamedRangeSummaryResult {
        saved: true,
        rows: total_rows,
        files: progress.completed_files,
        skipped_sources,
        path: Some(path),
        execution: Some(SummaryExecution {
            reader_engine: Some(if unknown_error_token_cells_normalized > 0 {
                "calamine + OOXML error-token normalization"
            } else {
                "calamine"
            }),
            writer_engine: Some(if error_cells.is_empty() {
                "rust_xlsxwriter"
            } else {
                "rust_xlsxwriter + OOXML Patch"
            }),
            read_elapsed_ms: read_elapsed.as_millis(),
            write_elapsed_ms: write_started.elapsed().as_millis(),
            total_elapsed_ms: started.elapsed().as_millis(),
            ooxml_error_cells_patched: error_cells.len(),
            unknown_error_token_cells_normalized,
        }),
    };
    emitter.emit(
        "run",
        "succeeded",
        format!(
            "按模板命名区域汇总完成：{} 个工作簿，{} 行，{}",
            result.files,
            result.rows,
            named_range_skip_summary(&result.skipped_sources),
        ),
        &progress,
        None,
        Some(started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );
    Ok(result)
}

/// Human-readable skip tail for the run summary.
///
/// A bare count ("跳过 1 个源文件/工作表项") is not actionable: users cannot
/// tell whether the skipped item mattered. List the affected workbook and
/// sheet names, capped so a pathological input cannot flood the log.
fn named_range_skip_summary(skipped: &[NamedRangeSourceSkip]) -> String {
    if skipped.is_empty() {
        return "跳过 0 个源文件/工作表项".to_owned();
    }
    const LIST_LIMIT: usize = 10;
    let listed = skipped
        .iter()
        .take(LIST_LIMIT)
        .map(|skip| match &skip.sheet_name {
            Some(sheet) => format!("「{}」/「{sheet}」", skip.file_name),
            None => format!("「{}」", skip.file_name),
        })
        .collect::<Vec<_>>()
        .join("、");
    let remaining = skipped.len().saturating_sub(LIST_LIMIT);
    let suffix = if remaining > 0 {
        format!("，另有 {remaining} 项未列出")
    } else {
        String::new()
    };
    format!("跳过 {} 个源文件/工作表项：{listed}{suffix}", skipped.len())
}

fn parse_named_region_name(name: &str) -> Result<Option<(NamedRegionKind, String)>> {
    let prefixes = [
        ("表头区域", NamedRegionKind::Header),
        ("固定行汇总区域", NamedRegionKind::FixedRows),
        ("任意行汇总区域", NamedRegionKind::AnyRows),
    ];
    for (prefix, kind) in prefixes {
        if name == prefix {
            return Ok(Some((kind, String::new())));
        }
        let Some(suffix) = name.strip_prefix(&format!("{prefix}_")) else {
            continue;
        };
        let id = suffix
            .parse::<usize>()
            .map(|value| value.to_string())
            .unwrap_or_else(|_| suffix.to_lowercase());
        return Ok(Some((kind, id)));
    }
    Ok(None)
}

fn is_named_validation_region_name(name: &str) -> bool {
    name == "校验区域"
        || name
            .strip_prefix("校验区域_")
            .is_some_and(|suffix| !suffix.trim().is_empty())
}

fn build_named_validation_sheet_specs(
    template_sheets: &[SheetDump],
    definitions: &[DefinedNameRecord],
) -> Result<Vec<NamedValidationSheetSpec>> {
    let mut structure_regions = BTreeMap::<String, Vec<NamedRegionBounds>>::new();
    let mut validation_regions = BTreeMap::<String, Vec<NamedRegionBounds>>::new();
    for definition in definitions {
        let is_validation = is_named_validation_region_name(&definition.name);
        let is_structure = is_named_structure_region_name(&definition.name);
        if !is_validation && !is_structure {
            continue;
        }
        anyhow::ensure!(
            definition.parse_status == DefinedNameParseStatus::Areas
                && !definition.areas.is_empty(),
            "{} {:?} 必须引用工作表单元格区域",
            if is_validation {
                "校验区域"
            } else {
                "表结构区域"
            },
            definition.name
        );
        for area in &definition.areas {
            anyhow::ensure!(
                area.sheet_kind == "worksheet",
                "{} {:?} 必须引用工作表",
                if is_validation {
                    "校验区域"
                } else {
                    "表结构区域"
                },
                definition.name
            );
            let bounds = NamedRegionBounds::from_reference(&area.reference)
                .with_context(|| format!("解析命名区域 {:?} 失败", definition.name))?;
            let target = if is_validation {
                validation_regions
                    .entry(area.sheet_name.clone())
                    .or_default()
            } else {
                structure_regions
                    .entry(area.sheet_name.clone())
                    .or_default()
            };
            if !target.contains(&bounds) {
                target.push(bounds);
            }
        }
    }
    let template_names = template_sheets
        .iter()
        .map(|sheet| sheet.name.as_str())
        .collect::<BTreeSet<_>>();
    for sheet_name in structure_regions.keys().chain(validation_regions.keys()) {
        anyhow::ensure!(
            template_names.contains(sheet_name.as_str()),
            "命名区域引用的模板工作表不存在：{sheet_name}"
        );
    }
    Ok(validation_regions
        .into_iter()
        .map(|(template_sheet, mut validation_regions)| {
            validation_regions.sort();
            let mut structure = structure_regions
                .remove(&template_sheet)
                .unwrap_or_default();
            structure.sort();
            NamedValidationSheetSpec {
                template_sheet,
                structure,
                validation_regions,
            }
        })
        .collect())
}

fn named_validation_structure_check(
    spec: &NamedValidationSheetSpec,
    template: &SheetDump,
    source: &SheetDump,
) -> Result<Option<String>> {
    let mut mismatches = Vec::new();
    for bounds in &spec.structure {
        if let Some(mismatch) = named_summary_structure_preflight(*bounds, template, source)? {
            mismatches.push(mismatch);
        }
    }
    if mismatches.is_empty() {
        Ok(None)
    } else {
        Ok(Some(mismatches.join("；")))
    }
}

fn named_region_address(bounds: NamedRegionBounds) -> String {
    format!(
        "{}{}:{}{}",
        column_letters(bounds.start_column),
        bounds.start_row,
        column_letters(bounds.end_column),
        bounds.end_row
    )
}

fn named_direct_template_matches(template: &str, source_sheet: &str) -> bool {
    template != "兜底模板" && template.eq_ignore_ascii_case(source_sheet)
}

fn named_validation_route_kind(is_fallback: bool) -> &'static str {
    if is_fallback {
        "兜底模板"
    } else {
        "直接模板"
    }
}

fn parse_named_validation_result(
    workbook: &str,
    worksheet: &str,
    address: &str,
    raw: &str,
) -> Option<NamedValidationOutputRow> {
    let tokens = raw.split('|').map(str::trim).collect::<Vec<_>>();
    let marker = ["硬性", "软性", "校验失败", "错"];
    let specific = ["硬性", "软性", "校验失败"];
    let first = tokens.first().copied().unwrap_or_default();
    let first_marker = marker
        .iter()
        .find(|keyword| first.starts_with(*keyword))
        .copied();
    // 用户要求：错误类型列写具体根因。首个标记是笼统的“错”而第二个
    // token 是更具体的关键字（如“校验失败”）时，提升具体关键字为
    // 错误类型，文本字段从具体标记之后开始。
    let promoted = first_marker.filter(|marker| *marker == "错").and_then(|_| {
        tokens.get(1).and_then(|second| {
            specific
                .iter()
                .find(|keyword| second.starts_with(**keyword))
                .copied()
        })
    });
    let error_type = promoted.or(first_marker).or_else(|| {
        marker
            .iter()
            .find(|keyword| raw.contains(*keyword))
            .copied()
    })?;
    // 文本字段起点：有具体提升时跳到具体标记之后；仅有首标记时跳过一个
    // token；无任何标记（raw 里含关键字但首 token 不匹配）时从头开始。
    let payload = if let Some(promoted) = promoted {
        let skip = tokens
            .iter()
            .position(|token| token.starts_with(promoted))
            .map(|position| position + 1)
            .unwrap_or(2);
        &tokens[skip..]
    } else if first_marker.is_some() {
        &tokens[1..]
    } else {
        &tokens[..]
    };
    let field = |index: usize| payload.get(index).copied().unwrap_or_default().to_owned();
    Some(NamedValidationOutputRow {
        workbook: workbook.to_owned(),
        worksheet: worksheet.to_owned(),
        route: String::new(),
        template: String::new(),
        address: address.to_owned(),
        error_type: error_type.to_owned(),
        texts: [field(0), field(1), field(2)],
        numbers: [field(3), field(4), field(5)],
    })
}

fn is_named_structure_region_name(name: &str) -> bool {
    name == "表结构区域"
        || name
            .strip_prefix("表结构区域_")
            .is_some_and(|suffix| !suffix.is_empty())
}

fn parse_named_summary_fields(
    definitions: &[DefinedNameRecord],
) -> Result<(
    Vec<NamedSummaryField>,
    BTreeMap<String, Vec<NamedSummaryField>>,
)> {
    let mut global = Vec::new();
    let mut local = BTreeMap::<String, Vec<NamedSummaryField>>::new();
    for definition in definitions {
        let (field_name, is_global) =
            if let Some(name) = definition.name.strip_prefix("全局单元格区域.") {
                (name.trim(), true)
            } else if let Some(name) = definition.name.strip_prefix("单元格区域.") {
                (name.trim(), false)
            } else {
                continue;
            };
        if field_name.is_empty() {
            continue;
        }
        anyhow::ensure!(
            definition.parse_status == DefinedNameParseStatus::Areas
                && !definition.areas.is_empty(),
            "附加字段名称 {:?} 无法解析为工作表单元格",
            definition.name
        );
        for area in &definition.areas {
            anyhow::ensure!(
                area.sheet_kind == "worksheet",
                "附加字段 {:?} 必须指向工作表",
                definition.name
            );
            let bounds = NamedRegionBounds::from_reference(&area.reference)
                .with_context(|| format!("解析附加字段 {:?} 失败", definition.name))?;
            anyhow::ensure!(
                bounds.start_row == bounds.end_row && bounds.start_column == bounds.end_column,
                "附加字段 {:?} 必须只定位一个单元格",
                definition.name
            );
            let field = NamedSummaryField {
                name: field_name.to_owned(),
                sheet: area.sheet_name.clone(),
                bounds,
                global: is_global,
            };
            if is_global {
                global.push(field);
            } else {
                local
                    .entry(area.sheet_name.to_lowercase())
                    .or_default()
                    .push(field);
            }
        }
    }
    let sort_fields = |fields: &mut Vec<NamedSummaryField>| {
        fields.sort_by(|left, right| {
            (left.bounds.start_row, left.bounds.start_column, &left.name).cmp(&(
                right.bounds.start_row,
                right.bounds.start_column,
                &right.name,
            ))
        });
    };
    sort_fields(&mut global);
    for fields in local.values_mut() {
        sort_fields(fields);
    }
    Ok((global, local))
}

fn build_named_sheet_specs(
    template_sheets: &[SheetDump],
    definitions: &[DefinedNameRecord],
) -> Result<(Vec<NamedSheetSpec>, Vec<String>)> {
    let (global_fields, local_fields) = parse_named_summary_fields(definitions)?;
    let mut builders: BTreeMap<String, BTreeMap<String, NamedRegionGroupBuilder>> = BTreeMap::new();
    let mut structure_regions = BTreeMap::<String, Vec<NamedRegionBounds>>::new();
    let mut seen_regions = BTreeSet::new();
    let mut region_orders = BTreeMap::new();
    for definition in definitions {
        if is_named_structure_region_name(&definition.name) {
            anyhow::ensure!(
                definition.parse_status == DefinedNameParseStatus::Areas
                    && !definition.areas.is_empty(),
                "表结构区域 {:?} 必须引用工作表单元格区域",
                definition.name
            );
            for area in &definition.areas {
                anyhow::ensure!(
                    area.sheet_kind == "worksheet",
                    "表结构区域 {:?} 必须引用工作表",
                    definition.name
                );
                let bounds = NamedRegionBounds::from_reference(&area.reference)
                    .with_context(|| format!("解析表结构区域 {:?} 失败", definition.name))?;
                let regions = structure_regions
                    .entry(area.sheet_name.clone())
                    .or_default();
                if !regions.contains(&bounds) {
                    regions.push(bounds);
                }
            }
            continue;
        }
        let Some((kind, group_id)) = parse_named_region_name(&definition.name)? else {
            continue;
        };
        anyhow::ensure!(
            matches!(&definition.parse_status, DefinedNameParseStatus::Areas)
                && !definition.areas.is_empty(),
            "named region {:?} must refer to worksheet A1 areas; current expression {:?} is unsupported",
            definition.name,
            definition.raw_reference
        );
        for (area_index, area) in definition.areas.iter().enumerate() {
            anyhow::ensure!(
                area.sheet_kind == "worksheet",
                "named region {:?} must refer to a worksheet, got {:?}",
                definition.name,
                area.sheet_kind
            );
            let bounds = NamedRegionBounds::from_reference(&area.reference)
                .with_context(|| format!("parse named region {:?}", definition.name))?;
            let identity = (
                kind,
                area.sheet_name.to_lowercase(),
                bounds.start_row,
                bounds.start_column,
                bounds.end_row,
                bounds.end_column,
            );
            if !seen_regions.insert(identity.clone()) {
                continue;
            }
            region_orders.insert(identity, region_orders.len());
            let area_group_id = if definition.areas.len() > 1 {
                format!("{group_id}#{area_index}")
            } else {
                group_id.clone()
            };
            let sheet_groups = builders.entry(area.sheet_name.clone()).or_default();
            let mut key = area_group_id.clone();
            let mut suffix = 2usize;
            loop {
                let group = sheet_groups.entry(key.clone()).or_default();
                let slot = match kind {
                    NamedRegionKind::Header => &mut group.header,
                    NamedRegionKind::FixedRows => &mut group.fixed_rows,
                    NamedRegionKind::AnyRows => &mut group.any_rows,
                };
                if slot.is_none() {
                    *slot = Some(bounds);
                    break;
                }
                key = format!("{area_group_id}~{suffix}");
                suffix += 1;
            }
        }
    }

    // Summary schemas are worksheet-local. If a worksheet has exactly one
    // header-only group and exactly one data-only group, pair them on that
    // sheet even when their numeric suffixes differ. This tolerates templates
    // that number each worksheet's regions independently. Multiple possible
    // pairings remain an error rather than being guessed.
    for groups in builders.values_mut() {
        align_single_named_region_pair_within_sheet(groups);
    }

    let mut result = Vec::new();
    let mut skipped_sheets_without_headers = Vec::new();
    for template_sheet in template_sheets {
        let Some(groups) = builders.remove(&template_sheet.name) else {
            continue;
        };
        if !groups.values().any(|builder| builder.header.is_some()) {
            anyhow::ensure!(
                !groups
                    .values()
                    .any(|builder| builder.fixed_rows.is_some() || builder.any_rows.is_some()),
                "工作表 {:?} 配置了汇总区域，但缺少表头区域",
                template_sheet.name
            );
            skipped_sheets_without_headers.push(template_sheet.name.clone());
            continue;
        }
        let available_headers = groups
            .values()
            .filter_map(|group| group.header)
            .collect::<Vec<_>>();
        let mut parsed_groups = Vec::new();
        for (id, builder) in groups {
            for (mode, bounds) in [
                (NamedSummaryMode::AnyRows, builder.any_rows),
                (NamedSummaryMode::FixedRows, builder.fixed_rows),
            ] {
                let Some(bounds) = bounds else { continue };
                let (header, intersected) = available_headers
                    .iter()
                    .copied()
                    .filter_map(|header| {
                        header
                            .intersect_columns(bounds)
                            .map(|range| (header, range))
                    })
                    .reduce(|best, candidate| {
                        let best_width = best.1.end_column - best.1.start_column;
                        let candidate_width = candidate.1.end_column - candidate.1.start_column;
                        if candidate_width > best_width {
                            candidate
                        } else {
                            best
                        }
                    })
                    .with_context(|| {
                        format!(
                            "工作表 {:?} 的汇总区域 {id:?} 没有相交的表头区域",
                            template_sheet.name
                        )
                    })?;
                let selected_header = NamedRegionBounds {
                    start_column: intersected.start_column,
                    end_column: intersected.end_column,
                    ..header
                };
                let labels = named_summary_header_labels(template_sheet, selected_header)?;
                let headers_by_column = labels
                    .into_iter()
                    .enumerate()
                    .map(|(offset, label)| (selected_header.start_column + offset, label))
                    .collect::<BTreeMap<_, _>>();
                let kind = match mode {
                    NamedSummaryMode::AnyRows => NamedRegionKind::AnyRows,
                    NamedSummaryMode::FixedRows => NamedRegionKind::FixedRows,
                };
                let order = region_orders[&(
                    kind,
                    template_sheet.name.to_lowercase(),
                    bounds.start_row,
                    bounds.start_column,
                    bounds.end_row,
                    bounds.end_column,
                )];
                parsed_groups.push((
                    mode,
                    NamedRegionGroup {
                        id: id.clone(),
                        order,
                        header,
                        headers_by_column,
                        fixed_rows: (mode == NamedSummaryMode::FixedRows).then_some(intersected),
                        any_rows: (mode == NamedSummaryMode::AnyRows).then_some(intersected),
                    },
                ));
            }
        }
        parsed_groups.sort_by_key(|(_, group)| group.order);
        let mut extra_fields = global_fields.clone();
        if let Some(fields) = local_fields.get(&template_sheet.name.to_lowercase()) {
            extra_fields.extend(fields.iter().cloned());
        }
        let mut field_names = BTreeSet::new();
        for field in &extra_fields {
            anyhow::ensure!(
                field_names.insert(field.name.trim().to_lowercase()),
                "工作表 {:?} 存在重复的单元格区域字段名：{}",
                template_sheet.name,
                field.name
            );
        }
        for mode in [NamedSummaryMode::AnyRows, NamedSummaryMode::FixedRows] {
            let groups = parsed_groups
                .iter()
                .filter(|(group_mode, _)| *group_mode == mode)
                .map(|(_, group)| group.clone())
                .collect::<Vec<_>>();
            if groups.is_empty() {
                continue;
            }
            let mut output_headers = Vec::new();
            let mut field_positions = BTreeMap::new();
            for (group_index, group) in groups.iter().enumerate() {
                let bounds = group
                    .any_rows
                    .or(group.fixed_rows)
                    .expect("summary group has data bounds");
                let width = bounds.end_column - bounds.start_column + 1;
                if group_index == 0 {
                    output_headers.extend(
                        (bounds.start_column..=bounds.end_column)
                            .map(|column| group.headers_by_column[&column].clone()),
                    );
                } else {
                    anyhow::ensure!(
                        width == output_headers.len(),
                        "工作表 {:?} 的同类汇总区域列数不一致",
                        template_sheet.name
                    );
                }
                for (position, column) in (bounds.start_column..=bounds.end_column).enumerate() {
                    field_positions.insert((group.id.clone(), column), position);
                }
            }
            result.push(NamedSheetSpec {
                template_sheet: template_sheet.name.clone(),
                output_key: template_sheet.name.clone(),
                mode,
                fallback_output: false,
                structure: structure_regions
                    .get(&template_sheet.name)
                    .cloned()
                    .unwrap_or_default(),
                groups,
                field_positions,
                output_headers,
                extra_fields: extra_fields.clone(),
                rows: Vec::new(),
            });
        }
    }
    anyhow::ensure!(
        builders.is_empty(),
        "named region refers to a non-worksheet in the template: {}",
        builders.keys().cloned().collect::<Vec<_>>().join(", ")
    );
    let configured_sheets = result
        .iter()
        .map(|spec| spec.template_sheet.clone())
        .collect::<BTreeSet<_>>();
    anyhow::ensure!(
        structure_regions
            .keys()
            .all(|sheet_name| configured_sheets.contains(sheet_name)),
        "表结构区域必须配置在含有表头和汇总区域的工作表上"
    );
    Ok((result, skipped_sheets_without_headers))
}

fn align_single_named_region_pair_within_sheet(
    groups: &mut BTreeMap<String, NamedRegionGroupBuilder>,
) {
    let header_ids = groups
        .iter()
        .filter_map(|(id, group)| group.header.is_some().then_some(id.clone()))
        .collect::<Vec<_>>();
    let data_only_ids = groups
        .iter()
        .filter_map(|(id, group)| {
            (group.header.is_none() && (group.fixed_rows.is_some() || group.any_rows.is_some()))
                .then_some(id.clone())
        })
        .collect::<Vec<_>>();
    if header_ids.len() != 1 || data_only_ids.len() != 1 {
        return;
    }

    let header_id = &header_ids[0];
    let data_id = &data_only_ids[0];
    let Some(header_group) = groups.get(header_id) else {
        return;
    };
    if header_group.fixed_rows.is_some() || header_group.any_rows.is_some() {
        return;
    }

    let Some(mut data_group) = groups.remove(data_id) else {
        return;
    };
    if let Some(header_group) = groups.get_mut(header_id) {
        header_group.fixed_rows = data_group.fixed_rows.take();
        header_group.any_rows = data_group.any_rows.take();
    }
}

fn validate_named_summary_output(
    saved: &WorkbookDump,
    specs: &[NamedSheetSpec],
    output_names: &[String],
) -> Result<()> {
    let mut expected_names = if specs.is_empty() {
        vec!["汇总".to_owned()]
    } else {
        output_names.iter().rev().cloned().collect::<Vec<_>>()
    };
    anyhow::ensure!(
        saved
            .sheets
            .iter()
            .map(|sheet| &sheet.name)
            .eq(expected_names.iter()),
        "汇总候选工作簿的工作表名称或顺序不一致"
    );
    for (spec, name) in specs.iter().zip(output_names) {
        let sheet = saved
            .sheets
            .iter()
            .find(|sheet| sheet.name == *name)
            .with_context(|| format!("汇总候选缺少工作表 {name:?}"))?;
        let mut headers = vec!["来源文件".to_owned(), "来源工作表".to_owned()];
        headers.extend(spec.extra_fields.iter().map(|field| field.name.clone()));
        headers.extend(spec.output_headers.iter().cloned());
        for (column, header) in headers.iter().enumerate() {
            let address = format!("{}1", column_letters(column + 1));
            anyhow::ensure!(
                named_summary_value_matches(
                    &serde_json::Value::String(header.clone()),
                    sheet.values.get(&address)
                ),
                "汇总候选表头 {name:?}!{address} 回读不一致"
            );
        }
        for (row_index, row) in spec.rows.iter().enumerate() {
            anyhow::ensure!(
                row.values.len() == headers.len(),
                "汇总候选工作表 {name:?} 的行宽不一致"
            );
            for (column, value) in row.values.iter().enumerate() {
                let address = format!("{}{}", column_letters(column + 1), row_index + 2);
                anyhow::ensure!(
                    named_summary_value_matches(value, sheet.values.get(&address)),
                    "汇总候选单元格 {name:?}!{address} 回读不一致"
                );
            }
        }
    }
    Ok(())
}

fn named_summary_value_matches(
    expected: &serde_json::Value,
    actual: Option<&serde_json::Value>,
) -> bool {
    let actual_value = actual.and_then(|value| value.get("value"));
    let actual_type = actual
        .and_then(|value| value.get("type"))
        .and_then(serde_json::Value::as_str);
    let kind = expected.get("type").and_then(serde_json::Value::as_str);
    let value = expected.get("value").unwrap_or(expected);
    if expected.is_null() || value.is_null() || value.as_str().is_some_and(str::is_empty) {
        return actual.is_none()
            || actual_value
                .is_none_or(|value| value.is_null() || value.as_str().is_some_and(str::is_empty));
    }
    match kind {
        Some("string" | "error") => actual_type == kind && actual_value == Some(value),
        Some("boolean") => actual_type == Some("boolean") && actual_value == Some(value),
        Some("number" | "integer" | "datetime_serial") => {
            matches!(actual_type, Some("number" | "integer" | "datetime_serial"))
                && value
                    .as_f64()
                    .zip(actual_value.and_then(serde_json::Value::as_f64))
                    .is_some_and(|(expected, actual)| expected == actual)
        }
        Some("datetime_iso" | "duration_iso") => {
            let text = value.as_str().unwrap_or_default();
            let serial = if kind == Some("datetime_iso") {
                iso_datetime_serial(text)
            } else {
                iso_duration_serial(text)
            };
            match serial {
                Some(expected) => actual_value
                    .and_then(serde_json::Value::as_f64)
                    .is_some_and(|actual| actual == expected),
                None => actual_type == Some("string") && actual_value == Some(value),
            }
        }
        None if expected.is_string() => {
            actual_type == Some("string") && actual_value == Some(expected)
        }
        None if expected.is_boolean() => {
            actual_type == Some("boolean") && actual_value == Some(expected)
        }
        None if expected.is_number() => expected
            .as_f64()
            .zip(actual_value.and_then(serde_json::Value::as_f64))
            .is_some_and(|(expected, actual)| expected == actual),
        _ => false,
    }
}

fn named_summary_structure_check(
    specs: &[NamedSheetSpec],
    template: &SheetDump,
    source: &SheetDump,
) -> Result<Option<String>> {
    let mut structure_regions = Vec::new();
    for spec in specs {
        for bounds in &spec.structure {
            if !structure_regions.contains(bounds) {
                structure_regions.push(*bounds);
            }
        }
    }
    // Header regions only define output labels. Worksheet routing is based on
    // the configured template sheet name; only explicit structure regions
    // participate in source-layout validation.
    if structure_regions.is_empty() {
        return Ok(None);
    }
    let mut structure_mismatches = Vec::new();
    for bounds in structure_regions {
        if let Some(mismatch) = named_summary_structure_preflight(bounds, template, source)? {
            structure_mismatches.push(mismatch);
        }
    }
    if !structure_mismatches.is_empty() {
        return Ok(Some(structure_mismatches.join("；")));
    }
    Ok(None)
}

/// Top-left cell of the merged region containing `address`, if any.
fn merged_region_anchor(merges: &[(usize, usize, usize, usize)], address: &str) -> Option<String> {
    let (row, column) = parse_a1(address)?;
    merges.iter().find_map(|(top, left, bottom, right)| {
        (row >= *top && row <= *bottom && column >= *left && column <= *right)
            .then(|| format!("{}{}", column_letters(*left), top))
    })
}

fn named_summary_structure_preflight(
    bounds: NamedRegionBounds,
    template: &SheetDump,
    source: &SheetDump,
) -> Result<Option<String>> {
    let mut addresses = BTreeSet::new();
    let empty_value = serde_json::Value::Null;
    for address in template
        .values
        .keys()
        .chain(template.formulas.keys())
        .chain(source.values.keys())
        .chain(source.formulas.keys())
    {
        let Some((row, column)) = parse_a1(address) else {
            continue;
        };
        if row >= bounds.start_row
            && row <= bounds.end_row
            && column >= bounds.start_column
            && column <= bounds.end_column
        {
            addresses.insert(address.clone());
        }
    }
    let inner_merges = |sheet: &SheetDump| -> Result<Vec<(usize, usize, usize, usize)>> {
        Ok(parse_merged_ranges(&sheet.merges)?
            .into_iter()
            .filter(|range| {
                range.0 >= bounds.start_row
                    && range.2 <= bounds.end_row
                    && range.1 >= bounds.start_column
                    && range.3 <= bounds.end_column
            })
            .collect())
    };
    let template_inner_merges = inner_merges(template)?;
    let source_inner_merges = inner_merges(source)?;
    let mut differences = Vec::new();
    for address in addresses {
        let template_formula = template.formulas.get(&address);
        let source_formula = source.formulas.get(&address);
        let equal = match (template_formula, source_formula) {
            (Some(left), Some(right)) => {
                left.trim_start_matches('=') == right.trim_start_matches('=')
            }
            (None, None) => {
                // Excel renders a merged region from its top-left cell only, so
                // the other cells of the region legitimately hold either a
                // repeated copy of that value or nothing at all. Comparing raw
                // stored values made every merged header block look different.
                // A genuinely different value there is still a mismatch.
                let merged_non_anchor = parse_a1(&address).is_some_and(|(row, column)| {
                    is_merged_non_anchor(&template_inner_merges, row, column)
                        && is_merged_non_anchor(&source_inner_merges, row, column)
                });
                if merged_non_anchor {
                    let anchor = merged_region_anchor(&template_inner_merges, &address);
                    let anchor_value = anchor
                        .as_ref()
                        .and_then(|anchor| template.values.get(anchor))
                        .unwrap_or(&empty_value);
                    let source_value = source.values.get(&address);
                    named_summary_value_matches(anchor_value, source_value)
                        || source_value.is_none_or(serde_json::Value::is_null)
                } else {
                    named_summary_value_matches(
                        template.values.get(&address).unwrap_or(&empty_value),
                        source.values.get(&address),
                    )
                }
            }
            _ => false,
        };
        if !equal {
            let reason = match (template_formula, source_formula) {
                (Some(_), Some(_)) => "公式不同",
                (Some(_), None) => "模板为公式，源表不是公式",
                (None, Some(_)) => "源表为公式，模板不是公式",
                (None, None) => {
                    match (template.values.get(&address), source.values.get(&address)) {
                        (None, Some(_)) => "模板为空，源表有值",
                        (Some(_), None) => "源表为空，模板有值",
                        (Some(left), Some(right))
                            if left["type"] == "string" && right["type"] == "string" =>
                        {
                            "文字不同"
                        }
                        _ => "单元格值不同",
                    }
                }
            };
            differences.push(format!("{address} {reason}"));
        }
    }

    let intersects = |range: &(usize, usize, usize, usize)| {
        range.0 <= bounds.end_row
            && range.2 >= bounds.start_row
            && range.1 <= bounds.end_column
            && range.3 >= bounds.start_column
    };
    let template_merges = parse_merged_ranges(&template.merges)?
        .into_iter()
        .filter(|range| intersects(range))
        .collect::<BTreeSet<_>>();
    let source_merges = parse_merged_ranges(&source.merges)?
        .into_iter()
        .filter(|range| intersects(range))
        .collect::<BTreeSet<_>>();
    let merge_differences = template_merges
        .symmetric_difference(&source_merges)
        .copied()
        .collect::<Vec<_>>();
    if differences.is_empty() && merge_differences.is_empty() {
        return Ok(None);
    }

    let mut examples = differences.iter().take(20).cloned().collect::<Vec<_>>();
    let remaining_example_slots = 20usize.saturating_sub(examples.len());
    examples.extend(merge_differences.iter().take(remaining_example_slots).map(
        |(top, left, bottom, right)| {
            format!(
                "合并区域 {}:{} 不同",
                format!("{}{}", column_letters(*left), top),
                format!("{}{}", column_letters(*right), bottom)
            )
        },
    ));
    let total_differences = differences.len() + merge_differences.len();
    let remaining = total_differences.saturating_sub(examples.len());
    let area = named_region_address(bounds);
    Ok(Some(format!(
        "表结构区域不匹配（源表「{}」!{area}，模板表「{}」!{area}），共 {total_differences} 处差异：{}{}。请核对这些位置的表结构",
        source.name,
        template.name,
        examples.join("、"),
        if remaining > 0 {
            format!("；另有 {remaining} 处未展开")
        } else {
            String::new()
        }
    )))
}

fn named_summary_output_sheet_name(base: &str, used: &mut BTreeSet<String>) -> String {
    let mut candidate = base
        .chars()
        .map(|character| {
            if "[]:*?/\\".contains(character) {
                '_'
            } else {
                character
            }
        })
        .collect::<String>()
        .trim()
        .chars()
        .take(31)
        .collect::<String>();
    if candidate.is_empty() {
        candidate = "汇总".to_owned();
    }
    let root = candidate.clone();
    let mut suffix = 2usize;
    while !used.insert(candidate.to_lowercase()) {
        let marker = format!("_{suffix}");
        let keep = 31usize.saturating_sub(marker.chars().count());
        candidate = format!("{}{}", root.chars().take(keep).collect::<String>(), marker);
        suffix += 1;
    }
    candidate
}

fn merge_named_fallback_outputs(sheet_specs: &mut Vec<NamedSheetSpec>) -> Result<()> {
    let mut fallback = None::<NamedSheetSpec>;
    let mut retained = Vec::with_capacity(sheet_specs.len());
    for mut spec in sheet_specs.drain(..) {
        if !spec.fallback_output {
            retained.push(spec);
            continue;
        }
        if let Some(merged) = fallback.as_mut() {
            anyhow::ensure!(
                merged.output_headers == spec.output_headers
                    && merged
                        .extra_fields
                        .iter()
                        .map(|field| &field.name)
                        .collect::<Vec<_>>()
                        == spec
                            .extra_fields
                            .iter()
                            .map(|field| &field.name)
                            .collect::<Vec<_>>(),
                "兜底模板的汇总列不一致，无法合并到同一工作表"
            );
            merged.rows.append(&mut spec.rows);
        } else {
            spec.output_key = "兜底模板".to_owned();
            fallback = Some(spec);
        }
    }
    if let Some(mut spec) = fallback {
        spec.output_key = "兜底模板".to_owned();
        spec.fallback_output = true;
        retained.push(spec);
    }
    *sheet_specs = retained;
    Ok(())
}

fn read_named_summary_fields(
    spec: &NamedSheetSpec,
    workbook: &WorkbookDump,
    source_sheet: &SheetDump,
    fallback: bool,
) -> Result<(Vec<serde_json::Value>, Vec<String>)> {
    let mut values = Vec::with_capacity(spec.extra_fields.len());
    let mut missing = Vec::new();
    for field in &spec.extra_fields {
        let sheet_name = if fallback && !field.global {
            &source_sheet.name
        } else {
            &field.sheet
        };
        let address = format!(
            "{}{}",
            column_letters(field.bounds.start_column),
            field.bounds.start_row
        );
        let Some(sheet) = workbook
            .sheets
            .iter()
            .find(|sheet| sheet.name.eq_ignore_ascii_case(sheet_name))
        else {
            values.push(serde_json::Value::Null);
            missing.push(format!("{}（{}!{}）", field.name, sheet_name, address));
            continue;
        };
        let value = sheet
            .values
            .get(&address)
            .cloned()
            .unwrap_or(serde_json::Value::Null);
        if sheet.formulas.contains_key(&address) {
            anyhow::ensure!(
                !value.is_null(),
                "附加字段 {} 的公式 {}!{} 没有可用的已保存结果；请先计算并保存源工作簿",
                field.name,
                sheet.name,
                address
            );
        }
        values.push(value);
    }
    Ok((values, missing))
}

/// A formula cell must carry a saved result before it is summarized.
///
/// An error result such as `#DIV/0!` **is** a saved result: the workbook was
/// calculated and Excel persisted the error token. Treating it as "not
/// calculated" rejected legitimate workbooks - and inconsistently, because a
/// legacy `.xls` whose shared formula is not mapped to that address by
/// Calamine skipped this check entirely while the same data as `.xlsx` failed.
/// Only a genuinely absent cache (no `<v>` at all) is rejected here; error
/// tokens flow through to the output, which patches them back to real Excel
/// error cells.
fn ensure_named_summary_formula_cache(
    sheet: &SheetDump,
    bounds: NamedRegionBounds,
    scope: &str,
) -> Result<()> {
    anyhow::ensure!(
        sheet.formula_status == "read_by_calamine",
        "无法确认{scope}的公式：{}",
        sheet.name
    );
    for address in sheet.formulas.keys() {
        let (row, column) =
            parse_a1(address).with_context(|| format!("公式坐标无效：{address}"))?;
        if row < bounds.start_row
            || row > bounds.end_row
            || column < bounds.start_column
            || column > bounds.end_column
        {
            continue;
        }
        let value = sheet.values.get(address);
        anyhow::ensure!(
            value.is_some_and(|value| !value.is_null()),
            "{scope}公式 {}!{} 没有可用的已保存结果；请先计算并保存工作簿",
            sheet.name,
            address
        );
    }
    Ok(())
}

fn named_summary_header_labels(
    sheet: &SheetDump,
    bounds: NamedRegionBounds,
) -> Result<Vec<String>> {
    anyhow::ensure!(
        sheet.merge_status == "read_by_calamine",
        "无法确认模板工作表 {:?} 的合并单元格",
        sheet.name
    );
    ensure_named_summary_formula_cache(sheet, bounds, "模板表头")?;
    let mut labels = Vec::new();
    for column in bounds.start_column..=bounds.end_column {
        let mut parts = Vec::new();
        for row in bounds.start_row..=bounds.end_row {
            let address = format!("{}{}", column_letters(column), row);
            let value = cell_at_or_merged(sheet, &address);
            let text = match value.get("type").and_then(serde_json::Value::as_str) {
                // 日期表头按用户口径只写日期（`yyyy-MM-dd`），与按批注汇总一致。
                Some("datetime_serial") => value["value"]
                    .as_f64()
                    .and_then(datetime_serial_date_text)
                    .unwrap_or_default(),
                Some("datetime_iso") => {
                    datetime_iso_date_text(value["value"].as_str().unwrap_or_default())
                        .unwrap_or_default()
                }
                Some("number" | "integer") => value["value"]
                    .as_f64()
                    .map(|number| {
                        let mut text = number.to_string();
                        if !text.contains('.') && !text.contains('e') && !text.contains('E') {
                            text.push_str(".0");
                        }
                        text
                    })
                    .unwrap_or_default(),
                Some("error" | "duration_iso") => {
                    anyhow::bail!("模板表头 {}!{} 含不支持的值类型", sheet.name, address)
                }
                _ => probe_text(&value),
            };
            if !text.is_empty() {
                parts.push(text);
            }
        }
        labels.push(parts.join("_"));
    }
    Ok(labels)
}

fn extract_named_sheet_rows(
    spec: &NamedSheetSpec,
    source_sheet: &SheetDump,
    workbook_name: &str,
    extra_values: &[serde_json::Value],
) -> Result<Vec<NamedSummaryRow>> {
    anyhow::ensure!(
        extra_values.len() == spec.extra_fields.len(),
        "附加字段值与表头数量不一致"
    );
    let mut result = Vec::new();
    for group in &spec.groups {
        for (bounds, dynamic) in [(group.fixed_rows, false), (group.any_rows, true)] {
            let Some(bounds) = bounds else {
                continue;
            };
            let end_row = if dynamic {
                last_named_region_value_row(source_sheet, bounds)
                    .unwrap_or(bounds.start_row.saturating_sub(1))
            } else {
                bounds.end_row
            };
            if end_row < bounds.start_row {
                continue;
            }
            // 固定行区域会为区域内每一行都输出（含空行）。若整个区域没有任何
            // 数据，说明这个源工作表只是字段容器（例如 Meta 表被兜底路由
            // 兜进来），输出一串空行没有意义，整块跳过。
            if !dynamic && !named_region_has_any_data(source_sheet, bounds) {
                continue;
            }
            ensure_named_summary_formula_cache(
                source_sheet,
                NamedRegionBounds { end_row, ..bounds },
                "汇总区域",
            )?;
            for row in bounds.start_row..=end_row {
                let mut values = vec![
                    serde_json::Value::Null;
                    spec.output_headers.len() + extra_values.len() + 2
                ];
                values[0] = serde_json::Value::String(workbook_name.to_owned());
                values[1] = serde_json::Value::String(source_sheet.name.clone());
                values[2..2 + extra_values.len()].clone_from_slice(extra_values);
                let mut has_data = false;
                for column in bounds.start_column..=bounds.end_column {
                    let address = format!("{}{}", column_letters(column), row);
                    let value = source_sheet
                        .values
                        .get(&address)
                        .cloned()
                        .unwrap_or(serde_json::Value::Null);
                    has_data |= named_region_cell_has_data(&value);
                    let position = spec.field_positions[&(group.id.clone(), column)];
                    values[position + 2 + extra_values.len()] = value;
                }
                // 固定行区域：区域内每一行都输出，数据为空就留空行——用户要靠
                // 行数核对报表数量、及时发现漏提取；动态（任意行）区域的结束行
                // 由最后一个有数据的行决定，空行没有意义，仍然跳过。
                if dynamic && !has_data {
                    continue;
                }
                result.push(NamedSummaryRow {
                    group_order: group.order,
                    values,
                });
            }
        }
    }
    Ok(result)
}

/// 区域内是否存在任何有数据的单元格。
fn named_region_has_any_data(sheet: &SheetDump, bounds: NamedRegionBounds) -> bool {
    sheet.values.iter().any(|(address, value)| {
        let Some((row, column)) = parse_a1(address) else {
            return false;
        };
        row >= bounds.start_row
            && row <= bounds.end_row
            && column >= bounds.start_column
            && column <= bounds.end_column
            && named_region_cell_has_data(value)
    }) || sheet.formulas.keys().any(|address| {
        parse_a1(address).is_some_and(|(row, column)| {
            row >= bounds.start_row
                && row <= bounds.end_row
                && column >= bounds.start_column
                && column <= bounds.end_column
        })
    })
}

fn last_named_region_value_row(sheet: &SheetDump, bounds: NamedRegionBounds) -> Option<usize> {
    sheet
        .values
        .iter()
        .filter_map(|(address, value)| {
            let (row, column) = parse_a1(address)?;
            (column >= bounds.start_column
                && column <= bounds.end_column
                && row >= bounds.start_row
                && named_region_cell_has_data(value))
            .then_some(row)
        })
        .chain(sheet.formulas.keys().filter_map(|address| {
            let (row, column) = parse_a1(address)?;
            (column >= bounds.start_column
                && column <= bounds.end_column
                && row >= bounds.start_row)
                .then_some(row)
        }))
        .max()
}

fn named_region_cell_has_data(value: &serde_json::Value) -> bool {
    if value.is_null() {
        return false;
    }
    match value.get("type").and_then(serde_json::Value::as_str) {
        Some("string") => value
            .get("value")
            .and_then(serde_json::Value::as_str)
            .is_some_and(|text| !text.is_empty()),
        Some("empty") | Some("blank") => false,
        _ => true,
    }
}

fn supported(path: &Path) -> bool {
    is_xlsx_or_xlsm(path) || (cfg!(windows) && is_legacy_xls(path))
}

fn is_legacy_xls(path: &Path) -> bool {
    path.extension()
        .is_some_and(|ext| ext.eq_ignore_ascii_case("xls"))
}

fn named_range_source_supported(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| {
            matches!(
                extension.to_ascii_lowercase().as_str(),
                "xls" | "xlsx" | "xlsm"
            )
        })
}

fn named_validation_source_supported(path: &Path) -> bool {
    named_range_source_supported(path) && !(cfg!(target_os = "linux") && is_legacy_xls(path))
}
fn is_xlsx_or_xlsm(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| matches!(extension.to_ascii_lowercase().as_str(), "xlsx" | "xlsm"))
}

pub(crate) fn excel_error_value(reader_value: &str) -> Result<&'static str> {
    match reader_value {
        // excel_reader 自 2026-11 起改用 calamine Display 输出规范文本
        // （#DIV/0! 等）；旧数据/旧夹具仍是 Debug 变体名（Div0 等），两种都收。
        "Div0" | "#DIV/0!" => Ok("#DIV/0!"),
        "NA" | "#N/A" => Ok("#N/A"),
        "Name" | "#NAME?" => Ok("#NAME?"),
        "Null" | "#NULL!" => Ok("#NULL!"),
        "Num" | "#NUM!" => Ok("#NUM!"),
        "Ref" | "#REF!" => Ok("#REF!"),
        "Value" | "#VALUE!" => Ok("#VALUE!"),
        other => anyhow::bail!("unsupported Calamine error value {other:?} in summary"),
    }
}

fn staging_path_for(output: &Path) -> Result<PathBuf> {
    let file_name = output
        .file_name()
        .context("summary output path has no filename")?
        .to_string_lossy();
    for _ in 0..1000 {
        let sequence = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let candidate = output.with_file_name(format!(
            ".{file_name}.{}.{}.staging",
            std::process::id(),
            sequence
        ));
        if !candidate.exists() {
            return Ok(candidate);
        }
    }
    anyhow::bail!("cannot reserve a staging file beside {}", output.display())
}

pub(crate) fn patch_error_cells(
    source: &Path,
    output: &Path,
    errors: &[PendingErrorCell],
) -> Result<()> {
    write_error_cell_patch(source, output, errors)?;
    let result = read_workbook(output)
        .with_context(|| format!("reopen patched summary workbook {}", output.display()))
        .and_then(|dump| validate_error_cells(&dump, errors));
    if result.is_err() {
        let _ = fs::remove_file(output);
    }
    result
}

fn write_error_cell_patch(source: &Path, output: &Path, errors: &[PendingErrorCell]) -> Result<()> {
    anyhow::ensure!(
        !errors.is_empty(),
        "no error cells requested for OOXML patch"
    );
    let mut output_created = false;
    let result = (|| -> Result<()> {
        let replacements = {
            let mut archive = ZipArchive::new(fs::File::open(source)?)
                .with_context(|| format!("open staged XLSX {}", source.display()))?;
            let mut errors_by_sheet: BTreeMap<&str, Vec<PendingErrorCell>> = BTreeMap::new();
            for error in errors {
                errors_by_sheet
                    .entry(&error.sheet_name)
                    .or_default()
                    .push(error.clone());
            }
            let mut replacements = BTreeMap::new();
            for (sheet_name, sheet_errors) in errors_by_sheet {
                let part = resolve_summary_worksheet_part(&mut archive, sheet_name)?;
                let original = read_zip_part(&mut archive, &part)?;
                let replacement = patch_worksheet_error_cells(&original, &sheet_errors)?;
                anyhow::ensure!(
                    replacements.insert(part.clone(), replacement).is_none(),
                    "multiple worksheets resolve to the same package part {part}"
                );
            }
            replacements
        };

        let target = OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(output)
            .with_context(|| format!("create patched summary {}", output.display()))?;
        output_created = true;
        let mut writer = ZipWriter::new(target);
        let mut archive = ZipArchive::new(fs::File::open(source)?)?;
        let mut patched_parts = BTreeSet::new();
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index)?;
            let name = entry.name().to_owned();
            let mut options = SimpleFileOptions::default().compression_method(entry.compression());
            if let Some(modified) = entry.last_modified() {
                options = options.last_modified_time(modified);
            }
            if entry.is_dir() {
                writer.add_directory(name, options)?;
                continue;
            }
            writer.start_file(&name, options)?;
            if let Some(replacement) = replacements.get(&name) {
                writer.write_all(replacement)?;
                patched_parts.insert(name);
            } else {
                std::io::copy(&mut entry, &mut writer)?;
            }
        }
        anyhow::ensure!(
            patched_parts.len() == replacements.len(),
            "expected to patch {} summary worksheet parts, patched {}",
            replacements.len(),
            patched_parts.len()
        );
        writer.finish()?;
        Ok(())
    })();
    if result.is_err() && output_created {
        let _ = fs::remove_file(output);
    }
    result
}

fn resolve_summary_worksheet_part(
    archive: &mut ZipArchive<fs::File>,
    sheet_name: &str,
) -> Result<String> {
    let workbook = read_zip_part(archive, "xl/workbook.xml")?;
    let relationships = read_zip_part(archive, "xl/_rels/workbook.xml.rels")?;
    let workbook_text = std::str::from_utf8(&workbook).context("workbook.xml must be UTF-8")?;
    let relationships_text =
        std::str::from_utf8(&relationships).context("workbook relationships must be UTF-8")?;
    let workbook_doc = roxmltree::Document::parse(workbook_text).context("parse workbook.xml")?;
    let relationships_doc =
        roxmltree::Document::parse(relationships_text).context("parse workbook relationships")?;
    resolve_summary_worksheet_part_in(&workbook_doc, &relationships_doc, sheet_name)
}

fn resolve_summary_worksheet_part_in(
    workbook_doc: &roxmltree::Document<'_>,
    relationships_doc: &roxmltree::Document<'_>,
    sheet_name: &str,
) -> Result<String> {
    let sheet = workbook_doc
        .root()
        .descendants()
        .find(|node| {
            is_xml_element(*node, SPREADSHEET_MAIN_NS, "sheet")
                && node.attribute("name") == Some(sheet_name)
        })
        .with_context(|| format!("generated summary worksheet {sheet_name:?} is missing"))?;
    let relationship_id = sheet
        .attribute((OFFICE_REL_NS, "id"))
        .context("summary worksheet relationship id is missing")?;
    let relationship = relationships_doc
        .root()
        .descendants()
        .find(|node| {
            is_xml_element(*node, PACKAGE_REL_NS, "Relationship")
                && node.attribute("Id") == Some(relationship_id)
        })
        .context("summary worksheet relationship is missing")?;
    anyhow::ensure!(
        relationship.attribute("TargetMode") != Some("External"),
        "summary worksheet relationship cannot be external"
    );
    let relationship_type = relationship
        .attribute("Type")
        .context("summary worksheet relationship type is missing")?;
    anyhow::ensure!(
        relationship_type.ends_with("/worksheet"),
        "summary worksheet relationship targets a non-worksheet part"
    );
    let target = relationship
        .attribute("Target")
        .context("summary worksheet relationship target is missing")?;
    normalize_package_target(target)
}

fn normalize_package_target(target: &str) -> Result<String> {
    anyhow::ensure!(
        !target.contains('\\'),
        "OOXML relationship target uses an invalid separator"
    );
    let joined = if target.starts_with('/') {
        target.trim_start_matches('/').to_owned()
    } else {
        format!("xl/{target}")
    };
    let mut parts = Vec::new();
    for part in joined.split('/') {
        match part {
            "" | "." => {}
            ".." => {
                anyhow::ensure!(
                    parts.pop().is_some(),
                    "OOXML relationship target escapes the package root"
                );
            }
            value => parts.push(value),
        }
    }
    anyhow::ensure!(!parts.is_empty(), "OOXML relationship target is empty");
    Ok(parts.join("/"))
}

fn read_zip_part(archive: &mut ZipArchive<fs::File>, name: &str) -> Result<Vec<u8>> {
    let mut entry = archive
        .by_name(name)
        .with_context(|| format!("XLSX package is missing {name}"))?;
    let mut bytes = Vec::new();
    entry
        .read_to_end(&mut bytes)
        .with_context(|| format!("read XLSX package part {name}"))?;
    Ok(bytes)
}

fn patch_worksheet_error_cells(xml: &[u8], errors: &[PendingErrorCell]) -> Result<Vec<u8>> {
    let source = std::str::from_utf8(xml).context("worksheet XML must be UTF-8")?;
    let document = roxmltree::Document::parse(source).context("parse summary worksheet XML")?;
    let root = document.root_element();
    anyhow::ensure!(
        is_xml_element(root, SPREADSHEET_MAIN_NS, "worksheet"),
        "expected a SpreadsheetML worksheet"
    );
    let sheet_data = root
        .children()
        .find(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "sheetData"))
        .context("summary worksheet has no sheetData")?;
    let prefix = root.lookup_prefix(SPREADSHEET_MAIN_NS);
    let cell_tag = xml_local_name(prefix, "c");
    let value_tag = xml_local_name(prefix, "v");
    let mut edits = Vec::with_capacity(errors.len());
    let mut seen = BTreeSet::new();

    for error in errors {
        anyhow::ensure!(
            seen.insert(error.address.as_str()),
            "duplicate error cell {}",
            error.address
        );
        let (row_number, column_number) = parse_a1(&error.address)
            .with_context(|| format!("invalid summary error cell {}", error.address))?;
        let row_text = row_number.to_string();
        let row = sheet_data
            .children()
            .find(|node| {
                is_xml_element(*node, SPREADSHEET_MAIN_NS, "row")
                    && node.attribute("r") == Some(row_text.as_str())
            })
            .with_context(|| format!("summary output row {row_number} is missing"))?;
        let mut markup = format!(
            "<{cell_tag} r=\"{}\" t=\"e\"><{value_tag}>{}</{value_tag}></{cell_tag}>",
            error.address, error.excel_value
        );
        let mut last_cell = None;
        let mut insertion = None;
        let mut replacement = None;
        for cell in row
            .children()
            .filter(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "c"))
        {
            let cell_address = cell
                .attribute("r")
                .context("summary output contains a cell without an address")?;
            let (_, cell_column) = parse_a1(cell_address)
                .with_context(|| format!("invalid summary output cell {cell_address}"))?;
            if cell_address == error.address {
                // The area-extraction writer stores the error text as a plain
                // string before this patch step, so an existing non-typed cell
                // is converted in place; a real typed error means a genuine
                // double write and stays a hard failure.
                anyhow::ensure!(
                    cell.attribute("t") != Some("e"),
                    "summary error cell {} already contains a typed error",
                    error.address
                );
                // Converting the value type must retain the writer's style.
                if let Some(style) = cell.attribute("s") {
                    let index: u32 = style.parse().context("invalid error-cell style index")?;
                    markup = format!(
                        "<{cell_tag} r=\"{}\" s=\"{index}\" t=\"e\"><{value_tag}>{}</{value_tag}></{cell_tag}>",
                        error.address, error.excel_value
                    );
                }
                replacement = Some(cell.range());
                break;
            }
            if cell_column > column_number {
                insertion = Some(cell.range().start);
                break;
            }
            last_cell = Some(cell);
        }
        if let Some(range) = replacement {
            edits.push((range.start, range.end, column_number, markup));
            continue;
        }
        let offset = insertion
            .or_else(|| last_cell.map(|cell| cell.range().end))
            .with_context(|| format!("summary output row {row_number} has no cell anchor"))?;
        edits.push((offset, offset, column_number, markup));
    }

    edits.sort_by(|left, right| {
        right
            .0
            .cmp(&left.0)
            .then_with(|| right.1.cmp(&left.1))
            .then_with(|| right.2.cmp(&left.2))
    });
    let mut patched = source.to_owned();
    for (start, end, _, markup) in edits {
        patched.replace_range(start..end, &markup);
    }
    roxmltree::Document::parse(&patched).context("validate patched summary worksheet XML")?;
    Ok(patched.into_bytes())
}

fn validate_error_cells(dump: &WorkbookDump, errors: &[PendingErrorCell]) -> Result<()> {
    for error in errors {
        let sheet = dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == error.sheet_name)
            .with_context(|| {
                format!(
                    "reopened summary worksheet {:?} is missing",
                    error.sheet_name
                )
            })?;
        let cell = sheet
            .values
            .get(&error.address)
            .with_context(|| format!("patched summary error cell {} is missing", error.address))?;
        anyhow::ensure!(
            cell.get("type").and_then(serde_json::Value::as_str) == Some("error")
                && cell.get("value").and_then(serde_json::Value::as_str)
                    == Some(error.reader_value.as_str()),
            "patched summary error cell {} did not round trip: {cell}",
            error.address
        );
    }
    Ok(())
}

fn is_xml_element(node: roxmltree::Node<'_, '_>, namespace: &str, local_name: &str) -> bool {
    node.is_element()
        && node.tag_name().name() == local_name
        && node.tag_name().namespace() == Some(namespace)
}

fn xml_local_name(prefix: Option<&str>, name: &str) -> String {
    match prefix {
        Some(prefix) => format!("{prefix}:{name}"),
        None => name.to_owned(),
    }
}
fn summary_bounds(extent: &WorksheetExtent) -> (usize, usize, usize, usize) {
    if extent.max_row == 0 || extent.max_column == 0 {
        return (1, 1, 1, 1);
    }
    (
        extent.min_row.max(1),
        extent.min_column.max(1),
        extent.max_row,
        extent.max_column,
    )
}
fn parse_merged_ranges(merges: &[String]) -> Result<Vec<(usize, usize, usize, usize)>> {
    merges
        .iter()
        .map(|reference| {
            let normalized = reference.replace('$', "");
            let (start, end) = normalized
                .split_once(':')
                .unwrap_or((normalized.as_str(), normalized.as_str()));
            let (start_row, start_column) =
                parse_a1(start).with_context(|| format!("invalid merged range start {start:?}"))?;
            let (end_row, end_column) =
                parse_a1(end).with_context(|| format!("invalid merged range end {end:?}"))?;
            anyhow::ensure!(
                start_row <= end_row && start_column <= end_column,
                "merged range has reversed bounds: {reference:?}"
            );
            Ok((start_row, start_column, end_row, end_column))
        })
        .collect()
}
fn is_merged_non_anchor(
    merges: &[(usize, usize, usize, usize)],
    row: usize,
    column: usize,
) -> bool {
    merges
        .iter()
        .any(|(min_row, min_column, max_row, max_column)| {
            row >= *min_row
                && row <= *max_row
                && column >= *min_column
                && column <= *max_column
                && (row != *min_row || column != *min_column)
        })
}
fn parse_a1(address: &str) -> Option<(usize, usize)> {
    let index = address.find(|c: char| c.is_ascii_digit())?;
    let col = address[..index].chars().try_fold(0usize, |v, c| {
        v.checked_mul(26)?
            .checked_add(c.to_ascii_uppercase() as usize - 'A' as usize + 1)
    })?;
    Some((address[index..].parse().ok()?, col))
}
fn column_letters(mut col: usize) -> String {
    let mut out = String::new();
    while col > 0 {
        out.insert(0, (b'A' + ((col - 1) % 26) as u8) as char);
        col = (col - 1) / 26;
    }
    out
}

/// Calamine recognizes some locale-specific built-in number formats as dates
/// that OpenPyXL 3.1.5 leaves as ordinary numbers (for example built-in format
/// ID 31). The used-range summary mirrors PyCode's `data_only=True` value
/// semantics: only retain Calamine's datetime interpretation when OOXML
/// exposes a format code that OpenPyXL can interpret as a date.
fn normalize_unknown_datetime_formats_for_openpyxl(
    path: &Path,
    workbook: &mut WorkbookDump,
) -> Result<usize> {
    let requests = workbook
        .sheets
        .iter()
        .flat_map(|sheet| {
            sheet.values.iter().filter_map(|(cell_reference, value)| {
                (value.get("type").and_then(serde_json::Value::as_str) == Some("datetime_serial"))
                    .then(|| CellNumberFormatRequest {
                        sheet_name: sheet.name.clone(),
                        cell_reference: cell_reference.clone(),
                    })
            })
        })
        .collect::<Vec<_>>();
    if requests.is_empty() {
        return Ok(0);
    }

    let formats = read_xlsx_effective_cell_number_formats(path, &requests)
        .with_context(|| format!("read date cell number formats from {}", path.display()))?;
    Ok(normalize_unknown_datetime_formats(workbook, &formats))
}

fn normalize_unknown_datetime_formats(
    workbook: &mut WorkbookDump,
    formats: &[EffectiveCellNumberFormatInfo],
) -> usize {
    let mut normalized = 0;
    for format in formats.iter().filter(|format| format.format_code.is_none()) {
        let Some(sheet) = workbook
            .sheets
            .iter_mut()
            .find(|sheet| sheet.name == format.sheet_name)
        else {
            continue;
        };
        let Some(value) = sheet.values.get_mut(&format.cell_reference) else {
            continue;
        };
        if value.get("type").and_then(serde_json::Value::as_str) != Some("datetime_serial") {
            continue;
        }
        let Some(serial) = value.get("value").and_then(serde_json::Value::as_f64) else {
            continue;
        };
        *value = if serial.is_finite()
            && serial.fract() == 0.0
            && serial >= i64::MIN as f64
            && serial <= i64::MAX as f64
        {
            serde_json::json!({ "type": "integer", "value": serial as i64 })
        } else {
            serde_json::json!({ "type": "number", "value": serial })
        };
        normalized += 1;
    }
    normalized
}

/// Calamine keeps numeric date cells on the source workbook's date epoch, so
/// serials read from a 1904-date-system workbook must shift by 1462 days
/// before they are written into the summary's fresh 1900-epoch workbook.
/// PyCode reaches the same result because openpyxl reads epoch-aware datetimes.
fn shift_datetime_serials_to_1900_epoch(dump: &mut excel_reader::WorkbookDump) {
    const DAY_SHIFT_1904_TO_1900: f64 = 1462.0;
    for sheet in &mut dump.sheets {
        for value in sheet.values.values_mut() {
            if value.get("type").and_then(serde_json::Value::as_str) != Some("datetime_serial") {
                continue;
            }
            if let Some(serial) = value.get("value").and_then(serde_json::Value::as_f64) {
                *value = serde_json::json!({
                    "type": "datetime_serial",
                    "value": serial + DAY_SHIFT_1904_TO_1900,
                });
            }
        }
    }
}

fn write_probe_value(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    value: &serde_json::Value,
) -> Result<()> {
    let kind = value
        .get("type")
        .and_then(serde_json::Value::as_str)
        .unwrap_or("");
    let v = value.get("value").unwrap_or(&serde_json::Value::Null);
    match kind {
        "string" | "error" => {
            ws.write_string(row, col, v.as_str().unwrap_or_default())?;
        }
        "duration_iso" => {
            let text = v.as_str().unwrap_or_default();
            if let Some(serial) = iso_duration_serial(text) {
                let format = Format::new().set_num_format("[h]:mm:ss");
                ws.write_number_with_format(row, col, serial, &format)?;
            } else {
                ws.write_string(row, col, text)?;
            }
        }
        "integer" => {
            ws.write_number(row, col, v.as_i64().unwrap_or_default() as f64)?;
        }
        "datetime_iso" => {
            let text = v.as_str().unwrap_or_default();
            if let Some(serial) = iso_datetime_serial(text) {
                let format = date_format(serial);
                ws.write_number_with_format(row, col, serial, &format)?;
            } else {
                ws.write_string(row, col, text)?;
            }
        }
        "number" => {
            if let Some(n) = v.as_f64() {
                ws.write_number(row, col, n)?;
            }
        }
        "datetime_serial" => {
            if let Some(n) = v.as_f64() {
                let format = date_format(n);
                ws.write_number_with_format(row, col, n, &format)?;
            }
        }
        "boolean" => {
            ws.write_boolean(row, col, v.as_bool().unwrap_or(false))?;
        }
        _ => {}
    }
    Ok(())
}
fn write_json(ws: &mut Worksheet, row: u32, col: u16, value: &serde_json::Value) -> Result<()> {
    if value
        .get("type")
        .and_then(serde_json::Value::as_str)
        .is_some()
    {
        write_probe_value(ws, row, col, value)?;
    } else if value.is_string() {
        ws.write_string(row, col, value.as_str().unwrap_or_default())?;
    } else if value.is_boolean() {
        ws.write_boolean(row, col, value.as_bool().unwrap_or(false))?;
    } else if let Some(number) = value.as_f64() {
        ws.write_number(row, col, number)?;
    }
    Ok(())
}
fn unique_output(dir: &Path, stem: &str) -> Result<PathBuf> {
    for i in 0..10000 {
        let suffix = if i == 0 {
            String::new()
        } else {
            format!("_{i}")
        };
        let path = dir.join(format!("{stem}{suffix}.xlsx"));
        if !path.exists() {
            return Ok(path);
        }
    }
    anyhow::bail!("cannot reserve unique output under {}", dir.display())
}
fn parse_comment_ranges(
    comments: &BTreeMap<String, String>,
    keyword: &str,
    issues: &mut Vec<String>,
) -> Vec<(usize, usize, usize, usize)> {
    let ordered = ordered_comments(comments);
    // PyCode scans comments in row-major order and overwrites each boundary,
    // so the last matching cell wins when a marker is duplicated.
    let mut ids = BTreeSet::new();
    for (address, text) in &ordered {
        if text.contains(keyword) {
            if let Some(id) = first_number(text) {
                ids.insert(id);
            } else {
                issues.push(format!("{address} 的{keyword}批注缺少区域编号"));
            }
        }
    }
    let mut out = Vec::new();
    for id in ids {
        let start = ordered
            .iter()
            .rev()
            .find(|(_, text)| {
                text.replace(' ', "").contains(&format!("{keyword}{id}"))
                    && !text.replace(' ', "").contains(&format!("{keyword}#{id}"))
            })
            .map(|(a, _)| *a);
        let end = ordered
            .iter()
            .rev()
            .find(|(_, text)| text.replace(' ', "").contains(&format!("{keyword}#{id}")))
            .map(|(a, _)| *a);
        match (start, end) {
            (Some(a), Some(b)) => {
                if let (Some((r1, c1)), Some((r2, c2))) = (parse_a1(a), parse_a1(b)) {
                    out.push((r1.min(r2), r1.max(r2), c1.min(c2), c1.max(c2)));
                } else {
                    issues.push(format!("{keyword}{id} 的批注坐标无效（{a}、{b}）"));
                }
            }
            (Some(a), None) => issues.push(format!(
                "{keyword}{id} 缺少结束批注 {keyword}#{id}（起点 {a}）"
            )),
            (None, Some(b)) => issues.push(format!("{keyword}{id} 缺少起始批注（终点 {b}）")),
            (None, None) => issues.push(format!("{keyword}{id} 缺少有效的起止批注")),
        }
    }
    out
}
fn ordered_comments<'a>(comments: &'a BTreeMap<String, String>) -> Vec<(&'a String, &'a String)> {
    let mut ordered = comments.iter().collect::<Vec<_>>();
    ordered.sort_by_key(|(address, _)| parse_a1(address).unwrap_or((usize::MAX, usize::MAX)));
    ordered
}

fn first_number(text: &str) -> Option<usize> {
    let normalized = text.replace('#', "");
    let start = normalized.find(|character: char| character.is_ascii_digit())?;
    normalized[start..]
        .chars()
        .take_while(char::is_ascii_digit)
        .collect::<String>()
        .parse()
        .ok()
}
fn parse_set_name(text: &str) -> Option<String> {
    let (idx, marker_len) = ["set(", "set（"]
        .iter()
        .filter_map(|marker| find_python_set_marker(text, marker))
        .min_by_key(|(idx, _)| *idx)?;
    let rest = text.get(idx + marker_len..)?;
    let end = rest.find([')', '）'])?;
    let name = rest.get(..end)?;
    if name.is_empty() {
        return None;
    }
    Some(name.trim().to_owned())
}

fn find_python_set_marker(text: &str, marker: &str) -> Option<(usize, usize)> {
    for (start, _) in text.char_indices() {
        let mut actual = text[start..].char_indices();
        let mut marker_bytes = 0;
        let mut matched = true;
        for expected in marker.chars() {
            let Some((offset, character)) = actual.next() else {
                matched = false;
                break;
            };
            let same = character == expected
                || (expected.is_ascii_alphabetic() && character == expected.to_ascii_uppercase())
                || (expected == 's' && character == 'ſ');
            if !same {
                matched = false;
                break;
            }
            marker_bytes = offset + character.len_utf8();
        }
        if matched {
            return Some((start, marker_bytes));
        }
    }
    None
}
fn overlay_template_iso_dates(path: &Path, sheets: &mut [SheetDump]) -> Result<()> {
    let max_columns = sheets
        .iter()
        .flat_map(|sheet| sheet.values.keys())
        .filter_map(|address| parse_a1(address).map(|(_, column)| column))
        .max()
        .unwrap_or(1)
        .max(1);
    for date_sheet in read_value_columns_with_iso_dates(path, max_columns)
        .context("read ISO date values from summary template")?
    {
        let Some(sheet) = sheets
            .iter_mut()
            .find(|sheet| sheet.name == date_sheet.name)
        else {
            continue;
        };
        for (address, value) in date_sheet.values {
            if let CellValue::DateTimeIso(value) = value {
                sheet.values.insert(
                    address,
                    serde_json::json!({"type":"datetime_iso", "value":value}),
                );
            }
        }
    }
    Ok(())
}

/// Read only the style metadata needed to distinguish elapsed-time headers from
/// calendar dates. Calamine owns cell-value reading; this narrow OOXML adapter
/// supplements number-format metadata that the shared reader does not expose.
pub(crate) fn read_elapsed_time_cells(
    path: &Path,
    sheets: &[SheetDump],
) -> Result<BTreeMap<String, BTreeSet<String>>> {
    let file = fs::File::open(path).with_context(|| {
        format!(
            "open workbook for elapsed-time metadata: {}",
            path.display()
        )
    })?;
    let mut archive = ZipArchive::new(file).context("open workbook OOXML package")?;
    let Some(styles_part) = resolve_summary_styles_part(&mut archive)? else {
        return Ok(BTreeMap::new());
    };
    let styles_xml = read_zip_part(&mut archive, &styles_part)?;
    let styles_text =
        std::str::from_utf8(&styles_xml).context("workbook styles.xml must be UTF-8")?;
    let duration_styles = parse_elapsed_time_cell_styles(styles_text)?;
    if !duration_styles.iter().any(|is_elapsed| *is_elapsed) {
        return Ok(BTreeMap::new());
    }
    read_cells_with_matching_styles(&mut archive, sheets, &duration_styles, "elapsed-time")
}

/// Read cells written with the plain integer number format. Wide-summary uses
/// this format to preserve PyCode's numeric representation for elapsed values;
/// the value reader does not expose number formats, so target-append planning
/// needs this narrow local OOXML supplement to restore the duration marker.
pub(crate) fn read_zero_number_format_cells(
    path: &Path,
    sheets: &[SheetDump],
) -> Result<BTreeMap<String, BTreeSet<String>>> {
    let file = fs::File::open(path).with_context(|| {
        format!(
            "open workbook for number-format metadata: {}",
            path.display()
        )
    })?;
    let mut archive = ZipArchive::new(file).context("open workbook OOXML package")?;
    let Some(styles_part) = resolve_summary_styles_part(&mut archive)? else {
        return Ok(BTreeMap::new());
    };
    let styles_xml = read_zip_part(&mut archive, &styles_part)?;
    let styles_text =
        std::str::from_utf8(&styles_xml).context("workbook styles.xml must be UTF-8")?;
    let zero_styles = parse_zero_number_format_cell_styles(styles_text)?;
    if !zero_styles.iter().any(|is_zero| *is_zero) {
        return Ok(BTreeMap::new());
    }
    read_cells_with_matching_styles(&mut archive, sheets, &zero_styles, "zero number-format")
}

/// Read duration and date-format coordinates in one pass over the selected sheets.
/// The date coordinates also cover Excel serials that Calamine reads as numbers.
pub(crate) fn read_wide_temporal_cells(
    path: &Path,
    sheets: &[SheetDump],
) -> Result<(TemporalCells, TemporalCells)> {
    if sheets.is_empty() {
        return Ok(Default::default());
    }
    let file = fs::File::open(path).with_context(|| {
        format!(
            "open workbook for date and duration formats: {}",
            path.display()
        )
    })?;
    let mut archive = ZipArchive::new(file).context("open workbook OOXML package")?;
    let Some(styles_part) = resolve_summary_styles_part(&mut archive)? else {
        return Ok(Default::default());
    };
    let styles_xml = read_zip_part(&mut archive, &styles_part)?;
    let styles_text =
        std::str::from_utf8(&styles_xml).context("workbook styles.xml must be UTF-8")?;
    let styles = parse_cell_number_format_styles(styles_text, |id, code| {
        let elapsed = is_elapsed_number_format(id, code);
        let date =
            !elapsed && code.map_or_else(|| is_builtin_date_format_id(id), is_openpyxl_date_format);
        (elapsed, date)
    })?;
    let mut elapsed = TemporalCells::new();
    let mut dates = TemporalCells::new();
    if styles.iter().any(|(elapsed, date)| *elapsed || *date) {
        visit_cell_styles(
            &mut archive,
            sheets,
            &styles,
            "date and duration",
            |sheet, address, &(duration, date)| {
                if duration {
                    elapsed
                        .entry(sheet.to_owned())
                        .or_default()
                        .insert(address.to_owned());
                }
                if date {
                    dates
                        .entry(sheet.to_owned())
                        .or_default()
                        .insert(address.to_owned());
                }
            },
        )?;
    }
    Ok((elapsed, dates))
}

type TemporalCells = BTreeMap<String, BTreeSet<String>>;

fn parse_cell_number_format_styles<T>(
    styles_xml: &str,
    classify: impl Fn(u32, Option<&str>) -> T,
) -> Result<Vec<T>> {
    let document = roxmltree::Document::parse(styles_xml).context("parse styles.xml")?;
    let mut custom_formats = BTreeMap::new();
    if let Some(number_formats) = document
        .root()
        .descendants()
        .find(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "numFmts"))
    {
        for number_format in number_formats
            .children()
            .filter(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "numFmt"))
        {
            let Some(id) = number_format.attribute("numFmtId") else {
                continue;
            };
            let id = id
                .parse::<u32>()
                .context("invalid custom number format id")?;
            let code = number_format
                .attribute("formatCode")
                .context("custom number format has no formatCode")?;
            custom_formats.insert(id, code.to_owned());
        }
    }
    let cell_formats = document
        .root()
        .descendants()
        .find(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "cellXfs"))
        .context("styles.xml has no cellXfs collection")?;
    let mut result = Vec::new();
    for format in cell_formats
        .children()
        .filter(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "xf"))
    {
        let id = format
            .attribute("numFmtId")
            .unwrap_or("0")
            .parse::<u32>()
            .context("invalid cell format number format id")?;
        result.push(classify(id, custom_formats.get(&id).map(String::as_str)));
    }
    anyhow::ensure!(!result.is_empty(), "styles.xml cellXfs is empty");
    Ok(result)
}

/// Built-in number format ids that render a date and/or clock time.
///
/// 14-22 是区域相关的日期/时间格式，45-47 是分秒格式，27-36 与 50-58 是
/// 东亚洲历日期格式（含日文年号、中文年月日），Excel 一律按日期显示。
fn is_builtin_date_format_id(id: u32) -> bool {
    matches!(id, 14..=22 | 27..=36 | 45..=47 | 50..=58)
}

/// 自定义格式是否渲染日期或时间（而不是纯数字/文本/累计时长）。
fn is_openpyxl_date_format(format_code: &str) -> bool {
    // 只检查第一个 `;` 分隔的正数段：负数/零/文本段的格式不影响它是不是日期列。
    let first_section = format_code.split(';').next().unwrap_or_default();
    // 累计时长标记（[h]、[mm]、[ss]）按 openpyxl 口径是 timedelta，不是日期。
    if is_openpyxl_timedelta_format(first_section) {
        return false;
    }
    let mut in_quotes = false;
    let mut in_bracket = false;
    let mut chars = first_section.chars().peekable();
    while let Some(ch) = chars.next() {
        match ch {
            '"' => in_quotes = !in_quotes,
            '[' => in_bracket = true,
            ']' => in_bracket = false,
            '\\' => {
                // 转义的下一个字符是字面量，跳过。
                chars.next();
            }
            _ if in_quotes || in_bracket => {}
            'y' | 'Y' | 'm' | 'M' | 'd' | 'D' | 'h' | 'H' | 's' | 'S' => return true,
            _ => {}
        }
    }
    false
}

fn read_cells_with_matching_styles(
    archive: &mut ZipArchive<fs::File>,
    sheets: &[SheetDump],
    matching_styles: &[bool],
    format_description: &str,
) -> Result<BTreeMap<String, BTreeSet<String>>> {
    let mut result = BTreeMap::new();

    visit_cell_styles(
        archive,
        sheets,
        matching_styles,
        format_description,
        |sheet, address, matches| {
            if *matches {
                result
                    .entry(sheet.to_owned())
                    .or_insert_with(BTreeSet::new)
                    .insert(address.to_owned());
            }
        },
    )?;
    Ok(result)
}

fn visit_cell_styles<T>(
    archive: &mut ZipArchive<fs::File>,
    sheets: &[SheetDump],
    styles: &[T],
    format_description: &str,
    mut visit: impl FnMut(&str, &str, &T),
) -> Result<()> {
    let workbook = read_zip_part(archive, "xl/workbook.xml")?;
    let relationships = read_zip_part(archive, "xl/_rels/workbook.xml.rels")?;
    let workbook = roxmltree::Document::parse(std::str::from_utf8(&workbook)?)?;
    let relationships = roxmltree::Document::parse(std::str::from_utf8(&relationships)?)?;
    for sheet in sheets {
        let sheet_part = resolve_summary_worksheet_part_in(&workbook, &relationships, &sheet.name)?;
        let worksheet_xml = read_zip_part(archive, &sheet_part)?;
        let worksheet_text = std::str::from_utf8(&worksheet_xml)
            .with_context(|| format!("worksheet {} must be UTF-8", sheet.name))?;
        let worksheet = roxmltree::Document::parse(worksheet_text).with_context(|| {
            format!(
                "parse worksheet {} for {format_description} metadata",
                sheet.name
            )
        })?;
        for cell in worksheet
            .root()
            .descendants()
            .filter(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "c"))
        {
            let Some(address) = cell.attribute("r") else {
                continue;
            };
            let style_index = cell
                .attribute("s")
                .unwrap_or("0")
                .parse::<usize>()
                .with_context(|| format!("invalid style index on {}!{address}", sheet.name))?;
            let style = styles.get(style_index).with_context(|| {
                format!(
                    "style index {style_index} on {}!{address} is missing from styles.xml",
                    sheet.name
                )
            })?;
            visit(&sheet.name, address, style);
        }
    }
    Ok(())
}

fn resolve_summary_styles_part(archive: &mut ZipArchive<fs::File>) -> Result<Option<String>> {
    let relationships = read_zip_part(archive, "xl/_rels/workbook.xml.rels")?;
    let relationships_text =
        std::str::from_utf8(&relationships).context("workbook relationships must be UTF-8")?;
    let document = roxmltree::Document::parse(relationships_text)
        .context("parse workbook relationships for styles")?;
    let mut matches = document.root().descendants().filter(|node| {
        is_xml_element(*node, PACKAGE_REL_NS, "Relationship")
            && node
                .attribute("Type")
                .is_some_and(|relationship_type| relationship_type.ends_with("/styles"))
    });
    let Some(relationship) = matches.next() else {
        return Ok(None);
    };
    anyhow::ensure!(
        matches.next().is_none(),
        "workbook has multiple styles relationships"
    );
    anyhow::ensure!(
        relationship.attribute("TargetMode") != Some("External"),
        "workbook styles relationship cannot be external"
    );
    let target = relationship
        .attribute("Target")
        .context("workbook styles relationship target is missing")?;
    Ok(Some(normalize_package_target(target)?))
}

fn is_elapsed_number_format(id: u32, code: Option<&str>) -> bool {
    code.map_or(id == 46, is_openpyxl_timedelta_format)
}

fn parse_elapsed_time_cell_styles(styles_xml: &str) -> Result<Vec<bool>> {
    parse_cell_number_format_styles(styles_xml, is_elapsed_number_format)
}

fn parse_zero_number_format_cell_styles(styles_xml: &str) -> Result<Vec<bool>> {
    let document = roxmltree::Document::parse(styles_xml).context("parse styles.xml")?;
    let mut custom_formats = BTreeMap::new();
    if let Some(number_formats) = document
        .root()
        .descendants()
        .find(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "numFmts"))
    {
        for number_format in number_formats
            .children()
            .filter(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "numFmt"))
        {
            let Some(id) = number_format.attribute("numFmtId") else {
                continue;
            };
            let id = id
                .parse::<u32>()
                .context("invalid custom number format id")?;
            let code = number_format
                .attribute("formatCode")
                .context("custom number format has no formatCode")?;
            custom_formats.insert(id, code.to_owned());
        }
    }
    let cell_formats = document
        .root()
        .descendants()
        .find(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "cellXfs"))
        .context("styles.xml has no cellXfs collection")?;
    let mut result = Vec::new();
    for format in cell_formats
        .children()
        .filter(|node| is_xml_element(*node, SPREADSHEET_MAIN_NS, "xf"))
    {
        let id = format
            .attribute("numFmtId")
            .unwrap_or("0")
            .parse::<u32>()
            .context("invalid cell format number format id")?;
        result.push(id == 1 || custom_formats.get(&id).is_some_and(|code| code == "0"));
    }
    anyhow::ensure!(!result.is_empty(), "styles.xml cellXfs is empty");
    Ok(result)
}

pub(crate) fn is_openpyxl_timedelta_format(format_code: &str) -> bool {
    let first_section = format_code.split(';').next().unwrap_or_default();
    let mut remaining = first_section;
    while let Some(open) = remaining.find('[') {
        let after_open = &remaining[open + 1..];
        let Some(close) = after_open.find(']') else {
            return false;
        };
        let token = after_open[..close].to_ascii_lowercase();
        if matches!(token.as_str(), "h" | "hh" | "m" | "mm" | "s" | "ss") {
            return true;
        }
        remaining = &after_open[close + 1..];
    }
    false
}

fn build_column_headers(
    sheet: &SheetDump,
    ranges: &[(usize, usize, usize, usize)],
    elapsed_time_cells: Option<&BTreeSet<String>>,
) -> Vec<String> {
    let mut out = Vec::new();
    for (sr, er, sc, ec) in ranges {
        for col in *sc..=*ec {
            let upper = template_cell_at_or_merged(
                sheet,
                &format!("{}{}", column_letters(col), sr),
                elapsed_time_cells,
            );
            let lower = template_cell_at_or_merged(
                sheet,
                &format!("{}{}", column_letters(col), er),
                elapsed_time_cells,
            );
            let a = probe_text(&upper);
            let b = probe_text(&lower);
            let text = if *sr < *er && !a.is_empty() && !b.is_empty() && a != b {
                format!("{a}_{b}")
            } else if !a.is_empty() {
                a
            } else if !b.is_empty() {
                b
            } else {
                column_letters(col)
            };
            out.push(text);
        }
    }
    out
}
fn cell_at_or_merged(sheet: &SheetDump, address: &str) -> serde_json::Value {
    let Some((row, col)) = parse_a1(address) else {
        return serde_json::Value::Null;
    };
    for range in &sheet.merges {
        let Some((start, end)) = range.split_once(':') else {
            continue;
        };
        if let (Some((r1, c1)), Some((r2, c2))) = (parse_a1(start), parse_a1(end)) {
            if r1.min(r2) <= row && row <= r1.max(r2) && c1.min(c2) <= col && col <= c1.max(c2) {
                return sheet
                    .values
                    .get(&format!("{}{}", column_letters(c1.min(c2)), r1.min(r2)))
                    .cloned()
                    .unwrap_or(serde_json::Value::Null);
            }
        }
    }
    sheet
        .values
        .get(address)
        .cloned()
        .unwrap_or(serde_json::Value::Null)
}

fn template_cell_at_or_merged(
    sheet: &SheetDump,
    address: &str,
    elapsed_time_cells: Option<&BTreeSet<String>>,
) -> serde_json::Value {
    let Some((row, col)) = parse_a1(address) else {
        return serde_json::Value::Null;
    };
    let mut anchor = address.to_owned();
    for range in &sheet.merges {
        let Some((start, end)) = range.split_once(':') else {
            continue;
        };
        if let (Some((r1, c1)), Some((r2, c2))) = (parse_a1(start), parse_a1(end)) {
            if r1.min(r2) <= row && row <= r1.max(r2) && c1.min(c2) <= col && col <= c1.max(c2) {
                anchor = format!("{}{}", column_letters(c1.min(c2)), r1.min(r2));
                break;
            }
        }
    }
    if let Some(formula) = sheet.formulas.get(&anchor) {
        let formula = formula.strip_prefix('=').unwrap_or(formula);
        return serde_json::json!({
            "type": "string",
            "value": format!("={formula}")
        });
    }
    let value = sheet
        .values
        .get(&anchor)
        .cloned()
        .unwrap_or(serde_json::Value::Null);
    if elapsed_time_cells.is_some_and(|cells| cells.contains(&anchor)) {
        if let Some(serial) = numeric_serial_value(&value) {
            return serde_json::json!({"type":"duration_serial", "value":serial});
        }
    }
    value
}

fn numeric_serial_value(value: &serde_json::Value) -> Option<f64> {
    let cell_type = value.get("type")?.as_str()?;
    let cell_value = value.get("value")?;
    match cell_type {
        "datetime_serial" | "number" => cell_value.as_f64(),
        "integer" => cell_value
            .as_i64()
            .map(|integer| integer as f64)
            .or_else(|| cell_value.as_u64().map(|integer| integer as f64)),
        _ => None,
    }
}

fn date_format(_serial: f64) -> Format {
    // openpyxl's data_only read returns date-formatted XLSX cells as midnight
    // datetimes. Appending those values to a new workbook uses this format.
    Format::new().set_num_format("yyyy-mm-dd h:mm:ss")
}

fn iso_datetime_serial(text: &str) -> Option<f64> {
    use chrono::{DateTime, NaiveDate, NaiveDateTime};

    let datetime = DateTime::parse_from_rfc3339(text)
        .map(|datetime| datetime.naive_utc())
        .or_else(|_| NaiveDateTime::parse_from_str(text, "%Y-%m-%dT%H:%M:%S%.f"))
        .or_else(|_| NaiveDateTime::parse_from_str(text, "%Y-%m-%d %H:%M:%S%.f"))
        .or_else(|_| {
            NaiveDate::parse_from_str(text, "%Y-%m-%d")
                .map(|date| date.and_hms_opt(0, 0, 0).expect("valid midnight"))
        })
        .ok()?;
    let epoch = NaiveDate::from_ymd_opt(1899, 12, 30)?.and_hms_opt(0, 0, 0)?;
    let millis = datetime.signed_duration_since(epoch).num_milliseconds();
    Some(millis as f64 / 86_400_000.0)
}

pub(crate) fn iso_duration_serial(text: &str) -> Option<f64> {
    let text = text.strip_prefix('P')?;
    let mut in_time = false;
    let mut number = String::new();
    let mut seconds = 0.0;
    for character in text.chars() {
        if character == 'T' {
            in_time = true;
            continue;
        }
        if character.is_ascii_digit() || character == '.' || character == '-' {
            number.push(character);
            continue;
        }
        let value = number.parse::<f64>().ok()?;
        number.clear();
        let multiplier = match (in_time, character) {
            (false, 'D') => 86_400.0,
            (true, 'H') => 3_600.0,
            (true, 'M') => 60.0,
            (true, 'S') => 1.0,
            _ => return None,
        };
        seconds += value * multiplier;
    }
    if !number.is_empty() {
        return None;
    }
    Some(seconds / 86_400.0)
}
fn probe_text(value: &serde_json::Value) -> String {
    if value.is_null() {
        String::new()
    } else {
        let cell_type = value.get("type").and_then(serde_json::Value::as_str);
        let cell_value = value.get("value").unwrap_or(value);
        match cell_type {
            Some("empty") => String::new(),
            Some("string") | Some("error") => {
                cell_value.as_str().unwrap_or_default().trim().to_owned()
            }
            Some("duration_iso") => {
                let text = cell_value.as_str().unwrap_or_default();
                python_duration_iso_text(text).unwrap_or_else(|| text.trim().to_owned())
            }
            Some("boolean") => python_bool_text(cell_value.as_bool().unwrap_or(false)),
            Some("number") | Some("integer") => python_number_text(cell_value),
            // 表头里的日期只取日期部分（2026-11-09 用户口径）：
            // 原先输出 `2026-03-01 00:00:00`，与「表头是日期」的展示习惯不符。
            // 纯时间值（< 1 天）仍保留时间，否则会落成 1899-12-31。
            Some("datetime_iso") => datetime_iso_date_text(cell_value.as_str().unwrap_or_default())
                .unwrap_or_else(|| {
                    python_datetime_iso_text(cell_value.as_str().unwrap_or_default())
                }),
            Some("datetime_serial") => cell_value
                .as_f64()
                .and_then(datetime_serial_date_text)
                .unwrap_or_default(),
            Some("duration_serial") => cell_value
                .as_f64()
                .and_then(python_duration_serial_text)
                .unwrap_or_default(),
            _ if let Some(text) = value.as_str() => text.trim().to_owned(),
            _ if let Some(boolean) = value.as_bool() => python_bool_text(boolean),
            _ => value.to_string(),
        }
    }
}

/// 日期时间序列号 → `yyyy-MM-dd`；纯时间（< 1 天）→ `HH:MM:SS[.ffffff]`。
fn datetime_serial_date_text(serial: f64) -> Option<String> {
    if !serial.is_finite() || serial < 0.0 {
        return None;
    }
    let milliseconds = (serial * 86_400_000.0).round();
    if milliseconds < 0.0 || milliseconds > i64::MAX as f64 {
        return None;
    }
    let milliseconds = milliseconds as i64;
    const DAY_MILLISECONDS: i64 = 86_400_000;
    if milliseconds < DAY_MILLISECONDS {
        // 当天时刻，沿用 Python `time` 的显示（只到秒，非零微秒才补）。
        let time = python_datetime_serial_text(serial)?;
        return Some(time);
    }
    let days = milliseconds.div_euclid(DAY_MILLISECONDS);
    let time = chrono::NaiveTime::from_num_seconds_from_midnight_opt(
        (milliseconds.rem_euclid(DAY_MILLISECONDS) / 1_000) as u32,
        0,
    )?;
    // Excel 1900 闰年缺陷：序列号 60 是不存在的 1900-02-29。
    let epoch = if days < 60 {
        chrono::NaiveDate::from_ymd_opt(1900, 1, 1)?
    } else {
        chrono::NaiveDate::from_ymd_opt(1899, 12, 30)?
    };
    let date = epoch.checked_add_signed(chrono::Duration::days(if days < 60 {
        days.saturating_sub(1)
    } else {
        days
    }))?;
    let _ = time;
    Some(date.format("%Y-%m-%d").to_string())
}

/// ISO 日期时间 → `yyyy-MM-dd`；解析不出日期时返回 None 交由调用方兜底。
fn datetime_iso_date_text(text: &str) -> Option<String> {
    use chrono::{DateTime, NaiveDate, NaiveDateTime};

    let trimmed = text.trim();
    if trimmed.is_empty() {
        return None;
    }
    if let Ok(date) = NaiveDate::parse_from_str(trimmed, "%Y-%m-%d") {
        return Some(date.format("%Y-%m-%d").to_string());
    }
    if let Ok(datetime) = DateTime::parse_from_rfc3339(trimmed) {
        return Some(datetime.naive_utc().format("%Y-%m-%d").to_string());
    }
    for pattern in ["%Y-%m-%dT%H:%M:%S%.f", "%Y-%m-%d %H:%M:%S%.f"] {
        if let Ok(datetime) = NaiveDateTime::parse_from_str(trimmed, pattern) {
            return Some(datetime.format("%Y-%m-%d").to_string());
        }
    }
    None
}

fn python_bool_text(value: bool) -> String {
    if value {
        "True".to_owned()
    } else {
        "False".to_owned()
    }
}

fn python_number_text(value: &serde_json::Value) -> String {
    if let Some(integer) = value.as_i64() {
        return integer.to_string();
    }
    if let Some(integer) = value.as_u64() {
        return integer.to_string();
    }
    if let Some(number) = value.as_f64() {
        if number.is_finite() && number.fract() == 0.0 && number.abs() <= 9_007_199_254_740_991.0 {
            // Excel stores ordinary integral numeric values without a decimal
            // point, which openpyxl reloads as Python int even when Calamine
            // exposes the value as f64.
            return format!("{number:.0}");
        }
        return python_float_text(number);
    }
    value.to_string()
}

pub(crate) fn python_float_text(number: f64) -> String {
    let absolute = number.abs();
    if absolute >= 1e16 || (absolute != 0.0 && absolute < 1e-4) {
        let representation = format!("{number:?}");
        if let Some((mantissa, exponent)) = representation.split_once('e') {
            if let Ok(exponent) = exponent.parse::<i32>() {
                let mantissa = mantissa.strip_suffix(".0").unwrap_or(mantissa);
                let sign = if exponent < 0 { '-' } else { '+' };
                let magnitude = format!("{:02}", exponent.abs());
                return format!("{mantissa}e{sign}{magnitude}");
            }
        }
        return representation;
    }

    let mut representation = number.to_string();
    if !representation.contains('.') && !representation.contains('e') {
        representation.push_str(".0");
    }
    representation
}

pub(crate) fn python_duration_iso_text(value: &str) -> Option<String> {
    let serial = iso_duration_serial(value)?;
    python_duration_serial_text(serial)
}

pub(crate) fn python_duration_serial_value(serial: f64) -> Option<f64> {
    Some(python_duration_microseconds(serial)? as f64 / 86_400_000_000.0)
}

pub(crate) fn python_duration_serial_text(serial: f64) -> Option<String> {
    const DAY_MICROSECONDS: i128 = 86_400_000_000;
    const SECOND_MICROSECONDS: i128 = 1_000_000;
    let rounded_microseconds = python_duration_microseconds(serial)?;

    let days = rounded_microseconds.div_euclid(DAY_MICROSECONDS);
    let day_microseconds = rounded_microseconds.rem_euclid(DAY_MICROSECONDS);
    let hours = day_microseconds / 3_600_000_000;
    let minutes = day_microseconds % 3_600_000_000 / 60_000_000;
    let seconds = day_microseconds % 60_000_000 / SECOND_MICROSECONDS;
    let microseconds = day_microseconds % SECOND_MICROSECONDS;
    let mut time = format!("{hours}:{minutes:02}:{seconds:02}");
    if microseconds != 0 {
        time.push_str(&format!(".{microseconds:06}"));
    }
    if days == 0 {
        Some(time)
    } else {
        let unit = if days == 1 || days == -1 {
            "day"
        } else {
            "days"
        };
        Some(format!("{days} {unit}, {time}"))
    }
}

fn python_duration_microseconds(serial: f64) -> Option<i128> {
    const DAY_MICROSECONDS: i128 = 86_400_000_000;
    const SECOND_MICROSECONDS: i128 = 1_000_000;
    const MAX_TIMEDELTA_DAYS: i128 = 999_999_999;
    let microseconds = (serial * DAY_MICROSECONDS as f64).round_ties_even();
    if !microseconds.is_finite() {
        return None;
    }
    let maximum_microseconds = MAX_TIMEDELTA_DAYS * DAY_MICROSECONDS + DAY_MICROSECONDS - 1;
    let minimum_microseconds = -MAX_TIMEDELTA_DAYS * DAY_MICROSECONDS;
    if microseconds < minimum_microseconds as f64 || microseconds > maximum_microseconds as f64 {
        return None;
    }
    let microseconds = microseconds as i128;

    // openpyxl first builds a timedelta at microsecond precision, then rounds
    // its microsecond component to milliseconds using Python's ties-to-even
    // round(value, -3) behavior.
    let whole_seconds = microseconds.div_euclid(SECOND_MICROSECONDS);
    let subsecond_microseconds = microseconds.rem_euclid(SECOND_MICROSECONDS);
    let milliseconds = subsecond_microseconds / 1_000;
    let submillisecond_microseconds = subsecond_microseconds % 1_000;
    let rounded_milliseconds = milliseconds
        + i128::from(
            submillisecond_microseconds > 500
                || (submillisecond_microseconds == 500 && milliseconds % 2 != 0),
        );
    let rounded_microseconds = whole_seconds * SECOND_MICROSECONDS + rounded_milliseconds * 1_000;
    if rounded_microseconds < minimum_microseconds || rounded_microseconds > maximum_microseconds {
        return None;
    }
    Some(rounded_microseconds)
}

pub(crate) fn python_datetime_iso_text(value: &str) -> String {
    use chrono::{NaiveDate, NaiveDateTime};

    let datetime = NaiveDateTime::parse_from_str(value, "%Y-%m-%dT%H:%M:%S%.f")
        .or_else(|_| NaiveDateTime::parse_from_str(value, "%Y-%m-%d %H:%M:%S%.f"));
    if let Ok(datetime) = datetime {
        return python_naive_datetime_text(datetime);
    }
    if let Ok(date) = NaiveDate::parse_from_str(value, "%Y-%m-%d") {
        return format!("{} 00:00:00", date.format("%Y-%m-%d"));
    }
    value.replace('T', " ")
}

pub(crate) fn python_datetime_serial_text(serial: f64) -> Option<String> {
    use chrono::{Duration, NaiveDate, NaiveTime};

    if !serial.is_finite() {
        return None;
    }
    let milliseconds = (serial * 86_400_000.0).round();
    if milliseconds < i64::MIN as f64 || milliseconds > i64::MAX as f64 {
        return None;
    }
    let milliseconds = milliseconds as i64;
    const DAY_MILLISECONDS: i64 = 86_400_000;
    let days = milliseconds.div_euclid(DAY_MILLISECONDS);
    let day_milliseconds = milliseconds.rem_euclid(DAY_MILLISECONDS);
    let time = NaiveTime::from_num_seconds_from_midnight_opt(
        (day_milliseconds / 1_000) as u32,
        ((day_milliseconds % 1_000) * 1_000_000) as u32,
    )?;

    // openpyxl returns a time object for serials in [0, 1). For modern dates,
    // Excel's 1900-system epoch is 1899-12-30 (including its leap-year quirk).
    if (0..DAY_MILLISECONDS).contains(&milliseconds) {
        return Some(python_time_text(time));
    }
    let epoch = if days < 60 {
        NaiveDate::from_ymd_opt(1900, 1, 1)?
    } else {
        NaiveDate::from_ymd_opt(1899, 12, 30)?
    };
    let date = epoch
        .and_time(time)
        .checked_add_signed(Duration::days(if days < 60 {
            days.saturating_sub(1)
        } else {
            days
        }))?;
    Some(python_naive_datetime_text(date))
}

fn python_naive_datetime_text(datetime: chrono::NaiveDateTime) -> String {
    let mut text = datetime.format("%Y-%m-%d %H:%M:%S").to_string();
    let micros = datetime.and_utc().timestamp_subsec_micros();
    if micros != 0 {
        text.push('.');
        text.push_str(&format!("{micros:06}"));
    }
    text
}

fn python_time_text(time: chrono::NaiveTime) -> String {
    use chrono::Timelike;

    let mut text = time.format("%H:%M:%S").to_string();
    let micros = time.nanosecond() / 1_000;
    if micros != 0 {
        text.push('.');
        text.push_str(&format!("{micros:06}"));
    }
    text
}
fn disambiguate(names: &[String]) -> Vec<String> {
    let mut counts = std::collections::HashMap::new();
    names
        .iter()
        .map(|name| {
            let count = counts.entry(name.clone()).or_insert(0usize);
            *count += 1;
            if *count == 1 {
                name.clone()
            } else {
                format!("{name}_{}", count)
            }
        })
        .collect()
}

fn comment_summary_sheet_names(names: &[String]) -> Vec<String> {
    let mut safe_names = BTreeSet::new();
    let mut created_names = Vec::with_capacity(names.len());
    names
        .iter()
        .map(|name| {
            let safe_name = safe_comment_sheet_name(name, &mut safe_names);
            let created_name = openpyxl_unique_sheet_name(&created_names, &safe_name);
            created_names.push(created_name.clone());
            created_name
        })
        .collect()
}

fn safe_comment_sheet_name(name: &str, used: &mut BTreeSet<String>) -> String {
    let mut sanitized = name
        .trim()
        .chars()
        .map(|character| {
            if matches!(character, ':' | '\\' | '/' | '?' | '*' | '[' | ']') {
                '_'
            } else {
                character
            }
        })
        .take(31)
        .collect::<String>();
    if sanitized.is_empty() {
        sanitized = "Sheet".to_owned();
    }
    if used.insert(sanitized.clone()) {
        return sanitized;
    }

    let base = sanitized.chars().take(28).collect::<String>();
    for suffix in 2usize.. {
        let candidate = format!("{base}_{suffix}")
            .chars()
            .take(31)
            .collect::<String>();
        if used.insert(candidate.clone()) {
            return candidate;
        }
    }
    unreachable!("worksheet names are bounded by Excel's 31-character limit")
}

fn openpyxl_unique_sheet_name(existing_names: &[String], proposed: &str) -> String {
    let proposed_lower = proposed.to_lowercase();
    if existing_names
        .iter()
        .all(|name| name.to_lowercase() != proposed_lower)
    {
        return proposed.to_owned();
    }

    let mut highest_suffix = 0usize;
    for existing in existing_names {
        let existing_lower = existing.to_lowercase();
        if let Some(suffix) = existing_lower.strip_prefix(&proposed_lower) {
            if !suffix.is_empty() && suffix.chars().all(|character| character.is_ascii_digit()) {
                if let Ok(value) = suffix.parse::<usize>() {
                    highest_suffix = highest_suffix.max(value);
                }
            }
        }
    }

    let mut suffix = highest_suffix.saturating_add(1).max(1);
    loop {
        let candidate = format!("{proposed}{suffix}");
        let candidate_lower = candidate.to_lowercase();
        if existing_names
            .iter()
            .all(|name| name.to_lowercase() != candidate_lower)
        {
            return candidate;
        }
        suffix = suffix.saturating_add(1);
        if suffix == usize::MAX {
            unreachable!("finite worksheet collection cannot exhaust numeric suffixes")
        }
    }
}

#[cfg(test)]
mod patch_error_cells_tests {
    use super::*;

    #[test]
    fn typed_error_replacement_preserves_existing_style() -> Result<()> {
        let xml = format!(
            r#"<worksheet xmlns="{SPREADSHEET_MAIN_NS}"><sheetData><row r="12"><c r="AA12" s="7" t="inlineStr"><is><t>#N/A</t></is></c><c r="AB12"><v>42</v></c></row></sheetData></worksheet>"#
        );
        let errors = [PendingErrorCell {
            sheet_name: "Data".into(),
            address: "AA12".into(),
            reader_value: "NA".into(),
            excel_value: "#N/A",
        }];
        let patched = patch_worksheet_error_cells(xml.as_bytes(), &errors)?;
        let document = roxmltree::Document::parse(std::str::from_utf8(&patched)?)?;
        let cell = document
            .descendants()
            .find(|n| n.attribute("r") == Some("AA12"))
            .unwrap();
        assert_eq!(cell.attribute("s"), Some("7"));
        assert_eq!(cell.attribute("t"), Some("e"));
        assert!(std::str::from_utf8(&patched)?.contains("<c r=\"AB12\"><v>42</v></c>"));
        Ok(())
    }

    #[test]
    fn failed_patch_does_not_remove_a_preexisting_output() -> Result<()> {
        let unique = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let root = std::env::temp_dir().join(format!(
            "pytools-summary-patch-{}-{unique}",
            std::process::id()
        ));
        fs::create_dir(&root)?;
        let source = root.join("invalid.xlsx");
        let output = root.join("existing.xlsx");
        fs::write(&source, b"not an xlsx archive")?;
        fs::write(&output, b"existing output")?;
        let errors = [PendingErrorCell {
            sheet_name: "Sheet1".to_owned(),
            address: "A1".to_owned(),
            reader_value: "Div0".to_owned(),
            excel_value: "#DIV/0!",
        }];

        let result = patch_error_cells(&source, &output, &errors);
        let output_bytes = fs::read(&output);
        fs::remove_dir_all(&root)?;

        assert!(result.is_err());
        assert_eq!(output_bytes?, b"existing output");
        Ok(())
    }
}

#[cfg(test)]
mod used_range_datetime_compat_tests {
    use super::*;

    #[test]
    fn unknown_builtin_date_format_matches_openpyxl_numeric_values() {
        let mut workbook = WorkbookDump {
            schema_version: 1,
            reader: "calamine",
            elapsed_ms: 0,
            sheets: vec![SheetDump {
                name: "汇总源".to_owned(),
                values: BTreeMap::from([
                    (
                        "A1".to_owned(),
                        serde_json::json!({"type":"datetime_serial", "value":46295.0}),
                    ),
                    (
                        "A2".to_owned(),
                        serde_json::json!({"type":"datetime_serial", "value":46295.5}),
                    ),
                    (
                        "A3".to_owned(),
                        serde_json::json!({"type":"datetime_serial", "value":46295.0}),
                    ),
                ]),
                formulas: BTreeMap::new(),
                formula_status: "read_by_calamine".to_owned(),
                merges: Vec::new(),
                merge_status: "read_by_calamine".to_owned(),
                comments: BTreeMap::new(),
                comments_status: "read_by_ooxml".to_owned(),
                conditional_formatting: Vec::new(),
                conditional_formatting_status: "read_by_ooxml".to_owned(),
                data_validations: Vec::new(),
                data_validations_status: "read_by_ooxml".to_owned(),
            }],
        };
        let formats = [
            EffectiveCellNumberFormatInfo {
                sheet_name: "汇总源".to_owned(),
                cell_reference: "A1".to_owned(),
                style_index: 1,
                number_format_id: 31,
                format_code: None,
                source: CellNumberFormatSource::Cell,
            },
            EffectiveCellNumberFormatInfo {
                sheet_name: "汇总源".to_owned(),
                cell_reference: "A2".to_owned(),
                style_index: 1,
                number_format_id: 31,
                format_code: None,
                source: CellNumberFormatSource::Cell,
            },
            EffectiveCellNumberFormatInfo {
                sheet_name: "汇总源".to_owned(),
                cell_reference: "A3".to_owned(),
                style_index: 2,
                number_format_id: 14,
                format_code: Some("mm-dd-yy".to_owned()),
                source: CellNumberFormatSource::Cell,
            },
        ];

        assert_eq!(
            normalize_unknown_datetime_formats(&mut workbook, &formats),
            2
        );
        assert_eq!(
            workbook.sheets[0].values["A1"],
            serde_json::json!({"type":"integer", "value":46295})
        );
        assert_eq!(
            workbook.sheets[0].values["A2"],
            serde_json::json!({"type":"number", "value":46295.5})
        );
        assert_eq!(
            workbook.sheets[0].values["A3"],
            serde_json::json!({"type":"datetime_serial", "value":46295.0})
        );
    }
}

#[cfg(test)]
mod comment_region_tests {
    use super::*;

    /// 内置日期格式 id 的判定：日期与时间算，累计时长（46）不算。
    #[test]
    fn builtin_date_format_ids_cover_regional_and_east_asian_variants() {
        for id in [14, 15, 16, 17, 18, 19, 20, 21, 22] {
            assert!(is_builtin_date_format_id(id), "id {id} should be a date");
        }
        // 东亚洲历/年号日期格式。
        for id in [27, 28, 29, 30, 31, 32, 33, 34, 35, 36] {
            assert!(is_builtin_date_format_id(id), "id {id} should be a date");
        }
        for id in [45, 46, 47] {
            assert!(is_builtin_date_format_id(id), "id {id} should be a date");
        }
        for id in [50, 57, 58] {
            assert!(is_builtin_date_format_id(id), "id {id} should be a date");
        }
        // 常规/数字/文本格式不是日期。
        for id in [0, 1, 2, 3, 4, 9, 10, 11, 37, 38, 39, 40, 41, 43, 49] {
            assert!(!is_builtin_date_format_id(id), "id {id} is not a date");
        }
    }

    /// 自定义格式：引号内与方括号内的字母不算日期标记。
    #[test]
    fn custom_date_formats_ignore_quoted_and_bracketed_text() {
        assert!(is_openpyxl_date_format(r#"yyyy"年"m"月"d"日""#));
        assert!(is_openpyxl_date_format("m/d/yyyy"));
        assert!(is_openpyxl_date_format("yyyy-mm-dd hh:mm:ss"));
        // 累计时长不是日期。
        assert!(!is_openpyxl_date_format("[h]:mm:ss"));
        assert!(!is_openpyxl_date_format("[mm]:ss"));
        // 引号里的字面量不是日期标记。
        assert!(!is_openpyxl_date_format(r#"0.00"天""#));
        // 纯数字格式不是日期。
        assert!(!is_openpyxl_date_format("#,##0.00"));
        assert!(!is_openpyxl_date_format("0"));
        // 转义字母不是日期标记。
        assert!(!is_openpyxl_date_format(r"0\m"));
    }

    #[test]
    fn empty_set_capture_is_ignored_but_whitespace_capture_is_retained() {
        assert_eq!(parse_set_name("set()"), None);
        assert_eq!(parse_set_name("set( )"), Some(String::new()));
        assert_eq!(parse_set_name("SET（区域）"), Some("区域".to_owned()));
    }

    #[test]
    fn set_marker_search_uses_original_unicode_byte_offsets() {
        assert_eq!(parse_set_name("İİset(区域)"), Some("区域".to_owned()));
        assert_eq!(parse_set_name("ſet(区域)"), Some("区域".to_owned()));
    }

    #[test]
    fn duplicate_region_markers_use_last_row_major_boundary() {
        let comments = BTreeMap::from([
            ("A2".to_owned(), "行区域1".to_owned()),
            ("A3".to_owned(), "行区域1".to_owned()),
            ("A4".to_owned(), "行区域#1".to_owned()),
            ("A5".to_owned(), "行区域#1".to_owned()),
        ]);

        assert_eq!(
            parse_comment_ranges(&comments, "行区域", &mut Vec::new()),
            vec![(3, 5, 1, 1)]
        );
    }

    #[test]
    fn template_header_text_matches_python_for_empty_and_boolean_values() {
        assert_eq!(probe_text(&serde_json::Value::Null), "");
        assert_eq!(probe_text(&serde_json::json!(true)), "True");
        assert_eq!(probe_text(&serde_json::json!(false)), "False");
        assert_eq!(
            probe_text(&serde_json::json!({"type":"number", "value":10.0})),
            "10"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"number", "value":10.5})),
            "10.5"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"number", "value":1e-5})),
            "1e-05"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"number", "value":1e-7})),
            "1e-07"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"number", "value":1e-4})),
            "0.0001"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"number", "value":1e20})),
            "1e+20"
        );
        // 2026-11-09 用户口径：表头里的日期只输出日期部分。
        assert_eq!(
            probe_text(&serde_json::json!({
                "type":"datetime_iso",
                "value":"2026-06-30T00:00:00.123"
            })),
            "2026-06-30"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"datetime_serial", "value":46203.0})),
            "2026-06-30"
        );
        // 纯时间值仍保留时间，不能落成 1899-12-31。
        assert_eq!(
            probe_text(&serde_json::json!({"type":"datetime_serial", "value":0.5})),
            "12:00:00"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"duration_serial", "value":1.1356495717592594})),
            "1 day, 3:15:20.123000"
        );
        assert_eq!(
            probe_text(&serde_json::json!({
                "type":"duration_iso",
                "value":"P1DT27H15M20.123S"
            })),
            "2 days, 3:15:20.123000"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"duration_iso", "value":"PT0S"})),
            "0:00:00"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"duration_iso", "value":"PT0.0005S"})),
            "0:00:00"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"duration_iso", "value":"PT0.0015S"})),
            "0:00:00.002000"
        );
        assert_eq!(
            probe_text(&serde_json::json!({"type":"duration_iso", "value":"PT0.0025S"})),
            "0:00:00.002000"
        );
    }

    #[test]
    fn elapsed_time_format_detection_matches_openpyxl_markers() {
        assert!(is_openpyxl_timedelta_format("[h]:mm:ss.000"));
        assert!(is_openpyxl_timedelta_format("[$-409][mm]:ss"));
        assert!(is_openpyxl_timedelta_format("[ss].000"));
        assert!(!is_openpyxl_timedelta_format("[Red]h:mm:ss"));
        assert!(!is_openpyxl_timedelta_format("h:mm:ss"));
        assert!(!is_openpyxl_timedelta_format("[d] h:mm:ss"));
        assert!(!is_openpyxl_timedelta_format("General;[h]:mm:ss"));
    }

    #[test]
    fn style_projection_recognizes_builtin_and_custom_elapsed_formats() -> Result<()> {
        let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <numFmts count="2">
                <numFmt numFmtId="164" formatCode="[h]:mm:ss.000"/>
                <numFmt numFmtId="165" formatCode="h:mm:ss"/>
            </numFmts>
            <cellXfs count="4">
                <xf numFmtId="0"/>
                <xf numFmtId="46"/>
                <xf numFmtId="164"/>
                <xf numFmtId="165"/>
            </cellXfs>
        </styleSheet>"#;

        assert_eq!(
            parse_elapsed_time_cell_styles(styles)?,
            vec![false, true, true, false]
        );
        Ok(())
    }

    #[test]
    fn duration_serial_text_matches_python_timedelta_millisecond_rounding() {
        let cases = [
            (1.1356495717592594, "1 day, 3:15:20.123000"),
            (5.787037037037037e-9, "0:00:00"),
            (1.736111111111111e-8, "0:00:00.002000"),
            (2.8935185185185185e-8, "0:00:00.002000"),
            (1.1568287037037038e-5, "0:00:01"),
        ];
        for (serial, expected) in cases {
            assert_eq!(
                python_duration_serial_text(serial).as_deref(),
                Some(expected)
            );
        }
    }

    #[test]
    fn duration_serial_value_matches_python_timedelta_days() {
        let serial = 1.123_456_789;
        let projected = python_duration_serial_value(serial).unwrap();
        assert!((projected - 1.123_456_793_981_481).abs() < 1e-15);
        assert_eq!(python_duration_serial_value(f64::INFINITY), None);
        assert_eq!(python_duration_serial_value(1_000_000_000.0), None);
    }

    #[test]
    fn comment_summary_output_sheet_names_match_python_normalization() {
        let names = vec![
            "  Sales  ".to_owned(),
            "Sales".to_owned(),
            "Regional/summary".to_owned(),
            "   ".to_owned(),
            "A".repeat(32),
            "A".repeat(32),
        ];

        assert_eq!(
            comment_summary_sheet_names(&names),
            vec![
                "Sales".to_owned(),
                "Sales_2".to_owned(),
                "Regional_summary".to_owned(),
                "Sheet".to_owned(),
                "A".repeat(31),
                format!("{}_2", "A".repeat(28)),
            ]
        );

        let case_variant_names = vec![" Region ".to_owned(), "region".to_owned()];
        assert_eq!(
            comment_summary_sheet_names(&case_variant_names),
            vec!["Region".to_owned(), "region1".to_owned()]
        );
    }
}

#[cfg(test)]
mod merged_cell_tests {
    use super::*;

    /// A merged header block renders identically whether only its anchor holds
    /// the label or every cell of the region repeats it. Real bank workbooks
    /// differ exactly here, so structure validation must treat both as equal.
    #[test]
    fn structure_preflight_accepts_repeated_values_inside_a_merge() -> Result<()> {
        let sheet = |a6: Option<&str>| SheetDump {
            name: "存量单位贷款信息".to_owned(),
            values: [
                (
                    "A5".to_owned(),
                    serde_json::json!({"type":"string","value":"借款人证件类型"}),
                ),
                (
                    "A6".to_owned(),
                    match a6 {
                        Some(text) => serde_json::json!({"type":"string","value":text}),
                        None => serde_json::Value::Null,
                    },
                ),
            ]
            .into_iter()
            .filter(|(_, value)| !value.is_null())
            .collect(),
            formulas: BTreeMap::new(),
            formula_status: "read_by_calamine".to_owned(),
            merges: vec!["A5:A26".to_owned()],
            merge_status: "read_by_calamine".to_owned(),
            comments: BTreeMap::new(),
            comments_status: "read_by_calamine".to_owned(),
            conditional_formatting: Vec::new(),
            conditional_formatting_status: "read_by_calamine".to_owned(),
            data_validations: Vec::new(),
            data_validations_status: "read_by_calamine".to_owned(),
        };
        let bounds = NamedRegionBounds {
            start_row: 4,
            end_row: 26,
            start_column: 1,
            end_column: 2,
        };
        let template = sheet(None);
        let repeated = sheet(Some("借款人证件类型"));
        assert!(
            named_summary_structure_preflight(bounds, &template, &repeated)?.is_none(),
            "a repeated merged value must not be reported as a structure mismatch"
        );

        // A genuinely different value in the region still fails.
        let different = sheet(Some("别的字段"));
        assert!(
            named_summary_structure_preflight(bounds, &template, &different)?.is_some(),
            "a different value inside the merge must still be reported"
        );
        Ok(())
    }

    #[test]
    fn merged_range_non_anchor_cells_are_omitted() -> Result<()> {
        let merges = parse_merged_ranges(&["$A$1:$AG$1".to_owned(), "C3:D4".to_owned()])?;

        assert!(!is_merged_non_anchor(&merges, 1, 1));
        assert!(is_merged_non_anchor(&merges, 1, 2));
        assert!(is_merged_non_anchor(&merges, 1, 33));
        assert!(!is_merged_non_anchor(&merges, 1, 34));
        assert!(!is_merged_non_anchor(&merges, 3, 3));
        assert!(is_merged_non_anchor(&merges, 3, 4));
        assert!(is_merged_non_anchor(&merges, 4, 3));
        assert!(is_merged_non_anchor(&merges, 4, 4));
        Ok(())
    }
}

#[cfg(test)]
mod named_range_spec_tests {
    use super::*;

    /// A formula whose saved result is an Excel error token (`#DIV/0!` here)
    /// was calculated and saved; it must not be reported as a missing cache.
    /// Regression: `.xlsx` sources failed with "没有可用的已保存结果" while the
    /// same data as `.xls` passed only because Calamine mapped no formula to
    /// that address, so the cache check never ran.
    #[test]
    fn error_result_counts_as_a_saved_formula_cache() -> Result<()> {
        let mut values = BTreeMap::new();
        values.insert(
            "D12".to_owned(),
            serde_json::json!({"type":"error", "value":"Div0"}),
        );
        let mut formulas = BTreeMap::new();
        formulas.insert("D12".to_owned(), "(C12-B12)/B12".to_owned());
        let sheet = SheetDump {
            name: "1人民币".to_owned(),
            values,
            formulas,
            formula_status: "read_by_calamine".to_owned(),
            merges: Vec::new(),
            merge_status: "read_by_calamine".to_owned(),
            comments: BTreeMap::new(),
            comments_status: "read_by_calamine".to_owned(),
            conditional_formatting: Vec::new(),
            conditional_formatting_status: "read_by_calamine".to_owned(),
            data_validations: Vec::new(),
            data_validations_status: "read_by_calamine".to_owned(),
        };
        let bounds = NamedRegionBounds {
            start_row: 12,
            end_row: 12,
            start_column: 4,
            end_column: 4,
        };
        ensure_named_summary_formula_cache(&sheet, bounds, "汇总区域")?;

        // A formula with no stored result at all is still rejected.
        let mut missing = sheet;
        missing.values.clear();
        assert!(ensure_named_summary_formula_cache(&missing, bounds, "汇总区域").is_err());
        Ok(())
    }

    /// The run summary must name what was skipped; a bare count leaves the
    /// user unable to tell whether the skipped item mattered.
    #[test]
    fn skip_summary_names_the_workbook_and_sheet() {
        let skips = vec![
            NamedRangeSourceSkip {
                file_name: "报告.xls".to_owned(),
                sheet_name: Some("Sheet1".to_owned()),
                reason: "所有汇总区域均没有有效数据行".to_owned(),
            },
            NamedRangeSourceSkip {
                file_name: "另一个.xlsx".to_owned(),
                sheet_name: None,
                reason: "输入格式不受支持".to_owned(),
            },
        ];
        let summary = named_range_skip_summary(&skips);
        assert_eq!(
            summary,
            "跳过 2 个源文件/工作表项：「报告.xls」/「Sheet1」、「另一个.xlsx」"
        );
        assert_eq!(named_range_skip_summary(&[]), "跳过 0 个源文件/工作表项");
    }

    #[test]
    fn named_regions_accept_audit_and_numbered_names() -> Result<()> {
        assert_eq!(
            parse_named_region_name("表头区域_1")?,
            Some((NamedRegionKind::Header, "1".to_owned()))
        );
        assert_eq!(
            parse_named_region_name("固定行汇总区域_12")?,
            Some((NamedRegionKind::FixedRows, "12".to_owned()))
        );
        assert_eq!(
            parse_named_region_name("任意行汇总区域_2")?,
            Some((NamedRegionKind::AnyRows, "2".to_owned()))
        );
        assert_eq!(parse_named_region_name("表结构区域_4")?, None);
        assert_eq!(parse_named_region_name("Print_Area")?, None);
        assert_eq!(
            parse_named_region_name("表头区域")?,
            Some((NamedRegionKind::Header, String::new()))
        );
        assert_eq!(
            parse_named_region_name("表头区域_first")?,
            Some((NamedRegionKind::Header, "first".to_owned()))
        );
        Ok(())
    }

    #[test]
    fn validation_route_kind_identifies_template_source() {
        assert_eq!(named_validation_route_kind(false), "直接模板");
        assert_eq!(named_validation_route_kind(true), "兜底模板");
        assert!(!named_direct_template_matches("模板", "1人民币"));
        assert!(named_direct_template_matches("模板", "模板"));
        assert!(!named_direct_template_matches("兜底模板", "兜底模板"));
    }

    #[test]
    fn validation_results_split_the_error_type_and_keep_zero_padding() {
        assert!(is_named_validation_region_name("校验区域"));
        assert!(is_named_validation_region_name("校验区域_2"));
        assert!(!is_named_validation_region_name("校验区域说明"));

        // “错”后跟具体关键字（校验失败）时，具体关键字提升为错误类型。
        let parsed = parse_named_validation_result(
            "source.xlsx",
            "1人民币",
            "K12",
            "错|校验失败|惠州|人民币|000|111|222",
        )
        .expect("keyword result should be retained");
        assert_eq!(parsed.workbook, "source.xlsx");
        assert_eq!(parsed.worksheet, "1人民币");
        assert_eq!(parsed.address, "K12");
        assert_eq!(parsed.error_type, "校验失败");
        assert_eq!(parsed.texts, ["惠州", "人民币", "000"]);
        assert_eq!(parsed.numbers, ["111", "222", ""]);

        // 笼统“错”后无具体关键字：保持原语义。
        let generic = parse_named_validation_result(
            "source.xlsx",
            "1人民币",
            "K13",
            "错|余额不一致|惠州|人民币|000|111|222",
        )
        .expect("generic error should be retained");
        assert_eq!(generic.error_type, "错");
        assert_eq!(generic.texts, ["余额不一致", "惠州", "人民币"]);
        assert_eq!(generic.numbers, ["000", "111", "222"]);

        let hard = parse_named_validation_result(
            "source.xlsx",
            "2外币",
            "M8",
            "硬性|金额错误|外币|本月|1|2|3",
        )
        .expect("hard error result should be retained");
        assert_eq!(hard.error_type, "硬性");

        let soft = parse_named_validation_result(
            "source.xlsx",
            "2外币",
            "M9",
            "软性|金额复核|外币|本月|4|5|6",
        )
        .expect("soft error result should be retained");
        assert_eq!(soft.error_type, "软性");
        let validation_failed = parse_named_validation_result(
            "source.xlsx",
            "2外币",
            "M10",
            "校验失败|利率不一致|外币|本月|007|008|009",
        )
        .expect("validation failure keyword should be retained");
        assert_eq!(validation_failed.error_type, "校验失败");
        assert_eq!(validation_failed.texts, ["利率不一致", "外币", "本月"]);
        assert_eq!(validation_failed.numbers, ["007", "008", "009"]);

        // “错|校验失败”连写（无分隔）也已由 starts_with 覆盖为“校验失败”优先。
        assert!(
            parse_named_validation_result("source.xlsx", "1人民币", "K13", "通过|无差异").is_none()
        );
    }

    #[test]
    fn validation_template_does_not_require_summary_regions() {
        let template_sheet = SheetDump {
            name: "只校验".to_owned(),
            values: BTreeMap::new(),
            formulas: BTreeMap::new(),
            formula_status: "loaded".to_owned(),
            merges: Vec::new(),
            merge_status: "loaded".to_owned(),
            comments: BTreeMap::new(),
            comments_status: "loaded".to_owned(),
            conditional_formatting: Vec::new(),
            conditional_formatting_status: "loaded".to_owned(),
            data_validations: Vec::new(),
            data_validations_status: "loaded".to_owned(),
        };
        let definition = |name: &str, reference: &str| DefinedNameRecord {
            name: name.to_owned(),
            scope: excel_reader::DefinedNameScope::Workbook,
            raw_reference: reference.to_owned(),
            parse_status: DefinedNameParseStatus::Areas,
            areas: vec![excel_reader::DefinedNameArea {
                sheet_name: "只校验".to_owned(),
                sheet_kind: "worksheet".to_owned(),
                reference: reference
                    .split_once('!')
                    .map(|(_, area)| area.trim_matches('\''))
                    .unwrap_or(reference)
                    .to_owned(),
            }],
        };
        let specs = build_named_validation_sheet_specs(
            &[template_sheet],
            &[
                definition("表结构区域", "'只校验'!$A$1:$A$2"),
                definition("校验区域", "'只校验'!$B$1:$B$2"),
            ],
        )
        .expect("validation-only template should be accepted");
        assert_eq!(specs.len(), 1);
        assert_eq!(specs[0].template_sheet, "只校验");
        assert_eq!(specs[0].structure.len(), 1);
        assert_eq!(specs[0].validation_regions.len(), 1);
    }

    #[test]
    fn region_bounds_normalize_absolute_a1_references() -> Result<()> {
        assert_eq!(
            NamedRegionBounds::from_reference("$AA$12:$AC$30")?,
            NamedRegionBounds {
                start_row: 12,
                start_column: 27,
                end_row: 30,
                end_column: 29,
            }
        );
        Ok(())
    }

    #[test]
    fn dynamic_rows_keep_zero_and_skip_empty_values() {
        assert!(named_region_cell_has_data(&serde_json::json!({
            "type": "number",
            "value": 0
        })));
        assert!(!named_region_cell_has_data(&serde_json::Value::Null));
        assert!(!named_region_cell_has_data(&serde_json::json!({
            "type": "string",
            "value": ""
        })));
        assert!(named_region_cell_has_data(&serde_json::json!({
            "type": "string",
            "value": " "
        })));
    }
}
