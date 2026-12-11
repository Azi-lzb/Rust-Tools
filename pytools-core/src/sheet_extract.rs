//! Pure selection and area-extraction rules for the worksheet extraction flow.
//!
//! File reading and workbook writing remain in their respective adapters; this
//! module keeps the source feature's keyword, range, stitching, and compaction
//! behavior independently testable.

use crate::config::ExtractTask;
use crate::file_commit::{sha256_file, verify_planning_snapshot};
use crate::summary_ops::{
    excel_error_value, is_openpyxl_timedelta_format, iso_duration_serial, patch_error_cells,
    PendingErrorCell, SummaryProgress, SummaryRunEvent,
};
use anyhow::{bail, ensure, Context, Result};
use chrono::{Datelike, Local, NaiveDateTime, Timelike};
use excel_editor::{
    inspect_xlsx_profile, EditOperation, ExcelEditPlan, PreservationRequirement, RangeStyleMode,
    WorkbookFormat,
};
use excel_reader::{
    read_value_columns_with_iso_dates, read_workbook, read_workbook_sheets,
    read_xlsx_cell_number_formats, read_xlsx_worksheet_extents, CellNumberFormatRequest, CellValue,
    SheetValues,
};
use excel_writer::{ExcelDateTime, Format, Workbook};
use serde::Serialize;
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

pub type CellMatrix = Vec<Vec<Option<Value>>>;

const EXCEL_MAX_COLUMNS: usize = 16_384;

/// Statistics from a new-workbook worksheet extraction candidate.
#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize)]
pub struct ExtractSheetsAreaResult {
    pub files: usize,
    pub extracted_sheets: usize,
    pub output_files: usize,
    pub failed_files: usize,
    pub paths: Vec<String>,
}

struct SparseSheet {
    name: String,
    max_row: usize,
    max_column: usize,
    values: BTreeMap<(usize, usize), Value>,
}

struct ExpectedSheet {
    name: String,
    max_row: usize,
    max_column: usize,
    non_empty_cells: usize,
    full_sheet: bool,
}

struct PendingWorkbook {
    path: PathBuf,
    existing_sha256: Option<String>,
    workbook: Workbook,
    sheets: Vec<ExpectedSheet>,
    existing_sheet_names: Vec<String>,
    sheet_names: Vec<String>,
    import_operations: Vec<EditOperation>,
    error_cells: Vec<PendingErrorCell>,
}

struct StagedWorkbook {
    stage_path: PathBuf,
    output_path: PathBuf,
    existing_sha256: Option<String>,
}

struct ExtractSheetsProgressEmitter<'a> {
    started: Instant,
    sequence: usize,
    progress: SummaryProgress,
    callback: &'a mut dyn FnMut(SummaryRunEvent),
}

impl ExtractSheetsProgressEmitter<'_> {
    fn emit(
        &mut self,
        phase: &str,
        status: &str,
        user_message: impl Into<String>,
        file: Option<&Path>,
        stage_elapsed: Option<Duration>,
        components: &[&str],
        actual_engine: Option<&str>,
        error_type: Option<&str>,
    ) {
        self.sequence += 1;
        let raw_message = user_message.into();
        let user_message = crate::run_logging::workbook_sheet_context_message(
            &raw_message,
            file,
            self.progress.current_sheet.as_deref(),
        );
        (self.callback)(SummaryRunEvent {
            sequence: self.sequence,
            timestamp: Local::now().to_rfc3339(),
            phase: phase.to_owned(),
            status: status.to_owned(),
            user_message,
            progress: self.progress.clone(),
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
        });
    }
}

const FULL_AREA_WORDS: &[&str] = &["", "整表", "全部", "全表"];

pub fn normalize_range_spec(text: &str) -> String {
    let mut normalized = text.replace([' ', '\t'], "");
    for separator in ['，', '、', '；', ';'] {
        normalized = normalized.replace(separator, ",");
    }
    normalized.replace('：', ":")
}

pub fn token_to_index(token: &str, is_row: bool) -> usize {
    let token = token.trim();
    if token.is_empty() {
        return 0;
    }
    if token.bytes().all(|byte| byte.is_ascii_digit()) {
        return token.parse().unwrap_or(0);
    }
    if is_row || !token.bytes().all(|byte| byte.is_ascii_alphabetic()) {
        return 0;
    }
    column_number(token)
}

/// Parse the legacy row/column index syntax retained by the source helpers.
pub fn parse_indexes(spec: &str, max_value: usize, is_row: bool) -> Vec<usize> {
    if spec.is_empty() || max_value == 0 {
        return (1..=max_value).collect();
    }

    let mut result = Vec::new();
    for segment in normalize_range_spec(spec).split(',') {
        let segment = segment.trim();
        if segment.is_empty() {
            continue;
        }
        if let Some((start, end)) = segment.split_once(':') {
            let mut start = token_to_index(start, is_row);
            let mut end = token_to_index(end, is_row);
            if start == 0 || end == 0 {
                continue;
            }
            if start > end {
                std::mem::swap(&mut start, &mut end);
            }
            let lower = start.max(1);
            let upper = end.min(max_value);
            if lower <= upper {
                result.extend(lower..=upper);
            }
        } else {
            let index = token_to_index(segment, is_row);
            if (1..=max_value).contains(&index) {
                result.push(index);
            }
        }
    }

    if result.is_empty() {
        return (1..=max_value).collect();
    }
    let mut seen = BTreeSet::new();
    result.retain(|value| seen.insert(*value));
    result
}

pub fn build_exact_name(keywords: &[String]) -> String {
    keywords
        .iter()
        .filter(|keyword| !keyword.trim().is_empty())
        .cloned()
        .collect::<Vec<_>>()
        .join("-")
}

pub fn sheet_matches_all(name: &str, keywords: &[String]) -> bool {
    let name = name.to_lowercase();
    keywords
        .iter()
        .map(|keyword| keyword.trim())
        .filter(|keyword| !keyword.is_empty())
        .all(|keyword| name.contains(&keyword.to_lowercase()))
}

/// Return sheet indices in source order, except an exact joined-name match is
/// promoted to the first result just like the source implementation.
pub fn find_matched_sheets(sheet_names: &[String], keywords: &[String]) -> Vec<usize> {
    let exact = build_exact_name(keywords);
    let exact_index = (!exact.is_empty())
        .then(|| sheet_names.iter().position(|name| name == &exact))
        .flatten();
    let mut matched = Vec::new();
    if let Some(index) = exact_index {
        matched.push(index);
    }
    for (index, name) in sheet_names.iter().enumerate() {
        if Some(index) != exact_index && sheet_matches_all(name, keywords) {
            matched.push(index);
        }
    }
    matched
}

pub fn split_keyword_groups(text: &str) -> Vec<Vec<String>> {
    text.replace('；', ";")
        .split(';')
        .map(|group| {
            group
                .replace('，', ",")
                .split([',', '|'])
                .map(str::trim)
                .filter(|option| !option.is_empty())
                .map(str::to_owned)
                .collect::<Vec<_>>()
        })
        .filter(|group| !group.is_empty())
        .collect()
}

pub fn name_matches_keyword_options(name: &str, keyword_text: &str) -> bool {
    let groups = split_keyword_groups(keyword_text);
    let name = name.to_lowercase();
    groups.iter().all(|group| {
        group
            .iter()
            .any(|option| name.contains(&option.to_lowercase()))
    })
}

pub fn workbook_matches(source_file_name: &str, task: &ExtractTask) -> bool {
    name_matches_keyword_options(source_file_name, &task.workbook_keywords)
}

pub fn name_matches_exclude(name: &str, exclude_keywords: &str) -> bool {
    !exclude_keywords.trim().is_empty() && name_matches_keyword_options(name, exclude_keywords)
}

pub fn find_matched_sheets_for_task(
    sheet_names: &[String],
    sheet_keywords: &str,
    exclude_keywords: &str,
) -> Vec<usize> {
    let mut seen = BTreeSet::new();
    sheet_names
        .iter()
        .enumerate()
        .filter_map(|(index, name)| {
            if !seen.insert(name) {
                return None;
            }
            if name_matches_exclude(name, exclude_keywords)
                || !name_matches_keyword_options(name, sheet_keywords)
            {
                None
            } else {
                Some(index)
            }
        })
        .collect()
}

pub fn sanitize_sheet_name(name: &str) -> String {
    name.chars()
        .map(|character| {
            if matches!(character, ':' | '\\' | '/' | '?' | '*' | '[' | ']') {
                '_'
            } else {
                character
            }
        })
        .take(31)
        .collect()
}

pub fn unique_sheet_name(used_names: &[String], base: &str, fallback_time: &str) -> String {
    let base = sanitize_sheet_name(base);
    if !used_names
        .iter()
        .any(|name| name.eq_ignore_ascii_case(&base))
    {
        return base;
    }
    let root = base.chars().take(28).collect::<String>();
    for index in 2..=100 {
        let candidate = format!("{root}_{index}");
        if !used_names
            .iter()
            .any(|name| name.eq_ignore_ascii_case(&candidate))
        {
            return candidate;
        }
    }
    format!("{root}_{fallback_time}")
}

pub fn is_full_area_spec(spec: &str) -> bool {
    FULL_AREA_WORDS.contains(&spec.trim())
}

pub fn split_area_specs(area_spec: &str) -> Vec<String> {
    let text = area_spec.trim();
    if is_full_area_spec(text) {
        return vec![String::new()];
    }
    let parts = text
        .replace('；', ";")
        .split(';')
        .map(str::trim)
        .filter(|part| !part.is_empty())
        .map(str::to_owned)
        .collect::<Vec<_>>();
    if parts.is_empty() {
        vec![String::new()]
    } else {
        parts
    }
}

/// Parse an A1 cell/range, whole column range, whole row range, or full-sheet
/// marker. Returned row/column indices are one-based to mirror the source.
pub fn parse_area_indexes(
    area_spec: &str,
    max_row: usize,
    max_col: usize,
) -> Option<(Vec<usize>, Vec<usize>)> {
    let area = area_spec.trim().replace([' ', '\t'], "").replace('：', ":");
    if is_full_area_spec(&area) {
        return Some(((1..=max_row).collect(), (1..=max_col).collect()));
    }
    if max_row == 0 || max_col == 0 {
        return Some((Vec::new(), Vec::new()));
    }

    if let Some((start, end)) = area.split_once(':') {
        if let (Some((start_row, start_col)), Some((end_row, end_col))) =
            (parse_cell(start), parse_cell(end))
        {
            let (row_start, row_end) = ordered(start_row, end_row);
            let (col_start, col_end) = ordered(start_col, end_col);
            return Some((
                bounded_range(row_start, row_end, max_row),
                bounded_range(col_start, col_end, max_col),
            ));
        }
        if start.bytes().all(|byte| byte.is_ascii_alphabetic())
            && end.bytes().all(|byte| byte.is_ascii_alphabetic())
            && !start.is_empty()
            && !end.is_empty()
        {
            let (col_start, col_end) = ordered(column_number(start), column_number(end));
            return Some((
                (1..=max_row).collect(),
                bounded_range(col_start, col_end, max_col),
            ));
        }
        if start.bytes().all(|byte| byte.is_ascii_digit())
            && end.bytes().all(|byte| byte.is_ascii_digit())
            && !start.is_empty()
            && !end.is_empty()
        {
            let (row_start, row_end) = ordered(start.parse().ok()?, end.parse().ok()?);
            return Some((
                bounded_range(row_start, row_end, max_row),
                (1..=max_col).collect(),
            ));
        }
        return None;
    }

    if let Some((row, column)) = parse_cell(&area) {
        if row <= max_row && column <= max_col {
            return Some((vec![row], vec![column]));
        }
        return Some((Vec::new(), Vec::new()));
    }
    None
}

pub fn extract_area_values(data: &CellMatrix, area_spec: &str) -> Option<CellMatrix> {
    if data.is_empty() {
        return Some(Vec::new());
    }
    let max_row = data.len();
    let max_col = data.iter().map(Vec::len).max().unwrap_or(0);
    if max_col == 0 {
        return Some(Vec::new());
    }
    let (rows, columns) = parse_area_indexes(area_spec, max_row, max_col)?;
    Some(
        rows.into_iter()
            .map(|row| {
                columns
                    .iter()
                    .map(|column| {
                        data.get(row - 1)
                            .and_then(|source| source.get(column - 1))
                            .cloned()
                            .unwrap_or(None)
                    })
                    .collect()
            })
            .collect(),
    )
}

pub fn stitch_area_values(area_values: &[CellMatrix], stitch_mode: &str) -> CellMatrix {
    if area_values.is_empty() {
        return Vec::new();
    }
    if stitch_mode.trim() == "纵向追加" {
        return area_values.iter().flatten().cloned().collect();
    }

    let max_rows = area_values.iter().map(Vec::len).max().unwrap_or(0);
    let widths = area_values
        .iter()
        .map(|values| values.iter().map(Vec::len).max().unwrap_or(0))
        .collect::<Vec<_>>();
    (0..max_rows)
        .map(|row_index| {
            let mut row = Vec::new();
            for (values, width) in area_values.iter().zip(&widths) {
                if let Some(source_row) = values.get(row_index) {
                    row.extend(source_row.iter().cloned());
                    row.extend(std::iter::repeat_n(
                        None,
                        width.saturating_sub(source_row.len()),
                    ));
                } else {
                    row.extend(std::iter::repeat_n(None, *width));
                }
            }
            row
        })
        .collect()
}

pub fn extract_configured_values(
    data: &CellMatrix,
    area_spec: &str,
    stitch_mode: &str,
) -> Option<CellMatrix> {
    let mut areas = Vec::new();
    for part in split_area_specs(area_spec) {
        areas.push(extract_area_values(data, &part)?);
    }
    if areas.len() == 1 {
        areas.into_iter().next()
    } else {
        Some(stitch_area_values(&areas, stitch_mode))
    }
}

pub fn compact(values: &CellMatrix) -> CellMatrix {
    let rows = values
        .iter()
        .filter(|row| row.iter().any(|value| !is_empty_cell(value.as_ref())))
        .collect::<Vec<_>>();
    if rows.is_empty() {
        return Vec::new();
    }
    let max_columns = rows.iter().map(|row| row.len()).max().unwrap_or(0);
    let keep_columns = (0..max_columns)
        .map(|column| {
            rows.iter().any(|row| {
                row.get(column)
                    .is_some_and(|value| !is_empty_cell(value.as_ref()))
            })
        })
        .collect::<Vec<_>>();
    rows.into_iter()
        .map(|row| {
            keep_columns
                .iter()
                .enumerate()
                .filter_map(|(column, keep)| keep.then(|| row.get(column).cloned().unwrap_or(None)))
                .collect()
        })
        .collect()
}

pub fn is_blank_spec(spec: &str) -> bool {
    spec.trim().is_empty()
}

pub fn is_full_sheet_task(task: &ExtractTask) -> bool {
    is_full_area_spec(&task.area_spec)
}

pub fn output_path_for_task(task: &ExtractTask, output_dir: &Path, default_name: &str) -> PathBuf {
    let folder = task.output_folder.trim();
    let base_dir = if folder.is_empty() {
        output_dir.to_path_buf()
    } else {
        let folder = Path::new(folder);
        if folder.is_absolute() {
            folder.to_path_buf()
        } else {
            output_dir.join(folder)
        }
    };
    let name = if task.output_name.trim().is_empty() {
        default_name.trim()
    } else {
        task.output_name.trim()
    };
    let mut path = PathBuf::from(name);
    match path_suffix(&path) {
        Some(extension) if extension.eq_ignore_ascii_case("xlsx") => {}
        Some(_) => {
            path.set_extension("xlsx");
        }
        None => {
            if let Some(file_name) = path
                .file_name()
                .map(|name| name.to_string_lossy().into_owned())
            {
                path.set_file_name(format!("{file_name}.xlsx"));
            } else {
                path.set_extension("xlsx");
            }
        }
    }
    if !path.is_absolute() {
        base_dir.join(path)
    } else {
        path
    }
}

/// Run value extraction. Existing outputs are appended only when requested.
pub fn run_extract_sheets_area_candidate(
    source_workbooks: &[PathBuf],
    tasks: &[ExtractTask],
    output_dir: &Path,
    append_existing: bool,
    default_output_name: Option<&str>,
) -> Result<ExtractSheetsAreaResult> {
    run_extract_sheets_candidate(
        source_workbooks,
        tasks,
        output_dir,
        append_existing,
        default_output_name,
    )
}

/// Run worksheet value extraction with candidate validation before publication.
pub fn run_extract_sheets_candidate(
    source_workbooks: &[PathBuf],
    tasks: &[ExtractTask],
    output_dir: &Path,
    append_existing: bool,
    default_output_name: Option<&str>,
) -> Result<ExtractSheetsAreaResult> {
    run_extract_sheets_candidate_with_progress(
        source_workbooks,
        tasks,
        output_dir,
        append_existing,
        default_output_name,
        |_| {},
    )
}

pub fn run_extract_sheets_candidate_with_progress<F>(
    source_workbooks: &[PathBuf],
    tasks: &[ExtractTask],
    output_dir: &Path,
    append_existing: bool,
    default_output_name: Option<&str>,
    on_event: F,
) -> Result<ExtractSheetsAreaResult>
where
    F: FnMut(SummaryRunEvent),
{
    run_extract_sheets_candidate_with_options(
        source_workbooks,
        tasks,
        output_dir,
        append_existing,
        default_output_name,
        false,
        on_event,
    )
}

pub fn run_extract_sheets_candidate_with_options<F>(
    source_workbooks: &[PathBuf],
    tasks: &[ExtractTask],
    output_dir: &Path,
    append_existing: bool,
    default_output_name: Option<&str>,
    keep_full_sheet_style: bool,
    mut on_event: F,
) -> Result<ExtractSheetsAreaResult>
where
    F: FnMut(SummaryRunEvent),
{
    let mut emitter = ExtractSheetsProgressEmitter {
        started: Instant::now(),
        sequence: 0,
        progress: SummaryProgress {
            total_inputs: source_workbooks.len(),
            total_files: source_workbooks.len(),
            ..SummaryProgress::default()
        },
        callback: &mut on_event,
    };
    emitter.emit(
        "run",
        "started",
        format!(
            "开始工作表提取：{} 个源文件，{} 条启用任务",
            source_workbooks.len(),
            tasks.len()
        ),
        None,
        None,
        &["pytools-core"],
        None,
        None,
    );
    let mut result = ExtractSheetsAreaResult::default();
    if tasks.is_empty() {
        emitter.emit(
            "run",
            "succeeded",
            "没有启用的工作表提取任务",
            None,
            Some(emitter.started.elapsed()),
            &["pytools-core"],
            None,
            None,
        );
        return Ok(result);
    }
    for (index, source_path) in source_workbooks.iter().enumerate() {
        emitter.progress.current_file = Some(index + 1);
        emitter.progress.current_input_index = Some(index + 1);
        emitter.progress.current_sheet = None;
        emitter.progress.current_config_row = None;
        let ext_lower = source_path
            .extension()
            .and_then(|extension| extension.to_str())
            .map(|extension| extension.to_ascii_lowercase())
            .unwrap_or_default();
        if !matches!(ext_lower.as_str(), "xlsx" | "xlsm" | "xls") {
            let file_name = source_path
                .file_name()
                .map(|name| name.to_string_lossy().into_owned())
                .unwrap_or_else(|| source_path.display().to_string());
            let message = format!(
                "工作表区域提取仅接受 .xlsx/.xlsm；整表样式导入仅接受 .xlsx（.xls 先经 4-4 转换）：{file_name}"
            );
            emitter.emit(
                "input_filter",
                "failed",
                message.clone(),
                Some(source_path),
                None,
                &["pytools-core"],
                None,
                Some("unsupported_input_format"),
            );
            bail!("{message}");
        }
    }

    let generated_name;
    let default_name = match default_output_name {
        Some(name) => name,
        None => {
            generated_name = format!("提取结果_{}", Local::now().format("%Y%m%d_%H%M%S"));
            &generated_name
        }
    };
    let output_dir_started = Instant::now();
    if let Err(error) = fs::create_dir_all(output_dir) {
        emitter.emit(
            "prepare_output",
            "failed",
            format!("无法准备工作表提取输出目录：{error}"),
            None,
            Some(output_dir_started.elapsed()),
            &["pytools-core", "filesystem"],
            None,
            Some("output_directory_error"),
        );
        return Err(error)
            .with_context(|| format!("create output directory {}", output_dir.display()));
    }
    emitter.emit(
        "prepare_output",
        "succeeded",
        "工作表提取输出目录已准备",
        None,
        Some(output_dir_started.elapsed()),
        &["pytools-core", "filesystem"],
        None,
        None,
    );

    let configured_output_keys = tasks
        .iter()
        .map(|task| normalized_path_key(&output_path_for_task(task, output_dir, default_name)))
        .collect::<Result<std::collections::BTreeSet<_>>>()?;
    let mut output_indexes = BTreeMap::<String, usize>::new();
    let mut outputs = Vec::<PendingWorkbook>::new();
    let fallback_time = Local::now().format("%H%M%S").to_string();

    for (source_index, source_path) in source_workbooks.iter().enumerate() {
        emitter.progress.current_file = Some(source_index + 1);
        emitter.progress.current_input_index = Some(source_index + 1);
        emitter.progress.current_sheet = None;
        emitter.progress.current_config_row = None;
        let source_started = Instant::now();
        emitter.emit(
            "source_read",
            "started",
            format!(
                "正在读取源工作簿 [{}/{}]",
                source_index + 1,
                source_workbooks.len()
            ),
            Some(source_path),
            None,
            &["pytools-core", "excel-reader"],
            None,
            None,
        );
        let source_sheets = match read_value_columns_with_iso_dates(source_path, EXCEL_MAX_COLUMNS)
        {
            Ok(sheets) => {
                result.files += 1;
                emitter.emit(
                    "source_read",
                    "succeeded",
                    "源工作簿读取完成",
                    Some(source_path),
                    Some(source_started.elapsed()),
                    &["pytools-core", "excel-reader", "calamine"],
                    Some("calamine"),
                    None,
                );
                sheets
            }
            Err(error) => {
                result.failed_files += 1;
                emitter.progress.processed_files = source_index + 1;
                emitter.progress.completed_files = source_index + 1;
                emitter.progress.failed_files = result.failed_files;
                emitter.emit(
                    "source_read",
                    "failed",
                    format!("源工作簿读取失败：{error}"),
                    Some(source_path),
                    Some(source_started.elapsed()),
                    &["pytools-core", "excel-reader", "calamine"],
                    Some("calamine"),
                    Some("source_read_error"),
                );
                continue;
            }
        };

        let source_file_name = source_path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default();
        let sheet_names = source_sheets
            .iter()
            .map(|sheet| sheet.name.clone())
            .collect::<Vec<_>>();
        let format_started = Instant::now();
        let (format_requests, elapsed_serial_cells) = read_selected_elapsed_serial_cells(
            source_path,
            &source_sheets,
            tasks,
            &source_file_name,
        )
        .with_context(|| {
            format!(
                "read elapsed-time number formats from {}",
                source_path.display()
            )
        })?;
        if format_requests > 0 {
            emitter.emit(
                "elapsed_time_format_read",
                "succeeded",
                format!(
                    "已检查 {format_requests} 个选中日期序列值的格式，识别 {} 个时长值",
                    elapsed_serial_cells
                        .values()
                        .map(BTreeSet::len)
                        .sum::<usize>()
                ),
                Some(source_path),
                Some(format_started.elapsed()),
                &[
                    "pytools-core",
                    "excel-reader OOXML cell number-format metadata",
                ],
                Some("namespace-aware OOXML cell number-format reader"),
                None,
            );
        }
        let mut sparse_sheets = source_sheets
            .iter()
            .map(|sheet| sparse_sheet(sheet, elapsed_serial_cells.get(&sheet.name)))
            .collect::<Result<Vec<_>>>()?;
        let matching_area_sheet_indexes = tasks
            .iter()
            .filter(|task| {
                !is_full_sheet_task(task)
                    && workbook_matches(&source_file_name, task)
                    && !name_matches_exclude(&source_file_name, &task.exclude_keywords)
            })
            .flat_map(|task| {
                find_matched_sheets_for_task(
                    &sheet_names,
                    &task.sheet_keywords,
                    &task.exclude_keywords,
                )
            })
            .collect::<BTreeSet<_>>();
        if !matching_area_sheet_indexes.is_empty() {
            let merge_started = Instant::now();
            let suppressed = suppress_openpyxl_merged_child_values(
                source_path,
                &mut sparse_sheets,
                &matching_area_sheet_indexes,
            )?;
            emitter.emit(
                "merge_value_compatibility",
                "succeeded",
                format!("已按旧 Python 合并单元格读取语义忽略 {suppressed} 个合并子单元格值"),
                Some(source_path),
                Some(merge_started.elapsed()),
                &["pytools-core", "excel-reader", "namespace-aware OOXML"],
                Some("Calamine + namespace-aware OOXML"),
                None,
            );
        }
        let extracted_sheets_before = result.extracted_sheets;
        let has_matching_full_sheet_task = keep_full_sheet_style
            && tasks.iter().any(|task| {
                is_full_sheet_task(task)
                    && workbook_matches(&source_file_name, task)
                    && !name_matches_exclude(&source_file_name, &task.exclude_keywords)
                    && !find_matched_sheets_for_task(
                        &sheet_names,
                        &task.sheet_keywords,
                        &task.exclude_keywords,
                    )
                    .is_empty()
            });
        let source_has_ooxml_sheets = source_path.extension().is_some_and(|extension| {
            extension.eq_ignore_ascii_case("xlsx") || extension.eq_ignore_ascii_case("xlsm")
        });
        if has_matching_full_sheet_task && !source_has_ooxml_sheets {
            bail!(
                "保留整表样式需要 XLSX 或 XLSM，请先转换 {}",
                source_path.display()
            );
        }
        if has_matching_full_sheet_task {
            let extents = read_xlsx_worksheet_extents(source_path).with_context(|| {
                format!("read stored-cell extents from {}", source_path.display())
            })?;
            emitter.emit(
                "worksheet_extent_read",
                "succeeded",
                "已读取整表导入所需的 OOXML 工作表范围",
                Some(source_path),
                Some(source_started.elapsed()),
                &["pytools-core", "excel-reader"],
                Some("excel-reader OOXML extent inventory"),
                None,
            );
            ensure!(
                extents.len() == sparse_sheets.len(),
                "OOXML extent inventory disagrees with Calamine sheet count in {}",
                source_path.display()
            );
            for (sheet, extent) in sparse_sheets.iter_mut().zip(extents) {
                ensure!(
                    sheet.name == extent.name,
                    "OOXML extent inventory disagrees with Calamine sheet order in {}",
                    source_path.display()
                );
                sheet.max_row = sheet.max_row.max(extent.max_row);
                sheet.max_column = sheet.max_column.max(extent.max_column);
            }
        }

        let mut applicable_rows = Vec::new();
        let mut excluded_rows = Vec::new();
        let mut found_matching_sheet = false;
        for task in tasks {
            if !workbook_matches(&source_file_name, task) {
                continue;
            }
            if name_matches_exclude(&source_file_name, &task.exclude_keywords) {
                excluded_rows.push(task.row_no.to_string());
                continue;
            }
            applicable_rows.push(task.row_no.to_string());
            let matched_indexes = find_matched_sheets_for_task(
                &sheet_names,
                &task.sheet_keywords,
                &task.exclude_keywords,
            );
            found_matching_sheet |= !matched_indexes.is_empty();
            for sheet_index in matched_indexes {
                let source_sheet = &sparse_sheets[sheet_index];
                emitter.progress.current_sheet = Some(source_sheet.name.clone());
                emitter.progress.current_config_row = Some(task.row_no);
                emitter.progress.sheets_discovered += 1;
                emitter.progress.sheets_attempted += 1;
                let full_sheet = keep_full_sheet_style && is_full_sheet_task(task);
                let values = if full_sheet {
                    None
                } else {
                    let Some(values) = extract_sparse_configured_values(
                        source_sheet,
                        &task.area_spec,
                        &task.stitch_mode,
                    ) else {
                        emitter.emit(
                            "area_parse",
                            "warning",
                            format!(
                                "工作表提取配置行 {} 的提取区域 {:?} 无效，已跳过该工作表",
                                task.row_no, task.area_spec
                            ),
                            Some(source_path),
                            Some(source_started.elapsed()),
                            &["pytools-core"],
                            None,
                            Some("invalid_area_spec"),
                        );
                        emitter.progress.sheets_skipped += 1;
                        continue;
                    };
                    let values = compact(&values);
                    if values.is_empty() {
                        emitter.progress.sheets_skipped += 1;
                        emitter.emit(
                            "area_extract",
                            "warning",
                            format!(
                                "配置行 {} 的提取区域「{}」没有可提取的数据，已跳过该工作表",
                                task.row_no, task.area_spec
                            ),
                            Some(source_path),
                            Some(source_started.elapsed()),
                            &["pytools-core"],
                            None,
                            Some("empty_extraction_area"),
                        );
                        continue;
                    }
                    Some(values)
                };
                let output_path = output_path_for_task(task, output_dir, default_name);
                if normalized_path_key(&output_path)? == normalized_path_key(source_path)? {
                    bail!(
                        "refuse to replace source workbook with extraction output: {}",
                        source_path.display()
                    );
                }
                let key = normalized_path_key(&output_path)?;
                let output_index = match output_indexes.get(&key).copied() {
                    Some(index) => index,
                    None => {
                        let (existing_sha256, existing_sheet_names) = if append_existing
                            && output_path.exists()
                        {
                            let expected_sha256 = sha256_file(&output_path).with_context(|| {
                                format!(
                                    "snapshot existing extraction output {}",
                                    output_path.display()
                                )
                            })?;
                            let profile =
                                inspect_xlsx_profile(&output_path).with_context(|| {
                                    format!(
                                        "inventory existing extraction output {}",
                                        output_path.display()
                                    )
                                })?;
                            ensure!(
                                profile.format == WorkbookFormat::Xlsx
                                    && profile.inventory_complete,
                                "existing extraction output has an incomplete XLSX inventory: {}",
                                output_path.display()
                            );
                            let sheets =
                                read_value_columns_with_iso_dates(&output_path, EXCEL_MAX_COLUMNS)
                                    .with_context(|| {
                                        format!(
                                            "read existing extraction output {}",
                                            output_path.display()
                                        )
                                    })?;
                            verify_planning_snapshot(&output_path, Some(expected_sha256.as_str()))?;
                            (
                                Some(expected_sha256),
                                sheets.into_iter().map(|sheet| sheet.name).collect(),
                            )
                        } else {
                            (None, Vec::new())
                        };
                        let index = outputs.len();
                        output_indexes.insert(key, index);
                        outputs.push(PendingWorkbook {
                            path: output_path,
                            existing_sha256,
                            workbook: Workbook::new(),
                            sheets: Vec::new(),
                            sheet_names: existing_sheet_names.clone(),
                            existing_sheet_names,
                            import_operations: Vec::new(),
                            error_cells: Vec::new(),
                        });
                        index
                    }
                };
                let target_sheet = if task.target_sheet.trim().is_empty() {
                    source_sheet.name.as_str()
                } else {
                    task.target_sheet.trim()
                };
                let base_sheet_name = sanitize_sheet_name(target_sheet).to_lowercase();
                let output_index = if append_existing
                    && outputs[output_index]
                        .sheet_names
                        .iter()
                        .any(|name| name.to_lowercase() == base_sheet_name)
                {
                    let path = &outputs[output_index].path;
                    let stem = path
                        .file_stem()
                        .context("extraction output has no file name")?
                        .to_string_lossy();
                    let mut suffix = 2;
                    let (path, key) = loop {
                        let candidate = path.with_file_name(format!("{stem}_{suffix}.xlsx"));
                        let key = normalized_path_key(&candidate)?;
                        if !candidate.try_exists()?
                            && !output_indexes.contains_key(&key)
                            && !configured_output_keys.contains(&key)
                        {
                            break (candidate, key);
                        }
                        suffix += 1;
                    };
                    let index = outputs.len();
                    output_indexes.insert(key, index);
                    emitter.emit(
                        "output_name_collision",
                        "info",
                        "目标工作表重名，提取结果将写入带后缀的新工作簿",
                        Some(&path),
                        None,
                        &["pytools-core", "filesystem"],
                        None,
                        None,
                    );
                    outputs.push(PendingWorkbook {
                        path,
                        existing_sha256: None,
                        workbook: Workbook::new(),
                        sheets: Vec::new(),
                        sheet_names: Vec::new(),
                        existing_sheet_names: Vec::new(),
                        import_operations: Vec::new(),
                        error_cells: Vec::new(),
                    });
                    index
                } else {
                    output_index
                };
                let pending = &mut outputs[output_index];
                let sheet_name =
                    unique_sheet_name(&pending.sheet_names, target_sheet, &fallback_time);
                let worksheet = pending.workbook.add_worksheet();
                worksheet
                    .set_name(&sheet_name)
                    .with_context(|| format!("name extracted worksheet {sheet_name:?}"))?;

                let (max_row, max_column, non_empty_cells, import_operation) = if full_sheet {
                    let max_row = source_sheet.max_row.max(1);
                    let max_column = source_sheet.max_column.max(1);
                    ensure!(
                        max_row <= 1_048_576 && max_column <= EXCEL_MAX_COLUMNS,
                        "source worksheet {:?} exceeds Excel's row or column limit",
                        source_sheet.name
                    );
                    let source_range = format!("A1:{}{}", column_name(max_column), max_row);
                    let import_operation = EditOperation::ImportRange {
                        source_workbook: source_path.clone(),
                        source_sheet: source_sheet.name.clone(),
                        source_range,
                        target_sheet: sheet_name.clone(),
                        target_start: "A1".to_owned(),
                        copy_values: true,
                        copy_formulas: false,
                        style_mode: RangeStyleMode::Full,
                        copy_comments: false,
                        copy_merges: true,
                        copy_row_heights: true,
                        copy_column_widths: true,
                        copy_row_hidden: true,
                        copy_column_hidden: true,
                        copy_outline_levels: true,
                        copy_all_row_dimensions: true,
                        copy_all_column_dimensions: true,
                        materialize_blank_cells: true,
                        hide_zero: false,
                    };
                    let non_empty_cells = source_sheet
                        .values
                        .values()
                        .filter(|value| !is_empty_cell(Some(value)))
                        .count();
                    (max_row, max_column, non_empty_cells, Some(import_operation))
                } else {
                    let values = values.as_ref().expect("area extraction has values");
                    let mut non_empty_cells = 0;
                    let mut max_row = 0;
                    let mut max_column = 0;
                    for (row_index, row) in values.iter().enumerate() {
                        for (column_index, value) in row.iter().enumerate() {
                            let Some(value) = value.as_ref() else {
                                continue;
                            };
                            if is_empty_cell(Some(value)) {
                                continue;
                            }
                            let row = u32::try_from(row_index)
                                .context("extracted worksheet exceeds Excel row index range")?;
                            let column = u16::try_from(column_index)
                                .context("extracted worksheet exceeds Excel column index range")?;
                            let reader_error = write_extracted_value(worksheet, row, column, value)
                                .with_context(|| {
                                    format!(
                                        "write extracted value at {}{} from worksheet {:?}",
                                        column_name(column_index + 1),
                                        row_index + 1,
                                        source_sheet.name
                                    )
                                })?;
                            if let Some(reader_value) = reader_error {
                                pending.error_cells.push(PendingErrorCell {
                                    sheet_name: sheet_name.clone(),
                                    address: format!(
                                        "{}{}",
                                        column_name(column_index + 1),
                                        row_index + 1
                                    ),
                                    excel_value: excel_error_value(&reader_value)?,
                                    reader_value,
                                });
                            }
                            non_empty_cells += 1;
                            max_row = max_row.max(row_index + 1);
                            max_column = max_column.max(column_index + 1);
                        }
                    }
                    ensure!(
                        non_empty_cells > 0,
                        "compacted extraction unexpectedly contains no non-empty cells"
                    );
                    (max_row, max_column, non_empty_cells, None)
                };
                if let Some(operation) = import_operation {
                    pending.import_operations.push(operation);
                }
                pending.sheet_names.push(sheet_name.clone());
                pending.sheets.push(ExpectedSheet {
                    name: sheet_name,
                    max_row,
                    max_column,
                    non_empty_cells,
                    full_sheet,
                });
                result.extracted_sheets += 1;
                emitter.progress.sheets_succeeded += 1;
            }
        }
        emitter.progress.current_sheet = None;
        emitter.progress.current_config_row = None;
        emitter.progress.processed_files = source_index + 1;
        emitter.progress.completed_files = source_index + 1;
        emitter.progress.failed_files = result.failed_files;
        emitter.progress.processed_sheets = result.extracted_sheets;
        let added_sheets = result.extracted_sheets - extracted_sheets_before;
        let (status, message, error_type) = if added_sheets > 0 {
            (
                "succeeded",
                format!("源工作簿数据提取完成，本文件新增 {added_sheets} 张提取工作表"),
                None,
            )
        } else {
            let reason = if found_matching_sheet {
                "匹配的工作表未提取到数据，请查看上方配置行与区域提示".to_owned()
            } else if !applicable_rows.is_empty() {
                format!(
                    "配置行 {} 没有匹配的工作表，请检查工作表关键词和排除词",
                    applicable_rows.join("、")
                )
            } else if !excluded_rows.is_empty() {
                format!("工作簿名命中配置行 {} 的排除词", excluded_rows.join("、"))
            } else {
                "工作簿名未命中任何启用配置的工作簿关键词".to_owned()
            };
            (
                "skipped",
                format!("跳过源工作簿：{reason}"),
                Some("no_extraction_match"),
            )
        };
        emitter.emit(
            "source_extract",
            status,
            message,
            Some(source_path),
            Some(source_started.elapsed()),
            &["pytools-core"],
            None,
            error_type,
        );
    }

    let mut staged = Vec::<StagedWorkbook>::new();
    let mut temporary_files = Vec::<PathBuf>::new();
    let stage_result = (|| -> Result<()> {
        for pending in outputs
            .iter_mut()
            .filter(|pending| !pending.sheets.is_empty())
        {
            let output_started = Instant::now();
            emitter.emit(
                "output_write",
                "started",
                "正在生成提取结果工作簿",
                Some(&pending.path),
                None,
                &["pytools-core", "excel-writer"],
                None,
                None,
            );
            if pending.existing_sha256.is_none() {
                ensure!(
                    !pending.path.exists(),
                    "refuse to overwrite existing extraction output {}",
                    pending.path.display()
                );
            }
            let parent = pending.path.parent().unwrap_or(output_dir);
            fs::create_dir_all(parent)
                .with_context(|| format!("create output directory {}", parent.display()))?;
            let stage_path = unique_stage_path(&pending.path)?;
            staged.push(StagedWorkbook {
                stage_path: stage_path.clone(),
                output_path: pending.path.clone(),
                existing_sha256: pending.existing_sha256.clone(),
            });
            temporary_files.push(stage_path.clone());
            let openpyxl_output;
            if let Some(expected_sha256) = pending.existing_sha256.as_deref() {
                let skeleton_path = unique_stage_path(&pending.path)?;
                temporary_files.push(skeleton_path.clone());
                let skeleton_write_started = Instant::now();
                if let Err(error) = pending.workbook.save(&skeleton_path) {
                    emitter.emit(
                        "skeleton_write",
                        "failed",
                        format!("待追加工作表写入失败：{error}"),
                        Some(&pending.path),
                        Some(skeleton_write_started.elapsed()),
                        &["pytools-core", "excel-writer", "rust_xlsxwriter"],
                        Some("rust_xlsxwriter"),
                        Some("skeleton_write_error"),
                    );
                    return Err(error).with_context(|| {
                        format!("save extraction skeleton {}", skeleton_path.display())
                    });
                }
                emitter.emit(
                    "skeleton_write",
                    "succeeded",
                    "待追加工作表已写入临时簿",
                    Some(&pending.path),
                    Some(skeleton_write_started.elapsed()),
                    &["pytools-core", "excel-writer", "rust_xlsxwriter"],
                    Some("rust_xlsxwriter"),
                    None,
                );

                let ready_path = if pending.import_operations.is_empty() {
                    skeleton_path.clone()
                } else {
                    let ready_path = unique_stage_path(&pending.path)?;
                    temporary_files.push(ready_path.clone());
                    let modifier_started = Instant::now();
                    let engine = match apply_full_sheet_imports(
                        &skeleton_path,
                        &ready_path,
                        &pending.import_operations,
                    ) {
                        Ok(engine) => engine,
                        Err(error) => {
                            emitter.emit(
                                "openpyxl_import",
                                "failed",
                                format!("整表导入修改失败：{error:#}"),
                                Some(&pending.path),
                                Some(modifier_started.elapsed()),
                                &["pytools-core", "excel-editor"],
                                None,
                                Some("openpyxl_import_error"),
                            );
                            return Err(error);
                        }
                    };
                    emitter.emit(
                        "openpyxl_import",
                        "succeeded",
                        "已完成整表导入",
                        Some(&pending.path),
                        Some(modifier_started.elapsed()),
                        &["pytools-core", "excel-editor"],
                        Some(&engine),
                        None,
                    );
                    fs::remove_file(&skeleton_path).with_context(|| {
                        format!("remove extraction skeleton {}", skeleton_path.display())
                    })?;
                    ready_path
                };

                let modifier_started = Instant::now();
                let (engine, append_operations) = match apply_append_imports(
                    &pending.path,
                    &ready_path,
                    &stage_path,
                    expected_sha256,
                    &pending.sheets,
                ) {
                    Ok(execution) => execution,
                    Err(error) => {
                        emitter.emit(
                            "openpyxl_import",
                            "failed",
                            format!("追加提取工作表失败：{error:#}"),
                            Some(&pending.path),
                            Some(modifier_started.elapsed()),
                            &["pytools-core", "excel-editor"],
                            None,
                            Some("openpyxl_import_error"),
                        );
                        return Err(error);
                    }
                };
                let modifier_engine = engine.to_string();
                emitter.emit(
                    "openpyxl_import",
                    "succeeded",
                    "已把提取工作表追加到既有输出簿候选",
                    Some(&pending.path),
                    Some(modifier_started.elapsed()),
                    &["pytools-core", "excel-editor"],
                    Some(&modifier_engine),
                    None,
                );
                openpyxl_output = engine == excel_editor::EngineId::OpenpyxlWorker;
                if !openpyxl_output {
                    let validation_started = Instant::now();
                    if let Err(error) = validate_full_sheet_imports(&append_operations, &stage_path)
                    {
                        emitter.emit(
                            "append_validation",
                            "failed",
                            format!("追加工作表验证失败：{error:#}"),
                            Some(&pending.path),
                            Some(validation_started.elapsed()),
                            &["pytools-core", "excel-editor", "excel-reader"],
                            Some("calamine"),
                            Some("append_validation_error"),
                        );
                        return Err(error);
                    }
                    emitter.emit(
                        "append_validation",
                        "succeeded",
                        "追加工作表的值和类型验证通过",
                        Some(&pending.path),
                        Some(validation_started.elapsed()),
                        &["pytools-core", "excel-editor", "excel-reader"],
                        Some("calamine"),
                        None,
                    );
                } else {
                    emitter.emit(
                        "append_validation",
                        "succeeded",
                        "保存后的工作簿已重新打开并完成工作表结构校验",
                        Some(&pending.path),
                        None,
                        &["pytools-core", "excel-editor"],
                        Some(&modifier_engine),
                        None,
                    );
                }
                fs::remove_file(&ready_path).with_context(|| {
                    format!("remove appended extraction source {}", ready_path.display())
                })?;
            } else if pending.import_operations.is_empty() {
                openpyxl_output = false;
                if let Err(error) = pending.workbook.save(&stage_path) {
                    emitter.emit(
                        "output_write",
                        "failed",
                        format!("提取结果工作簿写入失败：{error}"),
                        Some(&pending.path),
                        Some(output_started.elapsed()),
                        &["pytools-core", "excel-writer", "rust_xlsxwriter"],
                        Some("rust_xlsxwriter"),
                        Some("output_write_error"),
                    );
                    return Err(error)
                        .with_context(|| format!("save staged workbook {}", stage_path.display()));
                }
                emitter.emit(
                    "output_write",
                    "succeeded",
                    "提取结果工作簿已写入",
                    Some(&pending.path),
                    Some(output_started.elapsed()),
                    &["pytools-core", "excel-writer", "rust_xlsxwriter"],
                    Some("rust_xlsxwriter"),
                    None,
                );
            } else {
                let skeleton_path = unique_stage_path(&pending.path)?;
                temporary_files.push(skeleton_path.clone());
                let skeleton_write_started = Instant::now();
                if let Err(error) = pending.workbook.save(&skeleton_path) {
                    emitter.emit(
                        "skeleton_write",
                        "failed",
                        format!("整表导入骨架写入失败：{error}"),
                        Some(&pending.path),
                        Some(skeleton_write_started.elapsed()),
                        &["pytools-core", "excel-writer", "rust_xlsxwriter"],
                        Some("rust_xlsxwriter"),
                        Some("skeleton_write_error"),
                    );
                    return Err(error).with_context(|| {
                        format!("save extraction skeleton {}", skeleton_path.display())
                    });
                }
                emitter.emit(
                    "skeleton_write",
                    "succeeded",
                    "整表导入骨架已写入",
                    Some(&pending.path),
                    Some(skeleton_write_started.elapsed()),
                    &["pytools-core", "excel-writer", "rust_xlsxwriter"],
                    Some("rust_xlsxwriter"),
                    None,
                );
                let workbook_profile = inspect_xlsx_profile(&skeleton_path)?;
                let mut imported_source_profiles =
                    BTreeMap::<String, excel_editor::WorkbookProfile>::new();
                for operation in &pending.import_operations {
                    if let EditOperation::ImportRange {
                        source_workbook, ..
                    } = operation
                    {
                        let source_key = normalized_path_key(source_workbook)?;
                        let source_profile =
                            if let Some(profile) = imported_source_profiles.get(&source_key) {
                                profile.clone()
                            } else {
                                let profile =
                                    excel_editor::inspect_import_source_profile(source_workbook)
                                        .with_context(|| {
                                            format!(
                                                "inventory full-sheet extraction source {}",
                                                source_workbook.display()
                                            )
                                        })?;
                                imported_source_profiles.insert(source_key, profile.clone());
                                profile
                            };
                        ensure!(
                            source_profile.inventory_complete,
                            "full-sheet extraction source has an incomplete OOXML inventory: {}",
                            source_workbook.display()
                        );
                    }
                }
                let plan = ExcelEditPlan {
                    request_id: format!(
                        "pytools-extract-sheets-{}",
                        Local::now().format("%Y%m%d%H%M%S%f")
                    ),
                    input: skeleton_path.clone(),
                    output: stage_path.clone(),
                    format: WorkbookFormat::Xlsx,
                    workbook: workbook_profile,
                    operations: std::mem::take(&mut pending.import_operations),
                    preserve: [
                        PreservationRequirement::CellValuesAndTypes,
                        PreservationRequirement::Styles,
                        PreservationRequirement::MergedRanges,
                        PreservationRequirement::RowAndColumnDimensions,
                        PreservationRequirement::UnmodifiedPackageParts,
                        PreservationRequirement::SheetIdentityAndOrder,
                    ]
                    .into_iter()
                    .collect(),
                    drop_allowed: Default::default(),
                };
                plan.validate()?;
                let import_operations = plan.operations.clone();
                let modifier_started = Instant::now();
                let execution = match crate::inplace_edit::execute_candidate(
                    &plan,
                    crate::inplace_edit::InPlaceEngine::Openpyxl,
                ) {
                    Ok(execution) => execution,
                    Err(error) => {
                        emitter.emit(
                            "full_sheet_import",
                            "failed",
                            format!("整表导入修改失败：{error:#}"),
                            Some(&pending.path),
                            Some(modifier_started.elapsed()),
                            &["pytools-core", "excel-editor"],
                            None,
                            Some("full_sheet_import_error"),
                        );
                        return Err(error).context("导入带样式的整张工作表");
                    }
                };
                let modifier_engine = execution.engine.to_string();
                emitter.emit(
                    "full_sheet_import",
                    "succeeded",
                    "已完成整表导入",
                    Some(&pending.path),
                    Some(modifier_started.elapsed()),
                    &["pytools-core", "excel-editor"],
                    Some(&modifier_engine),
                    None,
                );
                openpyxl_output = execution.engine == excel_editor::EngineId::OpenpyxlWorker;
                if !openpyxl_output {
                    let validation_started = Instant::now();
                    if let Err(error) = validate_full_sheet_imports(&import_operations, &stage_path)
                    {
                        emitter.emit(
                            "full_sheet_validation",
                            "failed",
                            format!("整表导入结果验证失败：{error:#}"),
                            Some(&pending.path),
                            Some(validation_started.elapsed()),
                            &["pytools-core", "excel-editor", "calamine"],
                            Some("calamine"),
                            Some("full_sheet_validation_error"),
                        );
                        return Err(error);
                    }
                    emitter.emit(
                        "full_sheet_validation",
                        "succeeded",
                        "整表导入的值与结构验证通过",
                        Some(&pending.path),
                        Some(validation_started.elapsed()),
                        &["pytools-core", "excel-editor", "calamine"],
                        Some("calamine"),
                        None,
                    );
                } else {
                    emitter.emit(
                        "full_sheet_validation",
                        "succeeded",
                        "保存后的工作簿已重新打开并完成工作表结构校验",
                        Some(&pending.path),
                        None,
                        &["pytools-core", "excel-editor"],
                        Some(&modifier_engine),
                        None,
                    );
                }
                fs::remove_file(&skeleton_path).with_context(|| {
                    format!("remove extraction skeleton {}", skeleton_path.display())
                })?;
            }
            if !pending.error_cells.is_empty() {
                let patched_path = unique_stage_path(&pending.path)?;
                temporary_files.push(patched_path.clone());
                let patch_started = Instant::now();
                patch_error_cells(&stage_path, &patched_path, &pending.error_cells).with_context(
                    || format!("preserve typed Excel errors in {}", pending.path.display()),
                )?;
                fs::remove_file(&stage_path).with_context(|| {
                    format!("remove pre-patch extraction stage {}", stage_path.display())
                })?;
                fs::rename(&patched_path, &stage_path).with_context(|| {
                    format!(
                        "install typed-error extraction stage {}",
                        stage_path.display()
                    )
                })?;
                emitter.emit(
                    "error_cell_patch",
                    "succeeded",
                    format!(
                        "已保留 {} 个 Excel 错误单元格类型",
                        pending.error_cells.len()
                    ),
                    Some(&pending.path),
                    Some(patch_started.elapsed()),
                    &["pytools-core", "ooxml-patch", "namespace-aware XML"],
                    Some("OOXML Patch"),
                    None,
                );
            }
            if openpyxl_output {
                emitter.emit(
                    "output_validation",
                    "succeeded",
                    "Openpyxl 候选已通过保存后结构校验",
                    Some(&pending.path),
                    None,
                    &["pytools-core", "excel-editor"],
                    Some("openpyxl_worker"),
                    None,
                );
            } else {
                let validation_started = Instant::now();
                if let Err(error) = validate_staged_workbook_with_prefix(
                    &stage_path,
                    &pending.existing_sheet_names,
                    &pending.sheets,
                ) {
                    let error = crate::review_output::retain_validation_error(
                        &pending.path,
                        &stage_path,
                        "sheet-extract-output",
                        error,
                    );
                    emitter.emit(
                        "output_validation",
                        "failed",
                        format!("提取输出簿验证失败：{error:#}"),
                        Some(&pending.path),
                        Some(validation_started.elapsed()),
                        &["pytools-core", "excel-reader", "calamine"],
                        Some("calamine"),
                        Some("output_validation_error"),
                    );
                    return Err(error);
                }
                emitter.emit(
                    "output_validation",
                    "succeeded",
                    "提取输出簿的工作表名称、尺寸和非空单元格计数验证通过",
                    Some(&pending.path),
                    Some(validation_started.elapsed()),
                    &["pytools-core", "excel-reader", "calamine"],
                    Some("calamine"),
                    None,
                );
            }
        }
        Ok(())
    })();
    if let Err(error) = stage_result {
        remove_staged_files(&staged);
        remove_temp_files(&temporary_files);
        return Err(error);
    }

    let mut committed_new_outputs = Vec::<PathBuf>::new();
    for workbook in &staged {
        let stage_path = &workbook.stage_path;
        let output_path = &workbook.output_path;
        let mut published_path = output_path.clone();
        let mut conflict_notice = None;
        let commit_elapsed = if let Some(expected_sha256) = workbook.existing_sha256.as_deref() {
            let commit = crate::file_commit::commit_validated_candidate(
                stage_path,
                output_path,
                expected_sha256,
            );
            let commit = match commit {
                Ok(commit) => commit,
                Err(error) => {
                    remove_staged_files(&staged);
                    remove_temp_files(&temporary_files);
                    for committed_path in &committed_new_outputs {
                        let _ = fs::remove_file(committed_path);
                    }
                    return Err(error).with_context(|| {
                        format!(
                            "safely append extracted worksheets to {}",
                            output_path.display()
                        )
                    });
                }
            };
            published_path = commit.target.clone();
            conflict_notice = commit.conflict_notice();
            if let Err(error) = fs::remove_file(stage_path) {
                emitter.emit(
                    "output_cleanup",
                    "warning",
                    format!("追加结果已提交；临时候选清理失败：{error}"),
                    Some(stage_path),
                    None,
                    &["pytools-core", "filesystem"],
                    None,
                    Some("temporary_cleanup_error"),
                );
            }
            commit.elapsed_ms
        } else {
            if output_path.exists() {
                remove_staged_files(&staged);
                remove_temp_files(&temporary_files);
                for committed_path in &committed_new_outputs {
                    let _ = fs::remove_file(committed_path);
                }
                bail!(
                    "refuse to overwrite extraction output created during run: {}",
                    output_path.display()
                );
            }
            if let Err(error) = fs::hard_link(stage_path, output_path) {
                remove_staged_files(&staged);
                remove_temp_files(&temporary_files);
                for committed_path in &committed_new_outputs {
                    let _ = fs::remove_file(committed_path);
                }
                return Err(error).with_context(|| {
                    format!(
                        "commit extraction output without replacing an existing file {}",
                        output_path.display()
                    )
                });
            }
            if let Err(error) = fs::remove_file(stage_path) {
                let _ = fs::remove_file(output_path);
                remove_staged_files(&staged);
                remove_temp_files(&temporary_files);
                for committed_path in &committed_new_outputs {
                    let _ = fs::remove_file(committed_path);
                }
                return Err(error)
                    .with_context(|| format!("remove staged workbook {}", stage_path.display()));
            }
            committed_new_outputs.push(output_path.clone());
            0
        };
        emitter.emit(
            "output_commit",
            "succeeded",
            if let Some(notice) = conflict_notice.as_deref() {
                notice
            } else if workbook.existing_sha256.is_some() {
                "提取工作表已追加并安全替换既有输出簿"
            } else {
                "提取结果已安全提交到目标路径"
            },
            Some(&published_path),
            Some(Duration::from_millis(commit_elapsed as u64)),
            &["pytools-core", "file_commit"],
            if workbook.existing_sha256.is_some() {
                Some("file_commit atomic replacement")
            } else {
                Some("hard_link create-only publication")
            },
            None,
        );
        result
            .paths
            .push(published_path.to_string_lossy().into_owned());
        result.output_files += 1;
    }

    emitter.progress.processed_files = source_workbooks.len();
    emitter.progress.completed_files = source_workbooks.len();
    emitter.progress.failed_files = result.failed_files;
    emitter.progress.processed_sheets = result.extracted_sheets;
    emitter.emit(
        "run",
        "succeeded",
        format!(
            "工作表提取完成：读取 {} 个文件，提取 {} 张工作表，输出 {} 个文件，失败 {} 个",
            result.files, result.extracted_sheets, result.output_files, result.failed_files
        ),
        None,
        Some(emitter.started.elapsed()),
        &["pytools-core"],
        None,
        None,
    );

    Ok(result)
}

fn sparse_sheet(
    sheet: &SheetValues,
    elapsed_serial_cells: Option<&BTreeSet<String>>,
) -> Result<SparseSheet> {
    ensure!(
        sheet.max_column <= EXCEL_MAX_COLUMNS,
        "worksheet {:?} exceeds Excel's column limit",
        sheet.name
    );
    let mut values = BTreeMap::new();
    for (address, value) in &sheet.values {
        let (row, column) = parse_cell(address)
            .with_context(|| format!("invalid Calamine cell coordinate {address:?}"))?;
        ensure!(
            row <= sheet.max_row && column <= sheet.max_column,
            "Calamine cell {address} falls outside worksheet dimensions"
        );
        let serialized = match (elapsed_serial_cells, value) {
            (Some(cells), CellValue::DateTimeSerial(serial)) if cells.contains(address) => {
                serde_json::json!({"type":"duration_serial", "value":serial})
            }
            _ => serde_json::to_value(value)?,
        };
        values.insert((row, column), serialized);
    }
    Ok(SparseSheet {
        name: sheet.name.clone(),
        max_row: sheet.max_row,
        max_column: sheet.max_column,
        values,
    })
}

fn read_selected_elapsed_serial_cells(
    path: &Path,
    sheets: &[SheetValues],
    tasks: &[ExtractTask],
    source_file_name: &str,
) -> Result<(usize, BTreeMap<String, BTreeSet<String>>)> {
    let sheet_names = sheets
        .iter()
        .map(|sheet| sheet.name.clone())
        .collect::<Vec<_>>();
    let mut candidates = BTreeSet::<(String, String)>::new();

    for task in tasks {
        if is_full_sheet_task(task)
            || !workbook_matches(source_file_name, task)
            || name_matches_exclude(source_file_name, &task.exclude_keywords)
        {
            continue;
        }
        for sheet_index in
            find_matched_sheets_for_task(&sheet_names, &task.sheet_keywords, &task.exclude_keywords)
        {
            let sheet = &sheets[sheet_index];
            let sheet_areas = split_area_specs(&task.area_spec)
                .into_iter()
                .filter_map(|area| parse_area_indexes(&area, sheet.max_row, sheet.max_column))
                .collect::<Vec<_>>();
            for (address, value) in &sheet.values {
                if !matches!(value, CellValue::DateTimeSerial(_)) {
                    continue;
                }
                let Some((row, column)) = parse_cell(address) else {
                    continue;
                };
                if sheet_areas.iter().any(|(rows, columns)| {
                    rows.binary_search(&row).is_ok() && columns.binary_search(&column).is_ok()
                }) {
                    candidates.insert((sheet.name.clone(), address.clone()));
                }
            }
        }
    }

    if candidates.is_empty() {
        return Ok((0, BTreeMap::new()));
    }
    let requests = candidates
        .iter()
        .map(|(sheet_name, cell_reference)| CellNumberFormatRequest {
            sheet_name: sheet_name.clone(),
            cell_reference: cell_reference.clone(),
        })
        .collect::<Vec<_>>();
    let formats = read_xlsx_cell_number_formats(path, &requests)?;
    ensure!(
        formats.len() == requests.len(),
        "number-format reader returned an incomplete selected-cell result"
    );
    let mut elapsed_cells = BTreeMap::<String, BTreeSet<String>>::new();
    for format in formats {
        if format
            .format_code
            .as_deref()
            .is_some_and(is_openpyxl_timedelta_format)
        {
            elapsed_cells
                .entry(format.sheet_name)
                .or_default()
                .insert(format.cell_reference);
        }
    }
    Ok((requests.len(), elapsed_cells))
}

fn extract_sparse_configured_values(
    sheet: &SparseSheet,
    area_spec: &str,
    stitch_mode: &str,
) -> Option<CellMatrix> {
    let mut areas = Vec::new();
    for area_spec in split_area_specs(area_spec) {
        if sheet.max_row == 0 || sheet.max_column == 0 {
            areas.push(Vec::new());
            continue;
        }
        let (rows, columns) =
            parse_area_indexes(area_spec.as_str(), sheet.max_row, sheet.max_column)?;
        let mut values = Vec::with_capacity(rows.len());
        for row in rows {
            let mut row_values = Vec::with_capacity(columns.len());
            for column in &columns {
                row_values.push(sheet.values.get(&(row, *column)).cloned());
            }
            values.push(row_values);
        }
        areas.push(values);
    }
    if areas.len() == 1 {
        areas.into_iter().next()
    } else {
        Some(stitch_area_values(&areas, stitch_mode))
    }
}

fn write_extracted_value(
    worksheet: &mut excel_writer::Worksheet,
    row: u32,
    column: u16,
    value: &Value,
) -> Result<Option<String>> {
    if value.get("type").and_then(Value::as_str) == Some("duration_serial") {
        let serial = value
            .get("value")
            .and_then(Value::as_f64)
            .context("duration serial has no numeric value")?;
        ensure!(serial.is_finite(), "duration serial must be finite");
        let format = Format::new().set_num_format("[hh]:mm:ss");
        worksheet.write_number_with_format(row, column, serial, &format)?;
        return Ok(None);
    }
    let cell_value = CellValue::from_probe_json(value)?;
    match cell_value {
        CellValue::Text(text) => {
            worksheet.write_string(row, column, text)?;
        }
        CellValue::Number(number) if number.is_finite() => {
            worksheet.write_number(row, column, number)?;
        }
        CellValue::Number(_) => bail!("non-finite numeric cell is unsupported by XLSX output"),
        CellValue::Integer(number) => {
            const MAX_EXACT_F64_INTEGER: i64 = 9_007_199_254_740_992;
            ensure!(
                (-MAX_EXACT_F64_INTEGER..=MAX_EXACT_F64_INTEGER).contains(&number),
                "integer cell exceeds exact XLSX numeric precision"
            );
            worksheet.write_number(row, column, number as f64)?;
        }
        CellValue::Boolean(value) => {
            worksheet.write_boolean(row, column, value)?;
        }
        CellValue::DateTimeIso(value) => {
            let datetime = NaiveDateTime::parse_from_str(&value, "%Y-%m-%dT%H:%M:%S%.f")
                .with_context(|| format!("unsupported ISO datetime value {value:?}"))?;
            let excel_datetime = ExcelDateTime::from_ymd(
                u16::try_from(datetime.year()).context("datetime year is outside XLSX range")?,
                datetime.month() as u8,
                datetime.day() as u8,
            )?
            .and_hms_milli(
                datetime.hour() as u16,
                datetime.minute() as u8,
                datetime.second() as u8,
                (datetime.nanosecond() / 1_000_000) as u16,
            )?;
            // This is openpyxl's default number format when PyCode copies a
            // datetime value into a newly created worksheet cell.
            let format = Format::new().set_num_format("yyyy-mm-dd h:mm:ss");
            worksheet.write_datetime_with_format(row, column, excel_datetime, &format)?;
        }
        CellValue::DurationIso(value) => {
            let serial = iso_duration_serial(&value)
                .with_context(|| format!("unsupported ISO duration value {value:?}"))?;
            ensure!(serial.is_finite(), "duration serial must be finite");
            let format = Format::new().set_num_format("[hh]:mm:ss");
            worksheet.write_number_with_format(row, column, serial, &format)?;
        }
        CellValue::Empty => {}
        CellValue::Error(reader_value) => {
            worksheet.write_string(row, column, excel_error_value(&reader_value)?)?;
            return Ok(Some(reader_value));
        }
        CellValue::DateTimeSerial(_) => {
            bail!("unsupported cell type for the area-only writer; output was not committed")
        }
    }
    Ok(None)
}

fn suppress_openpyxl_merged_child_values(
    source_path: &Path,
    sheets: &mut [SparseSheet],
    selected_sheet_indexes: &BTreeSet<usize>,
) -> Result<usize> {
    let workbook = read_workbook(source_path)
        .with_context(|| format!("read merged ranges from {}", source_path.display()))?;
    ensure!(
        workbook.sheets.len() == sheets.len(),
        "merged-range inventory disagrees with worksheet count in {}",
        source_path.display()
    );
    let mut suppressed = 0;
    for &sheet_index in selected_sheet_indexes {
        let sheet = sheets.get_mut(sheet_index).with_context(|| {
            format!(
                "selected worksheet index {sheet_index} is missing from {}",
                source_path.display()
            )
        })?;
        let metadata = workbook.sheets.get(sheet_index).with_context(|| {
            format!(
                "merged-range metadata is missing worksheet index {sheet_index} in {}",
                source_path.display()
            )
        })?;
        ensure!(
            metadata.name == sheet.name,
            "merged-range inventory worksheet order disagrees at index {sheet_index} in {}",
            source_path.display()
        );
        ensure!(
            metadata.merge_status == "read_by_calamine",
            "cannot reproduce Python merged-cell semantics for worksheet {:?} in {}: {}",
            sheet.name,
            source_path.display(),
            metadata.merge_status
        );
        suppressed += suppress_merged_child_values(sheet, &metadata.merges)?;
    }
    Ok(suppressed)
}

fn suppress_merged_child_values(
    sheet: &mut SparseSheet,
    merged_ranges: &[String],
) -> Result<usize> {
    let mut bounds = Vec::with_capacity(merged_ranges.len());
    for range in merged_ranges {
        let (start, end) = range
            .split_once(':')
            .with_context(|| format!("invalid merged range {range:?} on {:?}", sheet.name))?;
        let (start_row, start_column) = parse_cell(start)
            .with_context(|| format!("invalid merged range start {start:?} on {:?}", sheet.name))?;
        let (end_row, end_column) = parse_cell(end)
            .with_context(|| format!("invalid merged range end {end:?} on {:?}", sheet.name))?;
        ensure!(
            start_row <= end_row && start_column <= end_column,
            "reversed merged range {range:?} on {:?}",
            sheet.name
        );
        bounds.push((start_row, start_column, end_row, end_column));
    }
    let children = sheet
        .values
        .keys()
        .copied()
        .filter(|&(row, column)| {
            bounds
                .iter()
                .any(|&(start_row, start_column, end_row, end_column)| {
                    row >= start_row
                        && row <= end_row
                        && column >= start_column
                        && column <= end_column
                        && (row != start_row || column != start_column)
                })
        })
        .collect::<Vec<_>>();
    for child in &children {
        sheet.values.remove(child);
    }
    Ok(children.len())
}

fn validate_staged_workbook_with_prefix(
    path: &Path,
    existing_sheet_names: &[String],
    expected_sheets: &[ExpectedSheet],
) -> Result<()> {
    if !crate::result_validation::check_content() {
        let expected = existing_sheet_names
            .iter()
            .cloned()
            .chain(expected_sheets.iter().map(|sheet| sheet.name.clone()))
            .collect::<Vec<_>>();
        return crate::result_validation::check_saved_sheets(&expected, path);
    }
    let actual_sheets = read_value_columns_with_iso_dates(path, EXCEL_MAX_COLUMNS)
        .with_context(|| format!("reopen staged workbook {}", path.display()))?;
    let actual_extents = read_xlsx_worksheet_extents(path)
        .with_context(|| format!("read staged worksheet extents {}", path.display()))?;
    ensure!(
        actual_sheets.len() == existing_sheet_names.len() + expected_sheets.len(),
        "staged workbook has an unexpected worksheet count"
    );
    ensure!(
        actual_extents.len() == existing_sheet_names.len() + expected_sheets.len(),
        "staged workbook has an unexpected worksheet extent count"
    );
    for ((actual, extent), expected_name) in actual_sheets
        .iter()
        .zip(&actual_extents)
        .zip(existing_sheet_names)
    {
        ensure!(
            actual.name == *expected_name && extent.name == *expected_name,
            "staged workbook changed an existing worksheet identity or order"
        );
    }
    let appended_sheets = actual_sheets
        .iter()
        .skip(existing_sheet_names.len())
        .zip(actual_extents.iter().skip(existing_sheet_names.len()));
    for ((actual, extent), expected) in appended_sheets.zip(expected_sheets) {
        ensure!(
            actual.name == expected.name && extent.name == expected.name,
            "staged worksheet name changed"
        );
        ensure!(
            extent.max_row == expected.max_row && extent.max_column == expected.max_column,
            "staged worksheet stored-cell dimensions changed for {:?}: expected {}x{}, got {}x{}",
            expected.name,
            expected.max_row,
            expected.max_column,
            extent.max_row,
            extent.max_column
        );
        let actual_non_empty = actual
            .values
            .values()
            .filter(|value| !matches!(value, CellValue::Text(text) if text.trim().is_empty()))
            .count();
        ensure!(
            actual_non_empty == expected.non_empty_cells,
            "staged worksheet cell count changed for {:?}",
            expected.name
        );
    }
    Ok(())
}

fn apply_full_sheet_imports(
    skeleton_path: &Path,
    output_path: &Path,
    operations: &[EditOperation],
) -> Result<String> {
    let workbook_profile = inspect_xlsx_profile(skeleton_path)?;
    let mut imported_source_profiles = BTreeMap::<String, excel_editor::WorkbookProfile>::new();
    for operation in operations {
        if let EditOperation::ImportRange {
            source_workbook, ..
        } = operation
        {
            let source_key = normalized_path_key(source_workbook)?;
            let source_profile = if let Some(profile) = imported_source_profiles.get(&source_key) {
                profile.clone()
            } else {
                let profile = inspect_xlsx_profile(source_workbook).with_context(|| {
                    format!(
                        "inventory full-sheet extraction source {}",
                        source_workbook.display()
                    )
                })?;
                imported_source_profiles.insert(source_key, profile.clone());
                profile
            };
            ensure!(
                source_profile.inventory_complete,
                "full-sheet extraction source has an incomplete OOXML inventory: {}",
                source_workbook.display()
            );
        }
    }
    let plan = ExcelEditPlan {
        request_id: format!(
            "pytools-extract-sheets-{}",
            Local::now().format("%Y%m%d%H%M%S%f")
        ),
        input: skeleton_path.to_path_buf(),
        output: output_path.to_path_buf(),
        format: WorkbookFormat::Xlsx,
        workbook: workbook_profile,
        operations: operations.to_vec(),
        preserve: [
            PreservationRequirement::CellValuesAndTypes,
            PreservationRequirement::Styles,
            PreservationRequirement::MergedRanges,
            PreservationRequirement::RowAndColumnDimensions,
            PreservationRequirement::UnmodifiedPackageParts,
            PreservationRequirement::SheetIdentityAndOrder,
        ]
        .into_iter()
        .collect(),
        drop_allowed: Default::default(),
    };
    plan.validate()?;
    let execution =
        crate::inplace_edit::execute_candidate(&plan, crate::inplace_edit::InPlaceEngine::Openpyxl)
            .context("apply full-sheet extraction through openpyxl")?;
    if execution.engine != excel_editor::EngineId::OpenpyxlWorker {
        validate_full_sheet_imports(operations, output_path)?;
    }
    Ok(execution.engine.to_string())
}

fn append_import_operations(source_path: &Path, sheets: &[ExpectedSheet]) -> Vec<EditOperation> {
    let mut operations = Vec::with_capacity(sheets.len() * 2);
    for sheet in sheets {
        operations.push(EditOperation::CreateSheet {
            name: sheet.name.clone(),
        });
        operations.push(EditOperation::ImportRange {
            source_workbook: source_path.to_path_buf(),
            source_sheet: sheet.name.clone(),
            source_range: format!(
                "A1:{}{}",
                column_name(sheet.max_column.max(1)),
                sheet.max_row.max(1)
            ),
            target_sheet: sheet.name.clone(),
            target_start: "A1".to_owned(),
            copy_values: true,
            copy_formulas: false,
            style_mode: if sheet.full_sheet {
                RangeStyleMode::Full
            } else {
                RangeStyleMode::None
            },
            copy_comments: false,
            copy_merges: sheet.full_sheet,
            copy_row_heights: sheet.full_sheet,
            copy_column_widths: sheet.full_sheet,
            copy_row_hidden: sheet.full_sheet,
            copy_column_hidden: sheet.full_sheet,
            copy_outline_levels: sheet.full_sheet,
            copy_all_row_dimensions: sheet.full_sheet,
            copy_all_column_dimensions: sheet.full_sheet,
            materialize_blank_cells: sheet.full_sheet,
            hide_zero: false,
        });
    }
    operations
}

fn apply_append_imports(
    existing_path: &Path,
    source_path: &Path,
    output_path: &Path,
    expected_sha256: &str,
    sheets: &[ExpectedSheet],
) -> Result<(excel_editor::EngineId, Vec<EditOperation>)> {
    verify_planning_snapshot(existing_path, Some(expected_sha256))?;
    let mut workbook_profile = inspect_xlsx_profile(existing_path).with_context(|| {
        format!(
            "inventory existing extraction output {}",
            existing_path.display()
        )
    })?;
    ensure!(
        workbook_profile.format == WorkbookFormat::Xlsx && workbook_profile.inventory_complete,
        "existing extraction output has an incomplete XLSX inventory: {}",
        existing_path.display()
    );
    let source_profile = inspect_xlsx_profile(source_path)
        .with_context(|| format!("inventory new extraction sheets {}", source_path.display()))?;
    ensure!(
        source_profile.inventory_complete,
        "new extraction sheets have an incomplete OOXML inventory: {}",
        source_path.display()
    );
    let operations = append_import_operations(source_path, sheets);
    let plan = ExcelEditPlan {
        request_id: format!(
            "pytools-extract-sheets-append-{}",
            Local::now().format("%Y%m%d%H%M%S%f")
        ),
        input: existing_path.to_path_buf(),
        output: output_path.to_path_buf(),
        format: WorkbookFormat::Xlsx,
        workbook: workbook_profile,
        operations: operations.clone(),
        preserve: [
            PreservationRequirement::CellValuesAndTypes,
            PreservationRequirement::FormulaText,
            PreservationRequirement::CommentsAndPositions,
            PreservationRequirement::Styles,
            PreservationRequirement::MergedRanges,
            PreservationRequirement::ConditionalFormatting,
            PreservationRequirement::DataValidations,
            PreservationRequirement::DefinedNames,
            PreservationRequirement::RowAndColumnDimensions,
            PreservationRequirement::PageSettings,
            PreservationRequirement::HeaderFooterText,
            PreservationRequirement::Relationships,
            PreservationRequirement::UnmodifiedPackageParts,
            PreservationRequirement::SheetIdentityAndOrder,
            PreservationRequirement::FreezePanes,
            PreservationRequirement::AutoFilter,
        ]
        .into_iter()
        .collect(),
        drop_allowed: Default::default(),
    };
    plan.validate()?;
    let engine = crate::inplace_edit::InPlaceEngine::Openpyxl;
    let execution = if sheets.iter().any(|sheet| sheet.full_sheet) {
        crate::inplace_edit::execute_candidate(&plan, engine)
    } else {
        crate::inplace_edit::execute_append_candidate(&plan, engine)
    }
    .context("追加已提取的工作表")?;
    Ok((execution.engine, operations))
}

fn validate_full_sheet_imports(operations: &[EditOperation], output: &Path) -> Result<()> {
    if !crate::result_validation::check_content() {
        let expected = operations
            .iter()
            .filter_map(|operation| match operation {
                EditOperation::ImportRange { target_sheet, .. } => Some(target_sheet.clone()),
                _ => None,
            })
            .collect::<Vec<_>>();
        return crate::result_validation::check_saved_sheets(&expected, output);
    }
    let mut source_sheets = BTreeMap::<&Path, BTreeSet<&str>>::new();
    let mut target_sheets = BTreeSet::new();
    for operation in operations {
        if let EditOperation::ImportRange {
            source_workbook,
            source_sheet,
            target_sheet,
            ..
        } = operation
        {
            source_sheets
                .entry(source_workbook)
                .or_default()
                .insert(source_sheet);
            target_sheets.insert(target_sheet.as_str());
        }
    }
    let output_dump = read_workbook_sheets(output, &target_sheets)
        .with_context(|| format!("reopen full-sheet candidate {}", output.display()))?;
    let mut source_dumps = BTreeMap::new();
    for operation in operations {
        let EditOperation::ImportRange {
            source_workbook,
            source_sheet,
            target_sheet,
            copy_values,
            copy_formulas,
            copy_comments,
            copy_merges,
            ..
        } = operation
        else {
            continue;
        };
        ensure!(
            *copy_values && !copy_formulas,
            "full-sheet extraction must use cached values only"
        );
        ensure!(
            !copy_comments,
            "ordinary full-sheet extraction must not copy comments"
        );
        let source_dump = match source_dumps.entry(source_workbook.as_path()) {
            std::collections::btree_map::Entry::Occupied(entry) => entry.into_mut(),
            std::collections::btree_map::Entry::Vacant(entry) => entry.insert(
                read_workbook_sheets(source_workbook, &source_sheets[source_workbook.as_path()])
                    .with_context(|| {
                        format!("reopen extraction source {}", source_workbook.display())
                    })?,
            ),
        };
        let source = source_dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == *source_sheet)
            .with_context(|| format!("source worksheet {source_sheet:?} disappeared"))?;
        let target = output_dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == *target_sheet)
            .with_context(|| format!("extracted worksheet {target_sheet:?} is missing"))?;
        for (address, value) in &source.values {
            ensure!(
                target
                    .values
                    .get(address)
                    .is_some_and(|actual| cell_values_match(value, actual)),
                "整表提取后单元格值或类型不一致：源 {source_sheet}!{address}，目标 {target_sheet}!{address}"
            );
        }
        if source.values.len() != target.values.len() {
            let address = target
                .values
                .keys()
                .find(|address| !source.values.contains_key(*address))
                .context("整表提取后非空单元格数量不一致")?;
            bail!("整表提取后出现意外的非空单元格：{target_sheet}!{address}");
        }
        ensure!(
            target.formulas.is_empty(),
            "full-sheet extraction unexpectedly retained formula text in {target_sheet:?}"
        );
        ensure!(
            target.comments.is_empty(),
            "ordinary full-sheet extraction unexpectedly copied comments into {target_sheet:?}"
        );
        if *copy_merges {
            let mut source_merges = source.merges.clone();
            let mut target_merges = target.merges.clone();
            source_merges.sort();
            target_merges.sort();
            ensure!(
                source_merges == target_merges,
                "full-sheet extraction changed merged ranges in {source_sheet:?}"
            );
        }
    }
    Ok(())
}

fn cell_values_match(source: &Value, target: &Value) -> bool {
    let (Ok(source), Ok(target)) = (
        CellValue::from_probe_json(source),
        CellValue::from_probe_json(target),
    ) else {
        return false;
    };
    match (source, target) {
        (CellValue::Number(left), CellValue::Number(right))
        | (CellValue::DateTimeSerial(left), CellValue::DateTimeSerial(right)) => {
            if !left.is_finite() || !right.is_finite() {
                return left == right;
            }
            let scale = left.abs().max(right.abs()).max(1.0);
            (left - right).abs() <= scale * 1e-15
        }
        (CellValue::Text(left), CellValue::Text(right))
        | (CellValue::DateTimeIso(left), CellValue::DateTimeIso(right))
        | (CellValue::DurationIso(left), CellValue::DurationIso(right))
        | (CellValue::Error(left), CellValue::Error(right)) => left == right,
        (CellValue::Integer(left), CellValue::Integer(right)) => left == right,
        (CellValue::Integer(integer), CellValue::Number(number))
        | (CellValue::Number(number), CellValue::Integer(integer)) => {
            number.is_finite() && number.fract() == 0.0 && number as i128 == i128::from(integer)
        }
        (CellValue::Boolean(left), CellValue::Boolean(right)) => left == right,
        (CellValue::Empty, CellValue::Empty) => true,
        _ => false,
    }
}

fn normalized_path_key(path: &Path) -> Result<String> {
    let absolute = if path.is_absolute() {
        path.to_path_buf()
    } else {
        std::env::current_dir()?.join(path)
    };
    let mut normalized = PathBuf::new();
    for component in absolute.components() {
        match component {
            std::path::Component::CurDir => {}
            std::path::Component::ParentDir => {
                normalized.pop();
            }
            other => normalized.push(other.as_os_str()),
        }
    }
    let normalized = normalized.to_string_lossy().into_owned();
    Ok(if cfg!(windows) {
        normalized.to_lowercase()
    } else {
        normalized
    })
}

fn unique_stage_path(output_path: &Path) -> Result<PathBuf> {
    let parent = output_path.parent().context("output path has no parent")?;
    let stem = output_path
        .file_stem()
        .context("output path has no file name")?
        .to_string_lossy();
    let nonce = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .context("system clock is before Unix epoch")?
        .as_nanos();
    Ok(parent.join(format!(
        ".{stem}.{}.{}.stage.xlsx",
        std::process::id(),
        nonce
    )))
}

fn remove_staged_files(staged: &[StagedWorkbook]) {
    for workbook in staged {
        let _ = fs::remove_file(&workbook.stage_path);
    }
}

fn remove_temp_files(paths: &[PathBuf]) {
    for path in paths {
        let _ = fs::remove_file(path);
    }
}

fn column_name(mut column: usize) -> String {
    let mut name = String::new();
    while column > 0 {
        column -= 1;
        name.insert(0, (b'A' + (column % 26) as u8) as char);
        column /= 26;
    }
    name
}

fn path_suffix(path: &Path) -> Option<&str> {
    let name = path.file_name()?.to_str()?;
    let dot = name.rfind('.')?;
    if dot == 0 || dot + 1 == name.len() {
        None
    } else {
        Some(&name[dot + 1..])
    }
}

fn is_empty_cell(value: Option<&Value>) -> bool {
    match value {
        None | Some(Value::Null) => true,
        Some(Value::String(text)) => text.trim().is_empty(),
        Some(Value::Object(object))
            if object.get("type").and_then(Value::as_str) == Some("empty") =>
        {
            true
        }
        Some(Value::Object(object))
            if object.get("type").and_then(Value::as_str) == Some("string") =>
        {
            object
                .get("value")
                .and_then(Value::as_str)
                .map_or(true, |text| text.trim().is_empty())
        }
        Some(_) => false,
    }
}

fn parse_cell(token: &str) -> Option<(usize, usize)> {
    let letters = token
        .bytes()
        .take_while(|byte| byte.is_ascii_alphabetic())
        .count();
    if letters == 0 || letters == token.len() {
        return None;
    }
    let row = token[letters..].parse::<usize>().ok()?;
    if row == 0 {
        return None;
    }
    let column = column_number(&token[..letters]);
    (column > 0).then_some((row, column))
}

fn column_number(letters: &str) -> usize {
    if letters.is_empty() || letters.len() > 3 {
        return 0;
    }
    let column = letters.bytes().fold(0usize, |column, letter| {
        column
            .saturating_mul(26)
            .saturating_add((letter.to_ascii_uppercase() - b'A' + 1) as usize)
    });
    if column > 18_278 {
        0
    } else {
        column
    }
}

fn ordered<T: Ord>(left: T, right: T) -> (T, T) {
    if left <= right {
        (left, right)
    } else {
        (right, left)
    }
}

fn bounded_range(start: usize, end: usize, max: usize) -> Vec<usize> {
    let lower = start.max(1);
    let upper = end.min(max);
    if lower > upper {
        Vec::new()
    } else {
        (lower..=upper).collect()
    }
}

#[cfg(test)]
mod merged_child_values_tests {
    use super::*;

    #[test]
    fn full_sheet_values_allow_equivalent_numeric_storage_only() {
        use serde_json::json;
        let integer = json!({"type":"integer", "value":1});
        let number = json!({"type":"number", "value":1.0});
        assert!(cell_values_match(&integer, &number));
        assert!(cell_values_match(&number, &integer));
        assert!(!cell_values_match(
            &json!({"type":"string", "value":"001"}),
            &number
        ));
        assert!(!cell_values_match(&integer, &json!({"type":"empty"})));
        assert!(!cell_values_match(
            &json!({"type":"integer", "value":9_007_199_254_740_993_i64}),
            &json!({"type":"number", "value":9_007_199_254_740_992.0})
        ));
    }

    #[test]
    fn suppresses_stored_values_in_merged_children_but_keeps_anchor() -> Result<()> {
        let mut values = BTreeMap::new();
        values.insert(
            (1, 1),
            serde_json::json!({"type":"string", "value":"anchor"}),
        );
        values.insert(
            (1, 2),
            serde_json::json!({"type":"string", "value":"child"}),
        );
        values.insert(
            (2, 1),
            serde_json::json!({"type":"string", "value":"child"}),
        );
        values.insert(
            (2, 2),
            serde_json::json!({"type":"string", "value":"child"}),
        );
        values.insert(
            (3, 2),
            serde_json::json!({"type":"string", "value":"outside"}),
        );
        let mut sheet = SparseSheet {
            name: "Merged".to_owned(),
            max_row: 3,
            max_column: 2,
            values,
        };

        let suppressed = suppress_merged_child_values(&mut sheet, &["A1:B2".to_owned()])?;

        assert_eq!(suppressed, 3);
        assert_eq!(sheet.values.len(), 2);
        assert!(sheet.values.contains_key(&(1, 1)));
        assert!(sheet.values.contains_key(&(3, 2)));
        Ok(())
    }
}
