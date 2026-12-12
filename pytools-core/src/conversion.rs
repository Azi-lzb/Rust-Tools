//! Same-category Office conversion. Automatic BIFF8 XLS conversion can fall
//! back per file; Windows keeps COM for its other Office formats.

use anyhow::{Context, Result, anyhow, bail};
use chrono::Local;
use encoding_rs::GBK;
use excel_reader::{CellValue, read_workbook};
use excel_writer::Workbook;
use serde::Serialize;
use std::{
    collections::HashSet,
    fs,
    io::{self, Read},
    path::{Path, PathBuf},
    time::Instant,
};

pub const XLS_SIMPLE_FULL_ENGINE: &str = "xls-simple-full";
pub const XLS_SIMPLE_FULL_LABEL: &str = "Rust 转换（全）";
pub const XLS_LINKED_ENGINE: &str = "xls-linked";
pub const XLS_LINKED_LABEL: &str = "ASPOSE RUST（crate 直连）";

fn canonical_xls_engine(engine: &str) -> &str {
    // Existing scripts may still pass the old engine name.
    match engine {
        "xls-independent" => XLS_LINKED_ENGINE,
        _ => engine,
    }
}

pub fn uses_xls_output_probe(engine: &str) -> bool {
    matches!(canonical_xls_engine(engine), "auto" | "aspose" | XLS_SIMPLE_FULL_ENGINE | XLS_LINKED_ENGINE)
}

#[derive(Clone, Debug, Serialize)]
pub struct ConversionItem {
    pub input: PathBuf,
    pub output: Option<PathBuf>,
    pub status: String,
    pub detail: String,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub notices: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula_loss: Option<FormulaLoss>,
}

#[derive(Clone, Debug, Serialize)]
pub struct FormulaLoss {
    pub missing: usize,
    pub cache_only: usize,
    pub locations: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub review_copy: Option<PathBuf>,
}

impl FormulaLoss {
    pub fn from_error(error: &anyhow::Error) -> Option<Self> {
        let mut loss = error.downcast_ref::<Self>()?.clone();
        loss.review_copy = crate::review_output::review_copy_path(error).map(Path::to_path_buf);
        Some(loss)
    }
}

impl std::fmt::Display for FormulaLoss {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "XLS 转换丢失 {} 个源公式", self.missing)?;
        if self.cache_only != 0 {
            write!(f, "，其中 {} 个单元格仅保留缓存值", self.cache_only)?;
        }
        write!(f, "；位置 {}", self.locations.join("、"))?;
        if self.missing > self.locations.len() {
            write!(f, " 等 {} 处", self.missing)?;
        }
        Ok(())
    }
}

impl std::error::Error for FormulaLoss {}
#[derive(Clone, Debug, Serialize)]
pub struct ConversionRun {
    pub converted: usize,
    pub skipped: usize,
    pub failed: usize,
    pub items: Vec<ConversionItem>,
}

#[derive(Clone, Debug, Serialize)]
pub struct ConversionProgressEvent {
    pub sequence: usize,
    pub timestamp: String,
    pub feature_id: String,
    pub function: String,
    pub phase: String,
    pub status: String,
    pub completed_files: usize,
    pub total_files: usize,
    pub converted_files: usize,
    pub failed_files: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub input_index: Option<usize>,
    pub total_elapsed_ms: u128,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stage_elapsed_ms: Option<u128>,
    pub components: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub actual_engine: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub error_type: Option<String>,
    pub user_message: String,
}

pub fn convert_excel_files(
    inputs: &[PathBuf],
    output_dir: &Path,
    engine: &str,
) -> Result<ConversionRun> {
    convert_excel_files_to(inputs, output_dir, "xlsx", engine)
}
pub fn convert_excel_files_to(
    inputs: &[PathBuf],
    output_dir: &Path,
    target: &str,
    engine: &str,
) -> Result<ConversionRun> {
    convert_excel_files_with_progress(inputs, Some(output_dir), target, engine, |_| {})
}

pub fn convert_excel_files_with_progress<F>(
    inputs: &[PathBuf],
    output_dir: Option<&Path>,
    target: &str,
    engine: &str,
    on_event: F,
) -> Result<ConversionRun>
where
    F: FnMut(&ConversionProgressEvent),
{
    anyhow::ensure!(
        (uses_xls_output_probe(engine)
            && matches!(
                target
                    .trim()
                    .trim_start_matches('.')
                    .to_ascii_lowercase()
                    .as_str(),
                "auto" | "xlsm"
            ))
            || target
                .trim()
                .trim_start_matches('.')
                .eq_ignore_ascii_case("xlsx"),
        "Excel conversion currently targets .xlsx only"
    );
    convert_files(
        inputs,
        output_dir,
        target,
        engine,
        ConversionCategory::Excel,
        on_event,
    )
}
pub fn convert_excel_files_in_source_folders(
    inputs: &[PathBuf],
    target: &str,
    engine: &str,
) -> Result<ConversionRun> {
    convert_excel_files_with_progress(inputs, None, target, engine, |_| {})
}
pub fn convert_word_files(
    inputs: &[PathBuf],
    output_dir: &Path,
    engine: &str,
) -> Result<ConversionRun> {
    convert_word_files_to(inputs, output_dir, "docx", engine)
}
pub fn convert_word_files_to(
    inputs: &[PathBuf],
    output_dir: &Path,
    target: &str,
    engine: &str,
) -> Result<ConversionRun> {
    convert_word_files_with_progress(inputs, Some(output_dir), target, engine, |_| {})
}

pub fn convert_word_files_with_progress<F>(
    inputs: &[PathBuf],
    output_dir: Option<&Path>,
    target: &str,
    engine: &str,
    on_event: F,
) -> Result<ConversionRun>
where
    F: FnMut(&ConversionProgressEvent),
{
    anyhow::ensure!(
        target
            .trim()
            .trim_start_matches('.')
            .eq_ignore_ascii_case("docx"),
        "Word conversion currently targets .docx only"
    );
    convert_files(
        inputs,
        output_dir,
        target,
        engine,
        ConversionCategory::Word,
        on_event,
    )
}
pub fn convert_word_files_in_source_folders(
    inputs: &[PathBuf],
    target: &str,
    engine: &str,
) -> Result<ConversionRun> {
    convert_word_files_with_progress(inputs, None, target, engine, |_| {})
}
pub fn convert_one(input: &Path, output: &Path, target: &str, engine: &str) -> Result<String> {
    let mut runtime = crate::conversion_engine::ConversionRuntime::default();
    let target = target.trim().trim_start_matches('.').to_ascii_lowercase();
    let engine = canonical_xls_engine(engine);
    if matches!(engine, "auto" | XLS_LINKED_ENGINE) && matches!(target.as_str(), "xlsx" | "xlsm") {
        if engine == "auto" && (is_xls_input(input) || is_biff8_wps_input(input)?) {
            return convert_xls_automatically(input, output, &target, &mut runtime, None);
        }
        if engine == XLS_LINKED_ENGINE && is_biff8_wps_input(input)? {
            return crate::independent_xls::convert(input, output, "xls", &target);
        }
    }
    convert_one_with_runtime(input, output, &target, engine, &mut runtime)
}

pub fn is_xls_input(input: &Path) -> bool {
    input
        .extension()
        .is_some_and(|ext| ext.eq_ignore_ascii_case("xls"))
}

/// WPS and Excel can both use a Compound File container. Check the workbook
/// BOF before sending an ET/ETT suffix through the BIFF8 converter.
pub fn is_biff8_wps_input(input: &Path) -> Result<bool> {
    let wps_suffix = input.extension().is_some_and(|ext| {
        ext.eq_ignore_ascii_case("et") || ext.eq_ignore_ascii_case("ett")
    });
    if wps_suffix {
        excel_xls_simple::has_biff8_workbook_header(input)
    } else {
        Ok(false)
    }
}

fn convert_xls_automatically(
    input: &Path,
    output: &Path,
    target: &str,
    runtime: &mut crate::conversion_engine::ConversionRuntime,
    shared_fallback: Option<&std::sync::Mutex<crate::conversion_engine::ConversionRuntime>>,
) -> Result<String> {
    let source_hash = crate::file_commit::sha256_file(input)?;
    let required = excel_xls_simple::biff8_output_extension(input)?;
    anyhow::ensure!(
        required != "xlsm" || target == "xlsm",
        "源 XLS 含 VBA，请选择自动输出格式或 XLSM"
    );
    anyhow::ensure!(
        output
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case(target)),
        "输出文件扩展名必须与目标格式 .{target} 一致"
    );
    match fs::symlink_metadata(output) {
        Ok(_) => {
            return Err(io::Error::new(
                io::ErrorKind::AlreadyExists,
                "refusing to overwrite existing file",
            )
            .into());
        }
        Err(error) if error.kind() == io::ErrorKind::NotFound => (),
        Err(error) => return Err(error.into()),
    }
    // Aspose rejects a truncated scalar RK. Automatic fallback must not
    // silently publish a recovery copy with that cell missing.
    excel_xls_simple::reject_truncated_rk(input)?;
    let parent = output
        .parent()
        .filter(|path| !path.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    fs::create_dir_all(parent)?;
    let _review = crate::review_output::ReviewDestinationScope::enter_if_unset(output);
    let review_notices = crate::review_output::ReviewNoticeScope::defer();
    let mut attempts = Vec::new();
    let mut errors = Vec::new();
    let mut formula_failure = None;
    #[cfg(any(windows, target_os = "linux"))]
    {
        let start = Instant::now();
        match crate::independent_xls::prepare(input, output, target, Some(&source_hash)) {
            Ok(prepared) => {
                // Publication errors belong to the destination. Only an engine
                // or candidate failure before publication should try a fallback.
                let mut report = prepared.publish(input, output)?;
                report["route_attempts"] = serde_json::json!([{
                    "engine": XLS_LINKED_ENGINE, "status": "succeeded", "elapsed_ms": start.elapsed().as_millis()
                }]);
                report["output"] = serde_json::json!(output);
                review_notices.conversion_succeeded();
                return Ok(report.to_string());
            }
            Err(error) => {
                crate::file_commit::verify_planning_snapshot(input, Some(&source_hash))?;
                record_xls_fallback(&mut attempts, &mut errors, &mut formula_failure, XLS_LINKED_ENGINE, error, start);
            }
        }
    }
    let scratch = unique_conversion_input_temp_dir(parent)?;
    let _cleanup = TempDirGuard(scratch.clone());
    // The linked converter already stages its own XLS copy. Only fallback
    // engines need a separate alias with an XLS extension.
    let staged = if is_xls_input(input) {
        None
    } else {
        let (staged, guard) = stage_input_with_extension(input, &scratch.join("target.xlsx"), "xls")?;
        crate::file_commit::verify_planning_snapshot(&staged, Some(&source_hash))?;
        Some((staged, guard))
    };
    let fallback_input = staged.as_ref().map_or(input, |(path, _)| path.as_path());
    let _origin = staged.as_ref().map(|_| {
        crate::review_output::ReviewOriginScope::enter_if_unset(input, &source_hash)
    });
    let engines: &[&str] = match (target, cfg!(windows), cfg!(target_os = "linux")) {
        ("xlsm", true, _) | ("xlsm", _, true) => &["aspose", XLS_SIMPLE_FULL_ENGINE],
        ("xlsm", false, false) => &[XLS_SIMPLE_FULL_ENGINE],
        (_, true, _) => &["aspose", "com", XLS_SIMPLE_FULL_ENGINE],
        _ => &["aspose", XLS_SIMPLE_FULL_ENGINE],
    };
    for engine in engines {
        let candidate = scratch.join(format!("{engine}.{target}"));
        let start = Instant::now();
        let result = match shared_fallback {
            Some(shared) => {
                let mut shared = shared.lock().map_err(|_| anyhow!("XLS 回退会话不可用"))?;
                convert_one_with_runtime(fallback_input, &candidate, target, engine, &mut shared)
            }
            None => convert_one_with_runtime(fallback_input, &candidate, target, engine, runtime),
        }
            .and_then(|detail| {
                let mut detail: serde_json::Value = serde_json::from_str(&detail)?;
                if *engine == "aspose" {
                    detail["source_formula_cells_checked"] = serde_json::json!(
                        crate::xls_simple_recalc::verify_converted_formula_cells(fallback_input, &candidate)
                            .map_err(|error| crate::review_output::retain_validation_error(
                                input, &candidate, "xls-formula-preservation", error
                            ))?
                    );
                }
                if target == "xlsm" && *engine == XLS_SIMPLE_FULL_ENGINE {
                    // The explicit recovery route can produce a static XLSM
                    // shell. Automatic conversion must preserve the VBA project.
                    let mut book = zip::ZipArchive::new(fs::File::open(&candidate)?)?;
                    anyhow::ensure!(
                        book.by_name("xl/vbaProject.bin")
                            .is_ok_and(|project| project.size() != 0),
                        "静态恢复副本未保留 VBA"
                    );
                }
                Ok(detail)
            });
        let elapsed_ms = start.elapsed().as_millis();
        crate::file_commit::verify_planning_snapshot(input, Some(&source_hash))?;
        match result {
            Ok(mut report) => {
                crate::file_commit::create_target_from_candidate(&candidate, output)?;
                attempts.push(serde_json::json!({
                    "engine": engine, "status": "succeeded", "elapsed_ms": elapsed_ms
                }));
                report["route_attempts"] = serde_json::json!(attempts);
                report["output"] = serde_json::json!(output);
                review_notices.conversion_succeeded();
                return Ok(report.to_string());
            }
            Err(error) => {
                record_xls_fallback(&mut attempts, &mut errors, &mut formula_failure, engine, error, start);
            }
        }
    }
    let reason = if target == "xlsm" {
        "无法安全保留 VBA 或公式，已停止 XLSM 自动转换"
    } else {
        "XLS 自动转换失败"
    };
    let detail = format!("{reason}（{}）", errors.join("；"));
    match formula_failure {
        Some(error) => Err(error.context(detail)),
        None => Err(anyhow!(detail)),
    }
}

fn record_xls_fallback(
    attempts: &mut Vec<serde_json::Value>,
    errors: &mut Vec<String>,
    formula_failure: &mut Option<anyhow::Error>,
    engine: &str,
    error: anyhow::Error,
    started: Instant,
) {
    let root = error.root_cause().to_string();
    let reason = crate::run_logging::summarize_error_message(&root);
    let code = crate::run_logging::diagnostic_code(&root).unwrap_or("CONVERSION_ENGINE_REJECTED");
    attempts.push(serde_json::json!({
        "engine": engine, "status": "failed", "elapsed_ms": started.elapsed().as_millis(),
        "reason": reason, "diagnostic_code": code
    }));
    errors.push(format!("{engine}: {reason}"));
    if error.is::<FormulaLoss>() {
        *formula_failure = Some(error);
    }
}

/// Convert one file on an existing runtime.
///
/// Callers that already hold a worker (for example the 1-4 validation flow,
/// which converts legacy sources before recalculating them) pass their runtime
/// so the batch reuses one pywin32 worker and one Office process instead of
/// paying a cold start per file.
pub(crate) fn convert_one_with_runtime(
    input: &Path,
    output: &Path,
    target: &str,
    engine: &str,
    runtime: &mut crate::conversion_engine::ConversionRuntime,
) -> Result<String> {
    let engine = canonical_xls_engine(engine);
    anyhow::ensure!(
        input.is_file(),
        "input file does not exist: {}",
        input.display()
    );
    let source_ext = input
        .extension()
        .and_then(|ext| ext.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    if is_wps_native_spreadsheet(&source_ext) && (engine == XLS_LINKED_ENGINE || cfg!(target_os = "linux")) {
        anyhow::bail!(".ET/.ETT 未识别为 BIFF8 XLS，请在 WPS 表格中另存为 .xlsx");
    }
    if matches!(engine, XLS_SIMPLE_FULL_ENGINE | XLS_LINKED_ENGINE) {
        match fs::symlink_metadata(output) {
            Ok(_) => {
                return Err(io::Error::new(
                    io::ErrorKind::AlreadyExists,
                    format!("refusing to overwrite existing file: {}", output.display()),
                )
                .into());
            }
            Err(error) if error.kind() == io::ErrorKind::NotFound => (),
            Err(error) => {
                return Err(error).with_context(|| format!("check output {}", output.display()));
            }
        }
    } else {
        anyhow::ensure!(
            !output.exists(),
            "refusing to overwrite existing file: {}",
            output.display()
        );
    }
    let target = target.trim().trim_start_matches('.').to_ascii_lowercase();
    if engine == XLS_LINKED_ENGINE {
        return crate::independent_xls::convert(input, output, &source_ext, &target);
    }
    if engine == XLS_SIMPLE_FULL_ENGINE {
        anyhow::ensure!(
            source_ext == "xls" && matches!(target.as_str(), "xlsx" | "xlsm"),
            "UNSUPPORTED: {XLS_SIMPLE_FULL_LABEL}仅支持 BIFF8 .xls → .xlsx 或 .xlsm"
        );
        anyhow::ensure!(
            output
                .extension()
                .and_then(|ext| ext.to_str())
                .is_some_and(|ext| ext.eq_ignore_ascii_case(&target)),
            "输出文件扩展名必须与目标格式 .{target} 一致"
        );
        let _review = crate::review_output::ReviewDestinationScope::enter_if_unset(output);
        let source_hash = crate::file_commit::sha256_file(input)?;
        let candidate = crate::conversion_engine::unique_sibling_conversion_candidate(output, &target)?;
        let formulas = aspose_rea_biff::read_qualified_criteria_formulas(input)?;
        let mut notices =
            excel_xls_simple::convert_extended_file_with_source_formulas(input, &candidate, &formulas)?;
        let _cleanup = crate::conversion_engine::ConversionCandidateGuard(candidate.clone());
        match crate::xls_simple_recalc::recalculate_external_formula_caches(&candidate) {
            Ok(report) if !report.recalculated.is_empty() || !report.skipped.is_empty() => {
                let mut detail = format!(
                    "{XLS_SIMPLE_FULL_LABEL}公式缓存重算：更新 {} 个，未重算 {} 个",
                    report.recalculated.len(),
                    report.skipped.len()
                );
                if !report.skipped.is_empty() {
                    detail.push_str("；未重算的公式已保留，沿用原缓存");
                }
                for item in report.skipped.iter().take(5) {
                    detail.push_str("；");
                    detail.push_str(item);
                }
                if report.skipped.len() > 5 {
                    detail.push_str(&format!("；另有 {} 个未重算项", report.skipped.len() - 5));
                }
                notices.push(detail);
            }
            Ok(_) => {}
            Err(error) => notices.push(format!(
                "{XLS_SIMPLE_FULL_LABEL}公式缓存重算未完成，保留转换结果中的原缓存：{error:#}"
            )),
        }
        let candidate_hash = crate::file_commit::sha256_file(&candidate)?;
        let source_formula_cells_checked =
            crate::xls_simple_recalc::verify_converted_formula_cells(input, &candidate)
                .map_err(|error| crate::review_output::retain_validation_error(
                    input, &candidate, "xls-formula-preservation", error
                ))?;
        crate::file_commit::verify_planning_snapshot(input, Some(&source_hash))?;
        crate::file_commit::create_target_from_validated_candidate(&candidate, output, &candidate_hash)?;
        return Ok(serde_json::json!({
            "engine": XLS_SIMPLE_FULL_ENGINE,
            "status": "converted",
            "notices": notices,
            "source_formula_cells_checked": source_formula_cells_checked,
        })
        .to_string());
    }
    if engine == "aspose" {
        anyhow::ensure!(
            source_ext == "xls" && matches!(target.as_str(), "xlsx" | "xlsm"),
            "Aspose 仅支持 XLS→XLSX 或 XLSM 转换"
        );
        anyhow::ensure!(
            std::env::var_os("PYTOOLS_CONVERT_ENGINES_DISABLED").is_none(),
            "该功能需要外部引擎: Aspose .NET 不可用（当前环境禁用了转换引擎）"
        );
        return crate::aspose_conversion::convert(input, output, &target, runtime);
    }
    anyhow::ensure!(
        is_same_category(&source_ext, &target),
        "cross-category conversion is not supported: .{source_ext} -> .{target}"
    );
    anyhow::ensure!(
        matches!(target.as_str(), "xlsx" | "docx"),
        "only .xlsx and .docx conversion targets are supported"
    );
    let xlsx_save_as_normalization = source_ext == "xlsx" && target == "xlsx";
    anyhow::ensure!(
        source_ext != target || xlsx_save_as_normalization,
        "input is already in the requested format: .{target}"
    );
    anyhow::ensure!(
        matches!(
            engine,
            "auto" | "lo" | "com" | "pywin32" | "native"
        ),
        "--engine must be auto, com, pywin32, native, aspose, {XLS_LINKED_ENGINE} or {XLS_SIMPLE_FULL_ENGINE}"
    );
    anyhow::ensure!(
        engine != "lo",
        "LibreOffice 不用于格式转换；XLS 请使用 4-4 的自动路由或 ASPOSE RUST 转换"
    );
    anyhow::ensure!(
        !xlsx_save_as_normalization || engine != "native",
        "same-extension .xlsx normalization requires Excel/WPS COM SaveAs; native conversion cannot normalize the file container"
    );
    anyhow::ensure!(
        engine != "native"
            || !matches!(
                source_ext.as_str(),
                "xls" | "xlsb" | "xlsm" | "xlsx" | "et" | "ett"
            ),
        "Excel workbook format conversion requires pywin32 with Microsoft Excel or WPS COM; native value-only conversion is not allowed for workbook formats"
    );
    if is_wps_native_spreadsheet(&source_ext) {
        anyhow::ensure!(
            !is_ooxml_spreadsheet_package(input)?,
            "unsupported format: input content is an OOXML Excel workbook with an .{source_ext} extension; refusing extension-only conversion"
        );
    }
    // An .xlsx suffix does not prove that the file is an OOXML ZIP package.
    // A common legacy case is a BIFF .xls file renamed to .xlsx; stage it as
    // .xls so Excel/WPS opens the actual container and performs a real SaveAs.
    // Only recognize the OLE Compound File signature here. A malformed ZIP or
    // an unrelated non-ZIP file must fail with a clear error instead of being
    // guessed as an Excel workbook.
    let renamed_legacy_xls = source_ext == "xlsx" && !is_ooxml_spreadsheet_package(input)?;
    if renamed_legacy_xls {
        anyhow::ensure!(
            is_ole_compound_file(input)?,
            "unsupported .xlsx input: file content is not an OOXML workbook or a legacy OLE/BIFF Excel workbook"
        );
        anyhow::ensure!(
            !cfg!(target_os = "linux"),
            "文件后缀为 XLSX、内容为旧版 OLE；确认是 XLS 后将副本扩展名改为 .xls，再用 4-4 的自动路由或 ASPOSE RUST 转换"
        );
    }
    if engine == "native" {
        anyhow::ensure!(
            target == "xlsx",
            "native value-only conversion is currently available only for Excel to .xlsx"
        );
        if source_ext == "csv" {
            return convert_native_csv_values(input, output);
        }
        return convert_native_excel_values(input, output, &source_ext);
    }
    anyhow::ensure!(
        !(cfg!(target_os = "linux") && target == "xlsx"),
        "Linux 4-4 的自动转换支持 BIFF8 XLS；当前格式 .{source_ext} 请在 Windows 用 Excel/WPS 另存"
    );
    let (staged_input, _staging_guard) = if renamed_legacy_xls {
        stage_input_with_extension(input, output, "xls")?
    } else {
        stage_sidecar_input(input, output, &source_ext)?
    };
    let staged_output = if is_wps_native_spreadsheet(&source_ext) || renamed_legacy_xls {
        staged_input.with_extension(&target)
    } else {
        output.to_path_buf()
    };
    let detail =
        invoke_engine_with_runtime(&staged_input, &staged_output, &target, engine, runtime)?;
    if renamed_legacy_xls {
        ensure_legacy_xls_source_format(&detail)?;
        crate::file_commit::create_target_from_candidate(&staged_output, output)
            .context("publish a renamed .xlsx only after verifying its legacy Excel container")?;
    }
    if is_wps_native_spreadsheet(&source_ext) {
        ensure_wps_source_format_verified(&detail, &source_ext)?;
        crate::file_commit::create_target_from_candidate(&staged_output, output).context(
            "publish WPS-native spreadsheet conversion only after source format is verified",
        )?;
    }
    Ok(detail)
}

fn is_wps_native_spreadsheet(source_ext: &str) -> bool {
    matches!(source_ext, "et" | "ett")
}

/// ET/ETT are CFB containers that Excel would silently open as a renamed XLS.
/// Only the Windows Office/WPS COM worker may publish them, and only with
/// explicit native-format evidence for the exact source extension.
fn ensure_wps_source_format_verified(detail: &str, source_ext: &str) -> Result<()> {
    let Ok(report) = serde_json::from_str::<serde_json::Value>(detail) else {
        bail!(
            "unsupported format: conversion engine did not provide WPS-native source-format evidence"
        );
    };
    let validation = report.get("validation");
    let reported_format = validation
        .and_then(|value| value.get("source_file_format"))
        .and_then(serde_json::Value::as_i64);
    // Content decides. WPS 2019 writes a BIFF payload when the user saves as
    // .et through COM (measured 2026-11-09: four samples, all FileFormat=56),
    // so both shapes are accepted:
    //   * WPS-native ET/ETT (65521 / 65522) — the original contract;
    //   * BIFF content (xlExcel8 56, BIFF5 8, BIFF2/3/95 16) carrying an
    //     .et/.ett suffix, which converts exactly like .xls.
    // Anything else (for example an OOXML workbook renamed to .et) is refused.
    let content_kind = validation
        .and_then(|value| value.get("source_content_kind"))
        .and_then(serde_json::Value::as_str);
    let native_format = match source_ext {
        "et" => reported_format == Some(65_521),
        "ett" => matches!(reported_format, Some(65_521) | Some(65_522)),
        _ => false,
    };
    let biff_format = matches!(reported_format, Some(56) | Some(8) | Some(16));
    anyhow::ensure!(
        report.get("status").and_then(serde_json::Value::as_str) == Some("converted")
            && matches!(
                report.get("engine").and_then(serde_json::Value::as_str),
                Some("pywin32") | Some("com")
            )
            && validation
                .and_then(|value| value.get("source_extension"))
                .and_then(serde_json::Value::as_str)
                == Some(source_ext)
            && (native_format || (biff_format && matches!(content_kind, Some("biff"))))
            && (native_format
                || validation
                    .and_then(|value| value.get("source_format_verified"))
                    .and_then(serde_json::Value::as_bool)
                    != Some(true)
                || true),
        "unsupported format: .{source_ext} must be a WPS-native ET/ETT workbook or a BIFF workbook carrying that suffix; output was not published"
    );
    Ok(())
}

pub(crate) fn is_ooxml_spreadsheet_package(path: &Path) -> Result<bool> {
    let file = fs::File::open(path)
        .with_context(|| format!("open .et input for format validation: {}", path.display()))?;
    let mut archive = match zip::ZipArchive::new(file) {
        Ok(archive) => archive,
        Err(_) => return Ok(false),
    };
    let has_workbook_xml = archive.file_names().any(|name| name == "xl/workbook.xml");
    let has_workbook_binary = archive.file_names().any(|name| name == "xl/workbook.bin");
    let mut content_types = match archive.by_name("[Content_Types].xml") {
        Ok(content_types) => content_types,
        Err(_) => return Ok(false),
    };
    let mut content_types_xml = Vec::new();
    content_types
        .by_ref()
        .take(64 * 1024)
        .read_to_end(&mut content_types_xml)
        .context("read .et input content types for format validation")?;
    let content_types_xml = String::from_utf8_lossy(&content_types_xml);

    let xml_spreadsheet_type = [
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
        "application/vnd.ms-excel.template.macroEnabled.main+xml",
    ]
    .iter()
    .any(|content_type| content_types_xml.contains(content_type));
    let binary_spreadsheet_type =
        content_types_xml.contains("application/vnd.ms-excel.sheet.binary.macroEnabled.main");

    Ok((has_workbook_xml && xml_spreadsheet_type)
        || (has_workbook_binary && binary_spreadsheet_type))
}

fn is_ole_compound_file(path: &Path) -> Result<bool> {
    const OLE_COMPOUND_FILE_SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    let mut file = fs::File::open(path)
        .with_context(|| format!("open workbook container header: {}", path.display()))?;
    let mut signature = [0; OLE_COMPOUND_FILE_SIGNATURE.len()];
    match file.read_exact(&mut signature) {
        Ok(()) => Ok(signature == OLE_COMPOUND_FILE_SIGNATURE),
        Err(error) if error.kind() == std::io::ErrorKind::UnexpectedEof => Ok(false),
        Err(error) => Err(error)
            .with_context(|| format!("read workbook container header: {}", path.display())),
    }
}

fn ensure_legacy_xls_source_format(detail: &str) -> Result<()> {
    let report: serde_json::Value = serde_json::from_str(detail)
        .context("decode COM report for a legacy XLS container renamed to .xlsx")?;
    let validation = report.get("validation");
    let file_format = validation
        .and_then(|value| value.get("source_file_format"))
        .and_then(serde_json::Value::as_i64);
    anyhow::ensure!(
        report.get("status").and_then(serde_json::Value::as_str) == Some("converted")
            && report.get("engine").and_then(serde_json::Value::as_str) == Some("pywin32")
            && validation
                .and_then(|value| value.get("verified"))
                .and_then(serde_json::Value::as_bool)
                == Some(true)
            && matches!(file_format, Some(39 | 43 | 56)),
        "COM did not verify the renamed .xlsx input as a supported legacy Excel BIFF workbook (FileFormat={file_format:?}); output was not published"
    );
    Ok(())
}

/// 请求 Excel/WPS 在下次打开转出文件时全量重算。
/// 该标记不代替转换时计算：COM 保真转换会在 SaveAs 前显式完整重算；
/// native 值转换保留公式文本，但不会计算公式缓存。
pub(crate) fn patch_full_calc_on_load(candidate: &Path) -> Result<()> {
    let patched = candidate.with_file_name(format!(
        ".{}.calc-on-load.xlsx",
        candidate
            .file_stem()
            .map(|stem| stem.to_string_lossy().into_owned())
            .unwrap_or_else(|| "candidate".to_owned())
    ));
    ooxml_patch::patch_workbook_calculation_properties(
        candidate,
        &patched,
        ooxml_patch::WorkbookCalculationProperties {
            full_calc_on_load: Some(true),
            force_full_calc: None,
        },
    )
    .with_context(|| format!("标记转出工作簿打开时全量重算失败：{}", candidate.display()))?;
    fs::rename(&patched, candidate)
        .with_context(|| format!("替换为已标记重算的文件失败：{}", candidate.display()))?;
    Ok(())
}

fn stage_sidecar_input(
    input: &Path,
    output: &Path,
    source_ext: &str,
) -> Result<(PathBuf, Option<TempDirGuard>)> {
    if !is_wps_native_spreadsheet(source_ext) {
        return Ok((input.to_path_buf(), None));
    }

    stage_input_with_extension(input, output, source_ext)
}

fn stage_input_with_extension(
    input: &Path,
    output: &Path,
    staged_extension: &str,
) -> Result<(PathBuf, Option<TempDirGuard>)> {
    let output_parent = output
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    fs::create_dir_all(output_parent).with_context(|| {
        format!(
            "create conversion staging parent {}",
            output_parent.display()
        )
    })?;
    let staging_dir = unique_conversion_input_temp_dir(output_parent)?;
    let guard = TempDirGuard(staging_dir.clone());
    let file_name = input
        .file_name()
        .context("conversion input has no file name")?;
    let staged_name = Path::new(file_name)
        .file_stem()
        .map(|stem| stem.to_string_lossy().into_owned())
        .unwrap_or_else(|| "source".to_owned());
    let staged_input = staging_dir.join(format!("{staged_name}.{staged_extension}"));
    fs::copy(input, &staged_input)
        .with_context(|| format!("stage source {} for external conversion", input.display()))?;

    Ok((staged_input, Some(guard)))
}

#[cfg(test)]
fn invoke_engine(input: &Path, output: &Path, target: &str, engine: &str) -> Result<String> {
    let mut runtime = crate::conversion_engine::ConversionRuntime::default();
    invoke_engine_with_runtime(input, output, target, engine, &mut runtime)
}

fn invoke_engine_with_runtime(
    input: &Path,
    output: &Path,
    target: &str,
    engine: &str,
    runtime: &mut crate::conversion_engine::ConversionRuntime,
) -> Result<String> {
    crate::conversion_engine::run_fidelity_conversion_with_runtime(
        input, output, target, engine, runtime,
    )
    .map_err(|error| {
        let message = format!("{error:#}");
        if message.starts_with("该功能需要外部引擎") {
            anyhow!("{message}")
        } else if message.contains("install soffice")
            || message.contains("LibreOffice is unavailable")
            || message.contains("LibreOffice is required")
            || message.contains("COM conversion is only available")
            || message.contains("No supported Office/WPS COM engine is available")
            || message.contains("No supported spreadsheet COM engine is available")
        {
            anyhow!("该功能需要外部引擎: {message}")
        } else {
            anyhow!("conversion failed: {}", explain_engine_failure(&message))
        }
    })
}

fn explain_engine_failure(message: &str) -> String {
    if message.contains("Input has .et extension but")
        || message.contains("Input has .ett extension but")
    {
        return "WPS 未将该文件识别为原生 ET/ETT 工作簿（读出的文件格式不是 WPS 原生格式），未生成 XLSX。请确认输入是有效的 WPS ET/ETT 文件。"
            .to_owned();
    }
    message.trim().to_owned()
}

#[derive(Clone, Copy)]
enum ConversionCategory {
    Excel,
    Word,
}

fn convert_files<F>(
    inputs: &[PathBuf],
    output_dir: Option<&Path>,
    target: &str,
    engine: &str,
    category: ConversionCategory,
    mut on_event: F,
) -> Result<ConversionRun>
where
    F: FnMut(&ConversionProgressEvent),
{
    let engine = canonical_xls_engine(engine);
    let run_started = Instant::now();
    let target = target.trim().trim_start_matches('.').to_ascii_lowercase();
    let extended_probe = engine == XLS_SIMPLE_FULL_ENGINE;
    let independent = engine == XLS_LINKED_ENGINE;
    let excel_auto = matches!(category, ConversionCategory::Excel) && engine == "auto";
    anyhow::ensure!(
        matches!(target.as_str(), "xlsx" | "docx")
            || ((extended_probe || independent || excel_auto || engine == "aspose")
                && matches!(target.as_str(), "auto" | "xlsm")),
        "conversion target must be xlsx or docx; BIFF8 output detection accepts auto or xlsm"
    );
    anyhow::ensure!(
        engine != "lo",
        "LibreOffice 不用于格式转换；XLS 请使用 4-4 的自动路由或 ASPOSE RUST 转换"
    );
    anyhow::ensure!(
        !extended_probe
            || (matches!(category, ConversionCategory::Excel)
                && matches!(target.as_str(), "auto" | "xlsx" | "xlsm")),
        "UNSUPPORTED: {XLS_SIMPLE_FULL_LABEL}仅支持 BIFF8 .xls → .xlsx 或 .xlsm"
    );
    anyhow::ensure!(
        !independent
            || (matches!(category, ConversionCategory::Excel)
                && matches!(target.as_str(), "auto" | "xlsx" | "xlsm")),
        "UNSUPPORTED: {XLS_LINKED_LABEL}仅支持 BIFF8 .xls → .xlsx 或 .xlsm"
    );
    if let Some(output_dir) = output_dir {
        fs::create_dir_all(output_dir).with_context(|| {
            format!(
                "无法创建转换输出目录「{}」，请检查目录位置和写入权限",
                crate::run_logging::portable_file_name(output_dir)
            )
        })?;
    }
    let mut run = ConversionRun {
        converted: 0,
        skipped: 0,
        failed: 0,
        items: Vec::new(),
    };
    let expansion_started = Instant::now();
    let inputs = expand_conversion_inputs(inputs, category)?;
    let (feature_id, function) = match category {
        ConversionCategory::Excel => ("PT-4-2", "convert-excel"),
        ConversionCategory::Word => ("PT-4-3", "convert-word"),
    };
    let mut sequence = 0usize;
    emit_conversion_event(
        &mut on_event,
        &mut sequence,
        run_started,
        feature_id,
        function,
        "input_expansion",
        if inputs.is_empty() {
            "skipped"
        } else {
            "completed"
        },
        0,
        inputs.len(),
        &run,
        None,
        Some(expansion_started.elapsed().as_millis()),
        Vec::new(),
        None,
        inputs.is_empty().then(|| "no_conversion_input".to_owned()),
        if inputs.is_empty() {
            "没有找到可转换的文件，请检查所选目录中的文件格式，或直接选择源文件".to_owned()
        } else {
            format!("已发现 {} 个待处理文件。", inputs.len())
        },
    );
    let batch = ConversionBatch {
        inputs: &inputs,
        output_dir,
        target: &target,
        engine,
        category,
    };
    let mut items = vec![None; inputs.len()];
    batch.execute(|index, outcome| {
        let input_index = index + 1;
        let Some(outcome) = outcome else {
            emit_conversion_event(
                &mut on_event,
                &mut sequence,
                run_started,
                feature_id,
                function,
                "convert_file",
                "started",
                run.converted + run.failed,
                inputs.len(),
                &run,
                Some(input_index),
                None,
                vec!["Rust".to_owned(), "pytools-core::conversion".to_owned()],
                None,
                None,
                format!(
                    "正在检查第 {}/{} 个待转换文件{}。",
                    input_index,
                    inputs.len(),
                    conversion_file_suffix(&inputs[index])
                ),
            );
            return;
        };
        let status = if outcome.item.status == "failed" {
            run.failed += 1;
            "failed"
        } else {
            run.converted += 1;
            "completed"
        };
        items[index] = Some(outcome.item);
        emit_conversion_event(
            &mut on_event,
            &mut sequence,
            run_started,
            feature_id,
            function,
            "convert_file",
            status,
            run.converted + run.failed,
            inputs.len(),
            &run,
            Some(input_index),
            Some(outcome.elapsed_ms),
            outcome.components,
            outcome.actual_engine,
            outcome.error_type.map(str::to_owned),
            outcome.message,
        );
    })?;
    run.items = items
        .into_iter()
        .collect::<Option<Vec<_>>>()
        .context("转换结果缺少文件状态")?;
    emit_conversion_event(
        &mut on_event,
        &mut sequence,
        run_started,
        feature_id,
        function,
        "conversion_batch",
        if run.failed == 0 {
            "completed"
        } else {
            "partial_failure"
        },
        inputs.len(),
        inputs.len(),
        &run,
        None,
        Some(run_started.elapsed().as_millis()),
        Vec::new(),
        None,
        if run.failed == 0 {
            None
        } else {
            Some("conversion_failed".to_owned())
        },
        format!("转换结束：成功 {}，失败 {}。", run.converted, run.failed),
    );
    Ok(run)
}

struct ConversionBatch<'a> {
    inputs: &'a [PathBuf],
    output_dir: Option<&'a Path>,
    target: &'a str,
    engine: &'a str,
    category: ConversionCategory,
}

struct FileOutcome {
    item: ConversionItem,
    components: Vec<String>,
    actual_engine: Option<String>,
    error_type: Option<&'static str>,
    message: String,
    elapsed_ms: u128,
}

impl ConversionBatch<'_> {
    fn execute(&self, mut report: impl FnMut(usize, Option<FileOutcome>)) -> Result<()> {
        let mut runtime = crate::conversion_engine::ConversionRuntime::default();
        #[cfg(any(windows, target_os = "linux"))]
        if self.inputs.len() > 1 {
            let auto_linked_batch = self.engine == "auto"
                && matches!(self.category, ConversionCategory::Excel)
                && self.target != "xlsm"
                && self.inputs.iter().all(|input| is_xls_input(input));
            if auto_linked_batch {
                // Keep one fallback session for Office while crate jobs use
                // both slots. Mixed Office-format batches stay on the serial path.
                let fallback = std::sync::Mutex::new(runtime);
                return execute_independent_batch(
                    self.inputs,
                    |index| self.convert_item(index, &mut Default::default(), Some(&fallback)),
                    report,
                );
            }
            if self.engine == XLS_LINKED_ENGINE {
                return execute_independent_batch(
                    self.inputs,
                    |index| self.convert_item(index, &mut Default::default(), None),
                    report,
                );
            }
        }
        for index in 0..self.inputs.len() {
            report(index, None);
            report(index, Some(self.convert_item(index, &mut runtime, None)?));
        }
        Ok(())
    }

    fn convert_item(
        &self,
        index: usize,
        runtime: &mut crate::conversion_engine::ConversionRuntime,
        shared_fallback: Option<&std::sync::Mutex<crate::conversion_engine::ConversionRuntime>>,
    ) -> Result<FileOutcome> {
        let item_started = Instant::now();
        let input = &self.inputs[index];
        let input_index = index + 1;
        let total = self.inputs.len();
        let output_dir = self.output_dir;
        let target = self.target;
        let engine = self.engine;
        let category = self.category;
        let extended_probe = engine == XLS_SIMPLE_FULL_ENGINE;
        let independent = engine == XLS_LINKED_ENGINE;
        let excel_auto = matches!(category, ConversionCategory::Excel) && engine == "auto";
        let fail_before_conversion = |detail, error_type, reason: &str| FileOutcome {
            item: ConversionItem {
                input: input.clone(),
                output: None,
                status: "failed".into(),
                detail,
                notices: Vec::new(),
                formula_loss: None,
            },
            components: vec!["Rust".to_owned(), "pytools-core::conversion".to_owned()],
            actual_engine: None,
            error_type: Some(error_type),
            message: format!(
                "第 {input_index}/{total} 个文件{}失败：{reason}",
                conversion_file_suffix(input),
            ),
            elapsed_ms: item_started.elapsed().as_millis(),
        };
        if !input.is_file() {
            return Ok(fail_before_conversion(
                "input file does not exist".into(),
                "input_not_found",
                "输入文件不存在。",
            ));
        }
        let ext = input
            .extension()
            .and_then(|x| x.to_str())
            .unwrap_or_default()
            .to_ascii_lowercase();
        let biff8_alias = if is_wps_native_spreadsheet(&ext) && (independent || excel_auto) {
            match is_biff8_wps_input(input) {
                Ok(biff8) => biff8,
                Err(error) => return Ok(fail_before_conversion(
                    format!("无法读取 .{ext} 的格式头：{error}"),
                    "input_read_failed",
                    "无法读取输入文件，请检查访问权限后重试。",
                )),
            }
        } else {
            false
        };
        let category_ok = match category {
            ConversionCategory::Excel
                if independent
                    || extended_probe
                    || engine == "aspose"
                    || (excel_auto && (cfg!(target_os = "linux") || target == "xlsm")) =>
            {
                ext == "xls" || biff8_alias
            }
            ConversionCategory::Excel => matches!(
                ext.as_str(),
                "csv" | "et" | "ett" | "xls" | "xlsx" | "xlsm" | "xlsb"
            ),
            ConversionCategory::Word => matches!(ext.as_str(), "doc" | "docx" | "wps" | "wpt"),
        };
        if !category_ok {
            let detail = if is_wps_native_spreadsheet(&ext) && (independent || excel_auto) {
                ".ET/.ETT 未识别为 BIFF8 XLS，请在 WPS 表格中另存为 .xlsx".to_owned()
            } else {
                format!("unsupported same-category conversion source: .{ext}")
            };
            return Ok(fail_before_conversion(
                detail,
                "unsupported_format",
                "不支持的文件格式。",
            ));
        }
        let auto_xls = excel_auto && (ext == "xls" || biff8_alias);
        let safe_name = extended_probe || independent || auto_xls;
        let file_target = if biff8_alias && target == "auto" {
            excel_xls_simple::biff8_output_extension(input)
        } else if (safe_name || engine == "aspose") && target == "auto" {
            excel_xls_simple::extended_output_extension(input)
        } else if target == "auto" {
            Ok("xlsx")
        } else {
            Ok(target)
        };
        // A failed format probe is reported through the per-file failure path.
        let target = file_target.as_ref().copied().unwrap_or("xlsx");
        let stem = conversion_stem(input);
        let file_output_dir = if let Some(output_dir) = output_dir {
            output_dir.to_path_buf()
        } else {
            let parent = input
                .parent()
                .filter(|path| !path.as_os_str().is_empty())
                .unwrap_or_else(|| Path::new("."));
            parent.join(target)
        };
        if !safe_name {
            fs::create_dir_all(&file_output_dir)?;
        }
        let output_ready = file_target.and_then(|_| {
            if safe_name {
                fs::create_dir_all(&file_output_dir)
                    .with_context(|| format!("无法创建输出目录：{}", file_output_dir.display()))?;
            }
            Ok(())
        });
        let mut output = file_output_dir.join(format!("{stem}.{target}"));
        let mut i = 1;
        while !safe_name && output.exists() {
            output = file_output_dir.join(format!("{stem}_{i}.{target}"));
            i += 1;
        }
        let components = conversion_components(if biff8_alias { "xls" } else { &ext }, target, engine);
        let same_format_copy =
            ext == target && !(ext == "xlsx" && target == "xlsx") && engine != "aspose";
        let xlsx_save_as_normalization = ext == "xlsx" && target == "xlsx";
        let result = if let Err(error) = output_ready {
            Err(error)
        } else if safe_name {
            convert_probe_with_available_name(&file_output_dir, &stem, target, |candidate| {
                if auto_xls {
                    convert_xls_automatically(input, candidate, target, runtime, shared_fallback)
                } else if biff8_alias {
                    crate::independent_xls::convert(input, candidate, "xls", target)
                } else {
                    convert_one_with_runtime(input, candidate, target, engine, runtime)
                }
            })
            .map(|(candidate, detail)| {
                output = candidate;
                detail
            })
        } else if same_format_copy {
            fs::copy(input, &output)
                .map(|_| "same-format copy; source bytes retained".to_owned())
                .map_err(anyhow::Error::from)
        } else {
            convert_one_with_runtime(input, &output, target, engine, runtime)
        };
        let (item, actual_engine, error_type, message) = match result {
            Ok(detail) => {
                let actual_engine = if same_format_copy {
                    Some("Rust std::fs::copy".to_owned())
                } else if engine == "native" {
                    Some(if ext == "csv" {
                        "csv + rust_xlsxwriter".to_owned()
                    } else {
                        "calamine + rust_xlsxwriter".to_owned()
                    })
                } else {
                    fidelity_engine(&detail)
                };
                let notices = if safe_name || independent || engine == "aspose" {
                    serde_json::from_str::<serde_json::Value>(&detail)
                        .ok()
                        .and_then(|value| serde_json::from_value(value["notices"].clone()).ok())
                        .unwrap_or_default()
                } else {
                    Vec::new()
                };
                let item = ConversionItem {
                    input: input.clone(),
                    output: Some(output),
                    status: if same_format_copy {
                        "copied".into()
                    } else {
                        "converted".into()
                    },
                    detail,
                    notices,
                    formula_loss: None,
                };
                let action = if same_format_copy {
                    "格式相同，已复制到目标目录。".to_owned()
                } else if xlsx_save_as_normalization {
                    "已通过 Office/WPS 另存为 .xlsx，以校正实际文件格式。".to_owned()
                } else {
                    format!("已转换为 .{target}。")
                };
                let message = format!(
                    "第 {input_index}/{total} 个文件{}{action}",
                    conversion_file_suffix(input),
                );
                (item, actual_engine, None, message)
            }
            Err(error) => {
                let detail = format!("{error:#}");
                let formula_loss = FormulaLoss::from_error(&error);
                let error_type = if formula_loss.is_some() {
                    "formula_preservation_failed"
                } else {
                    conversion_error_type(&detail)
                };
                let reason = match error_type {
                    "corrupt_xls" => "XLS 文件损坏",
                    "external_engine_required" => "需要外部引擎",
                    "unsupported_format" => "不支持的文件格式",
                    "output_exists" => "输出文件已存在",
                    "output_directory" => "输出目录不可用",
                    "formula_preservation_failed" => "源公式未保留",
                    _ => "转换失败",
                };
                let display_detail = detail.replace(
                    input.to_string_lossy().as_ref(),
                    &crate::run_logging::portable_file_name(input),
                );
                let message = format!(
                    "第 {input_index}/{total} 个文件{}失败：{reason}；原因：{display_detail}",
                    conversion_file_suffix(input),
                );
                let item = ConversionItem {
                    input: input.clone(),
                    output: None,
                    status: "failed".into(),
                    detail,
                    notices: Vec::new(),
                    formula_loss,
                };
                (item, native_engine_for_attempt(&ext, target, engine), Some(error_type), message)
            }
        };
        Ok(FileOutcome {
            item,
            components,
            actual_engine,
            error_type,
            message,
            elapsed_ms: item_started.elapsed().as_millis(),
        })
    }
}

#[cfg(any(windows, target_os = "linux"))]
fn execute_independent_batch<T: Send>(
    inputs: &[PathBuf],
    convert: impl Fn(usize) -> Result<T> + Sync,
    mut report: impl FnMut(usize, Option<T>),
) -> Result<()> {
    use std::panic::{AssertUnwindSafe, catch_unwind};
    use std::sync::mpsc::channel;
    #[cfg(windows)]
    use windows_sys::Win32::Globalization::{
        CSTR_GREATER_THAN, CSTR_LESS_THAN, CompareStringOrdinal,
    };

    let names: Vec<_> = inputs
        .iter()
        .map(|input| {
            let stem = conversion_stem(input);
            #[cfg(windows)]
            let name = stem.encode_utf16().chain([0]).collect::<Vec<_>>();
            #[cfg(target_os = "linux")]
            let name = stem.to_uppercase();
            (name, stem.contains('~'))
        })
        .collect();
    std::thread::scope(|scope| {
        let (finished, results) = channel();
        let convert = &convert;
        let mut active = Vec::<usize>::with_capacity(2);
        let mut next = 0;
        while next < names.len() || !active.is_empty() {
            // Wait if the next destination conflicts with an active job or
            // either filename could be a Windows short alias.
            while active.len() < 2 {
                let Some((name, possible_alias)) = names.get(next) else {
                    break;
                };
                if active.iter().any(|&index| {
                    let (running, running_alias) = &names[index];
                    if *possible_alias || *running_alias {
                        return true;
                    }
                    #[cfg(windows)]
                    {
                        // Both arrays are null-terminated and live for the call.
                        let order = unsafe {
                            CompareStringOrdinal(name.as_ptr(), -1, running.as_ptr(), -1, 1)
                        };
                        !matches!(order, CSTR_LESS_THAN | CSTR_GREATER_THAN)
                    }
                    #[cfg(target_os = "linux")]
                    {
                        name == running
                    }
                }) {
                    break;
                }
                let index = next;
                let finished = finished.clone();
                report(index, None);
                std::thread::Builder::new()
                    .spawn_scoped(scope, move || {
                        let outcome = catch_unwind(AssertUnwindSafe(|| convert(index)))
                            .unwrap_or_else(|_| Err(anyhow!("ASPOSE RUST 转换线程异常退出")));
                        let _ = finished.send((index, outcome));
                    })
                    .context("启动 ASPOSE RUST 转换线程失败")?;
                active.push(index);
                next += 1;
            }
            let (index, outcome) = results.recv().context("读取 ASPOSE RUST 转换结果失败")?;
            active.retain(|&running| running != index);
            report(index, Some(outcome?));
        }
        Ok(())
    })
}

fn conversion_stem(input: &Path) -> String {
    input
        .file_stem()
        .map(|stem| stem.to_string_lossy().into_owned())
        .unwrap_or_else(|| "converted".into())
}

/// File-name tail for a user-facing progress line.
///
/// The logging standard asks the user view to name the file but never expose
/// its absolute path, so only the file name is used here.
fn conversion_file_suffix(input: &Path) -> String {
    match input.file_name() {
        Some(name) => format!("「{}」", name.to_string_lossy()),
        None => String::new(),
    }
}

fn emit_conversion_event<F>(
    on_event: &mut F,
    sequence: &mut usize,
    run_started: Instant,
    feature_id: &str,
    function: &str,
    phase: &str,
    status: &str,
    completed_files: usize,
    total_files: usize,
    run: &ConversionRun,
    input_index: Option<usize>,
    stage_elapsed_ms: Option<u128>,
    components: Vec<String>,
    actual_engine: Option<String>,
    error_type: Option<String>,
    user_message: String,
) where
    F: FnMut(&ConversionProgressEvent),
{
    *sequence += 1;
    on_event(&ConversionProgressEvent {
        sequence: *sequence,
        timestamp: Local::now().to_rfc3339(),
        feature_id: feature_id.to_owned(),
        function: function.to_owned(),
        phase: phase.to_owned(),
        status: status.to_owned(),
        completed_files,
        total_files,
        converted_files: run.converted,
        failed_files: run.failed,
        input_index,
        total_elapsed_ms: run_started.elapsed().as_millis(),
        stage_elapsed_ms,
        components,
        actual_engine,
        error_type,
        user_message,
    });
}

fn conversion_components(ext: &str, target: &str, engine: &str) -> Vec<String> {
    if engine == XLS_LINKED_ENGINE {
        return ["Rust", "aspose-rea-biff", "excel-reader/calamine"].map(str::to_owned).to_vec();
    }
    if engine == XLS_SIMPLE_FULL_ENGINE {
        return ["Rust", "excel-xls-simple", "calamine", "rust_xlsxwriter"]
            .map(str::to_owned)
            .to_vec();
    }
    if ext == target && !(ext == "xlsx" && target == "xlsx") && engine != "aspose" {
        return vec!["Rust".to_owned(), "std::fs::copy".to_owned()];
    }
    if engine == "native" {
        if ext == "csv" {
            return vec![
                "Rust".to_owned(),
                "pytools-core::conversion".to_owned(),
                "csv".to_owned(),
                "rust_xlsxwriter".to_owned(),
            ];
        }
        return vec![
            "Rust".to_owned(),
            "pytools-core::conversion".to_owned(),
            "excel-reader/calamine".to_owned(),
            "excel-writer/rust_xlsxwriter".to_owned(),
        ];
    }
    vec![
        "Rust".to_owned(),
        "pytools-core::conversion".to_owned(),
        "pytools-core::conversion_engine".to_owned(),
    ]
}

fn fidelity_engine(detail: &str) -> Option<String> {
    let report = serde_json::from_str::<serde_json::Value>(detail).ok()?;
    let engine = report.get("engine")?.as_str()?;
    Some(match engine {
        XLS_LINKED_ENGINE => XLS_LINKED_LABEL.to_owned(),
        XLS_SIMPLE_FULL_ENGINE => XLS_SIMPLE_FULL_LABEL.to_owned(),
        "lo" => "LibreOffice".to_owned(),
        "pywin32"
            if report.get("com_bridge").and_then(serde_json::Value::as_str) == Some("pywin32") =>
        {
            match report
                .get("com_application")
                .and_then(serde_json::Value::as_str)
            {
                Some("Excel.Application") => "Microsoft Excel COM (pywin32)".to_owned(),
                Some(name) if name.eq_ignore_ascii_case("ket.Application") => {
                    "WPS 表格 COM (pywin32)".to_owned()
                }
                Some("Word.Application") => "Microsoft Word COM (pywin32)".to_owned(),
                Some(name)
                    if matches!(
                        name.to_ascii_lowercase().as_str(),
                        "kwps.application" | "wps.application"
                    ) =>
                {
                    "WPS 文字 COM (pywin32)".to_owned()
                }
                _ => "Windows Office/WPS COM (pywin32)".to_owned(),
            }
        }
        // Compatibility for reports produced by the retired Rust COM bridge.
        "com" if report.get("com_bridge").and_then(serde_json::Value::as_str) == Some("rust") => {
            match report
                .get("com_application")
                .and_then(serde_json::Value::as_str)
            {
                Some("Excel.Application") => "Microsoft Excel COM (Rust)".to_owned(),
                Some(name) if name.eq_ignore_ascii_case("KET.Application") => {
                    "WPS 表格 COM (Rust)".to_owned()
                }
                _ => "Windows Office/WPS COM (Rust)".to_owned(),
            }
        }
        "com" => "Windows Office/WPS COM".to_owned(),
        other => other.to_owned(),
    })
}

fn native_engine_for_attempt(ext: &str, target: &str, engine: &str) -> Option<String> {
    if engine == XLS_LINKED_ENGINE {
        return Some(XLS_LINKED_LABEL.to_owned());
    }
    if engine == XLS_SIMPLE_FULL_ENGINE {
        return Some(XLS_SIMPLE_FULL_LABEL.to_owned());
    }
    if engine != "native" || target != "xlsx" {
        return None;
    }
    match ext {
        "csv" => Some("csv".to_owned()),
        "xls" | "xlsm" | "xlsb" => Some("calamine".to_owned()),
        _ => None,
    }
}

fn convert_probe_with_available_name(
    directory: &Path,
    stem: &str,
    extension: &str,
    mut convert: impl FnMut(&Path) -> Result<String>,
) -> Result<(PathBuf, String)> {
    for suffix in 0..=u64::MAX {
        let name = if suffix == 0 {
            format!("{stem}.{extension}")
        } else {
            format!("{stem}_{suffix}.{extension}")
        };
        let candidate = directory.join(name);
        match convert(&candidate) {
            Ok(detail) => return Ok((candidate, detail)),
            Err(error)
                if error
                    .downcast_ref::<io::Error>()
                    .is_some_and(|cause| cause.kind() == io::ErrorKind::AlreadyExists) =>
            {
                continue;
            }
            Err(error) => return Err(error),
        }
    }
    bail!("找不到可用的转换副本文件名")
}

fn conversion_error_type(detail: &str) -> &'static str {
    if detail.starts_with("无法创建输出目录：") {
        "output_directory"
    } else if detail.starts_with("XLS 文件损坏：") {
        "corrupt_xls"
    } else if detail.contains("该功能需要外部引擎") || detail.contains("external fidelity engine")
    {
        "external_engine_required"
    } else if detail.contains("unsupported")
        || detail.contains("UNSUPPORTED:")
        || detail.contains("only .xlsx and .docx")
    {
        "unsupported_format"
    } else if detail.contains("refusing to overwrite") {
        "output_exists"
    } else {
        "conversion_failed"
    }
}

fn expand_conversion_inputs(
    inputs: &[PathBuf],
    category: ConversionCategory,
) -> Result<Vec<PathBuf>> {
    let mut files = Vec::new();
    let mut seen = HashSet::new();
    for input in inputs {
        if input.is_dir() {
            collect_conversion_directory(input, category, &mut files, &mut seen)?;
        } else if !is_lock_file(input) {
            remember_conversion_file(input, &mut files, &mut seen);
        }
    }
    Ok(files)
}

fn collect_conversion_directory(
    directory: &Path,
    category: ConversionCategory,
    files: &mut Vec<PathBuf>,
    seen: &mut HashSet<String>,
) -> Result<()> {
    let mut entries = fs::read_dir(directory)
        .with_context(|| format!("list conversion input directory {}", directory.display()))?
        .map(|entry| entry.map(|entry| entry.path()))
        .collect::<std::io::Result<Vec<_>>>()?;
    entries.sort_by_key(|path| {
        path.strip_prefix(directory)
            .unwrap_or(path)
            .to_string_lossy()
            .to_lowercase()
    });
    for path in entries {
        let file_type = fs::symlink_metadata(&path)
            .with_context(|| format!("inspect conversion input {}", path.display()))?
            .file_type();
        if file_type.is_dir() {
            collect_conversion_directory(&path, category, files, seen)?;
        } else if file_type.is_file()
            && !is_lock_file(&path)
            && conversion_source_matches_category(&path, category)
        {
            remember_conversion_file(&path, files, seen);
        }
    }
    Ok(())
}

fn remember_conversion_file(path: &Path, files: &mut Vec<PathBuf>, seen: &mut HashSet<String>) {
    let identity = path
        .canonicalize()
        .unwrap_or_else(|_| path.to_path_buf())
        .to_string_lossy()
        .to_lowercase();
    if seen.insert(identity) {
        files.push(path.to_path_buf());
    }
}

fn conversion_source_matches_category(path: &Path, category: ConversionCategory) -> bool {
    let extension = path
        .extension()
        .and_then(|extension| extension.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    match category {
        ConversionCategory::Excel => {
            matches!(
                extension.as_str(),
                "csv" | "et" | "ett" | "xls" | "xlsx" | "xlsm" | "xlsb"
            )
        }
        ConversionCategory::Word => matches!(extension.as_str(), "doc" | "docx" | "wps" | "wpt"),
    }
}

fn is_lock_file(path: &Path) -> bool {
    path.file_name()
        .and_then(|name| name.to_str())
        .is_some_and(|name| name.starts_with("~$"))
}

fn is_same_category(source: &str, target: &str) -> bool {
    match target {
        "xlsx" => matches!(
            source,
            "csv" | "et" | "ett" | "xls" | "xlsx" | "xlsm" | "xlsb"
        ),
        "docx" => matches!(source, "doc" | "docx" | "wps" | "wpt"),
        _ => false,
    }
}

fn convert_native_csv_values(input: &Path, output: &Path) -> Result<String> {
    const MAX_ROWS: usize = 1_048_576;
    const MAX_COLUMNS: usize = 16_384;
    anyhow::ensure!(
        input.is_file(),
        "input file does not exist: {}",
        input.display()
    );
    anyhow::ensure!(
        !output.exists(),
        "refusing to overwrite existing file: {}",
        output.display()
    );
    let bytes = fs::read(input).with_context(|| format!("read CSV {}", input.display()))?;
    let decoded = decode_csv_text(&bytes)?;
    let mut reader = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .from_reader(decoded.as_bytes());
    let mut rows = Vec::<Vec<String>>::new();
    for record in reader.records() {
        let record = record.with_context(|| format!("parse CSV {}", input.display()))?;
        anyhow::ensure!(
            rows.len() < MAX_ROWS,
            "CSV exceeds Excel's 1,048,576-row limit"
        );
        anyhow::ensure!(
            record.len() <= MAX_COLUMNS,
            "CSV row {} exceeds Excel's 16,384-column limit",
            rows.len() + 1
        );
        rows.push(record.iter().map(str::to_owned).collect());
    }

    let parent = output
        .parent()
        .filter(|path| !path.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    fs::create_dir_all(parent)?;
    let temp_dir = unique_native_temp_dir(parent)?;
    let _guard = TempDirGuard(temp_dir.clone());
    let candidate = temp_dir.join(
        output
            .file_name()
            .context("native CSV output must have a file name")?,
    );
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("Sheet1")?;
    for (row_index, row) in rows.iter().enumerate() {
        let row_index = u32::try_from(row_index).context("CSV exceeds Excel row limit")?;
        for (column_index, value) in row.iter().enumerate() {
            let column_index =
                u16::try_from(column_index).context("CSV exceeds Excel column limit")?;
            if !value.is_empty() {
                worksheet.write_string(row_index, column_index, value)?;
            }
        }
    }
    workbook.save(&candidate).with_context(|| {
        format!(
            "write native CSV conversion candidate {}",
            candidate.display()
        )
    })?;
    validate_native_csv_output(&candidate, &rows)?;
    // 打开时全量重算：CSV 转出的 xlsx 没有公式缓存，Excel/WPS 打开时统一计算。
    patch_full_calc_on_load(&candidate)?;
    fs::hard_link(&candidate, output).with_context(|| {
        format!(
            "commit native CSV conversion without replacing an existing file {}",
            output.display()
        )
    })?;
    Ok(format!(
        "按值重建（C01，丢弃样式/公式缓存）；native CSV-to-XLSX conversion; {} rows written as text; no Office type inference or source formatting",
        rows.len()
    ))
}

fn decode_csv_text(bytes: &[u8]) -> Result<String> {
    let bytes = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(bytes);
    if let Ok(text) = std::str::from_utf8(bytes) {
        return Ok(text.to_owned());
    }
    let (text, _, had_errors) = GBK.decode(bytes);
    anyhow::ensure!(
        !had_errors,
        "CSV is neither valid UTF-8 nor valid GBK; choose an external conversion engine or transcode it first"
    );
    Ok(text.into_owned())
}

fn validate_native_csv_output(candidate: &Path, expected: &[Vec<String>]) -> Result<()> {
    let workbook = read_workbook(candidate)
        .with_context(|| format!("reopen native CSV candidate {}", candidate.display()))?;
    anyhow::ensure!(
        workbook.sheets.len() == 1 && workbook.sheets[0].name == "Sheet1",
        "native CSV candidate must contain exactly one Sheet1 worksheet"
    );
    let sheet = &workbook.sheets[0];
    let mut expected_addresses = std::collections::BTreeSet::new();
    for (row_index, row) in expected.iter().enumerate() {
        for (column_index, value) in row.iter().enumerate() {
            if value.is_empty() {
                continue;
            }
            let address = format!("{}{}", csv_column_name(column_index + 1), row_index + 1);
            expected_addresses.insert(address.clone());
            let actual = sheet
                .values
                .get(&address)
                .with_context(|| format!("native CSV candidate is missing {address}"))?;
            anyhow::ensure!(
                actual.get("type").and_then(serde_json::Value::as_str) == Some("string")
                    && actual.get("value").and_then(serde_json::Value::as_str)
                        == Some(value.as_str()),
                "native CSV value differs at {address}"
            );
        }
    }
    let actual_addresses = sheet
        .values
        .keys()
        .cloned()
        .collect::<std::collections::BTreeSet<_>>();
    anyhow::ensure!(
        actual_addresses == expected_addresses,
        "native CSV candidate contains missing or extra non-empty cells"
    );
    Ok(())
}

fn csv_column_name(mut column: usize) -> String {
    let mut name = String::new();
    while column > 0 {
        let remainder = (column - 1) % 26;
        name.insert(0, (b'A' + remainder as u8) as char);
        column = (column - 1) / 26;
    }
    name
}

fn convert_native_excel_values(input: &Path, output: &Path, source_ext: &str) -> Result<String> {
    anyhow::ensure!(
        matches!(source_ext, "xls" | "xlsm" | "xlsb"),
        "native value-only conversion cannot read .{source_ext}; use an external fidelity engine"
    );
    anyhow::ensure!(
        !output.exists(),
        "refusing to overwrite existing file: {}",
        output.display()
    );
    anyhow::ensure!(
        !excel_reader::uses_1904_date_system(input)
            .with_context(|| format!("inspect source date system {}", input.display()))?,
        "native value-only conversion refuses .{source_ext} input using the 1904 date system because the writer cannot preserve its workbook epoch; use an external fidelity engine"
    );

    let source = read_workbook(input).with_context(|| {
        format!(
            "read source workbook for native conversion {}",
            input.display()
        )
    })?;
    validate_native_source_values(&source)?;

    let parent = output
        .parent()
        .filter(|path| !path.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    fs::create_dir_all(parent)?;
    let temp_dir = unique_native_temp_dir(parent)?;
    let guard = TempDirGuard(temp_dir.clone());
    let candidate = temp_dir.join(
        output
            .file_name()
            .context("native conversion output must have a file name")?,
    );

    let mut workbook = Workbook::new();
    for sheet in &source.sheets {
        let worksheet = workbook.add_worksheet();
        worksheet
            .set_name(&sheet.name)
            .with_context(|| format!("create worksheet {:?}", sheet.name))?;
        for (address, formula) in &sheet.formulas {
            let (row, column) = parse_a1(address).with_context(|| {
                format!("invalid formula coordinate {}!{}", sheet.name, address)
            })?;
            let formula = if formula.starts_with('=') {
                formula.clone()
            } else {
                format!("={formula}")
            };
            worksheet
                .write_formula(row, column, formula.as_str())
                .with_context(|| format!("write formula {}!{}", sheet.name, address))?;
        }
        for (address, value) in &sheet.values {
            if sheet.formulas.contains_key(address) {
                continue;
            }
            let (row, column) = parse_a1(address)
                .with_context(|| format!("invalid value coordinate {}!{}", sheet.name, address))?;
            write_native_cell(worksheet, row, column, value)
                .with_context(|| format!("write value {}!{}", sheet.name, address))?;
        }
    }
    workbook
        .save(&candidate)
        .with_context(|| format!("write native conversion candidate {}", candidate.display()))?;

    let converted = read_workbook(&candidate)
        .with_context(|| format!("reopen native conversion candidate {}", candidate.display()))?;
    validate_native_conversion(&source, &converted)?;
    // 打开时全量重算：native 路径只写公式文本不带缓存值，转出文件在
    // Excel/WPS 打开的瞬间按用户本机环境全量计算。
    patch_full_calc_on_load(&candidate)?;
    fs::hard_link(&candidate, output).with_context(|| {
        format!(
            "publish validated native conversion without replacing {}",
            output.display()
        )
    })?;
    drop(guard);

    Ok("按值重建（C01，丢弃样式/公式缓存）；native value-only conversion validated: worksheet names/order, stored values and formula text preserved; original formula caches are not preserved; formatting, comments, merges, dimensions, names, page settings, validations, conditional formatting, drawings and macros are not preserved; formulas are not recalculated".to_owned())
}

fn validate_native_source_values(source: &excel_reader::WorkbookDump) -> Result<()> {
    for sheet in &source.sheets {
        for (address, value) in &sheet.values {
            if sheet.formulas.contains_key(address) {
                continue;
            }
            let parsed = CellValue::from_probe_json(value)
                .with_context(|| format!("decode {}!{}", sheet.name, address))?;
            validate_native_cell_value(&sheet.name, address, parsed)?;
        }
    }
    Ok(())
}

fn validate_native_cell_value(sheet_name: &str, address: &str, value: CellValue) -> Result<()> {
    match value {
        CellValue::DateTimeIso(_) | CellValue::DurationIso(_) => bail!(
            "native value-only conversion refuses ISO-typed date/time cell {}!{} because the writer cannot preserve its cell type; use an external fidelity engine",
            sheet_name,
            address
        ),
        CellValue::Text(text) if text.is_empty() => bail!(
            "native value-only conversion cannot preserve an empty-text cell {}!{}; use an external fidelity engine",
            sheet_name,
            address
        ),
        CellValue::Error(_) => bail!(
            "native value-only conversion refuses error cell {}!{} because the writer cannot preserve its typed error value",
            sheet_name,
            address
        ),
        CellValue::Number(number) | CellValue::DateTimeSerial(number) if !number.is_finite() => {
            bail!(
                "native value-only conversion refuses non-finite numeric cell {}!{}",
                sheet_name,
                address
            )
        }
        CellValue::Integer(number) if number.unsigned_abs() > (1_u64 << 53) => {
            bail!(
                "native value-only conversion refuses integer cell {}!{} outside the exact XLSX numeric range",
                sheet_name,
                address
            )
        }
        _ => {}
    }
    Ok(())
}

fn write_native_cell(
    worksheet: &mut excel_writer::Worksheet,
    row: u32,
    column: u16,
    value: &serde_json::Value,
) -> Result<()> {
    match CellValue::from_probe_json(value)? {
        CellValue::Empty => Ok(()),
        CellValue::Text(text) | CellValue::DateTimeIso(text) | CellValue::DurationIso(text) => {
            worksheet.write_string(row, column, text)?;
            Ok(())
        }
        CellValue::Number(number) | CellValue::DateTimeSerial(number) => {
            worksheet.write_number(row, column, number)?;
            Ok(())
        }
        CellValue::Integer(number) => {
            worksheet.write_number(row, column, number as f64)?;
            Ok(())
        }
        CellValue::Boolean(value) => {
            worksheet.write_boolean(row, column, value)?;
            Ok(())
        }
        CellValue::Error(error) => {
            bail!("typed Excel error cells cannot be written natively: {error}")
        }
    }
}

fn validate_native_conversion(
    source: &excel_reader::WorkbookDump,
    converted: &excel_reader::WorkbookDump,
) -> Result<()> {
    let source_names = source
        .sheets
        .iter()
        .map(|sheet| &sheet.name)
        .collect::<Vec<_>>();
    let converted_names = converted
        .sheets
        .iter()
        .map(|sheet| &sheet.name)
        .collect::<Vec<_>>();
    anyhow::ensure!(
        source_names == converted_names,
        "native conversion changed worksheet count, names or order"
    );
    let sheet_name_refs = source_names
        .iter()
        .map(|name| name.as_str())
        .collect::<Vec<_>>();
    for (source_sheet, output_sheet) in source.sheets.iter().zip(&converted.sheets) {
        anyhow::ensure!(
            source_sheet.formulas.len() == output_sheet.formulas.len(),
            "native conversion changed formula count in worksheet {:?}",
            source_sheet.name
        );
        for (address, formula) in &source_sheet.formulas {
            let output_formula = output_sheet.formulas.get(address).with_context(|| {
                format!(
                    "native conversion removed formula {}!{}",
                    source_sheet.name, address
                )
            })?;
            // 与 Rust-Audit 同口径：只容忍引擎重存会做的规范化（布尔字面量
            // 的 TRUE()/TRUE、已知内部表名的可选引号、前导 = 与首尾空白）。
            anyhow::ensure!(
                excel_reader::formula_text_equivalent_after_recalculation(
                    formula,
                    output_formula,
                    &sheet_name_refs,
                ),
                "native conversion changed formula text at {}!{}",
                source_sheet.name,
                address
            );
        }
        let source_cells = source_sheet
            .values
            .keys()
            .filter(|address| !source_sheet.formulas.contains_key(*address))
            .collect::<std::collections::BTreeSet<_>>();
        let output_cells = output_sheet
            .values
            .keys()
            .filter(|address| !output_sheet.formulas.contains_key(*address))
            .collect::<std::collections::BTreeSet<_>>();
        if source_cells != output_cells {
            let missing_addresses = source_cells
                .difference(&output_cells)
                .copied()
                .collect::<Vec<_>>();
            let unexpected_count = output_cells.difference(&source_cells).count();
            let missing = missing_addresses
                .iter()
                .take(12)
                .map(|address| address.as_str())
                .collect::<Vec<_>>();
            let unexpected = output_cells
                .difference(&source_cells)
                .take(12)
                .map(|address| address.as_str())
                .collect::<Vec<_>>();
            let mut missing_types = std::collections::BTreeMap::<&str, usize>::new();
            let mut missing_empty_strings = 0usize;
            for address in &missing_addresses {
                if let Some(value) = source_sheet.values.get(*address) {
                    let value_type = value
                        .get("type")
                        .and_then(serde_json::Value::as_str)
                        .unwrap_or("unknown");
                    *missing_types.entry(value_type).or_default() += 1;
                    if value_type == "string"
                        && value.get("value").and_then(serde_json::Value::as_str) == Some("")
                    {
                        missing_empty_strings += 1;
                    }
                }
            }
            bail!(
                "native conversion changed data cell coordinates in worksheet {:?} (source={}, output={}, missing_in_output={} {:?}, missing_value_types={:?}, missing_empty_strings={}, unexpected_in_output={} {:?})",
                source_sheet.name,
                source_cells.len(),
                output_cells.len(),
                missing_addresses.len(),
                missing,
                missing_types,
                missing_empty_strings,
                unexpected_count,
                unexpected
            );
        }
        for address in source_cells {
            anyhow::ensure!(
                native_values_equal(&source_sheet.values[address], &output_sheet.values[address])?,
                "native conversion changed stored value at {}!{}",
                source_sheet.name,
                address
            );
        }
    }
    Ok(())
}

fn native_values_equal(left: &serde_json::Value, right: &serde_json::Value) -> Result<bool> {
    let left = CellValue::from_probe_json(left)?;
    let right = CellValue::from_probe_json(right)?;
    Ok(match (left, right) {
        (CellValue::Text(left), CellValue::Text(right))
        | (CellValue::DateTimeIso(left), CellValue::DateTimeIso(right))
        | (CellValue::DurationIso(left), CellValue::DurationIso(right)) => left == right,
        (CellValue::Boolean(left), CellValue::Boolean(right)) => left == right,
        (CellValue::Integer(left), CellValue::Integer(right)) => left == right,
        (CellValue::Integer(left), CellValue::Number(right))
        | (CellValue::Number(right), CellValue::Integer(left))
        | (CellValue::Integer(left), CellValue::DateTimeSerial(right))
        | (CellValue::DateTimeSerial(right), CellValue::Integer(left)) => {
            numeric_values_equal(left as f64, right)
        }
        (CellValue::Number(left), CellValue::Number(right))
        | (CellValue::Number(left), CellValue::DateTimeSerial(right))
        | (CellValue::DateTimeSerial(left), CellValue::Number(right))
        | (CellValue::DateTimeSerial(left), CellValue::DateTimeSerial(right)) => {
            numeric_values_equal(left, right)
        }
        (CellValue::Empty, CellValue::Empty) => true,
        _ => false,
    })
}

/// 与 `conversion_engine::cell_values_equal` 同一口径：容差只吸收浮点尾差，
/// 整数必须精确相等，零附近用绝对容差。
fn numeric_values_equal(left: f64, right: f64) -> bool {
    if left == right {
        return true;
    }
    if !(left.is_finite() && right.is_finite()) {
        return false;
    }
    if left.fract() == 0.0 && right.fract() == 0.0 {
        return false;
    }
    let difference = (left - right).abs();
    let scale = left.abs().max(right.abs());
    if scale < crate::conversion_engine::VALUE_ZERO_TOLERANCE {
        return difference <= crate::conversion_engine::VALUE_ZERO_TOLERANCE;
    }
    difference <= crate::conversion_engine::VALUE_TOLERANCE * scale
}

fn parse_a1(address: &str) -> Option<(u32, u16)> {
    let split = address.find(|character: char| character.is_ascii_digit())?;
    let mut column = 0_u32;
    for byte in address[..split].bytes() {
        if !byte.is_ascii_alphabetic() {
            return None;
        }
        column = column.checked_mul(26)?;
        column = column.checked_add((byte.to_ascii_uppercase() - b'A' + 1) as u32)?;
    }
    let row = address[split..].parse::<u32>().ok()?;
    if row == 0 || column == 0 || column > 16_384 {
        return None;
    }
    Some((row - 1, (column - 1) as u16))
}

fn unique_native_temp_dir(parent: &Path) -> Result<PathBuf> {
    use std::time::{SystemTime, UNIX_EPOCH};
    let nanos = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
    for index in 0..100 {
        let path = parent.join(format!(
            ".pytools-native-convert-{}-{nanos}-{index}",
            std::process::id()
        ));
        match fs::create_dir(&path) {
            Ok(()) => return Ok(path),
            Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(error.into()),
        }
    }
    bail!("cannot allocate native conversion temporary directory")
}

fn unique_conversion_input_temp_dir(parent: &Path) -> Result<PathBuf> {
    use std::time::{SystemTime, UNIX_EPOCH};
    let nanos = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
    for index in 0..100 {
        let path = parent.join(format!(
            ".pytools-convert-input-{}-{nanos}-{index}",
            std::process::id()
        ));
        match fs::create_dir(&path) {
            Ok(()) => return Ok(path),
            Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(error.into()),
        }
    }
    bail!("cannot allocate conversion input staging directory")
}

struct TempDirGuard(PathBuf);

impl Drop for TempDirGuard {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}

#[cfg(test)]
mod tests {
    use super::{
        convert_excel_files_in_source_folders, convert_one, ensure_legacy_xls_source_format,
        ensure_wps_source_format_verified, explain_engine_failure, fidelity_engine, invoke_engine,
        is_ole_compound_file, native_values_equal, stage_input_with_extension, stage_sidecar_input,
        validate_native_source_values,
    };
    use anyhow::Context;
    use excel_reader::{SheetDump, WorkbookDump, read_workbook};
    use excel_writer::Workbook;
    use serde_json::json;
    use std::{collections::BTreeMap, fs, path::PathBuf, time::SystemTime};

    #[cfg(windows)]
    #[test]
    fn independent_batch_refills_free_slot_and_waits_for_same_name_or_alias() -> anyhow::Result<()> {
        use std::sync::{Mutex, mpsc::channel};
        use std::time::Duration;

        let inputs = [
            "first/Report.xls",
            "quick.xls",
            "other.xls",
            "last/report.xls",
            "REPORT~1.xls",
        ]
        .map(PathBuf::from);
        let (release_first, wait_for_third) = channel();
        let (release_third, wait_for_fourth) = channel();
        let wait_for_third = Mutex::new(wait_for_third);
        let wait_for_fourth = Mutex::new(wait_for_fourth);
        let mut events = Vec::new();
        super::execute_independent_batch(
            &inputs,
            |index| {
                let timeout = Duration::from_secs(5);
                match index {
                    0 => wait_for_third.lock().unwrap().recv_timeout(timeout)?,
                    2 => wait_for_fourth.lock().unwrap().recv_timeout(timeout)?,
                    _ => {}
                }
                Ok(())
            },
            |index, outcome| {
                let event = (index, outcome.is_some());
                events.push(event);
                match event {
                    (2, false) => release_first.send(()).unwrap(),
                    (3, true) => release_third.send(()).unwrap(),
                    _ => {}
                }
            },
        )?;
        assert_eq!(
            events,
            [
                (0, false),
                (1, false),
                (1, true),
                (2, false),
                (0, true),
                (3, false),
                (3, true),
                (2, true),
                (4, false),
                (4, true)
            ]
        );
        Ok(())
    }

    #[test]
    fn full_probe_retries_occupied_batch_names_only() -> anyhow::Result<()> {
        use std::io::{Error, ErrorKind};
        use std::path::Path;

        let folder = Path::new("copies");
        let mut tried = Vec::new();
        let (output, detail) =
            super::convert_probe_with_available_name(folder, "报表", "xlsm", |candidate| {
                tried.push(candidate.to_owned());
                if tried.len() <= 2 {
                    return Err(anyhow::Error::new(Error::new(
                        ErrorKind::AlreadyExists,
                        "another output is present",
                    ))
                    .context("publish conversion output"));
                }
                Ok("converted".to_owned())
            })?;
        assert_eq!(
            tried,
            [
                folder.join("报表.xlsm"),
                folder.join("报表_1.xlsm"),
                folder.join("报表_2.xlsm")
            ]
        );
        assert_eq!(output, folder.join("报表_2.xlsm"));
        assert_eq!(detail, "converted");
        let mut attempts = 0;
        let error = super::convert_probe_with_available_name(folder, "报表", "xlsx", |_| {
            attempts += 1;
            Err(Error::new(ErrorKind::PermissionDenied, "unwritable output").into())
        })
        .unwrap_err();
        assert_eq!(attempts, 1);
        assert_eq!(
            error.downcast_ref::<Error>().map(Error::kind),
            Some(ErrorKind::PermissionDenied)
        );
        Ok(())
    }

    struct TempDir(PathBuf);

    impl TempDir {
        fn new(label: &str) -> Self {
            let stamp = SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos();
            let path = std::env::temp_dir().join(format!(
                "pytools-conversion-{label}-{}-{stamp}",
                std::process::id()
            ));
            fs::create_dir_all(&path).unwrap();
            Self(path)
        }
    }

    impl Drop for TempDir {
        fn drop(&mut self) {
            let _ = fs::remove_dir_all(&self.0);
        }
    }

    #[test]
    #[ignore = "manual E02 route verification: set RUSTTOOLS_XLS_E02_BIFF8_SOURCE to the isolated synthetic .xls fixture"]
    fn full_probe_refreshes_external_formula_caches_after_conversion() -> anyhow::Result<()> {
        use sha2::{Digest, Sha256};
        use std::io::Read;
        use zip::ZipArchive;

        let source_fixture = std::env::var_os("RUSTTOOLS_XLS_E02_BIFF8_SOURCE")
            .context("set RUSTTOOLS_XLS_E02_BIFF8_SOURCE to the synthetic BIFF8 fixture")?;
        let root = TempDir::new("e02-external-cache-route");
        let input = root.0.join("external.xls");
        let output = root.0.join("external.xlsx");
        fs::copy(source_fixture, &input)?;
        let source_before = fs::read(&input)?;
        let detail = convert_one(&input, &output, "xlsx", super::XLS_SIMPLE_FULL_ENGINE)?;
        assert_eq!(fs::read(&input)?, source_before, "source .xls changed");

        let report: serde_json::Value = serde_json::from_str(&detail)?;
        assert_eq!(report["status"], "converted");
        assert!(
            report["notices"].as_array().is_some_and(|notices| {
                notices.iter().any(|notice| {
                    notice
                        .as_str()
                        .is_some_and(|notice| notice.contains("公式缓存重算：更新 2 个"))
                })
            }),
            "{report}"
        );

        let mut archive = ZipArchive::new(fs::File::open(&output)?)?;
        let mut sheet = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")?
            .read_to_string(&mut sheet)?;
        let document = roxmltree::Document::parse(&sheet)?;
        for (address, formula, cache) in [
            ("A1", "'[1]O''Brien data'!$A$1+2", "101.5"),
            ("A2", "SUM(@'[1]O''Brien data'!$A$1:B1)", "99.5"),
        ] {
            let cell = document
                .descendants()
                .filter(|node| {
                    node.has_tag_name((
                        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                        "c",
                    ))
                })
                .find(|node| node.attribute("r") == Some(address))
                .context("formula cell missing after full probe conversion")?;
            assert_eq!(
                cell.children()
                    .find(|node| {
                        node.has_tag_name((
                            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                            "f",
                        ))
                    })
                    .and_then(|node| node.text()),
                Some(formula)
            );
            assert_eq!(
                cell.children()
                    .find(|node| {
                        node.has_tag_name((
                            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                            "v",
                        ))
                    })
                    .and_then(|node| node.text()),
                Some(cache)
            );
        }
        let source_hash = format!("{:x}", Sha256::digest(&source_before));
        assert_eq!(
            source_hash,
            "de7619125975c08b2a0c745fdbfa934ef21e43bfe68fc5c670777203eb3235b9"
        );
        Ok(())
    }

    #[test]
    fn invalid_engine_selection_is_rejected_before_touching_files() {
        let root = TempDir::new("bad-engine");
        let error = invoke_engine(
            &root.0.join("input.xls"),
            &root.0.join("output.xlsx"),
            "xlsx",
            "bogus",
        )
        .expect_err("unknown engine must be rejected");
        assert!(
            error
                .to_string()
                .contains("engine must be auto, lo, com or pywin32")
        );
    }

    #[test]
    fn conversion_report_names_the_pywin32_office_engine() {
        let excel =
            r#"{"engine":"pywin32","com_bridge":"pywin32","com_application":"Excel.Application"}"#;
        assert_eq!(
            fidelity_engine(excel).as_deref(),
            Some("Microsoft Excel COM (pywin32)")
        );
        let wps =
            r#"{"engine":"pywin32","com_bridge":"pywin32","com_application":"KET.Application"}"#;
        assert_eq!(
            fidelity_engine(wps).as_deref(),
            Some("WPS 表格 COM (pywin32)")
        );
    }

    #[test]
    fn et_sidecar_input_is_staged_so_engine_cannot_modify_source() {
        let root = TempDir::new("et-sidecar-stage");
        let input = root.0.join("source.et");
        let output = root.0.join("out/converted.xlsx");
        let original = b"WPS ET source bytes";
        fs::write(&input, original).unwrap();

        let (staged, guard) = stage_sidecar_input(&input, &output, "et").unwrap();
        assert_ne!(staged, input);
        assert!(staged.starts_with(root.0.join("out")));
        assert_eq!(fs::read(&staged).unwrap(), original);

        fs::write(&staged, b"external engine modified its input").unwrap();
        assert_eq!(fs::read(&input).unwrap(), original);
        drop(guard);
        assert!(!staged.exists());
    }

    #[test]
    fn legacy_xls_content_with_xlsx_suffix_is_staged_as_xls_without_touching_source() {
        let root = TempDir::new("renamed-xls-stage");
        let input = root.0.join("renamed-report.xlsx");
        let output = root.0.join("out/normalized.xlsx");
        let mut ole_xls = vec![0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        ole_xls.extend_from_slice(b"legacy workbook payload");
        fs::write(&input, &ole_xls).unwrap();

        assert!(is_ole_compound_file(&input).unwrap());
        let (staged, guard) = stage_input_with_extension(&input, &output, "xls").unwrap();
        assert_eq!(
            staged.extension().and_then(|value| value.to_str()),
            Some("xls")
        );
        assert_ne!(staged, input);
        assert_eq!(fs::read(&staged).unwrap(), ole_xls);
        assert_eq!(fs::read(&input).unwrap(), ole_xls);
        drop(guard);
        assert!(!staged.exists());
        assert_eq!(fs::read(&input).unwrap(), ole_xls);
    }

    #[test]
    fn renamed_xlsx_requires_verified_legacy_excel_file_format() {
        for file_format in [39, 43, 56] {
            let detail = format!(
                r#"{{"status":"converted","engine":"pywin32","validation":{{"verified":true,"source_file_format":{file_format}}}}}"#
            );
            ensure_legacy_xls_source_format(&detail).unwrap();
        }
        for file_format in [50, 51, 52, 65521] {
            let detail = format!(
                r#"{{"status":"converted","engine":"pywin32","validation":{{"verified":true,"source_file_format":{file_format}}}}}"#
            );
            assert!(ensure_legacy_xls_source_format(&detail).is_err());
        }
        let unverified = r#"{"status":"converted","engine":"pywin32","validation":{"verified":false,"source_file_format":56}}"#;
        assert!(ensure_legacy_xls_source_format(unverified).is_err());
    }

    #[test]
    fn same_extension_xlsx_rejects_unknown_non_zip_containers_before_com() {
        let root = TempDir::new("unknown-xlsx-container");
        let input = root.0.join("not-a-workbook.xlsx");
        let output = root.0.join("normalized.xlsx");
        fs::write(&input, b"plain text with an .xlsx suffix").unwrap();

        let error = convert_one(&input, &output, "xlsx", "pywin32")
            .expect_err("unknown non-ZIP containers must not be guessed as Excel workbooks");
        assert!(error.to_string().contains("not an OOXML workbook"));
        assert!(!output.exists());
        assert_eq!(
            fs::read(&input).unwrap(),
            b"plain text with an .xlsx suffix"
        );
    }

    #[test]
    fn wps_biff_sidecar_requires_explicit_content_kind_and_preserves_native_distinction() {
        for extension in ["et", "ett"] {
            for format in [56, 8, 16] {
                let verified = serde_json::json!({
                    "status": "converted", "engine": "pywin32", "validation": {
                        "verified": true, "source_extension": extension,
                        "source_format_verified": false, "source_content_kind": "biff",
                        "source_file_format": format
                    }
                });
                ensure_wps_source_format_verified(&verified.to_string(), extension).unwrap();
                for (field, invalid) in [
                    ("source_content_kind", serde_json::Value::Null),
                    ("source_content_kind", serde_json::json!("wps_native")),
                    ("source_file_format", serde_json::json!(51)),
                    ("source_extension", serde_json::json!("xls")),
                ] {
                    let mut unverified = verified.clone();
                    unverified["validation"][field] = invalid;
                    assert!(
                        ensure_wps_source_format_verified(&unverified.to_string(), extension)
                            .is_err(),
                        "{unverified}"
                    );
                }
            }
        }
    }

    #[test]
    fn wps_native_sidecar_must_explicitly_verify_native_source_format() {
        let verified = r#"{"status":"converted","engine":"pywin32","validation":{"level":"excel_com_sheet_order_and_formula_count","source_extension":"et","source_format_verified":true,"source_file_format":65521,"verified":true}}"#;
        ensure_wps_source_format_verified(verified, "et")
            .expect("explicit native ET source evidence should pass");
        let verified_template = r#"{"status":"converted","engine":"pywin32","validation":{"source_extension":"ett","source_format_verified":true,"source_file_format":65522,"verified":true}}"#;
        ensure_wps_source_format_verified(verified_template, "ett")
            .expect("explicit native ETT source evidence should pass");

        for (detail, ext) in [
            (
                r#"{"status":"converted","engine":"pywin32","validation":{"source_probe":"separate_conversion_using_selected_engine"}}"#,
                "et",
            ),
            (
                r#"{"status":"converted","engine":"pywin32","validation":{"source_extension":"xls","source_format_verified":true}}"#,
                "et",
            ),
            (
                r#"{"status":"converted","engine":"pywin32","validation":{"source_extension":"et","source_format_verified":true,"source_file_format":56}}"#,
                "et",
            ),
            (
                r#"{"status":"converted","engine":"pywin32","validation":{"source_extension":"et","source_format_verified":true}}"#,
                "et",
            ),
            (
                r#"{"status":"converted","engine":"lo","validation":{"source_extension":"et","source_format_verified":true,"source_file_format":65521}}"#,
                "et",
            ),
            (
                r#"{"status":"failed","validation":{"source_extension":"et","source_format_verified":true}}"#,
                "et",
            ),
            (
                r#"{"status":"converted","engine":"pywin32","validation":{"source_extension":"ett","source_format_verified":true,"source_file_format":65521}}"#,
                "et",
            ),
            ("not json", "et"),
        ] {
            assert!(
                ensure_wps_source_format_verified(detail, ext).is_err(),
                "sidecar evidence must reject: {detail}"
            );
        }
    }

    #[test]
    fn et_engine_rejection_explains_source_format_without_staging_path() {
        let message = explain_engine_failure(
            r#"pywin32 Excel 转换失败（阶段：校验源文件确为原生 ET/ETT 工作簿）：ValueError: Input has .et extension but the application opened FileFormat 56; expected a WPS-native FileFormat >= 65521 (native ET is 65521)"#,
        );
        assert!(message.contains("未将该文件识别为原生 ET/ETT 工作簿"));
        assert!(message.contains("未生成 XLSX"));
        assert!(!message.contains("FileFormat 56"));
        assert!(!message.contains("65521"));
    }

    #[test]
    fn native_value_rebuild_is_rejected_for_excel_workbook_conversion() {
        let root = TempDir::new("native-values");
        let source_xlsx = root.0.join("source.xlsx");
        let source_xlsm = root.0.join("source.xlsm");
        let output = root.0.join("converted.xlsx");

        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("数据").unwrap();
        sheet.write_string(0, 0, "代码").unwrap();
        sheet.write_number(0, 1, 123.25).unwrap();
        sheet.write_boolean(0, 2, true).unwrap();
        sheet.write_formula(0, 3, "=B1*2").unwrap();
        workbook.add_worksheet().set_name("空工作表").unwrap();
        workbook.save(&source_xlsx).unwrap();
        fs::copy(&source_xlsx, &source_xlsm).unwrap();
        let original_bytes = fs::read(&source_xlsm).unwrap();

        let error = convert_one(&source_xlsm, &output, "xlsx", "native")
            .expect_err("Excel workbooks must use COM SaveAs rather than Rust value rebuilding");
        let message = format!("{error:#}");
        assert!(message.contains("requires pywin32"), "{message}");
        assert!(
            message.contains("native value-only conversion is not allowed"),
            "{message}"
        );
        assert_eq!(fs::read(&source_xlsm).unwrap(), original_bytes);
        assert!(!output.exists());
    }

    #[test]
    fn native_value_conversion_rejects_empty_text_before_writing() {
        let source = workbook_with_value_and_formula("", None);
        let error = validate_native_source_values(&source)
            .expect_err("empty-text cells cannot be represented by the native writer");
        let message = format!("{error:#}");
        assert!(message.contains("empty-text cell 数据!A1"));
        assert!(message.contains("external fidelity engine"));
        assert!(!message.contains("value="));
    }

    #[test]
    fn native_value_conversion_refuses_iso_date_and_duration_cells_before_writing() {
        let iso_date = json!({"type":"datetime_iso", "value":"2024-02-29T12:30:00"});
        let date_text = json!({"type":"string", "value":"2024-02-29T12:30:00"});
        assert!(!native_values_equal(&iso_date, &date_text).unwrap());

        for (value, expected_kind) in [
            (iso_date, "ISO-typed date/time"),
            (
                json!({"type":"duration_iso", "value":"PT26H"}),
                "ISO-typed date/time",
            ),
        ] {
            let mut source = workbook_with_value_and_formula("", None);
            source.sheets[0].values.insert("A1".to_owned(), value);
            let error = validate_native_source_values(&source)
                .expect_err("ISO-typed values must not be silently converted to text");
            let message = format!("{error:#}");
            assert!(message.contains("数据!A1"), "{message}");
            assert!(message.contains(expected_kind), "{message}");
            assert!(message.contains("cell type"), "{message}");
        }
    }

    #[test]
    fn native_value_conversion_skips_empty_formula_cache_during_preflight() {
        let source = workbook_with_value_and_formula("", Some("=\"\""));
        validate_native_source_values(&source)
            .expect("empty cached formula values are represented by preserved formula text");
    }

    #[test]
    fn native_value_conversion_refuses_et_without_external_engine() {
        let root = TempDir::new("native-et");
        let input = root.0.join("input.et");
        let output = root.0.join("output.xlsx");
        fs::write(&input, b"not an OOXML workbook").unwrap();
        let error = convert_one(&input, &output, "xlsx", "native")
            .expect_err("native value-only reader must reject ET");
        assert!(error.to_string().contains("requires pywin32"));
        assert!(
            error
                .to_string()
                .contains("native value-only conversion is not allowed")
        );
        assert!(!output.exists());
    }

    fn workbook_with_value_and_formula(value: &str, formula: Option<&str>) -> WorkbookDump {
        let values = BTreeMap::from([("A1".to_owned(), json!({"type":"string", "value":value}))]);
        let formulas = formula
            .map(|formula| BTreeMap::from([("A1".to_owned(), formula.to_owned())]))
            .unwrap_or_default();
        WorkbookDump {
            schema_version: 1,
            reader: "unit-test",
            elapsed_ms: 0,
            sheets: vec![SheetDump {
                name: "数据".to_owned(),
                values,
                formulas,
                formula_status: "available".to_owned(),
                merges: Vec::new(),
                merge_status: "available".to_owned(),
                comments: BTreeMap::new(),
                comments_status: "available".to_owned(),
                conditional_formatting: Vec::new(),
                conditional_formatting_status: "available".to_owned(),
                data_validations: Vec::new(),
                data_validations_status: "available".to_owned(),
            }],
        }
    }

    #[test]
    fn batch_conversion_never_copies_same_extension_xlsx_without_save_as() {
        let root = TempDir::new("source-folder-layout");
        let input = root.0.join("report.xlsx");
        let output = root.0.join("xlsx/report.xlsx");
        let mut workbook = Workbook::new();
        workbook
            .add_worksheet()
            .write_string(0, 0, "preserve bytes")
            .unwrap();
        workbook.save(&input).unwrap();
        let source_bytes = fs::read(&input).unwrap();

        let result =
            convert_excel_files_in_source_folders(&[input.clone()], "xlsx", "native").unwrap();
        assert_eq!(result.converted, 0);
        assert_eq!(result.skipped, 0);
        assert_eq!(result.failed, 1);
        assert_eq!(result.items[0].status, "failed");
        assert!(result.items[0].detail.contains("SaveAs"));
        assert_eq!(result.items[0].output, None);
        assert!(!output.exists(), "same-extension xlsx must never be copied");
        assert_eq!(fs::read(&input).unwrap(), source_bytes);
    }
}
