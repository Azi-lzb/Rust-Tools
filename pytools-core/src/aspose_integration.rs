//! Explicit per-run calculation selection. Auto retains existing routing.
use anyhow::{Context, Result, bail, ensure};
use excel_aspose::{AsposeWorkerBackend, CalcEngine, WorkbookRequest, WorkerConfig};
use sha2::{Digest, Sha256};
use std::{
    fs,
    io::Write,
    path::{Path, PathBuf},
    time::{Duration, SystemTime, UNIX_EPOCH},
};

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum ValidationCalcMode {
    #[default]
    Auto,
    Com,
    BetterOffice,
    Aspose,
    AsposeRust,
}
impl ValidationCalcMode {
    pub fn parse(value: &str) -> Result<Self> {
        match value {
            "auto" => Ok(Self::Auto),
            "com" => Ok(Self::Com),
            "betteroffice" => Ok(Self::BetterOffice),
            "aspose" => Ok(Self::Aspose),
            "aspose-rust" => Ok(Self::AsposeRust),
            _ => bail!("--calc-engine 仅支持 auto、com、betteroffice、aspose-rust、aspose"),
        }
    }
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Auto => "auto",
            Self::Com => "com",
            Self::BetterOffice => "betteroffice",
            Self::Aspose => "aspose",
            Self::AsposeRust => "aspose-rust",
        }
    }
    pub fn label(self) -> &'static str {
        match self {
            Self::Auto => "自动（现有规则）",
            Self::Com => "Excel/WPS COM",
            Self::BetterOffice => "betteroffice (pure Rust)",
            Self::Aspose => "Aspose.Cells .NET（评估模式）",
            Self::AsposeRust => "ASPOSE RUST",
        }
    }
    pub fn preflight(self) -> Result<()> {
        match self {
            Self::Aspose => {
                ensure!(
                    cfg!(any(windows, target_os = "linux")),
                    "Aspose Worker 仅支持 Windows 和 Linux；未回退其他引擎"
                );
                worker_command()?;
            }
            Self::Com => ensure!(
                cfg!(windows),
                "强制 Excel/WPS COM 需要 Windows；未切换到其他引擎"
            ),
            _ => {}
        }
        Ok(())
    }
}

#[derive(Clone, Debug, Default)]
pub struct ValidationExecution {
    pub mode: ValidationCalcMode,
    pub config_path: Option<PathBuf>,
    pub run_id: Option<String>,
    pub diagnostic_dir: Option<PathBuf>,
}

fn checked_file(value: std::ffi::OsString, name: &str) -> Result<PathBuf> {
    let path = PathBuf::from(value);
    ensure!(
        path.is_file(),
        "{name} 指向的程序或文件不存在：{}",
        path.display()
    );
    fs::canonicalize(&path).with_context(|| format!("定位 {name} 失败"))
}
pub(crate) fn worker_command() -> Result<(PathBuf, Vec<String>)> {
    if let Some(exe) = std::env::var_os("RUSTTOOLS_ASPOSE_WORKER_EXE") {
        return Ok((
            checked_file(exe, "RUSTTOOLS_ASPOSE_WORKER_EXE")?,
            vec!["--stdio".to_owned()],
        ));
    }
    let dotnet = std::env::var_os("RUSTTOOLS_ASPOSE_DOTNET");
    let dll = std::env::var_os("RUSTTOOLS_ASPOSE_WORKER_DLL");
    if dotnet.is_some() || dll.is_some() {
        let dotnet = checked_file(
            dotnet
                .context("需要同时设置 RUSTTOOLS_ASPOSE_DOTNET 和 RUSTTOOLS_ASPOSE_WORKER_DLL")?,
            "RUSTTOOLS_ASPOSE_DOTNET",
        )?;
        let dll = checked_file(
            dll.context("需要同时设置 RUSTTOOLS_ASPOSE_DOTNET 和 RUSTTOOLS_ASPOSE_WORKER_DLL")?,
            "RUSTTOOLS_ASPOSE_WORKER_DLL",
        )?;
        return Ok((
            dotnet,
            vec![dll.to_string_lossy().into_owned(), "--stdio".to_owned()],
        ));
    }
    let packaged = std::env::current_exe()?
        .parent()
        .context("无法定位程序目录")?
        .join(if cfg!(windows) {
            "workers/aspose/AsposeWorker.exe"
        } else {
            "workers/aspose/AsposeWorker"
        });
    if packaged.is_file() {
        return Ok((packaged, vec!["--stdio".to_owned()]));
    }
    bail!(
        "未找到 Aspose .NET Worker。请设置 RUSTTOOLS_ASPOSE_WORKER_EXE，或同时设置 RUSTTOOLS_ASPOSE_DOTNET 和 RUSTTOOLS_ASPOSE_WORKER_DLL；本次未回退其他计算引擎"
    )
}

pub(crate) struct AsposeCalculationSession {
    engine: Box<dyn CalcEngine + Send>,
    run_id: String,
    diagnostic_dir: PathBuf,
}
impl AsposeCalculationSession {
    pub(crate) fn start(execution: &ValidationExecution, working_copy: &Path) -> Result<Self> {
        ensure!(
            std::env::var_os("PYTOOLS_CONVERT_ENGINES_DISABLED").is_none(),
            "外部计算引擎已禁用；未启动 Aspose"
        );
        let (executable, arguments) = worker_command()?;
        let run_id = execution.run_id.clone().unwrap_or_else(|| {
            format!(
                "aspose-validation-{}-{}",
                std::process::id(),
                SystemTime::now()
                    .duration_since(UNIX_EPOCH)
                    .unwrap_or_default()
                    .as_nanos()
            )
        });
        let diagnostic_dir = execution.diagnostic_dir.clone().unwrap_or_else(|| {
            working_copy
                .parent()
                .unwrap_or(Path::new("."))
                .join("aspose-diagnostics")
        });
        let engine = Box::new(AsposeWorkerBackend::new(WorkerConfig {
            executable,
            arguments,
            diagnostics_dir: diagnostic_dir.clone(),
            startup_timeout: Duration::from_secs(30),
            request_timeout: Duration::from_secs(180),
        }));
        Ok(Self {
            engine,
            run_id,
            diagnostic_dir,
        })
    }
    pub(crate) fn calculate_copy(
        &mut self,
        working_copy: &Path,
        regions: &[crate::conversion_engine::NamedValidationRegionRequest],
    ) -> Result<serde_json::Value> {
        ensure!(
            working_copy
                .extension()
                .and_then(|x| x.to_str())
                .is_some_and(|x| x.eq_ignore_ascii_case("xlsx")),
            "Aspose 校验计算暂仅支持 XLSX 副本；不会转换或丢弃 XLSM 宏"
        );
        let working_copy = fs::canonicalize(working_copy)?;
        let before = crate::file_commit::sha256_file(&working_copy)?;
        let nonce = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let candidate = working_copy.with_file_name(format!(
            ".aspose-candidate-{}-{nonce}.xlsx",
            std::process::id()
        ));
        struct Cleanup(PathBuf);
        impl Drop for Cleanup {
            fn drop(&mut self) {
                let _ = fs::remove_file(&self.0);
            }
        }
        let _cleanup = Cleanup(candidate.clone());
        let result = self
            .engine
            .calculate(&WorkbookRequest {
                run_id: self.run_id.clone(),
                input: working_copy.clone(),
                candidate: candidate.clone(),
            })
            .context("Aspose 计算失败；未切换到其他引擎，校验副本未提交")?;
        // Archive Worker output unchanged; no Rust-side worksheet surgery.
        let calc_inputs = vec![crate::aspose_post::trace_input_workbook(&working_copy)];
        let calc_archive =
            crate::aspose_post::archive_raw_candidate(&candidate, &self.diagnostic_dir)?;
        let calc_post = crate::aspose_post::verify_sanitized_business_sheets(
            &candidate,
            &result.output_sheets,
        )?;
        if let Err(error) = crate::aspose_post::write_trace_record(
            &calc_archive,
            &self.run_id,
            &self.run_id,
            "aspose_worker (Aspose.Cells .NET, Calculate)",
            result.evaluation_output,
            &calc_inputs,
            &calc_post,
        ) {
            eprintln!("Aspose 原始输出追溯记录写入失败：{error:#}");
        }
        let _review_origin = crate::review_output::ReviewOriginScope::enter(&working_copy, &before);
        let _review_destination =
            crate::review_output::ReviewDestinationScope::enter(&working_copy);
        (|| -> Result<()> {
            if crate::result_validation::check_content() {
                let source = excel_reader::read_workbook(&working_copy)?;
                let output =
                    excel_reader::read_workbook(&candidate).context("Aspose 候选缓存无法回读")?;
                let array_results = excel_editor::ArrayFormulaResults::read(&working_copy)?;
                ensure!(
                    array_results == excel_editor::ArrayFormulaResults::read(&candidate)?,
                    "Aspose 计算改变数组公式结果范围"
                );
                validate_recalculated_workbook_with_arrays(&source, &output, &array_results)?;
                crate::conversion_engine::ensure_aspose_validation_functions_supported(
                    &output, regions,
                )?;
            } else if crate::result_validation::current()
                == crate::result_validation::ResultValidation::Sheets
            {
                crate::result_validation::check_same_sheet_result(&working_copy, &candidate)?;
            }
            Ok(())
        })()
        .map_err(|error| {
            crate::review_output::retain_validation_error(
                &working_copy,
                &candidate,
                &self.run_id,
                error,
            )
        })?;
        let commit =
            crate::file_commit::replace_target_from_candidate(&candidate, &working_copy, &before)
                .context("Aspose 候选未通过快照检查或安全提交失败")?;
        let diagnostic = serde_json::json!({"run_id":self.run_id,"engine":"Aspose.Cells .NET","input":working_copy,"candidate":candidate,"outcome":result,"commit":commit,"raw_archive":calc_archive.path,"raw_archive_sha256":calc_archive.sha256,"raw_archive_stage":"worker_output_after_worker_preservation","sdk_save_archive":result.sdk_save_archive,"worker_input_trace":result.input_trace,"evaluation_sheet_post_processing":calc_post.as_str()});
        // A bounded per-run file: concurrent jobs must not interleave JSONL,
        // and caller-supplied run IDs must never become filesystem paths.
        let log = self.diagnostic_dir.join(format!(
            "host-calculations-{:x}.jsonl",
            Sha256::digest(self.run_id.as_bytes())
        ));
        if let Err(error) = (|| -> Result<()> {
            let mut f = fs::OpenOptions::new().create(true).append(true).open(log)?;
            serde_json::to_writer(&mut f, &diagnostic)?;
            writeln!(f)?;
            Ok(())
        })() {
            eprintln!("Aspose 诊断记录写入失败：{error}");
        }
        Ok(diagnostic)
    }
}

fn formula_key(formula: &str, names: &[&str]) -> String {
    // Normalize harmless quotes around simple known sheet names, only outside
    // Excel string literals. Absolute/relative references are never normalized.
    let mut out = String::new();
    let mut segment = String::new();
    let mut in_string = false;
    let flush = |segment: &mut String, out: &mut String| {
        for name in names {
            if name
                .chars()
                .next()
                .is_some_and(|c| c.is_alphabetic() || c == '_')
                && name.chars().all(|c| c.is_alphanumeric() || c == '_')
            {
                *segment = segment.replace(&format!("'{name}'!"), &format!("{name}!"));
            }
        }
        out.push_str(segment);
        segment.clear();
    };
    for c in formula.trim_start_matches('=').chars() {
        if c == '"' {
            if !in_string {
                flush(&mut segment, &mut out);
            }
            out.push(c);
            in_string = !in_string;
        } else if in_string {
            out.push(c);
        } else {
            segment.push(c);
        }
    }
    flush(&mut segment, &mut out);
    out
}
#[cfg(test)]
fn validate_recalculated_workbook(
    source: &excel_reader::WorkbookDump,
    output: &excel_reader::WorkbookDump,
) -> Result<()> {
    validate_recalculated_workbook_with_arrays(
        source,
        output,
        &excel_editor::ArrayFormulaResults::default(),
    )
}

pub(crate) fn validate_recalculated_workbook_with_arrays(
    source: &excel_reader::WorkbookDump,
    output: &excel_reader::WorkbookDump,
    array_results: &excel_editor::ArrayFormulaResults,
) -> Result<()> {
    let names: Vec<&str> = source.sheets.iter().map(|s| s.name.as_str()).collect();
    ensure!(
        output.sheets.len() == source.sheets.len(),
        "Aspose 计算改变了原工作表数量"
    );
    for (a, b) in source.sheets.iter().zip(&output.sheets) {
        ensure!(
            a.name == b.name && a.formulas.len() == b.formulas.len(),
            "Aspose 计算改变工作表顺序或公式数量：{}",
            a.name
        );
        for (cell, formula) in &a.formulas {
            ensure!(
                b.formulas
                    .get(cell)
                    .is_some_and(|f| formula_key(formula, &names) == formula_key(f, &names)),
                "Aspose 计算改变公式：{}!{cell}",
                a.name
            );
        }
        let mut source_merges = a.merges.clone();
        let mut saved_merges = b.merges.clone();
        source_merges.sort();
        saved_merges.sort();
        ensure!(
            source_merges == saved_merges && a.comments == b.comments,
            "Aspose 计算改变合并区域或批注：{}",
            a.name
        );
        for (cell, value) in &a.values {
            if !a.formulas.contains_key(cell) && !array_results.contains(&a.name, cell)? {
                ensure!(
                    !b.formulas.contains_key(cell)
                        && b.values
                            .get(cell)
                            .is_some_and(|v| crate::conversion_engine::cell_values_equal(value, v)),
                    "Aspose 计算改变非公式数据：{}!{cell}",
                    a.name
                );
            }
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn validation_policy_checks_array_extent_and_literals_not_recalculated_caches() -> Result<()> {
        let root = std::env::temp_dir().join(format!(
            "calc-content-policy-{}-{}",
            std::process::id(),
            SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos()
        ));
        fs::create_dir_all(&root)?;
        let path = root.join("source.xlsx");
        let mut book = rust_xlsxwriter::Workbook::new();
        let sheet = book.add_worksheet();
        sheet.set_name("Data")?;
        sheet.write_number(0, 0, 7)?;
        sheet.write_formula(0, 2, "=A1+1")?;
        sheet.write_array_formula(2, 1, 3, 1, "=A1:A2*2")?;
        sheet.merge_range(9, 0, 9, 1, "first", &rust_xlsxwriter::Format::new())?;
        sheet.merge_range(11, 0, 11, 1, "second", &rust_xlsxwriter::Format::new())?;
        book.save(&path)?;
        let source = excel_reader::read_workbook(&path)?;
        let mut output = excel_reader::read_workbook(&path)?;
        output.sheets[0].values.remove("C1");
        output.sheets[0].values.insert(
            "B3".into(),
            serde_json::json!({"type":"number","value":14.0}),
        );
        output.sheets[0].values.insert(
            "B4".into(),
            serde_json::json!({"type":"number","value":999.0}),
        );
        output.sheets[0].merges.reverse();
        let arrays = excel_editor::ArrayFormulaResults::read(&path)?;
        validate_recalculated_workbook_with_arrays(&source, &output, &arrays)?;
        ensure!(
            arrays != excel_editor::ArrayFormulaResults::default(),
            "array extent must not disappear"
        );
        output.sheets[0].values.insert(
            "A1".into(),
            serde_json::json!({"type":"string","value":"7"}),
        );
        assert!(validate_recalculated_workbook_with_arrays(&source, &output, &arrays).is_err());
        output.sheets[0]
            .values
            .insert("A1".into(), source.sheets[0].values["A1"].clone());
        output.sheets[0].formulas.insert("C1".into(), "A1+2".into());
        assert!(validate_recalculated_workbook_with_arrays(&source, &output, &arrays).is_err());
        Ok(())
    }
    #[test]
    fn explicit_modes_are_strict() {
        assert_eq!(
            ValidationCalcMode::parse("aspose").unwrap(),
            ValidationCalcMode::Aspose
        );
        assert!(ValidationCalcMode::parse("typo").is_err());
        assert_eq!(ValidationCalcMode::default(), ValidationCalcMode::Auto);
    }
    #[test]
    fn formula_quotes_preserve_literal_and_reference_semantics() {
        assert_eq!(
            formula_key("='数据'!A1", &["数据"]),
            formula_key("=数据!A1", &["数据"])
        );
        assert_ne!(
            formula_key("=\"'数据'!A1\"", &["数据"]),
            formula_key("=\"数据!A1\"", &["数据"])
        );
        assert_ne!(
            formula_key("='数据'!$A$1", &["数据"]),
            formula_key("=数据!A1", &["数据"])
        );
    }
    #[test]
    fn recalculation_must_preserve_nonformula_data_and_formula_text() -> Result<()> {
        let root = std::env::temp_dir().join(format!(
            "aspose-calc-validation-{}-{}",
            std::process::id(),
            SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos()
        ));
        fs::create_dir_all(&root)?;
        let write = |name: &str, data: f64, formula: &str| -> Result<excel_reader::WorkbookDump> {
            let mut book = rust_xlsxwriter::Workbook::new();
            let sheet = book.add_worksheet();
            sheet.set_name("数据")?;
            sheet.write_number(0, 0, data)?;
            sheet.write_formula(0, 1, formula)?;
            let path = root.join(name);
            book.save(&path)?;
            excel_reader::read_workbook(path)
        };
        let source = write("source.xlsx", 10.0, "=A1+1")?;
        assert!(
            validate_recalculated_workbook(&source, &write("same.xlsx", 10.0, "=A1+1")?).is_ok()
        );
        assert!(
            validate_recalculated_workbook(&source, &write("wrong-data.xlsx", 20.0, "=A1+1")?)
                .is_err()
        );
        assert!(
            validate_recalculated_workbook(&source, &write("wrong-formula.xlsx", 10.0, "=A1+2")?)
                .is_err()
        );
        Ok(())
    }
}
