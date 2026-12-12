//! Use the linked BIFF8 converter and restore VBA for XLSM
//! before publishing.

use anyhow::{Result, ensure};
use std::path::Path;

#[cfg(any(windows, target_os = "linux"))]
pub(crate) use platform::prepare;

pub(crate) fn convert(input: &Path, output: &Path, source: &str, target: &str) -> Result<String> {
    ensure!(
        source == "xls" && matches!(target, "xlsx" | "xlsm"),
        "UNSUPPORTED: ASPOSE RUST 仅支持 BIFF8 .xls → .xlsx 或 .xlsm"
    );
    ensure!(
        output
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case(target)),
        "输出文件扩展名必须与目标格式 .{target} 一致"
    );
    #[cfg(any(windows, target_os = "linux"))]
    {
        prepare(input, output, target, None)?
            .publish(input, output)
            .map(|report| report.to_string())
    }
    #[cfg(not(any(windows, target_os = "linux")))]
    {
        let _ = input;
        anyhow::bail!("UNSUPPORTED: ASPOSE RUST 直连转换只支持 Windows 和 Linux")
    }
}

#[cfg(any(windows, target_os = "linux"))]
mod platform {
    use crate::conversion::XLS_LINKED_ENGINE;
    use crate::conversion_engine::{TempDirGuard, unique_temp_dir};
    use crate::file_commit::{
        create_target_from_validated_candidate, sha256_file, verify_planning_snapshot,
    };
    use anyhow::{Context, Result, ensure};
    use serde_json::{Value, json};
    use std::{
        env, fs,
        path::{Path, PathBuf},
        time::Instant,
    };

    const LINKED_SOURCE_SHA256: &str =
        "65749264f3d31ca1d8e32b254d9399eed0d906f7d90c07efe674ab73ef6ebb9e";

    pub(crate) struct PreparedConversion {
        candidate: PathBuf,
        source_hash: String,
        validated_sha256: String,
        report: Value,
        notices: Vec<String>,
        publication_started: Instant,
        _scratch: TempDirGuard,
    }

    impl PreparedConversion {
        pub(crate) fn publish(mut self, input: &Path, output: &Path) -> Result<Value> {
            verify_planning_snapshot(input, Some(&self.source_hash))?;
            let publication = create_target_from_validated_candidate(
                &self.candidate,
                output,
                &self.validated_sha256,
            )?;
            self.notices.extend(publication.cleanup_warning);
            self.report["notices"] = json!(self.notices);
            self.report["phase_elapsed_ms"]["publication"] =
                json!(self.publication_started.elapsed().as_secs_f64() * 1000.0);
            Ok(self.report)
        }
    }

    pub(crate) fn prepare(
        input: &Path,
        output: &Path,
        target: &str,
        expected_source_hash: Option<&str>,
    ) -> Result<PreparedConversion> {
        let started = Instant::now();
        let _review = crate::review_output::ReviewDestinationScope::enter_if_unset(output);
        let scratch = TempDirGuard(unique_temp_dir(&env::temp_dir().canonicalize()?)?);
        let source_hash = match expected_source_hash {
            Some(hash) => hash.to_owned(),
            None => sha256_file(input)?,
        };
        let staged_input = scratch
            .0
            .join(input.file_name().context("XLS 输入缺少文件名")?)
            .with_extension("xls");
        // Separate generated files from the source copy.
        let candidate_dir = scratch.0.join("output");
        fs::create_dir(&candidate_dir)?;
        let candidate = candidate_dir.join(output.file_name().context("输出缺少文件名")?);
        let converted = if target == "xlsm" {
            candidate.with_extension("xlsx")
        } else {
            candidate.clone()
        };
        fs::copy(input, &staged_input).context("创建 XLS 输入副本失败")?;
        verify_planning_snapshot(&staged_input, Some(&source_hash))?;
        let format = excel_xls_simple::extended_output_extension(&staged_input)
            .context("无效或不受支持的 BIFF8 XLS")?;
        ensure!(
            format != "xlsm" || target == "xlsm",
            "UNSUPPORTED: XLS 含 VBA，请使用自动输出格式或指定 XLSM"
        );
        ensure!(format == target, "UNSUPPORTED: XLS 不含可保留的 VBA，请输出 XLSX");

        let converter_started = Instant::now();
        std::panic::catch_unwind(|| aspose_rea_biff::convert_xls_to_xlsx_quiet(&staged_input, &converted))
            .map_err(|_| anyhow::anyhow!("ASPOSE RUST 直连转换发生内部异常"))?
            .context("ASPOSE RUST 直连转换失败")?;
        let validation_started = Instant::now();
        let source_sheets = excel_reader::verify_readable_workbook(&staged_input)?;
        let candidate_sheets = excel_reader::verify_readable_workbook(&converted)
            .context("独立 Rust XLS 转换的候选文件无法读回")?;
        ensure!(
            candidate_sheets == source_sheets,
            "独立 Rust XLS 转换的候选文件工作表名称或顺序与源文件不一致"
        );
        let mut notices = if target == "xlsm" {
            excel_xls_simple::attach_vba_project(&staged_input, &converted, &candidate)?
        } else {
            Vec::new()
        };
        let corrected_formulas =
            crate::xls_simple_recalc::correct_converted_formulas(&staged_input, &candidate)
                .context("独立 Rust XLS 转换的公式引用校正失败")?;
        let restored_tables = excel_xls_simple::attach_legacy_tables(&staged_input, &candidate)?;
        let recalculation_started = Instant::now();
        let recalculation = match crate::xls_simple_recalc::recalculate_converted_formula_caches(&candidate) {
            Ok(recalculation) => json!(recalculation),
            Err(error) => {
                notices.push(format!("转换后重算未应用，保留原有缓存：{error:#}"));
                serde_json::json!({
                    "engine": Value::Null,
                    "status": "retained_source_caches",
                    "updated_caches": 0,
                })
            }
        };
        let publication_started = Instant::now();
        verify_planning_snapshot(&staged_input, Some(&source_hash))?;
        // Validate the final bytes before crossing the fallback boundary.
        let source_formula_cells_checked =
            crate::xls_simple_recalc::verify_converted_formula_cells(&staged_input, &candidate)
                .map_err(|error| crate::review_output::retain_validation_error(
                    input, &candidate, "xls-formula-preservation", error
                ))?;
        let validated_sha256 = sha256_file(&candidate)?;
        excel_reader::verify_readable_workbook(&candidate)
            .context("ASPOSE RUST 直连候选无法读回")?;
        let report = json!({
            "engine": XLS_LINKED_ENGINE,
            "status": "converted",
            "transport": "in_process",
            "converter_sha256": Value::Null,
            "converter_source_sha256": LINKED_SOURCE_SHA256,
            "biff8_formula_compatibility_report": 806,
            "source_formula_cells_checked": source_formula_cells_checked,
            "converter_session_reused": false,
            "vba_preserved": target == "xlsm",
            "corrected_formulas": corrected_formulas,
            "restored_tables": restored_tables,
            "formula_recalculation": recalculation,
            "phase_elapsed_ms": {
                "staging": (converter_started - started).as_secs_f64() * 1000.0,
                "converter": (validation_started - converter_started).as_secs_f64() * 1000.0,
                "validation_and_preservation": (recalculation_started - validation_started).as_secs_f64() * 1000.0,
                "recalculation": (publication_started - recalculation_started).as_secs_f64() * 1000.0,
            },
        });
        Ok(PreparedConversion {
            candidate,
            source_hash,
            validated_sha256,
            report,
            notices,
            publication_started,
            _scratch: scratch,
        })
    }
}
