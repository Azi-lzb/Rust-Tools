//! Aspose.Cells candidate conversion shared by explicit and automatic routes.
use anyhow::{Context, Result, ensure};
use excel_aspose::{AsposeWorkerBackend, WorkbookConverterEngine, WorkbookRequest, WorkerConfig};
use std::{
    fs,
    io::Write,
    path::{Path, PathBuf},
    time::{Duration, Instant, SystemTime, UNIX_EPOCH},
};

pub(crate) struct AsposeConversionSession {
    engine: Box<dyn WorkbookConverterEngine + Send>,
    run_id: String,
    diagnostics: PathBuf,
}
impl AsposeConversionSession {
    fn new() -> Result<Self> {
        crate::aspose_edit::ModifyMode::Aspose.preflight()?;
        let stamp = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let run_id = format!("aspose-convert-{}-{stamp}", std::process::id());
        let diagnostics = crate::run_logging::default_log_dir()
            .join("aspose-convert")
            .join(&run_id);
        let (executable, arguments) = crate::aspose_integration::worker_command()?;
        let engine = Box::new(AsposeWorkerBackend::new(WorkerConfig {
            executable,
            arguments,
            diagnostics_dir: diagnostics.clone(),
            startup_timeout: Duration::from_secs(30),
            request_timeout: Duration::from_secs(180),
        }));
        Ok(Self {
            engine,
            run_id,
            diagnostics,
        })
    }
    fn convert(&mut self, input: &Path, output: &Path, target: &str) -> Result<String> {
        let started = Instant::now();
        let input = fs::canonicalize(input)?;
        ensure!(
            input
                .extension()
                .is_some_and(|e| e.eq_ignore_ascii_case("xls")),
            "Aspose 转换仅支持 XLS 来源"
        );
        ensure!(
            matches!(target, "xlsx" | "xlsm")
                && output
                    .extension()
                    .is_some_and(|ext| ext.eq_ignore_ascii_case(target)),
            "Aspose 转换的输出必须是与目标格式一致的 XLSX 或 XLSM"
        );
        let has_vba = target == "xlsm";
        if has_vba {
            ensure!(
                excel_xls_simple::extended_output_extension(&input)? == "xlsm",
                "源 XLS 不含可保留的 VBA，请输出 XLSX"
            );
        }
        ensure!(!output.exists(), "拒绝覆盖转换目标");
        let hash = crate::file_commit::sha256_file(&input)?;
        let mut source = excel_reader::read_workbook(&input)?;
        let parent = output
            .parent()
            .filter(|p| !p.as_os_str().is_empty())
            .unwrap_or_else(|| Path::new("."));
        fs::create_dir_all(parent)?;
        let parent = fs::canonicalize(parent)?;
        let stamp = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let scratch = parent.join(format!(".aspose-convert-{}-{stamp}", std::process::id()));
        fs::create_dir(&scratch)?;
        let _cleanup = crate::conversion_engine::TempDirGuard(scratch.clone());
        let candidate = scratch.join(format!("candidate.{target}"));
        let result = self
            .engine
            .convert(&WorkbookRequest {
                run_id: self.run_id.clone(),
                input: input.clone(),
                candidate: candidate.clone(),
            })
            .context("Aspose 转换失败")?;
        let validation_started = Instant::now();
        // Archive Worker output unchanged. Rust verifies, never deletes sheets.
        let convert_inputs = vec![crate::aspose_post::trace_input_workbook(&input)];
        let convert_archive =
            crate::aspose_post::archive_raw_candidate(&candidate, &self.diagnostics)?;
        let convert_post = crate::aspose_post::verify_sanitized_business_sheets(
            &candidate,
            &result.output_sheets,
        )?;
        if let Err(error) = crate::aspose_post::write_trace_record(
            &convert_archive,
            &self.run_id,
            &self.run_id,
            "aspose_worker (Aspose.Cells .NET, Convert)",
            result.evaluation_output,
            &convert_inputs,
            &convert_post,
        ) {
            eprintln!("Aspose 原始输出追溯记录写入失败：{error:#}");
        }
        let (candidate, notices) = if has_vba {
            let restored = scratch.join("verified.xlsm");
            let legacy = excel_xls_simple::restore_saved_vba_project(&input, &candidate, &restored)
                .context("Aspose XLSM 的 VBA 项目验证失败")?;
            ensure!(
                source
                    .sheets
                    .iter()
                    .map(|sheet| &sheet.name)
                    .eq(legacy.sheets.iter().map(|sheet| &sheet.name)),
                "源 XLS 的工作表顺序校验不一致"
            );
            for (sheet, legacy_sheet) in source.sheets.iter_mut().zip(legacy.sheets) {
                // Use the complete BIFF inventory, keeping the original reader's
                // spelling when it already returned the formula.
                sheet.formulas = legacy_sheet
                    .formulas
                    .into_iter()
                    .map(|(address, decoded)| {
                        let formula = sheet.formulas.get(&address).unwrap_or(&decoded);
                        let formula = legacy_formula_spacing(formula);
                        (address, formula)
                    })
                    .collect();
                sheet.comments = legacy_sheet.comments;
            }
            (restored, legacy.notices)
        } else {
            (candidate, Vec::new())
        };
        let _review_origin = crate::review_output::ReviewOriginScope::enter_if_unset(&input, &hash);
        let _review_destination =
            crate::review_output::ReviewDestinationScope::enter_if_unset(output);
        (|| -> Result<()> {
            let mut saved = excel_reader::read_workbook(&candidate)?;
            if !has_vba && is_biff8(&input)? {
                let mut comments = excel_xls_simple::read_biff8_comments(&input)?;
                for sheet in &mut source.sheets {
                    sheet.comments = comments.remove(&sheet.name)
                        .with_context(|| format!("missing BIFF8 comment inventory: {}", sheet.name))?;
                }
                ensure!(comments.is_empty(), "unexpected BIFF8 comment inventory worksheets");
            }
            let has_source_arrays = !has_vba && has_biff8_array_formulas(&input)?;
            let completed_shared_formulas = !has_vba && !has_source_arrays
                && complete_shared_formula_inventory(&input, &candidate, &mut source)?;
            if completed_shared_formulas {
                for sheet in &mut source.sheets {
                    for formula in sheet.formulas.values_mut() {
                        *formula = legacy_formula_spacing(formula);
                    }
                }
            }
            if has_vba || completed_shared_formulas {
                for sheet in &mut saved.sheets {
                    for formula in sheet.formulas.values_mut() {
                        *formula = legacy_formula_spacing(formula);
                    }
                }
            }
            let array_results = if has_source_arrays {
                validate_biff8_formula_inventory(&input, &candidate, &mut source, &mut saved)?
            } else if input
                .extension()
                .is_some_and(|e| e.eq_ignore_ascii_case("xlsx"))
            {
                let original = excel_editor::ArrayFormulaResults::read(&input)?;
                ensure!(
                    original == excel_editor::ArrayFormulaResults::read(&candidate)?,
                    "Aspose 转换改变数组公式结果范围"
                );
                original
            } else {
                excel_editor::ArrayFormulaResults::default()
            };
            let validate = crate::aspose_integration::validate_recalculated_workbook_with_arrays;
            if let Err(original_error) = validate(&source, &saved, &array_results) {
                if has_vba || has_source_arrays || !is_biff8(&input)? {
                    return Err(original_error);
                }
                let arrays = validate_biff8_formula_inventory(&input, &candidate, &mut source, &mut saved)
                    .with_context(|| format!("{original_error:#}; independent BIFF8 formula validation failed"))?;
                validate(&source, &saved, &arrays)?;
            }
            if input
                .extension()
                .is_some_and(|e| e.eq_ignore_ascii_case("xlsx"))
            {
                use excel_editor::{ExcelEditPlan, PreservationRequirement as P, WorkbookFormat};
                // Formula caches are expected to change during conversion. Literal
                // values/types were checked above; all other semantics retain the
                // existing plan-aware validator, including names and structure.
                let plan = ExcelEditPlan {
                    request_id: self.run_id.clone(),
                    input: input.clone(),
                    output: candidate.clone(),
                    format: WorkbookFormat::Xlsx,
                    workbook: excel_editor::inspect_xlsx_profile(&input)?,
                    operations: Vec::new(),
                    preserve: [
                        P::FormulaText,
                        P::CommentsAndPositions,
                        P::MergedRanges,
                        P::DefinedNames,
                        P::PageSettings,
                        P::HeaderFooterText,
                        P::Relationships,
                        P::SheetIdentityAndOrder,
                        P::ConditionalFormatting,
                        P::DataValidations,
                        P::FreezePanes,
                        P::AutoFilter,
                    ]
                    .into_iter()
                    .collect(),
                    drop_allowed: Default::default(),
                };
                excel_editor::OpenpyxlXlsxValidator.validate_sanitized_aspose(&plan, &candidate)?;
            }
            Ok(())
        })()
        .map_err(|error| {
            crate::review_output::retain_validation_error(&input, &candidate, &self.run_id, error)
        })?;
        crate::file_commit::verify_planning_snapshot(&input, Some(&hash))?;
        let validation_ms = validation_started.elapsed().as_secs_f64() * 1000.0;
        let commit = crate::file_commit::create_target_from_candidate(&candidate, output)?;
        let report = serde_json::json!({"status":"converted","engine":"aspose","run_id":self.run_id,"evaluation_output":result.evaluation_output,"vba_preserved":has_vba,"notices":notices,"result":result,"raw_archive":convert_archive.path,"raw_archive_sha256":convert_archive.sha256,"raw_archive_stage":"worker_output_after_worker_preservation","sdk_save_archive":result.sdk_save_archive,"worker_input_trace":result.input_trace,"evaluation_sheet_post_processing":convert_post.as_str(),"validation":{"verified":true,"level":"source_values_types_formula_text_merges_comments_and_sheet_order","source_sha256":hash,"elapsed_ms":validation_ms},"commit":commit,"end_to_end_ms":started.elapsed().as_secs_f64()*1000.0});
        fs::create_dir_all(&self.diagnostics)?;
        let mut log = fs::OpenOptions::new()
            .create(true)
            .append(true)
            .open(self.diagnostics.join("host.jsonl"))?;
        writeln!(log, "{report}")?;
        Ok(serde_json::to_string(&report)?)
    }
}

fn is_biff8(input: &Path) -> Result<bool> {
    let stream = aspose_rea_biff::biff_records::read_workbook_stream(input)?;
    Ok(stream.get(4..6) == Some(&0x0600_u16.to_le_bytes()))
}

fn has_biff8_array_formulas(input: &Path) -> Result<bool> {
    use aspose_rea_biff::biff_records::{list_worksheet_root_records, read_workbook_stream};
    let stream = read_workbook_stream(input)?;
    if stream.get(4..6) != Some(&0x0600_u16.to_le_bytes()) {
        return Ok(false);
    }
    Ok(list_worksheet_root_records(&stream)?.iter().skip(1).any(|(_, records)| {
        records.iter().any(|(id, _, _)| *id == 0x0221)
    }))
}

fn validate_biff8_formula_inventory(
    input: &Path,
    candidate: &Path,
    source: &mut excel_reader::WorkbookDump,
    saved: &mut excel_reader::WorkbookDump,
) -> Result<excel_editor::ArrayFormulaResults> {
    let formulas = aspose_rea_biff::read_qualified_criteria_formulas(input)?;
    let mut inventory = excel_xls_simple::read_biff8_formula_validation_with_source_formulas(input, candidate, &formulas)?;
    let arrays = excel_editor::ArrayFormulaResults::from_references(inventory.array_ranges)?;
    ensure!(
        arrays == excel_editor::ArrayFormulaResults::read(candidate)?,
        "Aspose 转换改变数组公式结果范围"
    );
    for sheet in &mut source.sheets {
        sheet.formulas = inventory.formulas.remove(&sheet.name)
            .with_context(|| format!("missing BIFF8 formula inventory: {}", sheet.name))?;
    }
    ensure!(inventory.formulas.is_empty(), "unexpected BIFF8 formula inventory worksheets");
    for sheet in source.sheets.iter_mut().chain(&mut saved.sheets) {
        for formula in sheet.formulas.values_mut() {
            *formula = legacy_formula_spacing(formula);
        }
    }
    Ok(arrays)
}

fn complete_shared_formula_inventory(
    input: &Path,
    candidate: &Path,
    source: &mut excel_reader::WorkbookDump,
) -> Result<bool> {
    use aspose_rea_biff::biff_records::{list_worksheet_root_records, read_workbook_stream};

    let stream = read_workbook_stream(input)?;
    if stream.get(4..6) != Some(&0x0600_u16.to_le_bytes()) {
        return Ok(false);
    }
    let records = list_worksheet_root_records(&stream)?;
    let has_missing_shared_formulas = records.iter().skip(1).any(|(name, records)| {
        records.iter().any(|(id, _, _)| *id == 0x04bc)
            && source.sheets.iter().any(|sheet| {
                sheet.name == *name
                    && records.iter().filter(|(id, _, _)| *id == 0x0006).count()
                        > sheet.formulas.len()
            })
    });
    if !has_missing_shared_formulas {
        return Ok(false);
    }

    let mut decoded = excel_xls_simple::read_biff8_formulas(input, candidate)
        .context("无法补全源 XLS 共享公式")?;
    for sheet in &mut source.sheets {
        if let Some(formulas) = decoded.remove(&sheet.name) {
            for (address, formula) in formulas {
                sheet.formulas.entry(address).or_insert(formula);
            }
        }
    }
    Ok(true)
}

// Aspose drops layout whitespace around operators and argument separators.
// Keep whitespace between operands, where it may be the intersection operator,
// and inside quoted values and names.
fn legacy_formula_spacing(formula: &str) -> String {
    let mut normalized = String::with_capacity(formula.len());
    let mut characters = formula.chars().peekable();
    let mut quoted = None;
    while let Some(c) = characters.next() {
        match quoted {
            Some(end) if c == end => quoted = None,
            None if matches!(c, '\'' | '"') => quoted = Some(c),
            None if c.is_ascii_whitespace() => {
                while characters
                    .next_if(|next| next.is_ascii_whitespace())
                    .is_some()
                {}
                let left = normalized.chars().next_back();
                let right = characters.peek().copied();
                if left.is_some_and(|ch| !"(,;=<>+-*/^&".contains(ch))
                    && right.is_some_and(|ch| !"),;=<>+-*/^&".contains(ch))
                {
                    normalized.push(' ');
                }
                continue;
            }
            _ => {}
        }
        normalized.push(c);
    }
    normalized
}

#[cfg(test)]
mod tests {
    use super::legacy_formula_spacing;

    #[test]
    fn xlsm_comparison_preserves_intersections_and_quoted_whitespace() {
        assert_eq!(
            legacy_formula_spacing("IF( A1:B3 B2:C4, 'My  Sheet'!A1 & \"x  y\",\r 0 )"),
            "IF(A1:B3 B2:C4,'My  Sheet'!A1&\"x  y\",0)"
        );
    }
}
pub(crate) fn convert(
    input: &Path,
    output: &Path,
    target: &str,
    runtime: &mut crate::conversion_engine::ConversionRuntime,
) -> Result<String> {
    if runtime.aspose_converter.is_none() {
        runtime.aspose_converter = Some(AsposeConversionSession::new()?);
    }
    runtime
        .aspose_converter
        .as_mut()
        .context("missing conversion session")?
        .convert(input, output, target)
}
