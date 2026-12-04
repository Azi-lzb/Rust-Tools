//! Explicit XLSX overwrite pilot for 5-2 and 5-7.
use anyhow::{ensure, Context, Result};
use excel_aspose::{
    AsposeWorkerBackend, CandidateWorkbook, FormulaCacheStatus, ModifyEngine, ModifyRequest,
    WorkbookOperation, WorkbookRequest, WriteMode,
};
use excel_editor::{CellValue, EditOperation, ExcelEditPlan, WorkbookFormat};
use std::{
    collections::{BTreeMap, BTreeSet},
    fs,
    io::Read,
    path::{Path, PathBuf},
    time::{SystemTime, UNIX_EPOCH},
};

use crate::file_commit::{self, TargetCommitReport};

pub const ENGINE: &str = "ASPOSE RUST";
pub const WORKER_ENV: &str = "RUSTTOOLS_ASPOSE_RUST_OVERWRITE_WORKER_EXE";

#[derive(Clone, Copy, Debug)]
enum OverwriteStageError {
    CandidateValidation,
    Commit,
}

#[derive(Debug)]
pub(crate) struct ReaWorkerUnavailable;

impl std::fmt::Display for ReaWorkerUnavailable {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str("ASPOSE RUST Worker 不可用")
    }
}

impl std::error::Error for ReaWorkerUnavailable {}

pub fn can_fallback(error: &anyhow::Error) -> bool {
    error.is::<ReaWorkerUnavailable>()
        || matches!(
            error.downcast_ref::<excel_aspose::EngineError>(),
            Some(excel_aspose::EngineError::UnsupportedBeforeWrite(_))
        )
}

impl std::fmt::Display for OverwriteStageError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(match self {
            Self::CandidateValidation => "ASPOSE RUST 覆盖候选校验失败",
            Self::Commit => "ASPOSE RUST 覆盖安全提交失败",
        })
    }
}

impl std::error::Error for OverwriteStageError {}

pub fn error_code(error: &anyhow::Error) -> &'static str {
    if error.is::<ReaWorkerUnavailable>() {
        return "aspose_rust_unavailable";
    }
    match error.downcast_ref::<OverwriteStageError>() {
        Some(OverwriteStageError::CandidateValidation) => "aspose_rust_validation_failed",
        Some(OverwriteStageError::Commit) => "aspose_rust_commit_failed",
        None => match error.downcast_ref::<excel_aspose::EngineError>() {
            Some(excel_aspose::EngineError::UnsupportedBeforeWrite(_)) => "aspose_rust_unsupported",
            Some(excel_aspose::EngineError::CandidateValidationFailed(_)) => {
                "aspose_rust_validation_failed"
            }
            _ => "aspose_rust_execution_failed",
        },
    }
}

pub struct OverwriteSession {
    run_id: String,
    diagnostics: PathBuf,
    worker: Option<AsposeWorkerBackend>,
}

impl OverwriteSession {
    pub fn new(run_id: &str, log_dir: &Path) -> Self {
        Self {
            run_id: run_id.to_owned(),
            diagnostics: log_dir.join("aspose-rust-overwrite").join(run_id),
            worker: None,
        }
    }

    fn worker(&mut self) -> Result<&mut AsposeWorkerBackend> {
        if self.worker.is_none() {
            self.worker = Some(crate::rea_workbook::start_linked(&self.diagnostics)?);
        }
        Ok(self.worker.as_mut().expect("verified worker initialized"))
    }

    pub fn execute(
        &mut self,
        plan: &ExcelEditPlan,
        expected_sha256: &str,
    ) -> Result<(CandidateWorkbook, TargetCommitReport)> {
        plan.validate()?;
        if !matches!(plan.format, WorkbookFormat::Xlsx | WorkbookFormat::Xlsm)
            || !plan.workbook.inventory_complete
        {
            return Err(excel_aspose::EngineError::UnsupportedBeforeWrite(
                "ASPOSE RUST 覆盖要求结构清单完整的 XLSX 或 XLSM".to_owned(),
            )
            .into());
        }
        let mut edits = BTreeMap::<&str, BTreeMap<&str, &CellValue>>::new();
        let mut operations = Vec::with_capacity(plan.operations.len());
        for operation in &plan.operations {
            let EditOperation::SetCellValue { sheet, cell, value } = operation else {
                return Err(excel_aspose::EngineError::UnsupportedBeforeWrite(
                    "ASPOSE RUST 覆盖试点仅支持现有普通单元格写值".to_owned(),
                )
                .into());
            };
            if !matches!(
                value,
                CellValue::Text(_)
                    | CellValue::Decimal(_)
                    | CellValue::Boolean(_)
                    | CellValue::Blank
            ) {
                return Err(excel_aspose::EngineError::UnsupportedBeforeWrite(format!(
                    "ASPOSE RUST 覆盖不支持计划值类型：{sheet}!{cell}"
                ))
                .into());
            }
            ensure!(
                edits
                    .entry(sheet)
                    .or_default()
                    .insert(cell, value)
                    .is_none(),
                "重复覆盖坐标：{sheet}!{cell}"
            );
            operations.push(WorkbookOperation::EditPlanOperation {
                operation: serde_json::to_value(operation)?,
                write_mode: Some(WriteMode::OverwriteExisting),
            });
        }
        ensure!(!operations.is_empty(), "ASPOSE RUST 覆盖计划为空");
        let snapshot = file_commit::snapshot_workbook(&plan.input, expected_sha256)?;
        let parent = plan
            .input
            .parent()
            .filter(|p| !p.as_os_str().is_empty())
            .unwrap_or_else(|| Path::new("."));
        let parent = fs::canonicalize(parent)?;
        let stamp = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let scratch = parent.join(format!(".rea-overwrite-{}-{stamp}", std::process::id()));
        fs::create_dir(&scratch).context("创建 ASPOSE RUST 覆盖候选目录失败")?;
        let _scratch = crate::conversion_engine::TempDirGuard(scratch.clone());
        let candidate = scratch.join("candidate").with_extension(plan.format.extension());
        let request = ModifyRequest {
            workbook: WorkbookRequest {
                run_id: self.run_id.clone(),
                input: snapshot.path().to_owned(),
                candidate: candidate.clone(),
            },
            operations,
        };
        let mut outcome = self
            .worker()
            .context(ReaWorkerUnavailable)?
            .modify(&request)
            .context("ASPOSE RUST 覆盖写入失败")?;
        let checked = (|| -> Result<_> {
            let receipt = outcome.overwrite.as_ref().context("覆盖回执缺失")?;
            ensure!(
                outcome.source_active_index == outcome.output_active_index,
                "ASPOSE RUST 覆盖改变了活动工作表"
            );
            let sha256 = receipt.candidate_sha256.to_ascii_lowercase();
            validate_candidate(snapshot.path(), &candidate, &edits, &receipt.formula_cache)?;
            file_commit::verify_planning_snapshot(&candidate, Some(&sha256))?;
            Ok(sha256)
        })();
        let sha256 = checked.map_err(|error| {
            crate::review_output::retain_validation_error(
                &plan.input,
                &candidate,
                &plan.request_id,
                error,
            )
            .context(OverwriteStageError::CandidateValidation)
        })?;
        let commit = file_commit::commit_validated_candidate_with_sha256(
            &candidate,
            &plan.input,
            expected_sha256,
            &sha256,
        )
        .context(OverwriteStageError::Commit)?;
        outcome.path = commit.target.clone();
        Ok((outcome, commit))
    }
}

fn validate_candidate(
    input: &Path,
    output: &Path,
    edits: &BTreeMap<&str, BTreeMap<&str, &CellValue>>,
    cache: &excel_aspose::FormulaCacheReceipt,
) -> Result<()> {
    use FormulaCacheStatus::*;
    let before = excel_reader::read_workbook(input).context("读回覆盖前快照失败")?;
    let after = excel_reader::read_workbook(output).context("读回覆盖候选失败")?;
    ensure!(
        before.sheets.len() == after.sheets.len(),
        "覆盖改变了工作表数量"
    );
    let mut changed_sheets: BTreeSet<&str> = edits.keys().copied().collect();
    let mut cleared_caches = 0;
    for (source, candidate) in before.sheets.iter().zip(&after.sheets) {
        ensure!(
            source.name == candidate.name
                && source.formula_status == "read_by_calamine"
                && candidate.formula_status == "read_by_calamine"
                && source.formulas == candidate.formulas
                && source.merges == candidate.merges
                && source.comments == candidate.comments
                && source.conditional_formatting == candidate.conditional_formatting
                && source.data_validations == candidate.data_validations,
            "覆盖候选的工作表结构或公式发生变化：{}",
            source.name
        );
        let sheet_edits = edits.get(source.name.as_str());
        let addresses: BTreeSet<_> = source
            .values
            .keys()
            .chain(candidate.values.keys())
            .collect();
        for cell in addresses {
            if sheet_edits.is_some_and(|items| items.contains_key(cell.as_str())) {
                continue;
            }
            let original = source.values.get(cell);
            let saved = candidate.values.get(cell);
            if original == saved {
                continue;
            }
            ensure!(
                cache.status == Invalidated
                    && source.formulas.contains_key(cell)
                    && saved.is_none_or(|value| value["value"].is_null()),
                "候选改动了未编辑值或保留的公式缓存：{}!{cell}",
                source.name
            );
            changed_sheets.insert(&source.name);
            cleared_caches += 1;
        }
        if let Some(sheet_edits) = sheet_edits {
            for (&cell, &expected) in sheet_edits {
                ensure!(
                    source.values.contains_key(cell)
                        && !source.formulas.contains_key(cell)
                        && crate::dedup_ops::appended_value_matches(
                            expected,
                            candidate.values.get(cell)
                        ),
                    "覆盖单元格回读不一致：{}!{cell}",
                    source.name
                );
            }
        }
    }
    ensure!(
        if cache.status == Invalidated {
            cache.affected_count > 0 && cleared_caches <= cache.affected_count
        } else {
            cache.affected_count == 0 && cleared_caches == 0
        },
        "ASPOSE RUST 的公式缓存回执与读回结果不一致"
    );
    let formats: Vec<_> = edits
        .iter()
        .flat_map(|(sheet, cells)| {
            cells
                .keys()
                .map(|cell| excel_reader::CellNumberFormatRequest {
                    sheet_name: (*sheet).to_owned(),
                    cell_reference: (*cell).to_owned(),
                })
        })
        .collect();
    ensure!(
        excel_reader::read_xlsx_effective_cell_number_formats(input, &formats)?
            == excel_reader::read_xlsx_effective_cell_number_formats(output, &formats)?,
        "ASPOSE RUST 候选的覆盖单元格样式或数字格式发生变化"
    );
    validate_package(input, output, &changed_sheets, cache.status)
}

fn validate_package(
    input: &Path,
    output: &Path,
    changed_sheets: &BTreeSet<&str>,
    status: FormulaCacheStatus,
) -> Result<()> {
    use FormulaCacheStatus::*;
    let changed_parts: BTreeSet<_> = ooxml_patch::strict_sheet_parts(input)?
        .into_iter()
        .filter_map(|(sheet, part)| changed_sheets.contains(sheet.as_str()).then_some(part))
        .collect();
    ensure!(
        changed_parts.len() == changed_sheets.len(),
        "覆盖候选的目标工作表部件缺失"
    );
    let mut before = zip::ZipArchive::new(fs::File::open(input)?)?;
    let mut after = zip::ZipArchive::new(fs::File::open(output)?)?;
    let source_parts: BTreeSet<_> = before.file_names().map(str::to_owned).collect();
    let saved_parts: BTreeSet<_> = after.file_names().map(str::to_owned).collect();
    let removed_chain = status == Invalidated
        && source_parts.contains("xl/calcChain.xml")
        && !saved_parts.contains("xl/calcChain.xml");
    ensure!(
        source_parts.len() == before.len()
            && saved_parts.len() == after.len()
            && saved_parts.is_subset(&source_parts)
            && source_parts
                .difference(&saved_parts)
                .all(|part| removed_chain && part == "xl/calcChain.xml"),
        "覆盖候选的包部件清单发生意外变化"
    );
    for part in saved_parts {
        if changed_parts.contains(&part)
            || (removed_chain
                && matches!(
                    part.as_str(),
                    "[Content_Types].xml" | "xl/_rels/workbook.xml.rels"
                ))
        {
            continue;
        }
        let mut source = Vec::new();
        let mut saved = Vec::new();
        before.by_name(&part)?.read_to_end(&mut source)?;
        after.by_name(&part)?.read_to_end(&mut saved)?;
        if part == "xl/workbook.xml" && status != Preserved {
            validate_recalculation_settings(&source, &saved)?;
        } else {
            ensure!(source == saved, "覆盖候选改动了未授权部件：{part}");
        }
    }
    Ok(())
}

fn validate_recalculation_settings(before: &[u8], after: &[u8]) -> Result<()> {
    fn calculation_xml(data: &[u8]) -> Result<(Option<String>, Option<String>, Vec<u8>)> {
        let text = std::str::from_utf8(data)?;
        let document = roxmltree::Document::parse(text)?;
        let node = document.root_element().children().find(|node| {
            node.has_tag_name((
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                "calcPr",
            ))
        });
        let mode = node
            .and_then(|node| node.attribute("calcMode"))
            .map(str::to_owned);
        let flags = node.map(|node| {
            format!(
                "{}/{}",
                node.attribute("fullCalcOnLoad").unwrap_or(""),
                node.attribute("forceFullCalc").unwrap_or("")
            )
        });
        let outside = if let Some(node) = node {
            let span = node.range();
            [&data[..span.start], &data[span.end..]].concat()
        } else {
            data.to_vec()
        };
        Ok((mode, flags, outside))
    }
    let (before_mode, _, before_outside) = calculation_xml(before)?;
    let (after_mode, flags, after_outside) = calculation_xml(after)?;
    ensure!(
        before_mode == after_mode
            && before_outside == after_outside
            && matches!(
                flags.as_deref(),
                Some("1/1" | "true/true" | "1/true" | "true/1")
            ),
        "覆盖候选的工作簿计算模式或待重算标记异常"
    );
    Ok(())
}

pub fn cache_notice(outcome: &CandidateWorkbook) -> Option<&'static str> {
    match outcome.overwrite.as_ref()?.formula_cache.status {
        FormulaCacheStatus::Preserved => None,
        FormulaCacheStatus::Invalidated => Some("受影响的公式缓存已清除，工作簿待重算"),
        FormulaCacheStatus::MarkedForRecalculation => {
            Some("部分公式依赖无法确认，工作簿已标记待重算")
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn overwrite_candidate_rejects_a_wrong_value_or_an_unplanned_change() -> Result<()> {
        let stamp = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let directory =
            std::env::temp_dir().join(format!("rea-overwrite-test-{}-{stamp}", std::process::id()));
        fs::create_dir(&directory)?;
        let _directory = crate::conversion_engine::TempDirGuard(directory.clone());
        let input = directory.join("original.xlsx");
        let candidate = directory.join("candidate.xlsx");
        let save = |path: &Path, value: &str, untouched: i32| -> Result<()> {
            let mut book = rust_xlsxwriter::Workbook::new();
            let sheet = book.add_worksheet().set_name("Data")?;
            sheet.write_string(0, 0, value)?;
            sheet.write_number(0, 1, untouched)?;
            book.save(path)?;
            Ok(())
        };
        let expected = CellValue::Text("replacement".to_owned());
        let edits = BTreeMap::from([("Data", BTreeMap::from([("A1", &expected)]))]);
        let cache = excel_aspose::FormulaCacheReceipt {
            status: FormulaCacheStatus::Preserved,
            affected_count: 0,
            reason: None,
        };
        save(&input, "original", 1)?;
        let original = file_commit::sha256_file(&input)?;
        save(&candidate, "wrong", 1)?;
        assert!(validate_candidate(&input, &candidate, &edits, &cache)
            .unwrap_err()
            .to_string()
            .contains("覆盖单元格回读不一致"));
        save(&candidate, "replacement", 2)?;
        assert!(validate_candidate(&input, &candidate, &edits, &cache)
            .unwrap_err()
            .to_string()
            .contains("候选改动了未编辑值"));
        assert_eq!(file_commit::sha256_file(&input)?, original);
        Ok(())
    }
}
