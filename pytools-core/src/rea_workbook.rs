//! Linked REA backend for XLSX editing.

use anyhow::{Context, Result, ensure};
use excel_aspose::{
    AsposeWorkerBackend, ModifyEngine, ModifyRequest, WorkbookOperation, WorkbookRequest,
    WriteMode,
};
use excel_editor::{
    BackendCapability, BackendFailure, EditBackend, EditOperation, ExcelEditPlan, WorkbookFormat,
};
use std::{
    collections::BTreeMap,
    fs,
    io::Write,
    path::{Path, PathBuf},
    time::{Instant, SystemTime, UNIX_EPOCH},
};

pub(crate) fn start_linked(diagnostics: &Path) -> Result<AsposeWorkerBackend> {
    ensure!(
        crate::aspose_edit::rust_editing_available(),
        "ASPOSE RUST 工作簿修改需要 Windows 或 Linux x86_64"
    );
    Ok(AsposeWorkerBackend::new_rust_linked(diagnostics.to_owned()))
}

pub(crate) struct WorkbookBackend {
    capability: BackendCapability,
}

impl WorkbookBackend {
    pub(crate) fn new(capability: BackendCapability) -> Self {
        Self { capability }
    }

    fn apply_candidate(&self, plan: &ExcelEditPlan) -> Result<String> {
        use crate::rea_overwrite::ReaWorkerUnavailable;
        use excel_aspose::EngineError::UnsupportedBeforeWrite;
        if !matches!(plan.format, WorkbookFormat::Xlsx | WorkbookFormat::Xlsm)
            || !plan.workbook.inventory_complete
            || !plan.operations.iter().all(|op| {
                matches!(
                    op,
                    EditOperation::DeleteRows { .. }
                        | EditOperation::InsertRows { .. }
                        | EditOperation::RenameSheet { .. }
                        | EditOperation::ReplaceHeaderText { .. }
                        | EditOperation::CreateSheet { .. }
                        | EditOperation::CreateSheetAt { .. }
                        | EditOperation::DeleteSheet { .. }
                        | EditOperation::SetCellValue { .. }
                        | EditOperation::SetComment { .. }
                        | EditOperation::ImportRange { .. }
                        | EditOperation::CopyRange { .. }
                        | EditOperation::SetColumnWidth { .. }
                        | EditOperation::SetRowHeight { .. }
                        | EditOperation::SetFreezePanes { .. }
                        | EditOperation::SetAutoFilter { .. }
                        | EditOperation::SetPageSettings { .. }
                )
            })
            || plan
                .operations
                .iter()
                .all(|op| matches!(op, EditOperation::SetCellValue { .. }))
        {
            return Err(UnsupportedBeforeWrite(
                "ASPOSE RUST 工作簿试点不支持该 XLSX 格式或操作组合".to_owned(),
            )
            .into());
        }
        let parent = fs::canonicalize(plan.output.parent().context("候选路径缺少父目录")?)?;
        let stamp = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let scratch = parent.join(format!(".rea-workbook-{}-{stamp}", std::process::id()));
        fs::create_dir(&scratch).context("创建 ASPOSE RUST 候选目录")?;
        let _scratch_guard = crate::conversion_engine::TempDirGuard(scratch.clone());
        let run_id =
            crate::aspose_edit::current_run_id().unwrap_or_else(|| plan.request_id.clone());
        let key: String = run_id
            .chars()
            .map(|c| {
                if c.is_ascii_alphanumeric() || matches!(c, '-' | '_') {
                    c
                } else {
                    '_'
                }
            })
            .collect();
        let diagnostics = if crate::aspose_edit::temporary_diagnostics() {
            scratch.join("diagnostics")
        } else {
            crate::aspose_edit::current_log_dir()
                .unwrap_or_else(crate::run_logging::default_log_dir)
                .join("aspose-rust-workbook")
                .join(key)
        };
        let startup = Instant::now();
        let mut worker = start_linked(&diagnostics).context(ReaWorkerUnavailable)?;
        let worker_ready_ms = startup.elapsed().as_millis();
        let mut import_snapshots = BTreeMap::<PathBuf, (PathBuf, String)>::new();
        let mut operations = Vec::with_capacity(plan.operations.len());
        let existing_config_cells = if plan.request_id == "pytools-config-repair" {
            Some(excel_reader::read_workbook(&plan.input)?)
        } else {
            None
        };
        let static_print = crate::aspose_edit::requested_mode()
            == crate::aspose_edit::ModifyMode::AsposeRustStaticPrint;
        for operation in &plan.operations {
            let mut operation = operation.clone();
            if let EditOperation::ImportRange {
                source_workbook, ..
            } = &mut operation
            {
                let source = fs::canonicalize(&*source_workbook)?;
                let index = import_snapshots.len();
                let (snapshot, _) = match import_snapshots.entry(source) {
                    std::collections::btree_map::Entry::Occupied(entry) => entry.into_mut(),
                    std::collections::btree_map::Entry::Vacant(entry) => {
                        let source = entry.key();
                        let hash = crate::file_commit::sha256_file(source)?;
                        let extension = source.extension().context("导入源文件缺少扩展名")?;
                        let snapshot = scratch.join(format!("import-{index}")).with_extension(extension);
                        fs::copy(source, &snapshot)?;
                        crate::file_commit::verify_planning_snapshot(&snapshot, Some(&hash))?;
                        crate::file_commit::verify_planning_snapshot(source, Some(&hash))?;
                        entry.insert((snapshot, hash))
                    }
                };
                *source_workbook = snapshot.clone();
            }
            let print_import =
                static_print && matches!(operation, EditOperation::ImportRange { .. });
            let write_mode = match &operation {
                EditOperation::SetCellValue { sheet, cell, .. }
                    if existing_config_cells
                        .as_ref()
                        .and_then(|workbook| {
                            workbook.sheets.iter().find(|data| data.name == *sheet)
                        })
                        .is_some_and(|data| {
                            data.values.contains_key(cell) || data.formulas.contains_key(cell)
                        }) =>
                {
                    Some(WriteMode::OverwriteExisting)
                }
                _ => None,
            };
            let mut operation = serde_json::to_value(operation)?;
            if print_import {
                operation["transfer_profile"] = serde_json::json!("openpyxl_static_print");
            }
            operations.push(WorkbookOperation::EditPlanOperation {
                operation,
                write_mode,
            });
        }
        let request = ModifyRequest {
            workbook: WorkbookRequest {
                run_id: run_id.clone(),
                input: plan.input.clone(),
                candidate: scratch.join("candidate").with_extension(plan.format.extension()),
            },
            operations,
        };
        let outcome = worker.modify(&request).context("ASPOSE RUST 修改失败")?;
        let receipt = outcome
            .transaction
            .as_ref()
            .context("ASPOSE RUST 工作簿事务回执缺失")?;
        if plan
            .operations
            .iter()
            .all(|op| matches!(op, EditOperation::RenameSheet { .. }))
        {
            let renamed = outcome
                .source_sheets
                .iter()
                .zip(&outcome.output_sheets)
                .filter(|(before, after)| before != after)
                .count();
            ensure!(
                receipt.renamed_sheets == Some(renamed),
                "工作表改名回执与实际数量不一致"
            );
            ensure!(
                receipt.formula_cache.status == excel_aspose::FormulaCacheStatus::Preserved
                    && receipt.formula_cache.affected_count == 0,
                "工作表改名回执未确认原公式缓存保留"
            );
        } else if receipt.delete_ranges.is_some() || receipt.insert_ranges.is_some() {
            let (mut deleted, mut delete_ranges, mut inserted, mut insert_ranges, mut written) =
                (0, 0, 0, 0, 0);
            for operation in &plan.operations {
                match operation {
                    EditOperation::DeleteRows { count, .. } => {
                        deleted += u64::from(*count);
                        delete_ranges += 1;
                    }
                    EditOperation::InsertRows { count, .. } => {
                        inserted += u64::from(*count);
                        insert_ranges += 1;
                    }
                    EditOperation::SetCellValue { .. } => written += 1,
                    other => anyhow::bail!("行修改回执不涵盖操作 {:?}", other.kind()),
                }
            }
            ensure!(
                receipt.deleted_rows == Some(deleted)
                    && receipt.delete_ranges == Some(delete_ranges)
                    && receipt.inserted_rows.unwrap_or(0) == inserted
                    && receipt.insert_ranges.unwrap_or(0) == insert_ranges
                    && receipt.written_cells.unwrap_or(0) == written,
                "行修改回执与计划数量不一致"
            );
        } else {
            ensure!(
                receipt.operation_count == Some(plan.operations.len()),
                "工作簿回执与计划数量不一致"
            );
        }
        let validated = Instant::now();
        let validator = excel_editor::OpenpyxlXlsxValidator;
        let validation_scope = (|| -> Result<&str> {
            if static_print {
                validator.validate_static_print_import(plan, &outcome.path)?;
                return Ok("static_print");
            }
            if plan.request_id == "pytools-split-village-bank"
                && validator.try_validate_local_row_split(plan, &outcome.path)?
            {
                return Ok("edited_worksheets");
            }
            validator.validate_sanitized_aspose(plan, &outcome.path)?;
            Ok("full_workbook")
        })()
            .map_err(|error| {
                crate::review_output::retain_validation_error(
                    &plan.input,
                    &outcome.path,
                    &plan.request_id,
                    error,
                )
            })?;
        for (source, (_, hash)) in &import_snapshots {
            crate::file_commit::verify_planning_snapshot(source, Some(hash))?;
        }
        let validation_ms = validated.elapsed().as_millis();
        let mut output = fs::OpenOptions::new()
            .write(true)
            .truncate(true)
            .open(&plan.output)?;
        std::io::copy(&mut fs::File::open(&outcome.path)?, &mut output)?;
        output.sync_all()?;
        let hash = receipt.candidate_sha256.to_ascii_lowercase();
        crate::file_commit::verify_planning_snapshot(&plan.output, Some(&hash))?;
        let mut audit = fs::OpenOptions::new()
            .create_new(true)
            .write(true)
            .open(diagnostics.join(format!("host-{stamp}.jsonl")))?;
        writeln!(
            audit,
            "{}",
            serde_json::json!({
                "run_id": run_id, "request_id": plan.request_id, "stage": "modify_candidate",
                "engine": "ASPOSE RUST", "transport": "in_process",
                "worker_timings": outcome.timings, "worker_ready_ms": worker_ready_ms,
                "validation_scope": validation_scope,
                "validation_ms": validation_ms, "worker_validation_ms": receipt.validation_ms,
                "operation_count": plan.operations.len(), "formula_cache": receipt.formula_cache,
            })
        )?;
        Ok(hash)
    }
}

impl EditBackend for WorkbookBackend {
    fn capability(&self) -> &BackendCapability {
        &self.capability
    }

    fn apply(&self, plan: &ExcelEditPlan) -> std::result::Result<(), BackendFailure> {
        self.apply_with_validated_output_sha256(plan).map(|_| ())
    }

    fn apply_with_validated_output_sha256(
        &self,
        plan: &ExcelEditPlan,
    ) -> std::result::Result<Option<String>, BackendFailure> {
        self.apply_candidate(plan).map(Some).map_err(|error| {
            if crate::rea_overwrite::can_fallback(&error) {
                BackendFailure::unsupported_before_write(format!("{error:#}"))
            } else {
                BackendFailure::failed(format!("{error:#}"))
            }
        })
    }
}
