use anyhow::{Context, Result};
use excel_editor::{
    BackendCapability, CapabilityEvidence, CapabilityStatus, EditOperation, EngineId,
    ExcelEditPlan, PreservationRequirement,
};
use excel_reader::{read_workbook, SheetDump};
use pytools_core::dedup_ops::AppendTargetPlan;
use rust_xlsxwriter::{Color, Format, Note, Workbook};
use serde_json::Value;
use std::{
    fs,
    path::{Path, PathBuf},
    process::{Command, Output},
};

struct TestDir(PathBuf);

impl TestDir {
    fn new() -> Self {
        let path = std::env::temp_dir().join(format!(
            "pytools-dedup-append-{}-{:?}-{}",
            std::process::id(),
            std::thread::current().id(),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        fs::create_dir_all(&path).unwrap();
        Self(path)
    }

    fn path(&self, name: &str) -> PathBuf {
        self.0.join(name)
    }
}

impl Drop for TestDir {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}

fn make_source(path: &Path) -> Result<()> {
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Source")?;
    for (column, header) in ["ID", "Amount", "Derived"].iter().enumerate() {
        sheet.write_string(0, column as u16, *header)?;
    }

    sheet.write_string(1, 0, "A")?;
    sheet.write_number(1, 1, 10.0)?;
    sheet.write_formula(1, 2, "=B2*2")?;

    sheet.write_string(2, 0, "A")?;
    sheet.write_number(2, 1, 20.0)?;
    sheet.write_formula(2, 2, "=B3*2")?;

    sheet.write_string(3, 0, "B")?;
    sheet.write_number(3, 1, 10.0)?;
    sheet.write_formula(3, 2, "=B4*2")?;

    // Rows with a blank key are retained by the Python contract and are not
    // inserted into the de-duplication key set.
    sheet.write_number(4, 1, 30.0)?;
    sheet.write_formula(4, 2, "=B5*2")?;
    workbook.save(path)?;
    Ok(())
}

fn make_existing_target(path: &Path) -> Result<()> {
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Combined")?;
    for (column, header) in ["ID", "Amount", "Derived"].iter().enumerate() {
        sheet.write_string(0, column as u16, *header)?;
    }
    sheet.write_string(1, 0, "Z")?;
    sheet.write_number_with_format(
        1,
        1,
        99.0,
        &Format::new().set_background_color(Color::RGB(0x00_99_CC)),
    )?;
    sheet.write_formula(1, 2, "=B2*2")?;

    let untouched = workbook.add_worksheet();
    untouched.set_name("Untouched")?;
    untouched.write_string(0, 0, "keep-me")?;
    untouched.insert_note(0, 0, &Note::new("retained-note"))?;
    untouched.merge_range(0, 2, 0, 3, "retained-merge", &Format::new())?;
    untouched.set_row_height(0, 24.0)?;
    workbook.save(path)?;
    Ok(())
}

fn make_header_only_target(path: &Path, headers: &[&str]) -> Result<()> {
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Combined")?;
    for (column, header) in headers.iter().enumerate() {
        if !header.is_empty() {
            sheet.write_string(0, column as u16, *header)?;
        }
    }
    workbook.save(path)?;
    Ok(())
}

fn style_fill(
    book: &excel_editor::Workbook,
    sheet_name: &str,
    address: &str,
) -> Result<Option<String>> {
    let sheet = book.sheet_by_name(sheet_name)?;
    Ok(sheet
        .get_cell(address)
        .and_then(|cell| cell.style().fill())
        .and_then(|fill| fill.pattern_fill())
        .and_then(|fill| fill.foreground_color())
        .map(|color| color.argb_str().to_ascii_uppercase()))
}

fn make_config(path: &Path, source: &Path, target: &Path) -> Result<()> {
    let mut workbook = Workbook::new();
    let global = workbook.add_worksheet();
    global.set_name("全局配置")?;
    for (column, value) in ["配置项", "值"].iter().enumerate() {
        global.write_string(0, column as u16, *value)?;
    }
    // absolute per-test output: parallel CLI tests must not share the
    // crate-root relative "output" directory
    let output_value = path
        .parent()
        .context("configuration parent missing")?
        .join("output")
        .to_string_lossy()
        .into_owned();
    for (row, (key, value)) in [
        ("输入目录", "."),
        ("输出目录", output_value.as_str()),
        ("日志目录", "logs"),
    ]
    .iter()
    .enumerate()
    {
        global.write_string((row + 1) as u32, 0, *key)?;
        global.write_string((row + 1) as u32, 1, *value)?;
    }

    let tasks = workbook.add_worksheet();
    tasks.set_name("去重追加数据配置")?;
    let headers = [
        "是否启用",
        "任务名",
        "源数据工作簿",
        "源数据工作表",
        "标识列序号",
        "目标工作簿",
        "目标工作表",
        "执行模式",
    ];
    for (column, header) in headers.iter().enumerate() {
        tasks.write_string(0, column as u16, *header)?;
    }
    for (row, (name, key_column)) in [("By-ID", "1"), ("By-amount", "2")].iter().enumerate() {
        let row = (row + 1) as u32;
        tasks.write_string(row, 0, "是")?;
        tasks.write_string(row, 1, *name)?;
        tasks.write_string(row, 2, source.to_string_lossy().as_ref())?;
        tasks.write_string(row, 3, "Source")?;
        tasks.write_string(row, 4, *key_column)?;
        tasks.write_string(row, 5, target.to_string_lossy().as_ref())?;
        tasks.write_string(row, 6, "Combined")?;
        tasks.write_string(row, 7, "追加")?;
    }
    workbook.save(path)?;
    Ok(())
}

fn assert_success(output: &Output) -> Result<Value> {
    anyhow::ensure!(
        output.status.success(),
        "pytools failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    Ok(serde_json::from_slice(&output.stdout)?)
}

fn capability_for(plan: &ExcelEditPlan) -> BackendCapability {
    BackendCapability {
        engine: EngineId::OpenpyxlWorker,
        status: CapabilityStatus::Passed,
        format: plan.format,
        operations: plan.operations.iter().map(EditOperation::kind).collect(),
        supported_features: plan.workbook.features_present.clone(),
        preserved: plan.preserve.clone(),
        platform: "synthetic-pt-2-5-openpyxl-test".to_owned(),
        evidence: Some(CapabilityEvidence {
            sample_id: "synthetic-pt-2-5-existing-target".to_owned(),
            report_path: "pytools-core/tests/dedup_append_execution.rs".to_owned(),
            adapter_version: "openpyxl-worker-v1".to_owned(),
            engine_version: "openpyxl".to_owned(),
            platform: "synthetic-pt-2-5-openpyxl-test".to_owned(),
        }),
    }
}

fn sheet<'a>(book: &'a excel_reader::WorkbookDump, name: &str) -> Result<&'a SheetDump> {
    book.sheets
        .iter()
        .find(|candidate| candidate.name == name)
        .with_context(|| format!("worksheet {name:?} missing"))
}

fn text_at<'a>(sheet: &'a SheetDump, address: &str) -> Option<&'a str> {
    sheet
        .values
        .get(address)
        .and_then(|value| value.get("value"))
        .and_then(Value::as_str)
}

fn number_at(sheet: &SheetDump, address: &str) -> Option<f64> {
    sheet
        .values
        .get(address)
        .and_then(|value| value.get("value"))
        .and_then(Value::as_f64)
}

#[test]
fn pt_2_5_absent_target_appends_unique_rows_through_the_rust_cli() -> Result<()> {
    let dir = TestDir::new();
    let source = dir.path("source.xlsx");
    let target = dir.path("target.xlsx");
    let config = dir.path("config.xlsx");
    let output_dir = dir.path("output");
    make_source(&source)?;
    make_config(&config, &source, &target)?;

    let source_before = fs::read(&source)?;
    let config_before = fs::read(&config)?;
    let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .args(["--output-dir"])
        .arg(&output_dir)
        .output()?;
    let reports = assert_success(&planned)?;
    anyhow::ensure!(reports.as_array().is_some_and(|items| items.len() == 1));
    assert_eq!(reports[0]["target_existed"], false);
    assert_eq!(reports[0]["task_ok"], 2);
    assert_eq!(reports[0]["task_skipped"], 0);
    assert_eq!(reports[0]["appended_rows"], 4);
    assert_eq!(reports[0]["duplicate_rows_filtered"], 4);
    assert_eq!(reports[0]["merged_tasks"], 0);
    assert!(
        !target.exists(),
        "planning must not create or alter the target"
    );
    assert_eq!(fs::read(&source)?, source_before);
    assert_eq!(fs::read(&config)?, config_before);

    let plan_path = PathBuf::from(
        reports[0]["plan_file"]
            .as_str()
            .context("plan path missing from CLI output")?,
    );
    let plan: AppendTargetPlan = serde_json::from_slice(&fs::read(&plan_path)?)?;
    assert!(!plan.target_existed);
    assert_eq!(plan.appended_rows, 4);
    assert_eq!(plan.duplicate_rows_filtered, 4);
    assert!(plan.edit_plan.is_none());
    assert_eq!(plan.new_workbook.as_ref().unwrap().sheets.len(), 1);

    let executed = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-execute", "--plan"])
        .arg(&plan_path)
        .output()?;
    let execution = assert_success(&executed)?;
    assert_eq!(execution["status"], "created_and_reopened");
    let candidate = PathBuf::from(
        execution["candidate"]
            .as_str()
            .context("candidate path missing from CLI output")?,
    );
    assert!(candidate.is_file());
    assert!(
        !target.exists(),
        "candidate generation must leave target absent"
    );
    assert_eq!(fs::read(&source)?, source_before);
    assert_eq!(fs::read(&config)?, config_before);

    let output = read_workbook(&candidate)?;
    assert_eq!(output.sheets.len(), 1);
    let combined = sheet(&output, "Combined")?;
    assert_eq!(text_at(combined, "A1"), Some("ID"));
    assert_eq!(text_at(combined, "B1"), Some("Amount"));
    assert_eq!(text_at(combined, "C1"), Some("Derived"));
    assert_eq!(text_at(combined, "A2"), Some("A"));
    assert_eq!(number_at(combined, "B2"), Some(10.0));
    assert_eq!(text_at(combined, "A3"), Some("B"));
    assert_eq!(number_at(combined, "B3"), Some(10.0));
    assert_eq!(number_at(combined, "B4"), Some(30.0));
    assert_eq!(text_at(combined, "A5"), Some("A"));
    assert_eq!(number_at(combined, "B5"), Some(20.0));
    assert_eq!(
        combined.formulas.get("C2").map(String::as_str),
        Some("B2*2")
    );
    assert_eq!(
        combined.formulas.get("C3").map(String::as_str),
        Some("B4*2")
    );
    assert_eq!(
        combined.formulas.get("C4").map(String::as_str),
        Some("B5*2")
    );
    assert_eq!(
        combined.formulas.get("C5").map(String::as_str),
        Some("B3*2")
    );

    Ok(())
}

#[test]
fn pt_2_5_skips_existing_targets_when_source_columns_do_not_match_in_order() -> Result<()> {
    let dir = TestDir::new();
    let source = dir.path("source.xlsx");
    make_source(&source)?;
    let source_before = fs::read(&source)?;

    for (case, headers) in [
        ("missing-target-column", vec!["ID", "Amount"]),
        ("different-target-column", vec!["ID", "Total", "Derived"]),
        ("reordered-target-columns", vec!["Amount", "ID", "Derived"]),
        (
            "blank-first-but-not-empty-header",
            vec!["", "ExistingHeader"],
        ),
    ] {
        let case_dir = dir.path(case);
        fs::create_dir_all(&case_dir)?;
        let target = case_dir.join("target.xlsx");
        let config = case_dir.join("config.xlsx");
        let output_dir = case_dir.join("output");
        make_header_only_target(&target, &headers)?;
        make_config(&config, &source, &target)?;
        let target_before = fs::read(&target)?;

        let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
            .args(["dedup-append-plan", "--config"])
            .arg(&config)
            .args(["--output-dir"])
            .arg(&output_dir)
            .output()?;
        let reports = assert_success(&planned)?;
        assert_eq!(reports.as_array().map(Vec::len), Some(1));
        assert_eq!(reports[0]["target_existed"], true);
        assert_eq!(reports[0]["task_ok"], 0);
        assert_eq!(reports[0]["task_skipped"], 2);
        assert_eq!(reports[0]["appended_rows"], 0);
        assert!(reports[0]["issues"].as_array().is_some_and(|issues| {
            issues.len() == 2
                && issues.iter().all(|issue| {
                    issue
                        .as_str()
                        .is_some_and(|text| text.contains("header_mismatch"))
                })
        }));
        assert_eq!(
            fs::read(&target)?,
            target_before,
            "{case} target was modified"
        );
        assert_eq!(fs::read(&source)?, source_before);
    }

    Ok(())
}

#[test]
fn pt_2_5_existing_target_edits_a_candidate_without_overwriting_the_target() -> Result<()> {
    let dir = TestDir::new();
    let source = dir.path("source.xlsx");
    let target = dir.path("target.xlsx");
    let config = dir.path("config.xlsx");
    let output_dir = dir.path("output");
    let capability_path = dir.path("test-capability.json");
    make_source(&source)?;
    make_existing_target(&target)?;
    make_config(&config, &source, &target)?;

    let source_before = fs::read(&source)?;
    let target_before = fs::read(&target)?;
    let config_before = fs::read(&config)?;
    let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .args(["--output-dir"])
        .arg(&output_dir)
        .output()?;
    let reports = assert_success(&planned)?;
    assert_eq!(reports[0]["target_existed"], true);
    assert_eq!(reports[0]["task_ok"], 2);
    assert_eq!(reports[0]["task_skipped"], 0);
    assert_eq!(reports[0]["appended_rows"], 4);
    assert_eq!(reports[0]["duplicate_rows_filtered"], 4);
    assert_eq!(fs::read(&source)?, source_before);
    assert_eq!(fs::read(&target)?, target_before);

    let plan_path = PathBuf::from(
        reports[0]["plan_file"]
            .as_str()
            .context("plan path missing from CLI output")?,
    );
    let plan: AppendTargetPlan = serde_json::from_slice(&fs::read(&plan_path)?)?;
    let edit_plan = plan.edit_plan.as_ref().context("edit plan missing")?;
    assert!(plan.target_existed);
    assert!(plan.new_workbook.is_none());
    assert_eq!(edit_plan.input, target);
    assert!(!edit_plan
        .preserve
        .contains(&PreservationRequirement::UnmodifiedPackageParts));
    fs::write(
        &capability_path,
        serde_json::to_vec_pretty(&capability_for(edit_plan))?,
    )?;

    let executed = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-execute", "--plan"])
        .arg(&plan_path)
        .args(["--capabilities"])
        .arg(&capability_path)
        .args(["--platform", "synthetic-pt-2-5-openpyxl-test"])
        .output()?;
    let execution = assert_success(&executed)?;
    assert_eq!(execution["engine"], "openpyxl_worker");
    assert_eq!(execution["attempts"][0]["outcome"], "succeeded");
    let candidate = PathBuf::from(&plan.candidate);
    assert!(candidate.is_file());
    assert_eq!(fs::read(&source)?, source_before);
    assert_eq!(fs::read(&target)?, target_before);
    assert_eq!(fs::read(&config)?, config_before);

    let output = read_workbook(&candidate)?;
    assert_eq!(
        output
            .sheets
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect::<Vec<_>>(),
        ["Combined", "Untouched"]
    );
    let combined = sheet(&output, "Combined")?;
    let untouched = sheet(&output, "Untouched")?;
    assert_eq!(text_at(combined, "A2"), Some("Z"));
    assert_eq!(number_at(combined, "B2"), Some(99.0));
    assert_eq!(text_at(combined, "A3"), Some("A"));
    assert_eq!(number_at(combined, "B3"), Some(10.0));
    assert_eq!(text_at(combined, "A4"), Some("B"));
    assert_eq!(number_at(combined, "B4"), Some(10.0));
    assert_eq!(number_at(combined, "B5"), Some(30.0));
    assert_eq!(text_at(combined, "A6"), Some("A"));
    assert_eq!(number_at(combined, "B6"), Some(20.0));
    assert_eq!(
        combined.formulas.get("C2").map(String::as_str),
        Some("B2*2")
    );
    assert_eq!(
        combined.formulas.get("C3").map(String::as_str),
        Some("B2*2")
    );
    assert_eq!(
        combined.formulas.get("C4").map(String::as_str),
        Some("B4*2")
    );
    assert_eq!(
        combined.formulas.get("C5").map(String::as_str),
        Some("B5*2")
    );
    assert_eq!(
        combined.formulas.get("C6").map(String::as_str),
        Some("B3*2")
    );
    assert_eq!(text_at(untouched, "A1"), Some("keep-me"));
    assert!(untouched
        .comments
        .get("A1")
        .is_some_and(|comment| comment.contains("retained-note")));
    assert_eq!(untouched.merges, ["C1:D1"]);

    let target_umya = excel_editor::open_xlsx(&target)?;
    let output_umya = excel_editor::open_xlsx(&candidate)?;
    assert_eq!(
        style_fill(&output_umya, "Combined", "B2")?,
        style_fill(&target_umya, "Combined", "B2")?,
        "existing target cell style must remain unchanged"
    );
    let output_untouched = output_umya
        .sheet_by_name("Untouched")
        .context("Untouched sheet missing from Umya readback")?;
    let target_untouched = target_umya
        .sheet_by_name("Untouched")
        .context("Untouched target sheet missing from Umya readback")?;
    assert_eq!(
        output_untouched.row_dimension(1).map(|row| row.height()),
        target_untouched.row_dimension(1).map(|row| row.height()),
        "untouched row height must remain unchanged"
    );

    Ok(())
}

#[test]
fn pt_1_3_pt_1_4_explicitly_commit_existing_target_after_capability_validation() -> Result<()> {
    let dir = TestDir::new();
    let source = dir.path("source.xlsx");
    let target = dir.path("target.xlsx");
    let config = dir.path("config.xlsx");
    let output_dir = dir.path("output");
    let capability_path = dir.path("test-capability.json");
    make_source(&source)?;
    make_existing_target(&target)?;
    make_config(&config, &source, &target)?;

    let source_before = fs::read(&source)?;
    let target_before = fs::read(&target)?;
    let target_hash = pytools_core::file_commit::sha256_file(&target)?;
    let config_before = fs::read(&config)?;
    let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .args(["--output-dir"])
        .arg(&output_dir)
        .output()?;
    let reports = assert_success(&planned)?;
    let plan_path = PathBuf::from(
        reports[0]["plan_file"]
            .as_str()
            .context("plan path missing from CLI output")?,
    );
    let plan: AppendTargetPlan = serde_json::from_slice(&fs::read(&plan_path)?)?;
    assert_eq!(plan.target_sha256.as_deref(), Some(target_hash.as_str()));
    let edit_plan = plan.edit_plan.as_ref().context("edit plan missing")?;
    fs::write(
        &capability_path,
        serde_json::to_vec_pretty(&capability_for(edit_plan))?,
    )?;

    let executed = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-execute", "--plan"])
        .arg(&plan_path)
        .args(["--capabilities"])
        .arg(&capability_path)
        .args([
            "--platform",
            "synthetic-pt-2-5-openpyxl-test",
            "--commit-target",
        ])
        .output()?;
    let execution = assert_success(&executed)?;
    assert_eq!(execution["engine"], "openpyxl_worker");
    assert_eq!(execution["target_commit"]["operation"], "replaced");
    assert_eq!(execution["target_commit"]["sha256_before"], target_hash);
    assert_eq!(execution["execution_summary"]["status"], "succeeded");
    assert_eq!(
        execution["execution_summary"]["stages"][0]["engine"],
        "openpyxl_worker"
    );
    assert_eq!(execution["execution_summary"]["task_success_count"], 2);
    let candidate = PathBuf::from(&plan.candidate);
    assert!(
        candidate.is_file(),
        "candidate remains as an audit artifact"
    );
    assert_eq!(fs::read(&target)?, fs::read(&candidate)?);
    assert_eq!(
        execution["target_commit"]["sha256_after"],
        pytools_core::file_commit::sha256_file(&target)?
    );
    assert!(execution["target_commit"]["elapsed_ms"].as_u64().is_some());
    assert_eq!(fs::read(&source)?, source_before);
    assert_eq!(fs::read(&config)?, config_before);
    assert_ne!(fs::read(&target)?, target_before);

    let output = read_workbook(&target)?;
    assert_eq!(
        output
            .sheets
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect::<Vec<_>>(),
        ["Combined", "Untouched"]
    );
    let combined = sheet(&output, "Combined")?;
    assert_eq!(text_at(combined, "A2"), Some("Z"));
    assert_eq!(text_at(combined, "A3"), Some("A"));
    assert_eq!(number_at(combined, "B3"), Some(10.0));
    assert_eq!(
        combined.formulas.get("C3").map(String::as_str),
        Some("B2*2")
    );
    let untouched = sheet(&output, "Untouched")?;
    assert_eq!(text_at(untouched, "A1"), Some("keep-me"));
    assert!(untouched
        .comments
        .get("A1")
        .is_some_and(|comment| comment.contains("retained-note")));
    assert_eq!(untouched.merges, ["C1:D1"]);
    Ok(())
}

#[test]
fn pt_1_3_pt_1_4_refuse_commit_if_target_changed_after_planning() -> Result<()> {
    let dir = TestDir::new();
    let source = dir.path("source.xlsx");
    let target = dir.path("target.xlsx");
    let config = dir.path("config.xlsx");
    let output_dir = dir.path("output");
    let capability_path = dir.path("test-capability.json");
    make_source(&source)?;
    make_existing_target(&target)?;
    make_config(&config, &source, &target)?;

    let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .args(["--output-dir"])
        .arg(&output_dir)
        .output()?;
    let reports = assert_success(&planned)?;
    let plan_path = PathBuf::from(
        reports[0]["plan_file"]
            .as_str()
            .context("plan path missing from CLI output")?,
    );
    let plan: AppendTargetPlan = serde_json::from_slice(&fs::read(&plan_path)?)?;
    let edit_plan = plan.edit_plan.as_ref().context("edit plan missing")?;
    fs::write(
        &capability_path,
        serde_json::to_vec_pretty(&capability_for(edit_plan))?,
    )?;

    // Simulate another program/user changing the configured workbook after the
    // plan was issued. The commit flag must reject it before running the engine.
    fs::write(&target, b"changed after planning")?;
    let changed_target = fs::read(&target)?;
    let executed = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-execute", "--plan"])
        .arg(&plan_path)
        .args(["--capabilities"])
        .arg(&capability_path)
        .args([
            "--platform",
            "synthetic-pt-2-5-umya-test",
            "--commit-target",
        ])
        .output()?;
    anyhow::ensure!(
        !executed.status.success(),
        "commit unexpectedly succeeded for a changed target"
    );
    anyhow::ensure!(
        String::from_utf8_lossy(&executed.stderr).contains("changed after planning"),
        "unexpected commit rejection: {}",
        String::from_utf8_lossy(&executed.stderr)
    );
    assert_eq!(fs::read(&target)?, changed_target);
    assert!(
        !plan.candidate.exists(),
        "stale plans are rejected before editing"
    );
    Ok(())
}

#[test]
fn pt_2_5_explicitly_commit_new_target_and_return_commit_receipt() -> Result<()> {
    let dir = TestDir::new();
    let source = dir.path("source.xlsx");
    let target = dir.path("target.xlsx");
    let config = dir.path("config.xlsx");
    let output_dir = dir.path("output");
    make_source(&source)?;
    make_config(&config, &source, &target)?;

    let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .args(["--output-dir"])
        .arg(&output_dir)
        .output()?;
    let reports = assert_success(&planned)?;
    let plan_path = PathBuf::from(
        reports[0]["plan_file"]
            .as_str()
            .context("plan path missing from CLI output")?,
    );
    let plan: AppendTargetPlan = serde_json::from_slice(&fs::read(&plan_path)?)?;
    assert!(plan.target_sha256.is_none());
    let executed = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-execute", "--plan"])
        .arg(&plan_path)
        .arg("--commit-target")
        .output()?;
    let execution = assert_success(&executed)?;
    assert_eq!(execution["target_commit"]["operation"], "created");
    assert_eq!(
        execution["execution_summary"]["stages"][0]["engine"],
        "rust_xlsxwriter"
    );
    let candidate = PathBuf::from(
        execution["candidate"]
            .as_str()
            .context("candidate path missing")?,
    );
    assert!(target.is_file());
    assert_eq!(fs::read(&target)?, fs::read(&candidate)?);
    assert_eq!(read_workbook(&target)?.sheets.len(), 1);
    Ok(())
}

#[test]
fn pt_2_5_refuses_to_overwrite_target_created_after_plan() -> Result<()> {
    let dir = TestDir::new();
    let source = dir.path("source.xlsx");
    let target = dir.path("target.xlsx");
    let config = dir.path("config.xlsx");
    let output_dir = dir.path("output");
    make_source(&source)?;
    make_config(&config, &source, &target)?;

    let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .args(["--output-dir"])
        .arg(&output_dir)
        .output()?;
    let reports = assert_success(&planned)?;
    let plan_path = PathBuf::from(
        reports[0]["plan_file"]
            .as_str()
            .context("plan path missing from CLI output")?,
    );
    let plan: AppendTargetPlan = serde_json::from_slice(&fs::read(&plan_path)?)?;
    assert!(!plan.target_existed);

    // Simulate another writer claiming the absent destination after planning.
    fs::write(&target, b"another writer owns this path")?;
    let competing_bytes = fs::read(&target)?;
    let executed = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-execute", "--plan"])
        .arg(&plan_path)
        .arg("--commit-target")
        .output()?;
    anyhow::ensure!(
        !executed.status.success(),
        "commit unexpectedly replaced a target created after planning"
    );
    anyhow::ensure!(
        String::from_utf8_lossy(&executed.stderr).contains("appeared after planning"),
        "unexpected collision error: {}",
        String::from_utf8_lossy(&executed.stderr)
    );
    assert_eq!(fs::read(&target)?, competing_bytes);
    assert!(
        !plan.candidate.exists(),
        "candidate generation must stop when the target path is already claimed"
    );
    Ok(())
}

/// 含图表的目标工作簿：umya 往返会丢失 `xl/charts/` 部件（结构校验失败），
/// 追加执行器必须自动回退到内置 openpyxl worker，并在回退后仍然保留图表。
///
/// 该测试需要可用的 openpyxl 运行时（发行包的 dist/python，或显式设置
/// PYTOOLS_OPENPYXL_PYTHON / PYTOOLS_OPENPYXL_WORKER）；运行时缺失时跳过，
/// 因为回退本身无法执行，环境限制必须如实记录而不是伪造通过。
#[test]
fn pt_2_5_chart_target_falls_back_to_openpyxl_and_keeps_charts() -> Result<()> {
    if !openpyxl_runtime_available() {
        eprintln!("skipping: no openpyxl runtime available for the fallback path");
        return Ok(());
    }
    let dir = TestDir::new();
    let source = dir.path("source.xlsx");
    let target = dir.path("target.xlsx");
    let config = dir.path("config.xlsx");
    let output_dir = dir.path("output");
    make_source(&source)?;
    make_config(&config, &source, &target)?;
    make_chart_target(&target)?;

    let target_profile_before = excel_editor::inspect_xlsx_profile(&target)?;
    anyhow::ensure!(
        target_profile_before
            .features_present
            .contains(&excel_editor::WorkbookFeature::Charts),
        "fixture must carry a chart"
    );
    anyhow::ensure!(
        target_profile_before.inventory_complete,
        "a chart workbook must keep a complete preservation inventory"
    );

    let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .args(["--output-dir"])
        .arg(&output_dir)
        .output()?;
    let reports = assert_success(&planned)?;
    let plan_path = PathBuf::from(
        reports[0]["plan_file"]
            .as_str()
            .context("plan path missing from CLI output")?,
    );
    let plan: AppendTargetPlan = serde_json::from_slice(&fs::read(&plan_path)?)?;
    anyhow::ensure!(plan.target_existed, "fixture target must pre-exist");

    // 直接调用 planner 的直连追加执行器（菜单 2-3 在没有 capability 时
    // 走的正是这条路径）：umya 结构校验失败后应自动回退 openpyxl。
    let execution = pytools_core::dedup_ops::write_existing_append_candidate_with_execution(&plan)
        .context("direct append with openpyxl fallback")?;
    let candidate = &execution.output;
    let validated_hash = pytools_core::file_commit::sha256_file(candidate)?;
    assert_eq!(execution.engine, EngineId::OpenpyxlWorker);
    assert_eq!(
        execution.validated_output_sha256(),
        Some(validated_hash.as_str())
    );
    anyhow::ensure!(
        candidate.is_file(),
        "fallback candidate was not produced: {}",
        candidate.display()
    );
    let after = excel_editor::inspect_xlsx_profile(candidate)?;
    anyhow::ensure!(
        target_profile_before
            .features_present
            .is_subset(&after.features_present),
        "fallback candidate lost workbook features: before={:?} after={:?}",
        target_profile_before.features_present,
        after.features_present
    );
    assert!(
        after
            .features_present
            .contains(&excel_editor::WorkbookFeature::Charts),
        "charts must survive the fallback append"
    );

    // 追加结果本身也必须正确：既有行保留、新行写入。
    let output = read_workbook(candidate)?;
    let combined = sheet(&output, "Combined")?;
    assert_eq!(text_at(combined, "A1"), Some("ID"));
    assert_eq!(text_at(combined, "A2"), Some("Z"));
    // A different but still readable workbook must not inherit the receipt.
    let original_bytes = fs::read(&target)?;
    fs::copy(&target, candidate)?;
    let error = pytools_core::file_commit::commit_edit_execution(
        &execution,
        &target,
        plan.target_sha256
            .as_deref()
            .context("target snapshot missing")?,
    )
    .expect_err("changed candidate must not replace the target");
    assert!(
        format!("{error:#}").contains("candidate SHA-256 changed"),
        "{error:#}"
    );
    assert_eq!(fs::read(&target)?, original_bytes);
    Ok(())
}

/// 带图表的既有目标工作簿（openpyxl 写出，确保图表是真实 OOXML 部件）。
fn make_chart_target(path: &Path) -> Result<()> {
    let python = openpyxl_python_for_fixtures()
        .context("no openpyxl interpreter for the chart fixture (set PYTOOLS_OPENPYXL_PYTHON or stage python/ beside the test binary)")?;
    let script = format!(
        r#"
import sys
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
wb = Workbook()
ws = wb.active
ws.title = "Combined"
for column, header in enumerate(["ID", "Amount", "Derived"], start=1):
    ws.cell(row=1, column=column, value=header)
ws["A2"] = "Z"
ws["B2"] = 99
ws["C2"] = "=B2*2"
chart = BarChart()
chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=2), titles_from_data=True)
ws.add_chart(chart, "E2")
wb.save(r"{path}")
"#,
        path = path.display()
    );
    let script_path = path.with_extension("make-chart.py");
    fs::write(&script_path, script)?;
    let status = Command::new(&python).arg("-I").arg(&script_path).status()?;
    let _ = fs::remove_file(&script_path);
    anyhow::ensure!(status.success(), "failed to build the chart fixture");
    Ok(())
}

/// 回退路径是否可执行：显式环境变量或发行包 dist/python 皆可。
fn openpyxl_runtime_available() -> bool {
    ensure_openpyxl_env()
}

/// 把夹具发现到的运行时写进产品解析器认的环境变量。
///
/// 夹具发现器会从测试可执行文件逐级向上找 `python/python.exe`（测试进程在
/// `target/debug/deps/`，因此能命中 `target/debug/python/`）；而产品解析器
/// 只认 `<exe目录>/python`，不会向上一级找。两者口径不同会让“夹具存在但
/// 回退不可执行”，所以这里用产品支持的显式覆盖把路径对齐。
/// 返回 false 表示本机确实没有可用运行时，调用方应跳过。
fn ensure_openpyxl_env() -> bool {
    if std::env::var("PYTOOLS_OPENPYXL_PYTHON").is_ok()
        && std::env::var("PYTOOLS_OPENPYXL_WORKER").is_ok()
    {
        return true;
    }
    let Some(python) = openpyxl_python_for_fixtures() else {
        return false;
    };
    let Some(workspace) = Path::new(env!("CARGO_MANIFEST_DIR")).parent() else {
        return false;
    };
    let worker = workspace.join("crates/excel-editor/python/openpyxl_worker.py");
    if !worker.is_file() {
        return false;
    }
    // 产品运行时解析要求两个变量必须同时有效，缺一即配置错误。
    std::env::set_var("PYTOOLS_OPENPYXL_PYTHON", &python);
    std::env::set_var("PYTOOLS_OPENPYXL_WORKER", &worker);
    true
}

/// 夹具构造用的解释器解析：显式环境变量优先，其次从测试可执行文件
/// 逐级向上的 python/python.exe（与产品运行时解析的 ZIP 布局一致）。
fn openpyxl_python_for_fixtures() -> Option<PathBuf> {
    if let Ok(python) = std::env::var("PYTOOLS_OPENPYXL_PYTHON") {
        if Path::new(&python).is_file() {
            return Some(PathBuf::from(python));
        }
    }
    let exe = std::env::current_exe().ok()?;
    let mut cursor = exe.parent();
    while let Some(directory) = cursor {
        let candidate = directory.join("python").join("python.exe");
        if candidate.is_file() {
            return Some(candidate);
        }
        cursor = directory.parent();
    }
    None
}
