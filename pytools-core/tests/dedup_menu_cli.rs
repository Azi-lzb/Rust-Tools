use anyhow::{Context, Result};
use excel_editor::{
    BackendCapability, CapabilityEvidence, CapabilityStatus, EditOperation, EngineId, ExcelEditPlan,
};
use excel_reader::read_workbook;
use pytools_core::dedup_ops::AppendTargetPlan;
use serde::Deserialize;
use serde_json::Value;
use std::{
    fs,
    io::Write,
    path::{Path, PathBuf},
    process::{Command, Output, Stdio},
    sync::atomic::{AtomicU64, Ordering},
    time::{SystemTime, UNIX_EPOCH},
};

static NEXT_TEST_DIRECTORY_ID: AtomicU64 = AtomicU64::new(0);

struct TestDirectory(PathBuf);

impl TestDirectory {
    fn new() -> Result<Self> {
        let nonce = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .context("system clock before Unix epoch")?
            .as_nanos();
        let serial = NEXT_TEST_DIRECTORY_ID.fetch_add(1, Ordering::Relaxed);
        let path = std::env::temp_dir().join(format!(
            "pytools-dedup-menu-{}-{nonce}-{serial}",
            std::process::id()
        ));
        fs::create_dir_all(&path)?;
        Ok(Self(path))
    }

    fn path(&self) -> &Path {
        &self.0
    }
}

impl Drop for TestDirectory {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}

#[test]
fn interactive_dedup_menu_routes_four_v2_actions_without_committing_edits() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_pure_data_duplicate_source(&source)?;
    let source_before = fs::read(&source)?;

    let menu = run_menu(&config, "2\n0\n0\n")?;
    assert!(menu.status.success());
    let menu_text = String::from_utf8_lossy(&menu.stdout);
    assert!(menu_text.contains("按配置检查重复"));
    assert!(!menu_text.contains("按批注"));

    let source_dump = read_workbook(&source)?;
    let config_check = run_menu(&config, "2\n1\n3\n0\n")?;
    assert!(config_check.status.success());
    let config_check_stdout = String::from_utf8_lossy(&config_check.stdout);
    assert!(
        config_check_stdout.contains("执行完成，发现业务异常"),
        "{config_check_stdout}"
    );
    assert!(
        config_check_stdout.contains("标记重复行数：1"),
        "{config_check_stdout}"
    );
    assert!(
        config_check_stdout.contains("已修改：1 个工作簿"),
        "{config_check_stdout}"
    );
    assert!(
        !config_check_stdout.contains("\"execution\""),
        "menu must not print JSON"
    );
    // 标记直接写入源工作簿：值不变、重复行整行标红、数字格式保留。
    let checked = read_workbook(&source)?;
    assert_eq!(checked.sheets.len(), 1);
    assert_eq!(checked.sheets[0].name, "Commented");
    assert_eq!(checked.sheets[0].values, source_dump.sheets[0].values);
    for address in ["A3", "B3", "C3"] {
        assert!(
            cell_fill(&source, address)?.is_some_and(|color| color.ends_with("FF0000")),
            "duplicate row cell {address} should have red fill in the source"
        );
    }
    assert_eq!(
        cell_number_format(&source, "B2")?.as_deref(),
        Some("000000")
    );
    assert_eq!(
        cell_number_format(&source, "B3")?.as_deref(),
        Some("000000")
    );
    assert!(cell_fill(&source, "A2")?.is_none());
    assert!(cell_fill(&source, "D3")?.is_none());
    assert_ne!(
        fs::read(&source)?,
        source_before,
        "in-place marking must modify the source workbook"
    );

    let config_delete = run_menu(&config, "2\n2\n3\n0\n")?;
    assert!(config_delete.status.success());
    let delete_stdout = String::from_utf8_lossy(&config_delete.stdout);
    assert!(delete_stdout.contains("执行成功"), "{delete_stdout}");
    assert!(delete_stdout.contains("删除重复行数：1"), "{delete_stdout}");
    assert!(delete_stdout.contains("ok row=2 dedup_deleted=1"), "{delete_stdout}");
    assert!(
        delete_stdout.contains("已修改：1 个工作簿"),
        "{delete_stdout}"
    );
    assert!(
        !delete_stdout.contains("\"execution\""),
        "menu must not print JSON"
    );
    // 就地删除：源工作簿被直接修改，重复行移除、保留行上移。
    let deleted = read_workbook(&source)?;
    assert_eq!(deleted.sheets.len(), 1);
    assert_eq!(deleted.sheets[0].name, "Commented");
    assert_eq!(
        deleted.sheets[0].values.len(),
        source_dump.sheets[0].values.len() - 3
    );
    for address in ["A1", "B1", "C1", "A2", "B2", "C2"] {
        assert_eq!(
            deleted.sheets[0].values.get(address),
            source_dump.sheets[0].values.get(address),
            "nonduplicate row cell {address} should be preserved"
        );
    }
    for (after_address, before_address) in [("A3", "A4"), ("B3", "B4"), ("C3", "C4")] {
        assert_eq!(
            deleted.sheets[0].values.get(after_address),
            source_dump.sheets[0].values.get(before_address),
            "surviving rows should shift upward after in-place deletion"
        );
    }
    assert_eq!(
        cell_number_format(&source, "B2")?.as_deref(),
        Some("000000")
    );
    assert!(!deleted.sheets[0].values.contains_key("A4"));
    // 不再产生副本目录或临时文件。
    let parent = source.parent().context("source parent missing")?;
    assert!(!fs::read_dir(parent)?
        .filter_map(|entry| entry.ok())
        .any(|entry| {
            entry
                .file_name()
                .to_string_lossy()
                .contains(".pytools-dedup-")
        }));

    // 菜单不再打印 JSON；追加/预校验的机器可读结果通过 CLI 子命令验证。
    let append_output_dir = root.path().join("append-out");
    let append_plan = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .args(["--output-dir"])
        .arg(&append_output_dir)
        .output()?;
    assert!(
        append_plan.status.success(),
        "append plan failed: {}",
        String::from_utf8_lossy(&append_plan.stderr)
    );
    let append_json = output_json(&append_plan)?;
    assert_eq!(append_json[0]["target_existed"], false);
    let append_plan_file = PathBuf::from(
        append_json[0]["plan_file"]
            .as_str()
            .context("append plan path missing")?,
    );
    assert!(append_plan_file.is_file());
    assert!(!target.exists());

    let precheck = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-precheck", "--config"])
        .arg(&config)
        .output()?;
    assert!(precheck.status.success());
    let precheck_json = output_json(&precheck)?;
    assert_eq!(precheck_json["fail"], 0);
    assert_eq!(precheck_json["ok"], 1);

    // 2-1/2-2 已改为就地修改：源工作簿应被标记/删除改写，
    // 而配置与目标工作簿保持不变。
    assert_ne!(
        fs::read(&source)?,
        source_before,
        "in-place dedup must modify the source workbook"
    );
    let log_dir = root.path().join("logs");
    // user 视图同样保存统一运行记录：2-1 与 2-2 各一条（另有 run-events 事件日志目录）。
    let entries = fs::read_dir(&log_dir)?
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.file_name().to_string_lossy().into_owned())
        .collect::<Vec<_>>();
    assert_eq!(
        entries
            .iter()
            .filter(|name| name.starts_with("2-1_") && name.ends_with(".run.json"))
            .count(),
        1
    );
    assert_eq!(
        entries
            .iter()
            .filter(|name| name.starts_with("2-2_") && name.ends_with(".run.json"))
            .count(),
        1
    );
    assert!(entries.iter().any(|name| name == "run-events"));
    Ok(())
}

#[test]
fn zero_duplicate_scan_is_reported_as_info_without_false_warning() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    create_unique_data_source(&source)?;
    let source_before = fs::read(&source)?;

    for (selection, operation) in [("1", "检查"), ("2", "删除")] {
        let output = run_menu(&config, &format!("2\n{selection}\n1\n0\n"))?;
        assert!(output.status.success());
        let stdout = String::from_utf8_lossy(&output.stdout);
        assert!(
            stdout.contains("未发现重复数据，源工作簿未修改"),
            "{operation} with zero duplicates should report a successful no-op: {stdout}"
        );
        assert!(
            !stdout.contains("未找到对应的重复检查结果"),
            "{operation} with zero duplicates must not emit a misleading missing-result warning: {stdout}"
        );
        assert!(
            !stdout.contains("[WARN] 配置结果"),
            "{operation} with zero duplicates must not be classified as a warning: {stdout}"
        );
    }

    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn configured_duplicate_check_marks_formula_workbook_in_place() -> Result<()> {
    // 2026-10-28 起 2-1 直接在源工作簿上标红标记重复行，不再拒绝公式工作簿。
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    create_duplicate_source_with_formula(&source)?;
    let source_before = fs::read(&source)?;

    let output = run_menu(&config, "2\n1\n3\n0\n")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(
        stdout.contains("执行完成，发现业务异常") && stdout.contains("标记重复行数：1"),
        "{stdout}"
    );
    assert!(
        !stdout.contains("\"execution\""),
        "menu must not print JSON"
    );
    assert_ne!(
        fs::read(&source)?,
        source_before,
        "in-place marking must modify the source workbook"
    );
    Ok(())
}

#[cfg(windows)]
#[test]
fn aspose_rust_mark_runs_without_external_worker() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    create_duplicate_source_with_formula(&source)?;
    let mut command = Command::new(env!("CARGO_BIN_EXE_RustTools"));
    command.env("RUSTTOOLS_ASPOSE_RUST_WORKBOOK_WORKER_EXE", &source)
        .env("PYTOOLS_OPENPYXL_PYTHON", root.path().join("missing-python.exe"));
    let output = run_menu_command(command, &config, "2\n1\n2\n0\n", "developer")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("标记重复行数：1"), "{stdout}");
    assert_eq!(cell_fill(&source, "C3")?.as_deref(), Some("FFFF0000"));
    Ok(())
}

#[cfg(windows)]
#[test]
fn aspose_rust_mark_preserves_formulas_and_cached_values() -> Result<()> {
    let root = TestDirectory::new()?;
    let folder = root.path().join("含 空格");
    fs::create_dir(&folder)?;
    let config = create_dedup_config(&folder)?;
    let source = folder.join("source.xlsx");
    create_duplicate_source_with_formula(&source)?;
    let original = read_workbook(&source)?;
    for route in ["1", "2"] {
        create_duplicate_source_with_formula(&source)?;
        let output = run_menu_with_view(&config, &format!("2\n1\n{route}\n0\n"), "developer")?;
        assert!(output.status.success());
        let stdout = String::from_utf8_lossy(&output.stdout);
        assert!(stdout.contains("技术路径 ASPOSE RUST"), "{stdout}");
        assert!(!stdout.contains("切换 Openpyxl"), "{stdout}");
        assert!(stdout.contains("标记重复行数：1"), "{stdout}");
        assert!(stdout.contains("已修改：1 个工作簿"), "{stdout}");
        let saved = read_workbook(&source)?;
        assert_eq!(original.sheets[0].formulas, saved.sheets[0].formulas);
        assert_eq!(original.sheets[0].values, saved.sheets[0].values);
        assert!(saved.sheets[0].formulas.contains_key("C3"));
        assert!(saved.sheets[0].values.contains_key("C3"));
        for address in ["A3", "B3", "C3"] {
            assert_eq!(cell_fill(&source, address)?.as_deref(), Some("FFFF0000"));
        }
        assert!(cell_fill(&source, "A2")?.is_none());
    }
    Ok(())
}

#[cfg(windows)]
#[test]
fn aspose_rust_mark_leaves_protected_workbook_unchanged() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Commented")?;
    sheet.write_string(0, 0, "ID")?;
    sheet.write_string(0, 1, "名称")?;
    for row in 1..3 {
        sheet.write_string(row, 0, "A")?;
        sheet.write_string(row, 1, "重复")?;
    }
    sheet.protect();
    workbook.save(&source)?;
    let original = fs::read(&source)?;
    let output = run_menu_with_view(&config, "2\n1\n2\n0\n", "developer")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("ASPOSE RUST"), "{stdout}");
    assert!(
        stdout.contains("UNSUPPORTED") && stdout.contains("执行失败"),
        "{stdout}"
    );
    assert_eq!(fs::read(&source)?, original);
    Ok(())
}

#[test]
fn configured_duplicate_check_marks_comment_workbook_in_place() -> Result<()> {
    // 带批注的工作簿同样就地标记；检查本身不删除批注或内容。
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    create_duplicate_source(&source)?;
    let source_before = fs::read(&source)?;

    let output = run_menu(&config, "2\n1\n3\n0\n")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(
        stdout.contains("执行完成，发现业务异常") && stdout.contains("标记重复行数：1"),
        "{stdout}"
    );
    assert_ne!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn configured_duplicate_delete_keeps_surviving_formulas() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    create_duplicate_source_with_formula(&source)?;
    let config_before = fs::read(&config)?;

    let output = run_menu(&config, "2\n2\n3\n0\n")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("删除重复行数：1"), "{stdout}");
    assert!(!stdout.contains("执行失败"), "{stdout}");
    assert!(
        !stdout.contains("\"execution\""),
        "menu must not print JSON"
    );
    let updated = read_workbook(&source)?;
    let sheet = updated
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Commented")
        .context("dedup result worksheet missing")?;
    assert_eq!(sheet.values["A3"]["value"], "B");
    assert_eq!(sheet.formulas["C2"].trim_start_matches('='), "5+5");
    assert_eq!(sheet.formulas["C3"].trim_start_matches('='), "15+15");
    assert!(!sheet.formulas.contains_key("C4"));
    assert_eq!(fs::read(&config)?, config_before);
    Ok(())
}

#[cfg(windows)]
#[test]
fn linked_engine_deletes_duplicate_rows_via_menu() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    create_pure_data_duplicate_source(&source)?;
    let original = read_workbook(&source)?;
    let output = run_menu_with_view(&config, "2\n2\n2\n0\n", "developer")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("技术路径 ASPOSE RUST"), "{stdout}");
    assert!(stdout.contains("删除重复行数：1"), "{stdout}");
    let saved = read_workbook(&source)?;
    assert_eq!(saved.sheets[0].values.get("C3"), original.sheets[0].values.get("C4"));
    assert!(!saved.sheets[0].values.contains_key("A4"));
    assert_eq!(cell_number_format(&source, "B2")?.as_deref(), Some("000000"));
    Ok(())
}

fn cell_fill(path: &Path, address: &str) -> Result<Option<String>> {
    let workbook = excel_editor::open_xlsx(path)?;
    let sheet = workbook
        .sheet_by_name("Commented")
        .context("duplicate check worksheet missing")?;
    Ok(sheet
        .cell(address)
        .and_then(|cell| cell.style().fill())
        .and_then(|fill| fill.pattern_fill())
        .and_then(|fill| fill.foreground_color())
        .map(|color| color.argb_str().to_ascii_uppercase()))
}

fn cell_number_format(path: &Path, address: &str) -> Result<Option<String>> {
    let workbook = excel_editor::open_xlsx(path)?;
    let sheet = workbook
        .sheet_by_name("Commented")
        .context("duplicate result worksheet missing")?;
    Ok(sheet
        .cell(address)
        .and_then(|cell| cell.style().number_format())
        .map(|format| format.format_code().to_owned()))
}

#[test]
fn interactive_dedup_append_directly_creates_a_new_target() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_reviewed_intermediate(&source)?;
    let source_before = fs::read(&source)?;

    let menu_input = "2\n3\n3\n0\n";
    let output = run_menu_with_view(&config, &menu_input, "developer")?;
    assert!(
        output.status.success(),
        "direct append failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(!stdout.contains("选择已人工检查的时序宽表中间工作簿"));
    assert!(!stdout.contains("确认提交上述追加"));
    let report = output_json(&output)?;
    assert_eq!(report[0]["status"], "succeeded");
    assert_eq!(report[0]["execution"], "committed");
    assert_eq!(report[0]["target_existed"], false);
    assert_eq!(report[0]["appended_rows"], 2);
    assert_eq!(report[0]["duplicate_rows_filtered"], 1);
    assert_eq!(
        report[0]["execution_result"]["target_commit"]["operation"],
        "created"
    );
    assert!(target.is_file());
    let candidate = PathBuf::from(
        report[0]["candidate"]
            .as_str()
            .context("append candidate path missing")?,
    );
    assert!(candidate.is_file());
    assert_eq!(fs::read(&target)?, fs::read(&candidate)?);
    let appended = read_workbook(&target)?;
    let appended_sheet = appended
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Append")
        .context("append target worksheet missing")?;
    assert_eq!(appended_sheet.values["B2"]["value"], "checked-1");
    assert_eq!(appended_sheet.values["B3"]["value"], "checked-2");
    assert_eq!(fs::read(&source)?, source_before);

    let log_dir = root.path().join("logs");
    let entries = fs::read_dir(&log_dir)?
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.file_name().to_string_lossy().into_owned())
        .collect::<Vec<_>>();
    // 统一运行记录（2-3_*.run.json）与专用去重历史（pytools-dedup-config_append-*.json）并存。
    assert_eq!(
        entries
            .iter()
            .filter(|name| name.starts_with("2-3_") && name.ends_with(".run.json"))
            .count(),
        1
    );
    let histories = fs::read_dir(&log_dir)?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .filter(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("pytools-dedup-") && name.ends_with(".json"))
        })
        .collect::<Vec<_>>();
    assert_eq!(histories.len(), 1);
    let history_text = fs::read_to_string(&histories[0])?;
    let history: Value = serde_json::from_str(&history_text)?;
    assert_eq!(history["feature_id"], "PT-2-5");
    assert_eq!(history["status"], "succeeded");
    assert_eq!(history["excel_writer_invoked"], true);
    assert_eq!(history["excel_modifier_invoked"], false);
    assert_eq!(history["plan_only"], false);
    assert_eq!(history["metrics"]["committed_appended_rows"], 2);
    assert!(history["actual_engines"]
        .as_array()
        .is_some_and(|engines| engines.iter().any(|engine| engine == "rust_xlsxwriter")));
    assert!(history["stages"].as_array().is_some_and(|stages| stages
        .iter()
        .any(|stage| stage["name"] == "new_workbook_write_and_reopen")));
    assert!(!history_text.contains("source.xlsx"));
    assert!(!history_text.contains(&root.path().to_string_lossy().to_string()));
    Ok(())
}

#[test]
fn interactive_dedup_append_repeated_run_filters_existing_target_rows() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_reviewed_intermediate(&source)?;
    let source_before = fs::read(&source)?;

    let first = run_menu(&config, "2\n3\n3\n0\n")?;
    assert!(first.status.success());
    let first_stdout = String::from_utf8_lossy(&first.stdout);
    assert!(!first_stdout.contains("确认提交上述追加"));
    assert!(!first_stdout.contains("计划已生成，目标未修改"));
    assert!(
        first_stdout.contains("写入目标数：1")
            && first_stdout.contains("追加行数：2")
            && first_stdout.contains("过滤重复行数：1"),
        "{first_stdout}"
    );
    let target_after_first = fs::read(&target)?;

    let second = run_menu(&config, "2\n3\n3\n0\n")?;
    assert!(second.status.success());
    let second_stdout = String::from_utf8_lossy(&second.stdout);
    assert!(!second_stdout.contains("确认提交上述追加"));
    // 全部命中既有目标行：汇总只保留过滤行数，逐行结果明确给出零追加。
    // 目标工作簿也必须保持字节不变。
    assert!(second_stdout.contains("过滤重复行数：3"), "{second_stdout}");
    assert!(
        second_stdout.contains("ok row=2 appended=0 dedup_filtered=3"),
        "{second_stdout}"
    );
    assert!(
        second_stdout.contains("去重追加总计 任务成功=1 跳过=0 失败=0 追加=0 去重过滤=3 耗时="),
        "{second_stdout}"
    );
    assert_eq!(fs::read(&target)?, target_after_first);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn append_batches_source_sheets_without_changing_first_match_order() -> Result<()> {
    let root = TestDirectory::new()?;
    let source = root.path().join("source.xlsx");
    let other = root.path().join("other.xlsx");
    let target = root.path().join("target.xlsx");
    for (path, sheets) in [
        (&source, vec![("First", vec![("A", 10)]), ("Last", vec![("Z", 99), ("M", 30)])]),
        (&other, vec![("Other", vec![("Z", 20)])]),
    ] {
        let mut book = rust_xlsxwriter::Workbook::new();
        for (name, rows) in sheets {
            let sheet = book.add_worksheet();
            sheet.set_name(name)?.write_string(0, 0, "ID")?.write_string(0, 1, "Amount")?;
            for (index, (key, amount)) in rows.into_iter().enumerate() {
                sheet.write_string(index as u32 + 1, 0, key)?.write_number(index as u32 + 1, 1, amount as f64)?;
            }
        }
        book.save(path)?;
    }
    let tasks = [(&source, "First"), (&other, "Other"), (&source, "Missing"), (&source, "Last")]
        .into_iter().enumerate().map(|(index, (path, name))| pytools_core::config::DedupTask {
            config_sheet_name: "Dedup".into(), row_no: index + 2, enabled: true,
            task_name: name.into(), source_wb: Some(path.clone()), source_ws: name.into(),
            key_cols: vec![1], target_wb: Some(target.clone()), target_ws: "Result".into(),
            write_mode: "append".into(),
        }).collect::<Vec<_>>();
    let plans = pytools_core::dedup_ops::build_append_by_config_plans(&tasks, root.path())?;
    let plan = &plans[0];
    assert_eq!((plan.appended_rows, plan.duplicate_rows_filtered, plan.task_skipped), (3, 1, 1));
    let saved = pytools_core::dedup_ops::write_new_append_candidate(plan)?;
    let output = excel_reader::read_workbook(saved)?;
    let results = &output.sheets[0].values;
    assert_eq!(results["A2"]["value"], "A");
    assert_eq!(results["A3"]["value"], "Z");
    assert_eq!(results["B3"]["value"], 20.0);
    assert_eq!(results["A4"]["value"], "M");
    Ok(())
}

#[test]
fn interactive_dedup_append_reports_each_config_row_once_for_a_shared_target() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_append_menu_config(
        root.path(),
        "fail_fast",
        &[
            ("首条规则", "source.xlsx", "target.xlsx"),
            ("另一来源", "other.xlsx", "target.xlsx"),
            ("重复配置", "source.xlsx", "target.xlsx"),
        ],
    )?;
    let source = root.path().join("source.xlsx");
    create_duplicate_source(&source)?;
    fs::copy(&source, root.path().join("other.xlsx"))?;
    create_initial_target(&root.path().join("target.xlsx"))?;
    let output = run_menu(&config, "2\n3\n3\n0\n")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    for expected in [
        "ok row=2 appended=1 dedup_filtered=2",
        "ok row=3 appended=0 dedup_filtered=3",
        "merged row=4",
        "重复配置，已并入第 2 行",
        "追加行数：1",
        "过滤重复行数：5",
        "去重追加总计 任务成功=2 跳过=1 失败=0 追加=1 去重过滤=5 耗时=",
    ] {
        assert!(stdout.contains(expected), "{stdout}");
    }
    assert_eq!(stdout.matches("去重追加总计").count(), 1);
    assert!(stdout.find("merged row=4") < stdout.find("去重追加总计"));
    let history = menu_history_json(root.path(), "2-3_")?;
    assert_eq!(
        history["task_stats"],
        serde_json::json!({"succeeded": 2, "skipped": 1, "failed": 0})
    );
    assert_eq!(history["business_metrics"]["追加行数"], 1);
    assert_eq!(history["business_metrics"]["过滤重复行数"], 5);
    let events = read_2_3_events(root.path())?;
    assert!(events.iter().any(|event| {
        event["config_row"] == 2
            && event["details"]["committed_appended_rows"] == 1
            && event["details"]["duplicate_rows_filtered"] == 2
            && event["details"]["planning_elapsed_ms"].is_number()
    }));
    assert!(events
        .iter()
        .any(|event| { event["config_row"] == 4 && event["details"]["status"] == "merged" }));
    Ok(())
}

#[test]
fn interactive_dedup_append_directly_updates_existing_target_without_capability() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    create_initial_target(&target)?;
    let source_before = fs::read(&source)?;
    let target_before = fs::read(&target)?;

    let menu_input = "2\n3\n3\n0\n";
    let mut command = Command::new(env!("CARGO_BIN_EXE_RustTools"));
    command.env(pytools_core::excel_edit_router::ROUTE_ENV, "rustnative");
    let output = run_menu_command(command, &config, menu_input, "developer")?;
    assert!(
        output.status.success(),
        "direct append failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("PT-2 完成"), "{stdout}");
    assert!(!stdout.contains("确认提交上述追加"));
    let report = output_json(&output)?;
    assert_eq!(report[0]["target_existed"], true);
    assert_eq!(report[0]["status"], "succeeded");
    assert_eq!(report[0]["execution"], "committed");
    assert_eq!(report[0]["appended_rows"], 1);
    assert_eq!(report[0]["duplicate_rows_filtered"], 2);
    assert_eq!(report[0]["execution_result"]["route"], "direct_append");
    assert_eq!(report[0]["execution_result"]["engine"], "openpyxl_worker");
    assert_eq!(
        report[0]["execution_result"]["target_commit"]["operation"],
        "replaced"
    );
    assert_ne!(fs::read(&target)?, target_before);
    assert_eq!(fs::read(&source)?, source_before);
    let appended = read_workbook(&target)?;
    let sheet = appended
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Append")
        .context("append target worksheet missing")?;
    assert_eq!(sheet.values["B2"]["value"], "A");
    assert_eq!(sheet.values["C2"]["value"], 99.0);
    assert_eq!(sheet.values["B3"]["value"], "B");
    assert_eq!(sheet.values["C3"]["value"], 30.0);
    let history_path = fs::read_dir(root.path().join("logs"))?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("pytools-dedup-config_append-"))
        })
        .context("append history missing")?;
    let history: Value = serde_json::from_slice(&fs::read(history_path)?)?;
    assert_eq!(history["status"], "succeeded");
    assert_eq!(history["plan_only"], false);
    assert_eq!(history["excel_modifier_invoked"], false);
    assert_eq!(history["metrics"]["committed_appended_rows"], 1);
    assert!(read_2_3_events(root.path())?.iter().any(|event| {
        event["event_name"] == "engine_operation"
            && event["file_name"] == "target.xlsx"
            && event["engine"] == "openpyxl_worker"
            && event["status"] == "成功"
    }));
    Ok(())
}

#[test]
#[cfg(windows)]
fn interactive_dedup_append_auto_uses_linked_engine_without_worker_or_python() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    create_initial_target(&target)?;
    let source_before = fs::read(&source)?;

    let mut command = Command::new(env!("CARGO_BIN_EXE_RustTools"));
    command.env("RUSTTOOLS_ASPOSE_RUST_WORKBOOK_WORKER_EXE", &source)
        .env("PYTOOLS_OPENPYXL_PYTHON", root.path().join("missing-python.exe"));
    let output = run_menu_command(command, &config, "2\n3\n1\n0\n", "developer")?;
    let report = output_json(&output)?;
    assert!(output.status.success());
    assert_eq!(report[0]["status"], "succeeded", "{report}");
    assert_eq!(report[0]["execution_result"]["engine"], "aspose_rust");
    assert_eq!(report[0]["appended_rows"], 1);
    assert_eq!(fs::read(&source)?, source_before);
    let book = read_workbook(&target)?;
    assert_eq!(book.sheets[0].values["C3"]["value"], 30.0);
    Ok(())
}

#[cfg(windows)]
#[test]
fn dedup_append_auto_keeps_conditional_formatting_and_checks_its_sheet() -> Result<()> {
    for (rules_sheet, expected_engine) in [("Summary", "aspose_rust"), ("Append", "openpyxl_worker")] {
        let root = TestDirectory::new()?;
        let config = create_dedup_config(root.path())?;
        let source = root.path().join("source.xlsx");
        let target = root.path().join("target.xlsx");
        create_duplicate_source(&source)?;
        create_initial_target_with_conditional_format(&target, Some(rules_sheet))?;
        let before = read_workbook(&target)?;
        let rules_before = &before.sheets.iter().find(|sheet| sheet.name == rules_sheet)
            .context("test sheet missing before append")?.conditional_formatting;
        assert_eq!(rules_before.len(), 1);

        let output = run_menu_with_view(&config, "2\n3\n1\n0\n", "developer")?;
        let report = output_json(&output)?;
        assert!(output.status.success());
        assert_eq!(report[0]["status"], "succeeded", "{report}");
        assert_eq!(report[0]["execution_result"]["engine"], expected_engine);
        assert_eq!(report[0]["appended_rows"], 1);
        let after = read_workbook(&target)?;
        let rules_after = &after.sheets.iter().find(|sheet| sheet.name == rules_sheet)
            .context("test sheet missing after append")?.conditional_formatting;
        assert_eq!(rules_after, rules_before);
    }
    Ok(())
}

#[cfg(windows)]
#[test]
fn linked_engine_appends_to_existing_target_via_menu() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    create_initial_target(&target)?;
    let input_before = fs::read(&source)?;
    let output = run_menu_with_view(&config, "2\n3\n2\n0\n", "developer")?;
    let result = output_json(&output)?;
    assert!(output.status.success());
    assert_eq!(result[0]["status"], "succeeded", "{result}");
    assert_eq!(result[0]["appended_rows"], 1);
    assert_eq!(fs::read(&source)?, input_before);
    let saved = read_workbook(&target)?;
    assert_eq!(saved.sheets[0].values["C3"]["value"], 30.0);
    Ok(())
}

#[test]
fn interactive_dedup_append_route_menu_returns_without_writing() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    create_initial_target(&target)?;
    let original = fs::read(&target)?;

    let output = run_menu(&config, "2\n3\n0\n0\n0\n")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    for label in ["1  自动路由（ASPOSE RUST → Openpyxl）", "2  ASPOSE RUST", "3  Openpyxl"] {
        assert!(stdout.contains(label), "{stdout}");
    }
    assert_eq!(stdout.matches("------ 数据去重与追加 ------").count(), 2);
    assert_eq!(fs::read(&target)?, original);
    assert!(!root.path().join("output").exists());
    Ok(())
}

#[test]
fn interactive_dedup_append_direct_preserves_comments_merges_and_names() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    create_rich_append_target(&target, false)?;
    let source_before = fs::read(&source)?;
    let before = read_workbook(&target)?;
    let before_names = excel_reader::read_defined_names(&target)?;
    let before_comments = excel_reader::read_ooxml_comments(&target)?;

    let output = run_menu_with_view(&config, "2\n3\n3\n0\n", "developer")?;
    assert!(output.status.success());
    let report = output_json(&output)?;
    assert_eq!(report[0]["status"], "succeeded", "{report}");
    assert_eq!(report[0]["execution_result"]["route"], "direct_append");
    let after = read_workbook(&target)?;
    let before_sheet = before
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Untouched")
        .context("original untouched worksheet missing")?;
    let after_sheet = after
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Untouched")
        .context("saved untouched worksheet missing")?;
    assert_eq!(before_sheet.values, after_sheet.values);
    assert_eq!(before_sheet.merges, after_sheet.merges);
    assert_eq!(before_sheet.comments, after_sheet.comments);
    let after_names = excel_reader::read_defined_names(&target)?;
    assert_eq!(before_names.len(), after_names.len());
    for (before, after) in before_names.iter().zip(&after_names) {
        assert_eq!(before.name, after.name);
        assert_eq!(before.scope, after.scope);
        assert_eq!(before.parse_status, after.parse_status);
        assert_eq!(before.areas, after.areas);
    }
    assert_eq!(before_comments, excel_reader::read_ooxml_comments(&target)?);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn interactive_dedup_append_preserves_formula_cache_and_rich_features() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    create_rich_append_target(&target, true)?;
    let source_before = fs::read(&source)?;
    let target_before = fs::read(&target)?;
    let before = read_workbook(&target)?;

    let output = run_menu_with_view(&config, "2\n3\n3\n0\n", "developer")?;
    assert!(output.status.success());
    let report = output_json(&output)?;
    assert_eq!(report[0]["status"], "succeeded", "{report}");
    assert_eq!(report[0]["appended_rows"], 1);
    assert_eq!(report[0]["duplicate_rows_filtered"], 2);
    assert_ne!(fs::read(&target)?, target_before);
    let workbook = read_workbook(&target)?;
    let untouched = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Untouched")
        .context("saved untouched worksheet missing")?;
    let untouched_before = before
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Untouched")
        .context("original untouched worksheet missing")?;
    assert_eq!(
        untouched.formulas.get("A2").map(String::as_str),
        Some("1+1")
    );
    assert_eq!(untouched.comments, untouched_before.comments);
    assert_eq!(untouched.merges, untouched_before.merges);
    assert_eq!(fs::read(&source)?, source_before);
    let target_after_append = fs::read(&target)?;
    let repeat = run_menu_with_view(&config, "2\n3\n3\n0\n", "developer")?;
    assert!(repeat.status.success());
    let repeated_report = output_json(&repeat)?;
    assert_eq!(repeated_report[0]["execution"], "no_changes");
    assert_eq!(repeated_report[0]["appended_rows"], 0);
    assert_eq!(repeated_report[0]["duplicate_rows_filtered"], 3);
    assert!(repeated_report[0]["execution_result"].is_null());
    assert_eq!(fs::read(&target)?, target_after_append);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn interactive_dedup_append_direct_copies_source_formula_and_summarizes() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source_with_formula(&source)?;
    create_initial_target(&target)?;
    let source_before = fs::read(&source)?;

    let output = run_menu(&config, "2\n3\n3\n0\n")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(!stdout.contains("确认提交上述追加"));
    assert!(
        stdout.contains("写入目标数：1")
            && stdout.contains("追加行数：1")
            && stdout.contains("过滤重复行数：2"),
        "{stdout}"
    );
    let saved = read_workbook(&target)?;
    let sheet = saved
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Append")
        .context("append target worksheet missing")?;
    assert_eq!(sheet.values["B2"]["value"], "A");
    assert_eq!(sheet.values["C2"]["value"], 99.0);
    assert_eq!(sheet.values["B3"]["value"], "B");
    assert_eq!(sheet.formulas["C3"].trim_start_matches('='), "15+15");
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn interactive_dedup_append_creates_missing_sheet_in_existing_target() -> Result<()> {
    check_append_creates_missing_sheet("3", "openpyxl_worker")
}

#[cfg(windows)]
#[test]
fn linked_append_creates_missing_sheet_in_existing_target() -> Result<()> {
    check_append_creates_missing_sheet("2", "aspose_rust")
}

fn check_append_creates_missing_sheet(route: &str, engine: &str) -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source_with_formula(&source)?;
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Existing")?;
    sheet.write_string(0, 0, "保留原表")?;
    workbook.save(&target)?;
    let source_before = fs::read(&source)?;

    let output = run_menu_with_view(&config, &format!("2\n3\n{route}\n0\n"), "developer")?;
    assert!(output.status.success());
    let report = output_json(&output)?;
    assert_eq!(report[0]["status"], "succeeded", "{report}");
    assert_eq!(report[0]["execution_result"]["engine"], engine, "{report}");
    assert_eq!(report[0]["appended_rows"], 2);
    assert_eq!(report[0]["duplicate_rows_filtered"], 1);
    let saved = read_workbook(&target)?;
    assert_eq!(
        saved
            .sheets
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect::<Vec<_>>(),
        ["Existing", "Append"]
    );
    assert_eq!(saved.sheets[0].values["A1"]["value"], "保留原表");
    assert_eq!(saved.sheets[1].values["B2"]["value"], "A");
    assert_eq!(saved.sheets[1].values["B3"]["value"], "B");
    assert_eq!(saved.sheets[1].formulas["C2"].trim_start_matches('='), "5+5");
    assert_eq!(saved.sheets[1].formulas["C3"].trim_start_matches('='), "15+15");
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn interactive_dedup_append_rejects_unknown_package_parts() -> Result<()> {
    // 语义更新：含**真实**图表部件的目标现在由 umya→openpyxl 逐级尝试并保留；
    // 但包里出现完全未知、无法确认保真的部件时，仍然拒绝改写（保护不变量）。
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    create_initial_target(&target)?;
    add_unknown_workbook_part(&target)?;
    let source_before = fs::read(&source)?;
    let target_before = fs::read(&target)?;

    let output = run_menu_with_view(
        &config,
        "2
3
1
0
",
        "developer",
    )?;
    assert!(output.status.success());
    let report = output_json(&output)?;
    assert_eq!(report[0]["status"], "failed", "{report}");
    assert!(
        report[0]["error"]
            .as_str()
            .is_some_and(|error| error.contains("无法确认的结构")),
        "unknown parts must still be refused: {report}"
    );
    let candidate = PathBuf::from(
        report[0]["candidate"]
            .as_str()
            .context("candidate path missing")?,
    );
    assert!(!candidate.exists());
    assert_eq!(fs::read(&target)?, target_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn interactive_dedup_append_continues_to_another_target_when_configured() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_append_menu_config(
        root.path(),
        "continue",
        &[
            ("异常", "source.xlsx", "a-bad.xlsx"),
            ("正常", "source.xlsx", "z-good.xlsx"),
        ],
    )?;
    let bad = root.path().join("a-bad.xlsx");
    let good = root.path().join("z-good.xlsx");
    create_initial_target(&bad)?;
    add_unknown_workbook_part(&bad)?;
    create_initial_target(&good)?;
    let bad_before = fs::read(&bad)?;
    create_duplicate_source(&root.path().join("source.xlsx"))?;
    let output = run_menu(&config, "2\n3\n3\n0\n")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(
        stdout.contains("failed row=2 appended=0")
            && stdout.contains("「异常」a-bad.xlsx / Append"),
        "{stdout}"
    );
    assert!(
        stdout.contains("ok row=3 appended=1 dedup_filtered=2")
            && stdout.contains("「正常」z-good.xlsx / Append"),
        "{stdout}"
    );
    assert!(
        stdout.contains("去重追加总计 任务成功=1 跳过=0 失败=1 追加=1 去重过滤=2 耗时="),
        "{stdout}"
    );
    assert_eq!(fs::read(&bad)?, bad_before);
    assert_eq!(read_workbook(&good)?.sheets[0].values["B3"]["value"], "B");
    Ok(())
}

#[test]
fn interactive_dedup_append_reports_save_failure_when_worker_did_not_time_out() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    create_initial_target(&target)?;
    let source_before = fs::read(&source)?;
    let target_before = fs::read(&target)?;
    let worker = root.path().join("save_failure.py");
    fs::write(
        &worker,
        r#"
import json
from pathlib import Path
import sys

if "--version" in sys.argv:
    print("pytools-openpyxl-worker protocol=1")
    print("openpyxl=3.1.5")
    sys.exit(0)

request = Path(sys.argv[sys.argv.index("--request") + 1])
response = Path(sys.argv[sys.argv.index("--response") + 1])
response.write_text(json.dumps({
    "schema_version": 1,
    "request_id": json.loads(request.read_text(encoding="utf-8"))["request_id"],
    "status": "failed",
    "error": {"kind": "save_failed", "message": "[Errno 28] No space left on device"},
}), encoding="utf-8")
sys.exit(1)
"#,
    )?;
    let python = excel_editor::OpenpyxlWorkerConfig::resolve_runtime(
        &std::env::current_exe()?,
        "pytools",
    )?
    .python_executable;
    let mut child = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["menu", "--config"])
        .arg(config)
        .env("PYTOOLS_EXCEL_EDIT_ROUTE", "openpyxl")
        .env("PYTOOLS_OPENPYXL_PYTHON", python)
        .env("PYTOOLS_OPENPYXL_WORKER", worker)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()?;
    child
        .stdin
        .take()
        .context("missing menu stdin")?
        .write_all(b"2\n3\n3\n0\n")?;
    let output = child.wait_with_output()?;
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(output.status.success(), "{stdout}");
    assert!(
        stdout.contains("保存候选文件时磁盘空间不足，结果未提交"),
        "{stdout}"
    );
    assert!(!stdout.contains("写入超时"), "{stdout}");
    let summary_path = fs::read_dir(root.path().join("logs"))?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("2-3_") && name.ends_with(".run.json"))
        })
        .context("missing 2-3 run summary")?;
    let summary: Value = serde_json::from_slice(&fs::read(summary_path)?)?;
    assert_eq!(summary["error_summary"]["stage"], "direct_append_candidate");
    assert!(summary["error_summary"]["message"]
        .as_str()
        .is_some_and(|message| message.contains("超时=否") && message.contains("No space left")));
    assert_eq!(fs::read(target)?, target_before);
    assert_eq!(fs::read(source)?, source_before);
    Ok(())
}

fn add_unknown_workbook_part(target: &Path) -> Result<()> {
    let file = fs::OpenOptions::new().read(true).write(true).open(target)?;
    let mut archive = zip::ZipWriter::new_append(file)?;
    archive.start_file(
        "xl/totally-unknown-feature/thing.xml",
        zip::write::SimpleFileOptions::default(),
    )?;
    archive.write_all(b"<unknown/>")?;
    archive.finish()?;
    Ok(())
}

#[test]
fn interactive_dedup_append_accepts_pytools_header_spacing_and_extra_target_columns() -> Result<()>
{
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    create_duplicate_source(&source)?;
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Append")?;
    sheet.write_string(0, 0, " 源数据")?;
    sheet.write_string(0, 1, "ID")?;
    sheet.write_string(0, 2, "Value")?;
    sheet.write_string(0, 3, "目标备注")?;
    sheet.write_string(1, 0, "existing")?;
    sheet.write_string(1, 3, "保留备注")?;
    workbook.save(&target)?;
    let source_before = fs::read(&source)?;
    let menu_input = "2\n3\n3\n0\n";
    let output = run_menu(&config, menu_input)?;
    assert!(
        output.status.success(),
        "compatible headers should allow an append: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(
        stdout.contains("「DedupMenu」target.xlsx / Append"),
        "{stdout}"
    );
    assert!(
        stdout.contains("prepare_elapsed=") && stdout.contains("总耗时="),
        "{stdout}"
    );
    let locate = |line| stdout.find(line).with_context(|| format!("缺少 {line}：{stdout}"));
    let reading = locate("读取 config_enabled=1")?;
    let technology = locate("技术路径 ")?;
    let result = locate("结果 总耗时=")?;
    let row = locate("ok row=2 appended=2 dedup_filtered=1")?;
    assert!(reading < technology && technology < result && result < row, "{stdout}");
    let saved = read_workbook(&target)?;
    let values = &saved.sheets[0].values;
    assert_eq!(values["A1"]["value"], " 源数据");
    assert_eq!(values["D1"]["value"], "目标备注");
    assert_eq!(values["D2"]["value"], "保留备注");
    assert_eq!(values["B3"]["value"], "A");
    assert_eq!(values["B4"]["value"], "B");
    assert!(!values.contains_key("D3"));
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn interactive_dedup_append_commits_existing_target_with_matching_capability() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    let capability_path = root.path().join("test-capability.json");
    create_duplicate_source(&source)?;
    create_initial_target(&target)?;
    let source_before = fs::read(&source)?;
    let target_before = fs::read(&target)?;

    let planned = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(&config)
        .output()
        .context("plan existing-target append for its synthetic capability")?;
    assert!(
        planned.status.success(),
        "planning failed: {}",
        String::from_utf8_lossy(&planned.stderr)
    );
    let plan_report: Value = serde_json::from_slice(&planned.stdout)?;
    let plan_path = PathBuf::from(
        plan_report[0]["plan_file"]
            .as_str()
            .context("append plan path missing")?,
    );
    let plan: AppendTargetPlan = serde_json::from_slice(&fs::read(plan_path)?)?;
    let edit_plan = plan.edit_plan.as_ref().context("edit plan missing")?;
    fs::write(
        &capability_path,
        serde_json::to_vec_pretty(&capability_for(edit_plan))?,
    )?;

    let menu_input = "2\n3\n3\n0\n";
    let output = run_menu_with_capability(
        &config,
        menu_input,
        &capability_path,
        "synthetic-pt-2-5-menu-test",
    )?;
    assert!(
        output.status.success(),
        "direct existing-target append failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(!String::from_utf8_lossy(&output.stdout).contains("确认提交上述追加"));
    let report = output_json(&output)?;
    assert_eq!(report[0]["target_existed"], true);
    assert_eq!(report[0]["status"], "succeeded");
    assert_eq!(report[0]["execution"], "committed");
    assert_eq!(report[0]["appended_rows"], 1);
    assert_eq!(report[0]["duplicate_rows_filtered"], 2);
    assert_eq!(report[0]["execution_result"]["engine"], "openpyxl_worker");
    assert_eq!(
        report[0]["execution_result"]["target_commit"]["operation"],
        "replaced"
    );
    let candidate = PathBuf::from(
        report[0]["candidate"]
            .as_str()
            .context("append candidate path missing")?,
    );
    assert!(candidate.is_file());
    assert_eq!(fs::read(&target)?, fs::read(candidate)?);
    assert_ne!(fs::read(&target)?, target_before);
    assert_eq!(fs::read(&source)?, source_before);
    let appended = read_workbook(&target)?;
    let sheet = appended
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Append")
        .context("append target worksheet missing")?;
    assert_eq!(sheet.values["B2"]["value"], "A");
    assert_eq!(sheet.values["C2"]["value"], 99.0);
    assert_eq!(sheet.values["B3"]["value"], "B");
    assert_eq!(sheet.values["C3"]["value"], 30.0);
    Ok(())
}

#[test]
fn interactive_dedup_append_uses_openpyxl_without_legacy_capability() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    let target = root.path().join("target.xlsx");
    let capability_path = root.path().join("invalid-capability.json");
    create_duplicate_source(&source)?;
    create_initial_target(&target)?;
    fs::write(&capability_path, b"{}")?;
    let source_before = fs::read(&source)?;
    let target_before = fs::read(&target)?;

    let output = run_menu_with_capability(
        &config,
        "2\n3\n3\n0\n",
        &capability_path,
        "synthetic-pt-2-5-menu-test",
    )?;
    assert!(output.status.success());
    let report = output_json(&output)?;
    assert_eq!(report[0]["status"], "succeeded");
    assert_eq!(report[0]["execution_result"]["engine"], "openpyxl_worker");
    assert!(read_2_3_events(root.path())?.iter().any(|event| {
        event["event_name"] == "engine_operation"
            && event["file_name"] == "target.xlsx"
            && event["engine"] == "openpyxl_worker"
            && event["status"] == "成功"
    }));
    assert_ne!(fs::read(&target)?, target_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn interactive_dedup_menu_reports_in_place_marking_without_json() -> Result<()> {
    // 2-1 就地标记：输出可读行，不再产出旧 PT-2 计划/JSON 输出。
    let root = TestDirectory::new()?;
    let config = create_dedup_config(root.path())?;
    let source = root.path().join("source.xlsx");
    create_pure_data_duplicate_source(&source)?;

    let developer = run_menu_with_view(&config, "2\n1\n3\n0\n", "developer")?;
    assert!(
        developer.status.success(),
        "developer menu failed: {}",
        String::from_utf8_lossy(&developer.stderr)
    );
    let stdout = String::from_utf8_lossy(&developer.stdout);
    assert!(stdout.contains("执行完成，发现业务异常"), "{stdout}");
    assert!(stdout.contains("标记重复行数：1"), "{stdout}");
    assert!(!stdout.contains("\"execution\""), "{stdout}");

    let off = run_menu_with_view(&config, "2\n1\n3\n0\n", "off")?;
    assert!(off.status.success());
    Ok(())
}

fn create_duplicate_source(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Commented")?;
    sheet.write_string(0, 0, "源数据")?;
    sheet.write_string(0, 1, "ID")?;
    sheet.write_string(0, 2, "Value")?;
    sheet.insert_note(0, 0, &rust_xlsxwriter::Note::new("本表为源数据"))?;
    sheet.insert_note(0, 1, &rust_xlsxwriter::Note::new("标识列"))?;
    for (row, id, value) in [(1, "A", 10.0), (2, "A", 20.0), (3, "B", 30.0)] {
        sheet.write_string(row, 0, id)?;
        sheet.write_string(row, 1, id)?;
        sheet.write_number(row, 2, value)?;
    }
    workbook.save(path)?;
    Ok(())
}

fn create_reviewed_intermediate(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Commented")?;
    for (column, header) in ["数据来源", "机构编号", "金额"].iter().enumerate() {
        sheet.write_string(0, column as u16, *header)?;
    }
    for (row, id, amount) in [
        (1, "checked-1", 10.0),
        (2, "checked-1", 20.0),
        (3, "checked-2", 30.0),
    ] {
        sheet.write_string(row, 0, "人工检查后的中间表")?;
        sheet.write_string(row, 1, id)?;
        sheet.write_number(row, 2, amount)?;
    }
    workbook.save(path)?;
    Ok(())
}

fn create_pure_data_duplicate_source(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Commented")?;
    sheet.write_string(0, 0, "源数据")?;
    sheet.write_string(0, 1, "ID")?;
    sheet.write_string(0, 2, "Value")?;
    let code_format = rust_xlsxwriter::Format::new().set_num_format("000000");
    for (row, id, value) in [(1, 123.0, 10.0), (2, 123.0, 20.0), (3, 456.0, 30.0)] {
        sheet.write_string(row, 0, format!("row-{row}"))?;
        sheet.write_number_with_format(row, 1, id, &code_format)?;
        sheet.write_number(row, 2, value)?;
    }
    workbook.save(path)?;
    Ok(())
}

fn create_unique_data_source(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Commented")?;
    sheet.write_string(0, 0, "源数据")?;
    sheet.write_string(0, 1, "ID")?;
    sheet.write_string(0, 2, "Value")?;
    for (row, id, value) in [(1, 123.0, 10.0), (2, 456.0, 20.0), (3, 789.0, 30.0)] {
        sheet.write_string(row, 0, format!("row-{row}"))?;
        sheet.write_number(row, 1, id)?;
        sheet.write_number(row, 2, value)?;
    }
    workbook.save(path)?;
    Ok(())
}

fn create_duplicate_source_with_formula(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Commented")?;
    sheet.write_string(0, 0, "源数据")?;
    sheet.write_string(0, 1, "ID")?;
    sheet.write_string(0, 2, "Value")?;
    for (row, id, formula, result) in [
        (1, "A", "5+5", "10"),
        (2, "A", "10+10", "20"),
        (3, "B", "15+15", "30"),
    ] {
        sheet.write_string(row, 0, id)?;
        sheet.write_string(row, 1, id)?;
        sheet.write_formula(
            row,
            2,
            rust_xlsxwriter::Formula::new(formula).set_result(result),
        )?;
    }
    workbook.save(path)?;
    Ok(())
}

fn create_initial_target(path: &Path) -> Result<()> {
    create_initial_target_with_conditional_format(path, None)
}

fn create_initial_target_with_conditional_format(path: &Path, rules_sheet: Option<&str>) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Append")?;
    sheet.write_string(0, 0, "源数据")?;
    sheet.write_string(0, 1, "ID")?;
    sheet.write_string(0, 2, "Value")?;
    sheet.write_string(1, 0, "A")?;
    sheet.write_string(1, 1, "A")?;
    sheet.write_number(1, 2, 99.0)?;
    if let Some(name) = rules_sheet {
        let sheet = if name == "Append" {
            workbook.worksheet_from_name(name)?
        } else {
            workbook.add_worksheet().set_name(name)?
        };
        let rule = rust_xlsxwriter::ConditionalFormatFormula::new().set_rule("=C2>0");
        sheet.add_conditional_format(1, 2, 10, 2, &rule)?;
    }
    workbook.save(path)?;
    Ok(())
}

fn create_rich_append_target(path: &Path, with_formula_cache: bool) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    {
        let sheet = workbook.add_worksheet();
        sheet.set_name("Append")?;
        sheet.write_string(0, 0, "源数据")?;
        sheet.write_string(0, 1, "ID")?;
        sheet.write_string(0, 2, "Value")?;
        sheet.write_string(1, 0, "A")?;
        sheet.write_string(1, 1, "A")?;
        sheet.write_number(1, 2, 99.0)?;
    }
    {
        let sheet = workbook.add_worksheet();
        sheet.set_name("Untouched")?;
        sheet.write_string(0, 0, "保留")?;
        sheet.insert_note(0, 0, &rust_xlsxwriter::Note::new("保留批注"))?;
        if with_formula_cache {
            sheet.write_formula(1, 0, rust_xlsxwriter::Formula::new("=1+1").set_result("2"))?;
        }
        sheet.merge_range(2, 0, 2, 1, "保留合并", &rust_xlsxwriter::Format::new())?;
    }
    workbook.define_name("ImportantCell", "'Untouched'!$A$1")?;
    workbook.save(path)?;
    Ok(())
}

fn capability_for(plan: &ExcelEditPlan) -> BackendCapability {
    BackendCapability {
        engine: EngineId::UmyaSpreadsheet,
        status: CapabilityStatus::Passed,
        format: plan.format,
        operations: plan.operations.iter().map(EditOperation::kind).collect(),
        supported_features: plan.workbook.features_present.clone(),
        preserved: plan.preserve.clone(),
        platform: "synthetic-pt-2-5-menu-test".to_owned(),
        evidence: Some(CapabilityEvidence {
            sample_id: "synthetic-pt-2-5-existing-target".to_owned(),
            report_path: "pytools-core/tests/dedup_menu_cli.rs".to_owned(),
            adapter_version: "umya-spreadsheet-3.1.1".to_owned(),
            engine_version: "umya-spreadsheet-3.1.1".to_owned(),
            platform: "synthetic-pt-2-5-menu-test".to_owned(),
        }),
    }
}

fn create_dedup_config(root: &Path) -> Result<PathBuf> {
    create_append_menu_config(
        root,
        "fail_fast",
        &[("DedupMenu", "source.xlsx", "target.xlsx")],
    )
}

fn create_append_menu_config(
    root: &Path,
    error_policy: &str,
    configured_tasks: &[(&str, &str, &str)],
) -> Result<PathBuf> {
    let config = root.join("config.xlsx");
    let mut workbook = rust_xlsxwriter::Workbook::new();
    {
        let global = workbook.add_worksheet();
        global.set_name("全局配置")?;
        global.write_string(0, 0, "配置项")?;
        global.write_string(0, 1, "值")?;
        for (row, (key, value)) in [
            ("输入目录", root.to_string_lossy().into_owned()),
            (
                "输出目录",
                root.join("output").to_string_lossy().into_owned(),
            ),
            ("日志目录", root.join("logs").to_string_lossy().into_owned()),
            ("错误策略", error_policy.to_owned()),
        ]
        .iter()
        .enumerate()
        {
            global.write_string((row + 1) as u32, 0, *key)?;
            global.write_string((row + 1) as u32, 1, value)?;
        }
    }
    {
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
        for (row, &(name, source, target)) in configured_tasks.iter().enumerate() {
            let source = root.join(source);
            let target = root.join(target);
            let source = source.to_string_lossy();
            let target = target.to_string_lossy();
            let values = [
                "是",
                name,
                &source,
                "Commented",
                "2",
                &target,
                "Append",
                "追加",
            ];
            for (column, value) in values.iter().enumerate() {
                tasks.write_string((row + 1) as u32, column as u16, *value)?;
            }
        }
    }
    workbook.save(&config)?;
    Ok(config)
}

fn run_menu(config: &Path, input: &str) -> Result<Output> {
    run_menu_with_view(config, input, "user")
}

fn read_2_3_events(root: &Path) -> Result<Vec<Value>> {
    let event_path = fs::read_dir(root.join("logs").join("run-events"))?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("2-3_") && name.ends_with(".jsonl"))
        })
        .context("2-3 event log missing")?;
    fs::read_to_string(event_path)?
        .lines()
        .map(|line| serde_json::from_str(line).context("decode 2-3 event"))
        .collect()
}

fn run_menu_with_view(config: &Path, input: &str, log_view: &str) -> Result<Output> {
    run_menu_command(
        Command::new(env!("CARGO_BIN_EXE_RustTools")),
        config,
        input,
        log_view,
    )
}

fn run_menu_command(
    mut command: Command,
    config: &Path,
    input: &str,
    log_view: &str,
) -> Result<Output> {
    let mut child = command
        .arg("menu")
        .arg("--config")
        .arg(config)
        .arg("--log-view")
        .arg(log_view)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .context("start interactive pytools menu")?;
    child
        .stdin
        .take()
        .context("interactive stdin missing")?
        .write_all(input.as_bytes())
        .context("send interactive menu selections")?;
    child
        .wait_with_output()
        .context("wait for interactive menu")
}

fn run_menu_with_capability(
    config: &Path,
    input: &str,
    capability: &Path,
    platform: &str,
) -> Result<Output> {
    let mut child = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("menu")
        .arg("--config")
        .arg(config)
        .arg("--capabilities")
        .arg(capability)
        .arg("--platform")
        .arg(platform)
        // 菜单默认（user 视图）不打印 JSON；运行记录与机器可读结果走 developer 视图。
        .arg("--log-view")
        .arg("developer")
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .context("start interactive pytools menu with capability evidence")?;
    child
        .stdin
        .take()
        .context("interactive stdin missing")?
        .write_all(input.as_bytes())
        .context("send interactive menu selections")?;
    child
        .wait_with_output()
        .context("wait for interactive pytools menu")
}

fn output_json(output: &Output) -> Result<Value> {
    for (start, byte) in output.stdout.iter().enumerate() {
        if !matches!(byte, b'{' | b'[') {
            continue;
        }
        let mut decoder = serde_json::Deserializer::from_slice(&output.stdout[start..]);
        if let Ok(value) = Value::deserialize(&mut decoder) {
            if value.is_array() || value.is_object() {
                return Ok(value);
            }
        }
    }
    anyhow::bail!(
        "CLI JSON output missing: {}",
        String::from_utf8_lossy(&output.stdout)
    )
}

/// 菜单不再打印 JSON：追加计划通过 CLI 子命令获取（仍输出数组 JSON）。
fn append_plan_json(config: &Path, output_dir: &Path) -> Result<Value> {
    let run = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["dedup-append-plan", "--config"])
        .arg(config)
        .args(["--output-dir"])
        .arg(output_dir)
        .output()?;
    anyhow::ensure!(
        run.status.success(),
        "dedup-append-plan failed: {}",
        String::from_utf8_lossy(&run.stderr)
    );
    output_json(&run)
}

/// 菜单不再打印 JSON：从运行记录目录读取指定前缀的最新 JSON（developer 视图产出）。
fn menu_history_json(root: &Path, prefix: &str) -> Result<Value> {
    let log_dir = root.join("logs");
    let mut candidates: Vec<PathBuf> = fs::read_dir(&log_dir)?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .filter(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with(prefix))
        })
        .collect();
    candidates.sort();
    let path = candidates
        .pop()
        .with_context(|| format!("run history starting with {prefix} missing"))?;
    let bytes = fs::read(&path)?;
    serde_json::from_slice(&bytes).with_context(|| format!("decode {}", path.display()))
}
