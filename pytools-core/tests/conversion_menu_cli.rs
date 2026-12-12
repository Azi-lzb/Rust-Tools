#[path = "common/logging_evidence.rs"]
mod logging_evidence;

use anyhow::{Context, Result};
use excel_editor::{
    BackendCapability, CapabilityEvidence, CapabilityStatus, EditOperation, EngineId,
};
use excel_reader::read_workbook;
use pytools_core::sheet_rename::build_sheet_rename_plan;
use serde::Deserialize;
use serde_json::Value;
use std::{
    env, fs,
    io::{Read, Write},
    path::{Path, PathBuf},
    process::{Command, Output, Stdio},
    sync::atomic::{AtomicU64, Ordering},
    time::{SystemTime, UNIX_EPOCH},
};

static NEXT_TEST_DIRECTORY_ID: AtomicU64 = AtomicU64::new(0);
const SHEET_RENAME_PLATFORM: &str = "pt-4-4-menu-synthetic";

struct TestDirectory(PathBuf);

impl TestDirectory {
    fn new() -> Result<Self> {
        let nonce = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .context("system clock before Unix epoch")?
            .as_nanos();
        let serial = NEXT_TEST_DIRECTORY_ID.fetch_add(1, Ordering::Relaxed);
        let path = std::env::temp_dir().join(format!(
            "pytools-conversion-menu-{}-{nonce}-{serial}",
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
fn v2_file_menu_routes_supported_workflows() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    fs::create_dir_all(&sources)?;

    let rename_folder = sources.join("rename-folder");
    fs::create_dir_all(&rename_folder)?;
    let rename_source = rename_folder.join("Bank-report.txt");
    fs::write(&rename_source, b"rename payload")?;
    let renamed = rename_folder.join("2026-10-24 B01 Example Bank Monthly.txt");
    let rename = run_action(&config, 1, 3, &rename_folder)?;
    assert!(
        rename.status.success(),
        "rename failed: {}",
        stderr(&rename)
    );
    assert!(renamed.is_file(), "folder input must expand to its files");
    assert_eq!(fs::read(&renamed)?, b"rename payload");

    let legacy_excel_source = sources.join("needs-engine.xls");
    fs::write(&legacy_excel_source, b"synthetic xls payload")?;
    let excel_before = fs::read(&legacy_excel_source)?;
    let excel_engine_failure = run_action_with_engines_disabled_and_log_view(
        &config,
        2,
        1,
        &legacy_excel_source,
        "developer",
    )?;
    assert!(
        excel_engine_failure.status.success(),
        "a handled conversion failure should return to the menu: {}",
        stderr(&excel_engine_failure)
    );
    assert!(
        String::from_utf8_lossy(&excel_engine_failure.stdout).contains("文件处理菜单仍可继续操作")
    );
    assert!(
        String::from_utf8_lossy(&excel_engine_failure.stdout).contains("------ 文件处理 ------")
    );
    assert!(stderr(&excel_engine_failure).contains("needs-engine.xls"));
    let excel_failure_report = output_json(&excel_engine_failure)?;
    assert_eq!(excel_failure_report["failed"], 1);
    assert_eq!(excel_failure_report["items"][0]["status"], "failed");
    assert!(excel_failure_report["items"][0]["detail"]
        .as_str()
        .unwrap_or_default()
        .contains("read XLS container"));
    assert_eq!(fs::read(&legacy_excel_source)?, excel_before);
    assert!(excel_failure_report["items"][0]["output"].is_null());

    #[cfg(windows)]
    {
    let legacy_word_source = sources.join("needs-engine.doc");
    fs::write(&legacy_word_source, b"synthetic doc payload")?;
    let word_before = fs::read(&legacy_word_source)?;
    let word_engine_failure = run_action_with_engines_disabled_and_log_view(
        &config,
        3,
        1,
        &legacy_word_source,
        "developer",
    )?;
    assert!(
        word_engine_failure.status.success(),
        "a handled conversion failure should return to the menu: {}",
        stderr(&word_engine_failure)
    );
    assert!(
        String::from_utf8_lossy(&word_engine_failure.stdout).contains("文件处理菜单仍可继续操作")
    );
    assert!(stderr(&word_engine_failure).contains("needs-engine.doc"));
    assert!(stderr(&word_engine_failure).contains("需要可用的转换引擎"));
    let word_failure_report = output_json(&word_engine_failure)?;
    assert_eq!(word_failure_report["failed"], 1);
    assert!(word_failure_report["items"][0]["detail"]
        .as_str()
        .unwrap_or_default()
        .contains("该功能需要外部引擎"));
    assert_eq!(fs::read(&legacy_word_source)?, word_before);
    assert!(word_failure_report["items"][0]["output"].is_null());
    }

    let sheet_source = sources.join("sheet-rename.xlsx");
    create_source_workbook(&sheet_source, "OldSheet")?;
    let sheet_rename = run_menu(&config, "4\n5\n3\n1\n0\n0\n0\n")?;
    assert!(
        sheet_rename.status.success(),
        "sheet rename capability check failed: {}",
        stderr(&sheet_rename)
    );
    // 不选择文件，直接取消改名。
    assert!(String::from_utf8_lossy(&sheet_rename.stdout)
        .contains("将直接修改所选源工作簿的工作表名称"));
    assert!(String::from_utf8_lossy(&sheet_rename.stdout).contains("[已取消]"));
    assert!(sheet_source.is_file());
    let plan_files = find_files_with_extension(&root.path().join("output"), "json")?;
    assert!(plan_files.is_empty());

    let content_source = sources.join("add-content.xlsx");
    create_source_workbook(&content_source, "Plain")?;
    let content_before = fs::read(&content_source)?;
    let add_content = run_action(&config, 5, 1, &content_source)?;
    assert!(
        add_content.status.success(),
        "content prefix route failed: {}",
        stderr(&add_content)
    );
    assert!(!content_source.exists());
    assert_eq!(
        fs::read(sources.join("Bank_add-content.xlsx"))?,
        content_before
    );

    let legacy_xls_fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests")
        .join("fixtures")
        .join("timeline")
        .join("wide_summary_legacy.xls");
    let xls_content_source = sources.join("legacy-content.xls");
    fs::copy(&legacy_xls_fixture, &xls_content_source)?;
    let xls_content_before = fs::read(&xls_content_source)?;
    let xls_content = run_action_with_log_view(&config, 5, 1, &xls_content_source, "developer")?;
    assert!(
        xls_content.status.success(),
        "content-name menu route rejected XLS: {}",
        stderr(&xls_content)
    );
    assert_eq!(output_json(&xls_content)?["ok"], 1);
    let xls_content_target = sources.join("Installed smoke_legacy-content.xls");
    assert!(!xls_content_source.exists());
    assert_eq!(fs::read(&xls_content_target)?, xls_content_before);

    let submission_dir = sources.join("submission-files");
    fs::create_dir_all(&submission_dir)?;
    for (name, bytes) in [
        ("2026_Area_Bank_base.txt", b"base".as_slice()),
        ("2026_Area_Bank_multi.txt", b"multi".as_slice()),
        ("misc_submission.txt", b"unmatched".as_slice()),
    ] {
        fs::write(submission_dir.join(name), bytes)?;
    }
    let submission = run_action_with_log_view(&config, 8, 2, &submission_dir, "developer")?;
    assert!(
        submission.status.success(),
        "submission check failed: {}",
        stderr(&submission)
    );
    let submission_report = output_json(&submission)?;
    assert_eq!(submission_report["files"], 3);
    assert_eq!(submission_report["submitted"], 2);
    assert_eq!(submission_report["missing"], 1);
    assert_eq!(submission_report["unmatched"], 1);
    assert_eq!(submission_report["multi"], 1);
    let submission_path = PathBuf::from(
        submission_report["output"]
            .as_str()
            .context("submission report path missing")?,
    );
    assert!(submission_path.is_file());
    let submission_workbook = read_workbook(&submission_path)?;
    assert_eq!(
        submission_workbook
            .sheets
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect::<Vec<_>>(),
        vec!["检查结果", "缺失清单", "未识别文件", "多重命中文件"]
    );
    assert_eq!(
        submission_workbook.sheets[0].values["F2"]["value"].as_f64(),
        Some(2.0),
        "the published workbook must contain the matched rule count"
    );
    assert_eq!(
        submission_workbook.sheets[2].values["A2"]["value"],
        "misc_submission.txt"
    );
    assert!(!fs::read_dir(
        submission_path
            .parent()
            .context("submission output directory missing")?
    )?
    .filter_map(std::result::Result::ok)
    .any(|entry| entry
        .file_name()
        .to_string_lossy()
        .starts_with(".pytools-submission-check-")));

    let sort_source = sources.join("sort-payload.txt");
    fs::write(&sort_source, b"sort")?;
    let sort = run_action(&config, 9, 1, &sort_source)?;
    assert!(
        sort.status.success(),
        "sort prefix failed: {}",
        stderr(&sort)
    );
    assert!(sources.join("1_sort-payload.txt").is_file());

    let remove_sort_source = sources.join("1_remove-sort.txt");
    fs::write(&remove_sort_source, b"remove sort")?;
    let remove_sort = run_action(&config, 10, 1, &remove_sort_source)?;
    assert!(
        remove_sort.status.success(),
        "remove sort prefix failed: {}",
        stderr(&remove_sort)
    );
    assert!(sources.join("remove-sort.txt").is_file());

    let user_sort_source = sources.join("1_user-remove-sort.txt");
    fs::write(&user_sort_source, b"remove sort user view")?;
    let user_sort = run_action_with_log_view(&config, 10, 1, &user_sort_source, "user")?;
    assert!(user_sort.status.success(), "{}", stderr(&user_sort));
    let log = stderr(&user_sort);
    let reading = log.find("读取 ").context("missing reading summary")?;
    let technology = log.find("技术路径 ").context("missing technology summary")?;
    let result = log.find("结果 总耗时=").context("missing result summary")?;
    assert!(reading < technology && technology < result, "{log}");
    assert!(log.contains("实际改名数：1"), "{log}");
    assert!(sources.join("user-remove-sort.txt").is_file());

    Ok(())
}

#[test]
fn v2_file_menu_hides_native_value_conversion() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let output = run_menu(&config, "4\n0\n0\n")?;
    assert!(output.status.success(), "menu failed: {}", stderr(&output));
    let menu = String::from_utf8_lossy(&output.stdout);
    if cfg!(windows) {
        assert!(menu.contains(
            "Office 格式转换（Excel 工作簿 → XLSX；支持 .xlsx 规范另存，DOC/WPS/WPT → DOCX）"
        ));
    } else {
        assert!(menu.contains("Office 格式转换（BIFF8 XLS → XLSX/XLSM）"));
        assert!(!menu.contains("DOCX"));
    }
    assert!(!menu.contains("批量原生值转换"));
    Ok(())
}

#[test]
fn word_conversion_menu_only_offers_windows_word_com() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let output = run_menu(&config, "4\n4\n2\n0\n0\n")?;
    assert!(output.status.success(), "{}", stderr(&output));
    let menu = String::from_utf8_lossy(&output.stdout);
    assert_eq!(menu.contains("2  Word 格式转换"), cfg!(windows));
    assert_eq!(menu.contains("1 Word/WPS COM"), cfg!(windows));
    assert!(!menu.contains("Aspose"));
    assert!(!menu.contains("自动路由"));
    Ok(())
}

#[test]
fn native_conversion_help_lists_legacy_epoch_formats() -> Result<()> {
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("--help")
        .output()?;
    assert!(
        output.status.success(),
        "pytools --help failed: {}",
        stderr(&output)
    );
    let help = String::from_utf8_lossy(&output.stderr);
    assert!(
        help.contains("检测到的 1904 epoch XLS/XLSM/XLSB 会拒绝转换"),
        "help output did not describe the 1904 date-system guard: {help}"
    );
    assert!(
        help.contains(
            "convert-excel --config <config.xlsx> [--to xlsx|xlsm|auto] [--engine auto|xls-linked|aspose|com|pywin32|xls-simple-full]"
        ),
        "Excel conversion help must list the available engines in route order: {help}"
    );
    assert!(
        help.contains(
            "convert-word --config <config.xlsx> [--to docx] [--engine auto|com|pywin32]"
        ),
        "Word conversion help must list only the supported COM engines: {help}"
    );
    assert!(
        help.contains("convert-file --input <file> [--to <extension>] [--output <file>] [--engine auto|xls-linked|aspose|com|pywin32|xls-simple-full|native]"),
        "single-file conversion help must list the supported engines: {help}"
    );
    Ok(())
}

#[test]
fn conversion_cli_rejects_retired_xls_simple_engine() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("source.xls");
    let original = include_bytes!("fixtures/timeline/wide_summary_legacy.xls");
    fs::write(&input, original)?;
    let single = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["convert-file", "--engine", "xls-simple", "--to", "xlsx", "--input"])
        .arg(&input)
        .output()?;
    assert!(!single.status.success());
    assert!(stderr(&single).contains("--engine must be"));
    assert!(!input.with_extension("xlsx").exists());
    let output_dir = root.path().join("output");
    let batch = run_convert_excel_cli(&config, &input, &output_dir, "xls-simple", "developer")?;
    assert!(!batch.status.success());
    let report = output_json(&batch)?;
    assert_eq!(report["converted"], 0, "{report}");
    assert_eq!(report["failed"], 1, "{report}");
    assert!(!output_dir.join("source.xlsx").exists());
    assert_eq!(fs::read(&input)?, original);
    Ok(())
}

#[test]
#[cfg(any(windows, target_os = "linux"))]
fn menu_4_4_explicit_aspose_rust_converts_with_external_engines_disabled() -> Result<()> {
    check_menu_4_4_probe("2", "xls-linked")
}

#[test]
fn menu_4_4_auto_converts_without_external_engines() -> Result<()> {
    let engine = if cfg!(any(windows, target_os = "linux")) { "xls-linked" } else { "xls-simple-full" };
    check_menu_4_4_probe("1", engine)
}

#[test]
fn menu_4_4_auto_rejects_truncated_rk_and_continues_the_batch() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let inputs = root.path().join("XLS 批次");
    fs::create_dir(&inputs)?;
    let normal = include_bytes!("fixtures/timeline/wide_summary_legacy.xls");
    const RK: usize = 1817;
    assert_eq!(&normal[RK..RK + 8], &[0x7e, 2, 10, 0, 1, 0, 1, 0]);
    let mut damaged = normal.to_vec();
    damaged[RK + 2..RK + 4].copy_from_slice(&7_u16.to_le_bytes());
    let first = inputs.join("01 正常.xls");
    let bad = inputs.join("02 损坏.xls");
    let last = inputs.join("03 正常.xls");
    fs::write(&first, normal)?;
    fs::write(&bad, &damaged)?;
    fs::write(&last, normal)?;

    let mut child = menu_command(&config);
    child
        .env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1")
        .env("RUSTTOOLS_XLS_CONVERTER_EXE", root.path().join("missing.exe"))
        .args(["--log-view", "developer"]);
    let output = finish_menu(child, &format!("4\n4\n1\n1\n2\n{}\n0\n0\n", inputs.display()))?;
    let report = output_json(&output)?;
    assert_eq!(report["converted"], 2, "{report}");
    assert_eq!(report["failed"], 1, "{report}");
    let failure = &report["items"][1];
    assert_eq!(failure["status"], "failed");
    assert!(failure["output"].is_null());
    assert!(failure["detail"].as_str().unwrap().contains("B2 的 RK 数值记录不完整"));
    let diagnostics = stderr(&output);
    assert!(diagnostics.contains("corrupt_xls"));
    assert!(!diagnostics.contains("panicked at"));
    let outputs = inputs.join("xlsx");
    assert!(!outputs.join("02 损坏.xlsx").exists());
    if cfg!(any(windows, target_os = "linux")) {
        for index in [0, 2] {
            let detail: Value = serde_json::from_str(report["items"][index]["detail"].as_str().unwrap())?;
            assert_eq!(detail["engine"], "xls-linked");
            assert_eq!(detail["transport"], "in_process");
            assert_eq!(detail["route_attempts"].as_array().unwrap().len(), 1);
        }
    }
    for index in ["01", "03"] {
        let saved = read_workbook(outputs.join(format!("{index} 正常.xlsx")))?;
        assert_eq!(saved.sheets[0].values["B2"]["value"].as_f64(), Some(42.0));
    }
    assert_eq!(fs::read(first)?, normal);
    assert_eq!(fs::read(bad)?, damaged);
    assert_eq!(fs::read(last)?, normal);
    Ok(())
}

#[test]
fn calamine_reports_reversed_mulrk_as_a_read_error() -> Result<()> {
    let root = TestDirectory::new()?;
    let mut damaged = include_bytes!("fixtures/timeline/wide_summary_legacy.xls").to_vec();
    const RK: usize = 1817;
    assert_eq!(&damaged[RK..RK + 14], &[0x7e, 2, 10, 0, 1, 0, 1, 0, 17, 0, 170, 0, 0, 0]);
    // Keep two complete physical bytes for colLast. They declare column 0
    // after the first column 1, which must be rejected before subtraction.
    damaged[RK..RK + 2].copy_from_slice(&0x00bd_u16.to_le_bytes());
    let input = root.path().join("reversed-mulrk.xls");
    fs::write(&input, damaged)?;
    let error = read_workbook(input).expect_err("reversed MulRK must not be read as valid");
    assert!(format!("{error:#}").contains("Invalid MulRK column range 1..=0"));
    Ok(())
}

#[cfg(any(windows, target_os = "linux"))]
#[test]
fn menu_4_4_linked_ignores_obsolete_converter_override() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let source = root.path().join("source.xls");
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_legacy.xls");
    fs::copy(fixture, &source)?;
    let source_hash = pytools_core::file_commit::sha256_file(&source)?;
    let worker = root.path().join("unverified.exe");
    fs::write(&worker, b"not the approved converter")?;
    let mut child = menu_command(&config);
    child
        .env("RUSTTOOLS_XLS_CONVERTER_EXE", &worker)
        .args(["--log-view", "developer"]);
    let output = finish_menu(
        child,
        &format!("4\n4\n1\n2\n1\n{}\n0\n0\n", source.display()),
    )?;
    let report = output_json(&output)?;
    assert_eq!(report["converted"], 1, "{report}");
    assert_eq!(report["failed"], 0, "{report}");
    let detail: Value = serde_json::from_str(report["items"][0]["detail"].as_str().unwrap())?;
    assert_eq!(detail["transport"], "in_process");
    assert!(root.path().join("xlsx/source.xlsx").exists());
    assert_eq!(pytools_core::file_commit::sha256_file(&source)?, source_hash);
    Ok(())
}

#[cfg(any(windows, target_os = "linux"))]
#[test]
fn menu_4_4_linked_converts_mixed_batch_and_guards_existing_output() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_legacy.xls");
    let first = root.path().join("01 有效 工作簿.ET");
    let invalid = root.path().join("02 无效 工作簿.et");
    let last = root.path().join("03 陈旧缓存 工作簿.ett");
    fs::copy(&fixture, &first)?;
    fs::write(&invalid, b"not a BIFF8 workbook")?;
    let mut formula_xls = fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../crates/excel-reader/tests/fixtures/xls_formula_refs.xls"),
    )?;
    // This fixture's first BIFF FORMULA record is Calc!A1. Replace only
    // its empty cached result with a value different from the formula result (8).
    const FORMULA_RECORD: usize = 1911;
    const CACHE: usize = FORMULA_RECORD + 10;
    assert_eq!(&formula_xls[FORMULA_RECORD..FORMULA_RECORD + 2], &[6, 0]);
    assert_eq!(&formula_xls[FORMULA_RECORD + 4..FORMULA_RECORD + 8], &[0; 4]);
    assert_eq!(&formula_xls[CACHE..CACHE + 8], &[3, 0, 0, 0, 0, 0, 255, 255]);
    formula_xls[CACHE..CACHE + 8].copy_from_slice(&12345.25_f64.to_le_bytes());
    fs::write(&last, &formula_xls)?;
    let sha256 = pytools_core::file_commit::sha256_file;
    let before = [&first, &invalid, &last].map(|path| sha256(path).unwrap());
    let run = || {
        let mut child = menu_command(&config);
        child.args(["--log-view", "developer"]);
        finish_menu(
            child,
            &format!("4\n4\n1\n2\n2\n{}\n0\n0\n", root.path().display()),
        )
    };
    let batch_output = run()?;
    let report = output_json(&batch_output)?;
    assert_eq!(report["converted"], 2, "{report}");
    assert_eq!(report["failed"], 1, "{report}");
    assert_eq!(report["items"][0]["status"], "converted", "{report}");
    assert_eq!(report["items"][1]["status"], "failed", "{report}");
    assert!(report["items"][1]["detail"].as_str().unwrap().contains("未识别为 BIFF8 XLS"), "{report}");
    assert_eq!(report["items"][2]["status"], "converted", "{report}");
    let first_detail: Value = serde_json::from_str(report["items"][0]["detail"].as_str().unwrap())?;
    assert_eq!(first_detail["engine"], "xls-linked");
    assert_eq!(first_detail["transport"], "in_process");
    let events = stderr(&batch_output)
        .lines()
        .filter_map(|line| serde_json::from_str::<Value>(line).ok())
        .filter(|item| item["phase"] == "convert_file")
        .collect::<Vec<_>>();
    assert_eq!(events.len(), 6);
    assert_eq!(events[0]["input_index"], 1);
    assert_eq!(events[0]["status"], "started");
    assert_eq!(events[1]["input_index"], 2);
    assert_eq!(events[1]["status"], "started");
    assert_eq!(events[1]["completed_files"], 0);
    let mut active = [false; 3];
    let mut completed = 0;
    for event in &events {
        let index = event["input_index"].as_u64().unwrap() as usize - 1;
        if event["status"] == "started" {
            assert!(!active[index]);
            active[index] = true;
            assert!(active.iter().filter(|&&running| running).count() <= 2);
        } else {
            assert!(active[index]);
            active[index] = false;
            assert_eq!(event["status"], ["completed", "failed", "completed"][index]);
            completed += 1;
        }
        assert_eq!(event["completed_files"], completed);
    }
    assert_eq!(completed, 3);
    assert_eq!(active, [false; 3]);
    let output_dir = root.path().join("xlsx");
    let saved = output_dir.join("01 有效 工作簿.xlsx");
    let source = read_workbook(&fixture)?;
    let converted = read_workbook(&saved)?;
    assert_eq!(source.sheets[0].name, converted.sheets[0].name);
    assert_eq!(source.sheets[0].values["B2"]["value"].as_f64(), Some(42.0));
    assert_eq!(
        converted.sheets[0].values["B2"]["value"].as_f64(),
        Some(42.0)
    );
    let formula_output = read_workbook(output_dir.join("03 陈旧缓存 工作簿.xlsx"))?;
    let calc = &formula_output.sheets[0];
    assert_eq!(calc.name, "Calc");
    assert_eq!(
        calc.formulas.get("A1").map(String::as_str),
        Some(r#"SUMIF(Data!A2:A4,"alpha",Data!B2:B4)"#)
    );
    assert_eq!(calc.values["A1"]["value"].as_f64(), Some(8.0));
    let formula_spec: Value = serde_json::from_str(include_str!(
        "../../crates/excel-reader/tests/fixtures/xls_formula_refs.json"
    ))?;
    let sheet_names: Vec<_> = formula_output.sheets.iter().map(|sheet| sheet.name.as_str()).collect();
    let expected_formulas = formula_spec["formulas"].as_array().unwrap();
    assert_eq!(calc.formulas.len(), expected_formulas.len());
    for (index, formula) in expected_formulas.iter().enumerate() {
        let address = format!("A{}", index + 1);
        let expected = formula.as_str().unwrap();
        let actual = &calc.formulas[&address];
        assert!(
            excel_reader::formula_text_equivalent_after_recalculation(expected, actual, &sheet_names),
            "Calc!{address}: expected {expected}, got {actual}"
        );
    }
    assert_eq!(calc.values["A3"]["value"].as_f64(), Some(6.0));
    let detail: Value = serde_json::from_str(report["items"][2]["detail"].as_str().unwrap())?;
    assert_eq!(detail["converter_source_sha256"], first_detail["converter_source_sha256"]);
    assert_eq!(detail["corrected_formulas"], 1);
    assert_eq!(detail["formula_recalculation"]["status"], "completed");
    assert!(detail["formula_recalculation"]["updated_caches"].as_u64().unwrap() > 0);
    let saved_hash = sha256(&saved)?;

    let retry = output_json(&run()?)?;
    assert_eq!(retry["converted"], 2, "{retry}");
    assert_eq!(retry["failed"], 1, "{retry}");
    for (index, name) in [(0, "01 有效 工作簿_1.xlsx"), (2, "03 陈旧缓存 工作簿_1.xlsx")] {
        let output = retry["items"][index]["output"].as_str().context("missing retry output")?;
        assert_eq!(Path::new(output).file_name().and_then(|file| file.to_str()), Some(name));
        assert!(output_dir.join(name).is_file());
    }
    assert_eq!(fs::read_dir(&output_dir)?.count(), 4);
    assert_eq!(sha256(&saved)?, saved_hash);
    assert_eq!([&first, &invalid, &last].map(|path| sha256(path).unwrap()), before);
    Ok(())
}

#[cfg(any(windows, target_os = "linux"))]
#[test]
fn menu_4_4_linked_converter_runs_without_external_cli() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let source = root.path().join("数据 源.xls");
    let invalid = root.path().join("无效 格式.xls");
    fs::write(&source, include_bytes!("../../crates/excel-reader/tests/fixtures/xls_formula_refs.xls"))?;
    fs::write(&invalid, b"invalid xls")?;
    let original = fs::read(&source)?;
    let original_invalid = fs::read(&invalid)?;
    let execute = || {
        let mut command = menu_command(&config);
        command.env("RUSTTOOLS_XLS_CONVERTER_EXE", root.path().join("unusable.exe"))
            .args(["--log-view", "developer"]);
        finish_menu(command, &format!("4\n4\n1\n2\n1\n{};{}\n0\n0\n", source.display(), invalid.display()))
    };
    let result = execute()?;
    let report = output_json(&result)?;
    assert_eq!(report["converted"], 1, "{report}");
    assert_eq!(report["failed"], 1, "{report}");
    let detail: Value = serde_json::from_str(report["items"][0]["detail"].as_str().unwrap())?;
    assert_eq!(detail["engine"], "xls-linked");
    assert_eq!(detail["transport"], "in_process");
    assert_eq!(detail["formula_recalculation"]["status"], "completed");
    let output = PathBuf::from(report["items"][0]["output"].as_str().unwrap());
    let book = read_workbook(&output)?;
    let calc = book.sheets.iter().find(|s| s.name == "Calc").context("Calc sheet missing")?;
    assert_eq!(calc.values["A1"]["value"].as_f64(), Some(8.0));
    assert!(!calc.formulas["A1"].is_empty());
    assert_eq!(calc.formulas["A10"].trim_start_matches('='), "SUM($Z99:AA$100)");
    let original_output = fs::read(&output)?;
    let repeated = output_json(&execute()?)?;
    assert_eq!(repeated["converted"], 1, "{repeated}");
    assert_eq!(repeated["failed"], 1, "{repeated}");
    let retry = output.with_file_name("数据 源_1.xlsx");
    assert_eq!(repeated["items"][0]["output"].as_str().map(Path::new), Some(retry.as_path()));
    assert_eq!(read_workbook(&retry)?.sheets[0].values["A1"]["value"].as_f64(), Some(8.0));
    assert_eq!(fs::read(&source)?, original);
    assert_eq!(fs::read(&invalid)?, original_invalid);
    assert_eq!(fs::read(&output)?, original_output);
    let mut command = menu_command(&config);
    command.args(["--log-view", "user"]);
    let result = finish_menu(command, &format!("4\n4\n1\n2\n1\n{};{}\n0\n0\n", source.display(), invalid.display()))?;
    assert!(result.status.success());
    let panel = stderr(&result);
    assert!(panel.contains("Excel 格式转换：部分完成") && panel.contains("诊断报告："), "{panel}");
    assert_eq!(panel.matches("失败：无效 格式.xls").count(), 1, "{panel}");
    assert!(panel.contains("并非有效的 XLS 工作簿"), "{panel}");
    assert!(!panel.contains(invalid.to_string_lossy().as_ref()), "{panel}");
    Ok(())
}

#[test]
#[cfg(windows)]
fn linked_batch_keeps_input_priority_with_legacy_engine_name() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let first = root.path().join("first/Report.xls");
    let second = root.path().join("second/report.xls");
    let output_dir = root.path().join("output");
    for input in [&first, &second] {
        fs::create_dir(input.parent().unwrap())?;
    }
    fs::write(&first, include_bytes!("fixtures/timeline/wide_summary_legacy.xls"))?;
    fs::write(&second, include_bytes!("fixtures/timeline/wide_summary_elapsed_duration.xls"))?;
    let result = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["convert-excel", "--engine", "xls-independent", "--to", "xlsx", "--config"])
        .arg(config)
        .arg("--output-dir")
        .arg(&output_dir)
        .args([&first, &second])
        .output()?;
    let report = output_json(&result)?;
    assert_eq!(report["converted"], 2, "{report}");
    assert_eq!(report["failed"], 0, "{report}");
    assert_eq!(report["items"][0]["status"], "converted", "{report}");
    assert_eq!(report["items"][1]["status"], "converted", "{report}");
    let suffixed = output_dir.join("report_1.xlsx");
    assert_eq!(report["items"][1]["output"].as_str().map(Path::new), Some(suffixed.as_path()));
    assert!(suffixed.is_file());
    assert_eq!(fs::read_dir(&output_dir)?.count(), 2);
    let saved = read_workbook(output_dir.join("Report.xlsx"))?;
    assert_eq!(saved.sheets[0].values["B2"]["value"].as_f64(), Some(42.0));
    Ok(())
}

#[test]
fn convert_file_xls_auto_converts_without_external_engines() -> Result<()> {
    let root = TestDirectory::new()?;
    let input = root.path().join("source.xls");
    fs::copy(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("tests/fixtures/timeline/wide_summary_legacy.xls"),
        &input,
    )?;
    let original = fs::read(&input)?;
    let result = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["convert-file", "--input"])
        .arg(&input)
        .env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1")
        .env("RUSTTOOLS_XLS_CONVERTER_EXE", root.path().join("missing.exe"))
        .output()?;
    assert!(result.status.success(), "{}", stderr(&result));
    let report: Value = serde_json::from_slice(&result.stdout)?;
    let engines: Vec<_> = report["route_attempts"].as_array().unwrap().iter()
        .map(|attempt| attempt["engine"].as_str().unwrap()).collect();
    if cfg!(any(windows, target_os = "linux")) {
        assert_eq!(engines, ["xls-linked"]);
        assert_eq!(report["transport"], "in_process");
        assert_eq!(report["route_attempts"][0]["status"], "succeeded");
    } else {
        assert_eq!(engines, ["aspose", "xls-simple-full"]);
        assert_eq!(report["engine"], "xls-simple-full");
    }
    assert_eq!(fs::read(&input)?, original);
    assert!(input.with_extension("xlsx").is_file());
    Ok(())
}

#[test]
fn convert_excel_reports_cache_only_formula_in_pure_rust() -> Result<()> {
    let mut bytes = include_bytes!("fixtures/sheet_rename/com_input.xls").to_vec();
    // Invalidate the final formula token without touching the saved result.
    let rpn = [0x5a, 0, 0, 0, 0, 0, 0xc0, 0x1e, 2, 0, 5];
    let positions: Vec<_> = bytes.windows(rpn.len())
        .enumerate()
        .filter_map(|(offset, window)| (window == rpn).then_some(offset))
        .collect();
    let [position] = positions.as_slice() else {
        anyhow::bail!("expected one formula token sequence");
    };
    bytes[*position + rpn.len() - 1] = 0xff;
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let source = root.path().join("unsupported-formula.xls");
    fs::write(&source, &bytes)?;
    let output_dir = root.path().join("output");
    let output = run_convert_excel_cli(&config, &source, &output_dir, "xls-simple-full", "user")?;
    let panel = stderr(&output);
    let failure = panel.lines().find(|line| line.contains("转换失败：unsupported-formula.xls"))
        .with_context(|| format!("missing formula failure: {panel}"))?;
    assert!(failure.contains("丢失 1 个源公式"), "{failure}");
    assert!(failure.contains("1 个单元格仅保留缓存值"), "{failure}");
    assert!(failure.contains("外币!A1"), "{failure}");
    assert!(panel.contains("待核对副本已保存"), "{panel}");
    assert_eq!(fs::read(source)?, bytes);
    Ok(())
}

fn check_menu_4_4_probe(mode: &str, engine: &str) -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls");
    let source = root.path().join(if engine == "xls-linked" { "source.et" } else { "source.xls" });
    fs::copy(&fixture, &source)?;
    let original = fs::read(&source)?;
    let mut child = menu_command(&config);
    child
        .env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1")
        .env("RUSTTOOLS_XLS_CONVERTER_EXE", root.path().join("missing.exe"))
        .args(["--log-view", "developer"]);
    let output = finish_menu(
        child,
        &format!("4\n4\n1\n5\n{mode}\n1\n{}\n0\n0\n", source.display()),
    )?;
    assert!(output.status.success(), "{}", stderr(&output));
    let menu = String::from_utf8_lossy(&output.stdout);
    let auto = menu.find("1 自动路由").context("missing automatic mode")?;
    let net = menu.find("3 Aspose .NET").context("missing Aspose .NET mode")?;
    if cfg!(any(windows, target_os = "linux")) {
        let rea = menu.find("2 ASPOSE RUST（XLS / BIFF8 ET、ETT）").context("missing ASPOSE RUST mode")?;
        assert!(auto < rea && rea < net, "{menu}");
    }
    assert_eq!(menu.contains("4 Excel/WPS COM"), cfg!(windows));
    if cfg!(windows) {
        for (option, engine) in [("2 ASPOSE RUST（XLS / BIFF8 ET、ETT）", "xls-linked"), ("3 Aspose .NET（仅 XLS）", "aspose")] {
            let timing = pytools_core::engine_reference::menu_timing("4-4-xls", engine);
            assert!(!timing.is_empty(), "missing conversion benchmark for {engine}");
            assert!(menu.contains(&format!("{option}{timing}")), "{menu}");
        }
        assert!(menu.contains("4 Excel/WPS COM（含 ET/ETT）（1× 基准）"));
    }
    assert!(!menu.contains("实测参考"));
    assert!(!menu.contains("5 Rust 转换（全）"));
    assert!(menu.contains("请选择列表中的模式，或输入 0 返回"));
    assert!(!menu.contains("6 ASPOSE RUST"));
    assert!(!menu.contains("基础版"));
    let report = output_json(&output)?;
    assert_eq!(report["converted"], 1, "{report}");
    assert_eq!(report["failed"], 0, "{report}");
    let detail: Value = serde_json::from_str(report["items"][0]["detail"].as_str().unwrap())?;
    assert_eq!(detail["engine"], engine);
    if mode == "1" && engine == "xls-linked" {
        assert_eq!(detail["route_attempts"].as_array().unwrap().len(), 1);
        assert_eq!(detail["route_attempts"][0]["status"], "succeeded");
    }
    let saved = PathBuf::from(report["items"][0]["output"].as_str().unwrap());
    assert_eq!(saved.extension().and_then(|ext| ext.to_str()), Some("xlsx"));
    let saved_book = read_workbook(saved)?;
    let source_book = read_workbook(&fixture)?;
    assert!(source_book
        .sheets
        .iter()
        .map(|sheet| &sheet.name)
        .eq(saved_book.sheets.iter().map(|sheet| &sheet.name)));
    assert_eq!(fs::read(&source)?, original);
    Ok(())
}

#[test]
fn convert_file_xls_simple_full_defaults_to_auto_and_refuses_existing_output() -> Result<()> {
    let root = TestDirectory::new()?;
    let source = root.path().join("source.xls");
    fs::copy(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls"),
        &source,
    )?;
    let before = fs::read(&source)?;
    let mut command = Command::new(env!("CARGO_BIN_EXE_RustTools"));
    command
        .env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1")
        .args(["convert-file", "--engine", "xls-simple-full", "--input"])
        .arg(&source);
    let result = command.output()?;
    assert!(result.status.success(), "{}", stderr(&result));
    let report = output_json(&result)?;
    assert_eq!(report["engine"], "xls-simple-full");
    let output = source.with_extension("xlsx");
    assert_eq!(report["output"], serde_json::json!(output));
    assert!(output.is_file());
    let converted = fs::read(&output)?;
    let repeated = command.output()?;
    assert!(!repeated.status.success(), "{}", stderr(&repeated));
    assert!(stderr(&repeated).contains("refusing to overwrite"));
    assert_eq!(fs::read(output)?, converted);
    assert_eq!(fs::read(source)?, before);
    Ok(())
}

#[test]
fn convert_file_xls_simple_full_reports_omission_without_changing_source() -> Result<()> {
    let root = TestDirectory::new()?;
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls");
    let mut bytes = fs::read(fixture)?;
    // A CF12 without its parent rule is a recoverable unsupported feature.
    let record = [0x1a, 0, 2, 0, 0, 0];
    let offsets: Vec<_> = bytes
        .windows(record.len())
        .enumerate()
        .filter_map(|(offset, value)| (value == record).then_some(offset))
        .collect();
    let [offset] = offsets.as_slice() else {
        anyhow::bail!("expected exactly one empty horizontal page-break record");
    };
    bytes[*offset..*offset + 2].copy_from_slice(&0x087a_u16.to_le_bytes());
    let source = root.path().join("source.xls");
    fs::write(&source, &bytes)?;
    let result = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1")
        .args(["convert-file", "--engine", "xls-simple-full", "--input"])
        .arg(&source)
        .output()?;
    assert!(result.status.success(), "{}", stderr(&result));
    let report = output_json(&result)?;
    assert!(
        report["notices"]
            .as_array()
            .context("missing notices")?
            .iter()
            .any(|notice| notice
                .as_str()
                .is_some_and(|text| text.contains("条件格式未迁移"))),
        "{report}"
    );
    let output = source.with_extension("xlsx");
    assert!(output.is_file());
    assert!(!read_workbook(output)?.sheets.is_empty());
    assert_eq!(fs::read(source)?, bytes);
    Ok(())
}

#[test]
fn convert_excel_xls_simple_full_reports_omissions_with_the_saved_copy() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls");
    let mut source_bytes = fs::read(fixture)?;
    // Replace the empty horizontal page-break record with an orphan CF12.
    // The sizes match, keeping the workbook stream and all BIFF offsets intact.
    let record = [0x1a, 0, 2, 0, 0, 0];
    let offsets = source_bytes
        .windows(record.len())
        .enumerate()
        .filter_map(|(offset, bytes)| (bytes == record.as_slice()).then_some(offset))
        .collect::<Vec<_>>();
    let [offset] = offsets.as_slice() else {
        anyhow::bail!("expected exactly one empty horizontal page-break record");
    };
    source_bytes[*offset..*offset + 2].copy_from_slice(&0x087a_u16.to_le_bytes());
    let input = root.path().join("source.xls");
    let output_dir = root.path().join("output");
    fs::write(&input, &source_bytes)?;
    let result = run_convert_excel_cli(&config, &input, &output_dir, "xls-simple-full", "user")?;
    assert!(result.status.success(), "{}", stderr(&result));
    assert!(stderr(&result).contains("source.xls → source.xlsx"));
    assert!(stderr(&result).contains("条件格式未迁移"));
    assert_eq!(fs::read(&input)?, source_bytes);
    assert!(output_dir.join("source.xlsx").is_file());
    let report = output_json(&result)?;
    assert_eq!(report["converted"], 1, "{report}");
    assert_eq!(report["failed"], 0, "{report}");
    let summary_path = report["run_summary_path"]
        .as_str()
        .context("missing run summary")?;
    let summary: Value = serde_json::from_slice(&fs::read(summary_path)?)?;
    assert_eq!(summary["overall_status"], "SUCCESS");
    let warning = &summary["conversion_notices"][0];
    assert_eq!(warning["file_index"], 1);
    assert_eq!(warning["file_name"], "source.xls");
    assert_eq!(warning["output"], "source.xlsx");
    assert_eq!(warning["notices"], report["items"][0]["notices"]);
    let event_file = root.path().join("logs").join(
        summary["diagnostic_log_path"]
            .as_str()
            .context("missing diagnostic log")?,
    );
    let lines = fs::read_to_string(event_file)?;
    let events = lines
        .lines()
        .map(serde_json::from_str::<Value>)
        .collect::<std::result::Result<Vec<_>, _>>()?;
    let warning = events
        .iter()
        .find(|event| event["event_name"] == "file_result")
        .context("missing conversion result event")?;
    assert_eq!(warning["level"], "WARN");
    assert_eq!(warning["status"], "converted");
    assert_eq!(warning["run_id"], summary["run_id"]);
    assert_eq!(warning["details"]["output"], report["items"][0]["output"]);
    assert_eq!(
        warning["details"]["conversion_notices"],
        report["items"][0]["notices"]
    );
    Ok(())
}

#[test]
fn convert_excel_xls_simple_full_preserves_siblings_on_invalid_xls() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let source = root.path().join("source.xls");
    fs::copy(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls"),
        &source,
    )?;
    let bad = root.path().join("bad.xls");
    fs::write(&bad, b"not a workbook")?;
    let output_dir = root.path().join("output");
    fs::create_dir_all(&output_dir)?;
    let existing = output_dir.join("source.xlsx");
    fs::write(&existing, b"pre-existing output")?;
    let occupied_directory = output_dir.join("source_1.xlsx");
    fs::create_dir(&occupied_directory)?;
    let marker = occupied_directory.join("keep.txt");
    fs::write(&marker, b"keep this folder")?;
    let original = fs::read(&source)?;
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1")
        .args(["convert-excel", "--engine", "xls-simple-full", "--config"])
        .arg(&config)
        .arg("--output-dir")
        .arg(&output_dir)
        .args(["--log-view", "developer"])
        .args([&bad, &source])
        .output()?;
    let report = output_json(&output)?;
    assert_eq!(report["converted"], 1, "{report}");
    assert_eq!(report["failed"], 1, "{report}");
    assert_eq!(report["items"][0]["status"], "failed");
    assert!(report["items"][0]["output"].is_null());
    let saved = output_dir.join("source_2.xlsx");
    assert!(saved.is_file());
    assert_eq!(report["items"][1]["status"], "converted");
    let reported_output = report["items"][1]["output"]
        .as_str()
        .context("missing reported conversion output")?;
    assert_eq!(Path::new(reported_output).file_name(), saved.file_name());
    let source_book = read_workbook(&source)?;
    let saved_book = read_workbook(&saved)?;
    assert_eq!(source_book.sheets.len(), saved_book.sheets.len());
    assert!(source_book
        .sheets
        .iter()
        .map(|sheet| &sheet.name)
        .eq(saved_book.sheets.iter().map(|sheet| &sheet.name)));
    assert_eq!(fs::read(existing)?, b"pre-existing output");
    assert_eq!(fs::read(marker)?, b"keep this folder");
    assert_eq!(fs::read(source)?, original);
    assert_eq!(fs::read(bad)?, b"not a workbook");
    assert!(!output_dir.join("bad.xlsx").exists());
    Ok(())
}

#[test]
fn convert_excel_xls_simple_full_reports_blocked_output_folder_and_continues() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let blocked_dir = root.path().join("blocked");
    let available_dir = root.path().join("available");
    fs::create_dir(&blocked_dir)?;
    fs::create_dir(&available_dir)?;
    let original = fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls"),
    )?;
    let blocked = blocked_dir.join("source.xls");
    let available = available_dir.join("source.xls");
    fs::write(&blocked, &original)?;
    fs::write(&available, &original)?;
    let occupying_file = blocked_dir.join("xlsx");
    fs::write(&occupying_file, b"keep this file")?;

    let result = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1")
        .args(["convert-excel", "--engine", "xls-simple-full", "--config"])
        .arg(&config)
        .args([&blocked, &available])
        .output()?;
    let report = output_json(&result)?;
    assert_eq!(report["converted"], 1, "{report}");
    assert_eq!(report["failed"], 1, "{report}");
    let failed = &report["items"][0];
    assert_eq!(failed["status"], "failed", "{report}");
    assert!(failed["output"].is_null(), "{report}");
    assert!(failed["detail"]
        .as_str()
        .is_some_and(|detail| detail.contains("无法创建输出目录")));
    assert!(available_dir.join("xlsx").join("source.xlsx").is_file());
    assert_eq!(fs::read(occupying_file)?, b"keep this file");
    assert_eq!(fs::read(blocked)?, original);
    assert_eq!(fs::read(available)?, original);
    Ok(())
}

#[test]
fn conversion_cli_records_empty_scan_and_preparation_failure_reasons() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let inputs = root.path().join("inputs");
    fs::create_dir(&inputs)?;
    fs::write(inputs.join("not-a-workbook.txt"), "text")?;

    let empty = run_convert_excel_cli(
        &config,
        &inputs,
        &root.path().join("output"),
        "native",
        "user",
    )?;
    assert!(empty.status.success(), "{}", stderr(&empty));
    assert!(stderr(&empty).contains("没有找到可转换的文件"));
    assert_eq!(output_json(&empty)?["converted"], 0);

    let occupied = root.path().join("output-is-a-file");
    fs::write(&occupied, "existing file")?;
    let failed = run_convert_excel_cli(&config, &inputs, &occupied, "native", "user")?;
    assert!(!failed.status.success());
    assert!(stderr(&failed).contains("无法创建转换输出目录"));
    assert_eq!(fs::read_to_string(&occupied)?, "existing file");
    let log_dir = root.path().join("logs");
    let reports = fs::read_dir(&log_dir)?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .filter(|path| path.to_string_lossy().ends_with(".run.json"))
        .map(|path| -> Result<Value> { Ok(serde_json::from_slice(&fs::read(path)?)?) })
        .collect::<Result<Vec<_>>>()?;
    let failure = reports
        .iter()
        .find(|report| report["overall_status"] == "FAILED")
        .context("missing conversion failure report")?;
    assert!(
        failure["error_summary"]["message"]
            .as_str()
            .is_some_and(|message| message.contains("无法创建转换输出目录"))
    );
    let diagnostic = fs::read_to_string(log_dir.join(
        failure["diagnostic_log_path"]
            .as_str()
            .context("missing diagnostic log")?,
    ))?;
    assert!(diagnostic.contains("无法创建转换输出目录") && diagnostic.contains("error_chain"));
    Ok(())
}

#[test]
fn conversion_cli_rejects_xlsx_payload_mislabeled_as_et() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    fs::create_dir_all(&sources)?;
    let xlsx = sources.join("source.xlsx");
    create_source_workbook(&xlsx, "Other")?;
    let mislabeled_et = sources.join("mislabeled.et");
    fs::copy(&xlsx, &mislabeled_et)?;
    let source_before = fs::read(&mislabeled_et)?;
    let output_dir = root.path().join("output");

    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("convert-excel")
        .arg("--config")
        .arg(&config)
        .arg("--to")
        .arg("xlsx")
        .arg("--engine")
        .arg("com")
        .arg("--output-dir")
        .arg(&output_dir)
        .arg("--log-view")
        .arg("developer")
        .arg(&mislabeled_et)
        .output()?;

    let report = output_json(&output)?;
    assert_eq!(report["converted"], 0);
    assert_eq!(report["failed"], 1);
    assert_eq!(report["items"][0]["status"], "failed");
    assert!(report["items"][0]["detail"]
        .as_str()
        .unwrap_or_default()
        .contains("refusing extension-only conversion"));
    assert!(!report["items"][0]["detail"]
        .as_str()
        .unwrap_or_default()
        .contains("engine is unavailable"));
    assert!(!output_dir.join("mislabeled.xlsx").exists());
    assert_eq!(fs::read(&mislabeled_et)?, source_before);
    Ok(())
}

#[cfg(windows)]
#[test]
fn conversion_cli_normalizes_biff_xls_content_with_xlsx_suffix_via_com_save_as() -> Result<()> {
    if !spreadsheet_com_available() {
        eprintln!("skipping: no Excel/WPS spreadsheet COM available for this host");
        return Ok(());
    }
    let root = TestDirectory::new()?;
    let input = root.path().join("renamed-legacy-xls.xlsx");
    let output_path = root.path().join("normalized.xlsx");
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls");
    let worker =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("python/pywin32_excel_conversion_worker.py");
    let python = Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .context("pytools-core manifest must have a repository parent")?
        .join("dist/python/python.exe");
    if !python.is_file() {
        eprintln!("skipping: bundled Python runtime is unavailable for the COM worker");
        return Ok(());
    }
    fs::copy(&fixture, &input)?;
    let source_before = fs::read(&input)?;

    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["convert-file", "--input"])
        .arg(&input)
        .args(["--output"])
        .arg(&output_path)
        .args(["--to", "xlsx", "--engine", "pywin32"])
        .env("PYTOOLS_COM_WORKER", &worker)
        .env("PYTOOLS_COM_PYTHON", &python)
        .output()?;
    assert!(
        output.status.success(),
        "renamed legacy XLS should be opened as XLS and saved as XLSX: {}",
        stderr(&output)
    );
    let report: Value = serde_json::from_slice(&output.stdout)?;
    assert_eq!(report["status"], "converted", "{report}");
    assert_eq!(report["validation"]["verified"], true, "{report}");
    assert!(
        matches!(
            report["validation"]["source_file_format"].as_i64(),
            Some(39 | 43 | 56)
        ),
        "COM must identify the source as a legacy BIFF Excel workbook: {report}"
    );
    let converted_bytes = fs::read(&output_path)?;
    assert!(converted_bytes.starts_with(b"PK\x03\x04"));
    assert!(!read_workbook(&output_path)?.sheets.is_empty());
    assert_eq!(
        fs::read(&input)?,
        source_before,
        "source copy must remain unchanged"
    );
    Ok(())
}

#[test]
#[ignore = "requires Windows Office/WPS COM; run explicitly for PT-4-4 source-format regression"]
fn conversion_cli_converts_verified_biff_with_et_suffix_without_claiming_native_et() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    fs::create_dir_all(&sources)?;
    let xls_fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls");
    let mislabeled_et = sources.join("mislabeled.et");
    fs::copy(&xls_fixture, &mislabeled_et)?;
    let source_before = fs::read(&mislabeled_et)?;
    let output_dir = root.path().join("output");

    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("convert-excel")
        .arg("--config")
        .arg(&config)
        .arg("--to")
        .arg("xlsx")
        .arg("--engine")
        .arg("com")
        .arg("--output-dir")
        .arg(&output_dir)
        .arg("--log-view")
        .arg("off")
        .arg(&mislabeled_et)
        .output()?;

    let report = output_json(&output)?;
    // d6cc47b8 deliberately accepts BIFF carried in an .et suffix. Keep the
    // old rejection in the historical test capture; require explicit BIFF
    // evidence here and never present it as a verified native WPS workbook.
    assert_eq!(report["converted"], 1, "{report}");
    assert_eq!(report["failed"], 0, "{report}");
    let detail: Value = serde_json::from_str(
        report["items"][0]["detail"]
            .as_str()
            .context("conversion evidence missing")?,
    )?;
    assert_eq!(detail["validation"]["verified"], true);
    assert_eq!(detail["validation"]["source_content_kind"], "biff");
    assert_eq!(detail["validation"]["source_format_verified"], false);
    assert_eq!(detail["validation"]["source_extension"], "et");
    assert!(matches!(
        detail["validation"]["source_file_format"].as_i64(),
        Some(56 | 8 | 16)
    ));
    let converted = output_dir.join("mislabeled.xlsx");
    assert!(fs::read(&converted)?.starts_with(b"PK\x03\x04"));
    assert_eq!(
        read_workbook(&converted)?.sheets.len(),
        read_workbook(&xls_fixture)?.sheets.len()
    );
    assert_eq!(fs::read(&mislabeled_et)?, source_before);
    assert_eq!(fs::read_dir(&output_dir)?.count(), 1);
    Ok(())
}

#[cfg(windows)]
#[test]
#[ignore = "requires bundled Python; fake worker tests candidate rejection without starting Office"]
fn conversion_cli_does_not_publish_biff_with_et_suffix_without_content_evidence() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls");
    let source = root.path().join("unverified.et");
    fs::copy(&fixture, &source)?;
    let original = fs::read(&source)?;
    let candidate = root.path().join("worker-candidate.xlsx");
    create_source_workbook(&candidate, "Other")?;
    let worker = root.path().join("unverified-worker.py");
    fs::write(
        &worker,
        r#"
import json, os, shutil, sys
if '--version' in sys.argv:
    print('protocol=3 pywin32=synthetic')
    raise SystemExit(0)
print(json.dumps({'ready': True, 'protocol': 3}), flush=True)
for line in sys.stdin:
    request = json.loads(line)
    if request.get('op') in ('shutdown', 'close'):
        print(json.dumps({'ok': True}), flush=True)
        break
    assert request.get('op') == 'convert', request
    shutil.copyfile(os.environ['TEST_ET_CANDIDATE'], request['output'])
    # Deliberately omit source_content_kind. A generic success flag and BIFF
    # FileFormat alone must never authorize publication as native ET/BIFF.
    print(json.dumps({'ok': True, 'application': 'synthetic-no-Office', 'validation': {
        'verified': True, 'level': 'excel_com_sheet_order_and_formula_count',
        'source_file_format': 56, 'source_extension': 'et', 'source_format_verified': False
    }}), flush=True)
"#,
    )?;
    let python = Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .context("repository root missing")?
        .join("dist/python/python.exe");
    anyhow::ensure!(python.is_file(), "bundled test Python missing");
    let output_dir = root.path().join("output");
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["convert-excel", "--config"])
        .arg(&config)
        .args(["--engine", "com", "--output-dir"])
        .arg(&output_dir)
        .args(["--log-view", "off"])
        .arg(&source)
        .env("PYTOOLS_COM_PYTHON", python)
        .env("PYTOOLS_COM_WORKER", worker)
        .env("TEST_ET_CANDIDATE", candidate)
        .output()?;
    let report = output_json(&output)?;
    assert_eq!(report["converted"], 0, "{report}");
    assert_eq!(report["failed"], 1, "{report}");
    assert_eq!(report["items"][0]["status"], "failed");
    assert!(!output_dir.join("unverified.xlsx").exists());
    assert_eq!(fs::read_dir(&output_dir)?.count(), 0);
    assert_eq!(fs::read(&source)?, original);
    Ok(())
}

#[test]
#[ignore = "requires Windows Excel/WPS COM and the bundled pywin32 runtime; converts temporary copies through the V2 menu"]
fn conversion_menu_batch_uses_pywin32_and_preserves_sources() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    fs::create_dir_all(&sources)?;
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/timeline/wide_summary_elapsed_duration.xls");
    let first = sources.join("first.xls");
    let second = sources.join("second.xls");
    fs::copy(&fixture, &first)?;
    fs::copy(&fixture, &second)?;
    let source_bytes = [fs::read(&first)?, fs::read(&second)?];

    let input = format!(
        "4\n4\n1\n4\n1\n{};{}\n0\n0\n",
        first.display(),
        second.display()
    );
    let mut child = menu_command(&config);
    child.arg("--log-view").arg("developer");
    let output = finish_menu(child, &input)?;
    assert!(
        output.status.success(),
        "conversion menu failed: stdout={} stderr={}",
        String::from_utf8_lossy(&output.stdout),
        stderr(&output)
    );

    let report = output_json(&output)?;
    assert_eq!(report["converted"], 2, "{report}");
    assert_eq!(report["failed"], 0, "{report}");
    let items = report["items"]
        .as_array()
        .context("conversion items missing")?;
    assert_eq!(items.len(), 2);
    for (index, item) in items.iter().enumerate() {
        assert_eq!(item["status"], "converted");
        let detail: Value = serde_json::from_str(
            item["detail"]
                .as_str()
                .context("conversion detail missing")?,
        )?;
        assert_eq!(detail["com_bridge"], "pywin32");
        assert_eq!(detail["com_application"], "Excel.Application");
        let output_path = PathBuf::from(
            item["output"]
                .as_str()
                .context("converted output path missing")?,
        );
        assert!(output_path.is_file(), "{}", output_path.display());
        assert_eq!(fs::read([&first, &second][index])?, source_bytes[index]);
    }

    let history_path = PathBuf::from(
        report["run_history_path"]
            .as_str()
            .context("conversion run history path missing")?,
    );
    let history: Value = serde_json::from_slice(&fs::read(history_path)?)?;
    assert!(history["actual_engines"]
        .as_array()
        .is_some_and(|engines| engines
            .iter()
            .any(|engine| engine == "Microsoft Excel COM (pywin32)")));
    Ok(())
}

#[test]
#[ignore = "requires Windows Office/WPS COM and a verified native ET fixture; set PYTOOLS_NATIVE_ET_FIXTURE"]
fn conversion_cli_converts_verified_native_et_and_preserves_source() -> Result<()> {
    let fixture = env::var_os("PYTOOLS_NATIVE_ET_FIXTURE")
        .context("set PYTOOLS_NATIVE_ET_FIXTURE to a verified native ET workbook")?;
    let fixture = PathBuf::from(fixture);
    let fixture_before = fs::read(&fixture)?;
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    fs::create_dir_all(&sources)?;
    let native_et = sources.join("native.et");
    fs::copy(&fixture, &native_et)?;
    let source_before = fs::read(&native_et)?;
    let output_dir = root.path().join("output");

    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("convert-excel")
        .arg("--config")
        .arg(&config)
        .arg("--to")
        .arg("xlsx")
        .arg("--engine")
        .arg("com")
        .arg("--output-dir")
        .arg(&output_dir)
        .arg("--log-view")
        .arg("off")
        .arg(&native_et)
        .output()?;

    assert!(
        output.status.success(),
        "native ET CLI conversion failed: {}",
        stderr(&output)
    );
    let report = output_json(&output)?;
    assert_eq!(report["converted"], 1);
    assert_eq!(report["failed"], 0);
    assert_eq!(report["items"][0]["status"], "converted");
    let detail = report["items"][0]["detail"]
        .as_str()
        .context("successful ET conversion omitted its sidecar report")?;
    let sidecar_report: Value = serde_json::from_str(detail)?;
    assert_eq!(sidecar_report["status"], "converted");
    assert_eq!(sidecar_report["engine"], "pywin32");
    assert_eq!(sidecar_report["validation"]["source_format_verified"], true);
    assert_eq!(sidecar_report["validation"]["source_extension"], "et");
    assert_eq!(sidecar_report["validation"]["source_file_format"], 65521);
    assert_eq!(
        sidecar_report["validation"]["level"],
        "excel_com_sheet_order_and_formula_count"
    );

    let converted = output_dir.join("native.xlsx");
    let reported_output = PathBuf::from(
        report["items"][0]["output"]
            .as_str()
            .context("successful ET conversion omitted its output path")?,
    );
    assert_eq!(reported_output, converted);
    assert!(
        converted.is_file(),
        "validated XLSX output was not published"
    );
    let workbook = read_workbook(&converted)?;
    assert!(
        !workbook.sheets.is_empty(),
        "converted workbook has no sheets"
    );
    assert_eq!(fs::read(&native_et)?, source_before);
    assert_eq!(fs::read(&fixture)?, fixture_before);
    assert_eq!(fs::read_dir(&output_dir)?.count(), 1);
    Ok(())
}

#[test]
fn conversion_menu_and_cli_emit_redacted_dual_view_progress() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    let log_dir = root.path().join("logs");
    fs::create_dir_all(&sources)?;

    let user_source = sources.join("user-private-report.csv");
    fs::write(&user_source, "Region,Value\nNorth,17\n")?;
    let user_output_dir = root.path().join("user-output");
    let user = run_convert_excel_cli(&config, &user_source, &user_output_dir, "native", "user")?;
    assert!(
        user.status.success(),
        "user conversion failed: {}",
        stderr(&user)
    );
    assert!(user_output_dir.join("user-private-report.xlsx").is_file());
    let user_stderr = stderr(&user);
    assert!(!user_stderr.contains("已发现 1 个待处理文件"));
    assert!(!user_stderr.contains("正在检查"));
    assert!(!user_stderr.contains("已转换为"));
    assert!(!user_stderr.contains("user-private-report.csv"));
    assert!(
        !user_stderr.contains(&sources.display().to_string()),
        "user view must not expose the absolute source path: {user_stderr}"
    );
    let user_report = output_json(&user)?;
    let unified_path = PathBuf::from(
        user_report["run_summary_path"]
            .as_str()
            .context("unified summary path missing")?,
    );
    let unified: Value = serde_json::from_slice(&fs::read(unified_path)?)?;
    assert_eq!(unified["run_id"], user_report["run_id"]);
    assert_eq!(unified["overall_status"], "SUCCESS");
    assert_eq!(unified["input_stats"]["selected"], 1);
    assert_eq!(unified["input_stats"]["succeeded"], 1);
    let events_path = log_dir.join(
        unified["diagnostic_log_path"]
            .as_str()
            .context("diagnostic path missing")?,
    );
    let structured = fs::read_to_string(events_path)?;
    let lines = structured
        .lines()
        .map(serde_json::from_str::<Value>)
        .collect::<std::result::Result<Vec<_>, _>>()?;
    assert!(lines
        .iter()
        .all(|event| event["run_id"] == unified["run_id"]));
    assert!(lines
        .iter()
        .any(|event| event["file_name"] == "user-private-report.csv"));

    let native_source = sources.join("native-private.csv");
    fs::write(&native_source, "Region,Value\nNorth,17\n")?;
    let native_output_dir = root.path().join("native-output");
    let native = run_convert_excel_cli(
        &config,
        &native_source,
        &native_output_dir,
        "native",
        "developer",
    )?;
    assert!(
        native.status.success(),
        "native conversion failed: {}",
        stderr(&native)
    );
    let native_report = output_json(&native)?;
    assert_eq!(native_report["converted"], 1);
    let native_history_path = PathBuf::from(
        native_report["run_history_path"]
            .as_str()
            .context("native conversion history path missing")?,
    );
    assert!(native_output_dir.join("native-private.xlsx").is_file());
    let native_history_bytes = fs::read(&native_history_path)?;
    let native_history_text = String::from_utf8_lossy(&native_history_bytes);
    // 历史仍不得写入绝对路径；文件名与结构化事件的 file_name 字段一致，
    // 按规范第 62 行允许出现在开发者视图中，便于定位。
    assert!(!native_history_text.contains(&native_source.display().to_string()));
    assert!(native_history_text.contains("native-private.csv"));
    let native_history: Value = serde_json::from_slice(&native_history_bytes)?;
    assert_eq!(native_history["feature_id"], "PT-4-2");
    assert!(native_history["actual_engines"]
        .as_array()
        .context("actual engine list missing")?
        .iter()
        .any(|engine| engine == "csv + rust_xlsxwriter"));
    let native_events = native_history["events"]
        .as_array()
        .context("events missing")?;
    assert!(native_events.iter().any(|event| {
        event["phase"] == "convert_file"
            && event["status"] == "completed"
            && event["actual_engine"] == "csv + rust_xlsxwriter"
            && event["components"].as_array().is_some_and(|components| {
                components
                    .iter()
                    .any(|component| component == "rust_xlsxwriter")
            })
            && event["stage_elapsed_ms"].is_number()
            && event["total_elapsed_ms"].is_number()
    }));
    assert!(stderr(&native).contains("\"feature_id\":\"PT-4-2\""));

    let off_source = sources.join("off-private.csv");
    fs::write(&off_source, "Region,Value\nSouth,19\n")?;
    let off_output_dir = root.path().join("off-output");
    let history_count = fs::read_dir(&log_dir)?.count();
    let off = run_convert_excel_cli(&config, &off_source, &off_output_dir, "native", "off")?;
    assert!(
        off.status.success(),
        "off conversion failed: {}",
        stderr(&off)
    );
    assert!(off_output_dir.join("off-private.xlsx").is_file());
    assert!(
        stderr(&off).is_empty(),
        "off view must not write stderr: {}",
        stderr(&off)
    );
    assert_eq!(fs::read_dir(&log_dir)?.count(), history_count);

    let failed_source = sources.join("private-needs-engine.xls");
    fs::write(&failed_source, b"synthetic legacy workbook")?;
    let before = fs::read(&failed_source)?;
    let failed =
        run_action_with_engines_disabled_and_log_view(&config, 2, 1, &failed_source, "developer")?;
    assert!(
        failed.status.success(),
        "interactive conversion failure should not close the menu: {}",
        stderr(&failed)
    );
    assert!(stderr(&failed).contains("private-needs-engine.xls"));
    assert_eq!(fs::read(&failed_source)?, before);
    let failed_report = output_json(&failed)?;
    assert_eq!(failed_report["failed"], 1);
    let failed_history_path = PathBuf::from(
        failed_report["run_history_path"]
            .as_str()
            .context("failed conversion history path missing")?,
    );
    let failed_history_bytes = fs::read(&failed_history_path)?;
    let failed_history_text = String::from_utf8_lossy(&failed_history_bytes);
    assert!(!failed_history_text.contains(&failed_source.display().to_string()));
    assert!(!failed_history_text.contains("private-needs-sidecar.xls"));
    let failed_history: Value = serde_json::from_slice(&failed_history_bytes)?;
    assert_eq!(failed_history["status"], "failed");
    assert!(failed_history["events"].as_array().is_some_and(|events| {
        events.iter().any(|event| {
            event["status"] == "failed"
                && event["error_type"] == "conversion_failed"
                && event["actual_engine"].is_null()
                && event["input_index"] == 1
        })
    }));

    Ok(())
}

#[test]
fn excel_open_repair_menu_repairs_copy_after_file_selection() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("source.xlsx");
    let mut workbook = rust_xlsxwriter::Workbook::new();
    workbook
        .add_worksheet()
        .set_name("预算（内部）")?
        .write_number(0, 0, 42.0)?;
    workbook
        .add_worksheet()
        .set_name("汇总")?
        .write_formula(0, 0, "预算（内部）!A1+1")?;
    workbook.save(&input)?;
    let original = fs::read(&input)?;

    let result = run_menu(&config, &format!("4\n7\n1\n{}\n0\n0\n", input.display()))?;
    assert!(result.status.success(), "{}", stderr(&result));
    assert_eq!(fs::read(&input)?, original);
    let output = root.path().join("source-Excel修复.xlsx");
    assert!(output.is_file(), "{}", stderr(&result));
    let repaired = read_workbook(&output)?;
    assert_eq!(repaired.sheets[1].formulas["A1"], "'预算（内部）'!A1+1");
    Ok(())
}

#[test]
fn sheet_rename_menu_executes_openpyxl_after_file_selection() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("rename-confirmed.xlsx");
    create_source_workbook(&input, "OldSheet")?;
    let capability = root.path().join("passed-sheet-rename.json");
    write_sheet_rename_capability(&config, &input, &capability)?;
    let original = fs::read(&input)?;

    let result = run_sheet_rename_menu(&config, &capability, Some(&input))?;
    assert!(
        result.status.success(),
        "menu execution failed: {}",
        stderr(&result)
    );
    assert!(String::from_utf8_lossy(&result.stdout).contains("将直接修改所选源工作簿"));
    assert!(!String::from_utf8_lossy(&result.stdout).contains("使用 openpyxl"));
    let stdout = String::from_utf8_lossy(&result.stdout);
    assert!(
        stderr(&result).contains("已改名工作表数：1"),
        "expected a successful sheet-rename summary, got:\n{stdout}"
    );

    // 4-5 改为就地修改：源工作簿被改写，不再生成结果目录副本。
    assert_ne!(
        fs::read(&input)?,
        original,
        "in-place sheet rename must rewrite the source workbook"
    );
    let output_path = input.clone();
    assert!(output_path.is_file());
    assert_eq!(
        fs::canonicalize(&output_path)?,
        fs::canonicalize(&input)?,
        "output must be the source workbook itself"
    );
    let workbook = read_workbook(&output_path)?;
    let names = workbook
        .sheets
        .iter()
        .map(|sheet| sheet.name.as_str())
        .collect::<Vec<_>>();
    assert_eq!(names, ["Data", "NewSheet"]);
    assert_eq!(
        workbook.sheets[0]
            .values
            .get("A1")
            .and_then(|value| value.get("value"))
            .and_then(Value::as_str),
        Some("Bank")
    );
    Ok(())
}

#[test]
fn sheet_rename_menu_cancel_keeps_the_source_and_writes_no_plan_or_copy() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("rename-declined.xlsx");
    create_source_workbook(&input, "OldSheet")?;
    let capability = root.path().join("passed-sheet-rename.json");
    write_sheet_rename_capability(&config, &input, &capability)?;
    let original = fs::read(&input)?;

    let result = run_sheet_rename_menu(&config, &capability, None)?;
    assert!(
        result.status.success(),
        "menu cancellation failed: {}",
        stderr(&result)
    );
    let stdout = String::from_utf8_lossy(&result.stdout);
    assert!(stdout.contains("[已取消]"));
    assert_eq!(fs::read(&input)?, original);
    let plans = find_files_with_extension(&root.path().join("output"), "json")?;
    assert!(plans.is_empty());
    assert!(!root.path().join("PyTools_Sheet改名结果").exists());
    Ok(())
}

#[test]
fn sheet_rename_menu_without_capability_can_be_cancelled() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("rename-no-capability.xlsx");
    create_source_workbook(&input, "OldSheet")?;
    let original = fs::read(&input)?;

    let result = run_menu(&config, "4\n5\n3\n1\n0\n0\n0\n")?;
    assert!(result.status.success(), "menu failed: {}", stderr(&result));
    let stdout = String::from_utf8_lossy(&result.stdout);
    assert!(stdout.contains("[已取消]"));
    assert!(!stdout.contains("Sheet 改名计划="));
    assert_eq!(fs::read(&input)?, original);
    assert!(find_files_with_extension(&root.path().join("output"), "json")?.is_empty());
    assert!(!root.path().join("PyTools_Sheet改名结果").exists());
    Ok(())
}

#[test]
fn sheet_rename_openpyxl_does_not_require_excel_com() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("rename-engine-disabled.xlsx");
    create_source_workbook(&input, "OldSheet")?;
    let mut child = menu_command(&config);
    child.env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1");
    let result = finish_menu(
        child,
        &format!("4\n5\n3\n1\n{}\n0\n0\n", input.display()),
    )?;
    assert!(result.status.success());
    let stdout = String::from_utf8_lossy(&result.stdout);
    assert!(!stdout.contains("使用 openpyxl"));
    assert!(stderr(&result).contains("已改名工作表数：1"), "{stdout}");
    let workbook = read_workbook(&input)?;
    assert!(workbook.sheets.iter().any(|sheet| sheet.name == "NewSheet"));
    assert!(!root.path().join("PyTools_Sheet改名结果").exists());
    Ok(())
}

#[cfg(windows)]
#[test]
#[ignore = "requires the verified Windows Worker from REA report 597"]
fn unified_worker_renames_sheet_with_formula_and_cache_via_menu() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("改名 副本.xlsx");
    let mut workbook = rust_xlsxwriter::Workbook::new();
    workbook.add_worksheet().set_name("OldSheet")?.write_number(0, 0, 42.0)?;
    workbook.add_worksheet().set_name("Data")?.write_formula(
        0, 0, rust_xlsxwriter::Formula::new("OldSheet!A1").set_result("42"),
    )?;
    workbook.define_name("SampleName", "=OldSheet!$A$1")?;
    workbook.save(&input)?;
    let result = finish_menu(
        menu_command(&config),
        &format!("4\n5\n2\n1\n{}\n0\n0\n", input.display()),
    )?;
    assert!(result.status.success(), "{}", stderr(&result));
    assert!(stderr(&result).contains("已改名工作表数：1"), "{}", stderr(&result));
    let saved = read_workbook(&input)?;
    assert_eq!(saved.sheets[0].name, "NewSheet");
    assert!(saved.sheets[1].formulas["A1"].contains("NewSheet"));
    assert_eq!(saved.sheets[1].values["A1"]["value"], 42.0);
    let names = excel_reader::read_defined_names(&input)?;
    assert!(names.iter().any(|name| name.name == "SampleName" && name.raw_reference.contains("NewSheet")));
    Ok(())
}

#[test]
fn sheet_rename_legacy_capability_does_not_route_to_umya() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("rename-legacy-formula.xlsx");
    let capability = root.path().join("capability.json");
    let mut book = rust_xlsxwriter::Workbook::new();
    book.add_worksheet()
        .set_name("OldSheet")?
        .write_number(0, 0, 42.0)?;
    book.add_worksheet()
        .set_name("Data")?
        .write_formula(0, 0, "=OldSheet!A1")?;
    book.save(&input)?;
    write_sheet_rename_capability(&config, &input, &capability)?;
    let original = fs::read(&input)?;
    let result = run_sheet_rename_menu(&config, &capability, Some(&input))?;
    assert!(result.status.success(), "{}", stderr(&result));
    assert!(!String::from_utf8_lossy(&result.stdout).contains("使用 openpyxl"));
    let stdout = String::from_utf8_lossy(&result.stdout);
    assert!(
        stderr(&result).contains("已改名工作表数：1"),
        "expected a successful sheet-rename summary, got:\n{stdout}"
    );
    assert_ne!(fs::read(&input)?, original);
    let workbook = read_workbook(&input)?;
    assert_eq!(
        workbook.sheets[1].formulas.get("A1").map(String::as_str),
        Some("NewSheet!A1")
    );
    Ok(())
}

#[cfg(windows)]
#[test]
fn sheet_rename_menu_excel_updates_cross_sheet_formula() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let input = root.path().join("rename-excel.xlsx");
    let raw_input = root.path().join("rename-excel-raw.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let old_sheet = book.add_worksheet();
    old_sheet.set_name("OldSheet")?;
    old_sheet.write_number(0, 0, 42.0)?;
    // This value changes by one ULP after an openpyxl save/load round trip.
    // 4-5 must tolerate that representation drift while rejecting real edits.
    let round_trip_value = 60_735.415_594_000_006;
    old_sheet.write_number(6, 2, round_trip_value)?;
    old_sheet.write_string(7, 3, "empty-marker")?;
    let data = book.add_worksheet();
    data.set_name("Data")?;
    data.write_formula(
        0,
        0,
        rust_xlsxwriter::Formula::new("OldSheet!A1").set_result("42"),
    )?;
    book.define_name("SampleName", "=OldSheet!$A$1")?;
    book.save(&raw_input)?;
    inject_empty_inline_string(&raw_input, &input, "xl/worksheets/sheet1.xml", "D8")?;
    let source_before = fs::read(&input)?;
    let manifest = Path::new(env!("CARGO_MANIFEST_DIR"));
    let mut child = menu_command(&config);
    child.env(
        "PYTOOLS_COM_WORKER",
        manifest.join("python/pywin32_excel_conversion_worker.py"),
    );
    child.env(
        "PYTOOLS_COM_PYTHON",
        manifest.parent().unwrap().join("dist/python/python.exe"),
    );
    let result = finish_menu(
        child,
        &format!("4\n5\n3\n1\n{}\n0\n0\n", input.display()),
    )?;
    assert!(result.status.success(), "{}", stderr(&result));
    assert!(
        fs::read(&input)? != source_before,
        "source not updated; stdout={} stderr={}",
        String::from_utf8_lossy(&result.stdout),
        stderr(&result)
    );
    let workbook = read_workbook(&input)?;
    assert_eq!(
        workbook
            .sheets
            .iter()
            .map(|s| s.name.as_str())
            .collect::<Vec<_>>(),
        ["NewSheet", "Data"]
    );
    assert!(workbook.sheets[1].formulas["A1"].contains("NewSheet"));
    let rewritten_value = workbook.sheets[0]
        .values
        .get("C7")
        .and_then(|value| value.get("value"))
        .and_then(Value::as_f64)
        .context("renamed workbook lost C7 numeric value")?;
    assert!(
        (rewritten_value - round_trip_value).abs() <= 1e-15 * round_trip_value.abs(),
        "C7 changed outside the allowed float serialization tolerance: {round_trip_value:?} -> {rewritten_value:?}"
    );

    let mut archive = zip::ZipArchive::new(fs::File::open(&input)?)?;
    let mut sheet_xml = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")?
        .read_to_string(&mut sheet_xml)?;
    let sheet = roxmltree::Document::parse(&sheet_xml)?;
    let empty_cell = sheet
        .descendants()
        .find(|node| node.tag_name().name() == "c" && node.attribute("r") == Some("D8"))
        .context("renamed workbook lost explicit empty-string cell D8")?;
    assert_eq!(empty_cell.attribute("t"), Some("inlineStr"));
    let empty_text = empty_cell
        .descendants()
        .find(|node| node.tag_name().name() == "t")
        .context("empty-string cell has no text node")?;
    assert!(empty_text.text().map_or(true, str::is_empty));

    let mut archive = zip::ZipArchive::new(fs::File::open(&input)?)?;
    let mut sheet_xml = String::new();
    archive
        .by_name("xl/worksheets/sheet2.xml")?
        .read_to_string(&mut sheet_xml)?;
    let sheet = roxmltree::Document::parse(&sheet_xml)?;
    let formula_cell = sheet
        .descendants()
        .find(|node| node.tag_name().name() == "c" && node.attribute("r") == Some("A1"))
        .context("renamed workbook lost formula cell Data!A1")?;
    assert_eq!(
        formula_cell
            .children()
            .find(|node| node.tag_name().name() == "v")
            .and_then(|node| node.text()),
        Some("42"),
        "sheet rename must preserve the formula's existing cached result"
    );
    let names = excel_reader::read_defined_names(&input)?;
    assert!(names
        .iter()
        .any(|name| name.name == "SampleName" && name.raw_reference.contains("NewSheet")));
    Ok(())
}

#[test]
fn file_sort_menu_supports_user_developer_and_off_progress_views() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    fs::create_dir_all(&sources)?;
    let log_dir = root.path().join("logs");

    let user_source = sources.join("sort-user-payload.txt");
    fs::write(&user_source, b"user view")?;
    let user = run_action_with_log_view(&config, 9, 1, &user_source, "user")?;
    assert!(user.status.success(), "user view failed: {}", stderr(&user));
    assert!(sources.join("1_sort-user-payload.txt").is_file());
    let user_stderr = stderr(&user);
    assert!(!user_stderr.contains("正在读取文件排序配置"));
    assert!(!user_stderr.contains("已处理 1/1 个文件"));
    assert!(user_stderr.contains("结果 总耗时="), "{user_stderr}");
    assert!(!user_stderr.contains(&user_source.display().to_string()));
    assert!(!user_stderr.contains("sort-user-payload"));
    assert!(user_stderr.contains("实际改名数：1"), "{user_stderr}");
    // user 视图同样保存统一运行记录（1 个 .run.json + 1 个 .jsonl 事件日志）。
    assert_eq!(fs::read_dir(&log_dir)?.count(), 3);
    let reports = fs::read_dir(log_dir.join("run-diagnostics"))?.collect::<std::io::Result<Vec<_>>>()?;
    assert_eq!(reports.len(), 1);
    let shareable = fs::read_to_string(reports[0].path())?;
    assert!(!shareable.contains("sort-user-payload"));

    let developer_source = sources.join("1_sort-developer-payload.txt");
    fs::write(&developer_source, b"developer view")?;
    let developer = run_action_with_log_view(&config, 10, 1, &developer_source, "developer")?;
    assert!(
        developer.status.success(),
        "developer view failed: {}",
        stderr(&developer)
    );
    assert!(sources.join("sort-developer-payload.txt").is_file());
    let developer_report = output_json(&developer)?;
    let history_path = PathBuf::from(
        developer_report["run_history_path"]
            .as_str()
            .context("developer run-history path missing")?,
    );
    let history_bytes = fs::read(&history_path)?;
    let history_text = String::from_utf8_lossy(&history_bytes);
    assert!(!history_text.contains(&developer_source.display().to_string()));
    assert!(!history_text.contains("sort-developer-payload"));
    let history: Value = serde_json::from_slice(&history_bytes)?;
    let events = history["events"].as_array().context("events missing")?;
    assert!(history["total_elapsed_ms"].is_number());
    assert!(events
        .iter()
        .any(|event| event["phase"] == "configuration_read"));
    assert!(events
        .iter()
        .any(|event| event["phase"] == "file_processing"));
    assert!(events.iter().any(|event| event["phase"] == "report_write"));
    assert!(events.iter().any(|event| event["phase"] == "task"));
    for engine in ["Calamine", "RustFilesystem", "rust_xlsxwriter"] {
        assert!(
            events.iter().any(|event| event["actual_engine"] == engine),
            "missing engine event for {engine}"
        );
    }
    assert!(events.iter().all(|event| event["elapsed_ms"].is_number()));
    let missing_stage_timing = events
        .iter()
        .filter(|event| event["status"] == "completed" || event["status"] == "failed")
        .filter(|event| !event["stage_elapsed_ms"].is_number())
        .collect::<Vec<_>>();
    assert!(
        missing_stage_timing.is_empty(),
        "events missing stage timings: {}",
        serde_json::to_string(&missing_stage_timing)?
    );
    assert!(stderr(&developer).contains("\"feature_id\":\"PT-4-10\""));

    let logs_before_off = fs::read_dir(&log_dir)?.count();
    let off_source = sources.join("sort-off-payload.txt");
    fs::write(&off_source, b"off view")?;
    let off = run_action_with_log_view(&config, 9, 1, &off_source, "off")?;
    assert!(off.status.success(), "off view failed: {}", stderr(&off));
    assert!(sources.join("1_sort-off-payload.txt").is_file());
    assert!(
        stderr(&off).is_empty(),
        "off view must not write stderr: {}",
        stderr(&off)
    );
    assert_eq!(fs::read_dir(&log_dir)?.count(), logs_before_off);

    Ok(())
}

#[test]
fn workbook_content_naming_menu_logs_user_developer_and_off_views() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    fs::create_dir_all(&sources)?;
    let log_dir = root.path().join("logs");

    let user_source = sources.join("content-user.xlsx");
    create_source_workbook(&user_source, "Plain")?;
    let user_source_bytes = fs::read(&user_source)?;
    let user = run_action_with_log_view(&config, 5, 1, &user_source, "user")?;
    assert!(user.status.success(), "user view failed: {}", stderr(&user));
    let user_target = sources.join("Bank_content-user.xlsx");
    assert_eq!(fs::read(&user_target)?, user_source_bytes);
    let user_stdout = String::from_utf8_lossy(&user.stdout);
    let user_stderr = String::from_utf8_lossy(&user.stderr);
    // user 视图：分组摘要在 stderr，stdout 只保留菜单文本，不输出 JSON。
    assert!(user_stderr.contains("实际改名数：1"), "{user_stderr}");
    assert!(
        !user_stdout.contains("\"ok\""),
        "user view must not print JSON: {user_stdout}"
    );
    assert!(
        !user_stdout.contains("run_history_path"),
        "user view must not reference a run history path: {user_stdout}"
    );
    let user_stderr = stderr(&user);
    assert!(!user_stderr.contains("正在读取内容前缀配置"));
    assert!(!user_stderr.contains("已处理 1/1 个文件"));
    assert!(user_stderr.contains("结果 总耗时="), "{user_stderr}");
    assert!(!user_stderr.contains(&user_source.display().to_string()));
    assert!(!user_stderr.contains("content-user.xlsx"));
    // user 视图同样保存统一运行记录（1 个 .run.json）。
    assert_eq!(find_files_with_extension(&log_dir, "json")?.len(), 1);

    let developer_source = sources.join("content-developer.xlsx");
    create_source_workbook(&developer_source, "Plain")?;
    let developer_source_bytes = fs::read(&developer_source)?;
    let developer = run_action_with_log_view(&config, 5, 1, &developer_source, "developer")?;
    assert!(
        developer.status.success(),
        "developer view failed: {}",
        stderr(&developer)
    );
    let developer_target = sources.join("Bank_content-developer.xlsx");
    assert_eq!(fs::read(&developer_target)?, developer_source_bytes);
    let developer_report = output_json(&developer)?;
    assert_eq!(developer_report["ok"], 1);
    let history_path = PathBuf::from(
        developer_report["run_history_path"]
            .as_str()
            .context("content-prefix history path missing")?,
    );
    let history_bytes = fs::read(&history_path)?;
    let history_text = String::from_utf8_lossy(&history_bytes);
    assert!(!history_text.contains(&developer_source.display().to_string()));
    assert!(!history_text.contains("Bank_content-developer.xlsx"));
    assert!(!history_text.contains("content-developer.xlsx"));
    let history: Value = serde_json::from_slice(&history_bytes)?;
    assert_eq!(history["feature_id"], "PT-4-6");
    assert_eq!(history["function"], "rename-by-content");
    assert_eq!(history["status"], "succeeded");
    assert!(history["total_elapsed_ms"].is_number());
    let events = history["events"].as_array().context("events missing")?;
    assert!(events
        .iter()
        .any(|event| event["phase"] == "configuration_read"));
    assert!(events
        .iter()
        .any(|event| event["phase"] == "file_processing"));
    assert!(events.iter().any(|event| event["phase"] == "task"));
    assert_eq!(events.last().unwrap()["completed_files"], 1);
    for engine in ["Calamine", "Calamine + RustFilesystem"] {
        assert!(
            history["actual_engines"]
                .as_array()
                .context("actual_engines missing")?
                .iter()
                .any(|actual| actual == engine),
            "missing engine {engine}"
        );
    }
    for phase in ["configuration_read", "file_processing", "task"] {
        assert!(events.iter().any(|event| {
            event["phase"] == phase
                && event["status"] == "completed"
                && event["stage_elapsed_ms"].is_number()
        }));
    }
    assert!(stderr(&developer).contains("\"feature_id\":\"PT-4-6\""));

    let history_count = fs::read_dir(&log_dir)?.count();
    let off_source = sources.join("content-off.xlsx");
    create_source_workbook(&off_source, "Plain")?;
    let off = run_action_with_log_view(&config, 5, 1, &off_source, "off")?;
    assert!(off.status.success(), "off view failed: {}", stderr(&off));
    assert!(sources.join("Bank_content-off.xlsx").is_file());
    assert!(
        stderr(&off).is_empty(),
        "off view must not write stderr: {}",
        stderr(&off)
    );
    assert_eq!(fs::read_dir(&log_dir)?.count(), history_count);
    assert!(output_json(&off)?.get("run_history_path").is_none());

    Ok(())
}

#[test]
fn v2_file_menu_hides_cancelled_local_mapping() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let output = run_menu(&config, "4\n0\n0\n")?;
    assert!(output.status.success(), "menu failed: {}", stderr(&output));
    let menu = String::from_utf8_lossy(&output.stdout);
    assert!(menu.contains("机构提交完整性检查"));
    assert!(!menu.contains("局部文件名映射"));
    assert!(!menu.contains("取消内容前缀"));
    Ok(())
}

#[test]
fn batch_rename_menu_supports_user_developer_and_off_progress_views() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let sources = root.path().join("sources");
    fs::create_dir_all(&sources)?;
    let log_dir = root.path().join("logs");

    let user_dir = sources.join("user");
    fs::create_dir_all(&user_dir)?;
    let user_source = user_dir.join("Bank-user-report.txt");
    fs::write(&user_source, b"user rename")?;
    let user = run_action_with_log_view(&config, 1, 1, &user_source, "user")?;
    assert!(user.status.success(), "user view failed: {}", stderr(&user));
    assert!(user_dir
        .join("2026-10-24 B01 Example Bank Monthly.txt")
        .is_file());
    let user_stderr = stderr(&user);
    assert!(!user_stderr.contains("正在读取批量重命名配置"));
    assert!(!user_stderr.contains("已处理 1/1 个文件或目录"));
    assert!(user_stderr.contains("结果 总耗时="), "{user_stderr}");
    assert!(!user_stderr.contains(&user_source.display().to_string()));
    assert!(!user_stderr.contains("Bank-user-report"));
    let user_history_name = user_stderr
        .lines()
        .find_map(|line| line.split_once("运行记录：").map(|(_, path)| path.trim()))
        .context("unified rename summary missing")?;
    // user 视图仅显示可移植文件名；读取时需按配置的日志目录解析。
    let user_history_path = PathBuf::from(user_history_name);
    let user_history_path = if user_history_path.is_absolute() {
        user_history_path
    } else {
        log_dir.join(user_history_path)
    };
    let user_report: Value = serde_json::from_slice(&fs::read(&user_history_path)?)?;
    assert_eq!(user_report["input_stats"]["succeeded"], 1);
    assert_eq!(user_report["overall_status"], "SUCCESS");
    assert!(find_files_with_extension(&log_dir, "log")?.len() == 1);
    assert_eq!(find_files_with_extension(&log_dir, "json")?.len(), 1);

    let developer_dir = sources.join("developer");
    fs::create_dir_all(&developer_dir)?;
    let developer_source = developer_dir.join("Bank-developer-report.txt");
    fs::write(&developer_source, b"developer rename")?;
    let developer = run_action_with_log_view(&config, 1, 1, &developer_source, "developer")?;
    assert!(
        developer.status.success(),
        "developer view failed: {}",
        stderr(&developer)
    );
    let developer_report = output_json(&developer)?;
    assert_eq!(developer_report["ok"], 1);
    let history_path = PathBuf::from(
        developer_report["run_history_path"]
            .as_str()
            .context("developer run-history path missing")?,
    );
    let history_bytes = fs::read(&history_path)?;
    let history_text = String::from_utf8_lossy(&history_bytes);
    assert!(!history_text.contains(&developer_source.display().to_string()));
    assert!(!history_text.contains("Bank-developer-report"));
    let history: Value = serde_json::from_slice(&history_bytes)?;
    assert_eq!(history["feature_id"], "PT-4-1");
    assert!(history["total_elapsed_ms"].is_number());
    let events = history["events"].as_array().context("events missing")?;
    assert!(events
        .iter()
        .any(|event| event["phase"] == "configuration_read"));
    assert!(events
        .iter()
        .any(|event| event["phase"] == "file_processing"));
    assert!(events.iter().any(|event| event["phase"] == "task"));
    for engine in ["Calamine", "RustFilesystem"] {
        assert!(
            events.iter().any(|event| event["actual_engine"] == engine),
            "missing engine event for {engine}"
        );
    }
    assert!(events.iter().all(|event| {
        event["stage_elapsed_ms"].is_number() && event["total_elapsed_ms"].is_number()
    }));
    assert!(stderr(&developer).contains("\"feature_id\":\"PT-4-1\""));

    let json_count_before_off = find_files_with_extension(&log_dir, "json")?.len();
    let off_dir = sources.join("off");
    fs::create_dir_all(&off_dir)?;
    let off_source = off_dir.join("Bank-off-report.txt");
    fs::write(&off_source, b"off rename")?;
    let off = run_action_with_log_view(&config, 1, 1, &off_source, "off")?;
    assert!(off.status.success(), "off view failed: {}", stderr(&off));
    assert!(off_dir
        .join("2026-10-24 B01 Example Bank Monthly.txt")
        .is_file());
    assert!(
        stderr(&off).is_empty(),
        "off view must not write stderr: {}",
        stderr(&off)
    );
    assert_eq!(
        find_files_with_extension(&log_dir, "json")?.len(),
        json_count_before_off
    );

    Ok(())
}

#[test]
fn batch_rename_menu_persists_configuration_failure_log_without_touching_input() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config_without_rename_date(root.path())?;
    let source = root.path().join("Bank-preserve-report.txt");
    let source_bytes = b"keep source unchanged";
    fs::write(&source, source_bytes)?;

    let output = run_action_with_log_view(&config, 1, 1, &source, "user")?;
    assert!(!output.status.success());
    let user_message = stderr(&output);
    assert!(user_message.contains("批量重命名配置读取失败"));
    assert!(user_message.contains("缺少必要配置"));
    assert!(source.is_file());
    assert_eq!(fs::read(&source)?, source_bytes);

    let log_dir = root.path().join("logs");
    let logs = find_files_with_extension(&log_dir, "log")?;
    assert_eq!(logs.len(), 1);
    let log = fs::read_to_string(&logs[0])?;
    assert!(log.contains("[ERROR]"));
    assert!(log.contains("phase=configuration_read"));
    assert!(log.contains("error_type=configuration_error"));
    assert!(!log.contains(&source.display().to_string()));
    assert!(!log.contains("Bank-preserve-report"));
    Ok(())
}

fn create_config(root: &Path) -> Result<PathBuf> {
    create_config_with_rename_date(root, Some("2026-10-24"))
}

fn create_config_without_rename_date(root: &Path) -> Result<PathBuf> {
    create_config_with_rename_date(root, None)
}

fn create_config_with_rename_date(root: &Path, rename_date: Option<&str>) -> Result<PathBuf> {
    let config = root.join("config.xlsx");
    let output_dir = root.join("output");
    let log_dir = root.join("logs");
    fs::create_dir_all(&output_dir)?;
    fs::create_dir_all(&log_dir)?;
    let mut workbook = rust_xlsxwriter::Workbook::new();
    {
        let global = workbook.add_worksheet();
        global.set_name("全局配置")?;
        for (row, (key, value)) in [
            ("输入目录", root.to_string_lossy().into_owned()),
            ("输出目录", output_dir.to_string_lossy().into_owned()),
            ("日志目录", log_dir.to_string_lossy().into_owned()),
            ("excel目的格式", "xlsx".to_owned()),
            ("word目的格式", "docx".to_owned()),
        ]
        .iter()
        .enumerate()
        {
            global.write_string(row as u32, 0, *key)?;
            global.write_string(row as u32, 1, value)?;
        }
    }
    {
        let rename = workbook.add_worksheet();
        rename.set_name("重命名配置")?;
        for (column, header) in [
            (0, "简称"),
            (1, "全称"),
            (3, "代码"),
            (4, "全称(代码映射)"),
            (6, "键"),
            (7, "值"),
            (9, "原表名"),
            (10, "新表名"),
            (12, "原文件名片段"),
            (13, "新文件名片段"),
            (14, "内容重命名启用"),
            (15, "内容重命名取值规则"),
            (16, "备注"),
        ] {
            rename.write_string(0, column, header)?;
        }
        for (column, value) in [
            (0, "Bank"),
            (1, "Example Bank"),
            (3, "B01"),
            (4, "Example Bank"),
            (6, "数据日期"),
            (9, "OldSheet"),
            (10, "NewSheet"),
            (12, "before"),
            (13, "after"),
            (14, "是"),
            (15, "Data@A1"),
        ] {
            rename.write_string(1, column, value)?;
        }
        if let Some(rename_date) = rename_date {
            rename.write_string(1, 7, rename_date)?;
        }
        rename.write_string(2, 6, "报表名称")?;
        rename.write_string(2, 7, "Monthly")?;
    }
    {
        let submission = workbook.add_worksheet();
        submission.set_name("提交检查配置")?;
        for (column, header) in [
            "是否启用",
            "日期关键词",
            "县区关键词",
            "机构关键词",
            "备用关键词",
            "备注",
        ]
        .iter()
        .enumerate()
        {
            submission.write_string(0, column as u16, *header)?;
        }
        let rules = [
            ["是", "2026", "Area", "Bank", "", "base rule"],
            ["是", "2026", "Area", "Bank", "multi", "second rule"],
            ["是", "2026", "Missing", "Bank", "", "missing rule"],
            ["否", "disabled", "Area", "Bank", "", "ignored rule"],
        ];
        for (row, values) in rules.iter().enumerate() {
            for (column, value) in values.iter().enumerate() {
                submission.write_string((row + 1) as u32, column as u16, *value)?;
            }
        }
    }
    {
        let sort = workbook.add_worksheet();
        sort.set_name("文件排序配置")?;
        for (column, header) in ["是否启用", "排序前缀", "匹配关键词", "备注"]
            .iter()
            .enumerate()
        {
            sort.write_string(0, column as u16, *header)?;
        }
        for (column, value) in ["是", "1", "sort", "synthetic"].iter().enumerate() {
            sort.write_string(1, column as u16, *value)?;
        }
    }
    workbook.save(&config)?;
    Ok(config)
}

fn create_source_workbook(path: &Path, second_sheet: &str) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let data = workbook.add_worksheet();
    data.set_name("Data")?;
    data.write_string(0, 0, "Bank")?;
    workbook.add_worksheet().set_name(second_sheet)?;
    workbook.save(path)?;
    Ok(())
}

fn inject_empty_inline_string(source: &Path, output: &Path, part: &str, cell: &str) -> Result<()> {
    let mut input = zip::ZipArchive::new(fs::File::open(source)?)?;
    let mut writer = zip::ZipWriter::new(fs::File::create(output)?);
    for index in 0..input.len() {
        let mut entry = input.by_index(index)?;
        let name = entry.name().to_owned();
        let options =
            zip::write::SimpleFileOptions::default().compression_method(entry.compression());
        let mut data = Vec::new();
        entry.read_to_end(&mut data)?;
        if name == part {
            let mut xml = String::from_utf8(data)?;
            let marker = format!("<c r=\"{cell}\"");
            let start = xml
                .find(&marker)
                .with_context(|| format!("synthetic cell {cell} missing from {part}"))?;
            let closing = xml[start..]
                .find("</c>")
                .with_context(|| format!("synthetic cell {cell} XML is incomplete"))?
                + start
                + "</c>".len();
            xml.replace_range(
                start..closing,
                &format!("<c r=\"{cell}\" t=\"inlineStr\"><is><t></t></is></c>"),
            );
            data = xml.into_bytes();
        }
        writer.start_file(name, options)?;
        writer.write_all(&data)?;
    }
    writer.finish()?;
    Ok(())
}

fn write_sheet_rename_capability(config: &Path, input: &Path, path: &Path) -> Result<()> {
    let plan_output = input.with_file_name("sheet-rename-plan-output.xlsx");
    let plan = build_sheet_rename_plan(config, input, &plan_output)?
        .plan
        .context("synthetic workbook should produce a sheet rename plan")?;
    let capability = BackendCapability {
        engine: EngineId::UmyaSpreadsheet,
        status: CapabilityStatus::Passed,
        format: plan.format,
        operations: plan.operations.iter().map(EditOperation::kind).collect(),
        supported_features: plan.workbook.features_present.clone(),
        preserved: plan.preserve.clone(),
        platform: SHEET_RENAME_PLATFORM.to_owned(),
        evidence: Some(CapabilityEvidence {
            sample_id: "synthetic-pt-4-4-menu".to_owned(),
            report_path: "pytools-core/tests/conversion_menu_cli.rs".to_owned(),
            adapter_version: "umya-spreadsheet-3.1.1".to_owned(),
            engine_version: "umya-spreadsheet-3.1.1".to_owned(),
            platform: SHEET_RENAME_PLATFORM.to_owned(),
        }),
    };
    fs::write(path, serde_json::to_vec_pretty(&capability)?)?;
    Ok(())
}

fn run_sheet_rename_menu(
    config: &Path,
    capability: &Path,
    input: Option<&Path>,
) -> Result<Output> {
    let mut child = menu_command(config);
    child
        .arg("--capabilities")
        .arg(capability)
        .arg("--platform")
        .arg(SHEET_RENAME_PLATFORM)
        .arg("--log-view")
        .arg("user");
    let selection = input.map_or_else(|| "0".into(), Path::to_string_lossy);
    let menu_input = format!("4\n5\n3\n1\n{selection}\n0\n0\n");
    finish_menu(child, &menu_input)
}

fn menu_input_for_action(action: u8, mode: u8, selected: &Path) -> String {
    let path = selected.display();
    match action {
        1 => format!("4\n1\n{mode}\n{path}\n0\n0\n"),
        2 => format!("4\n4\n1\n1\n1\n{path}\n0\n0\n"),
        3 => format!("4\n4\n2\n1\n1\n{path}\n0\n0\n"),
        4 => format!("4\n5\n3\n1\n{path}\n0\n0\n"),
        // 4-3 现有“添加 / 清理”二级菜单：1=添加前缀，再进入选择方式。
        5 => format!("4\n3\n1\n{mode}\n{path}\n0\n0\n"),
        8 => format!("4\n6\n{mode}\n{path}\n0\n0\n"),
        9 => format!("4\n2\n1\n{mode}\n{path}\n0\n0\n"),
        10 => format!("4\n2\n2\n{mode}\n{path}\n0\n0\n"),
        _ => panic!("action {action} is not exposed by the V2 file menu"),
    }
}

fn run_action(config: &Path, action: u8, mode: u8, selected: &Path) -> Result<Output> {
    run_menu(config, &menu_input_for_action(action, mode, selected))
}

fn run_action_with_log_view(
    config: &Path,
    action: u8,
    mode: u8,
    selected: &Path,
    log_view: &str,
) -> Result<Output> {
    let input = menu_input_for_action(action, mode, selected);
    let mut child = menu_command(config);
    child.arg("--log-view").arg(log_view);
    finish_menu(child, &input)
}

fn run_action_with_engines_disabled(
    config: &Path,
    action: u8,
    mode: u8,
    selected: &Path,
) -> Result<Output> {
    let input = menu_input_for_action(action, mode, selected);
    let mut child = menu_command(config);
    child.env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1");
    finish_menu(child, &input)
}

fn run_action_with_engines_disabled_and_log_view(
    config: &Path,
    action: u8,
    mode: u8,
    selected: &Path,
    log_view: &str,
) -> Result<Output> {
    let input = menu_input_for_action(action, mode, selected);
    let mut child = menu_command(config);
    child
        .env("PYTOOLS_CONVERT_ENGINES_DISABLED", "1")
        .arg("--log-view")
        .arg(log_view);
    finish_menu(child, &input)
}

fn run_convert_excel_cli(
    config: &Path,
    input: &Path,
    output_dir: &Path,
    engine: &str,
    log_view: &str,
) -> Result<Output> {
    Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("convert-excel")
        .arg("--config")
        .arg(config)
        .arg("--to")
        .arg("xlsx")
        .arg("--engine")
        .arg(engine)
        .arg("--output-dir")
        .arg(output_dir)
        .arg("--log-view")
        .arg(log_view)
        .arg(input)
        .output()
        .context("run direct Excel conversion CLI")
}

fn run_menu(config: &Path, input: &str) -> Result<Output> {
    finish_menu(menu_command(config), input)
}

fn menu_command(config: &Path) -> Command {
    let mut child = Command::new(env!("CARGO_BIN_EXE_RustTools"));
    child
        .arg("menu")
        .arg("--config")
        .arg(config)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped());
    child
}

fn finish_menu(mut child: Command, input: &str) -> Result<Output> {
    let mut child = child.spawn().context("start interactive pytools menu")?;
    child
        .stdin
        .take()
        .context("interactive stdin missing")?
        .write_all(input.as_bytes())
        .context("send interactive menu selections")?;
    let output = child
        .wait_with_output()
        .context("wait for interactive menu")?;
    logging_evidence::capture("menu", &output)?;
    Ok(output)
}

fn output_json(output: &Output) -> Result<Value> {
    let start = output
        .stdout
        .iter()
        .enumerate()
        .filter(|(_, byte)| matches!(byte, b'{' | b'['))
        .map(|(index, _)| index)
        .min()
        .with_context(|| format!("CLI JSON output missing; stdout: {}; stderr: {}", String::from_utf8_lossy(&output.stdout), stderr(output)))?;
    let mut deserializer = serde_json::Deserializer::from_slice(&output.stdout[start..]);
    Value::deserialize(&mut deserializer).context("decode CLI JSON output")
}

fn find_files_with_extension(root: &Path, extension: &str) -> Result<Vec<PathBuf>> {
    let mut files = Vec::new();
    let mut pending = vec![root.to_path_buf()];
    while let Some(directory) = pending.pop() {
        for entry in fs::read_dir(directory)? {
            let path = entry?.path();
            if path.is_dir() {
                pending.push(path);
            } else if path.extension().and_then(|value| value.to_str()) == Some(extension) {
                files.push(path);
            }
        }
    }
    Ok(files)
}

fn stderr(output: &Output) -> String {
    String::from_utf8_lossy(&output.stderr).into_owned()
}

/// 4-4 转换后 xlsx 必须带**已算好的公式缓存值**：下游（1-1/1-2/1-3）
/// 用 calamine 读取，calamine 只读缓存、不计算，`fullCalcOnLoad` 对它是
/// 无效标记。因此转换流程必须在 SaveAs 前用 COM 的
/// `CalculateFullRebuild`（或 LO 的 OOXMLRecalcMode=0）真正重算。
///
/// 该测试需要 Windows Excel/WPS COM：夹具用 COM 现场生成带公式的 .xls，
/// 转换后再用 excel_reader（calamine）读回缓存值。COM 不可用时明确跳过，
/// 不伪报通过。
#[cfg(windows)]
#[test]
fn conversion_writes_recalculated_formula_cache_for_calamine() -> Result<()> {
    if !spreadsheet_com_available() {
        eprintln!("skipping: no Excel/WPS spreadsheet COM available for this host");
        return Ok(());
    }
    let root = TestDirectory::new()?;
    let source = root.path().join("formula-source.xls");
    let output = root.path().join("formula-converted.xlsx");
    make_formula_xls(&source)?;

    let converted = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["convert-file", "--input"])
        .arg(&source)
        .args(["--output"])
        .arg(&output)
        .args(["--to", "xlsx", "--engine", "com"])
        .output()?;
    logging_evidence::capture("formula-recalc-success", &converted)?;
    assert!(
        converted.status.success(),
        "xls → xlsx conversion failed: {}",
        String::from_utf8_lossy(&converted.stderr)
    );
    // 重算方式必须写进证据：CalculateFullRebuild 是首选，只有它失败才降级
    // CalculateFull。Application.Calculate 不算——它对刚打开的陈旧缓存无效。
    let report: Value = serde_json::from_slice(&converted.stdout)?;
    assert!(
        matches!(
            report["validation"]["recalc_method"].as_str(),
            Some("CalculateFullRebuild") | Some("CalculateFull")
        ),
        "conversion must report which Application-level recalc ran: {report}"
    );
    assert!(
        report["validation"].get("recalc_failed").is_none(),
        "a workbook with formulas must not be published without recalculation: {report}"
    );

    // calamine 视角：公式文本与缓存值都要在，且缓存值必须是重算结果。
    let dump = read_workbook(&output)?;
    let sheet = dump
        .sheets
        .first()
        .context("converted workbook has no worksheet")?;
    assert_eq!(
        sheet.formulas.get("A4").map(String::as_str),
        Some("A2*2+7"),
        "formula text must survive conversion"
    );
    let cached = sheet
        .values
        .get("A4")
        .context("converted formula cell has no cached value")?;
    let cached_number = cached
        .get("value")
        .and_then(Value::as_f64)
        .context("converted cached value is not numeric")?;
    assert!(
        (cached_number - 27.0).abs() < 1e-9,
        "cached value must be the recalculated result (10*2+7=27), found {cached_number}"
    );
    Ok(())
}

/// 生成一个带真实公式的旧版 .xls 夹具（值 10，公式 A4=A2*2+7）。
#[cfg(windows)]
fn make_formula_xls(path: &Path) -> Result<()> {
    // 纯 ASCII 脚本内容，避免 -File 模式下的编码差异。
    let script = format!(
        "$ErrorActionPreference='Stop'\n\
$app=New-Object -ComObject Excel.Application\n\
try {{\n\
  $app.Visible=$false\n\
  $b=$app.Workbooks.Add()\n\
  $s=$b.Worksheets.Item(1)\n\
  $s.Name='Data'\n\
  $s.Cells.Item(1,1)='base'\n\
  $s.Cells.Item(2,1)=10\n\
  $s.Cells.Item(4,1).Formula='=A2*2+7'\n\
  $b.SaveAs('{}',56)\n\
  $b.Close($false)\n\
}} finally {{ $app.Quit() }}\n",
        // PowerShell 单引号字符串不做转义：反斜杠原样保留，只需处理单引号。
        path.to_string_lossy().replace('\'', "''")
    );
    let script_path = path.with_extension("make-xls.ps1");
    fs::write(&script_path, script)?;
    let output = Command::new("powershell.exe")
        .args([
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
        ])
        .arg(&script_path)
        .output()?;
    let _ = fs::remove_file(&script_path);
    anyhow::ensure!(
        output.status.success() && path.is_file(),
        "failed to build the formula .xls fixture: {} {}",
        String::from_utf8_lossy(&output.stdout),
        String::from_utf8_lossy(&output.stderr)
    );
    Ok(())
}

/// 本机是否有可用的表格 COM 引擎（只探测注册表激活，不打开工作簿）。
fn spreadsheet_com_available() -> bool {
    if !cfg!(windows) {
        return false;
    }
    let probe = "$ErrorActionPreference='Stop'; \
$app=$null; foreach ($n in @('Excel.Application','ket.Application','KET.Application')) { \
if ($null -eq $app) { try { $app=New-Object -ComObject $n } catch {} } }; \
if ($null -eq $app) { exit 1 } else { $app.Quit(); exit 0 }";
    Command::new("powershell.exe")
        .args(["-NoProfile", "-NonInteractive", "-Command", probe])
        .status()
        .map(|status| status.success())
        .unwrap_or(false)
}
