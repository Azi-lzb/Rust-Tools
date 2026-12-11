#[path = "common/logging_evidence.rs"]
mod logging_evidence;

use anyhow::{Context, Result};
use excel_reader::read_workbook;
use serde_json::Value;
use std::{
    fs,
    io::{Read, Write},
    path::{Path, PathBuf},
    process::{Command, Output, Stdio},
    sync::atomic::{AtomicU64, Ordering},
    time::{SystemTime, UNIX_EPOCH},
};

static NEXT_TEST_DIRECTORY_ID: AtomicU64 = AtomicU64::new(0);

#[test]
fn simple_summary_menu_uses_config_and_reports_only_published_inputs() -> Result<()> {
    for (corrupt, choose_output_dir) in [(false, false), (false, true), (true, false)] {
        let root = TestDirectory::new()?;
        let config = root.path().join("app/config/config.xlsx");
        pytools_core::config_admin::initialize_new_config(&config)?;
        let template = root.path().join("template.xlsx");
        let source = root.path().join("source.xlsx");
        let mut workbook = rust_xlsxwriter::Workbook::new();
        let sheet = workbook.add_worksheet().set_name("Data")?;
        sheet.write_string(1, 1, "FUN_1()")?;
        workbook.save(&template)?;
        create_used_range_source(&source, "机构", 12.0)?;
        let before = fs::read(&template)?;
        if corrupt {
            fs::write(&source, b"invalid XLSX")?;
        }
        let source_before = fs::read(&source)?;
        let default_dir = root.path().join("app/output");
        let selected_dir = root.path().join("自选 输出;目录");
        let (directory_input, expected_dir) = if choose_output_dir {
            fs::create_dir(&selected_dir)?;
            (format!("\"{}\"", selected_dir.display()), &selected_dir)
        } else {
            (String::new(), &default_dir)
        };
        let input = format!(
            "1\n8\n{}\n1\n{};{}\n{directory_input}\n0\n",
            template.display(),
            source.display(),
            source.display()
        );
        let result = run_menu_view(&config, &input, "user")?;
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        let terminal = String::from_utf8_lossy(&result.stdout);
        assert!(terminal.contains("8  按模板公式汇总"), "{terminal}");
        let (_, history, _) = read_single_history(&root.path().join("app/logs"), "1-8_")?;
        assert_eq!(history["feature_name"], "按模板公式汇总");
        assert_eq!(history["output_stats"]["saved"], !corrupt);
        assert_eq!(history["input_stats"]["succeeded"], usize::from(!corrupt));
        assert_eq!(history["input_stats"]["failed"], usize::from(corrupt));
        assert_eq!(history["input_stats"]["skipped"], 1);
        assert_eq!(
            history["overall_status"],
            if corrupt { "FAILED" } else { "SUCCESS" }
        );
        if !corrupt {
            let path = fs::read_dir(expected_dir)?
                .next()
                .context("汇总输出缺失")??
                .path();
            let workbook = read_workbook(&path)?;
            assert_eq!(workbook.sheets[0].values["B2"]["value"], 12.0);
        }
        if choose_output_dir || corrupt {
            assert!(!default_dir.exists());
        }
        assert_eq!(fs::read(&template)?, before);
        assert_eq!(fs::read(&source)?, source_before);
    }
    Ok(())
}

#[test]
fn simple_summary_menu_preserves_formulas_and_distinguishes_blank_results_from_zero() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = root.path().join("app/config/config.xlsx");
    pytools_core::config_admin::initialize_new_config(&config)?;
    let settings = read_workbook(&config)?;
    let mapping = settings
        .sheets
        .iter()
        .find(|sheet| sheet.name == "函数映射")
        .context("配置缺少函数映射")?;
    assert!(
        mapping.values["E3"]["value"]
            .as_str()
            .is_some_and(|text| text.contains("留空并加批注"))
    );
    assert!(
        mapping.values["E9"]["value"]
            .as_str()
            .is_some_and(|text| text.contains("分子非0"))
    );

    let template = root.path().join("汇总模板.xlsx");
    let source = root.path().join("源文件.xlsx");
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet().set_name("Data")?;
    for (row, rule) in [
        (1, "FUN_2(C2,D2)"),
        (2, "FUN_8(C3,D3)"),
        (3, "FUN_6(C4)"),
        (4, "FUN_1(C4)"),
        (6, "FUN_2(C7,D7)"),
    ] {
        sheet.write_string(row, 1, rule)?;
    }
    sheet.write_formula(
        5,
        1,
        rust_xlsxwriter::Formula::new("=SUM(B4:B5)").set_result("999"),
    )?;
    workbook.save(&template)?;
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet().set_name("Data")?;
    sheet.write_number(1, 2, 0)?;
    sheet.write_number(1, 3, 0)?;
    sheet.write_string(3, 2, "未填报")?;
    sheet.write_number(6, 2, 0)?;
    sheet.write_number(6, 3, 100)?;
    workbook.save(&source)?;
    let before = [&template, &source, &config].map(|p| fs::read(p).unwrap());

    let output = run_menu_view(
        &config,
        &format!("1\n8\n{}\n1\n{}\n\n0\n", template.display(), source.display()),
        "user",
    )?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let terminal = String::from_utf8_lossy(&output.stdout);
    assert_eq!(
        terminal.matches("非数值文字按空白0处理").count(),
        1,
        "{terminal}"
    );
    let (_, history, history_json) = read_single_history(&root.path().join("app/logs"), "1-8_")?;
    assert!(!terminal.contains("未填报"));
    assert!(!history_json.contains("未填报"));
    assert_eq!(history["input_stats"]["succeeded"], 1);
    assert_eq!(history["output_stats"]["saved"], true);

    let saved = fs::read_dir(root.path().join("app/output"))?
        .next()
        .context("汇总输出缺失")??
        .path();
    let result = read_workbook(&saved)?;
    for coordinate in ["B4", "B5", "B7"] {
        assert_eq!(result.sheets[0].values[coordinate]["value"].as_f64(), Some(0.0));
    }
    let mut archive = zip::ZipArchive::new(fs::File::open(saved)?)?;
    let mut sheet_xml = String::new();
    archive.by_name("xl/worksheets/sheet1.xml")?.read_to_string(&mut sheet_xml)?;
    let document = roxmltree::Document::parse(&sheet_xml)?;
    for coordinate in ["B2", "B3", "B6"] {
        let cell = document
            .descendants()
            .find(|cell| cell.has_tag_name("c") && cell.attribute("r") == Some(coordinate))
            .unwrap();
        assert!(!cell.children().any(|node| node.has_tag_name("v") || node.has_tag_name("is")));
        let formula = cell
            .children()
            .find(|node| node.has_tag_name("f"))
            .and_then(|node| node.text());
        assert_eq!(formula, (coordinate == "B6").then_some("SUM(B4:B5)"));
    }
    let mut workbook_xml = String::new();
    archive.by_name("xl/workbook.xml")?.read_to_string(&mut workbook_xml)?;
    let document = roxmltree::Document::parse(&workbook_xml)?;
    let calc = document
        .descendants()
        .find(|node| node.has_tag_name("calcPr"))
        .context("缺少重算设置")?;
    assert_eq!(calc.attribute("calcMode"), Some("auto"));
    assert_eq!(calc.attribute("fullCalcOnLoad"), Some("1"));
    assert_eq!(calc.attribute("forceFullCalc"), Some("1"));
    assert_eq!(
        [&template, &source, &config].map(|p| fs::read(p).unwrap()),
        before
    );
    Ok(())
}

struct TestDirectory(PathBuf);

impl TestDirectory {
    fn new() -> Result<Self> {
        let nonce = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .context("system clock before Unix epoch")?
            .as_nanos();
        let serial = NEXT_TEST_DIRECTORY_ID.fetch_add(1, Ordering::Relaxed);
        let path = std::env::temp_dir().join(format!(
            "pytools-summary-menu-{}-{nonce}-{serial}",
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
fn user_corrupt_input_logging_keeps_file_identity_without_internal_errors() -> Result<()> {
    for mixed in [false, true] {
        let root = TestDirectory::new()?;
        let config = create_app_config(root.path())?;
        let corrupt = root.path().join("damaged-source.xlsx");
        fs::write(&corrupt, b"not a zip workbook")?;
        let good = root.path().join("good-source.xlsx");
        create_used_range_source(&good, "synthetic", 1.0)?;
        let paths = if mixed {
            format!("{};{}", good.display(), corrupt.display())
        } else {
            corrupt.display().to_string()
        };
        let output = run_menu_view(&config, &format!("1\n2\n1\n{paths}\n0\n"), "user")?;
        assert!(!output.status.success());
        let terminal = String::from_utf8_lossy(&output.stderr);
        assert!(terminal.contains("damaged-source.xlsx"), "{terminal}");
        assert!(terminal.contains("失败阶段：读取工作簿"), "{terminal}");
        for internal in [
            "Zip error",
            "XML parse",
            "Traceback",
            "HRESULT",
            "extent_scan",
        ] {
            assert!(!terminal.contains(internal), "{terminal}");
        }
        let (_, history, _) = read_single_history(&root.path().join("app/logs"), "PT-6-1_")?;
        assert_eq!(history["overall_status"], "FAILED");
        assert!(history["input_stats"]["failed"].as_u64().unwrap_or(0) >= 1);
        assert_ne!(history["output_stats"]["saved"], true);
    }
    Ok(())
}

#[test]
fn user_named_summary_skip_keeps_business_reason_and_source_unchanged() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let template = root.path().join("template.xlsx");
    let valid = root.path().join("valid-source.xlsx");
    let skipped = root.path().join("structure-mismatch.xlsx");
    create_named_range_template(&template)?;
    create_named_range_source(&valid, "结构A", true)?;
    create_named_range_source(&skipped, "结构B", true)?;
    let before = fs::read(&skipped)?;
    let input = format!(
        "1\n3\n{}\n1\n{};{}\n0\n0\n",
        template.display(),
        valid.display(),
        skipped.display()
    );
    let output = run_menu_view(&config, &input, "user")?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let terminal = String::from_utf8_lossy(&output.stderr);
    assert!(terminal.contains("structure-mismatch.xlsx"), "{terminal}");
    for detail in ["源表「数据」!A1:B1", "模板表「数据」!A1:B1", "A1 文字不同"] {
        assert!(terminal.contains(detail), "{terminal}");
    }
    assert!(!terminal.contains("valid-source.xlsx"), "{terminal}");
    assert!(terminal.contains("技术路径 Calamine"), "{terminal}");
    let (_, history, _) = read_single_history(&root.path().join("app/logs"), "PT-6-2_")?;
    assert_eq!(history["input_stats"]["succeeded"], 1);
    assert_eq!(history["input_stats"]["skipped"], 1);
    assert_eq!(history["input_stats"]["failed"], 0);
    assert_eq!(history["overall_status"], "SUCCESS");
    assert!(terminal.contains(history["run_id"].as_str().context("missing run id")?));
    assert!(
        history["inputs"][1]["message"]
            .as_str()
            .is_some_and(|message| message.contains("A1 文字不同"))
    );
    let log_dir = root.path().join("app/logs");
    let diagnostic = fs::read_to_string(log_dir.join(
        history["diagnostic_log_path"]
            .as_str()
            .context("missing diagnostic log")?,
    ))?;
    assert!(diagnostic.contains("RANGE_STRUCTURE_MISMATCH"));
    assert!(diagnostic.contains("A1 文字不同"));
    assert!(!diagnostic.contains("结构版本B"));
    assert_eq!(before, fs::read(&skipped)?);
    Ok(())
}

#[test]
fn named_validation_records_structure_mismatch_before_calculation() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let source = root.path().join("mismatched.xlsx");
    let log_dir = root.path().join("logs");
    create_named_range_template(&template)?;
    create_named_range_source(&source, "结构B", true)?;
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("summary-named-validation")
        .arg("--template")
        .arg(&template)
        .args(["--calc-engine", "betteroffice", "--log-dir"])
        .arg(&log_dir)
        .arg("--output-dir")
        .arg(root.path().join("output"))
        .arg(&source)
        .output()?;
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stderr.contains("源表「数据」!A1:B1"), "{stderr}");
    assert!(stderr.contains("A1 文字不同"), "{stderr}");
    let (_, history, _) = read_single_history(&log_dir, "PT-6-3_")?;
    assert_eq!(history["input_stats"]["skipped"], 1);
    assert_eq!(history["input_stats"]["failed"], 0);
    assert!(
        history["inputs"][0]["message"]
            .as_str()
            .is_some_and(|message| message.contains("A1 文字不同"))
    );
    assert!(
        !history["events"]
            .as_array()
            .context("missing events")?
            .iter()
            .any(|event| event["phase"] == "validation_calculation")
    );
    Ok(())
}

#[test]
fn user_batch_logging_matches_saved_output_at_four_batch_sizes() -> Result<()> {
    for count in [1usize, 10, 50, 100] {
        let root = TestDirectory::new()?;
        let config = create_app_config(root.path())?;
        let mut sources = Vec::new();
        for index in 0..count {
            let path = root.path().join(format!("private-source-{index:03}.xlsx"));
            create_used_range_source(&path, "synthetic", index as f64)?;
            sources.push(path);
        }
        let before = sources
            .iter()
            .map(fs::read)
            .collect::<std::io::Result<Vec<_>>>()?;
        let paths = sources
            .iter()
            .map(|p| p.display().to_string())
            .collect::<Vec<_>>()
            .join(";");
        let output = run_menu_view(&config, &format!("1\n2\n1\n{paths}\n0\n"), "user")?;
        let terminal = String::from_utf8_lossy(&output.stderr);
        assert!(output.status.success(), "{terminal}");
        assert!(!terminal.contains("private-source-"), "{terminal}");
        assert!(terminal.contains("技术路径 Calamine / OOXML 结构读取 / rust_xlsxwriter"), "{terminal}");
        assert!(terminal.contains("结果 总耗时=") && terminal.contains("status=ok"), "{terminal}");
        for internal in [
            "openpyxl",
            "正在读取",
            "正在解析",
            "候选",
            "run_started",
        ] {
            assert!(!terminal.contains(internal), "{internal}: {terminal}");
        }
        let logs = root.path().join("app/logs");
        let (_, history, _) = read_single_history(&logs, "PT-6-1_")?;
        assert_eq!(history["input_stats"]["succeeded"], count);
        assert_eq!(history["input_stats"]["failed"], 0);
        assert_eq!(history["summary"]["rows"], count * 2);
        let saved = PathBuf::from(
            history["summary"]["path"]
                .as_str()
                .context("missing saved result")?,
        );
        let book = read_workbook(&saved)?;
        let sheet = book
            .sheets
            .iter()
            .find(|sheet| sheet.name == "汇总")
            .context("missing summary sheet")?;
        let actual = sheet
            .values
            .values()
            .filter(|cell| cell["value"] == "synthetic")
            .count();
        assert_eq!(actual, count, "saved workbook differs from counted inputs");
        let actual_written_rows = sheet
            .values
            .values()
            .filter(|cell| {
                cell["value"]
                    .as_str()
                    .is_some_and(|value| value.starts_with("private-source-"))
            })
            .count();
        assert_eq!(
            actual_written_rows,
            count * 2,
            "used-range rows include each source header"
        );

        let after = sources
            .iter()
            .map(fs::read)
            .collect::<std::io::Result<Vec<_>>>()?;
        assert_eq!(before, after, "summary must leave source bytes unchanged");
        if let Some(directory) = std::env::var_os("RUSTTOOLS_LOGGING_EVIDENCE_DIR") {
            let directory = PathBuf::from(directory).join(format!("batch-{count}"));
            fs::create_dir_all(&directory)?;
            fs::write(directory.join("stdout.txt"), &output.stdout)?;
            fs::write(directory.join("stderr.txt"), &output.stderr)?;
            fs::write(
                directory.join("statistics.json"),
                serde_json::to_vec_pretty(&serde_json::json!({
                    "inputs": count, "succeeded": history["input_stats"]["succeeded"],
                    "reported_rows": history["summary"]["rows"], "actual_data_rows": actual, "actual_written_rows_including_source_headers": actual_written_rows,
                    "source_unchanged": before == after
                }))?,
            )?;
            fs::write(
                directory.join("history.json"),
                serde_json::to_vec_pretty(&history)?,
            )?;
            fs::copy(&saved, directory.join("result.xlsx"))?;
            let diagnostic_path = logs.join(
                history["diagnostic_log_path"]
                    .as_str()
                    .context("missing diagnostic path")?,
            );
            let diagnostic = fs::read_to_string(&diagnostic_path)?;
            let records = diagnostic
                .lines()
                .map(serde_json::from_str::<Value>)
                .collect::<std::result::Result<Vec<_>, _>>()?;
            assert!(records
                .iter()
                .all(|event| event["run_id"] == history["run_id"]));
            assert!(records.iter().any(|event| event["engine"] == "calamine"));
            assert!(records
                .iter()
                .any(|event| event["engine"] == "rust_xlsxwriter"));
            fs::write(directory.join("developer.jsonl"), diagnostic)?;
        }
    }
    Ok(())
}

#[test]
fn used_range_summary_trims_style_only_headers_and_retains_numeric_zero() -> Result<()> {
    let root = TestDirectory::new()?;
    let source = root.path().join("style-only-tail.xlsx");
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Data")?;
    sheet.write_string(0, 0, "name")?;
    sheet.write_number(1, 1, 0.0)?;
    sheet.write_string(1, 3, "")?;
    sheet.write_blank(1, 25, &rust_xlsxwriter::Format::new().set_bold())?;
    workbook.save(&source)?;
    let before = fs::read(&source)?;

    let result = pytools_core::summary_ops::summarize_used_ranges(
        &[source.clone()],
        &root.path().join("output"),
    )?;
    assert!(result.saved);
    assert_eq!((result.files, result.rows), (1, 2));
    let output = read_workbook(result.path.context("summary output missing")?)?;
    let sheet = output
        .sheets
        .iter()
        .find(|sheet| sheet.name == "汇总")
        .context("summary sheet missing")?;
    assert_eq!(sheet.values["E1"]["value"].as_str(), Some("列2"));
    assert_eq!(sheet.values["E3"]["value"].as_f64(), Some(0.0));
    assert!(!sheet.values.contains_key("F1"));
    assert!(!sheet.values.contains_key("AC1"));
    assert_eq!(fs::read(&source)?, before);
    Ok(())
}

#[test]
fn interactive_menu_routes_used_range_summary_through_global_config() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let source_one = root.path().join("source branch one.xlsx");
    let source_two = root.path().join("source branch two.xlsx");
    create_used_range_source(&source_one, "north", 11.5)?;
    create_used_range_source(&source_two, "south", 22.5)?;
    let source_one_before = fs::read(&source_one)?;
    let source_two_before = fs::read(&source_two)?;

    let input = format!(
        r#"1
2
1
{};{}
0
"#,
        source_one.display(),
        source_two.display()
    );
    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "interactive PT-6-1 failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("1  数据提取与汇总"));
    assert!(stdout.contains("2  按使用区域快速汇总"));
    assert!(stdout.contains("可手动输入路径"));
    assert!(stdout.contains(r#""saved": true"#));
    assert!(stdout.contains("已选择文件 2 个"));

    let logs = root.path().join("app").join("logs");
    let (history_path, history, history_text) = read_single_history(&logs, "PT-6-1_")?;
    assert_eq!(history["product"], "pytools");
    assert_eq!(history["feature_id"], "PT-6-1");
    assert_eq!(history["function"], "summary-used-range");
    assert_eq!(history["status"], "succeeded");
    assert_eq!(history["total_inputs"], 2);
    assert_eq!(history["summary"]["rows"], 4);
    assert_eq!(history["summary"]["files"], 2);
    assert_eq!(history["input_stats"]["selected"], 2);
    assert_eq!(history["input_stats"]["attempted"], 2);
    assert_eq!(history["input_stats"]["succeeded"], 2);
    assert_eq!(history["input_stats"]["failed"], 0);
    assert_eq!(history["overall_status"], "SUCCESS");
    assert_eq!(history["sheet_stats"]["succeeded"], 2);
    assert_eq!(history["output_stats"]["workbooks_saved"], 1);
    // developer 视图：stderr 输出 JSONL 进度事件；统计字段承载于 progress 对象。
    let terminal = String::from_utf8_lossy(&output.stderr);
    assert!(terminal.contains("\"phase\":\"run\""));
    assert!(terminal.contains("\"total_files\":2"));
    assert!(terminal.contains("\"sheets_discovered\":2"));
    assert!(terminal.contains("\"sheets_succeeded\":2"));
    assert!(terminal.contains("\"processed_rows\":4"));
    assert!(terminal.contains("\"stage_elapsed_ms\"") && terminal.contains("\"total_elapsed_ms\""));
    assert_eq!(history["sheets"].as_array().unwrap().len(), 2);
    assert_eq!(history["sheets"][0]["file_name"], "source branch one.xlsx");
    assert_eq!(history["sheets"][0]["sheet_name"], "Data");
    assert_eq!(history["sheets"][0]["status"], "succeeded");
    let diagnostic_path = logs.join(
        history["diagnostic_log_path"]
            .as_str()
            .context("diagnostic path missing")?,
    );
    let diagnostic = fs::read_to_string(diagnostic_path)?;
    let structured_events = diagnostic
        .lines()
        .map(serde_json::from_str::<Value>)
        .collect::<std::result::Result<Vec<_>, _>>()?;
    assert!(structured_events
        .iter()
        .all(|event| event["run_id"] == history["run_id"]));
    assert!(structured_events
        .iter()
        .any(|event| event["sheet_name"] == "Data" && event["event_name"] == "sheet_process"));
    assert!(structured_events
        .iter()
        .any(|event| event["event_name"] == "run_finished"));
    assert_eq!(history["summary"]["execution"]["reader_engine"], "calamine");
    assert_eq!(
        history["summary"]["execution"]["writer_engine"],
        "rust_xlsxwriter"
    );
    assert!(!history_text.contains("north"));
    assert!(!history_text.contains("south"));

    let developer_events = String::from_utf8_lossy(&output.stderr)
        .lines()
        .map(serde_json::from_str::<Value>)
        .collect::<std::result::Result<Vec<_>, _>>()
        .context("parse interactive developer events")?;
    assert!(!developer_events.is_empty());
    assert_eq!(history["events"], serde_json::json!(developer_events));
    for phase in ["extent_scan", "value_read", "row_write", "output_save"] {
        assert!(
            developer_events.iter().any(|event| {
                event["phase"] == phase
                    && event["status"] == "succeeded"
                    && event["stage_elapsed_ms"].is_number()
            }),
            "successful {phase} timing is absent from the interactive run"
        );
    }
    assert!(developer_events
        .iter()
        .any(|event| { event["phase"] == "value_read" && event["actual_engine"] == "calamine" }));
    assert!(developer_events.iter().any(|event| {
        event["phase"] == "output_save" && event["actual_engine"] == "rust_xlsxwriter"
    }));

    let summary_path = PathBuf::from(
        history["summary"]["path"]
            .as_str()
            .context("summary path is missing from history")?,
    );
    assert!(summary_path.starts_with(root.path().join("app").join("output")));
    let summary = read_workbook(&summary_path)?;
    let sheet = summary
        .sheets
        .iter()
        .find(|sheet| sheet.name == "汇总")
        .context("interactive summary sheet missing")?;
    assert_eq!(
        sheet.values.get("A3"),
        Some(&serde_json::json!({"type":"string", "value":"source branch one"}))
    );
    assert_eq!(
        sheet.values.get("D3"),
        Some(&serde_json::json!({"type":"string", "value":"north"}))
    );
    assert_eq!(
        sheet.values.get("A5"),
        Some(&serde_json::json!({"type":"string", "value":"source branch two"}))
    );
    assert_eq!(
        sheet.values.get("D5"),
        Some(&serde_json::json!({"type":"string", "value":"south"}))
    );
    assert_eq!(fs::read(&source_one)?, source_one_before);
    assert_eq!(fs::read(&source_two)?, source_two_before);
    assert!(history_path.starts_with(&logs));
    Ok(())
}

#[test]
fn interactive_v2_named_range_summary_uses_optional_structure_to_skip_mismatching_sheet(
) -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let template = root.path().join("named template.xlsx");
    let source = root.path().join("source branch.xlsx");
    let shorter_source = root.path().join("source branch short.xlsx");
    let mismatched = root.path().join("mismatched branch.xlsx");
    create_named_range_template(&template)?;
    create_named_range_source(&source, "结构A", true)?;
    create_named_range_source(&shorter_source, "结构A", false)?;
    create_named_range_source(&mismatched, "结构B", true)?;
    let template_before = fs::read(&template)?;
    let source_before = fs::read(&source)?;
    let shorter_source_before = fs::read(&shorter_source)?;
    let mismatched_before = fs::read(&mismatched)?;
    let input = format!(
        "1\n3\n{}\n1\n{};{};{}\n0\n0\n",
        template.display(),
        source.display(),
        shorter_source.display(),
        mismatched.display()
    );
    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "named-range menu route failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("3  按模板命名区域汇总"));
    assert!(stdout.contains("5  按模板校验区域提取校验"));
    assert!(stdout.contains("6  表头路径比对与映射"));
    assert!(stdout.contains("7  时序配置预校验"));
    assert!(stdout.contains("已选择文件 3 个"));
    assert!(stdout.contains(r#""saved": true"#));
    assert!(!stdout.contains("尚未实现"));

    let logs = root.path().join("app").join("logs");
    let (history_path, history, history_text) = read_single_history(&logs, "PT-6-2_")?;
    assert_eq!(history["feature_id"], "PT-6-2");
    assert_eq!(history["function"], "summary-named-ranges");
    assert_eq!(history["status"], "succeeded");
    assert_eq!(history["summary"]["rows"], 8);
    assert_eq!(history["summary"]["files"], 2);
    assert_eq!(history["input_stats"]["selected"], 3);
    assert_eq!(history["input_stats"]["attempted"], 3);
    assert_eq!(history["input_stats"]["succeeded"], 2);
    assert_eq!(history["input_stats"]["skipped"], 1);
    assert_eq!(history["overall_status"], "SUCCESS");
    assert_eq!(
        history["summary"]["skipped_sources"]
            .as_array()
            .unwrap()
            .len(),
        1
    );
    assert!(!history_text.contains("记录甲"));
    assert!(history_path.starts_with(&logs));

    let summary_path = PathBuf::from(history["summary"]["path"].as_str().unwrap());
    assert!(summary_path.starts_with(root.path().join("app").join("output")));
    let summary = read_workbook(&summary_path)?;
    assert_eq!(
        summary.sheets.len(),
        2,
        "1-3 must not append validation results"
    );
    let sheet = summary
        .sheets
        .iter()
        .find(|sheet| sheet.name == "数据")
        .context("named-range output must use the template sheet name")?;
    assert_eq!(sheet.values["C1"]["value"], "资产_贷款余额");
    assert_eq!(sheet.values["A1"]["value"], "来源文件");
    assert_eq!(sheet.values["B1"]["value"], "来源工作表");
    assert_eq!(sheet.values["C2"]["value"], "甲");
    assert_eq!(sheet.values["D2"]["value"], 0.0);
    assert_eq!(sheet.values["C3"]["value"], "乙");
    assert_eq!(sheet.values["D4"]["value"], 0.0);
    assert_eq!(sheet.values["A5"]["value"], "source branch short");
    assert_eq!(sheet.values["C5"]["value"], "甲");
    assert!(!sheet
        .values
        .values()
        .any(|value| value["value"] == "mismatched branch"));
    let fixed = summary
        .sheets
        .iter()
        .find(|sheet| sheet.name == "数据_2")
        .context("fixed-row summary sheet missing")?;
    assert_eq!(fixed.values["C1"]["value"], "指标");
    assert_eq!(fixed.values["D1"]["value"], "金额");
    assert_eq!(fixed.values["C2"]["value"], "总计");
    assert_eq!(fixed.values["D2"]["value"], 3.0);
    // 固定行区域 F10:G11 声明两行，第二行在源表里整行为空。按「固定区域全输出、
    // 空行留空」口径这一行仍然占位（行数与模板科目行数一致）。`values` 是稀疏
    // 映射，空单元格不会出现在里面，因此用「来源文件」列判定该行存在。
    assert!(
        fixed.values["A3"]["value"] == "source branch"
            || fixed.values["A4"]["value"] == "source branch short",
        "固定区域第二行应存在（来源文件列），实际 keys: {:?}",
        fixed.values.keys().collect::<Vec<_>>()
    );
    assert!(!fixed.values.contains_key("C5"));
    assert!(!sheet
        .values
        .values()
        .any(|value| value["value"] == "不应输出"));
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&source)?, source_before);
    assert_eq!(fs::read(&shorter_source)?, shorter_source_before);
    assert_eq!(fs::read(&mismatched)?, mismatched_before);
    Ok(())
}

#[test]
fn interactive_named_range_template_error_keeps_menu_open_and_logs_detail() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let template = root.path().join("named template missing group header.xlsx");
    let source = root.path().join("source branch.xlsx");
    create_named_range_template_missing_group_header(&template)?;
    create_used_range_source(&source, "北区", 12.0)?;
    let template_before = fs::read(&template)?;
    let source_before = fs::read(&source)?;
    let input = format!(
        "1\n3\n{}\n1\n{}\n0\n0\n",
        template.display(),
        source.display()
    );

    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "the interactive menu should remain usable after a template error: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("没有相交的表头区域"));
    assert!(stdout.matches("------ 数据提取与汇总 ------").count() >= 2);

    let logs = root.path().join("app").join("logs");
    let (_, history, history_text) = read_single_history(&logs, "PT-6-2_")?;
    assert_eq!(history["status"], "failed");
    // 失败分类契约：run.json 的 failure 必须给出具体错误类型与用户可读根因
    // （缺表头区域 / 缺汇总区域等），而不是笼统的 summary_error + 空文件名。
    assert_eq!(
        history["failure"]["error_type"],
        "summary_region_without_header_intersection"
    );
    assert!(history["failure"]["message"]
        .as_str()
        .is_some_and(|message| message.contains("没有相交的表头区域")));
    // 失败细节（错误链）现记录在统一摘要 error_summary / 诊断日志中。
    let diagnostic = fs::read_dir(&logs.join("run-events"))
        .ok()
        .and_then(|entries| {
            entries
                .filter_map(Result::ok)
                .find(|entry| entry.file_name().to_string_lossy().starts_with("PT-6-2_"))
                .and_then(|entry| fs::read_to_string(entry.path()).ok())
        })
        .unwrap_or_default();
    assert!(
        history_text.contains("没有相交的表头区域") || diagnostic.contains("没有相交的表头区域"),
        "named-range failure detail missing from history and diagnostic log"
    );
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn named_range_summary_uses_each_header_sheet_and_ignores_unconfigured_sheets() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let template = root.path().join("multi-sheet named-range template.xlsx");
    let source = root.path().join("multi-sheet named-range source.xlsx");
    create_multi_sheet_named_range_template(&template)?;
    create_multi_sheet_named_range_source(&source)?;
    let template_before = fs::read(&template)?;
    let source_before = fs::read(&source)?;
    let input = format!(
        "1\n3\n{}\n1\n{}\n0\n0\n",
        template.display(),
        source.display()
    );

    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "named-range menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let logs = root.path().join("app").join("logs");
    let (_, history, _) = read_single_history(&logs, "PT-6-2_")?;
    assert_eq!(history["status"], "succeeded");
    assert_eq!(history["summary"]["rows"], 3);
    let summary_path = PathBuf::from(history["summary"]["path"].as_str().unwrap());
    let summary = read_workbook(&summary_path)?;
    assert_eq!(
        summary
            .sheets
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect::<Vec<_>>(),
        vec!["存款", "贷款"]
    );
    let deposit = summary
        .sheets
        .iter()
        .find(|sheet| sheet.name == "存款")
        .context("deposit summary sheet missing")?;
    assert_eq!(deposit.values["C1"]["value"], "机构");
    assert_eq!(deposit.values["D1"]["value"], "余额");
    assert_eq!(deposit.values["C2"]["value"], "甲行");
    assert_eq!(deposit.values["D2"]["value"], 100.0);
    let loan = summary
        .sheets
        .iter()
        .find(|sheet| sheet.name == "贷款")
        .context("loan summary sheet missing")?;
    assert_eq!(loan.values["C1"]["value"], "机构名称");
    assert_eq!(loan.values["D1"]["value"], "发放金额");
    assert_eq!(loan.values["C2"]["value"], "乙行");
    assert_eq!(loan.values["D2"]["value"], 200.0);
    assert_eq!(loan.values["C3"]["value"], "丙行");
    assert_eq!(loan.values["D3"]["value"], 300.0);
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn named_range_summary_pairs_single_region_groups_by_worksheet() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let template = root
        .path()
        .join("worksheet-scoped named-range template.xlsx");
    let source = root.path().join("worksheet-scoped named-range source.xlsx");
    create_worksheet_scoped_named_range_template(&template)?;
    create_multi_sheet_named_range_source(&source)?;
    let template_before = fs::read(&template)?;
    let source_before = fs::read(&source)?;
    let input = format!(
        "1\n3\n{}\n1\n{}\n0\n0\n",
        template.display(),
        source.display()
    );

    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "named-range menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let logs = root.path().join("app").join("logs");
    let (_, history, _) = read_single_history(&logs, "PT-6-2_")?;
    assert_eq!(history["status"], "succeeded");
    assert_eq!(history["summary"]["rows"], 3);
    let summary_path = PathBuf::from(history["summary"]["path"].as_str().unwrap());
    let summary = read_workbook(&summary_path)?;
    let deposit = summary
        .sheets
        .iter()
        .find(|sheet| sheet.name == "存款")
        .context("deposit summary sheet missing")?;
    assert_eq!(deposit.values["C1"]["value"], "机构");
    assert_eq!(deposit.values["D1"]["value"], "余额");
    let loan = summary
        .sheets
        .iter()
        .find(|sheet| sheet.name == "贷款")
        .context("loan summary sheet missing")?;
    assert_eq!(loan.values["C1"]["value"], "机构名称");
    assert_eq!(loan.values["D1"]["value"], "发放金额");
    assert_eq!(loan.values["C3"]["value"], "丙行");
    assert_eq!(loan.values["D3"]["value"], 300.0);
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn interactive_named_range_summary_collects_valid_rows_through_row_200() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let template = root.path().join("arbitrary-row template.xlsx");
    let source = root.path().join("arbitrary-row source.xlsx");
    create_arbitrary_row_template(&template)?;
    let expected_rows = create_arbitrary_row_source(&source)?;
    let template_before = fs::read(&template)?;
    let source_before = fs::read(&source)?;
    let input = format!(
        "1\n3\n{}\n1\n{}\n0\n0\n",
        template.display(),
        source.display()
    );

    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "named-range menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let logs = root.path().join("app").join("logs");
    let (_, history, _) = read_single_history(&logs, "PT-6-2_")?;
    assert_eq!(history["summary"]["rows"], expected_rows);
    assert_eq!(history["summary"]["files"], 1);

    let summary_path = PathBuf::from(history["summary"]["path"].as_str().unwrap());
    let summary = read_workbook(&summary_path)?;
    let sheet = summary
        .sheets
        .iter()
        .find(|sheet| sheet.name == "数据")
        .context("named-range result sheet missing")?;
    assert!(sheet
        .values
        .values()
        .any(|value| value["value"] == "最终机构"));
    assert!(sheet
        .values
        .values()
        .any(|value| value["value"].as_f64() == Some(0.0)));
    assert!(!sheet
        .values
        .values()
        .any(|value| value["value"] == "空行不应输出"));
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn named_summary_adds_global_and_local_single_cell_fields() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let first = root.path().join("first_202610.xlsx");
    let second = root.path().join("missing-meta.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 1, "编号")?;
    sheet.write_string(0, 2, "金额")?;
    book.add_worksheet().set_name("Meta")?;
    book.define_name("表头区域_数据", "'数据'!$B$1:$C$1")?;
    book.define_name("任意行汇总区域_数据", "'数据'!$B$2:$C$4")?;
    book.define_name("全局单元格区域.批次", "'Meta'!$A$1")?;
    book.define_name("单元格区域.机构", "'数据'!$F$1")?;
    book.save(&template)?;
    for (path, institution, with_meta) in [(&first, "东区", true), (&second, "西区", false)] {
        let mut book = rust_xlsxwriter::Workbook::new();
        let sheet = book.add_worksheet();
        sheet.set_name("数据")?;
        sheet.write_string(0, 1, "编号")?;
        sheet.write_string(0, 2, "金额")?;
        sheet.write_string(0, 5, institution)?;
        sheet.write_string(1, 1, "A")?;
        sheet.write_number(1, 2, 0.0)?;
        if with_meta {
            let meta = book.add_worksheet();
            meta.set_name("Meta")?;
            meta.write_string(0, 0, "批次甲")?;
        }
        book.save(path)?;
    }
    let template_before = fs::read(&template)?;
    let first_before = fs::read(&first)?;
    let second_before = fs::read(&second)?;
    let mut events = Vec::new();
    let result = pytools_core::summary_ops::summarize_by_named_ranges_with_progress(
        &template,
        &[first.clone(), second.clone()],
        &root.path().join("output"),
        |event| events.push(event),
    )?;
    assert_eq!(result.rows, 2);
    let output = read_workbook(result.path.context("summary output missing")?)?;
    let sheet = output
        .sheets
        .iter()
        .find(|sheet| sheet.name == "数据")
        .context("summary sheet missing")?;
    assert_eq!(sheet.values["A1"]["value"], "来源文件");
    assert_eq!(sheet.values["B1"]["value"], "来源工作表");
    assert_eq!(sheet.values["A2"]["value"], "first_202610");
    assert_eq!(sheet.values["C1"]["value"], "批次");
    assert_eq!(sheet.values["D1"]["value"], "机构");
    assert_eq!(sheet.values["C2"]["value"], "批次甲");
    assert_eq!(sheet.values["D2"]["value"], "东区");
    assert_eq!(sheet.values["F2"]["value"], 0.0);
    assert!(!sheet.values.contains_key("C3"));
    assert_eq!(sheet.values["D3"]["value"], "西区");
    assert!(events.iter().any(|event| event.phase == "metadata"
        && event.status == "warning"
        && event.file_name.as_deref() == Some("missing-meta.xlsx")
        && event.user_message.contains("Meta!A1")));
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&first)?, first_before);
    assert_eq!(fs::read(&second)?, second_before);
    Ok(())
}

#[test]
fn named_template_sheet_only_routes_to_a_matching_source_sheet() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let unmatched = root.path().join("unmatched.xlsx");
    let matched = root.path().join("matched.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("模板")?;
    sheet.write_string(0, 0, "指标")?;
    book.define_name("表头区域", "'模板'!$A$1")?;
    book.define_name("固定行汇总区域", "'模板'!$A$2")?;
    book.define_name("校验区域", "'模板'!$A$3")?;
    book.save(&template)?;

    for (path, name) in [(&unmatched, "数据"), (&matched, "模板")] {
        let mut book = rust_xlsxwriter::Workbook::new();
        let sheet = book.add_worksheet();
        sheet.set_name(name)?;
        sheet.write_string(0, 0, "指标")?;
        sheet.write_number(1, 0, 42.0)?;
        book.save(path)?;
    }
    let before = fs::read(&unmatched)?;
    let error = pytools_core::summary_ops::summarize_by_named_ranges(
        &template,
        &[unmatched.clone()],
        &root.path().join("unmatched-output"),
    )
    .expect_err("a sheet named 模板 must not serve as a generic fallback");
    assert!(format!("{error:#}").contains("没有可汇总的源工作簿"));
    let error = pytools_core::summary_ops::extract_named_validation_regions_with_progress(
        &template,
        &[unmatched.clone()],
        &root.path().join("validation-output"),
        |_| {},
    )
    .expect_err("validation must not use 模板 as a generic fallback");
    assert!(format!("{error:#}").contains("没有源工作簿匹配模板校验区域"));
    assert_eq!(fs::read(&unmatched)?, before);

    let result = pytools_core::summary_ops::summarize_by_named_ranges(
        &template,
        &[matched],
        &root.path().join("matched-output"),
    )?;
    assert_eq!(result.rows, 1);
    Ok(())
}

#[test]
fn named_summary_fallback_merges_source_sheets_and_modes_into_one_tab() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("fallback.xlsx");
    let source = root.path().join("source.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let fallback = book.add_worksheet();
    fallback.set_name("兜底模板")?;
    fallback.write_string(0, 1, "编号")?;
    fallback.write_string(0, 2, "金额")?;
    book.add_worksheet().set_name("Meta")?;
    book.define_name("表头区域", "'兜底模板'!$B$1:$C$1")?;
    book.define_name("任意行汇总区域", "'兜底模板'!$B$2:$C$3")?;
    book.define_name("固定行汇总区域", "'兜底模板'!$B$2:$C$3")?;
    book.define_name("全局单元格区域.批次", "'Meta'!$A$1")?;
    book.define_name("单元格区域.区域", "'兜底模板'!$F$1")?;
    book.save(&template)?;
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("北区")?;
    sheet.write_string(0, 1, "编号")?;
    sheet.write_string(0, 2, "金额")?;
    sheet.write_string(0, 5, "北部")?;
    sheet.write_string(1, 1, "甲")?;
    sheet.write_number(1, 2, 10.0)?;
    sheet.write_string(3, 1, "乙")?;
    sheet.write_number(3, 2, 0.0)?;
    let second_source_sheet = book.add_worksheet();
    second_source_sheet.set_name("南区")?;
    second_source_sheet.write_string(0, 1, "编号")?;
    second_source_sheet.write_string(0, 2, "金额")?;
    second_source_sheet.write_string(0, 5, "南部")?;
    second_source_sheet.write_string(1, 1, "丙")?;
    second_source_sheet.write_number(1, 2, 20.0)?;
    let meta = book.add_worksheet();
    meta.set_name("Meta")?;
    meta.write_string(0, 0, "批次甲")?;
    book.save(&source)?;
    let template_before = fs::read(&template)?;
    let source_before = fs::read(&source)?;
    let result = pytools_core::summary_ops::summarize_by_named_ranges(
        &template,
        &[source.clone()],
        &root.path().join("output"),
    )?;
    // 任意行区域按有数据的行收敛（北区甲、北区乙、南区丙 = 3 行），
    // 固定行区域把声明的 B2:C3 两行全输出（北区 2 + 南区 2 = 4 行）；
    // 完全无数据的 Meta 工作表被兜底路由兜进来但不产出空行。
    assert_eq!(result.rows, 7);
    let output = read_workbook(result.path.context("summary output missing")?)?;
    assert_eq!(
        output
            .sheets
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect::<Vec<_>>(),
        ["兜底模板"]
    );
    let fallback = &output.sheets[0];
    assert_eq!(fallback.values["C2"]["value"], "批次甲");
    assert_eq!(fallback.values["D2"]["value"], "北部");
    assert_eq!(fallback.values["E2"]["value"], "甲");
    assert_eq!(fallback.values["E3"]["value"], "乙");
    assert_eq!(fallback.values["F3"]["value"], 0.0);
    assert!(fallback
        .values
        .values()
        .any(|value| value["value"] == "南区"));
    assert!(fallback.values.values().any(|value| value["value"] == "丙"));
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn named_summary_uses_structure_checked_fallback_after_direct_route_mismatch() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template-with-fallback.xlsx");
    let source = root.path().join("source.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let direct = book.add_worksheet();
    direct.set_name("数据")?;
    direct.write_string(0, 0, "正式模板表头")?;
    direct.write_string(0, 1, "结构A")?;
    let fallback = book.add_worksheet();
    fallback.set_name("兜底模板")?;
    fallback.write_string(0, 0, "兜底表头")?;
    book.define_name("表头区域_数据", "'数据'!$A$1")?;
    book.define_name("任意行汇总区域_数据", "'数据'!$A$2:$A$3")?;
    book.define_name("表结构区域_数据", "'数据'!$B$1")?;
    book.define_name("表头区域", "'兜底模板'!$A$1")?;
    book.define_name("任意行汇总区域", "'兜底模板'!$A$2:$A$3")?;
    book.save(&template)?;

    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "兜底表头")?;
    sheet.write_string(0, 1, "结构B")?;
    sheet.write_string(1, 0, "数据行")?;
    book.save(&source)?;

    let mut events = Vec::new();
    let result = pytools_core::summary_ops::summarize_by_named_ranges_with_progress(
        &template,
        &[source],
        &root.path().join("output"),
        |event| events.push(event),
    )?;
    assert_eq!(result.rows, 1);
    assert!(result.skipped_sources.is_empty());
    let output = read_workbook(result.path.context("summary output missing")?)?;
    let fallback = output
        .sheets
        .iter()
        .find(|sheet| sheet.name == "兜底模板")
        .context("fallback summary sheet missing")?;
    assert_eq!(fallback.values["C2"]["value"], "数据行");
    assert!(events.iter().any(|event| event.phase == "sheet_validation"
        && event.status == "warning"
        && event.user_message.contains("未通过直接模板")
        && event.user_message.contains("表结构校验")
        && event.user_message.contains("继续检查兜底模板")));
    assert!(events.iter().any(|event| event.phase == "sheet_validation"
        && event.status == "succeeded"
        && event.user_message.contains("已路由至兜底模板")
        && event.user_message.contains("未配置表结构区域")));
    Ok(())
}

#[test]
fn named_summary_rejects_duplicate_and_multicell_metadata_fields() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let source = root.path().join("source.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "编号")?;
    book.add_worksheet().set_name("Meta")?;
    book.define_name("表头区域", "'数据'!$A$1")?;
    book.define_name("任意行汇总区域", "'数据'!$A$2:$A$3")?;
    book.define_name("全局单元格区域.机构", "'Meta'!$A$1")?;
    book.define_name("单元格区域.机构", "'数据'!$F$1")?;
    book.save(&template)?;
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "编号")?;
    sheet.write_string(1, 0, "A")?;
    book.save(&source)?;
    let before = fs::read(&source)?;
    let error = pytools_core::summary_ops::summarize_by_named_ranges(
        &template,
        &[source.clone()],
        &root.path().join("output"),
    )
    .unwrap_err();
    assert!(format!("{error:#}").contains("存在重复的单元格区域字段名"));
    assert_eq!(fs::read(&source)?, before);

    let invalid_template = root.path().join("invalid-region.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "编号")?;
    book.define_name("表头区域", "'数据'!$A$1")?;
    book.define_name("任意行汇总区域", "'数据'!$A$2:$A$3")?;
    book.define_name("单元格区域.机构", "'数据'!$F$1:$G$1")?;
    book.save(&invalid_template)?;
    let error = pytools_core::summary_ops::summarize_by_named_ranges(
        &invalid_template,
        &[source.clone()],
        &root.path().join("output"),
    )
    .unwrap_err();
    assert!(format!("{error:#}").contains("必须只定位一个单元格"));
    assert_eq!(fs::read(&source)?, before);
    Ok(())
}

#[test]
fn named_summary_uses_header_region_as_labels_without_structure_validation() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let source = root.path().join("bad-header.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "编号")?;
    book.define_name("表头区域", "'数据'!$A$1")?;
    book.define_name("任意行汇总区域", "'数据'!$A$2:$A$3")?;
    book.save(&template)?;
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "错误表头")?;
    sheet.write_string(1, 0, "A")?;
    book.save(&source)?;
    let before = fs::read(&source)?;
    let mut events = Vec::new();
    let result = pytools_core::summary_ops::summarize_by_named_ranges_with_progress(
        &template,
        &[source.clone()],
        &root.path().join("output"),
        |event| events.push(event),
    )?;
    assert_eq!(result.rows, 1);
    assert!(result.skipped_sources.is_empty());
    let output = read_workbook(result.path.context("summary output missing")?)?;
    let sheet = output
        .sheets
        .iter()
        .find(|sheet| sheet.name == "数据")
        .context("summary worksheet missing")?;
    assert_eq!(sheet.values["C1"]["value"], "编号");
    assert_eq!(sheet.values["C2"]["value"], "A");
    assert!(!events.iter().any(|event| event.phase == "source_structure"));
    assert_eq!(fs::read(&source)?, before);
    Ok(())
}

#[test]
fn named_summary_preserves_saved_formula_results_and_excel_errors() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let source = root.path().join("source.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "金额")?;
    book.define_name("表头区域", "'数据'!$A$1")?;
    book.define_name("任意行汇总区域", "'数据'!$A$2:$A$3")?;
    book.save(&template)?;
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "金额")?;
    sheet.write_formula(1, 0, rust_xlsxwriter::Formula::new("=1+1").set_result("2"))?;
    sheet.write_formula(
        2,
        0,
        rust_xlsxwriter::Formula::new("=1/0").set_result("#DIV/0!"),
    )?;
    book.save(&source)?;
    let before = fs::read(&source)?;
    let result = pytools_core::summary_ops::summarize_by_named_ranges(
        &template,
        &[source.clone()],
        &root.path().join("output"),
    )?;
    let output = read_workbook(result.path.context("summary output missing")?)?;
    let sheet = output
        .sheets
        .iter()
        .find(|sheet| sheet.name == "数据")
        .context("summary sheet missing")?;
    assert_eq!(sheet.values["C2"]["value"], 2.0);
    assert_eq!(sheet.values["C3"]["type"], "error");
    assert_eq!(sheet.values["C3"]["value"], "#DIV/0!");
    assert!(!sheet.formulas.contains_key("C2"));
    assert!(!sheet.formulas.contains_key("C3"));
    assert_eq!(fs::read(&source)?, before);
    Ok(())
}

#[test]
fn named_summary_rejects_formula_without_a_saved_result() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let source = root.path().join("source.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "金额")?;
    book.define_name("表头区域", "'数据'!$A$1")?;
    book.define_name("任意行汇总区域", "'数据'!$A$2:$A$3")?;
    book.save(&template)?;
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.set_formula_result_default("");
    sheet.write_string(0, 0, "金额")?;
    sheet.write_formula(1, 0, rust_xlsxwriter::Formula::new("=1+1"))?;
    book.save(&source)?;
    let mut archive = zip::ZipArchive::new(fs::File::open(&source)?)?;
    let without_cache = root.path().join("without-cache.xlsx");
    let mut rewritten = zip::ZipWriter::new(fs::File::create(&without_cache)?);
    for index in 0..archive.len() {
        let mut member = archive.by_index(index)?;
        let name = member.name().to_owned();
        let mut data = Vec::new();
        std::io::Read::read_to_end(&mut member, &mut data)?;
        if name == "xl/worksheets/sheet1.xml" {
            let xml = String::from_utf8(data)?;
            let cached = "<c r=\"A2\" t=\"str\"><f>1+1</f><v></v></c>";
            assert!(xml.contains(cached));
            data = xml
                .replace(cached, "<c r=\"A2\"><f>1+1</f></c>")
                .into_bytes();
        }
        rewritten.start_file(name, zip::write::SimpleFileOptions::default())?;
        std::io::Write::write_all(&mut rewritten, &data)?;
    }
    rewritten.finish()?;
    drop(archive);
    fs::copy(&without_cache, &source)?;
    let before = fs::read(&source)?;
    let error = pytools_core::summary_ops::summarize_by_named_ranges(
        &template,
        &[source.clone()],
        &root.path().join("output"),
    )
    .unwrap_err();
    assert!(
        format!("{error:#}").contains("没有可用的已保存结果"),
        "{error:#}"
    );
    assert!(!root.path().join("output").exists());
    assert_eq!(fs::read(&source)?, before);
    Ok(())
}

#[test]
fn named_summary_accepts_a_saved_empty_formula_result() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let source = root.path().join("source.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "金额")?;
    book.define_name("表头区域", "'数据'!$A$1")?;
    book.define_name("任意行汇总区域", "'数据'!$A$2:$A$3")?;
    book.save(&template)?;
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.set_formula_result_default("");
    sheet.write_string(0, 0, "金额")?;
    sheet.write_formula(
        1,
        0,
        rust_xlsxwriter::Formula::new("=IF(1=1,\"\",1)").set_result(""),
    )?;
    book.save(&source)?;
    let before = fs::read(&source)?;
    let result = pytools_core::summary_ops::summarize_by_named_ranges(
        &template,
        &[source.clone()],
        &root.path().join("output"),
    )?;
    assert_eq!(result.rows, 0);
    assert_eq!(fs::read(&source)?, before);
    Ok(())
}

#[test]
fn named_summary_orders_multiple_regions_before_source_files() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("template.xlsx");
    let first = root.path().join("first.xlsx");
    let second = root.path().join("second.xlsx");
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "第一组")?;
    sheet.write_string(0, 1, "第二组")?;
    book.define_name("表头区域", "'数据'!$A$1:$B$1")?;
    book.define_name("固定行汇总区域_1", "'数据'!$A$2")?;
    book.define_name("固定行汇总区域_2", "'数据'!$B$2")?;
    book.save(&template)?;
    for (path, prefix) in [(&first, "甲"), (&second, "乙")] {
        let mut book = rust_xlsxwriter::Workbook::new();
        let sheet = book.add_worksheet();
        sheet.set_name("数据")?;
        sheet.write_string(0, 0, "第一组")?;
        sheet.write_string(0, 1, "第二组")?;
        sheet.write_string(1, 0, format!("{prefix}一"))?;
        sheet.write_string(1, 1, format!("{prefix}二"))?;
        book.save(path)?;
    }
    let first_before = fs::read(&first)?;
    let second_before = fs::read(&second)?;
    let result = pytools_core::summary_ops::summarize_by_named_ranges(
        &template,
        &[first.clone(), second.clone()],
        &root.path().join("output"),
    )?;
    let output = read_workbook(result.path.context("summary output missing")?)?;
    let sheet = output
        .sheets
        .iter()
        .find(|sheet| sheet.name == "数据")
        .context("summary sheet missing")?;
    assert_eq!(sheet.values["C2"]["value"], "甲一");
    assert_eq!(sheet.values["C3"]["value"], "乙一");
    assert_eq!(sheet.values["C4"]["value"], "甲二");
    assert_eq!(sheet.values["C5"]["value"], "乙二");
    assert_eq!(fs::read(&first)?, first_before);
    assert_eq!(fs::read(&second)?, second_before);
    Ok(())
}

#[test]
fn named_summary_recursive_folder_prefers_nested_sources_and_ignores_results() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let template = root.path().join("template.xlsx");
    let input_dir = root.path().join("input");
    let nested_dir = input_dir.join("机构");
    let results_dir = input_dir.join("执行结果");
    fs::create_dir_all(&nested_dir)?;
    fs::create_dir_all(&results_dir)?;
    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    sheet.set_name("数据")?;
    sheet.write_string(0, 0, "编号")?;
    book.define_name("表头区域", "'数据'!$A$1")?;
    book.define_name("任意行汇总区域", "'数据'!$A$2:$A$3")?;
    book.save(&template)?;
    for (path, value) in [
        (input_dir.join("root.xlsx"), "根目录"),
        (nested_dir.join("nested.xlsx"), "子目录"),
        (results_dir.join("old.xlsx"), "旧结果"),
    ] {
        let mut book = rust_xlsxwriter::Workbook::new();
        let sheet = book.add_worksheet();
        sheet.set_name("数据")?;
        sheet.write_string(0, 0, "编号")?;
        sheet.write_string(1, 0, value)?;
        book.save(path)?;
    }
    let input = format!(
        "1\n3\n{}\n3\n{}\n0\n0\n",
        template.display(),
        input_dir.display()
    );
    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let logs = root.path().join("app").join("logs");
    let (_, history, _) = read_single_history(&logs, "PT-6-2_")?;
    assert_eq!(history["input_stats"]["selected"], 1);
    assert_eq!(history["summary"]["rows"], 1);
    let summary = read_workbook(
        history["summary"]["path"]
            .as_str()
            .context("summary path missing")?,
    )?;
    assert_eq!(summary.sheets[0].values["C2"]["value"], "子目录");
    Ok(())
}

#[test]
fn summary_named_ranges_cli_is_a_real_standalone_entry() -> Result<()> {
    let root = TestDirectory::new()?;
    let template = root.path().join("named template.xlsx");
    let source = root.path().join("source branch.xlsx");
    let output_dir = root.path().join("output");
    create_named_range_template(&template)?;
    create_named_range_source(&source, "结构A", true)?;
    let template_before = fs::read(&template)?;
    let source_before = fs::read(&source)?;
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("summary-named-ranges")
        .arg("--template")
        .arg(&template)
        .arg("--output-dir")
        .arg(&output_dir)
        .arg("--log-view")
        .arg("off")
        .arg(&source)
        .output()
        .context("run standalone named-range summary CLI")?;
    assert!(
        output.status.success(),
        "named-range CLI failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let result: Value = serde_json::from_slice(&output.stdout)?;
    assert_eq!(result["saved"], true);
    assert_eq!(result["rows"], 5);
    assert_eq!(result["execution"]["reader_engine"], "calamine");
    assert_eq!(result["execution"]["writer_engine"], "rust_xlsxwriter");
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

/// 2026-11-09 用户要求把按批注汇总纳入工具（原为明确的排除项）。
/// 入口挂在数据菜单 1-4，原 1-4/1-5/1-6 顺延为 1-5/1-6/1-7。
#[test]
fn comment_summary_is_exposed_by_the_data_menu() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let output = run_menu(&config, "1\n0\n0\n")?;
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("4  按批注汇总（模板+源文件）"), "{stdout}");
    // 编号顺延后不能出现两个同名入口。
    assert_eq!(
        stdout
            .lines()
            .filter(|line| line.contains("按批注汇总（模板+源文件）"))
            .count(),
        1,
        "{stdout}"
    );
    Ok(())
}

#[test]
fn summary_comments_cli_matches_python_missing_region_error() -> Result<()> {
    let root = TestDirectory::new()?;
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures/summary_comments/merged_children_source.xlsx");
    let output_dir = root.path().join("output");
    let log_dir = root.path().join("logs");
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("summary-comments")
        .arg("--template")
        .arg(&fixture)
        .arg("--output-dir")
        .arg(&output_dir)
        .arg("--log-dir")
        .arg(&log_dir)
        .arg("--log-view")
        .arg("off")
        .arg(&fixture)
        .output()
        .context("run PT-6-2 with a workbook lacking comment regions")?;

    assert_eq!(output.status.code(), Some(2));
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(
        stderr.contains("模板未识别到可用批注区域（需包含 行区域N/#N 与 列区域N/#N）。"),
        "unexpected PT-6-2 error: {stderr}"
    );
    assert!(
        !output_dir.exists() || fs::read_dir(&output_dir)?.next().is_none(),
        "invalid comment template must not produce an output workbook"
    );
    Ok(())
}

#[test]
fn interactive_menu_returns_failure_when_summary_input_is_corrupt() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let corrupt = root.path().join("corrupt input.xlsx");
    fs::write(&corrupt, b"not an xlsx workbook")?;

    let input = format!(
        r#"1
2
1
{}
"#,
        corrupt.display()
    );
    let output = run_menu(&config, &input)?;
    assert!(!output.status.success());
    let stderr_text = String::from_utf8_lossy(&output.stderr);
    assert!(
        stderr_text.contains("命令执行失败") || stderr_text.contains("pytools:"),
        "CLI failure should be surfaced to stderr: {stderr_text}"
    );

    let logs = root.path().join("app").join("logs");
    let (_history_path, history, _) = read_single_history(&logs, "PT-6-1_")?;
    assert_eq!(history["status"], "failed");
    assert_eq!(history["failure"]["stage"], "extent_scan");
    Ok(())
}

fn create_app_config(root: &Path) -> Result<PathBuf> {
    let config = root.join("app").join("config").join("config.xlsx");
    fs::create_dir_all(config.parent().context("config parent missing")?)?;
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("全局配置")?;
    worksheet.write_string(0, 0, "键")?;
    worksheet.write_string(0, 1, "值")?;
    worksheet.write_string(0, 2, "备注")?;
    worksheet.write_string(1, 0, "输出目录")?;
    worksheet.write_string(1, 1, "output")?;
    worksheet.write_string(2, 0, "日志目录")?;
    worksheet.write_string(2, 1, "logs")?;
    workbook
        .save(&config)
        .context("save interactive global configuration")?;
    Ok(config)
}

fn create_used_range_source(path: &Path, area: &str, amount: f64) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("Data")?;
    worksheet.write_string(0, 0, "名称")?;
    worksheet.write_string(0, 1, "金额")?;
    worksheet.write_string(1, 0, area)?;
    worksheet.write_number(1, 1, amount)?;
    workbook
        .save(path)
        .context("save interactive used-range workbook")
}

#[cfg(windows)]
#[test]
fn linked_menu_quick_summary_replaces_only_the_selected_sheet() -> Result<()> {
    check_quick_summary_replaces_only_selected_sheet("2", "aspose_rust")
}

#[test]
fn openpyxl_menu_quick_summary_replaces_only_the_selected_sheet() -> Result<()> {
    check_quick_summary_replaces_only_selected_sheet("3", "openpyxl_worker")
}

fn check_quick_summary_replaces_only_selected_sheet(route: &str, engine: &str) -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_app_config(root.path())?;
    let source = root.path().join("数据 来源.xlsx");
    let target = root.path().join("目标 汇总.xlsx");
    create_used_range_source(&source, "北区", 11.0)?;
    let original_source = fs::read(&source)?;
    let mut workbook = rust_xlsxwriter::Workbook::new();
    workbook.add_worksheet().set_name("前表")?.write_string(0, 0, "保留")?;
    let replaced = workbook.add_worksheet().set_name("指定汇总")?;
    replaced.write_string(0, 0, "旧记录")?;
    replaced.set_column_width(0, 33)?;
    let untouched = workbook.add_worksheet().set_name("后表")?;
    if engine == "aspose_rust" {
        untouched.write_formula(0, 0, rust_xlsxwriter::Formula::new("40+2").set_result("42"))?;
    } else {
        // Openpyxl's existing range preflight refuses saved formula caches.
        untouched.write_number(0, 0, 42)?;
    }
    workbook.save(&target)?;
    let keys = format!("1\n2\n2\n{}\n{route}\n{}\n指定汇总\n0\n", source.display(), target.display());
    let output = run_menu_view(&config, &keys, "developer")?;
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(output.status.success(), "{stderr}");
    assert!(stderr.contains(&format!("已使用 {engine} 替换工作表")), "{stderr}");
    let book = excel_reader::read_workbook(&target)?;
    assert_eq!(book.sheets.iter().map(|s| s.name.as_str()).collect::<Vec<_>>(), ["前表", "指定汇总", "后表"]);
    assert_eq!(book.sheets[0].values["A1"]["value"], "保留");
    assert!(book.sheets[1].values.values().any(|cell| cell["value"] == "北区"));
    assert!(book.sheets[1].values.values().any(|cell| cell["value"] == 11.0));
    assert_eq!(book.sheets[2].values["A1"]["value"], 42.0);
    if engine == "aspose_rust" {
        assert_eq!(book.sheets[2].formulas["A1"], "40+2");
    }
    assert_eq!(fs::read(&source)?, original_source);
    Ok(())
}

fn create_named_range_template(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("数据")?;
    worksheet.write_string(0, 0, "结构A")?;
    worksheet.write_string(0, 1, "结构版本A")?;
    worksheet.write_string(1, 1, "资产")?;
    worksheet.write_string(2, 1, "贷款余额")?;
    worksheet.write_string(1, 2, "资产")?;
    worksheet.write_string(2, 2, "存款余额")?;
    worksheet.write_string(1, 3, "机构")?;
    worksheet.write_string(2, 3, "名称")?;
    worksheet.write_string(8, 5, "指标")?;
    worksheet.write_string(8, 6, "金额")?;
    workbook.define_name("表结构区域_1", "'数据'!$A$1:$B$1")?;
    workbook.define_name("表头区域_1", "'数据'!$B$2:$D$3")?;
    workbook.define_name("任意行汇总区域_1", "'数据'!$B$4:$D$5")?;
    workbook.define_name("表头区域_2", "'数据'!$F$9:$G$9")?;
    workbook.define_name("固定行汇总区域_2", "'数据'!$F$10:$G$11")?;
    workbook.define_name("校验区域_1", "'数据'!$A$1")?;
    workbook.save(path).context("save named-range template")
}

fn create_named_range_template_missing_group_header(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("1人民币")?;
    worksheet.write_string(0, 0, "有效表头")?;
    workbook.define_name("表头区域_1", "'1人民币'!$A$1")?;
    workbook.define_name("固定行汇总区域_1", "'1人民币'!$A$2")?;
    workbook.define_name("固定行汇总区域_2", "'1人民币'!$B$2")?;
    workbook
        .save(path)
        .context("save incomplete named-range template")
}

fn create_multi_sheet_named_range_template(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let deposit = workbook.add_worksheet();
    deposit.set_name("存款")?;
    deposit.write_string(0, 0, "机构")?;
    deposit.write_string(0, 1, "余额")?;

    let loan = workbook.add_worksheet();
    loan.set_name("贷款")?;
    loan.write_string(0, 0, "机构名称")?;
    loan.write_string(0, 1, "发放金额")?;

    let notes = workbook.add_worksheet();
    notes.set_name("说明")?;
    notes.write_string(0, 0, "仅供说明")?;

    workbook.define_name("表头区域_1", "'存款'!$A$1:$B$1")?;
    workbook.define_name("固定行汇总区域_1", "'存款'!$A$2:$B$2")?;
    workbook.define_name("表头区域_2", "'贷款'!$A$1:$B$1")?;
    workbook.define_name("任意行汇总区域_2", "'贷款'!$A$2:$B$4")?;
    workbook
        .save(path)
        .context("save multi-sheet named-range template")
}

fn create_worksheet_scoped_named_range_template(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let deposit = workbook.add_worksheet();
    deposit.set_name("存款")?;
    deposit.write_string(0, 0, "机构")?;
    deposit.write_string(0, 1, "余额")?;

    let loan = workbook.add_worksheet();
    loan.set_name("贷款")?;
    loan.write_string(0, 0, "机构名称")?;
    loan.write_string(0, 1, "发放金额")?;

    workbook.define_name("表头区域_1", "'存款'!$A$1:$B$1")?;
    workbook.define_name("固定行汇总区域_1", "'存款'!$A$2:$B$2")?;
    workbook.define_name("表头区域_2", "'贷款'!$A$1:$B$1")?;
    // Reproduce the user's template, where the sole data region on the second
    // worksheet has a different suffix from that worksheet's header region.
    workbook.define_name("任意行汇总区域_1", "'贷款'!$A$2:$B$4")?;
    workbook
        .save(path)
        .context("save worksheet-scoped named-range template")
}

fn create_multi_sheet_named_range_source(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let deposit = workbook.add_worksheet();
    deposit.set_name("存款")?;
    deposit.write_string(0, 0, "机构")?;
    deposit.write_string(0, 1, "余额")?;
    deposit.write_string(1, 0, "甲行")?;
    deposit.write_number(1, 1, 100.0)?;

    let loan = workbook.add_worksheet();
    loan.set_name("贷款")?;
    loan.write_string(0, 0, "机构名称")?;
    loan.write_string(0, 1, "发放金额")?;
    loan.write_string(1, 0, "乙行")?;
    loan.write_number(1, 1, 200.0)?;
    loan.write_string(2, 0, "丙行")?;
    loan.write_number(2, 1, 300.0)?;

    let notes = workbook.add_worksheet();
    notes.set_name("说明")?;
    notes.write_string(1, 0, "此表没有模板表头，不应汇总")?;
    workbook
        .save(path)
        .context("save multi-sheet named-range source")
}

fn create_named_range_source(
    path: &Path,
    structure: &str,
    include_second_detail: bool,
) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("数据")?;
    worksheet.write_string(0, 0, structure)?;
    worksheet.write_string(
        0,
        1,
        if structure == "结构A" {
            "结构版本A"
        } else {
            "结构版本B"
        },
    )?;
    worksheet.write_string(1, 1, "资产")?;
    worksheet.write_string(2, 1, "贷款余额")?;
    worksheet.write_string(1, 2, "资产")?;
    worksheet.write_string(2, 2, "存款余额")?;
    worksheet.write_string(1, 3, "机构")?;
    worksheet.write_string(2, 3, "名称")?;
    worksheet.write_string(8, 5, "指标")?;
    worksheet.write_string(8, 6, "金额")?;
    worksheet.write_string(3, 1, "甲")?;
    worksheet.write_number(3, 2, 0.0)?;
    worksheet.write_string(3, 3, "记录甲")?;
    if include_second_detail {
        worksheet.write_string(5, 1, "乙")?;
        worksheet.write_number(5, 2, 2.0)?;
        worksheet.write_string(5, 3, "记录乙")?;
        worksheet.write_number(6, 2, 0.0)?;
    }
    worksheet.write_string(9, 5, "总计")?;
    worksheet.write_number(9, 6, 3.0)?;
    worksheet.write_string(499, 25, "不应输出")?;
    let stale_format = rust_xlsxwriter::Format::new().set_bold();
    worksheet.write_blank(399, 1, &stale_format)?;
    workbook.save(path).context("save named-range source")
}

fn create_arbitrary_row_template(path: &Path) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("数据")?;
    worksheet.write_string(0, 0, "结构A")?;
    worksheet.write_string(1, 2, "单位")?;
    worksheet.write_string(2, 2, "名称")?;
    worksheet.write_string(1, 3, "金额")?;
    worksheet.write_string(2, 3, "本期")?;
    worksheet.write_string(1, 4, "备注")?;
    worksheet.write_string(2, 4, "类别")?;
    worksheet.write_string(4, 2, "模板样例")?;
    worksheet.write_number(4, 3, 1.0)?;
    worksheet.write_string(4, 4, "模板备注")?;
    workbook.define_name("表结构区域_1", "'数据'!$A$1")?;
    workbook.define_name("表头区域_1", "'数据'!$C$2:$E$3")?;
    workbook.define_name("任意行汇总区域_1", "'数据'!$C$5:$E$6")?;
    workbook.save(path).context("save arbitrary-row template")
}

fn create_arbitrary_row_source(path: &Path) -> Result<usize> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let worksheet = workbook.add_worksheet();
    worksheet.set_name("数据")?;
    worksheet.write_string(0, 0, "结构A")?;
    worksheet.write_string(1, 2, "单位")?;
    worksheet.write_string(2, 2, "名称")?;
    worksheet.write_string(1, 3, "金额")?;
    worksheet.write_string(2, 3, "本期")?;
    worksheet.write_string(1, 4, "备注")?;
    worksheet.write_string(2, 4, "类别")?;
    let mut expected_rows = 0;
    for row in 4..=199 {
        if row % 7 == 0 {
            continue;
        }
        expected_rows += 1;
        if row == 99 {
            worksheet.write_number(row, 3, 0.0)?;
        } else {
            worksheet.write_string(row, 2, format!("机构-{row}"))?;
            worksheet.write_number(row, 3, (row - 3) as f64)?;
            worksheet.write_string(row, 4, format!("明细-{row}"))?;
        }
    }
    worksheet.write_blank(119, 2, &rust_xlsxwriter::Format::new().set_bold())?;
    worksheet.write_string(199, 2, "最终机构")?;
    worksheet.write_number(199, 3, 200.0)?;
    worksheet.write_string(199, 4, "最后有效行")?;
    worksheet.write_string(499, 25, "空行不应输出")?;
    workbook.save(path).context("save arbitrary-row source")?;
    Ok(expected_rows)
}

fn run_menu(config: &Path, input: &str) -> Result<Output> {
    run_menu_view(config, input, "developer")
}

fn run_menu_view(config: &Path, input: &str, view: &str) -> Result<Output> {
    let log_dir = config
        .parent()
        .and_then(Path::parent)
        .context("configuration app directory missing")?
        .join("logs");
    let mut child = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("menu")
        .arg("--config")
        .arg(config)
        .arg("--log-dir")
        .arg(log_dir)
        .arg("--log-view")
        .arg(view)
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
    let output = child
        .wait_with_output()
        .context("wait for interactive menu")?;
    logging_evidence::capture(view, &output)?;
    Ok(output)
}

fn read_single_history(log_dir: &Path, prefix: &str) -> Result<(PathBuf, Value, String)> {
    let path = fs::read_dir(log_dir)?
        .map(|entry| entry.map(|entry| entry.path()))
        .collect::<std::io::Result<Vec<_>>>()?
        .into_iter()
        .find(|path| {
            path.file_name()
                .is_some_and(|name| name.to_string_lossy().starts_with(prefix))
        })
        .with_context(|| format!("no {prefix} history in {}", log_dir.display()))?;
    let bytes = fs::read(&path)?;
    let text = String::from_utf8_lossy(&bytes).into_owned();
    let history = serde_json::from_slice(&bytes).context("parse interactive run history")?;
    Ok((path, history, text))
}
