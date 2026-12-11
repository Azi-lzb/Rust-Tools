use anyhow::{Context, Result};
use excel_reader::read_workbook;
use serde_json::Value;
use std::{
    fs,
    io::{Cursor, Read, Write},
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
            "pytools-timeline-menu-{}-{nonce}-{serial}",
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
fn interactive_v2_data_menu_routes_compare_wide_summary_and_precheck() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let template = root.path().join("template.xlsx");
    let compare_source = root.path().join("sample compare source.xlsx");
    let wide_source_dir = root.path().join("z sample wide sources");
    let wide_source = wide_source_dir.join("sample wide source.xlsx");
    let nested_source_dir = wide_source_dir.join("nested");
    fs::create_dir_all(&nested_source_dir)?;
    let nested_wide_source = nested_source_dir.join("sample nested wide source.xlsx");
    let earlier_source_dir = root.path().join("a sample wide sources");
    fs::create_dir_all(&earlier_source_dir)?;
    let earlier_wide_source = earlier_source_dir.join("sample earliest source.xlsx");
    create_wide_source(&template, "模板甲", 10.0)?;
    create_wide_source(&compare_source, "来源甲", 12.0)?;
    create_wide_source(&wide_source, "宽表甲", 17.5)?;
    create_wide_source(&nested_wide_source, "宽表乙", 27.5)?;
    create_wide_source(&earlier_wide_source, "宽表丙", 37.5)?;
    let wide_source_before = fs::read(&wide_source)?;
    let nested_wide_source_before = fs::read(&nested_wide_source)?;
    let earlier_wide_source_before = fs::read(&earlier_wide_source)?;

    // 结果断言依赖 JSON 输出，compare 路由显式使用 developer 视图。
    let compare = run_menu_with_view(
        &config,
        "developer",
        &format!(
            "1
6
{}
{}
0
",
            template.display(),
            compare_source.display()
        ),
    )?;
    assert!(
        compare.status.success(),
        "timeline compare menu failed: {}",
        String::from_utf8_lossy(&compare.stderr)
    );
    let compare_stdout = String::from_utf8_lossy(&compare.stdout);
    assert!(compare_stdout.contains("1  数据提取与汇总"));
    assert!(compare_stdout.contains("6  表头路径比对与映射"));
    assert!(compare_stdout.contains("选择表头路径比对模板"));
    assert!(compare_stdout.contains(r#""output""#));
    let output_dir = root.path().join("app").join("output");
    assert!(find_output(&output_dir, "compare_3_9_3_")?.is_file());

    let no_suffix = run_menu(
        &config,
        &format!(
            "1
1
3
3
{};{}
0
",
            wide_source_dir.display(),
            earlier_source_dir.display()
        ),
    )?;
    assert!(
        no_suffix.status.success(),
        "no-suffix wide summary menu failed: {}",
        String::from_utf8_lossy(&no_suffix.stderr)
    );
    assert!(String::from_utf8_lossy(&no_suffix.stdout).contains("1  时序宽表汇总"));
    // 文件夹模式不再逐个列出文件名，只显示计数；展开顺序由输出工作簿行序验证。
    let no_suffix_stdout = String::from_utf8_lossy(&no_suffix.stdout);
    assert!(no_suffix_stdout.contains("递归共识别文件 3 个"));
    assert!(!no_suffix_stdout.contains("sample nested wide source.xlsx"));
    let no_suffix_output = find_output(&output_dir, "行头不加后缀")?;
    let no_suffix_dump = read_workbook(&no_suffix_output)?;
    let wide_sheet = no_suffix_dump
        .sheets
        .iter()
        .find(|sheet| sheet.name == "WideRule")
        .context("wide summary sheet missing")?;
    let wide_rows = wide_sheet
        .values
        .iter()
        .filter_map(|(address, cell)| {
            let row: u32 = address[1..].parse().ok()?;
            cell.get("value")
                .and_then(Value::as_str)
                .map(|value| (row, value.to_owned()))
        })
        .collect::<Vec<_>>();
    assert!(wide_rows.iter().any(|(_, value)| value == "宽表甲"));
    assert!(wide_rows.iter().any(|(_, value)| value == "宽表乙"));
    assert!(wide_rows.iter().any(|(_, value)| value == "宽表丙"));
    // 展开顺序（更早目录 < 嵌套子目录 < 顶层目录，按路径排序）
    // 通过 run-events 事件日志中 file_name 的首次出现顺序验证。
    let events_dir = root.path().join("app").join("logs").join("run-events");
    let event_log = fs::read_dir(&events_dir)?
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.path())
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("1-1_") && name.ends_with(".jsonl"))
        })
        .with_context(|| "1-1 event log missing")?;
    // 可能存在多次 1-1 运行（本用例后续没有，但并行用例可能重入同一 root
    // 布局）；合并所有 1-1 事件日志后再判定首现顺序。
    let mut event_text = String::new();
    for path in fs::read_dir(&events_dir)?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .filter(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("1-1_") && name.ends_with(".jsonl"))
        })
    {
        event_text.push_str(&fs::read_to_string(&path)?);
    }
    let first_position = |needle: &str| {
        event_text
            .find(needle)
            .with_context(|| format!("{needle} missing from events"))
    };
    let earlier_event = first_position("earliest")?;
    let nested_event = first_position("nested")?;
    let top_level_event = first_position("sample wide source.xlsx")?;
    assert!(earlier_event < nested_event && nested_event < top_level_event);
    assert_eq!(fs::read(&wide_source)?, wide_source_before);
    assert_eq!(fs::read(&nested_wide_source)?, nested_wide_source_before);
    assert_eq!(fs::read(&earlier_wide_source)?, earlier_wide_source_before);

    let precheck = run_menu(
        &config, "1
7
0
",
    )?;
    assert!(
        precheck.status.success(),
        "timeline precheck menu failed: {}",
        String::from_utf8_lossy(&precheck.stderr)
    );
    let precheck_stdout = String::from_utf8_lossy(&precheck.stdout);
    assert!(precheck_stdout.contains("7  时序配置预校验"));
    assert!(precheck_stdout.contains("预校验完成：错误 0 项，警告 0 项"));
    assert!(
        precheck_stdout.contains("读取 files_selected=1"),
        "{precheck_stdout}"
    );
    assert!(
        precheck_stdout.contains("技术路径 Calamine"),
        "{precheck_stdout}"
    );
    assert!(
        precheck_stdout.contains("结果 总耗时="),
        "{precheck_stdout}"
    );
    assert!(precheck_stdout.contains("时序配置预校验通过。"));
    assert!(precheck_stdout.contains("再见。"));
    assert!(!precheck_stdout.contains(r#""errors""#));
    Ok(())
}

#[test]
fn wide_summary_menu_current_folder_mode_excludes_nested_sources() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let source_dir = root.path().join("sample current-level sources");
    let nested_dir = source_dir.join("nested");
    fs::create_dir_all(&nested_dir)?;
    let current_source = source_dir.join("sample current-level source.xlsx");
    let nested_source = nested_dir.join("sample nested source.xlsx");
    create_wide_source(&current_source, "仅当前层", 17.5)?;
    create_wide_source(&nested_source, "不应进入", 27.5)?;
    let current_source_before = fs::read(&current_source)?;
    let nested_source_before = fs::read(&nested_source)?;

    let output = run_menu(
        &config,
        &format!("1\n1\n3\n2\n{}\n0\n", source_dir.display()),
    )?;
    assert!(
        output.status.success(),
        "current-folder wide summary menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("当前层共识别文件 1 个"));
    // 文件夹模式不再逐个列出文件名；嵌套文件未进入由输出内容断言覆盖。
    assert!(!stdout.contains("sample nested source.xlsx"));

    let output_dir = root.path().join("app").join("output");
    let output_path = find_output(&output_dir, "行头不加后缀")?;
    let dump = read_workbook(&output_path)?;
    let wide_sheet = dump
        .sheets
        .iter()
        .find(|sheet| sheet.name == "WideRule")
        .context("current-folder summary sheet missing")?;
    let values = wide_sheet
        .values
        .values()
        .filter_map(|cell| cell.get("value").and_then(Value::as_str))
        .collect::<Vec<_>>();
    assert!(values.contains(&"仅当前层"));
    assert!(!values.contains(&"不应进入"));
    assert_eq!(fs::read(&current_source)?, current_source_before);
    assert_eq!(fs::read(&nested_source)?, nested_source_before);
    Ok(())
}

#[test]
fn wide_summary_cli_filters_missing_and_unconfigured_extensions_before_reading() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let source = root.path().join("sample valid wide.xlsx");
    let unsupported = root.path().join("sample unsupported.xlsb");
    let missing = root.path().join("sample missing.xlsx");
    create_wide_source(&source, "宽表甲", 17.5)?;
    fs::write(&unsupported, b"not a supported workbook")?;
    let source_before = fs::read(&source)?;
    let unsupported_before = fs::read(&unsupported)?;

    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("wide-summary")
        .arg("--config")
        .arg(&config)
        .arg("--log-view")
        .arg("developer")
        .arg(&source)
        .arg(&unsupported)
        .arg(&missing)
        .output()
        .context("run wide-summary CLI with filtered inputs")?;
    assert!(
        output.status.success(),
        "wide-summary CLI did not filter unsupported inputs: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let report: Value = serde_json::from_slice(&output.stdout)?;
    let summary_path = report["output"]
        .as_str()
        .map(PathBuf::from)
        .context("wide-summary CLI output path missing")?;
    assert!(summary_path.is_file());
    let run_log_path = report["run_log_path"]
        .as_str()
        .map(PathBuf::from)
        .context("wide-summary run log path missing")?;
    let history: Value = serde_json::from_slice(&fs::read(run_log_path)?)?;
    assert_eq!(history["total_inputs"], 1);
    assert_eq!(history["completed_inputs"], 1);
    assert_eq!(history["failed_inputs"], 0);
    let events = history["events"]
        .as_array()
        .context("wide-summary events missing")?;
    assert!(events
        .iter()
        .all(|event| event["progress"]["total_inputs"] == 1));
    assert!(events.iter().any(|event| {
        event["phase"] == "source_filter"
            && event["status"] == "skipped"
            && event["workbook_name"] == "sample unsupported.xlsb"
    }));
    assert!(events.iter().any(|event| {
        event["phase"] == "source_filter"
            && event["status"] == "skipped"
            && event["workbook_name"] == "sample missing.xlsx"
    }));
    assert_eq!(fs::read(&source)?, source_before);
    assert_eq!(fs::read(&unsupported)?, unsupported_before);
    Ok(())
}

#[test]
fn wide_summary_cli_projects_elapsed_duration_as_numeric_for_both_row_modes() -> Result<()> {
    for command in ["wide-summary", "wide-summary-row-suffix"] {
        let root = TestDirectory::new()?;
        let config = create_timeline_config(root.path())?;
        let source = root.path().join("sample elapsed duration.xlsx");
        create_wide_source_with_elapsed_duration(&source, "累计时长", 1.123_456_789)?;

        let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
            .arg(command)
            .arg("--config")
            .arg(&config)
            .arg("--log-view")
            .arg("developer")
            .arg(&source)
            .output()
            .context("run elapsed-duration wide-summary CLI")?;
        assert!(
            output.status.success(),
            "{command} did not process elapsed duration: {}",
            String::from_utf8_lossy(&output.stderr)
        );
        let report: Value = serde_json::from_slice(&output.stdout)?;
        let summary_path = report["output"]
            .as_str()
            .map(PathBuf::from)
            .context("elapsed-duration summary output path missing")?;
        let dump = read_workbook(&summary_path)?;
        let summary = dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == "WideRule")
            .context("elapsed-duration summary sheet missing")?;
        let cell = &summary.values["G2"];
        assert_eq!(cell["type"], "number");
        let actual = cell["value"]
            .as_f64()
            .context("duration serial is not numeric")?;
        assert!((actual - 1.123_456_793_981_481).abs() < 1e-15);

        let history_path = report["run_log_path"]
            .as_str()
            .map(PathBuf::from)
            .context("elapsed-duration run history missing")?;
        let history: Value = serde_json::from_slice(&fs::read(history_path)?)?;
        assert!(history["events"].as_array().is_some_and(|events| {
            events.iter().any(|event| {
                event["phase"] == "elapsed_duration_normalization"
                    && event["status"] == "completed"
                    && event["actual_engine"] == "pytools-core"
                    && event["stage_elapsed_ms"].as_u64().is_some()
            })
        }));
    }
    Ok(())
}

#[test]
fn wide_summary_cli_preserves_excel_1900_leap_boundary_dates_in_both_row_modes() -> Result<()> {
    for command in ["wide-summary", "wide-summary-row-suffix"] {
        for serial in [59.0, 60.0] {
            let root = TestDirectory::new()?;
            let config = create_timeline_config(root.path())?;
            let source = root
                .path()
                .join(format!("sample_1900_boundary_{serial}.xlsx"));
            create_wide_source_with_date_serial(&source, "1900序列边界", serial)?;
            let source_before = fs::read(&source)?;

            let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
                .arg(command)
                .arg("--config")
                .arg(&config)
                .arg("--log-view")
                .arg("developer")
                .arg(&source)
                .output()
                .context("run wide-summary CLI with an Excel 1900 boundary date")?;
            assert!(
                output.status.success(),
                "{command} did not process Excel serial {serial}: {}",
                String::from_utf8_lossy(&output.stderr)
            );

            let report: Value = serde_json::from_slice(&output.stdout)?;
            let summary_path = report["output"]
                .as_str()
                .map(PathBuf::from)
                .context("1900-boundary summary output path missing")?;
            let dump = read_workbook(&summary_path)?;
            let summary = dump
                .sheets
                .iter()
                .find(|sheet| sheet.name == "WideRule")
                .context("1900-boundary summary sheet missing")?;
            assert_eq!(summary.values["G2"]["type"], "datetime_serial");
            assert_eq!(
                summary.values["G2"]["value"].as_f64(),
                Some(serial),
                "Excel 1900 serial {serial} changed in {command}"
            );
            assert_eq!(fs::read(&source)?, source_before);
        }
    }
    Ok(())
}

#[test]
fn wide_summary_formats_calendar_dates_and_ignores_unmatched_sheet_contents() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let seed = root.path().join("seed.xlsx");
    let source = root.path().join("sample_20240131.xlsx");
    create_wide_source_with_number_format_serial(
        &seed,
        "日期测试",
        45322.5,
        "yyyy-mm-dd hh:mm:ss",
    )?;
    // Add a workbook entry whose sheet part cannot be read. Only Report matches.
    let mut input = zip::ZipArchive::new(fs::File::open(seed)?)?;
    let mut out = zip::ZipWriter::new(fs::File::create(&source)?);
    let options = zip::write::SimpleFileOptions::default();
    for index in 0..input.len() {
        let mut part = input.by_index(index)?;
        let name = part.name().to_owned();
        let mut data = Vec::new();
        part.read_to_end(&mut data)?;
        if name == "xl/workbook.xml" {
            let text = String::from_utf8(data)?;
            data = text
                .replace(
                    "</sheets>",
                    r#"<sheet name="UnmatchedBroken" sheetId="99" r:id="rId99"/></sheets>"#,
                )
                .into_bytes();
        } else if name == "xl/_rels/workbook.xml.rels" {
            let text = String::from_utf8(data)?;
            data = text.replace("</Relationships>", r#"<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet99.xml"/></Relationships>"#).into_bytes();
        }
        out.start_file(name, options)?;
        out.write_all(&data)?;
    }
    out.finish()?;
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(["wide-summary", "--config"])
        .arg(config)
        .args(["--log-view", "developer"])
        .arg(&source)
        .output()?;
    let diagnostics = String::from_utf8_lossy(&output.stderr);
    assert!(output.status.success(), "{diagnostics}");
    assert!(!diagnostics.contains("UnmatchedBroken"), "{diagnostics}");
    let report: Value = serde_json::from_slice(&output.stdout)?;
    let summary = report["output"].as_str().context("missing dated summary")?;
    let dump = read_workbook(summary)?;
    assert_eq!(dump.sheets[0].values["G2"]["value"].as_f64(), Some(45322.5));
    let requests = ["C2", "G2"].map(|address| excel_reader::CellNumberFormatRequest {
        sheet_name: "WideRule".to_owned(),
        cell_reference: address.to_owned(),
    });
    let formats = excel_reader::read_xlsx_cell_number_formats(summary, &requests)?;
    assert_eq!(formats.len(), 2);
    assert!(formats
        .iter()
        .all(|format| format.format_code.as_deref() == Some("yyyy-mm-dd")));
    Ok(())
}

#[test]
fn wide_summary_cli_projects_1900_zero_serial_as_midnight_time() -> Result<()> {
    for command in ["wide-summary", "wide-summary-row-suffix"] {
        let root = TestDirectory::new()?;
        let config = create_timeline_config(root.path())?;
        let source = root.path().join("sample_1900_zero_serial.xlsx");
        create_wide_source_with_date_serial(&source, "1900零序列", 0.0)?;
        let source_before = fs::read(&source)?;

        let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
            .arg(command)
            .arg("--config")
            .arg(&config)
            .arg("--log-view")
            .arg("developer")
            .arg(&source)
            .output()
            .context("run wide-summary CLI with Excel 1900 serial zero")?;
        assert!(
            output.status.success(),
            "{command} did not process Excel serial zero: {}",
            String::from_utf8_lossy(&output.stderr)
        );

        let report: Value = serde_json::from_slice(&output.stdout)?;
        let summary_path = report["output"]
            .as_str()
            .map(PathBuf::from)
            .context("1900-zero summary output path missing")?;
        let dump = read_workbook(&summary_path)?;
        let summary = dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == "WideRule")
            .context("1900-zero summary sheet missing")?;
        assert_eq!(summary.values["G2"]["type"], "string");
        assert_eq!(summary.values["G2"]["value"], "00:00:00");
        assert_eq!(fs::read(&source)?, source_before);
    }
    Ok(())
}

#[test]
fn wide_summary_cli_preserves_time_format_serials_at_and_above_one_day() -> Result<()> {
    for command in ["wide-summary", "wide-summary-row-suffix"] {
        for serial in [1.0, 1.5] {
            let root = TestDirectory::new()?;
            let config = create_timeline_config(root.path())?;
            let source = root
                .path()
                .join(format!("sample_time_serial_{serial}.xlsx"));
            create_wide_source_with_number_format_serial(&source, "跨日时分秒", serial, "h:mm:ss")?;
            let source_before = fs::read(&source)?;

            let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
                .arg(command)
                .arg("--config")
                .arg(&config)
                .arg("--log-view")
                .arg("developer")
                .arg(&source)
                .output()
                .context("run wide-summary CLI with a full-day time-format serial")?;
            assert!(
                output.status.success(),
                "{command} did not process serial {serial}: {}",
                String::from_utf8_lossy(&output.stderr)
            );

            let report: Value = serde_json::from_slice(&output.stdout)?;
            let summary_path = report["output"]
                .as_str()
                .map(PathBuf::from)
                .context("full-day time summary output path missing")?;
            let dump = read_workbook(&summary_path)?;
            let summary = dump
                .sheets
                .iter()
                .find(|sheet| sheet.name == "WideRule")
                .context("full-day time summary sheet missing")?;
            assert_eq!(summary.values["G2"]["type"], "datetime_serial");
            assert_eq!(
                summary.values["G2"]["value"].as_f64(),
                Some(serial),
                "time-format serial {serial} changed in {command}"
            );
            assert_eq!(fs::read(&source)?, source_before);
        }
    }
    Ok(())
}

#[test]
fn wide_summary_cli_projects_clock_formats_across_midnight_rounding() -> Result<()> {
    for command in ["wide-summary", "wide-summary-row-suffix"] {
        for (format_index, (number_format, serial, expected_type)) in [
            ("h:mm", 0.5, "string"),
            ("h:mm", 0.999_999_999, "datetime_serial"),
            ("hh:mm AM/PM", 0.5, "string"),
            ("hh:mm AM/PM", 0.999_999_999, "datetime_serial"),
            ("h:mm:ss.000", 0.5, "string"),
            ("h:mm:ss.000", 0.999_999_999, "datetime_serial"),
            ("mm:ss", 0.5, "string"),
            ("mm:ss", 0.999_999_999, "datetime_serial"),
        ]
        .into_iter()
        .enumerate()
        {
            let root = TestDirectory::new()?;
            let config = create_timeline_config(root.path())?;
            let source = root
                .path()
                .join(format!("sample_clock_format_{format_index}_{serial}.xlsx"));
            create_wide_source_with_number_format_serial(
                &source,
                "时钟格式边界",
                serial,
                number_format,
            )?;
            let source_before = fs::read(&source)?;

            let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
                .arg(command)
                .arg("--config")
                .arg(&config)
                .arg("--log-view")
                .arg("developer")
                .arg(&source)
                .output()
                .context("run wide-summary CLI with a clock-only number format")?;
            assert!(
                output.status.success(),
                "{command} did not process {number_format} serial {serial}: {}",
                String::from_utf8_lossy(&output.stderr)
            );

            let report: Value = serde_json::from_slice(&output.stdout)?;
            let summary_path = report["output"]
                .as_str()
                .map(PathBuf::from)
                .context("clock-format summary output path missing")?;
            let dump = read_workbook(&summary_path)?;
            let summary = dump
                .sheets
                .iter()
                .find(|sheet| sheet.name == "WideRule")
                .context("clock-format summary sheet missing")?;
            let value = &summary.values["G2"];
            assert_eq!(
                value["type"], expected_type,
                "{number_format} serial {serial} type changed in {command}"
            );
            if expected_type == "string" {
                assert_eq!(value["value"], "12:00:00");
            } else {
                assert_eq!(value["value"].as_f64(), Some(1.0));
            }
            assert_eq!(fs::read(&source)?, source_before);
        }
    }
    Ok(())
}

#[test]
fn wide_summary_cli_processes_legacy_xls_without_ooxml_metadata() -> Result<()> {
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests")
        .join("fixtures")
        .join("timeline")
        .join("wide_summary_legacy.xls");

    for command in ["wide-summary", "wide-summary-row-suffix"] {
        let root = TestDirectory::new()?;
        let config = create_legacy_xls_timeline_config(root.path())?;
        let source = root.path().join("app").join("input").join("input.xls");
        fs::copy(&fixture, &source)?;
        let source_before = fs::read(&source)?;

        let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
            .arg(command)
            .arg("--config")
            .arg(&config)
            .arg("--log-view")
            .arg("developer")
            .arg(&source)
            .output()
            .context("run wide-summary CLI with legacy XLS input")?;
        assert!(
            output.status.success(),
            "{command} did not process legacy XLS: {}",
            String::from_utf8_lossy(&output.stderr)
        );

        let report: Value = serde_json::from_slice(&output.stdout)?;
        assert!(report["output"].is_null());

        let run_log_path = report["run_log_path"]
            .as_str()
            .map(PathBuf::from)
            .context("legacy XLS run history missing")?;
        let history: Value = serde_json::from_slice(&fs::read(run_log_path)?)?;
        assert_eq!(history["status"], "skipped");
        assert_eq!(history["total_inputs"], 1);
        assert_eq!(history["completed_inputs"], 1);
        assert_eq!(history["failed_inputs"], 0);
        assert_eq!(history["matched_rule_sheets"], 1);
        assert_eq!(history["extracted_cells"], 0);
        assert!(history["events"].as_array().is_some_and(|events| {
            events.iter().any(|event| {
                event["phase"] == "elapsed_duration_metadata"
                    && event["status"] == "skipped"
                    && event["user_message"]
                        .as_str()
                        .is_some_and(|message| message.contains("格式识别未验证"))
            })
        }));
        assert_eq!(fs::read(&source)?, source_before);
    }
    Ok(())
}

#[test]
fn wide_summary_cli_summarizes_nonempty_legacy_xls_elapsed_values() -> Result<()> {
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests")
        .join("fixtures")
        .join("timeline")
        .join("wide_summary_elapsed_duration.xls");

    for command in ["wide-summary", "wide-summary-row-suffix"] {
        let root = TestDirectory::new()?;
        let config = create_timeline_config(root.path())?;
        let source = root.path().join("sample_2024-06-30.xls");
        fs::copy(&fixture, &source)?;
        let source_before = fs::read(&source)?;

        let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
            .arg(command)
            .arg("--config")
            .arg(&config)
            .arg("--log-view")
            .arg("developer")
            .arg(&source)
            .output()
            .context("run wide-summary CLI with nonempty BIFF XLS input")?;
        assert!(
            output.status.success(),
            "{command} did not summarize nonempty BIFF XLS input: {}",
            String::from_utf8_lossy(&output.stderr)
        );

        let report: Value = serde_json::from_slice(&output.stdout)?;
        let summary_path = report["output"]
            .as_str()
            .map(PathBuf::from)
            .context("nonempty legacy XLS summary output path missing")?;
        let dump = read_workbook(&summary_path)?;
        let summary = dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == "WideRule")
            .context("nonempty legacy XLS summary sheet missing")?;
        assert_eq!(summary.values["G2"]["type"], "datetime_serial");
        let elapsed = summary.values["G2"]["value"]
            .as_f64()
            .context("BIFF elapsed date serial missing")?;
        assert!((elapsed - 1.123_456_789).abs() < 1e-15);
        assert_eq!(summary.values["G3"]["type"], "string");
        assert_eq!(summary.values["G3"]["value"], "12:00:00");

        let run_log_path = report["run_log_path"]
            .as_str()
            .map(PathBuf::from)
            .context("nonempty legacy XLS run history missing")?;
        let history: Value = serde_json::from_slice(&fs::read(run_log_path)?)?;
        assert_eq!(history["completed_inputs"], 1);
        assert_eq!(history["failed_inputs"], 0);
        assert_eq!(fs::read(&source)?, source_before);
    }
    Ok(())
}

#[test]
fn wide_summary_cli_discovers_default_sources_for_both_row_modes() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let input_dir = root.path().join("app").join("input");
    let nested_dir = input_dir.join("nested");
    fs::create_dir_all(&nested_dir)?;

    create_wide_source(
        &input_dir.join("sample root source.xlsx"),
        "默认发现根目录",
        21.0,
    )?;
    create_wide_source(
        &nested_dir.join("sample nested source.XLSX"),
        "默认发现子目录",
        31.0,
    )?;
    create_wide_source(
        &input_dir.join("~$sample locked source.xlsx"),
        "锁文件必须跳过",
        41.0,
    )?;
    fs::write(
        input_dir.join("sample unsupported source.xlsb"),
        b"not xlsb",
    )?;

    for command in ["wide-summary", "wide-summary-row-suffix"] {
        let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
            .arg(command)
            .arg("--config")
            .arg(&config)
            .arg("--log-view")
            .arg("developer")
            .output()
            .with_context(|| format!("run {command} with configured source discovery"))?;
        assert!(
            output.status.success(),
            "{command} default source discovery failed: {}",
            String::from_utf8_lossy(&output.stderr)
        );

        let report: Value = serde_json::from_slice(&output.stdout)?;
        let summary_path = report["output"]
            .as_str()
            .map(PathBuf::from)
            .with_context(|| format!("{command} output path missing"))?;
        let summary = read_workbook(&summary_path)?;
        assert_eq!(summary.sheets.len(), 1);
        assert!(summary.sheets[0].values.len() > 10);

        let history: Value = serde_json::from_slice(&fs::read(
            report["run_log_path"]
                .as_str()
                .with_context(|| format!("{command} run history path missing"))?,
        )?)?;
        assert_eq!(history["total_inputs"], 2);
        assert_eq!(history["completed_inputs"], 2);
        assert_eq!(history["failed_inputs"], 0);
        let events = history["events"]
            .as_array()
            .context("wide-summary events missing")?;
        assert!(events.iter().any(|event| {
            event["phase"] == "source_discovery"
                && event["status"] == "completed"
                && event["progress"]["total_inputs"] == 2
        }));
        assert!(events
            .iter()
            .enumerate()
            .all(|(index, event)| { event["sequence"].as_u64() == Some(index as u64 + 1) }));
    }
    Ok(())
}

#[test]
fn wide_summary_cli_resolves_relative_configured_directories_for_discovery() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config_with_relative_dirs(root.path())?;
    let input_dir = root.path().join("app").join("input");
    let nested_dir = input_dir.join("nested");
    fs::create_dir_all(&nested_dir)?;
    create_wide_source(
        &input_dir.join("sample relative root source.xlsx"),
        "相对目录根",
        21.0,
    )?;
    create_wide_source(
        &nested_dir.join("sample relative nested source.xlsx"),
        "相对目录子",
        31.0,
    )?;
    create_wide_source(
        &input_dir.join("~$sample relative locked source.xlsx"),
        "锁文件必须跳过",
        41.0,
    )?;
    fs::write(
        input_dir.join("sample relative unsupported source.xlsb"),
        b"not xlsb",
    )?;

    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("wide-summary")
        .arg("--config")
        .arg(&config)
        .arg("--log-view")
        .arg("developer")
        .output()
        .context("run wide-summary with relative configured directories")?;
    assert!(
        output.status.success(),
        "relative directory wide-summary failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let report: Value = serde_json::from_slice(&output.stdout)?;
    let summary_path = report["output"]
        .as_str()
        .map(PathBuf::from)
        .with_context(|| "relative wide-summary output path missing")?;
    let output_dir = root.path().join("app").join("output");
    assert!(
        summary_path.starts_with(&output_dir),
        "summary must be written under the config-relative output directory: {summary_path:?}"
    );
    let summary = read_workbook(&summary_path)?;
    assert_eq!(summary.sheets.len(), 1);
    assert!(summary.sheets[0].values.len() > 10);

    let run_log_path = report["run_log_path"]
        .as_str()
        .map(PathBuf::from)
        .with_context(|| "relative wide-summary run log path missing")?;
    let log_dir = root.path().join("app").join("logs");
    assert!(
        run_log_path.starts_with(&log_dir),
        "run history must be written under the config-relative log directory: {run_log_path:?}"
    );
    let history: Value = serde_json::from_slice(&fs::read(&run_log_path)?)?;
    assert_eq!(history["total_inputs"], 2);
    assert_eq!(history["completed_inputs"], 2);
    assert_eq!(history["failed_inputs"], 0);

    Ok(())
}

#[test]
fn timeline_extract_cli_discovers_default_sources_recursively_and_skips_lock_files() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let input_dir = root.path().join("app").join("input");
    let nested_dir = input_dir.join("nested");
    fs::create_dir_all(&nested_dir)?;

    let root_source = input_dir.join("sample root source.xlsx");
    let nested_source = nested_dir.join("sample nested source.XLSX");
    let lock_source = input_dir.join("~$sample locked source.xlsx");
    let unsupported_source = input_dir.join("sample unsupported source.xlsb");
    create_wide_source(&root_source, "自动发现根目录", 21.0)?;
    create_wide_source(&nested_source, "自动发现子目录", 31.0)?;
    create_wide_source(&lock_source, "锁文件必须跳过", 41.0)?;
    fs::write(&unsupported_source, b"unsupported workbook format")?;

    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("timeline-extract")
        .arg("--config")
        .arg(&config)
        .arg("--log-view")
        .arg("developer")
        .output()
        .context("run timeline-extract with configured input discovery")?;
    assert!(
        output.status.success(),
        "timeline-extract default discovery failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let report: Value = serde_json::from_slice(&output.stdout)?;
    assert_eq!(report["total_files"], 2);
    assert_eq!(report["processed_files"], 2);
    assert_eq!(report["failed_files"], 0);
    assert!(report["rows"].as_u64().is_some_and(|rows| rows > 0));
    let output_path = report["path"]
        .as_str()
        .map(PathBuf::from)
        .context("timeline extraction output path missing")?;
    let workbook = read_workbook(&output_path)?;
    let output_values = &workbook.sheets[0].values;
    for expected_source in ["sample root source.xlsx", "sample nested source.XLSX"] {
        assert!(
            output_values
                .values()
                .any(|cell| { cell.get("value").and_then(Value::as_str) == Some(expected_source) }),
            "default discovery output missing source {expected_source}"
        );
    }
    assert!(!output_values.values().any(|cell| {
        cell.get("value").and_then(Value::as_str) == Some("~$sample locked source.xlsx")
    }));

    let history: Value = serde_json::from_slice(&fs::read(
        report["run_log_path"]
            .as_str()
            .context("timeline extraction history path missing")?,
    )?)?;
    assert_eq!(history["progress"]["total_inputs"], 2);
    assert!(history["events"].as_array().is_some_and(|events| {
        events.iter().any(|event| {
            event["phase"] == "source_discovery"
                && event["status"] == "completed"
                && event["progress"]["total_inputs"] == 2
        })
    }));
    Ok(())
}

#[test]
fn timeline_extract_cli_with_empty_default_input_directory_skips_output() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("timeline-extract")
        .arg("--config")
        .arg(&config)
        .arg("--log-view")
        .arg("developer")
        .output()
        .context("run timeline-extract with no configured source files")?;
    assert!(
        output.status.success(),
        "timeline-extract empty discovery failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let report: Value = serde_json::from_slice(&output.stdout)?;
    assert_eq!(report["total_files"], 0);
    assert_eq!(report["rows"], 0);
    assert!(report["path"].is_null());
    assert!(!root.path().join("app").join("output").exists());
    Ok(())
}

#[test]
fn header_path_compare_menu_supports_user_developer_and_off_views() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let template = root.path().join("compare template.xlsx");
    let source = root.path().join("sample compare source.xlsx");
    let broken = root.path().join("broken compare source.xlsx");
    create_wide_source(&template, "模板甲", 10.0)?;
    create_wide_source(&source, "来源甲", 12.0)?;
    fs::write(&broken, b"not an xlsx workbook")?;
    let config_before = fs::read(&config)?;
    let source_before = fs::read(&source)?;
    let log_dir = root.path().join("app").join("logs");

    let user = run_menu_with_view(
        &config,
        "user",
        &format!("1\n6\n{}\n{}\n0\n", template.display(), source.display()),
    )?;
    assert!(
        user.status.success(),
        "user-view compare failed: {}",
        String::from_utf8_lossy(&user.stderr)
    );
    let user_stderr = String::from_utf8_lossy(&user.stderr);
    assert!(!user_stderr.contains("正在读取表头比对配置"));
    assert!(!user_stderr.contains("表头比对模板读取完成"));
    assert!(user_stderr.contains("[人工确认]"));
    assert!(user_stderr.contains("路径标准化映射"));
    assert!(!user_stderr.contains("第 1/1 个源工作簿读取完成"));
    assert!(user_stderr.contains("表头路径比对"));
    assert!(user_stderr.contains("结果 总耗时="), "{user_stderr}");
    assert!(!user_stderr.contains(&source.display().to_string()));
    assert!(!user_stderr.contains("来源甲"));
    let user_report = latest_timeline_compare_report(&user)?;
    assert!(user_report.get("output").is_some());
    assert!(user_report.get("run_history_path").is_none());
    assert_eq!(fs::read(&config)?, config_before);
    assert_eq!(fs::read(&source)?, source_before);
    assert!(!log_dir.exists() || run_history_paths(&log_dir)?.is_empty());

    let developer_sources = format!(
        "{};{};{}",
        source.display(),
        broken.display(),
        template.display()
    );
    let developer = run_menu_with_view(
        &config,
        "developer",
        &format!("1\n6\n{}\n{}\n0\n", template.display(), developer_sources),
    )?;
    assert!(
        developer.status.success(),
        "developer-view compare failed: {}",
        String::from_utf8_lossy(&developer.stderr)
    );
    let developer_report = latest_timeline_compare_report(&developer)?;
    let history_path = PathBuf::from(
        developer_report["run_history_path"]
            .as_str()
            .context("developer run-history path missing")?,
    );
    let history_bytes = fs::read(&history_path)?;
    let history_text = String::from_utf8_lossy(&history_bytes);
    assert!(!history_text.contains(&source.display().to_string()));
    assert!(!history_text.contains(&broken.display().to_string()));
    assert!(!history_text.contains("来源甲"));
    assert!(!history_text.contains("not an xlsx workbook"));
    let history: Value = serde_json::from_slice(&history_bytes)?;
    assert_eq!(history["feature_id"], "PT-1-1");
    assert_eq!(history["status"], "partial");
    assert_eq!(history["progress"]["total_inputs"], 3);
    assert_eq!(history["progress"]["completed_inputs"], 1);
    assert_eq!(history["progress"]["failed_inputs"], 1);
    assert_eq!(history["progress"]["skipped_inputs"], 1);
    for phase in [
        "configuration_read",
        "template_read",
        "source_read",
        "source_compare",
        "report_write",
        "task",
    ] {
        assert!(
            history["events"]
                .as_array()
                .is_some_and(|events| events.iter().any(|event| event["phase"] == phase)),
            "missing {phase} event"
        );
    }
    assert!(history["actual_engines"].as_array().is_some_and(|engines| {
        engines.iter().any(|engine| engine == "calamine")
            && engines.iter().any(|engine| engine == "rust_xlsxwriter")
    }));
    let developer_events = String::from_utf8_lossy(&developer.stderr)
        .lines()
        .filter_map(|line| serde_json::from_str::<Value>(line).ok())
        .collect::<Vec<_>>();
    assert!(developer_events.len() >= 10);
    assert!(developer_events.iter().all(|event| {
        event["stage_elapsed_ms"].is_number() && event["total_elapsed_ms"].is_number()
    }));

    let history_count_before_off = run_history_paths(&log_dir)?.len();
    let off = run_menu_with_view(
        &config,
        "off",
        &format!("1\n6\n{}\n{}\n0\n", template.display(), source.display()),
    )?;
    assert!(
        off.status.success(),
        "off-view compare failed: {}",
        String::from_utf8_lossy(&off.stderr)
    );
    assert!(String::from_utf8_lossy(&off.stderr).is_empty());
    assert!(latest_timeline_compare_report(&off)?
        .get("run_history_path")
        .is_none());
    assert_eq!(run_history_paths(&log_dir)?.len(), history_count_before_off);
    Ok(())
}

#[test]
fn header_path_compare_formats_date_headers_as_python_datetime_text() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let template = root.path().join("sample template.xlsx");
    let source = root.path().join("sample source.xlsx");
    create_date_header_source(&template, 2024, 1, 31)?;
    create_date_header_source(&source, 2024, 2, 29)?;

    let input = format!("1\n6\n{}\n{}\n0\n", template.display(), source.display());
    let output = run_menu_with_view(&config, "off", &input)?;
    assert!(
        output.status.success(),
        "date-header compare failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let report = latest_timeline_compare_report(&output)?;
    let result_path = PathBuf::from(
        report["output"]
            .as_str()
            .context("date-header comparison output path missing")?,
    );
    let workbook = read_workbook(result_path)?;
    let differences = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "表头比对结果")
        .context("date-header difference sheet missing")?;
    assert_eq!(
        differences.values["H2"]["value"],
        "存款_2024-02-29 00:00:00"
    );
    assert_eq!(
        differences.values["I2"]["value"],
        "存款_2024-01-31 00:00:00"
    );
    assert_eq!(
        differences.values["H3"]["value"],
        "存款_2024-02-29 00:00:00"
    );
    assert_eq!(
        differences.values["I4"]["value"],
        "存款_2024-01-31 00:00:00"
    );
    Ok(())
}

#[test]
fn header_path_compare_displays_merged_multilevel_paths_like_wide_summary() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config_with_header_rows(root.path(), "2,3,4")?;
    let template = root.path().join("multi-level compare template.xlsx");
    let source = root.path().join("sample multi-level compare source.xlsx");
    create_multi_level_header_compare_source(&template, "外币")?;
    create_multi_level_header_compare_source(&source, "本币")?;
    let template_before = fs::read(&template)?;
    let source_before = fs::read(&source)?;

    let input = format!("1\n6\n{}\n{}\n0\n", template.display(), source.display());
    let output = run_menu_with_view(&config, "off", &input)?;
    assert!(
        output.status.success(),
        "multilevel header compare failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let report = latest_timeline_compare_report(&output)?;
    let result_path = PathBuf::from(
        report["output"]
            .as_str()
            .context("multilevel comparison output path missing")?,
    );
    let workbook = read_workbook(result_path)?;
    let differences = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "表头比对结果")
        .context("multilevel difference sheet missing")?;
    assert_eq!(differences.values["H2"]["value"], "资产_本币_余额");
    assert_eq!(differences.values["I2"]["value"], "资产_外币_余额");
    assert_eq!(differences.values["H3"]["value"], "资产_本币_余额");
    assert_eq!(differences.values["I4"]["value"], "资产_外币_余额");
    assert!(differences
        .values
        .values()
        .any(|value| value["value"] == "资产_本币_余额"));
    assert!(differences
        .values
        .values()
        .any(|value| value["value"] == "资产_外币_余额"));
    assert_eq!(fs::read(&template)?, template_before);
    assert_eq!(fs::read(&source)?, source_before);
    Ok(())
}

#[test]
fn header_path_compare_reports_unmatched_rules_and_worksheets_in_logs() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let template = root.path().join("template.xlsx");
    let unmatched_workbook = root.path().join("other-workbook.xlsx");
    let unmatched_worksheet = root.path().join("sample-no-report-sheet.xlsx");
    let matched = root.path().join("sample-matched.xlsx");
    create_wide_source(&template, "机构", 10.0)?;
    create_wide_source(&unmatched_workbook, "机构", 10.0)?;
    create_header_compare_source_with_sheet(&unmatched_worksheet, "Other")?;
    create_wide_source(&matched, "机构", 10.0)?;

    let selected_sources = format!(
        "{};{};{}",
        unmatched_workbook.display(),
        unmatched_worksheet.display(),
        matched.display()
    );
    let user = run_menu_with_view(
        &config,
        "user",
        &format!("1\n6\n{}\n{}\n0\n", template.display(), selected_sources),
    )?;
    assert!(
        user.status.success(),
        "user-view compare failed: {}",
        String::from_utf8_lossy(&user.stderr)
    );
    let user_log = String::from_utf8_lossy(&user.stderr);
    assert!(user_log.contains("未匹配规则：源工作簿 other-workbook.xlsx"));
    assert!(user_log.contains("工作簿关键字未命中任何启用规则"));
    assert!(user_log.contains("规则「WideRule」匹配了工作簿，但工作表关键字「Report」未命中"));
    assert!(!user_log.contains("工作簿 sample-matched.xlsx 命中规则「WideRule」"));
    assert!(!user_log.contains("规则「WideRule」已匹配工作表：源「Report」→ 模板「Report」"));
    assert!(user_log.contains("未匹配输入数：2"));

    let report = latest_timeline_compare_report(&user)?;
    let mut result_path = PathBuf::from(
        report["output"]
            .as_str()
            .context("unmatched-rule comparison output path missing")?,
    );
    if !result_path.is_file() {
        // user 视图摘要可能只显示文件名；按配置的输出目录定位。
        let output_dir = root.path().join("app").join("output");
        result_path = find_output(
            &output_dir,
            result_path
                .file_name()
                .context("output file name missing")?
                .to_string_lossy()
                .as_ref(),
        )?;
    }
    let workbook = read_workbook(result_path)?;
    let summary = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "汇总")
        .context("comparison summary sheet missing")?;
    assert_eq!(summary.values["B2"]["value"], "未匹配规则");
    assert!(summary.values["E2"]["value"]
        .as_str()
        .unwrap_or_default()
        .contains("工作簿关键字未命中"));
    assert_eq!(summary.values["B3"]["value"], "未匹配工作表");
    assert!(summary.values["E3"]["value"]
        .as_str()
        .unwrap_or_default()
        .contains("工作表关键字「Report」未命中"));
    assert_eq!(summary.values["B4"]["value"], "通过");
    assert_eq!(summary.values["C4"]["value"].as_f64(), Some(0.0));
    assert_eq!(summary.values["D4"]["value"].as_f64(), Some(0.0));

    let developer = run_menu_with_view(
        &config,
        "developer",
        &format!(
            "1\n6\n{}\n{}\n0\n",
            template.display(),
            unmatched_workbook.display()
        ),
    )?;
    assert!(developer.status.success());
    let developer_report = latest_timeline_compare_report(&developer)?;
    let history_path = PathBuf::from(
        developer_report["run_history_path"]
            .as_str()
            .context("developer run-history path missing")?,
    );
    let history: Value = serde_json::from_slice(&fs::read(history_path)?)?;
    assert_eq!(history["status"], "partial");
    assert_eq!(history["progress"]["matched_rules"], 0);
    assert_eq!(history["progress"]["unmatched_inputs"], 1);
    assert!(history["events"].as_array().is_some_and(|events| {
        events.iter().any(|event| {
            event["phase"] == "rule_match"
                && event["user_message"]
                    .as_str()
                    .is_some_and(|message| message.contains("工作簿关键字未命中"))
        })
    }));
    Ok(())
}

#[test]
fn header_path_compare_menu_records_terminal_failure_summary() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let template = root.path().join("broken template.xlsx");
    let source = root.path().join("valid source.xlsx");
    fs::write(&template, b"not an xlsx workbook")?;
    create_wide_source(&source, "来源甲", 12.0)?;

    let user = run_menu_with_view(
        &config,
        "user",
        &format!("1\n6\n{}\n{}\n0\n", template.display(), source.display()),
    )?;
    assert!(!user.status.success());
    let user_stderr = String::from_utf8_lossy(&user.stderr);
    assert!(user_stderr.contains("表头比对模板读取失败"));
    assert!(user_stderr.contains("表头路径比对任务失败"));
    assert!(!user_stderr.contains(&template.display().to_string()));
    assert!(!user_stderr.contains("not an xlsx workbook"));
    assert!(!user_stderr.contains("calamine"));

    let log_dir = root.path().join("app").join("logs");
    assert!(!log_dir.exists() || run_history_paths(&log_dir)?.is_empty());

    let developer = run_menu_with_view(
        &config,
        "developer",
        &format!("1\n6\n{}\n{}\n0\n", template.display(), source.display()),
    )?;
    assert!(!developer.status.success());
    let history = read_single_run_history(&log_dir, "PT-1-1")?;
    assert_eq!(history["status"], "failed");
    assert_eq!(history["error_type"], "template_read_error");
    let history_text = serde_json::to_string(&history)?;
    assert!(!history_text.contains(&template.display().to_string()));
    assert!(!history_text.contains("not an xlsx workbook"));
    assert!(history["events"].as_array().is_some_and(|events| {
        events
            .iter()
            .any(|event| event["phase"] == "template_read" && event["status"] == "failed")
            && events.iter().any(|event| {
                event["phase"] == "task"
                    && event["status"] == "failed"
                    && event["error_type"] == "template_read_error"
            })
    }));
    Ok(())
}

#[test]
fn interactive_wide_summary_writes_the_configured_intermediate_for_later_dedup() -> Result<()> {
    let root = TestDirectory::new()?;
    let target = root.path().join("configured target.xlsx");
    let config = create_timeline_config_with_target(root.path(), Some(&target))?;
    let config_before = fs::read(&config)?;
    let source = root.path().join("sample wide source.xlsx");
    create_wide_source(&source, "交互汇总甲", 23.5)?;
    let source_before = fs::read(&source)?;

    // 报告断言依赖 JSON 输出，显式使用 developer 视图。
    let completed = run_menu_with_view(
        &config,
        "developer",
        &format!("1\n1\n3\n1\n{}\n0\n", source.display()),
    )?;
    assert!(
        completed.status.success(),
        "intermediate wide summary failed: {}",
        String::from_utf8_lossy(&completed.stderr)
    );
    let stderr = String::from_utf8_lossy(&completed.stderr);
    assert!(
        stderr.contains("目标工作簿") && stderr.contains("configured target.xlsx"),
        "{stderr}"
    );
    assert!(target.is_file(), "configured intermediate was not created");

    let report = latest_menu_json_report(&completed)?;
    assert_eq!(report["target_write_status"], "succeeded");
    assert_eq!(report["target_writes"][0]["status"], "succeeded");
    assert!(report["total_elapsed_ms"].is_u64());
    assert_eq!(report["target_writes"][0]["mode"], "新建工作簿并写入");
    assert!(
        report["target_writes"][0]["cells"].as_u64().unwrap_or(0) > 0,
        "direct write must copy cells: {}",
        report["target_writes"][0]
    );
    let summary_path = PathBuf::from(
        report["output"]
            .as_str()
            .context("intermediate workbook path missing")?,
    );
    assert!(
        summary_path.is_file(),
        "intermediate workbook was not created"
    );
    let summary = read_workbook(&summary_path)?;
    assert!(summary.sheets.iter().any(|sheet| {
        sheet
            .values
            .values()
            .any(|cell| cell.get("value").and_then(Value::as_str) == Some("交互汇总甲"))
    }));
    let intermediate = read_workbook(&target)?;
    assert!(intermediate.sheets.iter().any(|sheet| {
        sheet.name == "Append"
            && sheet
                .values
                .values()
                .any(|cell| cell.get("value").and_then(Value::as_str) == Some("交互汇总甲"))
            && sheet
                .values
                .values()
                .any(|cell| cell.get("value").and_then(Value::as_f64) == Some(23.5))
    }));
    assert_eq!(fs::read(&config)?, config_before);
    assert_eq!(fs::read(&source)?, source_before);

    let history = read_single_run_history(&root.path().join("app").join("logs"), "1-1")?;
    assert_eq!(history["feature_id"], "1-1");
    assert_eq!(history["target_write_status"], "succeeded");
    assert!(history["events"]
        .as_array()
        .is_some_and(|events| { events.iter().any(|event| event["phase"] == "target_write") }));
    Ok(())
}

#[test]
fn interactive_wide_summary_rewrites_existing_intermediate_directly() -> Result<()> {
    // 2026-10-28 起目标写入改为直接写：已存在的中间工作簿按“清空同名工作表后
    // 重写”处理，不再要求 ExcelModifier 能力。
    let root = TestDirectory::new()?;
    let target = root.path().join("configured target.xlsx");
    let config = create_timeline_config_with_target(root.path(), Some(&target))?;
    let first_source = root.path().join("first sample wide source.xlsx");
    let next_source = root.path().join("next sample wide source.xlsx");
    create_wide_source(&first_source, "中间表已有记录", 10.0)?;
    create_wide_source(&next_source, "中间表新增记录", 99.0)?;

    let first = run_menu(
        &config,
        &format!(
            "1
1
3
1
{}
0
",
            first_source.display()
        ),
    )?;
    assert!(
        first.status.success(),
        "initial intermediate creation failed"
    );
    assert!(target.is_file());
    let target_before = fs::read(&target)?;

    let second = run_menu_with_view(
        &config,
        "developer",
        &format!(
            "1
1
3
1
{}
0
",
            next_source.display()
        ),
    )?;
    assert!(
        second.status.success(),
        "direct target rewrite failed: {}",
        String::from_utf8_lossy(&second.stderr)
    );
    let report = latest_menu_json_report(&second)?;
    assert_eq!(report["target_write_status"], "succeeded");
    assert_eq!(report["target_writes"][0]["status"], "succeeded");
    // 表头一致 → 追加（不清空既有数据）。
    assert_eq!(report["target_writes"][0]["mode"], "表头一致追加");
    assert_ne!(
        fs::read(&target)?,
        target_before,
        "target must be appended to"
    );
    Ok(())
}

#[test]
fn wide_summary_appends_rows_to_matching_existing_sheet() -> Result<()> {
    // 表头一致时必须在既有工作表末尾追加数据行，而不是清空重写。
    let root = TestDirectory::new()?;
    let target = root.path().join("configured target.xlsx");
    let config = create_timeline_config_with_target(root.path(), Some(&target))?;
    let first_source = root.path().join("sample append first.xlsx");
    let second_source = root.path().join("sample append second.xlsx");
    create_wide_source(&first_source, "首轮记录", 11.0)?;
    create_wide_source(&second_source, "次轮记录", 22.0)?;

    let first = run_menu_with_view(
        &config,
        "developer",
        &format!("1\n1\n3\n1\n{}\n0\n", first_source.display()),
    )?;
    assert!(
        first.status.success(),
        "first write failed: stdout={} stderr={}",
        String::from_utf8_lossy(&first.stdout),
        String::from_utf8_lossy(&first.stderr)
    );
    assert!(
        target.is_file(),
        "first write must create the target: stdout={} stderr={}",
        String::from_utf8_lossy(&first.stdout),
        String::from_utf8_lossy(&first.stderr)
    );
    let first_report = latest_menu_json_report(&first)?;
    let first_write = &first_report["target_writes"][0];
    assert_eq!(first_write["target_duplicate_rows"], 0);
    assert_eq!(
        first_write["written_rows"].as_u64(),
        first_write["written_data_rows"]
            .as_u64()
            .map(|rows| rows + 1),
        "new target's legacy written_rows includes the header"
    );
    let first_rows = read_workbook(&target)?
        .sheets
        .iter()
        .map(|sheet| {
            sheet
                .values
                .keys()
                .filter_map(|address| {
                    address
                        .chars()
                        .skip_while(|c| c.is_ascii_alphabetic())
                        .collect::<String>()
                        .parse::<usize>()
                        .ok()
                })
                .max()
                .unwrap_or(0)
        })
        .max()
        .unwrap_or(0);
    assert!(first_rows > 0, "first write produced no rows");

    // A stale Excel-generated filter name can remain even when the worksheet
    // has no AutoFilter object. Openpyxl can omit it when saving.
    let source = fs::read(&target)?;
    let mut archive = zip::ZipArchive::new(Cursor::new(source))?;
    let mut revised = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index)?;
        let options =
            zip::write::SimpleFileOptions::default().compression_method(entry.compression());
        revised.start_file(entry.name(), options)?;
        if entry.name() == "xl/workbook.xml" {
            let mut xml = String::new();
            entry.read_to_string(&mut xml)?;
            let name = "<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\" hidden=\"1\">$A$1:$A$2</definedName>";
            xml = if xml.contains("</definedNames>") {
                xml.replacen("</definedNames>", &format!("{name}</definedNames>"), 1)
            } else {
                xml.replacen(
                    "</sheets>",
                    &format!("</sheets><definedNames>{name}</definedNames>"),
                    1,
                )
            };
            revised.write_all(xml.as_bytes())?;
        } else {
            std::io::copy(&mut entry, &mut revised)?;
        }
    }
    fs::write(&target, revised.finish()?.into_inner())?;
    assert!(excel_reader::read_defined_names(&target)?
        .iter()
        .any(|name| name.name == "_xlnm._FilterDatabase"));

    let second = run_menu_with_view(
        &config,
        "developer",
        &format!("1\n1\n3\n1\n{}\n0\n", second_source.display()),
    )?;
    assert!(second.status.success());
    let report = latest_menu_json_report(&second)?;
    assert_eq!(report["target_writes"][0]["mode"], "表头一致追加");
    assert_eq!(
        report["target_writes"][0]["written_data_rows"],
        report["target_writes"][0]["written_rows"]
    );
    let appended_rows = report["target_writes"][0]["written_data_rows"]
        .as_u64()
        .context("written data row count missing")?;
    assert!(appended_rows > 0);
    let second_stderr = String::from_utf8_lossy(&second.stderr);
    assert!(
        second_stderr.contains(&format!("实际追加到目标 {appended_rows} 行")),
        "{second_stderr}"
    );
    assert_eq!(
        report["target_writes"][0]["target_duplicate_rows"],
        report["target_writes"][0]["existing_filtered_rows"]
    );
    let after = read_workbook(&target)?;
    let second_rows = after
        .sheets
        .iter()
        .map(|sheet| {
            sheet
                .values
                .keys()
                .filter_map(|address| {
                    address
                        .chars()
                        .skip_while(|c| c.is_ascii_alphabetic())
                        .collect::<String>()
                        .parse::<usize>()
                        .ok()
                })
                .max()
                .unwrap_or(0)
        })
        .max()
        .unwrap_or(0);
    assert!(
        second_rows > first_rows,
        "append must grow the sheet: before={first_rows} after={second_rows}"
    );
    // 首轮数据必须保留。
    let kept = after.sheets.iter().any(|sheet| {
        sheet
            .values
            .values()
            .any(|cell| cell.get("value").and_then(Value::as_str) == Some("首轮记录"))
    });
    assert!(kept, "append must keep previously written rows");

    // 目标去重：同一份源重跑不得重复追加；目标文件保持不变。
    let target_before = fs::read(&target)?;
    let rerun = run_menu_with_view(
        &config,
        "developer",
        &format!(
            "1
1
3
1
{}
0
",
            first_source.display()
        ),
    )?;
    assert!(rerun.status.success());
    let rerun_report = latest_menu_json_report(&rerun)?;
    assert_eq!(rerun_report["target_writes"][0]["status"], "skipped");
    assert_eq!(
        rerun_report["target_writes"][0]["written_rows"], 0,
        "duplicate rerun must not write rows: {}",
        rerun_report["target_writes"][0]
    );
    let rerun_write = &rerun_report["target_writes"][0];
    let input_rows = rerun_write["input_rows"]
        .as_u64()
        .context("input row count missing")?;
    let batch_duplicates = rerun_write["batch_dedup_rows"]
        .as_u64()
        .context("batch duplicate count missing")?;
    let target_duplicates = rerun_write["target_duplicate_rows"]
        .as_u64()
        .context("target duplicate count missing")?;
    assert!(target_duplicates > 0);
    assert_eq!(target_duplicates + batch_duplicates, input_rows);
    assert_eq!(
        rerun_write["target_duplicate_rows"],
        rerun_write["existing_filtered_rows"]
    );
    assert_eq!(rerun_write["written_data_rows"], 0);
    let stderr = String::from_utf8_lossy(&rerun.stderr);
    assert!(
        stderr.contains(&format!(
            "批内去重后与目标去重键相同 {target_duplicates} 行"
        )),
        "{stderr}"
    );
    assert!(stderr.contains("实际追加到目标 0 行"), "{stderr}");
    assert_eq!(
        fs::read(&target)?,
        target_before,
        "duplicate rerun must not modify the target file"
    );
    Ok(())
}

#[test]
fn wide_summary_fills_preexisting_blank_target_sheet() -> Result<()> {
    // 目标工作表存在但完全空白：视为待填充，写入表头+数据，不拒绝、不影响其他 sheet。
    let root = TestDirectory::new()?;
    let target = root.path().join("configured target.xlsx");
    {
        let mut workbook = umya_spreadsheet::new_file();
        let _ = workbook.new_sheet("Append");
        let other = workbook.get_sheet_by_name_mut("Sheet1").unwrap();
        other.cell_mut((1, 1)).set_value("keep me");
        umya_spreadsheet::writer::xlsx::write(&workbook, &target)?;
    }
    let config = create_timeline_config_with_target(root.path(), Some(&target))?;
    let source = root.path().join("sample blank target source.xlsx");
    create_wide_source(&source, "空白表记录", 5.5)?;

    let output = run_menu_with_view(
        &config,
        "developer",
        &format!(
            "1
1
3
1
{}
0
",
            source.display()
        ),
    )?;
    assert!(
        output.status.success(),
        "blank-target write failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let report = latest_menu_json_report(&output)?;
    assert_eq!(
        report["target_writes"][0]["status"],
        "succeeded",
        "blank target result: {report}; stderr: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert_eq!(report["target_writes"][0]["mode"], "空白工作表写入");
    assert!(report["target_writes"][0]["cells"].as_u64().unwrap_or(0) > 0);
    let after = read_workbook(&target)?;
    let sheet = after
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Append")
        .context("target sheet missing")?;
    // 表头行 + 数据行都已写入。
    assert!(
        sheet
            .values
            .values()
            .any(|cell| cell.get("value").and_then(Value::as_str) == Some("工作簿名")),
        "blank target sheet must receive the summary header"
    );
    assert!(
        sheet
            .values
            .values()
            .any(|cell| cell.get("value").and_then(Value::as_str) == Some("空白表记录")),
        "blank target sheet must receive the data row"
    );
    // 其他 sheet 不受影响。
    let other = after
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Sheet1")
        .context("unrelated sheet missing")?;
    assert_eq!(
        other
            .values
            .get("A1")
            .and_then(|cell| cell.get("value"))
            .and_then(Value::as_str),
        Some("keep me"),
        "unrelated sheet must stay untouched"
    );
    Ok(())
}

#[test]
fn wide_summary_refuses_header_mismatch_without_clearing_target() -> Result<()> {
    // 既有工作表表头与汇总不一致时必须拒绝写入，且不改动目标文件。
    let root = TestDirectory::new()?;
    let target = root.path().join("mismatched target.xlsx");
    let config = create_timeline_config_with_target(root.path(), Some(&target))?;
    let source = root.path().join("sample mismatch source.xlsx");
    create_wide_source(&source, "表头冲突记录", 33.0)?;

    // 先建一个表头与汇总不同的目标工作簿。
    {
        let mut workbook = rust_xlsxwriter::Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("Append")?;
        sheet.write_string(0, 0, "完全不同的列甲")?;
        sheet.write_string(0, 1, "完全不同的列乙")?;
        sheet.write_string(1, 0, "既有数据")?;
        workbook.save(&target)?;
    }
    let target_before = fs::read(&target)?;

    let completed = run_menu_with_view(
        &config,
        "developer",
        &format!("1\n1\n3\n1\n{}\n0\n", source.display()),
    )?;
    assert!(completed.status.success(), "menu must stay usable");
    let report = latest_menu_json_report(&completed)?;
    assert_eq!(report["target_write_status"], "failed");
    assert_eq!(report["target_writes"][0]["status"], "failed");
    assert!(
        report["target_writes"][0]["error"]
            .as_str()
            .is_some_and(|error| error.contains("表头不一致")),
        "{}",
        report["target_writes"][0]
    );
    assert_eq!(
        fs::read(&target)?,
        target_before,
        "target must not be modified on header mismatch"
    );
    Ok(())
}

#[test]
fn interactive_wide_summary_intermediate_preserves_negative_date_serial() -> Result<()> {
    let root = TestDirectory::new()?;
    let target = root.path().join("configured target.xlsx");
    let config = create_timeline_config_with_target(root.path(), Some(&target))?;
    let config_before = fs::read(&config)?;
    let source = root.path().join("sample negative date source.xlsx");
    create_wide_source_with_negative_date(&source, "负序列分行")?;
    let source_before = fs::read(&source)?;

    let completed = run_menu_with_view(
        &config,
        "developer",
        &format!("1\n1\n3\n1\n{}\n0\n", source.display()),
    )?;
    assert!(
        completed.status.success(),
        "wide-summary intermediate failed: {}",
        String::from_utf8_lossy(&completed.stderr)
    );
    assert!(target.is_file(), "configured intermediate was not created");
    assert_eq!(fs::read(&source)?, source_before);
    assert_eq!(fs::read(&config)?, config_before);

    let report = latest_menu_json_report(&completed)?;
    let summary_path = PathBuf::from(
        report["output"]
            .as_str()
            .context("intermediate workbook path missing")?,
    );
    let summary = read_workbook(&summary_path)?;
    let negative_serial_exists = summary.sheets.iter().any(|sheet| {
        sheet.values.values().any(|cell| {
            cell.get("type").and_then(Value::as_str) == Some("datetime_serial")
                && cell
                    .get("value")
                    .and_then(Value::as_f64)
                    .is_some_and(|serial| (serial + 0.5).abs() < 1e-9)
        })
    });
    assert!(
        negative_serial_exists,
        "negative cached Excel serial was not preserved in the intermediate workbook"
    );
    let intermediate = read_workbook(&target)?;
    assert!(intermediate.sheets.iter().any(|sheet| {
        sheet.values.values().any(|cell| {
            cell.get("type").and_then(Value::as_str) == Some("datetime_serial")
                && cell
                    .get("value")
                    .and_then(Value::as_f64)
                    .is_some_and(|serial| (serial + 0.5).abs() < 1e-9)
        })
    }));
    assert_eq!(
        read_single_run_history(&root.path().join("app").join("logs"), "1-1")?["status"],
        "succeeded"
    );
    Ok(())
}
#[test]
fn wide_summary_matches_filenames_before_reading_and_reports_counts() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let matched = root.path().join("sample source.xlsx");
    let unmatched = root.path().join("unrelated.xlsx");
    create_wide_source(&matched, "汇总数据", 17.5)?;
    fs::write(&unmatched, b"not a workbook")?;

    let output = run_menu_with_view(
        &config,
        "user",
        &format!(
            "1\n1\n3\n1\n{};{}\n0\n",
            matched.display(),
            unmatched.display()
        ),
    )?;
    assert!(output.status.success());
    let stderr = String::from_utf8_lossy(&output.stderr);
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(!stderr.contains("所选 2 个，匹配 1 个，未匹配 1 个"));
    assert!(!stderr.contains("unrelated.xlsx"), "{stderr}");
    assert!(!stdout.contains("unrelated.xlsx"), "{stdout}");
    assert!(stdout.contains("文件：1 个成功，1 个跳过"), "{stdout}");
    assert!(stdout.contains("宽表汇总：完成"));
    assert!(
        !stdout.contains("宽表汇总总计") && stdout.contains("宽表汇总：完成（耗时 "),
        "{stdout}"
    );
    assert!(!stdout.contains("null 个"));
    let history = read_single_run_history(&root.path().join("app/logs"), "1-1")?;
    assert_eq!(history["total_inputs"], 1);
    assert_eq!(history["skipped_inputs"], 1);
    assert_eq!(history["input_stats"]["selected"], 2);
    assert_eq!(history["input_stats"]["attempted"], 1);
    assert_eq!(history["input_stats"]["succeeded"], 1);
    assert_eq!(history["input_stats"]["skipped"], 1);
    assert_eq!(history["overall_status"], "SUCCESS");
    assert!(history["diagnostic_log_path"]
        .as_str()
        .unwrap_or_default()
        .replace('\\', "/")
        .starts_with("run-events/"));
    assert!(!history["diagnostic_log_path"]
        .as_str()
        .unwrap_or_default()
        .contains(root.path().to_string_lossy().as_ref()));
    let diagnostics = fs::read_to_string(
        root.path().join("app/logs").join(
            history["diagnostic_log_path"]
                .as_str()
                .context("diagnostic path missing")?,
        ),
    )?;
    let diagnostics = diagnostics
        .lines()
        .map(serde_json::from_str::<Value>)
        .collect::<std::result::Result<Vec<_>, _>>()?;
    assert!(diagnostics
        .iter()
        .all(|event| event["run_id"] == history["run_id"]));
    assert!(!diagnostics
        .iter()
        .any(|event| event["file_name"] == "unrelated.xlsx" && event["status"] == "skipped"));
    Ok(())
}

#[test]
fn wide_summary_menu_logging_views_record_progress_and_respect_off() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let source = root.path().join("sample wide source.xlsx");
    let mut workbook = wide_source_workbook("宽表甲", 17.5)?;
    workbook
        .add_worksheet()
        .set_name("UnmatchedTab")?
        .write_string(0, 0, "ignored")?;
    workbook.save(&source)?;

    let user = run_menu_with_view(
        &config,
        "user",
        &format!("1\n1\n3\n1\n{}\n0\n", source.display()),
    )?;
    assert!(
        user.status.success(),
        "user-view wide summary failed: {}",
        String::from_utf8_lossy(&user.stderr)
    );
    let user_stderr = String::from_utf8_lossy(&user.stderr);
    assert!(!user_stderr.contains("按启用规则的工作簿关键字筛选"));
    assert!(
        user_stderr.contains("sample wide source.xlsx")
            && user_stderr.contains("命中时序规则「WideRule」")
    );
    assert!(!user_stderr.contains("UnmatchedTab"));
    let user_stdout = String::from_utf8_lossy(&user.stdout);
    assert!(user_stdout.contains("宽表汇总：完成"));
    assert!(user_stdout.contains("规则命中：1 表次"));
    assert!(!user_stdout.contains("UnmatchedTab"));
    assert!(!user_stdout.contains("unknown"));
    assert!(!user_stdout.contains("null"));
    assert!(!user_stderr.contains("\"phase\""));

    let log_dir = root.path().join("app").join("logs");
    let user_history = read_single_run_history(&log_dir, "1-1")?;
    assert_eq!(user_history["status"], "succeeded");
    assert_eq!(user_history["target_write_status"], "not_configured");
    assert!(user_history["total_elapsed_ms"].is_u64());
    assert_eq!(user_history["completed_inputs"], 1);
    assert_eq!(user_history["failed_inputs"], 0);
    assert!(user_history["actual_engines"]
        .as_array()
        .is_some_and(|engines| engines.iter().any(|engine| engine == "calamine")
            && engines.iter().any(|engine| engine == "rust_xlsxwriter")));
    assert_history_has_phase(&user_history, "source_read", "completed", "calamine")?;
    assert_history_has_phase(&user_history, "rule_aggregation", "completed", "")?;
    assert_history_has_phase(
        &user_history,
        "summary_write",
        "completed",
        "rust_xlsxwriter",
    )?;
    let events = user_history["events"]
        .as_array()
        .context("run history events must be an array")?;
    // 目标写入改为直接写后，阶段名为 target_write。
    assert!(!events
        .iter()
        .any(|event| event["worksheet_name"] == "UnmatchedTab"));
    assert!(events
        .iter()
        .any(|event| event["phase"] == "target_write" && event["status"] == "skipped"));
    assert!(events.iter().any(|event| {
        event["phase"] == "source_read"
            && event["workbook_name"] == "sample wide source.xlsx"
            && event["stage_elapsed_ms"].is_u64()
    }));
    assert!(events.iter().any(|event| {
        event["phase"] == "worksheet_aggregation"
            && event["worksheet_name"] == "Report"
            && event["stage_elapsed_ms"].is_u64()
    }));
    let history_text = serde_json::to_string(&user_history)?;
    assert!(!history_text.contains(&source.display().to_string()));
    assert!(!history_text.contains("宽表甲"));

    let developer_root = TestDirectory::new()?;
    let developer_config = create_timeline_config(developer_root.path())?;
    let developer_source = developer_root.path().join("sample wide source.xlsx");
    create_wide_source(&developer_source, "宽表甲", 17.5)?;
    let developer = run_menu_with_view(
        &developer_config,
        "developer",
        &format!("1\n1\n3\n1\n{}\n0\n", developer_source.display()),
    )?;
    assert!(
        developer.status.success(),
        "developer-view wide summary failed: {}",
        String::from_utf8_lossy(&developer.stderr)
    );
    let developer_events = String::from_utf8_lossy(&developer.stderr)
        .lines()
        .filter_map(|line| serde_json::from_str::<Value>(line).ok())
        .collect::<Vec<_>>();
    assert!(developer_events.iter().any(|event| {
        event["phase"] == "summary_write"
            && event["status"] == "completed"
            && event["actual_engine"] == "rust_xlsxwriter"
            && event["components"]
                .as_array()
                .is_some_and(|components| components.iter().any(|value| value == "Rust"))
    }));
    assert!(developer_events.iter().all(|event| {
        let text = event.to_string();
        !text.contains(&developer_source.display().to_string()) && !text.contains("宽表甲")
    }));
    assert!(developer_events.iter().any(|event| {
        event["workbook_name"] == "sample wide source.xlsx" && event["worksheet_name"] == "Report"
    }));
    assert!(developer_events.windows(2).all(|pair| {
        pair[0]["total_elapsed_ms"]
            .as_u64()
            .zip(pair[1]["total_elapsed_ms"].as_u64())
            .is_some_and(|(previous, next)| previous <= next)
    }));
    let developer_log_dir = developer_root.path().join("app").join("logs");
    let developer_history = read_single_run_history(&developer_log_dir, "1-1")?;
    assert_eq!(developer_history["status"], "succeeded");
    assert_history_has_phase(&developer_history, "source_read", "completed", "calamine")?;

    let history_count_before_off = run_history_paths(&log_dir)?.len();
    let off = run_menu_with_view(
        &config,
        "off",
        &format!("1\n1\n3\n1\n{}\n0\n", source.display()),
    )?;
    assert!(
        off.status.success(),
        "off-view wide summary failed: {}",
        String::from_utf8_lossy(&off.stderr)
    );
    let off_stdout = String::from_utf8_lossy(&off.stdout);
    let off_stderr = String::from_utf8_lossy(&off.stderr);
    assert!(!off_stdout.contains("run_log_path"));
    assert!(!off_stdout.contains("run_id"));
    assert!(!off_stderr.contains("正在读取第"));
    assert_eq!(run_history_paths(&log_dir)?.len(), history_count_before_off);
    Ok(())
}

#[test]
fn wide_summary_menu_failure_history_identifies_read_stage_without_source_data() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config(root.path())?;
    let source = root.path().join("sample broken source.xlsx");
    fs::write(&source, b"not an xlsx workbook")?;

    let failure = run_menu_with_view(
        &config,
        "user",
        &format!("1\n1\n3\n1\n{}\n0\n", source.display()),
    )?;
    assert!(!failure.status.success());
    let user_stderr = String::from_utf8_lossy(&failure.stderr);
    assert!(user_stderr.contains("读取失败"));
    assert!(user_stderr.contains("宽表汇总失败"));

    let log_dir = root.path().join("app").join("logs");
    let history = read_single_run_history(&log_dir, "1-1")?;
    assert_eq!(history["status"], "failed");
    assert_eq!(history["failure"]["stage"], "source_read");
    assert_eq!(history["failure"]["input_index"], 1);
    assert_eq!(history["failure"]["error_type"], "workbook_read_error");
    assert_history_has_phase(&history, "source_read", "failed", "calamine")?;
    let history_text = serde_json::to_string(&history)?;
    assert!(!history_text.contains("not an xlsx workbook"));
    Ok(())
}

#[test]
fn wide_summary_continue_policy_explains_read_failure_without_leaking_input() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_timeline_config_with_error_policy(root.path(), "continue")?;
    let source = root.path().join("sample broken source.xlsx");
    fs::write(&source, b"not an xlsx workbook")?;
    let source_before = fs::read(&source)?;

    let completed = run_menu_with_view(
        &config,
        "user",
        &format!("1\n1\n3\n1\n{}\n0\n", source.display()),
    )?;
    assert!(
        completed.status.success(),
        "continue policy should return to the menu: {}",
        String::from_utf8_lossy(&completed.stderr)
    );
    let user_output = String::from_utf8_lossy(&completed.stderr);
    assert!(user_output.contains("broken source.xlsx") && user_output.contains("读取失败"));
    assert!(user_output.contains("请确认文件存在、可读取且为受支持的工作簿格式"));
    assert!(user_output.contains("已按继续策略跳过"));
    let summary = String::from_utf8_lossy(&completed.stdout);
    assert!(summary.contains("未生成汇总工作簿"), "{summary}");
    assert!(summary.contains("诊断报告："), "{summary}");
    assert_eq!(fs::read(&source)?, source_before);
    assert!(!root.path().join("app/output").exists());

    let log_dir = root.path().join("app").join("logs");
    let history = read_single_run_history(&log_dir, "1-1")?;
    assert_eq!(history["status"], "partial");
    assert_eq!(history["failed_inputs"], 1);
    assert!(history["output"].is_null());
    let history_text = serde_json::to_string(&history)?;
    // 失败解释现记录在 stderr 汇总行与诊断事件日志中，运行记录保留状态与计数。
    let diagnostic_text = fs::read_dir(log_dir.join("run-events"))
        .ok()
        .and_then(|entries| {
            entries
                .filter_map(Result::ok)
                .find(|entry| entry.file_name().to_string_lossy().starts_with("1-1_"))
                .and_then(|entry| fs::read_to_string(entry.path()).ok())
        })
        .unwrap_or_default();
    assert!(
        user_output.contains("请确认文件存在、可读取且为受支持的工作簿格式")
            || history_text.contains("请确认文件存在、可读取且为受支持的工作簿格式")
            || diagnostic_text.contains("请确认文件存在、可读取且为受支持的工作簿格式")
    );
    assert!(!history_text.contains("not an xlsx workbook"));
    Ok(())
}

fn assert_history_has_phase(
    history: &Value,
    phase: &str,
    status: &str,
    actual_engine: &str,
) -> Result<()> {
    let events = history["events"]
        .as_array()
        .context("run history events must be an array")?;
    assert!(
        events.iter().any(|event| {
            event["phase"] == phase
                && event["status"] == status
                && (actual_engine.is_empty() || event["actual_engine"] == actual_engine)
        }),
        "missing {phase}/{status} history event"
    );
    Ok(())
}

fn run_history_paths(log_dir: &Path) -> Result<Vec<PathBuf>> {
    let paths = fs::read_dir(log_dir)?
        .map(|entry| entry.map(|entry| entry.path()))
        .collect::<std::io::Result<Vec<_>>>()?;
    Ok(paths
        .into_iter()
        .filter(|path| {
            path.extension()
                .is_some_and(|extension| extension == "json")
        })
        .collect())
}

fn read_single_run_history(log_dir: &Path, feature_id: &str) -> Result<Value> {
    let prefix = format!("{feature_id}_");
    let paths = run_history_paths(log_dir)?
        .into_iter()
        .filter(|path| {
            path.file_name()
                .is_some_and(|name| name.to_string_lossy().starts_with(&prefix))
        })
        .collect::<Vec<_>>();
    anyhow::ensure!(
        paths.len() == 1,
        "expected one {feature_id} history file, found {}",
        paths.len()
    );
    serde_json::from_slice(&fs::read(&paths[0])?).context("parse wide summary run history")
}

fn create_timeline_config(root: &Path) -> Result<PathBuf> {
    create_timeline_config_inner(root, None, false)
}

fn create_timeline_config_with_header_rows(root: &Path, header_rows: &str) -> Result<PathBuf> {
    create_timeline_config_inner_with_header_rows(root, None, false, "fail_fast", header_rows)
}

fn create_timeline_config_with_relative_dirs(root: &Path) -> Result<PathBuf> {
    create_timeline_config_inner(root, None, true)
}

fn create_timeline_config_with_target(root: &Path, target: Option<&Path>) -> Result<PathBuf> {
    create_timeline_config_inner(root, target, false)
}

fn create_timeline_config_inner(
    root: &Path,
    target: Option<&Path>,
    relative_dirs: bool,
) -> Result<PathBuf> {
    create_timeline_config_inner_with_error_policy(root, target, relative_dirs, "fail_fast")
}

fn create_timeline_config_with_error_policy(root: &Path, error_policy: &str) -> Result<PathBuf> {
    create_timeline_config_inner_with_error_policy(root, None, false, error_policy)
}

fn create_timeline_config_inner_with_error_policy(
    root: &Path,
    target: Option<&Path>,
    relative_dirs: bool,
    error_policy: &str,
) -> Result<PathBuf> {
    create_timeline_config_inner_with_header_rows(root, target, relative_dirs, error_policy, "3,4")
}

fn create_timeline_config_inner_with_header_rows(
    root: &Path,
    target: Option<&Path>,
    relative_dirs: bool,
    error_policy: &str,
    header_rows: &str,
) -> Result<PathBuf> {
    let config = root.join("app").join("config").join("config.xlsx");
    fs::create_dir_all(config.parent().context("config parent missing")?)?;
    let app = root.join("app");
    fs::create_dir_all(app.join("input"))?;
    let directory_values = if relative_dirs {
        ["input".to_owned(), "output".to_owned(), "logs".to_owned()]
    } else {
        [
            app.join("input").to_string_lossy().into_owned(),
            app.join("output").to_string_lossy().into_owned(),
            app.join("logs").to_string_lossy().into_owned(),
        ]
    };

    let mut workbook = rust_xlsxwriter::Workbook::new();
    {
        let global = workbook.add_worksheet();
        global.set_name("全局配置")?;
        global.write_string(0, 0, "配置项")?;
        global.write_string(0, 1, "值")?;
        let settings = [
            ("输入目录", directory_values[0].clone()),
            ("输出目录", directory_values[1].clone()),
            ("日志目录", directory_values[2].clone()),
            ("错误策略", error_policy.to_owned()),
            ("时序规则命中策略", "all_match".to_owned()),
        ];
        for (index, (key, value)) in settings.iter().enumerate() {
            global.write_string((index + 1) as u32, 0, *key)?;
            global.write_string((index + 1) as u32, 1, value)?;
        }
    }
    {
        let timeline = workbook.add_worksheet();
        timeline.set_name("时序提取规则")?;
        let headers = [
            "是否启用",
            "规则名称",
            "工作簿关键字",
            "工作表关键字",
            "行头列",
            "列表头行",
            "必含列头",
            "必含行头",
            "数据起始行",
            "数据结束行",
            "数据起始列",
            "数据结束列",
            "跳过关键字",
            "目标工作簿路径",
            "目标工作表",
            "启用目标写入",
            "set区域",
            "目标去重列",
            "是否输出行序号",
        ];
        for (column, header) in headers.iter().enumerate() {
            timeline.write_string(0, column as u16, *header)?;
        }
        let target_workbook = target
            .map(|path| path.to_string_lossy().into_owned())
            .unwrap_or_default();
        let target_sheet = if target.is_some() { "Append" } else { "" };
        let target_enabled = if target.is_some() { "是" } else { "否" };
        let values = [
            "是",
            "WideRule",
            "sample",
            "Report",
            "A",
            header_rows,
            "",
            "",
            "5",
            "",
            "B",
            "D",
            "",
            target_workbook.as_str(),
            target_sheet,
            target_enabled,
            "集团@B2",
            "",
            "是",
        ];
        for (column, value) in values.iter().enumerate() {
            timeline.write_string(1, column as u16, *value)?;
        }
        if target.is_some() {
            timeline.write_number(1, 15, 1.0)?;
        }
    }
    {
        let path_maps = workbook.add_worksheet();
        path_maps.set_name("路径标准化映射")?;
        for (column, header) in [
            "是否启用",
            "映射名称",
            "适用规则名",
            "工作簿关键字",
            "工作表关键字",
            "作用对象",
            "匹配方式",
            "原始路径",
            "标准路径",
            "备注",
        ]
        .iter()
        .enumerate()
        {
            path_maps.write_string(0, column as u16, *header)?;
        }
    }
    workbook
        .save(&config)
        .context("save timeline menu configuration")?;
    Ok(config)
}

fn create_legacy_xls_timeline_config(root: &Path) -> Result<PathBuf> {
    let app = root.join("app");
    let input_dir = app.join("input");
    let output_dir = app.join("output");
    let log_dir = app.join("logs");
    fs::create_dir_all(&input_dir)?;
    fs::create_dir_all(&output_dir)?;
    fs::create_dir_all(&log_dir)?;

    let config = app.join("config").join("config.xlsx");
    fs::create_dir_all(config.parent().context("config parent missing")?)?;

    let mut workbook = rust_xlsxwriter::Workbook::new();
    {
        let global = workbook.add_worksheet();
        global.set_name("全局配置")?;
        global.write_string(0, 0, "配置项")?;
        global.write_string(0, 1, "值")?;
        let settings = [
            ("输入目录", input_dir.to_string_lossy().into_owned()),
            ("输出目录", output_dir.to_string_lossy().into_owned()),
            ("日志目录", log_dir.to_string_lossy().into_owned()),
            ("错误策略", "fail_fast".to_owned()),
            ("源文件扩展名", ".xlsx".to_owned()),
            ("时序规则命中策略", "all_match".to_owned()),
        ];
        for (index, (key, value)) in settings.iter().enumerate() {
            global.write_string((index + 1) as u32, 0, *key)?;
            global.write_string((index + 1) as u32, 1, value)?;
        }
    }
    {
        let timeline = workbook.add_worksheet();
        timeline.set_name("时序提取规则")?;
        let headers = [
            "是否启用",
            "规则名称",
            "工作簿关键字",
            "工作表关键字",
            "行头列",
            "列表头行",
            "必含列头",
            "必含行头",
            "数据起始行",
            "数据结束行",
            "数据起始列",
            "数据结束列",
            "跳过关键字",
            "目标工作簿路径",
            "目标工作表",
            "启用目标写入",
            "set区域",
            "目标去重列",
            "是否输出行序号",
        ];
        for (column, header) in headers.iter().enumerate() {
            timeline.write_string(0, column as u16, *header)?;
        }
        let values = [
            "是", "WideRule", "input", "Data", "A", "1", "", "", "2", "", "B", "B", "", "", "",
            "否", "", "", "是",
        ];
        for (column, value) in values.iter().enumerate() {
            timeline.write_string(1, column as u16, *value)?;
        }
    }
    {
        let path_maps = workbook.add_worksheet();
        path_maps.set_name("路径标准化映射")?;
        for (column, header) in [
            "是否启用",
            "映射名称",
            "适用规则名",
            "工作簿关键字",
            "工作表关键字",
            "作用对象",
            "匹配方式",
            "原始路径",
            "标准路径",
            "备注",
        ]
        .iter()
        .enumerate()
        {
            path_maps.write_string(0, column as u16, *header)?;
        }
    }
    workbook
        .save(&config)
        .context("save legacy XLS timeline configuration")?;
    Ok(config)
}

fn latest_menu_json_report(output: &Output) -> Result<Value> {
    // developer 视图：stdout 输出（可能多行的）结果 JSON。
    if let Some(start) = output.stdout.iter().position(|byte| *byte == b'{') {
        if let Some(Ok(report)) = serde_json::Deserializer::from_slice(&output.stdout[start..])
            .into_iter::<Value>()
            .next()
        {
            if report.get("output").is_some() {
                return Ok(report);
            }
        }
    }
    // user 视图：运行记录路径打印在 stderr（`运行记录已保存：<path>` 或 `运行记录：<path>`）。
    let stderr = String::from_utf8_lossy(&output.stderr);
    let path = stderr
        .lines()
        .rev()
        .find_map(|line| {
            line.split_once("运行记录已保存：")
                .or_else(|| line.split_once("运行记录："))
                .map(|(_, path)| path.trim().to_owned())
        })
        .with_context(|| {
            "interactive menu did not print a wide-summary report or run-record path"
        })?;
    let record_path = PathBuf::from(&path);
    let record_path = if record_path.is_absolute() {
        record_path
    } else {
        std::env::temp_dir()
            .join("pytools-run-records")
            .join(record_path)
    };
    let bytes = fs::read(&record_path).unwrap_or_else(|_| {
        fs::read(&path)
            .with_context(|| format!("read run record {path}"))
            .expect("read run record")
    });
    serde_json::from_slice(&bytes).with_context(|| format!("decode run record {path}"))
}

fn latest_timeline_compare_report(output: &Output) -> Result<Value> {
    // developer 视图：stdout 输出结果 JSON。
    if let Some(start) = output.stdout.iter().position(|byte| *byte == b'{') {
        if let Some(Ok(report)) = serde_json::Deserializer::from_slice(&output.stdout[start..])
            .into_iter::<Value>()
            .next()
        {
            return Ok(report);
        }
    }
    // user 视图：分组摘要在 stderr 的「输出结果：」块（其后一行是带
    // [时间][级别] 前缀的输出路径）；off 在 stdout 的「报告：<路径>」行。
    let stderr = String::from_utf8_lossy(&output.stderr);
    let stdout = String::from_utf8_lossy(&output.stdout);
    let mut report_path = None::<String>;
    for line in stderr.lines() {
        if let Some((_, path)) = line.split_once("输出：") {
            report_path = Some(path.trim().to_owned());
            break;
        }
    }
    let report_path = report_path.or_else(|| {
        stdout.lines().rev().find_map(|line| {
            line.split_once("报告：").and_then(|(_, tail)| {
                let end = tail.find("；").unwrap_or(tail.len());
                Some(tail[..end].trim().to_owned())
            })
        })
    });
    let report_path = report_path
        .with_context(|| "interactive menu did not print a timeline comparison report")?;
    Ok(serde_json::json!({ "output": report_path }))
}

fn create_multi_level_header_compare_source(path: &Path, third_column_header: &str) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Report")?;
    sheet.merge_range(1, 1, 1, 2, "资产", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 0, "地区")?;
    sheet.write_string(2, 1, "人民币")?;
    sheet.write_string(2, 2, third_column_header)?;
    sheet.write_string(3, 0, "机构")?;
    sheet.write_string(3, 1, "余额")?;
    sheet.write_string(3, 2, "余额")?;
    sheet.write_string(4, 0, "甲机构")?;
    sheet.write_number(4, 1, 10.0)?;
    sheet.write_number(4, 2, 20.0)?;
    workbook
        .save(path)
        .context("save multilevel header compare workbook")
}

fn create_wide_source(path: &Path, organization: &str, amount: f64) -> Result<()> {
    wide_source_workbook(organization, amount)?
        .save(path)
        .context("save timeline source workbook")
}

fn wide_source_workbook(organization: &str, amount: f64) -> Result<rust_xlsxwriter::Workbook> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Report")?;
    sheet.write_string(0, 0, "报表")?;
    sheet.merge_range(1, 0, 1, 1, "集团A", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 0, "地区")?;
    sheet.merge_range(2, 1, 2, 2, "存款", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 3, "贷款")?;
    sheet.write_string(3, 0, "名称")?;
    sheet.write_string(3, 1, "余额")?;
    sheet.write_string(3, 2, "余额")?;
    sheet.write_string(3, 3, "本息")?;
    sheet.write_string(4, 0, organization)?;
    sheet.write_number(4, 1, amount)?;
    sheet.write_number(4, 2, amount + 1.0)?;
    sheet.write_number(4, 3, amount + 2.0)?;
    Ok(workbook)
}

fn create_header_compare_source_with_sheet(path: &Path, sheet_name: &str) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name(sheet_name)?;
    sheet.write_string(0, 0, "test")?;
    workbook
        .save(path)
        .context("save header comparison workbook with unmatched worksheet")
}

fn create_wide_source_with_elapsed_duration(
    path: &Path,
    organization: &str,
    serial: f64,
) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Report")?;
    sheet.write_string(0, 0, "报表")?;
    sheet.merge_range(1, 0, 1, 1, "集团A", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 0, "地区")?;
    sheet.merge_range(2, 1, 2, 2, "存款", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 3, "贷款")?;
    sheet.write_string(3, 0, "名称")?;
    sheet.write_string(3, 1, "余额")?;
    sheet.write_string(3, 2, "余额")?;
    sheet.write_string(3, 3, "本息")?;
    sheet.write_string(4, 0, organization)?;
    let elapsed_format = rust_xlsxwriter::Format::new().set_num_format("[h]:mm:ss.000");
    sheet.write_number_with_format(4, 1, serial, &elapsed_format)?;
    sheet.write_number(4, 2, 12.0)?;
    sheet.write_number(4, 3, 23.0)?;
    workbook
        .save(path)
        .context("save elapsed-duration timeline source workbook")
}

fn create_wide_source_with_date_serial(path: &Path, organization: &str, serial: f64) -> Result<()> {
    create_wide_source_with_number_format_serial(path, organization, serial, "yyyy/m/d")
}

fn create_wide_source_with_number_format_serial(
    path: &Path,
    organization: &str,
    serial: f64,
    number_format: &str,
) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Report")?;
    sheet.write_string(0, 0, "报表")?;
    sheet.merge_range(1, 0, 1, 1, "集团A", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 0, "地区")?;
    sheet.merge_range(2, 1, 2, 2, "存款", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 3, "贷款")?;
    sheet.write_string(3, 0, "名称")?;
    sheet.write_string(3, 1, "余额")?;
    sheet.write_string(3, 2, "余额")?;
    sheet.write_string(3, 3, "本息")?;
    sheet.write_string(4, 0, organization)?;
    let format = rust_xlsxwriter::Format::new().set_num_format(number_format);
    sheet.write_number_with_format(4, 1, serial, &format)?;
    sheet.write_number(4, 2, 12.0)?;
    sheet.write_number(4, 3, 23.0)?;
    workbook
        .save(path)
        .context("save Excel 1900-boundary timeline source workbook")
}

fn create_wide_source_with_negative_date(path: &Path, organization: &str) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Report")?;
    sheet.write_string(0, 0, "报表")?;
    sheet.merge_range(1, 0, 1, 1, "集团A", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 0, "地区")?;
    sheet.merge_range(2, 1, 2, 2, "存款", &rust_xlsxwriter::Format::new())?;
    sheet.write_string(2, 3, "贷款")?;
    sheet.write_string(3, 0, "名称")?;
    sheet.write_string(3, 1, "余额")?;
    sheet.write_string(3, 2, "余额")?;
    sheet.write_string(3, 3, "本息")?;
    sheet.write_string(4, 0, organization)?;
    let date_format = rust_xlsxwriter::Format::new().set_num_format("yyyy-mm-dd");
    sheet.write_number_with_format(4, 1, -0.5, &date_format)?;
    sheet.write_number(4, 2, 24.5)?;
    sheet.write_number(4, 3, 25.5)?;
    workbook
        .save(path)
        .context("save negative-date timeline source workbook")
}

fn create_date_header_source(path: &Path, year: u16, month: u8, day: u8) -> Result<()> {
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("Report")?;
    let date = rust_xlsxwriter::ExcelDateTime::from_ymd(year, month, day)?;
    let date_format = rust_xlsxwriter::Format::new().set_num_format("yyyy-mm-dd");
    sheet.write_string(2, 0, "地区")?;
    sheet.write_string(2, 1, "存款")?;
    sheet.write_string(3, 0, "名称")?;
    sheet.write_datetime_with_format(3, 1, &date, &date_format)?;
    sheet.write_string(4, 0, "甲支行")?;
    sheet.write_number(4, 1, 1.0)?;
    workbook
        .save(path)
        .context("save date-header timeline source")
}

fn find_output(output_dir: &Path, stem_contains: &str) -> Result<PathBuf> {
    fs::read_dir(output_dir)?
        .map(|entry| entry.map(|entry| entry.path()))
        .collect::<std::io::Result<Vec<_>>>()?
        .into_iter()
        .find(|path| {
            path.extension()
                .is_some_and(|extension| extension == "xlsx")
                && path
                    .file_name()
                    .is_some_and(|name| name.to_string_lossy().contains(stem_contains))
        })
        .with_context(|| {
            format!(
                "no XLSX output containing {stem_contains:?} in {}",
                output_dir.display()
            )
        })
}

fn run_menu(config: &Path, input: &str) -> Result<Output> {
    run_menu_with_view(config, "user", input)
}

fn run_default_menu(input: &str) -> Result<Output> {
    let mut child = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .context("start pytools directly without arguments")?;
    child
        .stdin
        .take()
        .context("default menu stdin missing")?
        .write_all(input.as_bytes())
        .context("send default menu selection")?;
    child
        .wait_with_output()
        .context("wait for default interactive menu")
}

#[test]
fn launching_without_arguments_opens_the_numbered_main_menu() -> Result<()> {
    let output = run_default_menu("0\n")?;
    assert!(
        output.status.success(),
        "direct menu launch failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    for expected in [
        "======== rustTools 菜单 ========",
        "1  数据提取与汇总",
        "2  数据去重与追加",
        "3  报表打印",
        "4  文件处理",
        "5  专用报表处理",
        "6  归档整理",
        "7  配置与快捷操作",
        "0  退出",
        "再见。",
    ] {
        assert!(
            stdout.contains(expected),
            "missing {expected:?} in menu output: {stdout}"
        );
    }
    Ok(())
}

#[test]
fn excluded_pt_1_2_is_not_exposed_by_the_v2_data_menu() -> Result<()> {
    let directory = TestDirectory::new()?;
    let config = create_timeline_config(directory.path())?;
    let output = run_menu(&config, "1\n0\n0\n")?;
    assert!(
        output.status.success(),
        "V2 data menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(
        !stdout.contains("时序提取（PT-1-2"),
        "the excluded PT-1-2 action must not be listed: {stdout}"
    );
    assert!(!stdout.contains("选择时序提取源文件"));
    assert!(!stdout.contains("PT-1-2 开始"));
    assert!(stdout.contains("0  退出"));
    Ok(())
}

#[test]
fn timeline_precheck_menu_prints_readable_success_and_returns_to_main() -> Result<()> {
    let directory = TestDirectory::new()?;
    let config = create_timeline_config(directory.path())?;
    let output = run_menu(&config, "1\n7\n0\n")?;
    assert!(
        output.status.success(),
        "successful precheck menu route failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("时序配置预校验：执行成功"), "{stdout}");
    assert!(stdout.contains("预校验完成：错误 0 项，警告 0 项"));
    assert!(stdout.contains("时序配置预校验通过。"));
    assert!(stdout.contains("======== rustTools 菜单 ========"));
    assert!(stdout.contains("再见。"));
    assert!(!stdout.contains("\"errors\""));
    Ok(())
}

#[test]
fn timeline_precheck_menu_allows_missing_optional_input_directory() -> Result<()> {
    let directory = TestDirectory::new()?;
    let config = create_timeline_config(directory.path())?;
    let input_directory = directory.path().join("app").join("input");
    fs::remove_dir_all(&input_directory)?;

    let output = run_menu(&config, "1\n7\n0\n")?;
    assert!(
        output.status.success(),
        "failed precheck must return to the menu: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(!stdout.contains("输入目录不存在:"));
    assert!(stdout.contains("预校验完成：错误 0 项，警告 0 项"));
    assert!(stdout.contains("时序配置预校验通过。"));
    assert!(stdout.contains("======== rustTools 菜单 ========"));
    assert!(stdout.contains("再见。"));
    assert!(!stdout.contains("\"errors\""));
    Ok(())
}

fn run_menu_with_view(config: &Path, log_view: &str, input: &str) -> Result<Output> {
    // 涉及 openpyxl 目标写入的交互流程需要隔离运行时；环境变量已设置时
    // 显式注入两个变量（严格解析要求成对出现），未设置时保持继承环境。
    let isolated_runtime = std::env::var_os("RUST_WORKSPACE_OPENPYXL_PYTHON");
    let mut command = Command::new(env!("CARGO_BIN_EXE_RustTools"));
    command
        .arg("menu")
        .arg("--config")
        .arg(config)
        .arg("--log-view")
        .arg(log_view);
    if let Some(python) = &isolated_runtime {
        command.env("PYTOOLS_OPENPYXL_PYTHON", python).env(
            "PYTOOLS_OPENPYXL_WORKER",
            Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../crates/excel-editor/python/openpyxl_worker.py"),
        );
    }
    let mut child = command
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

fn run_menu_with_capabilities(
    config: &Path,
    log_view: &str,
    capabilities: &Path,
    platform: &str,
    input: &str,
) -> Result<Output> {
    let mut child = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("menu")
        .arg("--config")
        .arg(config)
        .arg("--log-view")
        .arg(log_view)
        .arg("--capabilities")
        .arg(capabilities)
        .arg("--platform")
        .arg(platform)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .context("start interactive pytools menu with edit capability")?;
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
/// 1-1 批量追加回归：同一目标工作簿的多个目标表合并为一次 openpyxl 执行。
/// 逐规则的表头一致性检查与两级去重语义保持不变；表头不一致的规则仍被
/// 单独拒绝，且任何写入都发生在候选校验与安全替换之后。
#[test]
#[ignore = "requires an isolated openpyxl test runtime; run with --ignored"]
fn wide_summary_appends_multiple_target_sheets_in_one_openpyxl_pass() -> Result<()> {
    let root = TestDirectory::new()?;
    // 子进程通过显式覆盖使用隔离运行时（与执行侧同一解析入口）；
    // 未设置时跳过，避免在无运行时环境里失败。
    let isolated_python = std::env::var_os("RUST_WORKSPACE_OPENPYXL_PYTHON").map(PathBuf::from);
    let source = root.path().join("sample wide.xlsx");
    {
        let mut workbook = rust_xlsxwriter::Workbook::new();
        for (sheet_name, organization, amount) in [
            ("Report1", "甲批组织", 10.0f64),
            ("Report2", "乙批组织", 20.0),
            ("Report3", "丙批组织", 30.0),
        ] {
            let sheet = workbook.add_worksheet();
            sheet.set_name(sheet_name)?;
            sheet.write_string(0, 0, "报表")?;
            sheet.merge_range(1, 0, 1, 1, "集团A", &rust_xlsxwriter::Format::new())?;
            sheet.write_string(2, 0, "地区")?;
            sheet.merge_range(2, 1, 2, 2, "存款", &rust_xlsxwriter::Format::new())?;
            sheet.write_string(2, 3, "贷款")?;
            sheet.write_string(3, 0, "名称")?;
            sheet.write_string(3, 1, "余额")?;
            sheet.write_string(3, 2, "余额")?;
            sheet.write_string(3, 3, "本息")?;
            sheet.write_string(4, 0, organization)?;
            sheet.write_number(4, 1, amount)?;
            sheet.write_number(4, 2, amount + 1.0)?;
            sheet.write_number(4, 3, amount + 2.0)?;
        }
        workbook.save(&source)?;
    }
    let source_before = fs::read(&source)?;

    let run_summary = |config: &Path| -> Result<(PathBuf, String)> {
        anyhow::ensure!(
            isolated_python.is_some(),
            "RUST_WORKSPACE_OPENPYXL_PYTHON is required for this test"
        );
        let worker = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../crates/excel-editor/python/openpyxl_worker.py");
        let mut command = Command::new(env!("CARGO_BIN_EXE_RustTools"));
        command
            .arg("wide-summary")
            .arg("--config")
            .arg(config)
            .arg("--log-view")
            .arg("developer")
            .arg(&source)
            .env(
                "PYTOOLS_OPENPYXL_PYTHON",
                isolated_python.as_ref().expect("runtime checked above"),
            )
            .env("PYTOOLS_OPENPYXL_WORKER", &worker);
        let output = command.output().context("run wide-summary CLI")?;
        let stdout = String::from_utf8_lossy(&output.stdout).into_owned();
        let stderr = String::from_utf8_lossy(&output.stderr).into_owned();
        let report: Value =
            serde_json::from_str(stdout.trim()).context("wide-summary report JSON missing")?;
        let summary_path = report["output"]
            .as_str()
            .map(PathBuf::from)
            .context("wide-summary output path missing")?;
        anyhow::ensure!(
            summary_path.is_file(),
            "summary workbook missing: {}",
            summary_path.display()
        );
        Ok((summary_path, stderr))
    };

    // 第一轮：目标写入禁用，生成汇总并读取各汇总页的表头。
    let config_without_target = create_multi_rule_wide_config(root.path(), None, false)?;
    let (summary_path, _) = run_summary(&config_without_target)?;
    let summary_dump = read_workbook(&summary_path)?;
    let summary_headers = |sheet_name: &str| -> Vec<String> {
        let sheet = summary_dump
            .sheets
            .iter()
            .find(|sheet| sheet.name == sheet_name)
            .expect("summary sheet for rule");
        let max_col = sheet
            .values
            .keys()
            .filter_map(|address| {
                let prefix: String = address
                    .chars()
                    .take_while(|character| character.is_ascii_alphabetic())
                    .collect();
                (prefix.is_empty() != true).then_some(
                    prefix
                        .bytes()
                        .fold(0u32, |acc, byte| acc * 26 + u32::from(byte - b'A' + 1)),
                )
            })
            .max()
            .unwrap_or(0);
        (0..max_col)
            .map(|index| {
                let mut letters = String::new();
                let mut value = index;
                loop {
                    letters.insert(0, (b'A' + (value % 26) as u8) as char);
                    if value < 26 {
                        break;
                    }
                    value = value / 26 - 1;
                }
                sheet
                    .values
                    .get(&format!("{letters}1"))
                    .map(|value| {
                        value
                            .get("value")
                            .and_then(serde_json::Value::as_str)
                            .unwrap_or_default()
                            .to_owned()
                    })
                    .unwrap_or_default()
            })
            .collect()
    };
    let headers_jia = summary_headers("甲批");
    let headers_yi = summary_headers("乙批");
    anyhow::ensure!(!headers_jia.is_empty(), "summary headers must be readable");

    // 目标工作簿：两表表头与汇总一致（非空白→追加模式），一表表头错误。
    let target = root.path().join("batched-target.xlsx");
    {
        let mut workbook = rust_xlsxwriter::Workbook::new();
        let write_header_row =
            |sheet: &mut rust_xlsxwriter::Worksheet, headers: &[String]| -> Result<()> {
                for (index, header) in headers.iter().enumerate() {
                    sheet.write_string(0, index as u16, header)?;
                }
                Ok(())
            };
        let sheet_jia = workbook.add_worksheet();
        sheet_jia.set_name("二批房地产")?;
        write_header_row(sheet_jia, &headers_jia)?;
        let sheet_yi = workbook.add_worksheet();
        sheet_yi.set_name("二批大中小")?;
        write_header_row(sheet_yi, &headers_yi)?;
        let sheet_bad = workbook.add_worksheet();
        sheet_bad.set_name("坏表头表")?;
        sheet_bad.write_string(0, 0, "列1")?;
        sheet_bad.write_string(0, 1, "列2")?;
        let unrelated = workbook.add_worksheet();
        unrelated.set_name("其他表")?;
        unrelated.write_formula(0, 0, rust_xlsxwriter::Formula::new("=1+1").set_result("2"))?;
        workbook.save(&target)?;
    }
    let bad_sheet_before = {
        let dump = read_workbook(&target)?;
        dump.sheets
            .iter()
            .find(|sheet| sheet.name == "坏表头表")
            .expect("bad-header sheet")
            .values
            .clone()
    };

    // 第二轮：目标写入启用；三条规则指向同一目标工作簿。
    let config_with_target = create_multi_rule_wide_config(root.path(), Some(&target), true)?;
    let (_, stderr) = run_summary(&config_with_target)?;
    assert!(
        stderr.matches("实际追加到目标").count() == 2,
        "exactly two sheets append data: {stderr}"
    );
    assert!(
        stderr.contains("目标表缺少固定前缀列"),
        "loose mode must reject sheets missing the required prefix columns: {stderr}"
    );
    assert!(
        !stderr.contains("表头列数不同"),
        "loose mode must not use the strict column-count gate: {stderr}"
    );

    // 回读：两个一致表各追加汇总数据行；坏表头表未被改动；源文件未变。
    let dump = read_workbook(&target)?;
    let appended_sheet = |sheet_name: &str| -> &excel_reader::SheetDump {
        dump.sheets
            .iter()
            .find(|sheet| sheet.name == sheet_name)
            .expect("target sheet")
    };
    let jia = appended_sheet("二批房地产");
    let yi = appended_sheet("二批大中小");
    assert!(
        jia.values.contains_key("A2"),
        "甲批 must append its data row after the target header"
    );
    assert!(
        yi.values.contains_key("A2"),
        "乙批 must append its data row"
    );
    let bad_after = appended_sheet("坏表头表").values.clone();
    assert_eq!(
        bad_after, bad_sheet_before,
        "rejected sheet must be untouched"
    );
    assert_eq!(
        appended_sheet("其他表")
            .formulas
            .get("A1")
            .map(String::as_str),
        Some("1+1"),
        "a cached formula on a sheet outside the plan must retain its formula text"
    );
    assert_eq!(
        fs::read(&source)?,
        source_before,
        "source must stay read-only"
    );
    Ok(())
}

/// 宽松模式语义验证（对齐旧工具 wide_397_398 的 allow_extend 行为）：
/// 目标表列顺序与汇总不同 → 按列名落位；汇总有目标没有的列 → 扩展到
/// 目标末尾（表头+数据）；目标独有的列 → 保留不动。
#[test]
#[ignore = "requires an isolated openpyxl test runtime; run with --ignored"]
fn wide_summary_loose_mode_maps_by_header_and_extends_new_columns() -> Result<()> {
    let root = TestDirectory::new()?;
    let source = root.path().join("sample wide.xlsx");
    {
        let mut workbook = rust_xlsxwriter::Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("Report1")?;
        sheet.write_string(0, 0, "报表")?;
        sheet.merge_range(1, 0, 1, 1, "集团A", &rust_xlsxwriter::Format::new())?;
        sheet.write_string(2, 0, "地区")?;
        sheet.merge_range(2, 1, 2, 2, "存款", &rust_xlsxwriter::Format::new())?;
        sheet.write_string(2, 3, "贷款")?;
        sheet.write_string(3, 0, "名称")?;
        sheet.write_string(3, 1, "余额")?;
        sheet.write_string(3, 2, "余额")?;
        sheet.write_string(3, 3, "本息")?;
        sheet.write_string(4, 0, "宽松组织")?;
        sheet.write_number(4, 1, 5.0)?;
        sheet.write_number(4, 2, 6.0)?;
        sheet.write_number(4, 3, 7.0)?;
        workbook.save(&source)?;
    }

    let config = create_multi_rule_wide_config_single(root.path(), None)?;
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("wide-summary")
        .arg("--config")
        .arg(&config)
        .arg("--log-view")
        .arg("developer")
        .arg(&source)
        .output()
        .context("run wide-summary CLI (pass 1)")?;
    anyhow::ensure!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout).into_owned();
    let report: Value = serde_json::from_str(stdout.trim())?;
    let summary_path = PathBuf::from(report["output"].as_str().context("summary path missing")?);
    let summary_dump = read_workbook(&summary_path)?;
    let summary_sheet = summary_dump
        .sheets
        .iter()
        .find(|sheet| sheet.name == "甲批")
        .context("summary sheet 甲批 missing")?;
    let summary_headers: Vec<(u32, String)> = (1..=9)
        .map(|column| (column, wide_test_cell(&summary_sheet, column, 1)))
        .collect();

    // 目标表：汇总列的乱序版本，并追加一个目标独有列。
    let target = root.path().join("loose-target.xlsx");
    let mut reordered: Vec<String> = Vec::new();
    for (column, header) in &summary_headers {
        let swap = match column {
            1 => Some(2),
            2 => Some(1),
            3 => Some(5),
            5 => Some(3),
            _ => None,
        };
        reordered.push(
            summary_headers[swap.unwrap_or(*column as usize) - 1]
                .1
                .clone(),
        );
    }
    reordered.push("目标独有列".to_owned());
    let reordered_headers: Vec<String> = reordered.clone();
    {
        let mut workbook = rust_xlsxwriter::Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("二批宽松")?;
        for (index, header) in reordered.iter().enumerate() {
            sheet.write_string(0, index as u16, header)?;
        }
        // 目标独有列的既有数据（宽松模式必须保留）。
        let extra_col = reordered.len() as u32;
        sheet.write_string(1, (extra_col - 1) as u16, "既有数据")?;
        workbook.save(&target)?;
    }

    let config_with_target =
        create_multi_rule_wide_config_single_with_mode(root.path(), Some(&target), "宽松")?;
    let output = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("wide-summary")
        .arg("--config")
        .arg(&config_with_target)
        .arg("--log-view")
        .arg("developer")
        .env(
            "PYTOOLS_OPENPYXL_PYTHON",
            std::env::var_os("RUST_WORKSPACE_OPENPYXL_PYTHON")
                .context("isolated runtime required")?,
        )
        .env(
            "PYTOOLS_OPENPYXL_WORKER",
            Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../crates/excel-editor/python/openpyxl_worker.py"),
        )
        .arg(&source)
        .output()
        .context("run wide-summary CLI (pass 2)")?;
    anyhow::ensure!(output.status.success());
    let stderr = String::from_utf8_lossy(&output.stderr).into_owned();
    assert!(
        stderr.contains("实际追加到目标"),
        "loose mode must append: {stderr}"
    );

    let dump = read_workbook(&target)?;
    let target_sheet = dump
        .sheets
        .iter()
        .find(|sheet| sheet.name == "二批宽松")
        .context("target sheet missing")?;
    // 按列名验证：汇总“工作簿名”的值应落在目标的“工作簿名”列。
    let target_col_of = |header: &str| -> Option<u32> {
        reordered_headers
            .iter()
            .position(|header_text| header_text == header)
            .map(|index| index as u32 + 1)
    };
    let workbook_col = target_col_of("工作簿名").context("工作簿名 column missing")?;
    // 目标的“既有数据”占 J2（末行=2），宽松追加从下一行（第 3 行）开始。
    let workbook_address = format!("{}3", column_letters_for_test(workbook_col));
    let workbook_value = target_sheet
        .values
        .get(&workbook_address)
        .and_then(|value| value.get("value"))
        .and_then(serde_json::Value::as_str)
        .unwrap_or_default();
    assert_eq!(
        workbook_value, "sample wide.xlsx",
        "工作簿名 must be mapped by header name at {workbook_address}, got {workbook_value:?}"
    );
    // 其余映射列抽查：工作表名(A3)=Report1、行头路径(C3)=宽松组织、
    // 行序号(F3)=5——全部按键名落位而非位置。
    let sheet_name_address = format!(
        "{}3",
        column_letters_for_test(target_col_of("工作表名").context("工作表名 missing")?)
    );
    assert_eq!(
        target_sheet
            .values
            .get(&sheet_name_address)
            .and_then(|value| value.get("value"))
            .and_then(serde_json::Value::as_str),
        Some("Report1"),
        "工作表名 must be mapped by header name"
    );
    // 目标独有列的既有表头保留。
    let extra_col = target_col_of("目标独有列").context("目标独有列 missing")?;
    let extra_address = format!("{}1", column_letters_for_test(extra_col));
    assert_eq!(
        target_sheet
            .values
            .get(&extra_address)
            .and_then(|value| value.get("value"))
            .and_then(serde_json::Value::as_str),
        Some("目标独有列"),
        "target-only header must stay"
    );
    Ok(())
}

fn wide_test_cell(sheet: &excel_reader::SheetDump, column: u32, row: u32) -> String {
    let address = format!("{}{}", column_letters_for_test(column), row);
    sheet
        .values
        .get(&address)
        .and_then(|value| value.get("value"))
        .and_then(serde_json::Value::as_str)
        .unwrap_or_default()
        .to_owned()
}

fn column_letters_for_test(column: u32) -> String {
    let mut letters = String::new();
    let mut value = column;
    while value > 0 {
        let remainder = ((value - 1) % 26) as u8;
        letters.insert(0, (b'A' + remainder) as char);
        value = (value - 1) / 26;
    }
    letters
}

/// 单规则 1-1 配置（宽松模式验证用），可指定目标与匹配模式。
fn create_multi_rule_wide_config_single(root: &Path, target: Option<&Path>) -> Result<PathBuf> {
    create_multi_rule_wide_config_single_with_mode(root, target, "")
}

fn create_multi_rule_wide_config_single_with_mode(
    root: &Path,
    target: Option<&Path>,
    header_match: &str,
) -> Result<PathBuf> {
    use rust_xlsxwriter::Workbook;
    let config = root.join("app").join("config").join("config.xlsx");
    fs::create_dir_all(config.parent().context("config parent missing")?)?;
    let app = root.join("app");
    fs::create_dir_all(app.join("input"))?;
    fs::create_dir_all(app.join("output"))?;
    fs::create_dir_all(app.join("logs"))?;
    let mut workbook = Workbook::new();
    {
        let global = workbook.add_worksheet();
        global.set_name("全局配置")?;
        let settings = [
            ("输入目录", app.join("input").to_string_lossy().into_owned()),
            (
                "输出目录",
                app.join("output").to_string_lossy().into_owned(),
            ),
            ("日志目录", app.join("logs").to_string_lossy().into_owned()),
            ("错误策略", "continue".to_owned()),
            ("时序规则命中策略", "all_match".to_owned()),
        ];
        for (index, (key, value)) in settings.iter().enumerate() {
            global.write_string((index + 1) as u32, 0, *key)?;
            global.write_string((index + 1) as u32, 1, value)?;
        }
    }
    {
        let timeline = workbook.add_worksheet();
        timeline.set_name("时序提取规则")?;
        let headers = [
            "是否启用",
            "规则名称",
            "工作簿关键字",
            "工作表关键字",
            "行头列",
            "列表头行",
            "必含列头",
            "必含行头",
            "数据起始行",
            "数据结束行",
            "数据起始列",
            "数据结束列",
            "跳过关键字",
            "目标工作簿路径",
            "目标工作表",
            "启用目标写入",
            "set区域",
            "目标去重列",
            "目标表头匹配",
            "是否输出行序号",
        ];
        for (column, header) in headers.iter().enumerate() {
            timeline.write_string(0, column as u16, *header)?;
        }
        let target_workbook = target
            .map(|path| path.to_string_lossy().into_owned())
            .unwrap_or_default();
        let enabled_value = if target.is_some() { "是" } else { "否" };
        let values = [
            "是",
            "甲批",
            "sample",
            "Report1",
            "A",
            "5",
            "",
            "",
            "5",
            "",
            "B",
            "D",
            "",
            target_workbook.as_str(),
            "二批宽松",
            enabled_value,
            "集团@B2",
            "",
            header_match,
            "是",
        ];
        for (column, value) in values.iter().enumerate() {
            timeline.write_string(1, column as u16, *value)?;
        }
    }
    workbook.save(&config)?;
    Ok(config)
}

/// 多规则 1-1 配置：三条规则共享同一目标工作簿（可选启用目标写入）。
fn create_multi_rule_wide_config(
    root: &Path,
    target: Option<&Path>,
    target_enabled: bool,
) -> Result<PathBuf> {
    use rust_xlsxwriter::Workbook;
    let config = root.join("app").join("config").join("config.xlsx");
    fs::create_dir_all(config.parent().context("config parent missing")?)?;
    let app = root.join("app");
    fs::create_dir_all(app.join("input"))?;
    fs::create_dir_all(app.join("output"))?;
    fs::create_dir_all(app.join("logs"))?;
    let mut workbook = Workbook::new();
    {
        let global = workbook.add_worksheet();
        global.set_name("全局配置")?;
        let settings = [
            ("输入目录", app.join("input").to_string_lossy().into_owned()),
            (
                "输出目录",
                app.join("output").to_string_lossy().into_owned(),
            ),
            ("日志目录", app.join("logs").to_string_lossy().into_owned()),
            ("错误策略", "continue".to_owned()),
            ("时序规则命中策略", "all_match".to_owned()),
        ];
        for (index, (key, value)) in settings.iter().enumerate() {
            global.write_string((index + 1) as u32, 0, *key)?;
            global.write_string((index + 1) as u32, 1, value)?;
        }
    }
    {
        let timeline = workbook.add_worksheet();
        timeline.set_name("时序提取规则")?;
        let headers = [
            "是否启用",
            "规则名称",
            "工作簿关键字",
            "工作表关键字",
            "行头列",
            "列表头行",
            "必含列头",
            "必含行头",
            "数据起始行",
            "数据结束行",
            "数据起始列",
            "数据结束列",
            "跳过关键字",
            "目标工作簿路径",
            "目标工作表",
            "启用目标写入",
            "set区域",
            "目标去重列",
            "是否输出行序号",
        ];
        for (column, header) in headers.iter().enumerate() {
            timeline.write_string(0, column as u16, *header)?;
        }
        let target_workbook = target
            .map(|path| path.to_string_lossy().into_owned())
            .unwrap_or_default();
        let enabled_value = if target_enabled { "是" } else { "否" };
        let rules = [
            ("甲批", "Report1", "二批房地产"),
            ("乙批", "Report2", "二批大中小"),
            ("丙批", "Report3", "坏表头表"),
        ];
        for (row, (name, sheet_keyword, target_sheet)) in rules.iter().enumerate() {
            let values = [
                "是",
                name,
                "sample",
                sheet_keyword,
                "A",
                "5",
                "",
                "",
                "5",
                "",
                "B",
                "D",
                "",
                target_workbook.as_str(),
                target_sheet,
                enabled_value,
                "集团@B2",
                "",
                "是",
            ];
            for (column, value) in values.iter().enumerate() {
                timeline.write_string((row + 1) as u32, column as u16, *value)?;
            }
        }
    }
    workbook.save(&config)?;
    Ok(config)
}
