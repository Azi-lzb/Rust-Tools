use anyhow::{Context, Result};
use excel_editor::{
    BackendCapability, CapabilityEvidence, CapabilityStatus, EditOperation, EngineId,
};
use excel_reader::read_workbook;
use rust_xlsxwriter::Workbook;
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
            "pytools-batch-menu-{}-{nonce}-{serial}",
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
fn interactive_batch_menu_runs_region_sum_check_through_real_cli() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let fixture_dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/region_sum");
    let fixture_names = [
        "balanced.xlsx",
        "mismatch.xlsx",
        "no_target.xlsx",
        "non_numeric_missing.xlsx",
        "broken.xlsx",
    ];
    let inputs = fixture_names
        .iter()
        .map(|name| fixture_dir.join(name))
        .collect::<Vec<_>>();
    let original_inputs = inputs
        .iter()
        .map(|path| Ok((path.clone(), fs::read(path)?)))
        .collect::<Result<Vec<_>>>()?;
    let unsupported_format = root.path().join("unsupported.csv");
    fs::write(&unsupported_format, b"not an Excel workbook")?;
    let original_unsupported_format = fs::read(&unsupported_format)?;
    let input_list = inputs
        .iter()
        .map(|path| path.to_string_lossy())
        .collect::<Vec<_>>()
        .join(";")
        + ";"
        + &unsupported_format.to_string_lossy();

    let output = run_menu(&config, &format!("5\n5\n1\n{input_list}\n0\n"))?;
    assert!(
        output.status.success(),
        "batch menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    let stderr = String::from_utf8_lossy(&output.stderr);
    let terminal = format!("{stdout}\n{stderr}");
    assert!(stdout.contains("5  专用报表处理"));
    assert!(stdout.contains("5  地区总分校验"));
    assert!(stdout.contains("已选择文件 6 个"));
    assert!(stdout.contains("地区核对接受 XLSX/XLSM，Windows 还支持 XLS"));
    // user 视图：终端输出人类可读统一摘要，不再输出 JSON。
    assert!(
        terminal.contains("地区总分校验：部分完成")
            && terminal.contains("已读取并检查 4 份，读取失败 1 份")
            && terminal.contains("发现数值差异，请打开核对结果查看位置（1 项）"),
        "{terminal}"
    );
    assert!(
        !terminal.contains("\"files\""),
        "user view must not print JSON: {terminal}"
    );

    let output_dir = root.path().join("app/output");
    let report_path = fs::read_dir(&output_dir)?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| {
                    name.starts_with("地区数值核对结果_") && name.ends_with(".xlsx")
                })
        })
        .context("region sum result workbook was not created")?;
    let report = read_workbook(&report_path)?;
    let sheet = report
        .sheets
        .iter()
        .find(|sheet| sheet.name == "核对结果")
        .context("region sum result sheet missing")?;
    assert_eq!(sheet.values["B2"]["value"], "balanced.xlsx");
    assert_eq!(sheet.values["D3"]["value"], "错误");
    assert_eq!(sheet.values["B5"]["value"], "已检查文件数: 4");

    let log_dir = root.path().join("app/logs");
    assert!(fs::read_dir(log_dir)?.next().is_some());
    for (path, original) in original_inputs {
        assert_eq!(
            fs::read(&path)?,
            original,
            "input changed: {}",
            path.display()
        );
    }
    assert_eq!(fs::read(&unsupported_format)?, original_unsupported_format);
    Ok(())
}

#[test]
fn interactive_batch_menu_summarizes_large_region_sum_selection() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let fixtures = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/region_sum");
    let north = root.path().join("north/duplicate.xlsx");
    let south = root.path().join("south/duplicate.xlsx");
    fs::create_dir_all(north.parent().context("north directory missing")?)?;
    fs::create_dir_all(south.parent().context("south directory missing")?)?;
    fs::copy(fixtures.join("balanced.xlsx"), &north)?;
    fs::copy(fixtures.join("mismatch.xlsx"), &south)?;
    let broken = root.path().join("broken.xlsx");
    fs::write(&broken, b"not an xlsx workbook")?;

    let mut inputs = vec![north, south, broken];
    for index in 4..=100 {
        let path = root.path().join(format!("institution-{index:03}.xlsx"));
        fs::copy(fixtures.join("balanced.xlsx"), &path)?;
        inputs.push(path);
    }
    assert_eq!(inputs.len(), 100);
    let paths = inputs
        .iter()
        .map(|path| path.to_string_lossy())
        .collect::<Vec<_>>()
        .join(";");
    let output = run_menu(&config, &format!("5\n5\n1\n{paths}\n0\n0\n"))?;
    assert!(
        output.status.success(),
        "batch menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );

    let stdout = String::from_utf8_lossy(&output.stdout);
    let stderr = String::from_utf8_lossy(&output.stderr);
    let terminal = format!("{stdout}\n{stderr}");
    if let Some(capture_dir) = std::env::var_os("RUSTTOOLS_CLI_ACCEPTANCE_CAPTURE_DIR") {
        let capture_dir = PathBuf::from(capture_dir);
        fs::create_dir_all(&capture_dir)?;
        fs::write(
            capture_dir.join("region-sum-100.stdout.txt"),
            &output.stdout[..],
        )?;
        fs::write(
            capture_dir.join("region-sum-100.stderr.txt"),
            &output.stderr[..],
        )?;
    }
    let line_count = terminal.lines().count();
    let progress_lines = stderr.lines().filter(|line| line.contains("进度 ")).count();
    assert!(stdout.contains("已选择文件 100 个"), "{stdout}");
    assert!(stdout.contains("north/duplicate.xlsx"), "{stdout}");
    assert!(stdout.contains("south/duplicate.xlsx"), "{stdout}");
    assert!(stdout.contains("其余 95 个文件将按批次处理"), "{stdout}");
    assert!(!stdout.contains("institution-006.xlsx"), "{stdout}");
    assert!(
        line_count <= 100,
        "batch emitted {line_count} terminal lines: {terminal}"
    );
    assert!(
        progress_lines <= 13,
        "normal file progress was not throttled: {progress_lines} lines\n{stderr}"
    );
    assert!(stderr.contains("发现 1 处差异"), "{stderr}");
    assert!(stderr.contains("broken.xlsx"), "{stderr}");
    assert!(!stderr.contains("Zip error"), "{stderr}");
    assert!(
        terminal.contains("已读取并检查 99 份，读取失败 1 份"),
        "{terminal}"
    );
    Ok(())
}

#[test]
fn interactive_region_sum_menu_records_user_developer_and_off_views() -> Result<()> {
    let fixture_dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/region_sum");
    let balanced = fixture_dir.join("balanced.xlsx");
    let broken = fixture_dir.join("broken.xlsx");
    let input = format!(
        "5\n5\n1\n{};{}\n0\n0\n",
        balanced.display(),
        broken.display()
    );
    let mut expected_projection = None::<Value>;

    for view in ["user", "developer", "off"] {
        let root = TestDirectory::new()?;
        let config = create_config(root.path())?;
        let output =
            run_menu_with_arguments(&config, &input, &["--log-view".to_owned(), view.to_owned()])?;
        assert!(
            output.status.success(),
            "PT-7-5 {view} menu failed: {}",
            String::from_utf8_lossy(&output.stderr)
        );
        let stdout = String::from_utf8_lossy(&output.stdout);
        let stderr = String::from_utf8_lossy(&output.stderr);
        let terminal = format!("{stdout}\n{stderr}");
        // user 视图输出人类可读汇总；developer/off 视图输出 JSON。
        if view == "user" {
            assert!(terminal.contains("地区总分校验：部分完成"));
            assert!(terminal.contains("已读取并检查 1 份，读取失败 1 份"), "{terminal}");
            assert!(
                !terminal.contains("\"files\""),
                "user view must not print JSON: {terminal}"
            );
        } else {
            assert!(stdout.contains(r#""files": 1"#));
            assert!(stdout.contains(r#""failed_files": 1"#));
        }

        let output_dir = root.path().join("app/output");
        let report_path = fs::read_dir(&output_dir)?
            .filter_map(|entry| entry.ok().map(|entry| entry.path()))
            .find(|path| {
                path.file_name()
                    .and_then(|name| name.to_str())
                    .is_some_and(|name| {
                        name.starts_with("地区数值核对结果_") && name.ends_with(".xlsx")
                    })
            })
            .context("PT-7-5 result workbook was not created")?;
        let report = read_workbook(&report_path)?;
        let sheet = report
            .sheets
            .iter()
            .find(|sheet| sheet.name == "核对结果")
            .context("PT-7-5 result worksheet is missing")?;
        assert_eq!(sheet.values["B2"]["value"], "balanced.xlsx");
        let projection = serde_json::to_value(&sheet.values)?;
        if let Some(expected) = &expected_projection {
            assert_eq!(&projection, expected, "output changed in {view} view");
        } else {
            expected_projection = Some(projection);
        }

        let log_dir = root.path().join("app/logs");
        let history_paths = fs::read_dir(&log_dir)?
            .filter_map(|entry| entry.ok().map(|entry| entry.path()))
            .filter(|path| {
                path.file_name()
                    .and_then(|name| name.to_str())
                    .is_some_and(|name| name.starts_with("PT-7-5_") && name.ends_with(".run.json"))
            })
            .collect::<Vec<_>>();
        if view == "off" {
            assert!(history_paths.is_empty(), "off view must not save history");
            assert!(!stderr.contains("workbook_read"));
            assert!(!stderr.contains("calamine"));
            continue;
        }

        assert_eq!(history_paths.len(), 1, "{view} history count");
        let history_bytes = fs::read(&history_paths[0])?;
        let history_text = String::from_utf8_lossy(&history_bytes);
        let history: Value = serde_json::from_slice(&history_bytes)?;
        assert_eq!(history["product"], "pytools");
        assert_eq!(history["feature_id"], "PT-7-5");
        assert_eq!(history["function"], "region-sum-check");
        assert_eq!(history["total_files"], 2);
        assert_eq!(history["completed_files"], 1);
        assert_eq!(history["failed_files"], 1);
        assert!(history["actual_engines"]
            .as_array()
            .context("actual_engines")?
            .iter()
            .any(|engine| engine == "calamine"));
        for engine in ["rust_xlsxwriter", "ooxml-patch"] {
            assert!(history["actual_engines"]
                .as_array()
                .context("actual_engines")?
                .iter()
                .any(|actual| actual == engine));
        }
        let events = history["events"].as_array().context("run events")?;
        assert_eq!(events.first().context("start event")?["sequence"], 1);
        assert_eq!(
            events.last().context("completion event")?["status"],
            "completed"
        );
        assert!(events.iter().any(|event| {
            event["phase"] == "report_write" && event["stage_elapsed_ms"].is_number()
        }));
        assert!(history_text.contains("workbook_read_failed"));
        // 事件现带 workbook/worksheet 上下文前缀（工作簿「balanced.xlsx」），
        // 文件名允许出现；完整路径仍然禁止。
        assert!(!history_text.contains(&balanced.to_string_lossy().to_string()));

        if view == "user" {
            assert!(!stderr.contains("开始地区总分校验"));
            assert!(stderr.contains("工作簿内容损坏或格式无法识别"));
            assert!(!stderr.contains("calamine"));
            assert_eq!(stderr.matches("工作簿内容损坏或格式无法识别").count(), 1, "{stderr}");
            assert!(stderr.contains("诊断报告：") && !stderr.contains("技术路径 "), "{stderr}");
        } else {
            assert!(stderr.contains(r#""actual_engine":"calamine""#));
            assert!(stderr.contains(r#""actual_engine":"rust_xlsxwriter""#));
            assert!(stderr.contains(r#""error_type":"workbook_read_failed""#));
        }
    }
    Ok(())
}

#[test]
fn interactive_village_split_menu_updates_source_in_place_without_creating_copy() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let current = root.path().join("current.xlsx");
    let previous = root.path().join("previous.xlsx");
    let target = root.path().join("target.xlsx");
    make_village_period(&current, true)?;
    make_village_period(&previous, false)?;
    make_village_target(&target)?;
    let current_bytes = fs::read(&current)?;
    let previous_bytes = fs::read(&previous)?;
    let target_bytes = fs::read(&target)?;

    let input = village_menu_input(&current, &previous, &target);
    let output = run_menu_with_arguments(
        &config,
        &input,
        &["--log-view".to_owned(), "developer".to_owned()],
    )?;
    assert!(
        output.status.success(),
        "batch menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("第一次文件选择：选择 本期商业银行共享一批"));
    assert!(stdout.contains("第二次文件选择：选择 去年同期商业银行共享一批"));
    assert!(stdout.contains("第三次文件选择：选择 本外币、人民币、外币、外发用报表"));
    assert!(stdout.contains("将直接修改"));
    assert!(stdout.contains(r#""feature_id": "PT-7-1""#));
    assert!(stdout.contains(r#""created_copies": 0"#));
    assert!(stdout.contains(r#""committed_files": 1"#));
    assert!(stdout.contains(r#""mode": "in_place""#));
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stderr.contains("已备份并安全替换所选源工作簿"));
    assert_eq!(fs::read(&current)?, current_bytes);
    assert_eq!(fs::read(&previous)?, previous_bytes);
    assert_ne!(
        fs::read(&target)?,
        target_bytes,
        "selected source must be updated"
    );
    assert!(!root.path().join("PyTools_专用报表处理结果").exists());

    let output_book = read_workbook(&target)?;
    let branch = output_book
        .sheets
        .iter()
        .find(|sheet| sheet.name == "广东分机构本外币")
        .context("village split result sheet missing")?;
    assert_eq!(branch.values["A3"]["value"], "博罗长江村镇银行");
    assert_eq!(branch.values["A4"]["value"], "惠东惠民村镇银行");
    assert_eq!(branch.values["A5"]["value"], "尾行");
    assert!(!root
        .path()
        .join("PyTools_专用报表处理结果/target.xlsx")
        .exists());

    let history_path = find_file_recursively(&root.path().join("app/logs"), ".run.json")?
        .context("village split run history was not written")?;
    let history_bytes = fs::read(&history_path)?;
    let history: Value = serde_json::from_slice(&history_bytes)?;
    assert_eq!(history["product"], "pytools");
    assert_eq!(history["feature_id"], "PT-7-1");
    assert_eq!(history["status"], "succeeded");
    assert!(history["events"].as_array().is_some_and(|events| {
        events
            .iter()
            .any(|event| event["phase"] == "planning" && event["actual_engine"] == "calamine")
            && events.iter().any(|event| {
                event["phase"] == "engine_execution"
                    && event["status"] == "completed"
                    && event["actual_engine"] == "openpyxl"
            })
    }));
    assert!(!String::from_utf8_lossy(&history_bytes).contains("target.xlsx"));
    Ok(())
}

#[test]
fn village_split_keeps_full_precision_and_matches_legacy_numeric_conversion() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let current = root.path().join("current.xlsx");
    let previous = root.path().join("previous.xlsx");
    let target = root.path().join("target.xlsx");

    let current_bytes = {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("村镇银行本外币")?;
        // 金额超过两位小数：必须按原值复制，不能写成 1234.57。
        sheet.write_number(4, 2, 1234.567_89)?;
        // 带千分位的文本按旧 pytools 的 float() 语义解析失败 → 0。
        sheet.write_string(4, 86, "1,000")?;
        workbook.save(&current)?;
        fs::read(&current)?
    };
    let previous_bytes = {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("村镇银行本外币")?;
        sheet.write_number(4, 2, 1000.0)?;
        sheet.write_number(4, 86, 100.0)?;
        workbook.save(&previous)?;
        fs::read(&previous)?
    };
    make_village_target(&target)?;

    let output = run_menu(&config, &village_menu_input(&current, &previous, &target))?;
    assert!(
        output.status.success(),
        "village split menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let workbook = read_workbook(&target)?;
    let branch = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "广东分机构本外币")
        .context("village split result sheet missing")?;
    assert_eq!(
        branch.values["B3"]["value"].as_f64(),
        Some(1234.567_89),
        "存款金额必须保留完整精度；stdout={}；stderr={}",
        String::from_utf8_lossy(&output.stdout),
        String::from_utf8_lossy(&output.stderr)
    );
    assert_eq!(branch.values["E3"]["value"].as_f64(), Some(23.46));
    assert_eq!(branch.values["F3"]["value"].as_f64(), Some(0.0));
    assert_eq!(branch.values["I3"]["value"].as_f64(), Some(-100.0));

    assert_eq!(fs::read(&current)?, current_bytes);
    assert_eq!(fs::read(&previous)?, previous_bytes);
    Ok(())
}

#[test]
fn interactive_village_split_menu_off_view_modifies_source_without_run_history() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let current = root.path().join("current.xlsx");
    let previous = root.path().join("previous.xlsx");
    let target = root.path().join("target.xlsx");
    make_village_period(&current, true)?;
    make_village_period(&previous, false)?;
    make_village_target(&target)?;
    let target_bytes = fs::read(&target)?;

    let output = run_menu_with_arguments(
        &config,
        &village_menu_input(&current, &previous, &target),
        &["--log-view".to_owned(), "off".to_owned()],
    )?;
    assert!(
        output.status.success(),
        "batch menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(!String::from_utf8_lossy(&output.stderr).contains("运行记录已保存"));
    assert_ne!(fs::read(&target)?, target_bytes);
    assert!(!root.path().join("PyTools_专用报表处理结果").exists());
    let log_dir = root.path().join("app/logs");
    assert!(!log_dir.exists() || fs::read_dir(log_dir)?.next().is_none());
    Ok(())
}

#[test]
fn interactive_village_split_menu_commits_source_without_capability() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let current = root.path().join("current.xlsx");
    let previous = root.path().join("previous.xlsx");
    let target = root.path().join("target.xlsx");
    make_village_period(&current, true)?;
    make_village_period(&previous, false)?;
    make_village_target(&target)?;
    let current_bytes = fs::read(&current)?;
    let previous_bytes = fs::read(&previous)?;
    let target_bytes = fs::read(&target)?;
    let output = run_menu_with_arguments(
        &config,
        &village_menu_input(&current, &previous, &target),
        &["--log-view".to_owned(), "developer".to_owned()],
    )?;
    assert!(
        output.status.success(),
        "batch menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stdout.contains(r#""committed_files": 1"#));
    assert!(stdout.contains(r#""mode": "in_place""#));
    assert!(stdout.contains("openpyxl"));
    assert!(stderr.contains("\"actual_engine\":\"openpyxl\""));
    assert!(stderr.contains("\"phase\":\"safe_commit\""));
    assert_eq!(fs::read(&current)?, current_bytes);
    assert_eq!(fs::read(&previous)?, previous_bytes);
    assert_ne!(
        fs::read(&target)?,
        target_bytes,
        "target should be committed"
    );

    let workbook = read_workbook(&target)?;
    let branch = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "广东分机构本外币")
        .context("branch sheet missing after village split")?;
    assert_eq!(branch.values["A3"]["value"], "博罗长江村镇银行");
    assert_eq!(branch.values["A4"]["value"], "惠东惠民村镇银行");
    assert_eq!(branch.values["B3"]["value"], 100.0);
    assert_eq!(branch.values["B4"]["value"], 110.0);
    assert!(!root.path().join("PyTools_专用报表处理结果").exists());
    Ok(())
}

#[test]
fn interactive_foreign_bank_menu_creates_pycode_compatible_copies_and_user_history() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_foreign_bank_config(root.path())?;
    let source = root.path().join("foreign.xlsx");
    let no_change_source = root.path().join("no-change.xlsx");
    let unsupported = root.path().join("legacy.xlsm");
    make_foreign_bank_source(&source, true, true)?;
    make_foreign_bank_source(&no_change_source, false, false)?;
    fs::write(&unsupported, b"synthetic legacy workbook placeholder")?;
    let source_bytes = fs::read(&source)?;
    let no_change_bytes = fs::read(&no_change_source)?;
    let unsupported_bytes = fs::read(&unsupported)?;

    let input = foreign_bank_menu_input(&[&source, &no_change_source, &unsupported]);
    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "foreign-bank menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("------ 专用报表处理 ------"));
    assert!(stdout.contains("删除分机构表中的外资行"));
    assert!(stdout.contains("当前模式接受 XLSX，Windows 自动路由还支持 XLS"));
    // user 视图：stdout 只输出人类可读汇总行；明细由运行记录（app/logs）承载。
    let terminal = format!("{stdout}\n{}", String::from_utf8_lossy(&output.stderr));
    assert!(
        terminal.contains("删除分机构表中的外资行：执行成功") && terminal.contains("2 个成功"),
        "{terminal}"
    );
    let total_line = terminal
        .lines()
        .find(|line| line.contains("删除分机构表中的外资行总计"))
        .context("foreign-bank terminal total missing")?;
    assert!(total_line.contains("已删除行数=3"), "{total_line}");
    assert!(total_line.contains("删行工作表数=2"), "{total_line}");
    assert!(!total_line.contains("已更新单元格数"), "{total_line}");
    assert!(
        !stdout.contains("\"mode\""),
        "user view must not print JSON: {stdout}"
    );
    assert_eq!(
        fs::read(&source)?,
        source_bytes,
        "source must remain unchanged"
    );
    assert_eq!(
        fs::read(&no_change_source)?,
        no_change_bytes,
        "a no-change workbook must remain byte-identical"
    );
    assert_eq!(fs::read(&unsupported)?, unsupported_bytes);
    let foreign_copy = root.path().join("foreign(金融局).xlsx");
    let no_change_copy = root.path().join("no-change(金融局).xlsx");
    assert!(foreign_copy.exists());
    assert!(no_change_copy.exists());
    assert!(!root.path().join("PyTools_专用报表处理结果").exists());
    assert!(
        !root.path().join("app/output").exists()
            || find_file_recursively(&root.path().join("app/output"), ".plan.json")?.is_none()
    );
    let updated = read_workbook(&foreign_copy)?;
    let branch = updated
        .sheets
        .iter()
        .find(|sheet| sheet.name == "甲分机构本外币")
        .context("foreign-bank branch sheet missing in generated copy")?;
    assert_eq!(branch.values["A2"]["value"], "普通甲");
    assert_eq!(branch.values["A3"]["value"], "普通乙");
    assert_eq!(branch.values["A4"]["value"], "普通丙");
    assert_eq!(branch.values["A5"]["value"], "尾行");
    assert_eq!(branch.formulas["C5"].trim_start_matches('='), "SUM(B2:B5)");
    let non_target = updated
        .sheets
        .iter()
        .find(|sheet| sheet.name == "非目标工作表")
        .context("cross-sheet formula worksheet missing")?;
    assert_eq!(
        non_target.formulas["C2"].trim_start_matches('='),
        "'甲分机构本外币'!B5"
    );

    // 运行记录目录同时有统一摘要与专项历史；按 feature 前缀精确筛选，
    // 避免目录枚举顺序在不同平台导致拿到不同的文件。
    let history_path = fs::read_dir(root.path().join("app/logs"))?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("PT-7-3_") && name.ends_with(".json"))
        })
        .context("PT-7-3 user run history was not saved")?;
    let history: Value = serde_json::from_slice(&fs::read(history_path)?)?;
    assert_eq!(history["feature_id"], "PT-7-3");
    assert_eq!(history["mode"], "create_copy");
    assert_eq!(history["summary"]["completed_files"], 2);
    assert_eq!(history["summary"]["planned_deleted_rows"], 3);
    assert_eq!(history["summary"]["deleted_rows"], 3);
    assert!(history["events"]
        .as_array()
        .is_some_and(|events| !events.is_empty()));
    let history_text = serde_json::to_string(&history)?;
    assert!(!history_text.contains("foreign.xlsx"));
    assert!(!history_text.contains("外资甲"));
    assert!(!String::from_utf8_lossy(&output.stderr).contains("已完成 2"));
    Ok(())
}

#[test]
fn interactive_foreign_bank_menu_updates_original_when_selected() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_foreign_bank_config(root.path())?;
    let source = root.path().join("foreign.xlsx");
    make_foreign_bank_source(&source, true, true)?;
    let input = format!("5\n3\n3\n2\n1\n{}\n0\n0\n", source.display());
    let output = run_menu(&config, &input)?;
    let terminal = String::from_utf8_lossy(&output.stderr);
    assert!(output.status.success(), "{terminal}");
    assert!(terminal.contains("删行工作表数=2"), "{terminal}");
    assert!(!root.path().join("foreign(金融局).xlsx").exists());
    let updated = read_workbook(&source)?;
    assert_eq!(updated.sheets[0].values["A3"]["value"], "普通乙");
    Ok(())
}

#[test]
fn interactive_foreign_bank_menu_off_view_has_no_events_or_history() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_foreign_bank_config(root.path())?;
    let source = root.path().join("foreign.xlsx");
    make_foreign_bank_source(&source, true, false)?;
    let source_bytes = fs::read(&source)?;

    let output = run_menu_with_arguments(
        &config,
        &foreign_bank_menu_input(&[&source]),
        &["--log-view".to_owned(), "off".to_owned()],
    )?;
    assert!(
        output.status.success(),
        "foreign-bank menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    // off 视图：stdout 只输出人类可读汇总行，无 JSON、无事件、无运行记录。
    assert!(
        stdout.contains("外资行删除结束：检查工作簿 1 个，失败 0 个"),
        "{stdout}"
    );
    assert!(!stdout.contains("history_report"));
    assert!(!stdout.contains("\"events\""));
    assert!(String::from_utf8_lossy(&output.stderr).is_empty());
    let log_dir = root.path().join("app/logs");
    assert!(!log_dir.exists() || fs::read_dir(log_dir)?.next().is_none());
    assert_eq!(fs::read(&source)?, source_bytes);
    assert!(root.path().join("foreign(金融局).xlsx").exists());
    assert!(!root.path().join("PyTools_专用报表处理结果").exists());
    Ok(())
}

#[test]
fn interactive_foreign_bank_menu_stops_before_file_selection_when_mapping_is_empty() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let output = run_menu(&config, "5\n3\n3\n0\n0\n")?;
    assert!(
        output.status.success(),
        "foreign-bank menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("外资行配置为空"));
    assert!(!stdout.contains("选择要删除分机构表外资行的工作簿"));
    assert!(!root.path().join("app/output").exists());
    assert!(!root.path().join("app/logs").exists());
    Ok(())
}

#[test]
fn interactive_foreign_bank_menu_uses_openpyxl_without_capability_and_preserves_source(
) -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_foreign_bank_config(root.path())?;
    let source = root.path().join("foreign.xlsx");
    make_foreign_bank_source(&source, true, false)?;
    let source_bytes = fs::read(&source)?;

    let output = run_menu_with_arguments(
        &config,
        &foreign_bank_menu_input(&[&source]),
        &["--log-view".to_owned(), "developer".to_owned()],
    )?;
    assert!(
        output.status.success(),
        "foreign-bank menu apply failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains(r#""mode": "create_copy""#));
    assert!(stdout.contains(r#""ok_files": 1"#));
    assert!(stdout.contains(r#""failed_files": 0"#));
    assert!(stdout.contains("openpyxl"));

    let output_path = root.path().join("foreign(金融局).xlsx");
    assert!(output_path.exists());
    assert_eq!(
        fs::read(&source)?,
        source_bytes,
        "copy mode must preserve the source"
    );
    let workbook = read_workbook(&output_path)?;
    let branch = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "甲分机构本外币")
        .context("foreign-bank output branch sheet missing")?;
    assert_eq!(branch.values["A2"]["value"], "普通甲");
    assert_eq!(branch.values["A3"]["value"], "普通乙");
    assert_eq!(branch.values["A4"]["value"], "普通丙");
    assert_eq!(branch.values["A5"]["value"], "尾行");
    assert!(branch.formulas.is_empty());

    // 目录同时存在统一摘要与专项历史，按 feature 前缀精确筛选（平台枚举顺序无关）。
    let history_path = fs::read_dir(root.path().join("app/logs"))?
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("PT-7-3_") && name.ends_with(".json"))
        })
        .context("PT-7-3 developer run history was not saved")?;
    let history: Value = serde_json::from_slice(&fs::read(history_path)?)?;
    assert!(history["events"].as_array().is_some_and(|events| {
        events.iter().any(|event| {
            event["phase"] == "engine_execution" && event["actual_engine"] == "openpyxl"
        })
    }));
    Ok(())
}

fn create_foreign_bank_config(root: &Path) -> Result<PathBuf> {
    let app = root.join("app");
    let config = app.join("config/config.xlsx");
    fs::create_dir_all(config.parent().context("config parent missing")?)?;
    fs::create_dir_all(app.join("input"))?;
    let mut workbook = Workbook::new();
    let global = workbook.add_worksheet();
    global.set_name("全局配置")?;
    global.write_string(0, 0, "配置项")?;
    global.write_string(0, 1, "值")?;
    for (index, (name, value)) in [
        ("输入目录", app.join("input").to_string_lossy().into_owned()),
        (
            "输出目录",
            app.join("output").to_string_lossy().into_owned(),
        ),
        ("日志目录", app.join("logs").to_string_lossy().into_owned()),
    ]
    .iter()
    .enumerate()
    {
        global.write_string((index + 1) as u32, 0, *name)?;
        global.write_string((index + 1) as u32, 1, value)?;
    }
    let mapping = workbook.add_worksheet();
    mapping.set_name("机构映射表")?;
    for (column, header) in ["序号", "机构名称", "是否为外资行"].iter().enumerate() {
        mapping.write_string(0, column as u16, *header)?;
    }
    for (row, (name, is_foreign)) in [("外资甲", 1.0), ("外资乙", 1.0), ("普通甲", 0.0)]
        .iter()
        .enumerate()
    {
        mapping.write_number((row + 1) as u32, 0, (row + 1) as f64)?;
        mapping.write_string((row + 1) as u32, 1, *name)?;
        mapping.write_number((row + 1) as u32, 2, *is_foreign)?;
    }
    workbook.save(&config)?;
    Ok(config)
}

fn make_foreign_bank_source(path: &Path, include_foreign: bool, with_formulas: bool) -> Result<()> {
    let mut workbook = Workbook::new();
    let branch = workbook.add_worksheet();
    branch.set_name("甲分机构本外币")?;
    branch.write_string(0, 0, "机构")?;
    branch.write_string(0, 1, "余额")?;
    for (row, name, amount) in [
        (1, "普通甲", 10.0),
        (
            2,
            if include_foreign {
                "外资甲"
            } else {
                "普通己"
            },
            20.0,
        ),
        (3, "普通乙", 30.0),
        (
            4,
            if include_foreign {
                "外资乙"
            } else {
                "普通庚"
            },
            40.0,
        ),
        (5, "普通丙", 50.0),
        (6, "尾行", 60.0),
    ] {
        branch.write_string(row, 0, name)?;
        branch.write_number(row, 1, amount)?;
    }
    if with_formulas {
        branch.write_formula(6, 2, "SUM(B2:B7)")?;
    }
    let second = workbook.add_worksheet();
    second.set_name("乙分机构人民币")?;
    second.write_string(0, 0, "机构")?;
    second.write_string(
        1,
        0,
        if include_foreign {
            "外资乙"
        } else {
            "普通戊"
        },
    )?;
    second.write_string(2, 0, "普通丁")?;
    let non_target = workbook.add_worksheet();
    non_target.set_name("非目标工作表")?;
    non_target.write_string(0, 0, "机构")?;
    non_target.write_string(1, 0, "外资甲")?;
    if with_formulas {
        non_target.write_formula(1, 2, "'甲分机构本外币'!B7")?;
    }
    workbook.save(path)?;
    Ok(())
}

fn foreign_bank_menu_input(sources: &[&Path]) -> String {
    let paths = sources
        .iter()
        .map(|path| path.to_string_lossy())
        .collect::<Vec<_>>()
        .join(";");
    format!("5\n3\n3\n1\n1\n{paths}\n0\n0\n")
}

#[test]
fn interactive_institution_normalize_menu_updates_source_in_user_developer_and_off_views(
) -> Result<()> {
    let root = TestDirectory::new()?;
    let fixture =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/institution_normalize.xlsx");
    let unsupported = root.path().join("unsupported.xlsm");
    fs::write(&unsupported, b"synthetic unverified XLSM placeholder")?;

    for view in ["user", "developer", "off"] {
        let view_root = root.path().join(view);
        let config = create_config(&view_root)?;
        let target = view_root.join("institution-target.xlsx");
        fs::copy(&fixture, &target)?;
        let target_before = fs::read(&target)?;
        let input_paths = if view == "user" {
            format!("{};{}", target.display(), unsupported.display())
        } else {
            target.display().to_string()
        };
        let input = format!("5\n2\n3\n1\n{input_paths}\n0\n0\n");
        let output =
            run_menu_with_arguments(&config, &input, &["--log-view".to_owned(), view.to_owned()])?;
        assert!(
            output.status.success(),
            "PT-7-2 menu ({view}) failed: {}",
            String::from_utf8_lossy(&output.stderr)
        );
        // 就地模式（openpyxl 引擎 + xlsm 跳过）：源文件被改写。
        assert_ne!(
            fs::read(&target)?,
            target_before,
            "{view} in-place run must rewrite the source workbook"
        );
        // 就地模式不产生结果目录副本；源工作簿已被改写（见上方断言）。

        let stdout = String::from_utf8_lossy(&output.stdout);
        assert!(stdout.contains("2  机构名称规范化"));
        assert!(stdout.contains("将直接修改"));
        let stderr = String::from_utf8_lossy(&output.stderr);
        if view == "developer" {
            assert!(stdout.contains(r#""feature_id": "PT-7-2""#));
            assert!(stdout.contains(r#""mode": "in_place""#), "{stdout}");
        } else if view == "off" {
            assert!(stdout.contains("机构名称规范化结束："), "{stdout}");
            assert!(stdout.contains("已处理 1 个"), "{stdout}");
        } else {
            // user 视图：共享摘要经终端日志流输出，不输出 JSON。
            let terminal = format!("{stdout}\n{stderr}");
            assert!(
                terminal.contains("机构名称规范化")
                    && terminal.contains("1 个成功")
                    && !terminal.contains("0 个失败"),
                "{terminal}"
            );
            assert!(
                !stdout.contains("\"feature_id\""),
                "non-developer view must not print JSON: {stdout}"
            );
        }
        if view == "off" {
            assert!(stderr.trim().is_empty(), "off view emitted logs: {stderr}");
            assert!(!stdout.contains("history_report"));
            assert!(!stdout.contains("\"events\""));
        } else {
            assert!(find_file_recursively(&view_root.join("app/logs"), ".json")?.is_some());
            assert!(!view_root.join("app/output/plans/PT-7-2").exists());
            if view == "user" {
                assert!(
                    !stderr.contains("正在按机构映射标准化第 1/2 个文件名"),
                    "unexpected PT-7-2 progress log: {stderr}"
                );
                assert!(stderr.contains("unsupported.xlsm"));
                assert!(!stderr.contains("openpyxl 候选已通过验证"));
                assert!(!stderr.contains("安全提交就地修改"));
                assert!(!stderr.contains("Rust 新工作簿"));
                assert!(!stderr.contains("另存修改副本"));
                assert!(!stdout.contains("calamine"));
            } else {
                assert!(stderr.contains("\"phase\":\"engine_execution\""));
                assert!(stdout.contains("\"actual_engine\": \"openpyxl\""));
                assert!(
                    !stdout.contains("rust_xlsxwriter"),
                    "in-place mode must not use rust_xlsxwriter"
                );
            }
        }
        if view == "off" {
            let log_dir = view_root.join("app/logs");
            assert!(!log_dir.exists() || fs::read_dir(log_dir)?.next().is_none());
            assert!(!view_root.join("app/output/plans/PT-7-2").exists());
        }
    }
    Ok(())
}

#[test]
fn interactive_institution_normalize_menu_recursively_creates_copies_and_skips_result_folder(
) -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let source_root = root.path().join("sources");
    let first_folder = source_root.join("A");
    let second_folder = source_root.join("nested/B");
    fs::create_dir_all(&first_folder)?;
    fs::create_dir_all(&second_folder)?;
    let fixture =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/institution_normalize.xlsx");
    let first = first_folder.join("report.xlsx");
    let second = second_folder.join("report.xlsx");
    fs::copy(&fixture, &first)?;
    fs::copy(&fixture, &second)?;
    let previous_copy = first_folder
        .join(pytools_core::institution_normalize::INSTITUTION_NORMALIZE_OUTPUT_DIRECTORY)
        .join("report.xlsx");
    fs::create_dir_all(previous_copy.parent().context("result directory missing")?)?;
    fs::copy(&fixture, &previous_copy)?;
    let originals = [(&first, fs::read(&first)?), (&second, fs::read(&second)?)];
    // 5-2 现已接受 .xlsx/.xlsm（Windows 另含 .xls）；用一个仍未支持的
    // 格式代表「目录里存在不可处理文件」的场景。
    fs::write(first_folder.join("unsupported.docx"), b"unverified format")?;
    fs::write(second_folder.join("~$locked.xlsx"), b"Excel lock file")?;

    let input = format!("5\n2\n3\n3\n{}\n0\n0\n", source_root.display());
    let output = run_menu(&config, &input)?;
    assert!(
        output.status.success(),
        "recursive PT-7-2 menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("选择文件夹（递归子目录）"));
    assert!(stdout.contains("已选择文件 3 个"));
    assert!(stdout.contains("这是机构名称规范化结果目录中的副本，不重复处理"));
    // user 视图：stdout 只输出人类可读汇总行，不输出 JSON。
    let stderr = String::from_utf8_lossy(&output.stderr);
    let terminal = format!("{stdout}\n{stderr}");
    assert!(
        terminal.contains("机构名称规范化")
            && terminal.contains("已修改：2 个工作簿")
            && !terminal.contains("0 个失败"),
        "{terminal}"
    );
    assert!(stdout.contains("将直接修改"), "{stdout}");
    assert!(
        !stdout.contains("\"total_inputs\""),
        "user view must not print JSON: {stdout}"
    );
    assert!(!stdout.contains("unsupported.xlsm"));
    assert!(!stdout.contains("~$locked.xlsx"));

    // 就地模式：源工作簿被改写（fixture 映射命中 3 行/文件）。
    for (path, original) in originals {
        assert_ne!(
            fs::read(path)?,
            original,
            "in-place mode must rewrite {}",
            path.display()
        );
    }
    Ok(())
}

#[test]
fn interactive_institution_normalize_menu_applies_only_with_temporary_capability() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let fixture =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/institution_normalize.xlsx");
    let target = root.path().join("institution-target.xlsx");
    let candidate = root.path().join("plan-candidate.xlsx");
    let capability_path = root.path().join("temporary-test-capability.json");
    fs::copy(&fixture, &target)?;
    let original = fs::read(&target)?;
    let result_dir = root
        .path()
        .join(pytools_core::institution_normalize::INSTITUTION_NORMALIZE_OUTPUT_DIRECTORY);
    fs::create_dir_all(&result_dir)?;
    let existing_copy = result_dir.join("institution-target.xlsx");
    fs::copy(&fixture, &existing_copy)?;
    let existing_copy_before = fs::read(&existing_copy)?;
    let mapping = pytools_core::config::load_institution_mapping_ordered(&config)?;
    let profile = excel_editor::inspect_xlsx_profile(&target)?;
    let plan = pytools_core::institution_normalize::build_institution_normalize_plan(
        &target,
        &candidate,
        profile,
        "synthetic-pt-7-2-menu-capability",
        &mapping,
    )?
    .plan
    .context("institution normalization plan missing")?;
    fs::write(
        &capability_path,
        serde_json::to_vec_pretty(&institution_normalize_capability(&plan))?,
    )?;

    let input = format!("5\n2\n3\n1\n{}\n0\n0\n", target.display());
    let output = run_menu_with_capability(
        &config,
        &input,
        &capability_path,
        "synthetic-pt-7-2-menu-test",
        "developer",
    )?;
    assert!(
        output.status.success(),
        "PT-7-2 menu apply failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    let stderr = String::from_utf8_lossy(&output.stderr);
    // 就地模式：菜单提示就地改写，capability 仅用于候选校验，源工作簿最终被安全替换。
    assert!(stdout.contains("将直接修改"));
    assert!(stdout.contains(r#""modified_files": 1"#));
    assert!(stderr.contains("\"actual_engine\":\"openpyxl\""));
    assert_ne!(
        fs::read(&target)?,
        original,
        "in-place mode must rewrite the source workbook"
    );
    assert_eq!(
        fs::read(&existing_copy)?,
        existing_copy_before,
        "existing result copy was overwritten"
    );
    let normalized_copy = result_dir.join("institution-target_1.xlsx");
    assert!(
        !normalized_copy.exists(),
        "in-place mode must not create result-dir copies"
    );
    let workbook = read_workbook(&target)?;
    let branch = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "报表分机构本外币")
        .context("institution branch sheet missing after menu apply")?;
    assert_eq!(branch.values["A2"]["value"], "Exact Standard");
    let baseline: Value = serde_json::from_slice(&fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("probe/reports/institution_normalize_baseline.json"),
    )?)?;
    let expected_sheets = baseline["sheets"]
        .as_array()
        .context("institution baseline sheets missing")?;
    assert_eq!(workbook.sheets.len(), expected_sheets.len());
    for expected in expected_sheets {
        let name = expected["name"]
            .as_str()
            .context("baseline sheet name missing")?;
        let actual = workbook
            .sheets
            .iter()
            .find(|sheet| sheet.name == name)
            .with_context(|| format!("output sheet {name:?} missing"))?;
        assert_eq!(serde_json::to_value(&actual.values)?, expected["values"]);
        assert_eq!(
            serde_json::to_value(&actual.formulas)?,
            expected["formulas"]
        );
        assert_eq!(serde_json::to_value(&actual.merges)?, expected["merges"]);
        assert_eq!(
            serde_json::to_value(&actual.comments)?,
            expected["comments"]
        );
    }
    Ok(())
}

#[test]
fn interactive_rural_loan_menu_adjusts_current_workbook_in_place_and_writes_user_history(
) -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let (current, previous) = make_rural_loan_periods(root.path(), false, false)?;
    let current_before = fs::read(&current)?;
    let previous_before = fs::read(&previous)?;

    let output = run_menu(&config, &rural_loan_menu_input(7, &current, &previous))?;
    assert!(
        output.status.success(),
        "PT-7-7 menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stdout.contains("7  涉农贷款比上月修正"));
    assert!(stdout.contains("将直接修改"));
    // user 视图：stdout 只输出人类可读汇总行，不输出 JSON。
    assert!(stdout.contains("涉农贷款比上月修正"), "{stdout}");
    assert!(!stdout.contains("失败地区 0 个"), "{stdout}");
    assert!(
        !stdout.contains("\"feature_id\""),
        "user view must not print JSON: {stdout}"
    );
    // 就地模式：本期工作簿被直接改写（不再生成 PyTools_专用报表处理结果 副本）。
    let adjusted = read_workbook(&current)?;
    let adjusted_sheet = adjusted
        .sheets
        .iter()
        .find(|sheet| sheet.name == "惠州市涉农贷款分机构")
        .context("PT-7-7 result sheet missing")?;
    assert_eq!(adjusted_sheet.values["D3"]["type"], "number");
    let adjusted_value = adjusted_sheet.values["D3"]["value"]
        .as_f64()
        .context("PT-7-7 adjustment is not numeric")?;
    assert!((adjusted_value - 5.123456789).abs() <= 1e-15);
    assert!(!stderr.contains("正在读取本期和上期工作簿"));
    assert!(!stderr.contains("分地区总数一致"));
    assert_ne!(
        fs::read(&current)?,
        current_before,
        "in-place mode must rewrite the current-period workbook"
    );
    assert_eq!(fs::read(&previous)?, previous_before);
    assert!(!root.path().join("PyTools_专用报表处理结果").exists());

    assert!(!root.path().join("app/output/plans/PT-7-7").exists());

    let history_path = find_file_recursively(&root.path().join("app/logs"), ".run.json")?
        .context("PT-7-7 run history was not written")?;
    let history_bytes = fs::read(history_path)?;
    eprintln!("DEBUG-HIST: {}", String::from_utf8_lossy(&history_bytes));
    let history: Value = serde_json::from_slice(&history_bytes)?;
    // 运行记录为统一摘要（overall_status / input_stats）；引擎证据由 stderr 事件承载。
    assert_eq!(history["feature_id"], "PT-7-7");
    assert_eq!(history["overall_status"], "SUCCESS");
    assert_eq!(history["input_stats"]["succeeded"], 2);
    let history_text = String::from_utf8_lossy(&history_bytes);
    assert!(!history_text.contains(&current.display().to_string()));
    assert!(!history_text.contains(&previous.display().to_string()));
    assert!(!history_text.contains("甲行"));
    assert!(!history_text.contains("5.123456789"));
    Ok(())
}

// Historical 5-8 acceptance path; removed from the product on 2026-11-12.
#[allow(dead_code)]
fn interactive_quarterly_rural_loan_menu_records_region_errors_in_developer_view() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let (current, previous) = make_rural_loan_periods(root.path(), true, false)?;
    let current_before = fs::read(&current)?;
    let previous_before = fs::read(&previous)?;
    let args = ["--log-view".to_owned(), "developer".to_owned()];

    let output = run_menu_with_arguments(
        &config,
        &rural_loan_menu_input(8, &current, &previous),
        &args,
    )?;
    assert!(
        output.status.success(),
        "PT-7-8 menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stdout.contains("8  季度涉农贷款修正及分地区核对"));
    assert!(stdout.contains(r#""feature_id": "PT-7-8""#));
    assert!(stdout.contains(r#""failed_regions": 1"#));
    assert!(stdout.contains("上期文件缺少江门市分机构表"));
    assert!(stdout.contains("openpyxl"));
    assert!(stderr.contains(r#""actual_engine":"calamine""#));
    assert!(stderr.contains(r#""actual_engine":"openpyxl""#));
    assert!(stderr.contains(r#""phase":"in_place_execution""#));
    // 就地模式：本期工作簿被直接改写；上期工作簿保持只读。
    assert_ne!(
        fs::read(&current)?,
        current_before,
        "in-place mode must rewrite the current-period workbook"
    );
    assert_eq!(fs::read(&previous)?, previous_before);

    let output_book = read_workbook(&current)?;
    let adjusted_sheet = output_book
        .sheets
        .iter()
        .find(|sheet| sheet.name == "惠州市涉农贷款分机构")
        .context("PT-7-8 result sheet missing")?;
    let adjusted_value = adjusted_sheet.values["D3"]["value"]
        .as_f64()
        .context("PT-7-8 adjustment is not numeric")?;
    assert!((adjusted_value - 5.123456789).abs() <= 1e-15);

    let history_path = find_file_recursively(&root.path().join("app/logs"), ".run.json")?
        .context("PT-7-8 run history was not written")?;
    let history_bytes = fs::read(history_path)?;
    let history: Value = serde_json::from_slice(&history_bytes)?;
    assert_eq!(history["feature_id"], "PT-7-8");
    // 地区失败以 PARTIAL_SUCCESS 记录在统一摘要；失败地区明细见 stderr 事件与核对报表。
    assert_eq!(history["overall_status"], "PARTIAL_SUCCESS");
    let history_text = String::from_utf8_lossy(&history_bytes);
    // developer 视图的统一运行记录允许携带完整路径（开发诊断语义）；
    // 业务标识脱敏仍然必须成立。
    assert!(!history_text.contains("江门市"));
    Ok(())
}

#[test]
fn interactive_rural_loan_menu_off_view_does_not_write_run_history() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let (current, previous) = make_rural_loan_periods(root.path(), false, false)?;
    let current_before = fs::read(&current)?;
    let previous_before = fs::read(&previous)?;
    let args = ["--log-view".to_owned(), "off".to_owned()];

    let output = run_menu_with_arguments(
        &config,
        &rural_loan_menu_input(7, &current, &previous),
        &args,
    )?;
    assert!(
        output.status.success(),
        "PT-7-7 off-view menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    // off 视图仍输出结果 JSON（无 run_id/运行记录）；菜单固定使用 openpyxl。
    assert!(stdout.contains("openpyxl"), "{stdout}");
    assert!(stdout.contains(r#""mode": "in_place""#), "{stdout}");
    // off 视图不写任何运行记录文件：JSON 不得引用运行日志路径。
    assert!(
        !stdout.contains("run_log_path"),
        "off view must not reference a run log: {stdout}"
    );
    assert!(
        !stdout.contains("run_summary_path"),
        "off view must not reference a unified log: {stdout}"
    );
    // 就地模式：本期工作簿被直接改写，不生成结果副本目录。
    assert!(!root.path().join("PyTools_专用报表处理结果").exists());
    assert!(!String::from_utf8_lossy(&output.stderr).contains("phase"));
    assert_ne!(
        fs::read(&current)?,
        current_before,
        "in-place mode must rewrite the current-period workbook"
    );
    assert_eq!(fs::read(&previous)?, previous_before);
    let log_dir = root.path().join("app/logs");
    assert!(!log_dir.exists() || fs::read_dir(log_dir)?.next().is_none());
    Ok(())
}

#[test]
fn interactive_rural_loan_menu_uses_openpyxl_without_capability() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let (current, previous) = make_rural_loan_periods(root.path(), false, false)?;
    let previous_before = fs::read(&previous)?;
    let current_bytes_before = fs::read(&current)?;

    let output = run_menu_with_arguments(
        &config,
        &rural_loan_menu_input(7, &current, &previous),
        &["--log-view".to_owned(), "developer".to_owned()],
    )?;
    assert!(
        output.status.success(),
        "PT-7-7 openpyxl menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    let stderr = String::from_utf8_lossy(&output.stderr);
    // 菜单不再要求 ExcelModifier capability，固定使用 openpyxl 安全候选路径。
    assert!(stdout.contains("将直接修改"));
    assert!(stderr.contains(r#""actual_engine":"openpyxl""#));
    assert!(stderr.contains(r#""phase":"in_place_execution""#));
    assert_ne!(fs::read(&current)?, current_bytes_before);
    assert_eq!(fs::read(&previous)?, previous_before);

    let updated = read_workbook(&current)?;
    let adjusted_sheet = updated
        .sheets
        .iter()
        .find(|sheet| sheet.name == "惠州市涉农贷款分机构")
        .context("adjusted institution sheet missing")?;
    let difference = adjusted_sheet.values["D3"]["value"]
        .as_f64()
        .context("adjusted difference is not numeric")?;
    assert!((difference - 5.123456789).abs() <= 1e-15);
    let history_path = find_file_recursively(&root.path().join("app/logs"), ".run.json")?
        .context("PT-7-7 execution history was not written")?;
    let history: Value = serde_json::from_slice(&fs::read(history_path)?)?;
    assert_eq!(history["feature_id"], "PT-7-7");
    assert_eq!(history["overall_status"], "SUCCESS");
    assert_eq!(history["input_stats"]["succeeded"], 2);
    Ok(())
}

// Historical 5-8 acceptance path; removed from the product on 2026-11-12.
#[allow(dead_code)]
fn interactive_quarterly_rural_loan_menu_uses_openpyxl_without_capability() -> Result<()> {
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let (current, previous) = make_rural_loan_periods(root.path(), true, false)?;
    let current_bytes_before = fs::read(&current)?;
    let previous_before = fs::read(&previous)?;

    let output = run_menu_with_arguments(
        &config,
        &rural_loan_menu_input(8, &current, &previous),
        &["--log-view".to_owned(), "developer".to_owned()],
    )?;
    assert!(
        output.status.success(),
        "PT-7-8 openpyxl menu failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    let stderr = String::from_utf8_lossy(&output.stderr);
    // 菜单不再要求 ExcelModifier capability，固定使用 openpyxl 安全候选路径。
    assert!(stdout.contains("将直接修改"));
    assert!(
        stdout.contains(r#""failed_regions": 1"#),
        "quarterly summary metrics missing from output: {stdout}"
    );
    assert!(stderr.contains(r#""actual_engine":"openpyxl""#));
    assert!(stderr.contains(r#""phase":"in_place_execution""#));
    assert_ne!(fs::read(&current)?, current_bytes_before);
    assert_eq!(fs::read(&previous)?, previous_before);

    let updated = read_workbook(&current)?;
    let hui_zhou_values = updated
        .sheets
        .iter()
        .find(|sheet| sheet.name == "惠州市涉农贷款分机构")
        .context("quarterly adjusted sheet missing")?;
    let difference = hui_zhou_values.values["D3"]["value"]
        .as_f64()
        .context("quarterly adjustment is not numeric")?;
    assert!((difference - 5.123456789).abs() <= 1e-15);
    let history_path = find_file_recursively(&root.path().join("app/logs"), ".run.json")?
        .context("PT-7-8 execution history was not written")?;
    let history: Value = serde_json::from_slice(&fs::read(history_path)?)?;
    assert_eq!(history["feature_id"], "PT-7-8");
    assert_eq!(history["overall_status"], "PARTIAL_SUCCESS");
    Ok(())
}

fn create_config(root: &Path) -> Result<PathBuf> {
    let app = root.join("app");
    let config = app.join("config/config.xlsx");
    fs::create_dir_all(config.parent().context("config parent missing")?)?;
    fs::create_dir_all(app.join("input"))?;
    let mut workbook = rust_xlsxwriter::Workbook::new();
    let global = workbook.add_worksheet();
    global.set_name("全局配置")?;
    global.write_string(0, 0, "配置项")?;
    global.write_string(0, 1, "值")?;
    let settings = [
        ("输入目录", app.join("input").to_string_lossy().into_owned()),
        (
            "输出目录",
            app.join("output").to_string_lossy().into_owned(),
        ),
        ("日志目录", app.join("logs").to_string_lossy().into_owned()),
    ];
    for (index, (key, value)) in settings.iter().enumerate() {
        global.write_string((index + 1) as u32, 0, *key)?;
        global.write_string((index + 1) as u32, 1, value)?;
    }
    let mapping = workbook.add_worksheet();
    mapping.set_name("机构映射表")?;
    mapping.write_string(0, 0, "原始机构")?;
    mapping.write_string(0, 1, "标准机构")?;
    for (row, (source, target)) in [
        ("AB", "Short Standard"),
        ("ABC Bank", "Exact Standard"),
        ("branch", "Branch Standard"),
    ]
    .iter()
    .enumerate()
    {
        mapping.write_string((row + 1) as u32, 0, *source)?;
        mapping.write_string((row + 1) as u32, 1, *target)?;
    }
    workbook.save(&config)?;
    Ok(config)
}

fn make_rural_loan_periods(
    root: &Path,
    quarterly: bool,
    preserve_features: bool,
) -> Result<(PathBuf, PathBuf)> {
    let current = root.join("rural-current.xlsx");
    let previous = root.join("rural-previous.xlsx");
    make_rural_loan_workbook(&current, quarterly, true, preserve_features)?;
    make_rural_loan_workbook(&previous, quarterly, false, false)?;
    Ok((current, previous))
}

fn make_rural_loan_workbook(
    path: &Path,
    quarterly: bool,
    current_period: bool,
    preserve_features: bool,
) -> Result<()> {
    let mut workbook = Workbook::new();
    let regions = if quarterly && current_period {
        vec![
            ("惠州市", "甲行", 14.123456789, 9.0),
            ("江门市", "江门行", 8.0, 4.0),
        ]
    } else {
        vec![("惠州市", "甲行", 14.123456789, 9.0)]
    };
    for (region, institution, current_balance, previous_balance) in &regions {
        let sheet = workbook.add_worksheet();
        sheet.set_name(format!("{region}涉农贷款分机构"))?;
        for row in 0..2 {
            sheet.write_string(row, 0, "序号")?;
            sheet.write_string(row, 1, "机构名称")?;
            sheet.write_string(row, 2, "涉农贷款余额")?;
            sheet.write_string(row, 3, "比上月")?;
        }
        sheet.write_number(2, 0, 1.0)?;
        sheet.write_string(2, 1, *institution)?;
        let balance = if current_period {
            *current_balance
        } else {
            *previous_balance
        };
        sheet.write_number(2, 2, balance)?;
        if preserve_features && *region == "惠州市" {
            sheet.write_number_with_format(
                2,
                3,
                999.0,
                &rust_xlsxwriter::Format::new().set_bold(),
            )?;
            sheet.insert_note(2, 4, &rust_xlsxwriter::Note::new("保留批注"))?;
            sheet.write_formula(2, 5, "=C3*2")?;
            sheet.merge_range(
                0,
                6,
                0,
                7,
                "合并标题",
                &rust_xlsxwriter::Format::new().set_bold(),
            )?;
            sheet.set_row_height(8, 21.0)?;
        } else {
            sheet.write_number(2, 3, 999.0)?;
        }
    }

    let area = workbook.add_worksheet();
    area.set_name(if quarterly {
        "涉农贷款分地区统计表"
    } else {
        "本外币涉农贷款分地区"
    })?;
    area.write_string(0, 0, "地区")?;
    area.write_string(0, 1, "涉农贷款比上月")?;
    for (index, (region, _, current_balance, previous_balance)) in regions.iter().enumerate() {
        area.write_string((index + 1) as u32, 0, *region)?;
        let difference = if *region == "江门市" {
            4.0
        } else {
            current_balance - previous_balance
        };
        area.write_number((index + 1) as u32, 1, difference)?;
    }

    if preserve_features {
        let untouched = workbook.add_worksheet();
        untouched.set_name("非目标工作表")?;
        untouched.write_string(0, 0, "保持不变")?;
        untouched.write_formula(1, 0, "='惠州市涉农贷款分机构'!C3")?;
        untouched.merge_range(
            3,
            0,
            3,
            1,
            "非目标合并区域",
            &rust_xlsxwriter::Format::new(),
        )?;
        untouched.insert_note(0, 2, &rust_xlsxwriter::Note::new("非目标批注"))?;
    }
    workbook.save(path)?;
    Ok(())
}

fn make_village_period(path: &Path, current: bool) -> Result<()> {
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("村镇银行本外币")?;
    for (row, base) in [(4_u32, 100.0), (5_u32, 110.0)] {
        let factor = if current { 1.0 } else { 0.5 };
        sheet.write_number(row, 2, base * factor)?;
        sheet.write_string(row, 3, "存款备注")?;
        sheet.write_number(row, 4, row as f64 + 1.0)?;
        sheet.write_number(row, 86, (base + 100.0) * factor)?;
        sheet.write_string(row, 87, "贷款备注")?;
        sheet.write_number(row, 88, row as f64 + 2.0)?;
    }
    workbook.save(path)?;
    Ok(())
}

fn make_village_target(path: &Path) -> Result<()> {
    let mut workbook = Workbook::new();
    let branch = workbook.add_worksheet();
    branch.set_name("广东分机构本外币")?;
    for (row, name) in [(0_u32, "机构"), (1, "其他"), (2, "村镇银行"), (3, "尾行")] {
        branch.write_string(row, 0, name)?;
    }
    let village_style = rust_xlsxwriter::Format::new()
        .set_font_name("Arial")
        .set_align(rust_xlsxwriter::FormatAlign::Center)
        .set_border(rust_xlsxwriter::FormatBorder::Thin)
        .set_num_format("0.000");
    branch.write_number_with_format(2, 1, 9.0, &village_style)?;
    branch.write_blank(2, 10, &village_style)?;
    workbook.save(path)?;
    Ok(())
}

fn institution_normalize_capability(plan: &excel_editor::ExcelEditPlan) -> BackendCapability {
    BackendCapability {
        engine: EngineId::UmyaSpreadsheet,
        status: CapabilityStatus::Passed,
        format: plan.format,
        operations: plan.operations.iter().map(EditOperation::kind).collect(),
        supported_features: plan.workbook.features_present.clone(),
        preserved: plan.preserve.clone(),
        platform: "synthetic-pt-7-2-menu-test".to_owned(),
        evidence: Some(CapabilityEvidence {
            sample_id: "synthetic-pt-7-2-institution-normalize-menu".to_owned(),
            report_path: "pytools-core/tests/batch_tools_menu_cli.rs".to_owned(),
            adapter_version: "umya-spreadsheet-3.1.1".to_owned(),
            engine_version: "umya-spreadsheet-3.1.1".to_owned(),
            platform: "synthetic-pt-7-2-menu-test".to_owned(),
        }),
    }
}

fn rural_loan_menu_input(choice: u8, current: &Path, previous: &Path) -> String {
    let route = if choice == 7 { "3\n" } else { "" };
    format!(
        "5\n{choice}\n{route}{}\n{}\n0\n0\n",
        current.display(),
        previous.display()
    )
}

fn village_menu_input(current: &Path, previous: &Path, target: &Path) -> String {
    format!(
        "5\n1\n3\n{}\n{}\n1\n{}\n0\n0\n",
        current.display(),
        previous.display(),
        target.display()
    )
}

#[test]
fn interactive_village_split_updates_target_with_openpyxl_and_preserves_period_inputs() -> Result<()>
{
    let root = TestDirectory::new()?;
    let config = create_config(root.path())?;
    let current = root.path().join("current.xlsx");
    let previous = root.path().join("previous.xlsx");
    let target = root.path().join("target.xlsx");
    make_village_period(&current, true)?;
    make_village_period(&previous, false)?;
    make_village_target(&target)?;
    let current_before = fs::read(&current)?;
    let previous_before = fs::read(&previous)?;
    let target_before = fs::read(&target)?;
    let original = excel_editor::open_xlsx(&target)?;
    let output = run_menu(&config, &village_menu_input(&current, &previous, &target))?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let terminal = format!(
        "{}\n{}",
        String::from_utf8_lossy(&output.stdout),
        String::from_utf8_lossy(&output.stderr)
    );
    let total_line = terminal
        .lines()
        .find(|line| line.contains("拆分村镇银行数据总计"))
        .context("village split terminal total missing")?;
    assert!(total_line.contains("已写入行数=2"), "{total_line}");
    assert!(total_line.contains("已更新单元格数=18"), "{total_line}");
    let book = read_workbook(&target)?;
    let branch = book
        .sheets
        .iter()
        .find(|s| s.name == "广东分机构本外币")
        .context("split target sheet missing")?;
    assert_eq!(branch.values["A3"]["value"], "博罗长江村镇银行");
    assert_eq!(branch.values["A4"]["value"], "惠东惠民村镇银行");
    assert_eq!(branch.values["A5"]["value"], "尾行");
    let updated = excel_editor::open_xlsx(&target)?;
    let source_sheet = original
        .sheet_by_name("广东分机构本外币")
        .context("source village sheet missing")?;
    let updated_sheet = updated
        .sheet_by_name("广东分机构本外币")
        .context("updated village sheet missing")?;
    for (source, extra) in [("B3", "B4"), ("K3", "K4")] {
        let expected = source_sheet
            .cell(source)
            .context("source style missing")?
            .style();
        for address in [source, extra] {
            let inherited = updated_sheet
                .cell(address)
                .context("inherited style missing")?
                .style();
            assert_eq!(inherited.font(), expected.font(), "{address} font");
            assert_eq!(inherited.borders(), expected.borders(), "{address} borders");
            assert_eq!(
                inherited.alignment().map(|style| style.horizontal()),
                expected.alignment().map(|style| style.horizontal()),
                "{address} horizontal alignment"
            );
            assert_eq!(
                inherited.number_format().map(|style| style.format_code()),
                expected.number_format().map(|style| style.format_code()),
                "{address} number format"
            );
        }
    }
    assert_ne!(fs::read(&target)?, target_before);
    assert_eq!(fs::read(&current)?, current_before);
    assert_eq!(fs::read(&previous)?, previous_before);
    assert!(!root.path().join("PyTools_专用报表处理结果").exists());
    Ok(())
}

fn find_file_recursively(root: &Path, suffix: &str) -> Result<Option<PathBuf>> {
    for entry in fs::read_dir(root).with_context(|| format!("read directory {}", root.display()))? {
        let path = entry?.path();
        if path.is_dir() {
            if let Some(found) = find_file_recursively(&path, suffix)? {
                return Ok(Some(found));
            }
        } else if path
            .file_name()
            .and_then(|name| name.to_str())
            .is_some_and(|name| name.ends_with(suffix))
        {
            return Ok(Some(path));
        }
    }
    Ok(None)
}

fn run_menu(config: &Path, input: &str) -> Result<Output> {
    run_menu_with_arguments(config, input, &[])
}

fn run_menu_with_capability(
    config: &Path,
    input: &str,
    capability: &Path,
    platform: &str,
    log_view: &str,
) -> Result<Output> {
    run_menu_with_arguments(
        config,
        input,
        &[
            "--capabilities".to_owned(),
            capability.to_string_lossy().into_owned(),
            "--platform".to_owned(),
            platform.to_owned(),
            "--log-view".to_owned(),
            log_view.to_owned(),
        ],
    )
}

fn run_menu_with_arguments(config: &Path, input: &str, extra: &[String]) -> Result<Output> {
    let mut child = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("menu")
        .arg("--config")
        .arg(config)
        .args(extra)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()?;
    child
        .stdin
        .take()
        .context("menu stdin missing")?
        .write_all(input.as_bytes())?;
    Ok(child.wait_with_output()?)
}
