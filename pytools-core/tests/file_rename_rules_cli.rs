use anyhow::{Context, Result};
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

const RULE_HEADERS: [&str; 9] = [
    "规则名称",
    "是否启用",
    "操作",
    "匹配方式",
    "查找",
    "替换",
    "区分大小写",
    "适用后缀",
    "备注",
];
const GROUP_HEADERS: [&str; 4] = ["规则组", "组是否启用", "执行规则", "组备注"];

struct TestDirectory(PathBuf);

impl TestDirectory {
    fn new(label: &str) -> Result<Self> {
        let nonce = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .context("clock must be after Unix epoch")?
            .as_nanos();
        let serial = NEXT_TEST_DIRECTORY_ID.fetch_add(1, Ordering::Relaxed);
        let path = std::env::temp_dir().join(format!(
            "pytools-file-rename-rules-{label}-{}-{nonce}-{serial}",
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

fn write_config(
    directory: &Path,
    include_global: bool,
    rule_rows: &[[&str; 9]],
    group_rows: &[[&str; 4]],
) -> Result<PathBuf> {
    let path = directory.join("config.xlsx");
    let mut workbook = Workbook::new();
    if include_global {
        let global = workbook.add_worksheet();
        global.set_name("全局配置")?;
        global.write_string(0, 0, "键")?;
        global.write_string(0, 1, "值")?;
        global.write_string(0, 2, "备注")?;
        global.write_string(1, 0, "日志模式")?;
        global.write_string(1, 1, "关闭")?;
        global.write_string(2, 0, "输出目录")?;
        global.write_string(2, 1, directory.join("output").to_string_lossy())?;
    }
    let sheet = workbook.add_worksheet();
    sheet.set_name("批量重命名")?;
    for (column, header) in RULE_HEADERS.iter().enumerate() {
        sheet.write_string(0, column as u16, *header)?;
    }
    for (column, header) in GROUP_HEADERS.iter().enumerate() {
        sheet.write_string(0, (column + 10) as u16, *header)?;
    }
    for (row, values) in rule_rows.iter().enumerate() {
        for (column, value) in values.iter().enumerate() {
            if !value.is_empty() {
                sheet.write_string((row + 1) as u32, column as u16, *value)?;
            }
        }
    }
    for (row, values) in group_rows.iter().enumerate() {
        for (column, value) in values.iter().enumerate() {
            if !value.is_empty() {
                sheet.write_string((row + 1) as u32, (column + 10) as u16, *value)?;
            }
        }
    }
    workbook.save(&path)?;
    Ok(path)
}

fn run_cli(args: &[&str]) -> Result<Output> {
    Ok(Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .args(args)
        .output()?)
}

fn file_path_arg(path: &Path) -> String {
    path.to_string_lossy().into_owned()
}

fn cleanup_rule_rows() -> [[&'static str; 9]; 2] {
    [
        ["去空格", "是", "替换", "普通", " ", "_", "否", "*", ""],
        ["转小写", "是", "转小写", "不适用", "不适用", "不适用", "不适用", "*", ""],
    ]
}

fn cleanup_group_rows() -> [[&'static str; 4]; 1] {
    [["整理", "是", "去空格;转小写", "按顺序执行"]]
}

#[test]
fn cli_dry_run_previews_then_yes_renames_with_run_log() -> Result<()> {
    let directory = TestDirectory::new("cli-files")?;
    let config = write_config(
        directory.path(),
        false,
        &cleanup_rule_rows(),
        &cleanup_group_rows(),
    )?;
    let logs = directory.path().join("logs");
    let previews = directory.path().join("previews");
    let first = directory.path().join("Report One.TXT");
    let second = directory.path().join("Data File.TXT");
    let unchanged = directory.path().join("readme.TXT");
    fs::write(&first, b"one")?;
    fs::write(&second, b"two")?;
    fs::write(&unchanged, b"three")?;
    let config_arg = file_path_arg(&config);
    let logs_arg = file_path_arg(&logs);
    let previews_arg = file_path_arg(&previews);
    let first_arg = file_path_arg(&first);
    let second_arg = file_path_arg(&second);
    let unchanged_arg = file_path_arg(&unchanged);

    let dry_run = run_cli(&[
        "rename-rules",
        "--config",
        &config_arg,
        "--rule-set",
        "整理",
        "--scope",
        "stem",
        "--dry-run",
        "--output-dir",
        &previews_arg,
        "--log-dir",
        &logs_arg,
        &first_arg,
        &second_arg,
        &unchanged_arg,
    ])?;
    assert!(
        dry_run.status.success(),
        "{}",
        String::from_utf8_lossy(&dry_run.stderr)
    );
    let report: Value = serde_json::from_slice(&dry_run.stdout)?;
    assert_eq!(report["dry_run"], true);
    assert_eq!(report["feature_id"], "PT-4-12");
    assert_eq!(report["counts"]["pending"], 2);
    assert_eq!(report["counts"]["unchanged"], 1);
    assert_eq!(report["counts"]["renamed"], 0);
    assert!(first.exists(), "dry-run must not rename files");
    assert!(second.exists(), "dry-run must not rename files");
    assert!(unchanged.exists(), "dry-run must not rename files");
    let stderr = String::from_utf8_lossy(&dry_run.stderr);
    assert!(stderr.contains("待改名"), "{stderr}");
    let plan_rows = report["plan"]["rows"].as_array().unwrap();
    let renamed: Vec<&str> = plan_rows
        .iter()
        .map(|row| row["new_name"].as_str().unwrap())
        .collect();
    assert!(renamed.contains(&"report_one.TXT"), "{renamed:?}");
    assert!(renamed.contains(&"data_file.TXT"), "{renamed:?}");
    assert!(
        plan_rows.iter().any(|row| {
            row["original_name"] == "readme.TXT"
                && row["status"] == "unchanged"
                && row["new_name"] == ""
        }),
        "unmatched rows must keep an empty new name: {plan_rows:?}"
    );
    let preview_path = PathBuf::from(
        report["preview_path"]
            .as_str()
            .context("dry-run preview_path missing")?,
    );
    assert!(preview_path.is_file());
    let preview_book = excel_reader::read_workbook(&preview_path)?;
    let preview_sheet = preview_book
        .sheets
        .iter()
        .find(|sheet| sheet.name == "预览")
        .context("preview workbook sheet 预览 missing")?;
    let preview_cell = |address: &str| -> Option<String> {
        preview_sheet
            .values
            .get(address)
            .and_then(|value| value.get("value"))
            .and_then(Value::as_str)
            .map(str::to_owned)
    };
    assert_eq!(preview_cell("A1").as_deref(), Some("序号"));
    assert_eq!(preview_cell("B3").as_deref(), Some("未匹配"));
    assert_eq!(preview_cell("C3").as_deref(), Some("readme.TXT"));
    assert!(
        preview_cell("D3").is_none(),
        "unmatched preview row must have a blank 改名后 cell: {:?}",
        preview_cell("D3")
    );

    let run_log = fs::read_dir(&logs)?
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.path())
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.starts_with("PT-4-12_") && name.ends_with(".run.json"))
        })
        .context("PT-4-12 run summary missing")?;
    let summary: Value = serde_json::from_str(&fs::read_to_string(run_log)?)?;
    assert_eq!(summary["feature_id"], "PT-4-12");
    assert_eq!(summary["menu_id"], "4-8");

    let apply = run_cli(&[
        "rename-rules",
        "--config",
        &config_arg,
        "--rule-set",
        "整理",
        "--scope",
        "stem",
        "--yes",
        "--output-dir",
        &previews_arg,
        "--log-dir",
        &logs_arg,
        &first_arg,
        &second_arg,
        &unchanged_arg,
    ])?;
    assert!(
        apply.status.success(),
        "{}",
        String::from_utf8_lossy(&apply.stderr)
    );
    let report: Value = serde_json::from_slice(&apply.stdout)?;
    assert_eq!(report["dry_run"], false);
    assert_eq!(report["counts"]["renamed"], 2);
    assert_eq!(report["counts"]["unchanged"], 1);
    assert!(PathBuf::from(
        report["preview_path"]
            .as_str()
            .context("apply preview_path missing")?
    )
    .is_file());
    assert!(!first.exists());
    assert!(!second.exists());
    assert!(unchanged.exists());
    assert_eq!(fs::read(directory.path().join("report_one.TXT"))?, b"one");
    assert_eq!(fs::read(directory.path().join("data_file.TXT"))?, b"two");
    Ok(())
}

#[test]
fn cli_requires_yes_and_list_prints_groups() -> Result<()> {
    let directory = TestDirectory::new("cli-confirm")?;
    let config = write_config(
        directory.path(),
        false,
        &cleanup_rule_rows(),
        &cleanup_group_rows(),
    )?;
    let file = directory.path().join("Need Yes.TXT");
    fs::write(&file, b"x")?;
    let config_arg = file_path_arg(&config);
    let file_arg = file_path_arg(&file);
    let without_yes = run_cli(&[
        "rename-rules",
        "--config",
        &config_arg,
        "--rule-set",
        "整理",
        "--scope",
        "stem",
        &file_arg,
    ])?;
    assert!(!without_yes.status.success());
    let stderr = String::from_utf8_lossy(&without_yes.stderr);
    assert!(stderr.contains("--yes"), "{stderr}");
    assert!(file.exists());

    let list = run_cli(&["rename-rules", "--config", &config_arg, "--list"])?;
    assert!(list.status.success());
    let stdout = String::from_utf8_lossy(&list.stdout);
    assert!(stdout.contains("整理"), "{stdout}");
    assert!(stdout.contains("转小写"), "{stdout}");
    Ok(())
}

#[test]
fn cli_renames_folder_names_and_keeps_contents() -> Result<()> {
    let directory = TestDirectory::new("cli-folders")?;
    let config = write_config(
        directory.path(),
        false,
        &[["改前缀", "是", "替换", "普通", "Old", "New", "否", "*", ""]],
        &[["文件夹", "是", "改前缀", ""]],
    )?;
    let first = directory.path().join("Old A");
    let second = directory.path().join("Old B");
    fs::create_dir_all(&first)?;
    fs::create_dir_all(&second)?;
    fs::write(first.join("marker.txt"), b"a")?;
    fs::write(second.join("marker.txt"), b"b")?;
    let config_arg = file_path_arg(&config);
    let first_arg = file_path_arg(&first);
    let second_arg = file_path_arg(&second);
    let logs = directory.path().join("logs");
    let logs_arg = file_path_arg(&logs);
    let previews = directory.path().join("previews");
    let previews_arg = file_path_arg(&previews);
    let output = run_cli(&[
        "rename-rules",
        "--config",
        &config_arg,
        "--rule-set",
        "文件夹",
        "--scope",
        "folder",
        "--yes",
        "--output-dir",
        &previews_arg,
        "--log-dir",
        &logs_arg,
        &first_arg,
        &second_arg,
    ])?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let report: Value = serde_json::from_slice(&output.stdout)?;
    assert_eq!(report["counts"]["renamed"], 2);
    assert!(PathBuf::from(
        report["preview_path"]
            .as_str()
            .context("folder preview_path missing")?
    )
    .is_file());
    assert_eq!(
        fs::read(directory.path().join("New A").join("marker.txt"))?,
        b"a"
    );
    assert_eq!(
        fs::read(directory.path().join("New B").join("marker.txt"))?,
        b"b"
    );
    assert!(!first.exists());
    assert!(!second.exists());
    Ok(())
}

#[test]
fn menu_selects_rule_group_scope_and_renames_after_confirmation() -> Result<()> {
    let directory = TestDirectory::new("menu")?;
    let config = write_config(
        directory.path(),
        true,
        &cleanup_rule_rows(),
        &cleanup_group_rows(),
    )?;
    let logs = directory.path().join("logs");
    let file = directory.path().join("Menu File.TXT");
    fs::write(&file, b"menu")?;
    let mut child = Command::new(env!("CARGO_BIN_EXE_RustTools"))
        .arg("menu")
        .arg("--config")
        .arg(&config)
        .arg("--log-dir")
        .arg(&logs)
        .arg("--log-view")
        .arg("off")
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()?;
    let input = format!("4\n8\n1\n1\n1\n{}\ny\n0\n", file.display());
    child
        .stdin
        .take()
        .context("menu stdin missing")?
        .write_all(input.as_bytes())?;
    let output = child.wait_with_output()?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("可用规则组"), "{stdout}");
    assert!(stdout.contains("替换范围"), "{stdout}");
    assert!(stdout.contains("待改名"), "{stdout}");
    assert!(stdout.contains("改名预览文件"), "{stdout}");
    assert!(stdout.contains("确认执行以上改名"), "{stdout}");
    assert!(!file.exists());
    assert_eq!(fs::read(directory.path().join("menu_file.TXT"))?, b"menu");
    let output_dir = directory.path().join("output");
    let preview = fs::read_dir(&output_dir)?
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.path())
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .is_some_and(|name| name.contains("批量重命名预览"))
        })
        .context("menu preview workbook missing")?;
    assert!(preview.is_file());
    Ok(())
}

#[test]
fn new_config_contains_batch_rename_sheet_with_expected_headers() -> Result<()> {
    let directory = TestDirectory::new("config-init")?;
    let config = directory.path().join("config.xlsx");
    let result = pytools_core::config_admin::initialize_new_config(&config)?;
    assert!(result.created);
    let workbook = excel_reader::read_workbook(&config)?;
    let sheet = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == "批量重命名")
        .context("批量重命名 sheet missing")?;
    let header = |address: &str| {
        sheet
            .values
            .get(address)
            .and_then(|value| value.get("value"))
            .and_then(Value::as_str)
    };
    assert_eq!(header("A1"), Some("规则名称"));
    assert_eq!(header("K1"), Some("规则组"));
    assert_eq!(header("M1"), Some("执行规则"));
    let rule_sets = pytools_core::file_rename_rules::load_rename_rule_sets(&config)?;
    assert!(rule_sets.is_empty());
    Ok(())
}

#[test]
fn config_repair_plan_creates_batch_rename_sheet_for_old_configs() -> Result<()> {
    let directory = TestDirectory::new("repair-plan")?;
    let config = directory.path().join("config.xlsx");
    let mut workbook = Workbook::new();
    let global = workbook.add_worksheet();
    global.set_name("全局配置")?;
    global.write_string(0, 0, "键")?;
    global.write_string(0, 1, "值")?;
    global.write_string(0, 2, "备注")?;
    workbook.save(&config)?;
    let candidate = directory.path().join("candidate.xlsx");
    let plan = pytools_core::config_admin::build_config_repair_plan(&config, &candidate)?
        .context("repair plan missing")?;
    assert!(plan.operations.iter().any(|operation| {
        matches!(
            operation,
            excel_editor::EditOperation::CreateSheet { name } if name == "批量重命名"
        )
    }));
    assert!(plan.operations.iter().any(|operation| {
        matches!(
            operation,
            excel_editor::EditOperation::SetCellValue { sheet, cell, value }
                if sheet == "批量重命名"
                    && cell == "A1"
                    && matches!(value, excel_editor::CellValue::Text(text) if text == "规则名称")
        )
    }));
    assert!(plan.operations.iter().any(|operation| {
        matches!(
            operation,
            excel_editor::EditOperation::SetCellValue { sheet, cell, value }
                if sheet == "批量重命名"
                    && cell == "K1"
                    && matches!(value, excel_editor::CellValue::Text(text) if text == "规则组")
        )
    }));
    Ok(())
}
