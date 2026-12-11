//! A bounded, shareable projection of a run's local diagnostic events.

use crate::run_logging::{Level, LogEvent};
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;
use std::time::Instant;

const MAX_GROUPS: usize = 32;
const MAX_LOCATIONS: usize = 3;

#[derive(Default)]
struct Timing {
    count: usize,
    total_ms: u128,
    slowest_ms: u128,
    file_index: Option<usize>,
}

#[derive(Default)]
struct Finding {
    count: usize,
    locations: Vec<String>,
}

pub(crate) struct DiagnosticReport {
    started: Instant,
    timings: BTreeMap<String, Timing>,
    findings: BTreeMap<(String, String), Finding>,
    engines: BTreeSet<String>,
    additional_findings: usize,
}

impl DiagnosticReport {
    pub(crate) fn new() -> Self {
        Self {
            started: Instant::now(),
            timings: BTreeMap::new(),
            findings: BTreeMap::new(),
            engines: BTreeSet::new(),
            additional_findings: 0,
        }
    }

    pub(crate) fn observe(&mut self, event: &LogEvent) {
        if let Some(engine) = event.engine.as_deref().filter(|name| is_token(name)) {
            if self.engines.len() < MAX_GROUPS {
                self.engines.insert(engine.to_owned());
            }
        }
        let Some(stage) = safe_stage(&event.stage) else {
            return;
        };
        if matches!(event.event_name.as_str(), "run_started" | "run_finished") {
            return;
        }
        if let Some(phases) = event.details.as_ref().and_then(|d| d.get("phase_elapsed_ms")) {
            for (key, stage) in [
                ("staging", "xls_staging"),
                ("converter", "xls_conversion"),
                ("validation_and_preservation", "xls_validation"),
                ("recalculation", "xls_recalculation"),
            ] {
                if let Some(ms) = phases.get(key).and_then(serde_json::Value::as_f64) {
                    self.add_timing(stage, ms.round() as u128, event.file_index);
                }
            }
        }
        if let Some(attempts) = event
            .details
            .as_ref()
            .and_then(|d| d.get("route_attempts"))
            .and_then(serde_json::Value::as_array)
        {
            for attempt in attempts {
                let Some(engine) = attempt
                    .get("engine")
                    .and_then(serde_json::Value::as_str)
                    .filter(|engine| is_token(engine))
                else {
                    continue;
                };
                let stage = format!("route-{engine}");
                if let Some(ms) = attempt
                    .get("elapsed_ms")
                    .and_then(serde_json::Value::as_u64)
                {
                    self.add_timing(&stage, ms.into(), event.file_index);
                }
                if attempt.get("status").and_then(serde_json::Value::as_str) == Some("failed") {
                    let code = attempt
                        .get("diagnostic_code")
                        .and_then(serde_json::Value::as_str)
                        .filter(|code| is_token(code))
                        .unwrap_or("CONVERSION_ENGINE_REJECTED");
                    self.add_finding(&stage, code, event);
                }
            }
        }
        if let Some(ms) = event.elapsed_ms.filter(|_| {
            matches!(
                event.status.as_str(),
                "completed" | "succeeded" | "ok" | "failed" | "partial" | "converted" | "copied" | "成功" | "失败"
            )
        }) {
            self.add_timing(stage, ms, event.file_index);
        }
        if !matches!(event.level, Level::Warn | Level::Error) {
            return;
        }
        let code = event
            .details
            .as_ref()
            .and_then(|details| details.get("diagnostic_code"))
            .and_then(serde_json::Value::as_str)
            .or_else(|| {
                event
                    .details
                    .as_ref()
                    .and_then(|details| {
                        details
                            .get("error_chain")
                            .or_else(|| details.get("diagnostic"))
                    })
                    .and_then(serde_json::Value::as_str)
                    .and_then(diagnostic_code)
            })
            .or_else(|| diagnostic_code(&event.message))
            .or_else(|| {
                event
                    .details
                    .as_ref()
                    .and_then(|details| details.get("conversion_notices"))
                    .and_then(serde_json::Value::as_array)
                    .and_then(|notices| {
                        notices
                            .iter()
                            .filter_map(serde_json::Value::as_str)
                            .find_map(diagnostic_code)
                    })
            })
            .or(event.error_code.as_deref())
            .filter(|code| is_token(code))
            .unwrap_or_else(|| match event.level {
                Level::Error => "OPERATION_FAILED",
                _ => "NEEDS_ATTENTION",
            });
        self.add_finding(stage, code, event);
    }

    fn add_timing(&mut self, stage: &str, ms: u128, file_index: Option<usize>) {
        if self.timings.contains_key(stage) || self.timings.len() < MAX_GROUPS {
            let timing = self.timings.entry(stage.to_owned()).or_default();
            timing.count += 1;
            timing.total_ms = timing.total_ms.saturating_add(ms);
            if ms >= timing.slowest_ms {
                timing.slowest_ms = ms;
                timing.file_index = file_index;
            }
        }
    }

    fn add_finding(&mut self, stage: &str, code: &str, event: &LogEvent) {
        let key = (stage.to_owned(), code.to_owned());
        if self.findings.len() == MAX_GROUPS && !self.findings.contains_key(&key) {
            self.additional_findings += 1;
            return;
        }
        let finding = self.findings.entry(key).or_default();
        finding.count += 1;
        if finding.locations.len() < MAX_LOCATIONS {
            let mut loc = Vec::new();
            if let Some(index) = event.file_index {
                loc.push(format!("文件 #{index}"));
            }
            if let Some(index) = event.config_row {
                loc.push(format!("配置第 {index} 行"));
            }
            if let Some(sheet) = event
                .details
                .as_ref()
                .and_then(|fields| fields.get("sheet_index"))
                .and_then(serde_json::Value::as_u64)
            {
                loc.push(format!("工作表 #{sheet}"));
            }
            if let Some(address) = event
                .cell_address
                .as_deref()
                .filter(|address| is_cell_location(address))
            {
                loc.push(address.to_owned());
            }
            let loc = loc.join(" / ");
            if !loc.is_empty() && !finding.locations.contains(&loc) {
                finding.locations.push(loc);
            }
        }
    }

    pub(crate) fn render(&self, finished: &LogEvent) -> String {
        let mut report = String::from("# RustTools 运行诊断\n\n");
        let _ = writeln!(
            report,
            "- 构建 v{} / {} / {}",
            env!("CARGO_PKG_VERSION"),
            option_env!("PYTOOLS_SOURCE_REVISION").unwrap_or("unknown"),
            option_env!("PYTOOLS_BUILD_UTC").unwrap_or("unknown")
        );
        let _ = writeln!(
            report,
            "- 平台 {} / {}",
            std::env::consts::OS,
            std::env::consts::ARCH
        );
        let _ = writeln!(report, "- 运行 {}", finished.run_id);
        let _ = writeln!(
            report,
            "- 菜单 {} / {}",
            finished
                .menu_id
                .as_deref()
                .filter(|name| is_token(name))
                .unwrap_or("CLI"),
            finished.feature_id
        );
        let _ = writeln!(
            report,
            "- 结果 {}，耗时 {} ms",
            safe_status(&finished.status),
            finished
                .elapsed_ms
                .unwrap_or_else(|| self.started.elapsed().as_millis())
        );
        let mut engines = self
            .engines
            .iter()
            .map(String::as_str)
            .collect::<BTreeSet<_>>();
        if let Some(names) = finished
            .details
            .as_ref()
            .and_then(|d| d.get("actual_engines"))
            .and_then(serde_json::Value::as_array)
        {
            engines.extend(
                names
                    .iter()
                    .filter_map(serde_json::Value::as_str)
                    .filter(|name| is_token(name)),
            );
        }
        if !engines.is_empty() {
            let names = engines.into_iter().collect::<Vec<_>>().join("、");
            let _ = writeln!(report, "- 执行引擎 {names}");
        }
        if let Some(error) = finished
            .details
            .as_ref()
            .and_then(|d| d.get("diagnostic_error"))
        {
            if let (Some(stage), Some(code)) = (
                error.get("stage").and_then(serde_json::Value::as_str),
                error.get("code").and_then(serde_json::Value::as_str),
            ) {
                if let Some(stage) = safe_stage(stage).filter(|_| is_token(code)) {
                    let _ = writeln!(
                        report,
                        "- 关键失败 `{stage}` / `{code}` · {} · {}",
                        reason_label(code),
                        source_site(finished.menu_id.as_deref(), stage)
                    );
                }
            }
        }
        if let Some(counts) = finished
            .details
            .as_ref()
            .and_then(|d| d.get("diagnostic_counts"))
        {
            for (key, label) in [
                ("selected", "选中文件"),
                ("succeeded", "文件成功"),
                ("skipped", "文件跳过"),
                ("failed", "文件失败"),
                ("tasks_succeeded", "任务成功"),
                ("tasks_skipped", "任务跳过"),
                ("tasks_failed", "任务失败"),
                ("saved_workbooks", "保存工作簿"),
                ("matched_sheets", "工作表规则命中次数"),
                ("archive_copied", "复制文件数"),
                ("archive_invalid", "无效归档项"),
                ("sheets_succeeded", "工作表成功"),
                ("rows_written", "写入行数"),
                ("appended_rows", "追加行数"),
                ("duplicate_rows", "过滤重复行"),
            ] {
                if let Some(value) = counts.get(key).and_then(serde_json::Value::as_u64) {
                    let _ = writeln!(report, "- {label} {value}");
                }
            }
        }
        if !self.findings.is_empty() {
            let _ = writeln!(report, "\n## 异常与定位\n");
            for ((stage, code), finding) in &self.findings {
                let _ = writeln!(
                    report,
                    "- `{stage}` / `{code}` · {} 次 · {} · {}",
                    finding.count,
                    reason_label(code),
                    source_site(finished.menu_id.as_deref(), stage)
                );
                if !finding.locations.is_empty() {
                    let _ = writeln!(report, "  - {}", finding.locations.join("；"));
                }
            }
            if self.additional_findings != 0 {
                let _ = writeln!(
                    report,
                    "- 其他诊断事件 {} 条，见同编号 JSONL",
                    self.additional_findings
                );
            }
        }
        if !self.timings.is_empty() {
            let mut sorted = self.timings.iter().collect::<Vec<_>>();
            sorted.sort_by_key(|(_, timing)| std::cmp::Reverse(timing.total_ms));
            report.push_str("\n## 已采集阶段耗时\n\n| 阶段 | 次数 | 累计 ms | 最慢 ms | 最慢输入 |\n|---|---:|---:|---:|---|\n");
            for (stage, timing) in sorted {
                let input = timing
                    .file_index
                    .map(|index| format!("文件 #{index}"))
                    .unwrap_or_default();
                let _ = writeln!(
                    report,
                    "| `{stage}` | {} | {} | {} | {input} |",
                    timing.count, timing.total_ms, timing.slowest_ms
                );
            }
            report.push_str("\n阶段耗时可重叠，整批耗时以上方记录为准。\n");
        }
        report
    }
}

fn is_token(value: &str) -> bool {
    !value.is_empty()
        && value.len() <= 72
        && value
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || matches!(b, b'_' | b'-' | b'.'))
}

fn safe_stage(stage: &str) -> Option<&str> {
    match stage {
        "读取配置" => Some("configuration_read"),
        "读取源文件" => Some("source_read"),
        "复制工作表" => Some("sheet_copy"),
        "修改工作簿" => Some("workbook_modify"),
        "保存输出" => Some("output_write"),
        _ => is_token(stage).then_some(stage),
    }
}

fn is_cell_location(value: &str) -> bool {
    fn is_cell(value: &str) -> bool {
        let value = value.strip_prefix('$').unwrap_or(value);
        let columns = value.bytes().take_while(u8::is_ascii_uppercase).count();
        if !(1..=3).contains(&columns) {
            return false;
        }
        let (column, row) = value.split_at(columns);
        let index = column.bytes().fold(0u32, |offset, letter| {
            offset * 26 + u32::from(letter - b'A' + 1)
        });
        let row = row.strip_prefix('$').unwrap_or(row);
        index <= 16_384
            && !row.is_empty()
            && row.len() <= 7
            && row.bytes().all(|b| b.is_ascii_digit())
            && row
                .parse::<u32>()
                .is_ok_and(|row| (1..=1_048_576).contains(&row))
    }
    value.split_once(':').map_or_else(
        || is_cell(value),
        |(first, last)| is_cell(first) && is_cell(last),
    )
}

fn safe_status(status: &str) -> &str {
    if is_token(status) {
        status
    } else {
        "unknown"
    }
}

/// Classify the innermost error without copying its path, values or message
/// into the shareable report. Local developer logs can carry more context.
pub fn diagnostic_code(cause: &str) -> Option<&'static str> {
    let lower = cause.to_ascii_lowercase();
    let match_any = |patterns: &[&str]| patterns.iter().any(|pattern| lower.contains(pattern));
    if match_any(&["external path grammar", "外部链接路径"]) {
        Some("XLS_EXTERNAL_PATH_UNSUPPORTED")
    } else if match_any(&[
        "custom name flags/macro metadata",
        "unbound/ambiguous shared formula",
    ]) {
        Some("XLS_FORMULA_METADATA_UNSUPPORTED")
    } else if match_any(&[
        "bounded 3d expression",
        "formula loss",
        "仅保留缓存",
        "公式文本发生变化",
    ]) {
        Some("FORMULA_PRESERVATION_FAILED")
    } else if match_any(&["重算未应用，保留原有缓存", "未支持的公式或引用，保留原缓存"]) {
        Some("FORMULA_RECALC_CACHE_RETAINED")
    } else if match_any(&[
        "header_mismatch",
        "表头不一致",
        "行区域不一致",
        "row header mismatch",
    ]) {
        Some("HEADER_MISMATCH")
    } else if match_any(&["表结构区域不匹配", "表结构校验未通过"]) {
        Some("RANGE_STRUCTURE_MISMATCH")
    } else if match_any(&["没有可写入的目标"]) {
        Some("TIMELINE_TARGET_NOT_CONFIGURED")
    } else if match_any(&["未识别日期"]) {
        Some("ARCHIVE_DATE_UNRECOGNIZED")
    } else if match_any(&["未识别类型"]) {
        Some("ARCHIVE_TYPE_UNRECOGNIZED")
    } else if match_any(&["跳过：非文件"]) {
        Some("INPUT_NOT_FILE")
    } else if match_any(&["后缀被排除", "后缀不在归档范围"]) {
        Some("ARCHIVE_EXTENSION_FILTERED")
    } else if match_any(&["目标路径为空", "计划状态不可执行", "归档计划缺少有效源文件快照"]) {
        Some("ARCHIVE_PLAN_INVALID")
    } else if match_any(&["源文件与目标路径相同"]) {
        Some("ARCHIVE_SOURCE_EQUALS_TARGET")
    } else if match_any(&[
        "target changed",
        "snapshot mismatch",
        "目标工作簿在",
        "源文件在处理期间",
        "源文件在规划后已改变",
    ]) {
        Some("SOURCE_CHANGED")
    } else if match_any(&[
        "permission denied",
        "access is denied",
        "拒绝访问",
        "os error 32",
        "sharing violation",
    ]) {
        Some("FILE_ACCESS_DENIED")
    } else if match_any(&["timed out", "timeout", "处理超时"]) {
        Some("ENGINE_TIMEOUT")
    } else if match_any(&[
        "file not found",
        "no such file",
        "找不到指定",
        "missing file",
        "源文件不存在",
    ]) {
        Some("FILE_MISSING")
    } else if match_any(&["invalid zip", "calamine", "readvalue", "无法读取工作簿"]) {
        Some("WORKBOOK_READ_FAILED")
    } else if match_any(&["hresult", "pywintypes", "com exception"]) {
        Some("OFFICE_COM_FAILED")
    } else {
        None
    }
}

fn reason_label(code: &str) -> &str {
    match code {
        "XLS_EXTERNAL_PATH_UNSUPPORTED" => "旧 XLS 的外部路径格式超出直连支持范围",
        "XLS_FORMULA_METADATA_UNSUPPORTED" => "旧 XLS 的公式绑定或名称记录无法安全展开",
        "FORMULA_PRESERVATION_FAILED" => "公式解析或保留校验失败",
        "FORMULA_RECALC_CACHE_RETAINED" => "所用引擎未完成重算，保留已有缓存",
        "HEADER_MISMATCH" => "模板、源表或目标表的表头校验未通过",
        "RANGE_STRUCTURE_MISMATCH" => "模板与源表的校验区域结构不同",
        "TIMELINE_TARGET_NOT_CONFIGURED" => "规则启用了目标写入，目标工作簿路径或工作表配置缺失",
        "ARCHIVE_DATE_UNRECOGNIZED" => "文件名中找不到可归档的年月",
        "ARCHIVE_TYPE_UNRECOGNIZED" => "文件名没有命中已配置的分类关键字",
        "INPUT_NOT_FILE" => "所选输入不是文件",
        "CONFIG_READ_FAILED" => "无法读取打印或操作配置",
        "EXCEL_READ_FAILED" => "无法读取源工作簿",
        "SHEET_COPY_FAILED" => "无法复制工作表",
        "EXCEL_MODIFY_FAILED" => "工作簿修改操作失败",
        "OUTPUT_WRITE_FAILED" => "无法保存输出文件",
        "ARCHIVE_EXTENSION_FILTERED" => "文件后缀被当前归档规则排除",
        "ARCHIVE_PLAN_INVALID" => "归档计划缺少有效目标、状态或源文件快照",
        "ARCHIVE_SOURCE_EQUALS_TARGET" => "归档目标与源文件路径相同",
        "NO_MATCHING_COMMENT_SHEET" => "找不到可用的同名批注模板或兜底模板",
        "INCOMPLETE_COMMENT_REGION" => "模板缺少成对的行区域或列区域批注",
        "CONVERSION_ENGINE_REJECTED" => "所选引擎拒绝输入，查看后续路由和本地错误链",
        "SOURCE_CHANGED" => "读取后的源文件或目标快照发生变化",
        "FILE_ACCESS_DENIED" => "文件占用或访问权限错误",
        "ENGINE_TIMEOUT" => "执行引擎超时",
        "FILE_MISSING" => "文件或依赖组件缺失",
        "WORKBOOK_READ_FAILED" => "工作簿容器或单元格解析失败",
        "OFFICE_COM_FAILED" => "Office COM 操作失败",
        "NEEDS_ATTENTION" => "业务异常或跳过，详见本地 JSONL",
        _ => "按错误码查看同一运行的本地 JSONL",
    }
}

fn source_site(menu: Option<&str>, stage: &str) -> &'static str {
    if stage == "configuration_read" || stage == "configuration" {
        return "`config` / `config_admin`";
    }
    match menu {
        Some("1-1" | "1-6" | "1-7") => "`timeline_ops`",
        Some("1-2" | "1-3" | "1-4" | "1-5") => "`summary_ops`",
        Some("1-8") => "`excel_summary`",
        Some("2-1" | "2-2" | "2-3" | "2-4") => "`dedup_ops`",
        Some("3-1" | "3-3") => "`print_ops` / `static_print_engines`",
        Some("4-1") => "`batch_rename`",
        Some("4-2" | "4-3") => "`file_sort_prefix` / `batch_rename`",
        Some("4-4") => "`conversion` / `conversion_engine` / `independent_xls`",
        Some("4-5") => "`sheet_rename`",
        Some("4-6") => "`submission_check`",
        Some("4-7") => "`excel_open_repair_batch`",
        Some("5-1" | "5-3" | "5-7") => "`batch_ops`",
        Some("5-2") => "`institution_normalize`",
        Some("5-4") => "`fx_header`",
        Some("5-5") => "`region_sum`",
        Some("5-6") => "`sheet_extract`",
        Some(menu) if menu.starts_with("6-") => "`archive_ops`",
        Some("7-1" | "7-2") => "`config_admin` / `config`",
        Some("7-3" | "7-4" | "7-5") => "`quick`",
        _ => "按功能和阶段定位本地事件",
    }
}
