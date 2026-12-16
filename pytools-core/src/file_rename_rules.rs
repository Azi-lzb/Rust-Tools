//! Configuration-driven general-purpose batch rename (menu 4-8 / CLI
//! `rename-rules`).
//!
//! The feature lives in its own worksheet (`批量重命名`) and is separate from
//! the institution mapping in `重命名配置` and from the legacy ordered
//! filename fragment mapping. The worksheet has two blocks side by side:
//! the left block is the rule library (one reusable rule per row) and the
//! right block defines `规则组` rows whose `执行规则` cell lists library rule
//! names in execution order. A run selects one group and one replacement
//! scope, builds a complete rename plan, and only then applies the plan with
//! no-replace renames.

use anyhow::{Context, Result, bail};
use chrono::Local;
use excel_reader::{SheetDump, read_workbook, uses_1904_date_system};
use excel_writer::{Color, Format, FormatAlign, FormatBorder, Workbook};
use regex::{NoExpand, Regex, RegexBuilder};
use serde::Serialize;
use serde_json::Value;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::fs;
use std::io;
use std::path::{Path, PathBuf};
use std::time::{SystemTime, UNIX_EPOCH};

pub const RENAME_SHEET: &str = "批量重命名";

const RULE_HEADERS: &[&str] = &[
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
const GROUP_HEADERS: &[&str] = &["规则组", "组是否启用", "执行规则", "组备注"];

fn filesystem_is_case_insensitive() -> bool {
    cfg!(windows)
}

fn path_key(path: &Path) -> String {
    let text = path.to_string_lossy();
    if filesystem_is_case_insensitive() {
        text.to_lowercase()
    } else {
        text.into_owned()
    }
}

fn name_key(name: &str) -> String {
    if filesystem_is_case_insensitive() {
        name.to_lowercase()
    } else {
        name.to_owned()
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum RenameScope {
    Stem,
    Extension,
    FullName,
    FolderName,
}

impl RenameScope {
    pub fn parse(raw: &str) -> Option<Self> {
        match raw.trim().to_ascii_lowercase().as_str() {
            "stem" | "filename" | "file-name" | "name" | "文件名" | "仅文件名" => Some(Self::Stem),
            "extension" | "ext" | "扩展名" | "仅扩展名" => Some(Self::Extension),
            "full" | "fullname" | "full_name" | "full-name" | "全名" => Some(Self::FullName),
            "folder" | "foldername" | "folder_name" | "folder-name" | "文件夹" | "文件夹名" => {
                Some(Self::FolderName)
            }
            _ => None,
        }
    }

    pub fn cli_name(self) -> &'static str {
        match self {
            Self::Stem => "stem",
            Self::Extension => "extension",
            Self::FullName => "full",
            Self::FolderName => "folder",
        }
    }

    pub fn label(self) -> &'static str {
        match self {
            Self::Stem => "仅文件名（不含扩展名）",
            Self::Extension => "仅扩展名",
            Self::FullName => "全名（含扩展名）",
            Self::FolderName => "文件夹名",
        }
    }

    pub fn targets_folders(self) -> bool {
        matches!(self, Self::FolderName)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum CaseTransform {
    Lower,
    Upper,
    Title,
    Sentence,
}

impl CaseTransform {
    pub fn label(self) -> &'static str {
        match self {
            Self::Lower => "转小写",
            Self::Upper => "转大写",
            Self::Title => "单词首字母大写",
            Self::Sentence => "句首大写",
        }
    }

    /// Apply Unicode-aware, locale-independent case conversion to the whole
    /// scoped string.
    pub fn apply(self, text: &str) -> String {
        match self {
            Self::Lower => text.to_lowercase(),
            Self::Upper => text.to_uppercase(),
            Self::Title => title_case(text),
            Self::Sentence => sentence_case(text),
        }
    }
}

fn title_case(text: &str) -> String {
    let mut result = String::with_capacity(text.len());
    let mut word_start = true;
    for character in text.chars() {
        if character.is_alphanumeric() {
            if character.is_alphabetic() && word_start {
                result.extend(character.to_uppercase());
            } else {
                result.extend(character.to_lowercase());
            }
            word_start = false;
        } else {
            result.push(character);
            // Apostrophes stay inside a word (don't -> Don't); other
            // separators start a new word.
            if !matches!(character, '\'' | '\u{2019}') {
                word_start = true;
            }
        }
    }
    result
}

fn sentence_case(text: &str) -> String {
    let mut result = String::with_capacity(text.len());
    let mut capitalized = false;
    for character in text.chars() {
        if !capitalized && character.is_alphabetic() {
            result.extend(character.to_uppercase());
            capitalized = true;
        } else {
            result.extend(character.to_lowercase());
        }
    }
    result
}

#[derive(Debug, Clone)]
enum ReplaceMatcher {
    Literal(String),
    LiteralInsensitive(Regex),
    Regex(Regex),
}

#[derive(Debug, Clone)]
enum RuleAction {
    Replace {
        matcher: ReplaceMatcher,
        replacement: String,
    },
    Case(CaseTransform),
}

impl RuleAction {
    fn apply(&self, text: &str) -> String {
        match self {
            Self::Replace {
                matcher,
                replacement,
            } => match matcher {
                ReplaceMatcher::Literal(find) => text.replace(find.as_str(), replacement),
                ReplaceMatcher::LiteralInsensitive(regex) => regex
                    .replace_all(text, NoExpand(replacement.as_str()))
                    .into_owned(),
                ReplaceMatcher::Regex(regex) => regex
                    .replace_all(text, replacement.as_str())
                    .into_owned(),
            },
            Self::Case(mode) => mode.apply(text),
        }
    }
}

#[derive(Debug, Clone)]
pub struct RenameRule {
    pub row: usize,
    pub name: String,
    pub description: String,
    pub extensions: Vec<String>,
    action: RuleAction,
}

#[derive(Debug, Clone)]
pub struct RenameRuleSet {
    pub name: String,
    pub enabled: bool,
    pub rules: Vec<RenameRule>,
    /// Ordered rule names from the group's `执行规则` cell. For a disabled
    /// group the rules are not resolved or compiled yet.
    pub rule_names: Vec<String>,
}

impl RenameRuleSet {
    fn applies_to_entry(&self, rule: &RenameRule, is_folder: bool, extension: Option<&str>) -> bool {
        if rule.extensions.is_empty() {
            return true;
        }
        if is_folder {
            return false;
        }
        let extension = extension.unwrap_or_default().to_lowercase();
        rule.extensions.iter().any(|item| item == &extension)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum RenameRowStatus {
    Pending,
    Renamed,
    Unchanged,
    Conflict,
    Invalid,
    Skipped,
    Failed,
}

impl RenameRowStatus {
    pub fn code(self) -> &'static str {
        match self {
            Self::Pending => "pending",
            Self::Renamed => "renamed",
            Self::Unchanged => "unchanged",
            Self::Conflict => "conflict",
            Self::Invalid => "invalid",
            Self::Skipped => "skipped",
            Self::Failed => "failed",
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
pub struct RenamePlanRow {
    pub source_path: String,
    pub original_name: String,
    pub new_name: String,
    pub status: RenameRowStatus,
    pub reason: String,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize)]
pub struct RenamePlanCounts {
    pub total: usize,
    pub pending: usize,
    pub renamed: usize,
    pub unchanged: usize,
    pub conflict: usize,
    pub invalid: usize,
    pub skipped: usize,
    pub failed: usize,
}

#[derive(Debug, Clone, Serialize)]
pub struct RenamePlan {
    pub rule_set: String,
    pub rule_count: usize,
    pub rule_names: Vec<String>,
    pub scope: RenameScope,
    pub rows: Vec<RenamePlanRow>,
}

impl RenamePlan {
    pub fn counts(&self) -> RenamePlanCounts {
        let mut counts = RenamePlanCounts {
            total: self.rows.len(),
            ..RenamePlanCounts::default()
        };
        for row in &self.rows {
            match row.status {
                RenameRowStatus::Pending => counts.pending += 1,
                RenameRowStatus::Renamed => counts.renamed += 1,
                RenameRowStatus::Unchanged => counts.unchanged += 1,
                RenameRowStatus::Conflict => counts.conflict += 1,
                RenameRowStatus::Invalid => counts.invalid += 1,
                RenameRowStatus::Skipped => counts.skipped += 1,
                RenameRowStatus::Failed => counts.failed += 1,
            }
        }
        counts
    }
}

/// Read every rule group from the `批量重命名` worksheet. The left block is the
/// rule library; only enabled library rules are compiled. The right block
/// defines groups whose ordered `执行规则` names are resolved to enabled
/// library rules (a disabled group is returned without resolving its names).
pub fn load_rename_rule_sets(config_path: impl AsRef<Path>) -> Result<Vec<RenameRuleSet>> {
    let config_path = config_path.as_ref();
    let workbook = read_workbook(config_path)
        .with_context(|| format!("read configuration workbook {}", config_path.display()))?;
    let sheet = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name == RENAME_SHEET)
        .with_context(|| {
            format!(
                "配置缺少工作表「{RENAME_SHEET}」；请运行配置修复或手工新增该表"
            )
        })?;
    let date_1904 = uses_1904_date_system(config_path).unwrap_or(false);
    parse_rule_sets(sheet, date_1904)
}

fn parse_rule_sets(sheet: &SheetDump, date_1904: bool) -> Result<Vec<RenameRuleSet>> {
    let headers = header_columns(sheet);
    for required in RULE_HEADERS.iter().chain(GROUP_HEADERS.iter()) {
        if !headers.contains_key(*required) {
            bail!(
                "工作表「{RENAME_SHEET}」缺少列「{required}」；请运行配置修复或手工补齐表头（左侧规则库与右侧规则组表头）"
            );
        }
    }
    let max_row = sheet
        .values
        .keys()
        .filter_map(|address| parse_cell_address(address).map(|(_, row)| row))
        .max()
        .unwrap_or(1);
    let raw = |header: &str, row_number: usize| -> String {
        let column = headers[header];
        sheet
            .values
            .get(&cell_address(column, row_number))
            .map(|value| cell_raw_text(Some(value), date_1904))
            .unwrap_or_default()
    };
    let mut rule_rows: HashMap<String, usize> = HashMap::new();
    let mut disabled_rules: HashMap<String, usize> = HashMap::new();
    let mut enabled_rules: HashMap<String, RenameRule> = HashMap::new();
    for row_number in 2..=max_row {
        if !RULE_HEADERS
            .iter()
            .any(|header| !raw(header, row_number).trim().is_empty())
        {
            continue;
        }
        let rule_name = raw("规则名称", row_number).trim().to_owned();
        if rule_name.is_empty() {
            bail!(
                "工作表「{RENAME_SHEET}」第{row_number}行缺少规则名称（左侧规则库）"
            );
        }
        if let Some(previous) = rule_rows.get(&rule_name) {
            bail!(
                "工作表「{RENAME_SHEET}」规则名称「{rule_name}」重复：第{previous}行与第{row_number}行；请保证规则库中的规则名称唯一"
            );
        }
        rule_rows.insert(rule_name.clone(), row_number);
        let enabled = parse_enabled(
            &raw("是否启用", row_number),
            &format!("工作表「{RENAME_SHEET}」第{row_number}行「是否启用」"),
        )?;
        if enabled {
            let rule = parse_rule_definition(
                |header| raw(header, row_number),
                row_number,
                &rule_name,
            )?;
            enabled_rules.insert(rule_name.clone(), rule);
        } else {
            disabled_rules.insert(rule_name, row_number);
        }
    }
    let mut groups: Vec<RenameRuleSet> = Vec::new();
    let mut group_rows: HashMap<String, usize> = HashMap::new();
    for row_number in 2..=max_row {
        if !GROUP_HEADERS
            .iter()
            .any(|header| !raw(header, row_number).trim().is_empty())
        {
            continue;
        }
        let group_name = raw("规则组", row_number).trim().to_owned();
        if group_name.is_empty() {
            bail!(
                "工作表「{RENAME_SHEET}」第{row_number}行缺少规则组名称（右侧规则组配置）"
            );
        }
        if let Some(previous) = group_rows.get(&group_name) {
            bail!(
                "工作表「{RENAME_SHEET}」规则组「{group_name}」重复：第{previous}行与第{row_number}行；请保证规则组名称唯一"
            );
        }
        group_rows.insert(group_name.clone(), row_number);
        let enabled = parse_enabled(
            &raw("组是否启用", row_number),
            &format!("工作表「{RENAME_SHEET}」第{row_number}行「组是否启用」"),
        )?;
        let rule_names = split_rule_names(&raw("执行规则", row_number));
        if enabled && rule_names.is_empty() {
            bail!(
                "工作表「{RENAME_SHEET}」第{row_number}行规则组「{group_name}」已启用，但「执行规则」为空；请按顺序填写规则库中的规则名称"
            );
        }
        let mut rules = Vec::with_capacity(rule_names.len());
        if enabled {
            for rule_name in &rule_names {
                if let Some(rule) = enabled_rules.get(rule_name) {
                    rules.push(rule.clone());
                } else if let Some(library_row) = disabled_rules.get(rule_name) {
                    bail!(
                        "工作表「{RENAME_SHEET}」第{row_number}行规则组「{group_name}」引用了未启用的规则「{rule_name}」（规则库第{library_row}行）；请先把规则库该行的「是否启用」改为 是，或从「执行规则」中移除"
                    );
                } else {
                    bail!(
                        "工作表「{RENAME_SHEET}」第{row_number}行规则组「{group_name}」引用了不存在的规则「{rule_name}」；请检查规则库中的规则名称（完全一致）"
                    );
                }
            }
        }
        groups.push(RenameRuleSet {
            name: group_name,
            enabled,
            rules,
            rule_names,
        });
    }
    Ok(groups)
}

fn parse_enabled(raw: &str, label: &str) -> Result<bool> {
    match raw.trim().to_lowercase().as_str() {
        "" | "是" | "y" | "yes" | "true" | "1" | "启用" => Ok(true),
        "否" | "n" | "no" | "false" | "0" | "停用" | "禁用" => Ok(false),
        other => bail!(
            "{label}无法识别：{other}（支持留空=启用，或 是/否、Y/N、1/0、true/false）"
        ),
    }
}

fn split_rule_names(raw: &str) -> Vec<String> {
    raw.replace("->", ";")
        .replace('→', ";")
        .replace(['；', '，', '\n', '\r'], ";")
        .replace(',', ";")
        .split(';')
        .map(str::trim)
        .filter(|name| !name.is_empty())
        .map(str::to_owned)
        .collect()
}

fn parse_rule_definition<F>(raw: F, row_number: usize, rule_name: &str) -> Result<RenameRule>
where
    F: Fn(&str) -> String,
{
    let operation_text = raw("操作").trim().to_lowercase();
    let operation_kind = match operation_text.as_str() {
        "" | "替换" | "替换文本" | "文本替换" | "replace" => "replace",
        "转小写" | "小写" | "lowercase" | "lower" => "lower",
        "转大写" | "大写" | "uppercase" | "upper" => "upper",
        "单词首字母大写" | "每个单词首字母大写" | "标题大写" | "titlecase" | "title" => "title",
        "句首大写" | "句子首字母大写" | "sentencecase" | "sentence" => "sentence",
        other => bail!(
            "工作表「{RENAME_SHEET}」第{row_number}行规则「{rule_name}」的「操作」不支持：{other}（支持：替换、转小写、转大写、单词首字母大写、句首大写）"
        ),
    };
    let extensions = parse_extensions(&raw("适用后缀"));
    let (action, description) = match operation_kind {
        "replace" => {
            let find = raw("查找");
            if find.is_empty() {
                bail!(
                    "工作表「{RENAME_SHEET}」第{row_number}行规则「{rule_name}」的「查找」为空；替换规则必须填写查找内容"
                );
            }
            // `\x20` keeps space-based replacements visible and safe even if
            // a writer trims whitespace-only cells. Regular expression
            // searches already accept `\x20` natively.
            let replacement = raw("替换").replace("\\x20", " ");
            let mode_text = raw("匹配方式").trim().to_lowercase();
            let regex_mode = match mode_text.as_str() {
                "" | "普通" | "字面" | "文本" | "literal" => false,
                "正则" | "正则表达式" | "regex" => true,
                other => bail!(
                    "工作表「{RENAME_SHEET}」第{row_number}行规则「{rule_name}」的「匹配方式」不支持：{other}（支持：普通、正则）"
                ),
            };
            let case_text = raw("区分大小写").trim().to_lowercase();
            let case_sensitive = match case_text.as_str() {
                "" | "否" | "不区分" | "n" | "no" | "false" | "0" | "不区分大小写" => false,
                "是" | "区分" | "y" | "yes" | "true" | "1" | "区分大小写" => true,
                other => bail!(
                    "工作表「{RENAME_SHEET}」第{row_number}行规则「{rule_name}」的「区分大小写」无法识别：{other}（支持留空=不区分，或 是/否、Y/N、1/0、true/false）"
                ),
            };
            let matcher = if regex_mode {
                let regex = RegexBuilder::new(&find)
                    .case_insensitive(!case_sensitive)
                    .build()
                    .with_context(|| {
                        format!(
                            "工作表「{RENAME_SHEET}」第{row_number}行 规则「{rule_name}」的正则无法编译：{find}"
                        )
                    })?;
                ReplaceMatcher::Regex(regex)
            } else if case_sensitive {
                ReplaceMatcher::Literal(find.clone())
            } else {
                let regex = RegexBuilder::new(&regex::escape(&find))
                    .case_insensitive(true)
                    .build()
                    .with_context(|| {
                        format!(
                            "工作表「{RENAME_SHEET}」第{row_number}行 规则「{rule_name}」的字面匹配无法编译"
                        )
                    })?;
                ReplaceMatcher::LiteralInsensitive(regex)
            };
            let mode_label = if regex_mode { "正则" } else { "普通" };
            let case_label = if case_sensitive {
                "区分大小写"
            } else {
                "不区分大小写"
            };
            let mut description = if regex_mode {
                format!("正则替换 \"{find}\" → \"{replacement}\"（{case_label}）")
            } else {
                format!("{mode_label}替换 \"{find}\" → \"{replacement}\"（{case_label}）")
            };
            if !extensions.is_empty() {
                description.push_str(&format!("，适用后缀：{}", extensions.join(";")));
            }
            (
                RuleAction::Replace {
                    matcher,
                    replacement,
                },
                description,
            )
        }
        case_kind => {
            let transform = match case_kind {
                "lower" => CaseTransform::Lower,
                "upper" => CaseTransform::Upper,
                "title" => CaseTransform::Title,
                "sentence" => CaseTransform::Sentence,
                _ => unreachable!("validated case operation"),
            };
            let mut description = transform.label().to_owned();
            if !extensions.is_empty() {
                description.push_str(&format!("，适用后缀：{}", extensions.join(";")));
            }
            (RuleAction::Case(transform), description)
        }
    };
    Ok(RenameRule {
        row: row_number,
        name: rule_name.to_owned(),
        description,
        extensions,
        action,
    })
}

fn parse_extensions(raw: &str) -> Vec<String> {
    let mut extensions = Vec::new();
    for token in raw
        .replace(['；', '，'], ";")
        .split([';', ',', ' ', '\t', '\r', '\n'])
    {
        let token = token.trim().trim_start_matches('*').trim_start_matches('.');
        if token.is_empty() {
            continue;
        }
        let token = token.to_lowercase();
        if !extensions.contains(&token) {
            extensions.push(token);
        }
    }
    extensions
}

fn header_columns(sheet: &SheetDump) -> HashMap<String, usize> {
    let mut entries = Vec::new();
    for (address, value) in &sheet.values {
        let Some((column, row)) = parse_cell_address(address) else {
            continue;
        };
        if row != 1 {
            continue;
        }
        let header = cell_raw_text(Some(value), false).trim().to_owned();
        if header.is_empty() {
            continue;
        }
        entries.push((column, header));
    }
    entries.sort_by_key(|(column, _)| *column);
    let mut columns = HashMap::new();
    for (column, header) in entries {
        columns.entry(header).or_insert(column);
    }
    columns
}

fn cell_address(mut column: usize, row: usize) -> String {
    let mut letters = String::new();
    while column > 0 {
        let remainder = (column - 1) % 26;
        letters.insert(0, char::from(b'A' + remainder as u8));
        column = (column - 1) / 26;
    }
    format!("{letters}{row}")
}

fn parse_cell_address(address: &str) -> Option<(usize, usize)> {
    let split = address.bytes().take_while(u8::is_ascii_alphabetic).count();
    if split == 0 || split == address.len() {
        return None;
    }
    let mut column = 0usize;
    for byte in address[..split].bytes() {
        column = column.checked_mul(26)? + usize::from(byte.to_ascii_uppercase() - b'A' + 1);
    }
    let row = address[split..].parse::<usize>().ok()?;
    (row > 0 && column > 0).then_some((column, row))
}

fn cell_raw_text(value: Option<&Value>, date_1904: bool) -> String {
    let Some(value) = value else {
        return String::new();
    };
    let Some(kind) = value.get("type").and_then(Value::as_str) else {
        return value.as_str().unwrap_or_default().to_owned();
    };
    let Some(data) = value.get("value") else {
        return String::new();
    };
    match kind {
        "string" | "datetime_iso" | "duration_iso" | "error" => {
            data.as_str().unwrap_or_default().to_owned()
        }
        "boolean" => data
            .as_bool()
            .map(|value| if value { "True" } else { "False" }.to_owned())
            .unwrap_or_default(),
        "integer" => data
            .as_i64()
            .map(|number| number.to_string())
            .unwrap_or_default(),
        "datetime_serial" => data
            .as_f64()
            .and_then(|serial| {
                const DAYS_1904_TO_1900: f64 = 1462.0;
                let serial = if date_1904 && serial >= 1.0 {
                    serial + DAYS_1904_TO_1900
                } else {
                    serial
                };
                crate::summary_ops::python_datetime_serial_text(serial)
            })
            .unwrap_or_default(),
        "number" => data
            .as_f64()
            .filter(|number| number.is_finite())
            .map(|number| {
                if number.fract() == 0.0 {
                    format!("{number:.0}")
                } else {
                    number.to_string()
                }
            })
            .unwrap_or_default(),
        _ => String::new(),
    }
}

/// Expand CLI/selection paths into the entries targeted by a rename scope.
/// The selected root folder itself is renamed only when
/// `include_given_folders` is true; its children are always eligible when
/// scanning a folder.
pub fn collect_rename_targets(
    scope: RenameScope,
    paths: &[PathBuf],
    recursive: bool,
    include_given_folders: bool,
) -> Result<Vec<PathBuf>> {
    let mut targets = Vec::new();
    if scope.targets_folders() {
        for path in paths {
            let metadata = fs::symlink_metadata(path)
                .with_context(|| format!("读取路径失败：{}", path.display()))?;
            if metadata.file_type().is_symlink() {
                bail!("文件夹名范围不处理符号链接：{}", path.display());
            }
            if !metadata.is_dir() {
                bail!("文件夹名范围需要文件夹路径：{}", path.display());
            }
            if include_given_folders {
                targets.push(path.clone());
                if recursive {
                    collect_child_folders(path, true, &mut targets)?;
                }
            } else {
                collect_child_folders(path, recursive, &mut targets)?;
            }
        }
    } else {
        for path in paths {
            let metadata = match fs::symlink_metadata(path) {
                Ok(metadata) => metadata,
                Err(_) => {
                    // Let the planner report the missing entry per path.
                    targets.push(path.clone());
                    continue;
                }
            };
            if metadata.file_type().is_symlink() {
                targets.push(path.clone());
            } else if metadata.is_file() {
                targets.push(path.clone());
            } else if metadata.is_dir() {
                collect_files(path, recursive, &mut targets)?;
            } else {
                targets.push(path.clone());
            }
        }
    }
    let mut seen = HashSet::new();
    targets.retain(|path| seen.insert(path_key(path)));
    targets.sort_by_key(|path| path_key(path));
    Ok(targets)
}

fn collect_child_folders(parent: &Path, recursive: bool, targets: &mut Vec<PathBuf>) -> Result<()> {
    let mut entries = fs::read_dir(parent)
        .with_context(|| format!("读取文件夹失败：{}", parent.display()))?
        .map(|entry| entry.map(|entry| entry.path()))
        .collect::<io::Result<Vec<_>>>()?;
    entries.sort_by_key(|path| path_key(path));
    for entry in entries {
        let metadata = fs::symlink_metadata(&entry)
            .with_context(|| format!("读取路径属性失败：{}", entry.display()))?;
        if metadata.file_type().is_symlink() {
            continue;
        }
        if metadata.is_dir() {
            targets.push(entry.clone());
            if recursive {
                collect_child_folders(&entry, true, targets)?;
            }
        }
    }
    Ok(())
}

fn collect_files(folder: &Path, recursive: bool, targets: &mut Vec<PathBuf>) -> Result<()> {
    let mut entries = fs::read_dir(folder)
        .with_context(|| format!("读取文件夹失败：{}", folder.display()))?
        .map(|entry| entry.map(|entry| entry.path()))
        .collect::<io::Result<Vec<_>>>()?;
    entries.sort_by_key(|path| path_key(path));
    for entry in entries {
        let metadata = fs::symlink_metadata(&entry)
            .with_context(|| format!("读取路径属性失败：{}", entry.display()))?;
        if metadata.file_type().is_symlink() {
            continue;
        }
        if metadata.is_file() {
            let is_office_lock = entry
                .file_name()
                .map(|name| name.to_string_lossy().starts_with("~$"))
                .unwrap_or(false);
            if !is_office_lock {
                targets.push(entry);
            }
        } else if recursive && metadata.is_dir() {
            collect_files(&entry, true, targets)?;
        }
    }
    Ok(())
}

/// Compute the complete rename plan without touching the filesystem.
pub fn build_rename_plan(
    rule_set: &RenameRuleSet,
    scope: RenameScope,
    paths: &[PathBuf],
) -> RenamePlan {
    let mut plan = RenamePlan {
        rule_set: rule_set.name.clone(),
        rule_count: rule_set.rules.len(),
        rule_names: rule_set.rule_names.clone(),
        scope,
        rows: Vec::new(),
    };
    let mut seen_sources = HashSet::new();
    for path in paths {
        if !seen_sources.insert(path_key(path)) {
            continue;
        }
        plan.rows.push(plan_one(rule_set, scope, path));
    }
    mark_plan_conflicts(&mut plan);
    plan
}

fn plan_one(rule_set: &RenameRuleSet, scope: RenameScope, path: &Path) -> RenamePlanRow {
    let source_path = path.to_string_lossy().into_owned();
    let original_name = path
        .file_name()
        .and_then(|name| name.to_str())
        .map(str::to_owned)
        .unwrap_or_default();
    let skipped = |reason: String| RenamePlanRow {
        source_path: source_path.clone(),
        original_name: original_name.clone(),
        new_name: String::new(),
        status: RenameRowStatus::Skipped,
        reason,
    };
    let Some(name) = path.file_name().and_then(|name| name.to_str()) else {
        return skipped("文件名不是合法 UTF-8 或无法读取".to_owned());
    };
    let metadata = match fs::symlink_metadata(path) {
        Ok(metadata) => metadata,
        Err(error) => {
            return skipped(format!("路径不存在或无法访问：{error}"));
        }
    };
    if metadata.file_type().is_symlink() {
        return skipped("不处理符号链接".to_owned());
    }
    let is_folder = metadata.is_dir();
    if !is_folder && !metadata.is_file() {
        return skipped("不是普通文件或文件夹".to_owned());
    }
    if scope.targets_folders() != is_folder {
        return skipped(format!("替换范围「{}」与目标类型不匹配", scope.label()));
    }
    let path_buf = Path::new(name);
    let original_extension = if is_folder {
        None
    } else {
        path_buf.extension().and_then(|extension| extension.to_str())
    };
    let original_stem = path_buf
        .file_stem()
        .and_then(|stem| stem.to_str())
        .unwrap_or(name);
    let input_text = match scope {
        RenameScope::Stem => original_stem.to_owned(),
        RenameScope::Extension => original_extension.unwrap_or_default().to_owned(),
        RenameScope::FullName | RenameScope::FolderName => name.to_owned(),
    };
    let mut transformed = input_text;
    for rule in &rule_set.rules {
        if rule_set.applies_to_entry(rule, is_folder, original_extension) {
            transformed = rule.action.apply(&transformed);
        }
    }
    let new_name = match scope {
        RenameScope::Stem => {
            let extension = path_buf
                .extension()
                .and_then(|extension| extension.to_str())
                .map(|extension| format!(".{extension}"))
                .unwrap_or_default();
            format!("{transformed}{extension}")
        }
        RenameScope::Extension => {
            if transformed.is_empty() {
                original_stem.to_owned()
            } else {
                format!("{original_stem}.{transformed}")
            }
        }
        RenameScope::FullName | RenameScope::FolderName => transformed,
    };
    if new_name == name {
        return RenamePlanRow {
            source_path: source_path.clone(),
            original_name: original_name.clone(),
            new_name: String::new(),
            status: RenameRowStatus::Unchanged,
            reason: "规则应用后名称不变".to_owned(),
        };
    }
    if let Err(reason) = validate_new_name(&new_name, cfg!(windows)) {
        return RenamePlanRow {
            source_path: source_path.clone(),
            original_name: original_name.clone(),
            new_name,
            status: RenameRowStatus::Invalid,
            reason,
        };
    }
    RenamePlanRow {
        source_path: source_path.clone(),
        original_name: original_name.clone(),
        new_name,
        status: RenameRowStatus::Pending,
        reason: String::new(),
    }
}

fn validate_new_name(name: &str, windows: bool) -> Result<(), String> {
    if name.is_empty() {
        return Err("新名称为空".to_owned());
    }
    if name == "." || name == ".." {
        return Err("新名称不能为 . 或 ..".to_owned());
    }
    if name.contains('/') || name.contains('\\') || name.contains('\0') {
        return Err("新名称包含路径分隔符或 NUL".to_owned());
    }
    if name.chars().any(char::is_control) {
        return Err("新名称包含控制字符".to_owned());
    }
    if windows {
        if name
            .chars()
            .any(|character| matches!(character, '<' | '>' | ':' | '"' | '|' | '?' | '*'))
        {
            return Err("新名称包含 Windows 非法字符".to_owned());
        }
        if name.ends_with(' ') || name.ends_with('.') {
            return Err("新名称不能以空格或点结尾".to_owned());
        }
        let base = name
            .split('.')
            .next()
            .unwrap_or(name)
            .trim_end_matches(' ')
            .to_ascii_uppercase();
        if is_windows_reserved_name(&base) {
            return Err("新名称是 Windows 保留设备名".to_owned());
        }
        if name.encode_utf16().count() > 255 {
            return Err("新名称过长".to_owned());
        }
    } else if name.len() > 255 {
        return Err("新名称过长".to_owned());
    }
    Ok(())
}

fn is_windows_reserved_name(base: &str) -> bool {
    matches!(base, "CON" | "PRN" | "AUX" | "NUL" | "CONIN$" | "CONOUT$")
        || ["COM", "LPT"].into_iter().any(|prefix| {
            base.strip_prefix(prefix)
                .is_some_and(|suffix| suffix.len() == 1 && suffix.as_bytes()[0].is_ascii_digit() && suffix != "0")
        })
}

fn mark_plan_conflicts(plan: &mut RenamePlan) {
    loop {
        let mut changes: Vec<(usize, RenameRowStatus, String)> = Vec::new();
        let mut targets: HashMap<String, Vec<usize>> = HashMap::new();
        for (index, row) in plan.rows.iter().enumerate() {
            if row.status != RenameRowStatus::Pending {
                continue;
            }
            let source = Path::new(&row.source_path);
            let parent = source.parent().map(path_key).unwrap_or_default();
            let key = format!("{parent}\u{1f}{}", name_key(&row.new_name));
            targets.entry(key).or_default().push(index);
        }
        for indices in targets.values().filter(|indices| indices.len() > 1) {
            let name = plan.rows[indices[0]].new_name.clone();
            for &index in indices {
                changes.push((
                    index,
                    RenameRowStatus::Conflict,
                    format!("多个条目将改名为同一名称「{name}」"),
                ));
            }
        }
        let pending_sources: HashSet<String> = plan
            .rows
            .iter()
            .filter(|row| row.status == RenameRowStatus::Pending)
            .map(|row| path_key(Path::new(&row.source_path)))
            .collect();
        for (index, row) in plan.rows.iter().enumerate() {
            if row.status != RenameRowStatus::Pending {
                continue;
            }
            if changes.iter().any(|(changed, _, _)| *changed == index) {
                continue;
            }
            let source = Path::new(&row.source_path);
            let target = source.with_file_name(&row.new_name);
            let target_key = path_key(&target);
            let same_entry = path_key(source) == target_key;
            match fs::symlink_metadata(&target) {
                Ok(_) => {
                    if same_entry {
                        continue;
                    }
                    if pending_sources.contains(&target_key) {
                        continue;
                    }
                    changes.push((
                        index,
                        RenameRowStatus::Conflict,
                        format!("目标已存在：{}", row.new_name),
                    ));
                }
                Err(error) if error.kind() == io::ErrorKind::NotFound => {}
                Err(error) => changes.push((
                    index,
                    RenameRowStatus::Conflict,
                    format!("无法检查目标是否已存在：{error}"),
                )),
            }
        }
        let mut changed = false;
        for (index, status, reason) in changes {
            if plan.rows[index].status == RenameRowStatus::Pending {
                plan.rows[index].status = status;
                plan.rows[index].reason = reason;
                changed = true;
            }
        }
        if !changed {
            break;
        }
    }
}

/// Apply the pending rows of a plan. Renames happen in the same directory
/// without replacing existing entries. Rows whose target currently exists are
/// staged through a temporary name in that directory first (chains, swaps and
/// case-only renames). Directory groups are processed deepest-first so a
/// parent rename never invalidates a planned descendant path.
pub fn apply_rename_plan(plan: &mut RenamePlan) {
    let mut groups: BTreeMap<String, Vec<usize>> = BTreeMap::new();
    for (index, row) in plan.rows.iter().enumerate() {
        if row.status != RenameRowStatus::Pending {
            continue;
        }
        let source = Path::new(&row.source_path);
        let parent = source.parent().unwrap_or_else(|| Path::new("."));
        groups.entry(path_key(parent)).or_default().push(index);
    }
    let mut group_list: Vec<(usize, Vec<usize>)> = groups
        .into_values()
        .map(|indices| {
            let depth = Path::new(&plan.rows[indices[0]].source_path)
                .parent()
                .map(|parent| parent.components().count())
                .unwrap_or(0);
            (depth, indices)
        })
        .collect();
    group_list.sort_by_key(|(depth, _)| std::cmp::Reverse(*depth));
    for (_, indices) in group_list {
        apply_rename_group(plan, &indices);
    }
}

fn apply_rename_group(plan: &mut RenamePlan, indices: &[usize]) {
    let mut reserved_names: HashSet<String> = indices
        .iter()
        .map(|&index| name_key(&plan.rows[index].new_name))
        .collect();
    let mut staged: Vec<(usize, PathBuf)> = Vec::new();
    let mut direct: Vec<usize> = Vec::new();
    for &index in indices {
        if plan.rows[index].status != RenameRowStatus::Pending {
            continue;
        }
        let source = PathBuf::from(&plan.rows[index].source_path);
        let target = source.with_file_name(&plan.rows[index].new_name);
        let needs_stage = fs::symlink_metadata(&target).is_ok();
        if !needs_stage {
            direct.push(index);
            continue;
        }
        let Some(parent) = source.parent().map(Path::to_path_buf) else {
            plan.rows[index].status = RenameRowStatus::Failed;
            plan.rows[index].reason = "无法确定源路径的父目录".to_owned();
            continue;
        };
        let temp = match unused_temp_path(&parent, &mut reserved_names, index) {
            Ok(temp) => temp,
            Err(error) => {
                plan.rows[index].status = RenameRowStatus::Failed;
                plan.rows[index].reason = format!("生成临时名称失败：{error}");
                continue;
            }
        };
        if let Some(name) = temp.file_name().and_then(|name| name.to_str()) {
            reserved_names.insert(name_key(name));
        }
        match crate::batch_rename::rename_without_replacing(&source, &temp) {
            Ok(()) => staged.push((index, temp)),
            Err(error) => {
                plan.rows[index].status = RenameRowStatus::Failed;
                plan.rows[index].reason = format!("改名暂存失败：{error}");
            }
        }
    }
    for index in direct {
        let row = &mut plan.rows[index];
        let source = PathBuf::from(&row.source_path);
        let target = source.with_file_name(&row.new_name);
        match crate::batch_rename::rename_without_replacing(&source, &target) {
            Ok(()) => {
                row.status = RenameRowStatus::Renamed;
                row.reason.clear();
            }
            Err(error) => {
                row.status = RenameRowStatus::Failed;
                row.reason = format!("改名失败：{error}");
            }
        }
    }
    for (index, temp) in staged {
        let row = &mut plan.rows[index];
        let source = PathBuf::from(&row.source_path);
        let target = source.with_file_name(&row.new_name);
        match crate::batch_rename::rename_without_replacing(&temp, &target) {
            Ok(()) => {
                row.status = RenameRowStatus::Renamed;
                row.reason.clear();
            }
            Err(error) => {
                let restore = crate::batch_rename::rename_without_replacing(&temp, &source);
                row.status = RenameRowStatus::Failed;
                row.reason = match restore {
                    Ok(()) => format!("改名失败：{error}；已恢复原名称"),
                    Err(restore_error) => format!(
                        "改名失败：{error}；暂存文件保留在 {}（恢复原名失败：{restore_error}）",
                        temp.display()
                    ),
                };
            }
        }
    }
}

fn unused_temp_path(
    parent: &Path,
    reserved_names: &mut HashSet<String>,
    index: usize,
) -> Result<PathBuf> {
    let nonce = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|duration| duration.as_nanos())
        .unwrap_or(0);
    for attempt in 0usize.. {
        let name = format!(
            ".__rusttools_rename_tmp_{}_{}_{}_{}",
            std::process::id(),
            nonce,
            index,
            attempt
        );
        if reserved_names.contains(&name_key(&name)) {
            continue;
        }
        let candidate = parent.join(&name);
        if fs::symlink_metadata(&candidate).is_err() {
            return Ok(candidate);
        }
    }
    unreachable!("temporary rename name range exhausted")
}

pub fn format_rename_plan_preview(plan: &RenamePlan) -> String {
    let counts = plan.counts();
    let mut text = format!(
        "预览（规则组：{}；范围：{}）：\n  改名前 -> 改名后\n",
        plan.rule_set,
        plan.scope.label()
    );
    for row in &plan.rows {
        match row.status {
            RenameRowStatus::Pending => {
                text.push_str(&format!(
                    "  [待改名] \"{}\" -> \"{}\"\n",
                    row.original_name, row.new_name
                ));
            }
            RenameRowStatus::Renamed => {
                text.push_str(&format!(
                    "  [已改名] \"{}\" -> \"{}\"\n",
                    row.original_name, row.new_name
                ));
            }
            RenameRowStatus::Conflict => text.push_str(&format!(
                "  [冲突] \"{}\" -> \"{}\" — {}\n",
                row.original_name, row.new_name, row.reason
            )),
            RenameRowStatus::Invalid => text.push_str(&format!(
                "  [无效名] \"{}\" -> \"{}\" — {}\n",
                row.original_name, row.new_name, row.reason
            )),
            RenameRowStatus::Failed => text.push_str(&format!(
                "  [失败] \"{}\" — {}\n",
                row.original_name, row.reason
            )),
            RenameRowStatus::Skipped => text.push_str(&format!(
                "  [跳过] \"{}\" — {}\n",
                row.original_name, row.reason
            )),
            RenameRowStatus::Unchanged => text.push_str(&format!(
                "  [未匹配] \"{}\" -> \"\"\n",
                row.original_name
            )),
        }
    }
    text.push_str(&format!(
        "共 {} 项：待改名 {}，未匹配 {}，冲突 {}，无效名 {}，跳过 {}，已改名 {}，失败 {}。\n",
        counts.total,
        counts.pending,
        counts.unchanged,
        counts.conflict,
        counts.invalid,
        counts.skipped,
        counts.renamed,
        counts.failed
    ));
    text
}

pub fn format_rename_rule_sets(rule_sets: &[RenameRuleSet]) -> String {
    if rule_sets.is_empty() {
        return "配置表「批量重命名」中没有规则组。\n".to_owned();
    }
    let mut text = String::new();
    for (index, rule_set) in rule_sets.iter().enumerate() {
        text.push_str(&format!(
            "  {}  {}（{}，执行规则 {} 条）\n",
            index + 1,
            rule_set.name,
            if rule_set.enabled { "已启用" } else { "已停用" },
            rule_set.rule_names.len()
        ));
    }
    text
}

pub fn format_rename_rule_list(rule_set: &RenameRuleSet) -> String {
    if !rule_set.enabled {
        return if rule_set.rule_names.is_empty() {
            "  规则组已停用；执行规则为空。\n".to_owned()
        } else {
            format!(
                "  规则组已停用；执行规则：{}\n",
                rule_set.rule_names.join(" → ")
            )
        };
    }
    if rule_set.rules.is_empty() {
        return "  该规则组没有可执行的规则。\n".to_owned();
    }
    let mut text = String::new();
    for (index, rule) in rule_set.rules.iter().enumerate() {
        text.push_str(&format!(
            "  {}. 第{}行 {}：{}\n",
            index + 1,
            rule.row,
            rule.name,
            rule.description
        ));
    }
    text
}

fn rename_status_label(status: RenameRowStatus) -> &'static str {
    match status {
        RenameRowStatus::Pending => "待改名",
        RenameRowStatus::Renamed => "已改名",
        RenameRowStatus::Unchanged => "未匹配",
        RenameRowStatus::Conflict => "冲突",
        RenameRowStatus::Invalid => "无效名",
        RenameRowStatus::Skipped => "跳过",
        RenameRowStatus::Failed => "失败",
    }
}

fn rename_status_format(status: RenameRowStatus) -> Format {
    match status {
        RenameRowStatus::Pending => {
            Format::new().set_background_color(Color::RGB(0xFF_F2_CC))
        }
        RenameRowStatus::Renamed => {
            Format::new().set_background_color(Color::RGB(0xC6_EF_CE))
        }
        RenameRowStatus::Unchanged => {
            Format::new().set_background_color(Color::RGB(0xED_ED_ED))
        }
        RenameRowStatus::Conflict | RenameRowStatus::Invalid | RenameRowStatus::Failed => {
            Format::new().set_background_color(Color::RGB(0xFF_C7_CE))
        }
        RenameRowStatus::Skipped => {
            Format::new().set_background_color(Color::RGB(0xFC_E4_D6))
        }
    }
}

/// Write a reviewable Excel preview into `output_dir` and return its path.
/// The workbook has a `预览` sheet with all planned entries (an empty
/// `改名后` cell means unmatched/skipped) and an `概览` sheet with rule-group
/// metadata and counts.
pub fn write_rename_preview_workbook(plan: &RenamePlan, output_dir: &Path) -> Result<PathBuf> {
    fs::create_dir_all(output_dir).with_context(|| {
        format!(
            "创建改名预览输出目录失败：{}",
            output_dir.display()
        )
    })?;
    let stamp = Local::now().format("%Y%m%d_%H%M%S");
    let mut output = output_dir.join(format!("{stamp}_批量重命名预览.xlsx"));
    let mut suffix = 1usize;
    while output.exists() {
        output = output_dir.join(format!("{stamp}_批量重命名预览_{suffix}.xlsx"));
        suffix += 1;
    }

    let mut workbook = Workbook::new();
    let list_sheet = workbook.add_worksheet();
    list_sheet.set_name("预览")?;
    let header_format = Format::new()
        .set_bold()
        .set_font_color(Color::RGB(0xFF_FF_FF))
        .set_background_color(Color::RGB(0x1F_4E_78))
        .set_border(FormatBorder::Thin)
        .set_align(FormatAlign::Center);
    let headers = [
        "序号", "状态", "改名前", "改名后", "类型", "原路径", "新路径", "原因", "规则组", "替换范围",
    ];
    for (column, header) in headers.iter().enumerate() {
        list_sheet.write_string_with_format(0, column as u16, *header, &header_format)?;
    }
    let widths = [6.0, 10.0, 36.0, 36.0, 8.0, 55.0, 55.0, 32.0, 18.0, 16.0];
    for (column, width) in widths.iter().enumerate() {
        list_sheet.set_column_width(column as u16, *width)?;
    }
    list_sheet.set_freeze_panes(1, 0)?;

    for (row_index, row) in plan.rows.iter().enumerate() {
        let excel_row = (row_index + 1) as u32;
        let source = Path::new(&row.source_path);
        let kind = fs::symlink_metadata(source)
            .map(|metadata| {
                if metadata.is_dir() {
                    "文件夹"
                } else if metadata.is_file() {
                    "文件"
                } else {
                    "其他"
                }
            })
            .unwrap_or("未知");
        let new_path = match row.status {
            RenameRowStatus::Pending
            | RenameRowStatus::Renamed
            | RenameRowStatus::Conflict
            | RenameRowStatus::Invalid
            | RenameRowStatus::Failed => {
                if row.new_name.is_empty() {
                    String::new()
                } else {
                    source
                        .with_file_name(&row.new_name)
                        .to_string_lossy()
                        .into_owned()
                }
            }
            RenameRowStatus::Unchanged | RenameRowStatus::Skipped => String::new(),
        };
        let values = [
            (row_index + 1).to_string(),
            rename_status_label(row.status).to_owned(),
            row.original_name.clone(),
            row.new_name.clone(),
            kind.to_owned(),
            row.source_path.clone(),
            new_path,
            row.reason.clone(),
            plan.rule_set.clone(),
            plan.scope.label().to_owned(),
        ];
        for (column, value) in values.iter().enumerate() {
            if value.is_empty() {
                continue;
            }
            if column == 1 {
                let format = rename_status_format(row.status);
                list_sheet.write_string_with_format(
                    excel_row,
                    column as u16,
                    value,
                    &format,
                )?;
            } else {
                list_sheet.write_string(excel_row, column as u16, value)?;
            }
        }
    }

    let overview = workbook.add_worksheet();
    overview.set_name("概览")?;
    let title_format = Format::new().set_bold().set_font_size(14);
    overview.write_string_with_format(0, 0, "批量重命名预览", &title_format)?;
    overview.set_column_width(0, 16)?;
    overview.set_column_width(1, 100)?;
    let key_format = Format::new().set_bold();
    let counts = plan.counts();
    let rows = [
        ("规则组", plan.rule_set.clone()),
        ("执行规则", plan.rule_names.join(" → ")),
        ("替换范围", plan.scope.label().to_owned()),
        ("生成时间", Local::now().format("%Y-%m-%d %H:%M:%S").to_string()),
        ("总条目数", counts.total.to_string()),
        ("待改名", counts.pending.to_string()),
        ("未匹配", counts.unchanged.to_string()),
        ("冲突", counts.conflict.to_string()),
        ("无效名", counts.invalid.to_string()),
        ("跳过", counts.skipped.to_string()),
        ("已改名", counts.renamed.to_string()),
        ("失败", counts.failed.to_string()),
        (
            "说明",
            "本文件是改名预览；“改名后”为空表示该条目未匹配或跳过。确认执行前不会修改任何文件。"
                .to_owned(),
        ),
    ];
    for (index, (key, value)) in rows.iter().enumerate() {
        let row = (index + 1) as u32;
        overview.write_string_with_format(row, 0, *key, &key_format)?;
        overview.write_string(row, 1, value)?;
    }

    workbook
        .save(&output)
        .with_context(|| format!("写入改名预览 Excel 失败：{}", output.display()))?;
    Ok(output)
}

pub fn find_rename_rule_set<'a>(
    rule_sets: &'a [RenameRuleSet],
    name: &str,
) -> Option<&'a RenameRuleSet> {
    rule_sets.iter().find(|rule_set| rule_set.name == name)
}

#[cfg(test)]
mod tests {
    use super::*;
    use rust_xlsxwriter::Workbook;
    use std::time::{SystemTime, UNIX_EPOCH};

    struct TestDirectory(PathBuf);

    impl TestDirectory {
        fn new(label: &str) -> Self {
            let nonce = SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .expect("clock must be after Unix epoch")
                .as_nanos();
            let path = std::env::temp_dir().join(format!(
                "pytools-file-rename-rules-{label}-{}-{nonce}",
                std::process::id()
            ));
            fs::create_dir_all(&path).expect("create isolated test directory");
            Self(path)
        }
    }

    impl Drop for TestDirectory {
        fn drop(&mut self) {
            let _ = fs::remove_dir_all(&self.0);
        }
    }

    fn write_rule_config(
        directory: &TestDirectory,
        rule_rows: &[[&str; 9]],
        group_rows: &[[&str; 4]],
    ) -> Result<PathBuf> {
        let path = directory.0.join("config.xlsx");
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name(RENAME_SHEET)?;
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

    fn make_rule_set(name: &str, rules: Vec<RenameRule>) -> RenameRuleSet {
        RenameRuleSet {
            name: name.to_owned(),
            enabled: true,
            rule_names: rules.iter().map(|rule| rule.name.clone()).collect(),
            rules,
        }
    }

    fn replace_rule(find: &str, replacement: &str) -> RenameRuleSet {
        make_rule_set(
            "测试",
            vec![RenameRule {
                row: 2,
                name: "替换".to_owned(),
                description: "测试替换".to_owned(),
                extensions: Vec::new(),
                action: RuleAction::Replace {
                    matcher: ReplaceMatcher::Literal(find.to_owned()),
                    replacement: replacement.to_owned(),
                },
            }],
        )
    }

    #[test]
    fn loads_rule_library_and_orders_group_rules_by_execution_cell() -> Result<()> {
        let directory = TestDirectory::new("config");
        let config = write_rule_config(
            &directory,
            &[
                ["去空格", "", "替换", "正则", r"\s+", "", "", "", ""],
                ["转小写", "是", "转小写", "", "", "", "", "", ""],
                ["暂不使用", "否", "替换", "普通", "x", "", "", "", ""],
                ["后缀规则", "是", "替换", "普通", "old", "new", "", "TXT;.xlsx", ""],
            ],
            &[
                ["整理", "是", "转小写;去空格", "执行顺序 转小写→去空格"],
                ["后缀", "", "后缀规则", "留空=启用"],
                ["停用组", "否", "暂不使用", "停用组不解析规则"],
                ["缺规则组", "否", "不存在的规则", "停用组不解析未知名称"],
            ],
        )?;
        let sets = load_rename_rule_sets(&config)?;
        assert_eq!(sets.len(), 4);
        assert_eq!(sets[0].name, "整理");
        assert!(sets[0].enabled);
        assert_eq!(sets[0].rule_names, ["转小写", "去空格"]);
        assert_eq!(sets[0].rules.len(), 2);
        assert_eq!(sets[0].rules[0].name, "转小写");
        assert_eq!(sets[0].rules[0].row, 3);
        assert_eq!(sets[0].rules[1].name, "去空格");
        assert_eq!(sets[1].name, "后缀");
        assert!(sets[1].enabled);
        assert_eq!(sets[1].rule_names, ["后缀规则"]);
        assert_eq!(sets[1].rules[0].extensions, vec!["txt", "xlsx"]);
        assert_eq!(sets[2].name, "停用组");
        assert!(!sets[2].enabled);
        assert!(sets[2].rules.is_empty());
        assert_eq!(sets[2].rule_names, ["暂不使用"]);
        assert_eq!(sets[3].name, "缺规则组");
        assert!(!sets[3].enabled);
        assert_eq!(sets[3].rule_names, ["不存在的规则"]);
        Ok(())
    }

    #[test]
    fn invalid_regex_reports_rule_group_row_and_rule_name() -> Result<()> {
        let directory = TestDirectory::new("bad-regex");
        let config = write_rule_config(
            &directory,
            &[["坏规则", "是", "替换", "正则", "(", "", "", "", ""]],
            &[],
        )?;
        let error = load_rename_rule_sets(&config).expect_err("bad regex must fail");
        let message = format!("{error:#}");
        assert!(message.contains("第2行"), "{message}");
        assert!(message.contains("坏规则"), "{message}");
        assert!(message.contains("正则"), "{message}");
        Ok(())
    }

    #[test]
    fn rejects_duplicate_rule_names() -> Result<()> {
        let directory = TestDirectory::new("duplicate-rule-names");
        let config = write_rule_config(
            &directory,
            &[
                ["重复规则", "否", "替换", "普通", "a", "b", "", "", ""],
                ["重复规则", "否", "替换", "普通", "c", "d", "", "", ""],
            ],
            &[],
        )?;
        let error = load_rename_rule_sets(&config).expect_err("duplicate names must fail");
        let message = format!("{error:#}");
        assert!(message.contains("重复"), "{message}");
        assert!(message.contains("第2行") && message.contains("第3行"), "{message}");
        Ok(())
    }

    #[test]
    fn enabled_group_cannot_reference_disabled_or_missing_rules() -> Result<()> {
        let directory = TestDirectory::new("bad-group-refs");
        let disabled_rule = write_rule_config(
            &directory,
            &[["停用规则", "否", "替换", "普通", "a", "b", "", "", ""]],
            &[["组", "是", "停用规则", ""]],
        )?;
        let error = load_rename_rule_sets(&disabled_rule).expect_err("disabled rule must fail");
        let message = format!("{error:#}");
        assert!(message.contains("未启用"), "{message}");
        assert!(message.contains("停用规则"), "{message}");
        assert!(message.contains("第2行"), "{message}");

        let directory = TestDirectory::new("missing-group-ref");
        let missing_rule = write_rule_config(
            &directory,
            &[],
            &[["组", "是", "不存在的规则", ""]],
        )?;
        let error = load_rename_rule_sets(&missing_rule).expect_err("missing rule must fail");
        let message = format!("{error:#}");
        assert!(message.contains("不存在"), "{message}");
        assert!(message.contains("不存在的规则"), "{message}");
        Ok(())
    }

    #[test]
    fn group_execution_cell_order_not_library_order_controls_result() -> Result<()> {
        let directory = TestDirectory::new("group-order");
        let file = directory.0.join("Mixed Case.TXT");
        fs::write(&file, b"x")?;
        let config = write_rule_config(
            &directory,
            &[
                ["转大写", "是", "转大写", "不适用", "不适用", "不适用", "不适用", "*", ""],
                ["转小写", "是", "转小写", "不适用", "不适用", "不适用", "不适用", "*", ""],
            ],
            &[
                ["先大写后小写", "是", "转大写;转小写", ""],
                ["先小写后大写", "是", "转小写 → 转大写", ""],
            ],
        )?;
        let sets = load_rename_rule_sets(&config)?;
        let lower_last = build_rename_plan(&sets[0], RenameScope::Stem, std::slice::from_ref(&file));
        assert_eq!(lower_last.rows[0].new_name, "mixed case.TXT");
        let upper_last = build_rename_plan(&sets[1], RenameScope::Stem, &[file]);
        assert_eq!(upper_last.rows[0].new_name, "MIXED CASE.TXT");
        Ok(())
    }

    #[test]
    fn escaped_space_tokens_work_in_find_and_replacement() -> Result<()> {
        let directory = TestDirectory::new("space-token");
        let underscored = directory.0.join("c_d.txt");
        let spaced = directory.0.join("e f.txt");
        fs::write(&underscored, b"x")?;
        fs::write(&spaced, b"x")?;
        let config = write_rule_config(
            &directory,
            &[
                ["下划线转空格", "是", "替换", "普通", "_", r"\x20", "否", "*", ""],
                ["空格转下划线", "是", "替换", "正则", r"\x20", "_", "否", "*", ""],
            ],
            &[
                ["下划线转空格组", "是", "下划线转空格", ""],
                ["空格转下划线组", "是", "空格转下划线", ""],
            ],
        )?;
        let sets = load_rename_rule_sets(&config)?;
        let to_space = build_rename_plan(&sets[0], RenameScope::Stem, &[underscored]);
        assert_eq!(to_space.rows[0].new_name, "c d.txt");
        let to_underscore = build_rename_plan(&sets[1], RenameScope::Stem, &[spaced]);
        assert_eq!(to_underscore.rows[0].new_name, "e_f.txt");
        Ok(())
    }

    #[test]
    fn literal_and_regex_replacements_follow_case_and_capture_rules() {
        let literal = RuleAction::Replace {
            matcher: ReplaceMatcher::Literal("ab".to_owned()),
            replacement: "$1".to_owned(),
        };
        assert_eq!(literal.apply("abABab"), "$1AB$1");

        let insensitive = RuleAction::Replace {
            matcher: ReplaceMatcher::LiteralInsensitive(
                RegexBuilder::new(&regex::escape("ab"))
                    .case_insensitive(true)
                    .build()
                    .unwrap(),
            ),
            replacement: "X".to_owned(),
        };
        assert_eq!(insensitive.apply("abABab"), "XXX");

        let regex = RuleAction::Replace {
            matcher: ReplaceMatcher::Regex(
                RegexBuilder::new(r"^([a-z]+)_(\d+)$")
                    .case_insensitive(true)
                    .build()
                    .unwrap(),
            ),
            replacement: "${2}-$1".to_owned(),
        };
        assert_eq!(regex.apply("Report_12"), "12-Report");
    }

    #[test]
    fn case_transformations_cover_lower_upper_title_and_sentence() {
        assert_eq!(CaseTransform::Lower.apply("ÄBC Straße"), "äbc straße");
        assert_eq!(CaseTransform::Upper.apply("äbc Straße"), "ÄBC STRASSE");
        assert_eq!(CaseTransform::Title.apply("hello WORLD"), "Hello World");
        assert_eq!(CaseTransform::Title.apply("don't stop"), "Don't Stop");
        assert_eq!(CaseTransform::Sentence.apply("HELLO WORLD.TXT"), "Hello world.txt");
    }

    #[test]
    fn validates_windows_invalid_and_reserved_names() {
        for invalid in [
            "", ".", "..", "a/b", "a\\b", "a:b", "a*", "name.", "name ", "CON", "con.txt",
            "NUL", "COM1", "LPT9.log", "a\u{0}b", "line\nbreak",
        ] {
            assert!(
                validate_new_name(invalid, true).is_err(),
                "{invalid:?} should be rejected on Windows"
            );
        }
        assert!(validate_new_name("COM0", true).is_ok());
        assert!(validate_new_name("a:b", false).is_ok());
        assert!(validate_new_name(&"a".repeat(256), false).is_err());
        assert!(validate_new_name(&"a".repeat(255), false).is_ok());
    }

    #[test]
    fn plans_all_scopes_and_respects_extension_filter() -> Result<()> {
        let directory = TestDirectory::new("scopes");
        fs::write(directory.0.join("Report 2024.TXT"), b"x")?;
        fs::write(directory.0.join("other.docx"), b"x")?;
        let rule_set = make_rule_set(
            "group",
            vec![RenameRule {
                row: 2,
                name: "空格".to_owned(),
                description: String::new(),
                extensions: vec!["txt".to_owned()],
                action: RuleAction::Replace {
                    matcher: ReplaceMatcher::Literal(" ".to_owned()),
                    replacement: "_".to_owned(),
                },
            }],
        );
        let txt = directory.0.join("Report 2024.TXT");
        let docx = directory.0.join("other.docx");
        let stem_plan = build_rename_plan(&rule_set, RenameScope::Stem, &[txt.clone(), docx.clone()]);
        assert_eq!(stem_plan.rows[0].new_name, "Report_2024.TXT");
        assert_eq!(stem_plan.rows[0].status, RenameRowStatus::Pending);
        assert_eq!(stem_plan.rows[1].status, RenameRowStatus::Unchanged);

        let ext_rule_set = make_rule_set(
            "ext",
            vec![RenameRule {
                row: 2,
                name: "扩展名".to_owned(),
                description: String::new(),
                extensions: Vec::new(),
                action: RuleAction::Case(CaseTransform::Lower),
            }],
        );
        let ext_plan = build_rename_plan(&ext_rule_set, RenameScope::Extension, &[txt.clone()]);
        assert_eq!(ext_plan.rows[0].new_name, "Report 2024.txt");
        assert_eq!(ext_plan.rows[0].status, RenameRowStatus::Pending);

        let full_plan = build_rename_plan(&ext_rule_set, RenameScope::FullName, &[txt.clone()]);
        assert_eq!(full_plan.rows[0].new_name, "report 2024.txt");
        Ok(())
    }

    #[test]
    fn plans_folder_names_separately_from_files() -> Result<()> {
        let directory = TestDirectory::new("folders");
        let folder = directory.0.join("Old Folder");
        fs::create_dir(&folder)?;
        let rule_set = replace_rule("Old", "New");
        let plan = build_rename_plan(&rule_set, RenameScope::FolderName, &[folder.clone()]);
        assert_eq!(plan.rows[0].new_name, "New Folder");
        assert_eq!(plan.rows[0].status, RenameRowStatus::Pending);
        let file_plan = build_rename_plan(&rule_set, RenameScope::Stem, &[folder.clone()]);
        assert_eq!(file_plan.rows[0].status, RenameRowStatus::Skipped);
        Ok(())
    }

    #[test]
    fn conflicting_targets_are_rejected_without_overwriting() -> Result<()> {
        let directory = TestDirectory::new("conflicts");
        let first = directory.0.join("a.txt");
        let second = directory.0.join("b.txt");
        let existing = directory.0.join("a_done.txt");
        fs::write(&first, b"a")?;
        fs::write(&second, b"b")?;
        fs::write(&existing, b"existing")?;
        let rule_set = replace_rule("a", "a_done");
        let mut plan = build_rename_plan(
            &rule_set,
            RenameScope::Stem,
            &[first.clone(), second.clone()],
        );
        assert_eq!(plan.rows[0].status, RenameRowStatus::Conflict);
        apply_rename_plan(&mut plan);
        assert_eq!(fs::read(&first)?, b"a");
        assert_eq!(fs::read(&existing)?, b"existing");
        Ok(())
    }

    #[test]
    fn duplicate_planned_targets_conflict() -> Result<()> {
        let directory = TestDirectory::new("duplicates");
        let first = directory.0.join("a1.txt");
        let second = directory.0.join("a2.txt");
        fs::write(&first, b"1")?;
        fs::write(&second, b"2")?;
        let mut rules = replace_rule("a1", "a").rules;
        rules.extend(replace_rule("a2", "a").rules);
        let rule_set = make_rule_set("dup", rules);
        let plan = build_rename_plan(
            &rule_set,
            RenameScope::Stem,
            &[first.clone(), second.clone()],
        );
        assert!(plan
            .rows
            .iter()
            .all(|row| row.status == RenameRowStatus::Conflict));
        Ok(())
    }

    #[test]
    fn chained_targets_use_temporary_names_and_finish_without_overwriting() -> Result<()> {
        let directory = TestDirectory::new("chain");
        let first = directory.0.join("a.txt");
        let second = directory.0.join("aa.txt");
        fs::write(&first, b"first")?;
        fs::write(&second, b"second")?;
        let rule_set = replace_rule("a", "aa");
        let mut plan = build_rename_plan(
            &rule_set,
            RenameScope::Stem,
            &[first.clone(), second.clone()],
        );
        assert_eq!(plan.rows[0].new_name, "aa.txt");
        assert_eq!(plan.rows[1].new_name, "aaaa.txt");
        assert!(plan
            .rows
            .iter()
            .all(|row| row.status == RenameRowStatus::Pending));
        apply_rename_plan(&mut plan);
        assert!(plan
            .rows
            .iter()
            .all(|row| row.status == RenameRowStatus::Renamed));
        assert_eq!(fs::read(directory.0.join("aa.txt"))?, b"first");
        assert_eq!(fs::read(directory.0.join("aaaa.txt"))?, b"second");
        assert!(!first.exists());
        Ok(())
    }

    #[test]
    fn nested_folders_are_renamed_deepest_first() -> Result<()> {
        let directory = TestDirectory::new("nested-folders");
        let parent = directory.0.join("aa");
        let child = parent.join("ba");
        fs::create_dir_all(&child)?;
        fs::write(child.join("marker.txt"), b"marker")?;
        let rule_set = replace_rule("a", "x");
        let folders = collect_rename_targets(
            RenameScope::FolderName,
            std::slice::from_ref(&directory.0),
            true,
            false,
        )?;
        let mut plan = build_rename_plan(&rule_set, RenameScope::FolderName, &folders);
        apply_rename_plan(&mut plan);
        assert!(plan
            .rows
            .iter()
            .all(|row| row.status == RenameRowStatus::Renamed));
        assert_eq!(
            fs::read(directory.0.join("xx").join("bx").join("marker.txt"))?,
            b"marker"
        );
        Ok(())
    }

    #[cfg(windows)]
    #[test]
    fn case_only_rename_stages_through_a_temporary_name() -> Result<()> {
        let directory = TestDirectory::new("case-only");
        let source = directory.0.join("case.txt");
        fs::write(&source, b"case")?;
        let rule_set = make_rule_set(
            "大小写",
            vec![RenameRule {
                row: 2,
                name: "转大写".to_owned(),
                description: String::new(),
                extensions: Vec::new(),
                action: RuleAction::Case(CaseTransform::Upper),
            }],
        );
        let mut plan = build_rename_plan(&rule_set, RenameScope::Stem, &[source]);
        assert_eq!(plan.rows[0].new_name, "CASE.txt");
        assert_eq!(plan.rows[0].status, RenameRowStatus::Pending);
        apply_rename_plan(&mut plan);
        assert_eq!(plan.rows[0].status, RenameRowStatus::Renamed);
        let names = fs::read_dir(&directory.0)?
            .map(|entry| entry.map(|entry| entry.file_name().to_string_lossy().into_owned()))
            .collect::<io::Result<Vec<_>>>()?;
        assert!(names.iter().any(|name| name == "CASE.txt"), "{names:?}");
        assert_eq!(fs::read(directory.0.join("CASE.txt"))?, b"case");
        Ok(())
    }

    #[test]
    fn collected_folder_targets_include_only_children_unless_requested() -> Result<()> {
        let directory = TestDirectory::new("collect-folders");
        let root = directory.0.join("root");
        let child = root.join("child");
        let grandchild = child.join("grand");
        fs::create_dir_all(&grandchild)?;
        let children = collect_rename_targets(
            RenameScope::FolderName,
            std::slice::from_ref(&root),
            false,
            false,
        )?;
        assert_eq!(children, vec![child.clone()]);
        let with_root = collect_rename_targets(
            RenameScope::FolderName,
            std::slice::from_ref(&root),
            false,
            true,
        )?;
        assert_eq!(with_root, vec![root.clone()]);
        let with_root_recursive = collect_rename_targets(
            RenameScope::FolderName,
            std::slice::from_ref(&root),
            true,
            true,
        )?;
        assert_eq!(
            with_root_recursive,
            vec![root.clone(), child.clone(), grandchild.clone()]
        );
        let recursive = collect_rename_targets(
            RenameScope::FolderName,
            std::slice::from_ref(&root),
            true,
            false,
        )?;
        assert_eq!(recursive, vec![child.clone(), grandchild.clone()]);
        Ok(())
    }

    #[test]
    fn files_without_extension_can_gain_extension_with_extension_scope() -> Result<()> {
        let directory = TestDirectory::new("no-extension");
        let file = directory.0.join("README");
        fs::write(&file, b"x")?;
        let rule_set = make_rule_set(
            "ext",
            vec![RenameRule {
                row: 2,
                name: "add".to_owned(),
                description: String::new(),
                extensions: Vec::new(),
                action: RuleAction::Replace {
                    matcher: ReplaceMatcher::Regex(
                        RegexBuilder::new("^$").build().expect("empty regex"),
                    ),
                    replacement: "txt".to_owned(),
                },
            }],
        );
        let plan = build_rename_plan(&rule_set, RenameScope::Extension, &[file]);
        assert_eq!(plan.rows[0].new_name, "README.txt");
        assert_eq!(plan.rows[0].status, RenameRowStatus::Pending);
        Ok(())
    }

    #[test]
    fn preview_and_rule_list_formatting_include_counts_and_reasons() {
        let plan = RenamePlan {
            rule_set: "g".to_owned(),
            rule_count: 1,
            rule_names: vec!["测试规则".to_owned()],
            scope: RenameScope::Stem,
            rows: vec![
                RenamePlanRow {
                    source_path: "a".to_owned(),
                    original_name: "a.txt".to_owned(),
                    new_name: "b.txt".to_owned(),
                    status: RenameRowStatus::Pending,
                    reason: String::new(),
                },
                RenamePlanRow {
                    source_path: "c".to_owned(),
                    original_name: "c.txt".to_owned(),
                    new_name: "d.txt".to_owned(),
                    status: RenameRowStatus::Conflict,
                    reason: "目标已存在".to_owned(),
                },
                RenamePlanRow {
                    source_path: "e".to_owned(),
                    original_name: "e.txt".to_owned(),
                    new_name: String::new(),
                    status: RenameRowStatus::Unchanged,
                    reason: "规则应用后名称不变".to_owned(),
                },
            ],
        };
        let preview = format_rename_plan_preview(&plan);
        assert!(preview.contains("a.txt"));
        assert!(preview.contains("b.txt"));
        assert!(preview.contains("冲突"));
        assert!(preview.contains("目标已存在"));
        assert!(preview.contains("[未匹配] \"e.txt\" -> \"\""), "{preview}");
        let set = replace_rule("a", "b");
        let list = format_rename_rule_list(&set);
        assert!(list.contains("测试"));
        let sets_text = format_rename_rule_sets(&[set]);
        assert!(sets_text.contains("已启用"), "{sets_text}");
        assert!(sets_text.contains("执行规则 1 条"), "{sets_text}");
    }

    #[test]
    fn writes_excel_preview_with_blank_new_name_for_unmatched_rows() -> Result<()> {
        let directory = TestDirectory::new("preview-xlsx");
        let changed = directory.0.join("a.txt");
        let unmatched = directory.0.join("e.txt");
        fs::write(&changed, b"a")?;
        fs::write(&unmatched, b"b")?;
        let plan = RenamePlan {
            rule_set: "整理".to_owned(),
            rule_count: 1,
            rule_names: vec!["转小写".to_owned()],
            scope: RenameScope::Stem,
            rows: vec![
                RenamePlanRow {
                    source_path: changed.to_string_lossy().into_owned(),
                    original_name: "a.txt".to_owned(),
                    new_name: "A.txt".to_owned(),
                    status: RenameRowStatus::Pending,
                    reason: String::new(),
                },
                RenamePlanRow {
                    source_path: unmatched.to_string_lossy().into_owned(),
                    original_name: "e.txt".to_owned(),
                    new_name: String::new(),
                    status: RenameRowStatus::Unchanged,
                    reason: "规则应用后名称不变".to_owned(),
                },
            ],
        };
        let path = write_rename_preview_workbook(&plan, &directory.0.join("preview-output"))?;
        assert!(path.is_file());
        assert!(path
            .file_name()
            .and_then(|name| name.to_str())
            .is_some_and(|name| name.contains("批量重命名预览")));
        let workbook = read_workbook(&path)?;
        let cell = |sheet: &SheetDump, address: &str| -> Option<String> {
            sheet
                .values
                .get(address)
                .and_then(|value| value.get("value"))
                .and_then(Value::as_str)
                .map(str::to_owned)
        };
        let list = workbook
            .sheets
            .iter()
            .find(|sheet| sheet.name == "预览")
            .expect("预览 sheet missing");
        assert_eq!(cell(list, "A1").as_deref(), Some("序号"));
        assert_eq!(cell(list, "B2").as_deref(), Some("待改名"));
        assert_eq!(cell(list, "D2").as_deref(), Some("A.txt"));
        assert_eq!(cell(list, "B3").as_deref(), Some("未匹配"));
        assert!(cell(list, "D3").is_none(), "unmatched 改名后 must be blank");
        let overview = workbook
            .sheets
            .iter()
            .find(|sheet| sheet.name == "概览")
            .expect("概览 sheet missing");
        assert_eq!(cell(overview, "A2").as_deref(), Some("规则组"));
        assert_eq!(cell(overview, "B2").as_deref(), Some("整理"));
        assert_eq!(cell(overview, "B3").as_deref(), Some("转小写"));
        Ok(())
    }
}
