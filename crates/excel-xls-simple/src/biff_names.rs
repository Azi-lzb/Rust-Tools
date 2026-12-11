use super::biff::{unicode, word};
use anyhow::{bail, ensure, Context, Result};
use rust_xlsxwriter::utility::{quote_sheet_name, row_col_to_cell_absolute};
use std::collections::{BTreeMap, BTreeSet};

// The pinned Calamine token table decodes 480 as native IFERROR.
pub const IFERROR_INDEX: u16 = 480;

/// BIFF8 future-function selectors verified against native XLSX output.
pub(super) fn future_function_xlsx_name(label: &str) -> Option<&'static str> {
    Some(match label {
        "_xlfn.IFERROR" => "IFERROR",
        "_xlfn.SUMIFS" => "SUMIFS",
        "_xlfn.COUNTIFS" => "COUNTIFS",
        "_xlfn.IFNA" => "_xlfn.IFNA",
        "_xlfn.AGGREGATE" => "_xlfn.AGGREGATE",
        "_xlfn.TEXTJOIN" => "_xlfn.TEXTJOIN",
        "_xlfn.XLOOKUP" => "_xlfn.XLOOKUP",
        "_xlfn._xlws.FILTER" => "_xlfn._xlws.FILTER",
        _ => return None,
    })
}

pub(super) fn validation_future_function(raw: &[u8]) -> Option<String> {
    if raw.len() < 17
        || !matches!(word(raw), 0x0001 | 0x000b | 0x038b)
        || raw[2] != 0
        || raw[4..14] != [2, 0, 0, 0, 0, 0, 0, 0, 0, 0]
        || raw[14] > 1
        || raw.len() != 17 + usize::from(raw[3]) * (1 + usize::from(raw[14]))
        || !raw.ends_with(&[0x1c, 0x1d])
    {
        return None;
    }
    let label = unicode(&raw[15..], usize::from(raw[3]), raw[14]).ok()?;
    future_function_xlsx_name(&label)?;
    Some(label)
}

pub(super) fn future_function_arity(label: &str, args: u8) -> bool {
    match label {
        "_xlfn.IFERROR" | "_xlfn.IFNA" => args == 2,
        "_xlfn.SUMIFS" => args >= 3 && args % 2 == 1,
        "_xlfn.COUNTIFS" => args >= 2 && args % 2 == 0,
        "_xlfn.AGGREGATE" | "_xlfn.TEXTJOIN" => args >= 3,
        "_xlfn.XLOOKUP" => (3..=6).contains(&args),
        "_xlfn._xlws.FILTER" => (2..=3).contains(&args),
        _ => false,
    }
}

pub struct DefinedName {
    pub name: String,
    pub scope: Option<usize>,
    pub hidden: bool,
    pub formula: String,
    pub vba: Option<VbaName>,
    pub comment: Option<String>,
}

pub struct VbaName {
    pub shortcut: Option<char>,
    pub category: Option<u16>,
}

impl DefinedName {
    pub fn is_builtin(&self) -> bool {
        self.name.starts_with("_xlnm.")
    }
}

#[derive(Default)]
pub struct Names {
    // Lbl indices are one-based and include future-function placeholders.
    entries: Vec<Option<DefinedName>>,
    keys: BTreeSet<(Option<usize>, String)>,
    omitted: BTreeSet<usize>,
}

pub struct FilterRange {
    pub a1: String,
    pub width: u16,
    pub bounds: [u16; 4],
}

impl Names {
    pub fn is_empty(&self) -> bool {
        self.entries.iter().all(Option::is_none) && self.omitted.is_empty()
    }

    pub fn read(
        records: &[&[u8]],
        tabs: &[&str],
        books: &[bool],
        refs: &[(u16, u16, u16)],
        vba_groups: Option<&FunctionGroups>,
    ) -> Result<Self> {
        Self::read_with_report(records, tabs, books, refs, vba_groups, None)
    }

    pub fn read_with_report(
        records: &[&[u8]],
        tabs: &[&str],
        books: &[bool],
        refs: &[(u16, u16, u16)],
        vba_groups: Option<&FunctionGroups>,
        mut report: Option<&mut dyn FnMut(usize, anyhow::Error)>,
    ) -> Result<Self> {
        let mut names = Self::default();
        for (index, data) in records.iter().enumerate() {
            let result = read_name(
                data,
                tabs,
                books,
                refs,
                vba_groups.map(|groups| (groups, index)),
            )
            .with_context(|| format!("UNSUPPORTED: BIFF defined name #{}", index + 1))
            .and_then(|entry| {
                if let Some(entry) = &entry {
                    if report.is_some() && !entry.is_builtin() && entry.vba.is_none() {
                        rust_xlsxwriter::utility::check_name(&entry.name)
                            .context("defined name cannot be written to XLSX")?;
                    }
                    ensure!(
                        names.keys.insert((entry.scope, entry.name.to_uppercase())),
                        "UNSUPPORTED: duplicate defined name in the same scope"
                    );
                }
                Ok(entry)
            });
            match result {
                Ok(entry) => names.entries.push(entry),
                Err(error) => match report.as_deref_mut() {
                    Some(report) => {
                        names.omitted.insert(index);
                        names.entries.push(None);
                        report(index, error);
                    }
                    None => return Err(error),
                },
            }
        }
        Ok(names)
    }

    pub fn into_definitions(self) -> Vec<DefinedName> {
        self.entries.into_iter().flatten().collect()
    }

    pub fn read_comments(&mut self, records: &[(u16, &[u8])]) -> Result<()> {
        let mut next = 0;
        let mut previous = None;
        for &(kind, data) in records {
            match kind {
                0x0018 => {
                    previous = Some(next);
                    next += 1;
                }
                0x0894 => {
                    let index = previous
                        .take()
                        .context("NameCmt without a directly preceding Lbl")?;
                    if self.omitted.contains(&index) {
                        continue;
                    }
                    let name = self
                        .entries
                        .get_mut(index)
                        .and_then(Option::as_mut)
                        .context("NameCmt references a non-exported defined name")?;
                    let (label, comment) = read_name_comment(data)?;
                    let normalize = |label: &str| {
                        let folded = label.to_uppercase();
                        if name.is_builtin() {
                            folded.strip_prefix("_XLNM.").unwrap_or(&folded).to_owned()
                        } else {
                            folded
                        }
                    };
                    ensure!(
                        normalize(&label) == normalize(&name.name),
                        "NameCmt does not match its Lbl name"
                    );
                    name.comment = Some(comment);
                }
                _ => previous = None,
            }
        }
        ensure!(
            next == self.entries.len(),
            "defined-name comment indexing mismatch"
        );
        Ok(())
    }

    pub fn has_future_iferror(&self) -> bool {
        self.entries
            .iter()
            .enumerate()
            .any(|(index, entry)| entry.is_none() && !self.omitted.contains(&index))
    }

    pub fn has_omitted(&self) -> bool {
        !self.omitted.is_empty()
    }

    pub fn omitted(&self, index: usize) -> bool {
        self.omitted.contains(&index)
    }

    pub fn filter_range(&self, tab: usize, sheet: &str) -> Result<FilterRange> {
        let name = self
            .entries
            .iter()
            .flatten()
            .find(|name| name.scope == Some(tab) && name.name == "_xlnm._FilterDatabase")
            .context("missing local _FilterDatabase name")?;
        let (owner, area) = name
            .formula
            .rsplit_once('!')
            .context("invalid _FilterDatabase formula")?;
        ensure!(
            owner == quote_sheet_name(sheet),
            "_FilterDatabase references a different sheet"
        );
        let [top, bottom, left, right] =
            absolute_biff_area(area).context("invalid _FilterDatabase area")?;
        Ok(FilterRange {
            a1: area.replace('$', ""),
            width: right - left + 1,
            bounds: [top, bottom, left, right],
        })
    }

    pub fn pivot_area<'a>(
        &'a self,
        label: &str,
        scope: Option<usize>,
        tabs: &[&str],
    ) -> Result<(&'a str, usize, [u16; 4])> {
        let key = label.to_uppercase();
        let name = self
            .entries
            .iter()
            .flatten()
            .find(|name| name.scope == scope && name.name.to_uppercase() == key)
            .context("PivotCache source name is missing in the specified scope")?;
        ensure!(
            !name.is_builtin() && name.vba.is_none(),
            "UNSUPPORTED: PivotCache name is reserved or references VBA"
        );
        let (owner, area) = name
            .formula
            .rsplit_once('!')
            .context("UNSUPPORTED: PivotCache name must refer to a local rectangle")?;
        let sheet = tabs
            .iter()
            .position(|tab| quote_sheet_name(tab) == owner)
            .context("UNSUPPORTED: PivotCache name does not refer to a single local sheet")?;
        ensure!(
            scope.is_none_or(|scope| scope == sheet),
            "UNSUPPORTED: local PivotCache name refers to a different sheet"
        );
        let bounds =
            absolute_biff_area(area).context("UNSUPPORTED: PivotCache name is not a rectangle")?;
        Ok((&name.name, sheet, bounds))
    }

    pub fn check_reference(&self, operand: &[u8], sheet: usize) -> Result<&str> {
        let name = self
            .name_at(operand)?
            .as_ref()
            .context("IFERROR compatibility name outside a supported function call")?;
        // Calamine renders PtgName as an unqualified identifier. Accept only
        // references where that text binds to this exact name in the output.
        ensure!(
            name.scope == Some(sheet)
                || (name.scope.is_none()
                    && !self.keys.contains(&(Some(sheet), name.name.to_uppercase()))),
            "defined name reference would change scope (cross-sheet or shadowed)"
        );
        ensure!(
            !name.name.starts_with("_xlnm."),
            "direct reference to a built-in defined name"
        );
        Ok(&name.name)
    }

    pub fn picture_macro_name(&self, operand: &[u8], sheet: usize) -> Result<&str> {
        let name = self
            .name_at(operand)?
            .as_ref()
            .context("invalid picture VBA name index")?;
        ensure!(
            name.vba.is_some() && name.scope.is_none(),
            "unsupported picture macro target outside a workbook-level VBA name"
        );
        let label = self.check_reference(operand, sheet)?;
        ensure!(
            label.len() <= 256
                && label.split('.').all(|component| {
                    component
                        .as_bytes()
                        .first()
                        .is_some_and(|first| first.is_ascii_alphabetic() || *first == b'_')
                        && component
                            .bytes()
                            .all(|ch| ch.is_ascii_alphanumeric() || ch == b'_')
                }),
            "unsupported picture macro name spelling"
        );
        Ok(label)
    }

    pub fn rewrite_future_iferror(&self, tokens: &[u8]) -> Result<Option<Vec<u8>>> {
        if !matches!(tokens.first(), Some(0x23 | 0x43 | 0x63)) {
            return Ok(None);
        }
        let index = tokens.get(1..5).context("truncated PtgName")?;
        if self.name_at(index)?.is_some() {
            return Ok(None);
        }
        let args_end = tokens
            .len()
            .checked_sub(4)
            .context("truncated IFERROR call")?;
        let call = &tokens[args_end..];
        ensure!(
            args_end > 5 && matches!(call[0], 0x22 | 0x42 | 0x62) && call[1..] == [3, 0xff, 0],
            "unsupported IFERROR compatibility call"
        );
        let mut normalised = tokens[5..args_end].to_vec();
        normalised.extend_from_slice(&[call[0], 2]);
        normalised.extend_from_slice(&IFERROR_INDEX.to_le_bytes());
        Ok(Some(normalised))
    }

    fn name_at(&self, operand: &[u8]) -> Result<&Option<DefinedName>> {
        let index = u32::from_le_bytes(operand.try_into()?)
            .checked_sub(1)
            .context("invalid zero defined-name index")?;
        ensure!(
            !self.omitted.contains(&(index as usize)),
            "defined name was omitted during conversion"
        );
        self.entries
            .get(index as usize)
            .context("missing defined-name index")
    }
}

fn read_name_comment(raw: &[u8]) -> Result<(String, String)> {
    ensure!(
        raw.len() >= 18 && word(raw) == 0x0894,
        "invalid BIFF NameCmt header"
    );
    let name_len = usize::from(word(&raw[12..]));
    let comment_len = usize::from(word(&raw[14..]));
    ensure!(
        (1..=255).contains(&name_len) && comment_len <= 255,
        "invalid BIFF NameCmt lengths"
    );
    let read = |data: &[u8], len: usize| -> Result<(String, usize)> {
        let flags = *data.first().context("truncated BIFF NameCmt string")?;
        ensure!(flags <= 1, "invalid BIFF NameCmt string flags");
        let end = 1 + len * (usize::from(flags) + 1);
        Ok((
            unicode(
                data.get(1..end).context("truncated BIFF NameCmt string")?,
                len,
                flags,
            )?,
            end,
        ))
    };
    let (name, name_bytes) = read(&raw[16..], name_len)?;
    let (comment, comment_bytes) = read(&raw[16 + name_bytes..], comment_len)?;
    ensure!(
        16 + name_bytes + comment_bytes == raw.len(),
        "unexpected BIFF NameCmt trailing data"
    );
    Ok((name, comment))
}

#[derive(Default)]
pub struct FunctionGroups {
    pub labels: Vec<String>,
    classic_count: usize,
    extended_names: BTreeMap<usize, u16>,
    unresolved_categories: BTreeSet<usize>,
}

pub fn recover_function_groups(
    records: &[(u16, &[u8])],
    omitted: &mut Vec<String>,
) -> FunctionGroups {
    match read_function_groups(records) {
        Ok(groups) => return groups,
        Err(error) => omitted.push(format!(
            "部分 VBA 函数分类未迁移，保留 VBA 项目与可读取的过程名称：{error:#}"
        )),
    }
    let classic: Vec<_> = records
        .iter()
        .copied()
        .filter(|&(kind, _)| !matches!(kind, 0x0898 | 0x0899))
        .collect();
    let mut groups = match read_function_groups(&classic) {
        Ok(groups) => groups,
        Err(error) => {
            omitted.push(format!(
                "自定义 VBA 函数分类无法可靠定位，已略过：{error:#}"
            ));
            FunctionGroups::default()
        }
    };
    let mut builtin_counts = records
        .iter()
        .filter_map(|&(kind, data)| (kind == 0x009c).then_some(data));
    let builtin_known =
        builtin_counts.next().is_none_or(|data| data == [16, 0]) && builtin_counts.next().is_none();
    let mut next_name = 0;
    let mut current = None;
    for &(kind, data) in records {
        match kind {
            0x0018 => {
                current = Some(next_name);
                if let Some(flags) = data.get(..2).map(word) {
                    let category = usize::from((flags >> 6) & 63);
                    if category != 0 && (!builtin_known || category > 16 + groups.classic_count) {
                        groups.unresolved_categories.insert(next_name);
                    }
                }
                next_name += 1;
            }
            0x0894 => {}
            0x0899 => {
                if let Some(index) = current.take() {
                    groups.unresolved_categories.insert(index);
                }
            }
            _ => current = None,
        }
    }
    if !groups.unresolved_categories.is_empty() {
        let positions = groups
            .unresolved_categories
            .iter()
            .map(|index| (index + 1).to_string())
            .collect::<Vec<_>>()
            .join("、");
        omitted.push(format!(
            "已略过无法确认的 VBA 函数分类，BIFF 名称序号：{positions}"
        ));
    }
    groups
}

pub fn read_function_groups(records: &[(u16, &[u8])]) -> Result<FunctionGroups> {
    let mut built_in = None;
    let mut groups = FunctionGroups::default();
    let mut keys = BTreeSet::new();
    let mut next_name = 0;
    let mut current_name = None;
    let mut links = Vec::new();
    for &(kind, raw) in records {
        if !matches!(kind, 0x0018 | 0x0894 | 0x0899) {
            current_name = None;
        }
        match kind {
            0x009c => {
                ensure!(raw.len() == 2, "invalid BIFF built-in function group count");
                ensure!(
                    built_in.replace(word(raw)).is_none(),
                    "duplicate BIFF built-in function group count"
                );
            }
            0x009a | 0x0898 => {
                ensure!(
                    built_in == Some(16),
                    "unsupported BIFF built-in count for custom function groups"
                );
                let data = if kind == 0x0898 {
                    ensure!(
                        raw.len() >= 12 && word(raw) == kind,
                        "invalid FnGrp12 header"
                    );
                    &raw[12..]
                } else {
                    ensure!(
                        groups.labels.len() == groups.classic_count,
                        "classic function group follows FnGrp12"
                    );
                    ensure!(
                        groups.classic_count < 15,
                        "too many classic BIFF custom function groups"
                    );
                    groups.classic_count += 1;
                    raw
                };
                let name = group_string(data, 32)?;
                ensure!(
                    keys.insert(name.to_uppercase()),
                    "duplicate custom function group name"
                );
                ensure!(
                    kind == 0x009a || groups.labels.len() - groups.classic_count < 224,
                    "too many extended BIFF custom function groups"
                );
                groups.labels.push(name);
            }
            0x0018 => {
                current_name = Some((next_name, raw));
                next_name += 1;
            }
            0x0899 => {
                let (index, lbl) = current_name
                    .take()
                    .context("NameFnGrp12 without a unique preceding Lbl")?;
                ensure!(
                    raw.len() >= 19 && word(raw) == kind && lbl.len() >= 15,
                    "invalid NameFnGrp12 header or name record"
                );
                let group = word(&raw[14..]);
                ensure!(
                    (32..=255).contains(&group) && word(&raw[12..]) == word(&raw[16..]),
                    "invalid NameFnGrp12 function group or name length"
                );
                let name = group_string(&raw[16..], 255)?;
                let expected = unicode(&lbl[15..], usize::from(lbl[3]), lbl[14])?;
                ensure!(
                    name.to_uppercase() == expected.to_uppercase(),
                    "NameFnGrp12 does not match its Lbl name"
                );
                links.push((index, group));
            }
            _ => {}
        }
    }
    for (index, source_group) in links {
        let extended_index = usize::from(source_group - 32);
        ensure!(
            groups.classic_count + extended_index < groups.labels.len(),
            "NameFnGrp12 references an undefined extended function group"
        );
        // XLS reserves the unused classic IDs through 31. OOXML children form a
        // contiguous list after the 16 built-ins, so keep group identity by name.
        let target = u16::try_from(17 + groups.classic_count + extended_index)?;
        groups.extended_names.insert(index, target);
    }
    Ok(groups)
}

fn group_string(raw: &[u8], max: usize) -> Result<String> {
    ensure!(raw.len() >= 3, "truncated BIFF function group string");
    let length = usize::from(word(raw));
    let flags = raw[2];
    ensure!(
        (1..=max).contains(&length)
            && flags <= 1
            && raw.len() == 3 + length * (usize::from(flags) + 1),
        "invalid BIFF function group string"
    );
    unicode(&raw[3..], length, flags)
}

fn absolute_biff_area(area: &str) -> Result<[u16; 4]> {
    let (first, last) = area.split_once(':').context("expected rectangular area")?;
    let coordinates = |cell: &str| -> Result<(u16, u16)> {
        let (col, row) = cell
            .strip_prefix('$')
            .and_then(|value| value.split_once('$'))
            .context("expected absolute BIFF cell")?;
        let row = row.parse::<u32>().context("invalid BIFF row")?;
        ensure!((1..=65536).contains(&row), "invalid BIFF row");
        ensure!(
            !col.is_empty() && col.len() <= 2 && col.bytes().all(|ch| ch.is_ascii_uppercase()),
            "invalid BIFF column"
        );
        let col = col
            .bytes()
            .fold(0, |index, ch| index * 26 + u16::from(ch - b'A' + 1));
        ensure!(col <= 256, "invalid BIFF column");
        Ok((u16::try_from(row - 1)?, col - 1))
    };
    let (top, left) = coordinates(first)?;
    let (bottom, right) = coordinates(last)?;
    ensure!(top <= bottom && left <= right, "reversed BIFF range");
    Ok([top, bottom, left, right])
}

fn read_name(
    data: &[u8],
    tabs: &[&str],
    books: &[bool],
    refs: &[(u16, u16, u16)],
    vba_groups: Option<(&FunctionGroups, usize)>,
) -> Result<Option<DefinedName>> {
    ensure!(data.len() >= 15, "truncated Lbl record");
    let flags = word(data);
    let scope = usize::from(word(&data[8..])).checked_sub(1);
    ensure!(
        scope.is_none_or(|sheet| sheet < tabs.len()),
        "invalid name scope"
    );
    let count = usize::from(data[3]);
    let options = data[14];
    let original = unicode(&data[15..], count, options)?;
    let formula_start = 15 + count * (usize::from(options) + 1);
    let tokens = &data[formula_start..];
    ensure!(
        tokens.len() == usize::from(word(&data[4..])),
        "supplementary or truncated name formula data"
    );
    let extended_category =
        vba_groups.and_then(|(groups, index)| groups.extended_names.get(&index).copied());
    if original.eq_ignore_ascii_case("_xlfn.IFERROR")
        && scope.is_none()
        && matches!(flags, 0x0001 | 0x038b)
        && tokens == [0x1c, 0x1d]
    {
        ensure!(
            extended_category.is_none(),
            "unexpected function group on IFERROR placeholder"
        );
        return Ok(None);
    }
    let vba = if let Some((groups, index)) =
        vba_groups.filter(|_| flags & 0x000c == 0x000c && flags & !0x0fcd == 0)
    {
        let category = (flags >> 6) & 63;
        let unresolved = groups.unresolved_categories.contains(&index);
        let shortcut = data[2];
        ensure!(
            unresolved
                || category <= 31
                    && (extended_category.is_some()
                        || usize::from(category) <= 16 + groups.classic_count),
            "VBA defined name references an undefined function category"
        );
        ensure!(
            shortcut == 0 || shortcut.is_ascii_alphabetic(),
            "invalid VBA defined-name shortcut key"
        );
        Some(VbaName {
            category: (!unresolved).then_some(extended_category.unwrap_or(category)),
            shortcut: (shortcut != 0).then_some(char::from(shortcut)),
        })
    } else {
        ensure!(
            flags & !0x0021 == 0 && data[2] == 0 && extended_category.is_none(),
            "macro or unsupported defined-name attributes"
        );
        None
    };
    let builtin = flags & 0x0020 != 0;
    let name = match original.as_str() {
        "\u{03}" if builtin => "_xlnm.Extract".to_owned(),
        "\u{06}" if builtin => "_xlnm.Print_Area".to_owned(),
        "\u{07}" if builtin => "_xlnm.Print_Titles".to_owned(),
        "\u{0d}" if builtin => "_xlnm._FilterDatabase".to_owned(),
        text if builtin || scope.is_some() => {
            let unprefixed = text.strip_prefix("_xlnm.").unwrap_or(text);
            match unprefixed.to_ascii_lowercase().as_str() {
                "print_area" => "_xlnm.Print_Area".to_owned(),
                "print_titles" => "_xlnm.Print_Titles".to_owned(),
                "_filterdatabase" if builtin => "_xlnm._FilterDatabase".to_owned(),
                "extract" if builtin => "_xlnm.Extract".to_owned(),
                _ if !builtin => original,
                _ => bail!("unsupported built-in defined name"),
            }
        }
        _ => original,
    };
    ensure!(
        !name.is_empty() && !name.contains('!') && !name.to_ascii_lowercase().starts_with("_xlfn."),
        "invalid or unsupported defined name"
    );
    if name.to_ascii_lowercase().starts_with("_xlnm.") {
        ensure!(
            scope.is_some()
                && matches!(
                    name.as_str(),
                    "_xlnm.Extract"
                        | "_xlnm.Print_Area"
                        | "_xlnm.Print_Titles"
                        | "_xlnm._FilterDatabase"
                ),
            "unsupported built-in defined name or scope"
        );
    }
    let print_titles = name == "_xlnm.Print_Titles";
    let formula = if vba.is_some() && tokens.is_empty() {
        String::new()
    } else {
        decode_definition(tokens, tabs, books, refs, print_titles)?
    };
    Ok(Some(DefinedName {
        name,
        scope,
        hidden: flags & 1 != 0,
        formula,
        vba,
        comment: None,
    }))
}

fn decode_definition(
    mut tokens: &[u8],
    tabs: &[&str],
    books: &[bool],
    refs: &[(u16, u16, u16)],
    print_titles: bool,
) -> Result<String> {
    if let Some(&0x29) | Some(&0x49) | Some(&0x69) = tokens.first() {
        ensure!(
            tokens.len() >= 3 && usize::from(word(&tokens[1..])) == tokens.len() - 3,
            "unsupported name PtgMemFunc span"
        );
        tokens = &tokens[3..];
    }
    let mut stack = Vec::new();
    while let Some((&token, data)) = tokens.split_first() {
        if print_titles {
            ensure!(
                matches!(token, 0x10 | 0x3b | 0x5b | 0x7b),
                "unsupported Print_Titles definition"
            );
        }
        let (text, length) = match token {
            0x10 => {
                let second: String = stack.pop().context("invalid name union")?;
                let first: String = stack.pop().context("invalid name union")?;
                (format!("{first},{second}"), 0)
            }
            0x1d if data.len() == 1 && data[0] <= 1 => {
                ((if data[0] == 0 { "FALSE" } else { "TRUE" }).to_owned(), 1)
            }
            0x1e if data.len() == 2 => (word(data).to_string(), 2),
            0x1f if data.len() == 8 => (
                super::finite(f64::from_le_bytes(data.try_into()?))?.to_string(),
                8,
            ),
            0x17 if stack.is_empty() && data.len() >= 2 => {
                let count = usize::from(data[0]);
                let value = unicode(&data[2..], count, data[1])?;
                ensure!(
                    data.len() == 2 + count * (usize::from(data[1]) + 1),
                    "unsupported text expression in defined name"
                );
                (
                    format!("\"{}\"", value.replace('"', "\"\"")),
                    2 + count * (usize::from(data[1]) + 1),
                )
            }
            0x1c if stack.is_empty() && data.len() == 1 => (
                error_literal(*data.first().context("truncated name error")?)?.to_owned(),
                1,
            ),
            0x3a..=0x3d | 0x5a..=0x5d | 0x7a..=0x7d => {
                let subtype = token & 0x1f;
                let length = if matches!(subtype, 0x1a | 0x1c) {
                    6
                } else {
                    10
                };
                let operand = data
                    .get(..length)
                    .context("truncated defined-name sheet reference")?;
                let &(book, first, last) = refs
                    .get(usize::from(word(operand)))
                    .context("undefined name sheet reference")?;
                ensure!(
                    books.get(usize::from(book)) == Some(&true) && first == last,
                    "external or multi-sheet defined-name target"
                );
                let sheet = quote_sheet_name(
                    tabs.get(usize::from(first))
                        .context("missing defined-name sheet")?,
                );
                let address = match subtype {
                    0x1a => {
                        let col = word(&operand[4..]);
                        ensure!(col < 256, "relative defined-name cell reference");
                        row_col_to_cell_absolute(u32::from(word(&operand[2..])), col)
                    }
                    0x1b => name_area(&operand[2..], print_titles)?,
                    _ => "#REF!".to_owned(),
                };
                (format!("{sheet}!{address}"), length)
            }
            _ => bail!("unsupported defined-name formula token 0x{token:02x}"),
        };
        stack.push(text);
        tokens = data
            .get(length..)
            .context("truncated defined-name formula")?;
    }
    ensure!(stack.len() == 1, "incomplete defined-name formula");
    Ok(stack.remove(0))
}

fn name_area(data: &[u8], print_titles: bool) -> Result<String> {
    let (first_row, last_row) = (word(data), word(&data[2..]));
    let (first_col, last_col) = (word(&data[4..]), word(&data[6..]));
    ensure!(
        first_row <= last_row && first_col <= last_col && last_col < 256,
        "invalid or relative defined-name area"
    );
    if print_titles {
        if first_col == 0 && last_col == 255 {
            return Ok(format!(
                "${}:${}",
                u32::from(first_row) + 1,
                u32::from(last_row) + 1
            ));
        }
        if first_row == 0 && last_row == u16::MAX {
            let column = rust_xlsxwriter::utility::column_number_to_name;
            return Ok(format!("${}:${}", column(first_col), column(last_col)));
        }
        bail!("Print_Titles target is not a full row or column");
    }
    Ok(format!(
        "{}:{}",
        row_col_to_cell_absolute(u32::from(first_row), first_col),
        row_col_to_cell_absolute(u32::from(last_row), last_col)
    ))
}

pub(super) fn error_literal(code: u8) -> Result<&'static str> {
    Ok(match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0f => "#VALUE!",
        0x17 => "#REF!",
        0x1d => "#NAME?",
        0x24 => "#NUM!",
        0x2a => "#N/A",
        0x2b => "#GETTING_DATA",
        _ => bail!("unsupported defined-name error code 0x{code:02x}"),
    })
}
