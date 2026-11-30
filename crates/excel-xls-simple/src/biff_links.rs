use super::biff::{unicode, word, write_record, Position};
use super::biff_names::error_literal;
use super::package::Cache;
use anyhow::{bail, ensure, Context, Result};
use rust_xlsxwriter::utility::{quote_sheet_name, row_col_to_cell};
use std::collections::{BTreeMap, BTreeSet};

pub struct ExternalLink {
    pub target: ExternalTarget,
    pub resolved_target: Option<String>,
    pub sheets: Vec<String>,
    pub names: Vec<Option<ExternalName>>,
    pub cached_sheets: BTreeMap<usize, BTreeMap<Position, Option<Cache>>>,
    pub cache_references_complete: bool,
    pub referenced_cache_ranges: Vec<ExternalCacheReference>,
}

#[derive(Clone, Debug, Eq, Ord, PartialEq, PartialOrd)]
pub struct ExternalCacheReference {
    pub first_sheet: usize,
    pub last_sheet: usize,
    pub first: Position,
    pub last: Position,
}

impl ExternalCacheReference {
    pub fn contains(&self, sheet: usize, position: Position) -> bool {
        (self.first_sheet..=self.last_sheet).contains(&sheet)
            && (self.first.0..=self.last.0).contains(&position.0)
            && (self.first.1..=self.last.1).contains(&position.1)
    }
}

pub struct ExternalName {
    pub name: String,
    pub scope: Option<usize>,
    pub target: usize,
    pub address: String,
}

pub enum ExternalTarget {
    SourceRelative {
        parents: usize,
        components: Vec<String>,
    },
    WindowsAbsolute(String),
    SourceDrive(String),
    Web(String),
}

#[derive(Default)]
pub struct LinkRecords {
    pub links: Vec<ExternalLink>,
    supbooks: Vec<Option<usize>>,
    pending_cache: Option<(usize, usize, u16)>,
    previous_external_record: bool,
}

impl LinkRecords {
    pub fn read_extended_globals(
        &mut self,
        records: &[(u16, &[u8])],
        mut resolve: impl FnMut(&ExternalLink) -> Result<String>,
        omitted: &mut Vec<String>,
    ) {
        let starts = std::iter::once(0)
            .chain(
                records
                    .iter()
                    .enumerate()
                    .skip(1)
                    .filter_map(|(index, record)| (record.0 == 0x01ae).then_some(index)),
            )
            .chain(std::iter::once(records.len()))
            .collect::<Vec<_>>();
        for group in starts.windows(2) {
            let records = &records[group[0]..group[1]];
            let has_supbook = records.first().is_some_and(|record| record.0 == 0x01ae);
            let original_books = self.supbooks.len();
            let original_links = self.links.len();
            self.previous_external_record = false;
            let result = (|| -> Result<()> {
                let mut chunks = records.iter().copied().peekable();
                let mut seen_cache_sheets = BTreeSet::new();
                while let Some((kind, data)) = chunks.next() {
                    if kind == 0x01ae && chunks.peek().is_some_and(|&(kind, _)| kind == 0x003c) {
                        let mut joined = data.to_vec();
                        let mut boundaries = Vec::new();
                        while let Some(&(0x003c, continuation)) = chunks.peek() {
                            ensure!(!continuation.is_empty(), "empty SupBook continuation");
                            boundaries.push(joined.len());
                            joined.extend_from_slice(continuation);
                            chunks.next();
                        }
                        self.read_supbook(&joined, true, &boundaries)?;
                        self.previous_external_record = false;
                    } else if kind == 0x0059 {
                        let mut rows = Vec::new();
                        let mut continued = false;
                        while let Some(&(kind @ (0x005a | 0x003c), payload)) = chunks.peek() {
                            if kind == 0x005a {
                                rows.push(payload);
                            } else {
                                continued = true;
                            }
                            chunks.next();
                        }
                        if let Err(error) =
                            self.read_extended_cache(data, &rows, continued, &mut seen_cache_sheets)
                        {
                            omitted.push(format!(
                                "第 {} 个 BIFF 工作簿链接的部分工作表缓存未迁移：{error:#}",
                                original_books + 1
                            ));
                        }
                        self.previous_external_record = false;
                    } else if kind == 0x005a {
                        omitted.push("缺少所属 XCT 的外部缓存行已略过".into());
                        self.previous_external_record = false;
                    } else if kind == 0x0023 {
                        if let Some(index) = self.supbooks.last().copied().flatten() {
                            let link = &mut self.links[index];
                            let mut continued = false;
                            while chunks.peek().is_some_and(|&(kind, _)| kind == 0x003c) {
                                continued = true;
                                chunks.next();
                            }
                            let result = if continued {
                                Err(anyhow::anyhow!("continued external defined name"))
                            } else {
                                link.parse_name(data)
                            };
                            match result {
                                Ok(name) => link.names.push(Some(name)),
                                Err(error) => {
                                    link.names.push(None);
                                    omitted.push(format!(
                                        "第 {} 个 BIFF 工作簿链接的第 {} 个定义名称未迁移：{error:#}",
                                        original_books + 1, link.names.len()
                                    ));
                                }
                            }
                        }
                        self.previous_external_record = false;
                    } else {
                        self.read(kind, data, true)?;
                    }
                }
                ensure!(
                    self.pending_cache.is_none(),
                    "incomplete external cell cache (missing CRN)"
                );
                for link in &mut self.links[original_links..] {
                    link.resolved_target = Some(resolve(link)?);
                }
                Ok(())
            })();
            if let Err(error) = result {
                self.pending_cache = None;
                self.links.truncate(original_links);
                self.supbooks.truncate(original_books);
                if has_supbook {
                    self.supbooks.push(None); // Leave all following BIFF reference indexes intact.
                    omitted.push(format!(
                        "第 {} 个 BIFF 工作簿链接未迁移：{error:#}",
                        original_books + 1
                    ));
                } else {
                    omitted.push(format!("无法归属的 BIFF 外部链接元数据未迁移：{error:#}"));
                }
            }
        }
    }

    pub fn read(&mut self, kind: u16, data: &[u8], extended: bool) -> Result<()> {
        if let Some((book, sheet, count)) = self.pending_cache {
            ensure!(
                kind == 0x005a,
                "incomplete external cell cache (missing CRN)"
            );
            let cache = self.links[book].cached_sheets.get_mut(&sheet).unwrap();
            read_cached_row(data, cache)?;
            self.pending_cache = (count > 1).then(|| (book, sheet, count - 1));
            self.previous_external_record = true;
            return Ok(());
        }
        match kind {
            0x01ae => self.read_supbook(data, extended, &[])?,
            0x0059 => {
                let (book, sheet, count) = self.cache_header(data)?;
                let link = &mut self.links[book];
                ensure!(
                    link.cached_sheets.insert(sheet, BTreeMap::new()).is_none(),
                    "duplicate external sheet cache"
                );
                self.pending_cache = (count != 0).then_some((book, sheet, count));
            }
            0x005a => bail!("orphan external cell cache record"),
            0x0023 => {
                if let Some(index) = self.supbooks.last().copied().flatten() {
                    ensure!(extended, "external defined names are unsupported");
                    let link = &mut self.links[index];
                    let name = link.parse_name(data)?;
                    link.names.push(Some(name));
                }
            }
            0x003c if self.previous_external_record => bail!("continued external-link record"),
            _ => {}
        }
        // In the extended profile XTI arrays, including their continuations,
        // are decoded independently of the supporting workbook records.
        self.previous_external_record = (matches!(kind, 0x01ae | 0x0059 | 0x0023)
            || !extended && kind == 0x0017)
            && self.supbooks.last().is_some_and(Option::is_some);
        Ok(())
    }

    fn cache_header(&self, data: &[u8]) -> Result<(usize, usize, u16)> {
        ensure!(data.len() == 4, "invalid XCT record");
        let book = self
            .supbooks
            .last()
            .copied()
            .flatten()
            .context("XCT has no external workbook")?;
        let sheet = usize::from(word(&data[2..]));
        ensure!(
            sheet < self.links[book].sheets.len(),
            "external cache sheet index is out of range"
        );
        let count = i16::from_le_bytes(data[..2].try_into()?).unsigned_abs();
        Ok((book, sheet, count))
    }

    fn read_extended_cache(
        &mut self,
        header: &[u8],
        rows: &[&[u8]],
        continued: bool,
        seen: &mut BTreeSet<usize>,
    ) -> Result<()> {
        let (book, sheet, count) = self.cache_header(header)?;
        let link = &mut self.links[book];
        if !seen.insert(sheet) {
            link.cached_sheets.remove(&sheet);
            bail!("duplicate external sheet cache (sheet index {sheet})");
        }
        ensure!(!continued, "continued external cache (sheet index {sheet})");
        ensure!(
            rows.len() == usize::from(count),
            "incomplete external cell cache (missing CRN or extra rows, sheet index {sheet})"
        );
        let mut values = BTreeMap::new();
        for row in rows {
            read_cached_row(row, &mut values)
                .with_context(|| format!("external cache sheet index {sheet}"))?;
        }
        for value in values.values() {
            if let Some(Cache::Text(text)) = value {
                super::package::escape_text(text)
                    .with_context(|| format!("external cache sheet index {sheet}"))?;
            }
        }
        link.cached_sheets.insert(sheet, values);
        Ok(())
    }

    fn read_supbook(&mut self, data: &[u8], extended: bool, boundaries: &[usize]) -> Result<()> {
        let link = match data {
            [_, _, 0x01, 0x04 | 0x3a] if boundaries.is_empty() => None,
            _ => {
                let link = ExternalLink::read(data, extended, boundaries)?;
                let index = self.links.len();
                self.links.push(link);
                Some(index)
            }
        };
        self.supbooks.push(link);
        Ok(())
    }

    fn link_index(&self, supbook: u16) -> Result<usize> {
        self.supbooks
            .get(usize::from(supbook))
            .copied()
            .flatten()
            .context("unresolved external workbook reference")
    }

    pub fn formula_name(&self, supbook: u16, first: u16, last: u16, index: u32) -> Result<String> {
        let link = self.link_index(supbook)?;
        let book = &self.links[link];
        let index = usize::try_from(index)?
            .checked_sub(1)
            .context("zero PtgNameX index")?;
        let name = book
            .names
            .get(index)
            .and_then(Option::as_ref)
            .context("unknown external defined name")?;
        let prefix = match name.scope {
            None if first == 0xfffe && last == 0xfffe => format!("[{}]", link + 1),
            Some(scope) if first == last && usize::from(first) == scope => {
                qualified_sheet(link + 1, &book.sheets[scope])
            }
            _ => bail!("PtgNameX scope disagrees with ExternDocName"),
        };
        Ok(format!("{prefix}!{}", name.name))
    }

    pub fn formula_reference(
        &self,
        supbook: u16,
        first: u16,
        last: u16,
        operand: &[u8],
    ) -> Result<String> {
        let link = self.link_index(supbook)?;
        let tabs = self.links[link]
            .sheets
            .get(usize::from(first)..=usize::from(last))
            .context("invalid external worksheet span")?;
        let quoted = match tabs {
            [tab] => quote_sheet_name(tab),
            [first, .., last] => {
                let first = first.replace('\'', "''");
                let last = last.replace('\'', "''");
                format!("'{first}:{last}'")
            }
            [] => bail!("invalid external worksheet span"),
        };
        let name = attach_book_index(link + 1, &quoted);
        let address = match operand.len() {
            4 => cell_ref(word(operand), word(&operand[2..]))?,
            8 => {
                let first = cell_ref(word(operand), word(&operand[4..]))?;
                let last = cell_ref(word(&operand[2..]), word(&operand[6..]))?;
                format!("{first}:{last}")
            }
            _ => bail!("unsupported external reference address"),
        };
        Ok(format!("{name}!{address}"))
    }

    pub fn cache_reference(
        &self,
        supbook: u16,
        first_sheet: u16,
        last_sheet: u16,
        operand: &[u8],
    ) -> Result<(usize, ExternalCacheReference)> {
        let link = self.link_index(supbook)?;
        ensure!(
            first_sheet <= last_sheet && usize::from(last_sheet) < self.links[link].sheets.len(),
            "invalid external cache worksheet span"
        );
        let (first_row, last_row, first_col, last_col) = match operand.len() {
            4 => {
                let row = u32::from(word(operand));
                let col = u32::from(word(&operand[2..]) & 0x3fff);
                (row, row, col, col)
            }
            8 => (
                u32::from(word(operand)),
                u32::from(word(&operand[2..])),
                u32::from(word(&operand[4..]) & 0x3fff),
                u32::from(word(&operand[6..]) & 0x3fff),
            ),
            _ => bail!("unsupported external cache reference address"),
        };
        ensure!(
            first_row <= last_row && first_col <= last_col && last_col < 256,
            "invalid external cache reference bounds"
        );
        Ok((
            link,
            ExternalCacheReference {
                first_sheet: usize::from(first_sheet),
                last_sheet: usize::from(last_sheet),
                first: (first_row, first_col),
                last: (last_row, last_col),
            },
        ))
    }
}

pub(super) fn read_extended_xtis(
    records: &[(u16, &[u8])],
    omitted: &mut Vec<String>,
) -> (Vec<(u16, u16, u16)>, bool) {
    let mut references = Vec::new();
    let mut rewrite = false;
    let mut next = 0;
    while let Some(&(kind, payload)) = records.get(next) {
        let index = next;
        next += 1;
        if kind != 0x0017 {
            continue;
        }
        let Some(header) = payload.get(..2) else {
            omitted.push(format!(
                "BIFF ExternSheet 记录 {index} 缺少引用计数，无法定位该记录及后续的引用；保留受影响公式可读取的原缓存"
            ));
            return (references, true);
        };
        let declared = usize::from(word(header));
        let mut bytes = payload[2..].to_vec();
        let mut extra = false;
        while let Some(&(0x003c, continuation)) = records.get(next) {
            rewrite = true;
            let available = (declared * 6).saturating_sub(bytes.len());
            extra |= continuation.len() > available;
            bytes.extend_from_slice(&continuation[..available.min(continuation.len())]);
            next += 1;
        }
        let remaining_indices = usize::from(u16::MAX) + 1 - references.len();
        let count = declared.min(remaining_indices);
        let usable = (bytes.len() / 6).min(count);
        references.extend(
            bytes[..usable * 6]
                .chunks_exact(6)
                .map(|entry| (word(entry), word(&entry[2..]), word(&entry[4..]))),
        );
        // Missing entries remain unusable while retaining the positions of
        // later confirmed references in both our parser and Calamine.
        references.resize(
            references.len() + count - usable,
            (u16::MAX, u16::MAX, u16::MAX),
        );
        if usable != declared || bytes.len() != declared * 6 || extra {
            rewrite = true;
            omitted.push(format!(
                "BIFF ExternSheet 记录 {index} 声明 {declared} 项引用，已保留 {usable} 个可解析的引用项；记录长度异常或超出可寻址范围"
            ));
        }
    }
    (references, rewrite)
}

pub(super) fn write_private_xtis(
    stream: &mut Vec<u8>,
    references: &[(u16, u16, u16)],
) -> Result<()> {
    // Calamine appends XTI indexes from each ExternSheet record. Stay within
    // BIFF8's 8224-byte record body limit and avoid Continue in the private copy.
    for entries in references.chunks(1370) {
        let mut body = (entries.len() as u16).to_le_bytes().to_vec();
        for &(book, first, last) in entries {
            body.extend_from_slice(&book.to_le_bytes());
            body.extend_from_slice(&first.to_le_bytes());
            body.extend_from_slice(&last.to_le_bytes());
        }
        write_record(stream, 0x0017, &body)?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn external_cache_reference_masks_biff_relative_column_flags() -> Result<()> {
        let mut supbook = 1_u16.to_le_bytes().to_vec();
        for text in [b"\x01linked.xls".as_slice(), b"Data".as_slice()] {
            supbook.extend(u16::try_from(text.len())?.to_le_bytes());
            supbook.push(0);
            supbook.extend(text);
        }
        let mut links = LinkRecords::default();
        links.read(0x01ae, &supbook, true)?;

        // Area A1:B1; the last BIFF column word includes relative row/column flags.
        let operand = [0, 0, 0, 0, 0, 0, 1, 0xc0];
        let (link, range) = links.cache_reference(0, 0, 0, &operand)?;
        assert_eq!(link, 0);
        assert_eq!(range.first, (0, 0));
        assert_eq!(range.last, (0, 1));
        assert!(range.contains(0, (0, 1)));
        assert!(!range.contains(0, (0, 2)));
        Ok(())
    }

    #[test]
    fn extended_links_keep_source_indexes_after_omitting_one_workbook() -> Result<()> {
        let supbook = |filename: &[u8]| -> Result<Vec<u8>> {
            let mut record = 1_u16.to_le_bytes().to_vec();
            for text in [filename, b"Data"] {
                record.extend(u16::try_from(text.len())?.to_le_bytes());
                record.push(0);
                record.extend(text);
            }
            Ok(record)
        };
        let first = supbook(b"missing-cache.xls")?;
        let second = supbook(b"retained.xls")?;
        let third = supbook(b"unresolved.xls")?;
        let mut links = LinkRecords::default();
        let mut omitted = Vec::new();
        links.read_extended_globals(
            &[
                (0x01ae, &first),
                (0x0059, &[1, 0, 0, 0]), // First workbook is missing its CRN.
                (0x01ae, &second),
                (0x01ae, &third),
            ],
            |link| match &link.target {
                ExternalTarget::SourceRelative { components, .. }
                    if components
                        .first()
                        .is_some_and(|name| name == "missing-cache.xls") =>
                {
                    Ok("../missing-cache.xls".to_owned())
                }
                ExternalTarget::SourceRelative { components, .. }
                    if components
                        .first()
                        .is_some_and(|name| name == "retained.xls") =>
                {
                    Ok("../retained.xls".to_owned())
                }
                _ => bail!("unresolved test target"),
            },
            &mut omitted,
        );
        assert_eq!(links.links.len(), 2);
        assert!(links.links[0].cached_sheets.is_empty());
        assert_eq!(
            links.links[1].resolved_target.as_deref(),
            Some("../retained.xls")
        );
        assert_eq!(links.formula_reference(0, 0, 0, &[0; 4])?, "[1]Data!$A$1");
        assert_eq!(links.formula_reference(1, 0, 0, &[0; 4])?, "[2]Data!$A$1");
        assert!(links.formula_reference(2, 0, 0, &[0; 4]).is_err());
        assert_eq!(omitted.len(), 2);
        assert!(omitted[0].contains("missing CRN"));
        assert!(omitted[1].contains("第 3 个"));
        Ok(())
    }
}

pub fn qualified_sheet(number: usize, tab: &str) -> String {
    attach_book_index(number, &quote_sheet_name(tab))
}

fn attach_book_index(number: usize, quoted: &str) -> String {
    match quoted.strip_prefix('\'') {
        Some(rest) => format!("'[{number}]{rest}"),
        None => format!("[{number}]{quoted}"),
    }
}

impl ExternalLink {
    fn parse_name(&self, data: &[u8]) -> Result<ExternalName> {
        ensure!(data.len() >= 8, "truncated ExternDocName");
        ensure!(
            word(data) == 0 && word(&data[4..]) == 0,
            "unsupported ExternDocName flags"
        );
        let scope = usize::from(word(&data[2..])).checked_sub(1);
        ensure!(
            scope.is_none_or(|tab| tab < self.sheets.len()),
            "external name scope is out of range"
        );
        let count = usize::from(data[6]);
        let options = data[7];
        let name = unicode(&data[8..], count, options)?;
        let mut spelling = name.bytes();
        ensure!(
            spelling
                .next()
                .is_some_and(|ch| ch.is_ascii_alphabetic() || ch == b'_')
                && spelling.all(|ch| ch.is_ascii_alphanumeric() || matches!(ch, b'_' | b'.')),
            "unsupported external defined name spelling"
        );
        ensure!(
            !self
                .names
                .iter()
                .flatten()
                .any(|prior| prior.scope == scope && prior.name.eq_ignore_ascii_case(&name)),
            "duplicate external defined name"
        );
        let tail = &data[8 + count * (usize::from(options) + 1)..];
        let (size, formula) = tail
            .split_at_checked(2)
            .context("truncated external name formula")?;
        ensure!(
            usize::from(word(size)) == formula.len()
                && matches!(
                    (formula.first(), formula.len()),
                    (Some(0x3a), 9) | (Some(0x3b), 13)
                ),
            "unsupported external name definition"
        );
        let target = usize::from(word(&formula[1..]));
        ensure!(
            target < self.sheets.len() && target == usize::from(word(&formula[3..])),
            "unsupported external name target sheet span"
        );
        let absolute_cell = |row, col| -> Result<String> {
            ensure!(
                col < 256,
                "unsupported relative or invalid external name address"
            );
            cell_ref(row, col)
        };
        let address = if formula[0] == 0x3a {
            absolute_cell(word(&formula[5..]), word(&formula[7..]))?
        } else {
            let (r0, r1) = (word(&formula[5..]), word(&formula[7..]));
            let (c0, c1) = (word(&formula[9..]), word(&formula[11..]));
            ensure!(r0 <= r1 && c0 <= c1, "reversed external name area");
            format!("{}:{}", absolute_cell(r0, c0)?, absolute_cell(r1, c1)?)
        };
        Ok(ExternalName {
            name,
            scope,
            target,
            address,
        })
    }

    fn read(data: &[u8], extended: bool, boundaries: &[usize]) -> Result<Self> {
        ensure!(data.len() >= 5, "invalid external SupBook record");
        let sheet_count = usize::from(word(data));
        ensure!(
            sheet_count != 0,
            "unsupported DDE, OLE or empty external workbook"
        );
        let mut fields = &data[2..];
        let mut boundaries = boundaries.iter().copied().peekable();
        let mut read_field = |fields: &mut &[u8]| -> Result<String> {
            let text = read_unicode(fields)?;
            let end = data.len() - fields.len();
            if let Some(boundary) = boundaries.peek().copied() {
                ensure!(
                    boundary >= end,
                    "SupBook continuation splits an external link text field"
                );
                if boundary == end {
                    boundaries.next();
                }
            }
            Ok(text)
        };
        let path = read_field(&mut fields)?;
        let target = ExternalTarget::read(&path, extended)?;
        let mut sheets = Vec::new();
        for _ in 0..sheet_count {
            let sheet = read_field(&mut fields)?;
            ensure!(
                !sheet.is_empty()
                    && sheet.trim() != ""
                    && !sheet.starts_with('\'')
                    && !sheet.ends_with('\'')
                    && sheet.encode_utf16().count() <= 31
                    && !sheet.contains(['[', ']', ':', '/', '\\', '?', '*'])
                    && !sheet.chars().any(char::is_control),
                "invalid external worksheet name"
            );
            ensure!(
                !sheets
                    .iter()
                    .any(|name: &String| name.to_uppercase() == sheet.to_uppercase()),
                "duplicate external worksheet name"
            );
            sheets.push(sheet);
        }
        ensure!(
            fields.is_empty(),
            "supplementary external workbook metadata"
        );
        Ok(Self {
            target,
            resolved_target: None,
            sheets,
            names: Vec::new(),
            cached_sheets: BTreeMap::new(),
            cache_references_complete: false,
            referenced_cache_ranges: Vec::new(),
        })
    }
}

impl ExternalTarget {
    fn read(path: &str, extended: bool) -> Result<Self> {
        if let (true, Some(transfer)) = (extended, path.strip_prefix("\u{01}\u{05}")) {
            return read_web_target(transfer).map(Self::Web);
        }
        if let (true, Some(path)) = (extended, path.strip_prefix("\u{01}\u{02}")) {
            ensure!(
                path.split('\u{03}').all(is_path_component)
                    && path
                        .rsplit('\u{03}')
                        .next()
                        .is_some_and(is_workbook_filename),
                "unsupported external workbook path relative to the source drive"
            );
            return Ok(Self::SourceDrive(path.replace('\u{03}', "\\")));
        }
        if let (true, Some(volume)) = (extended, path.strip_prefix("\u{01}\u{01}")) {
            let (root, path) = if let Some(unc) = volume.strip_prefix('@') {
                let (server, remainder) = unc
                    .split_once('\u{03}')
                    .context("external workbook UNC path is missing a share")?;
                let (share, path) = remainder
                    .split_once('\u{03}')
                    .context("external workbook UNC path is missing a workbook")?;
                ensure!(
                    crate::ooxml_links::is_file_server(server) && is_path_component(share),
                    "invalid external workbook UNC server or share"
                );
                (format!("\\\\{server}\\{share}\\"), path)
            } else {
                let drive = volume
                    .as_bytes()
                    .first()
                    .filter(|byte| byte.is_ascii_alphabetic())
                    .context("invalid external workbook drive letter")?;
                (format!("{}:\\", char::from(*drive)), &volume[1..])
            };
            ensure!(
                path.split('\u{03}').all(is_path_component)
                    && path
                        .rsplit('\u{03}')
                        .next()
                        .is_some_and(is_workbook_filename),
                "unsupported absolute external workbook path"
            );
            return Ok(Self::WindowsAbsolute(root + &path.replace('\u{03}', "\\")));
        }

        let encoded = path.strip_prefix('\u{01}');
        if let (true, Some(encoded)) = (extended, encoded) {
            let relative = encoded.trim_start_matches('\u{04}');
            let parents = encoded.len() - relative.len();
            let components = relative.split('\u{03}').collect::<Vec<_>>();
            ensure!(
                components.iter().all(|name| is_path_component(name))
                    && components
                        .last()
                        .is_some_and(|name| is_workbook_filename(name)),
                "unsupported relative BIFF external workbook path"
            );
            return Ok(Self::SourceRelative {
                parents,
                components: components.into_iter().map(str::to_owned).collect(),
            });
        }
        let basename = encoded.unwrap_or(path);
        ensure!(
            is_path_component(basename) && is_workbook_filename(basename),
            "unsupported external workbook path (expected a workbook in the source directory)"
        );
        Ok(Self::SourceRelative {
            parents: 0,
            components: vec![basename.to_owned()],
        })
    }
}

fn read_web_target(transfer: &str) -> Result<String> {
    let count = transfer
        .chars()
        .next()
        .context("missing BIFF transfer path length")?;
    let address = &transfer[count.len_utf8()..];
    ensure!(
        u32::from(count) <= 255 && address.encode_utf16().count() == u32::from(count) as usize,
        "invalid BIFF transfer path length"
    );
    let address = address.replace('\u{03}', "/");
    let (scheme, endpoint) = address
        .split_once("://")
        .context("invalid BIFF transfer path scheme")?;
    ensure!(
        matches!(scheme, "http" | "https"),
        "UNSUPPORTED: external workbook transfer protocol"
    );
    let (authority, path) = endpoint
        .split_once('/')
        .context("BIFF web link is missing a workbook path")?;
    let host = if let Some((host, port)) = authority.split_once(':') {
        ensure!(
            !port.is_empty()
                && port.bytes().all(|byte| byte.is_ascii_digit())
                && port.parse::<u16>().is_ok_and(|number| number != 0),
            "invalid BIFF web link port"
        );
        host
    } else {
        authority
    };
    ensure!(
        crate::ooxml_links::is_file_server(host),
        "UNSUPPORTED: BIFF web link authority must be a simple host without credentials"
    );
    ensure!(
        !path.contains(['?', '#', '[', ']'])
            && !path.chars().any(char::is_control)
            && path.rsplit('/').next().is_some_and(is_workbook_filename),
        "UNSUPPORTED: BIFF web link must reference a workbook path without a query or fragment"
    );
    crate::hyperlinks::normalize_uri(&address).context("invalid BIFF external workbook URI")
}

fn is_path_component(name: &str) -> bool {
    !name.is_empty()
        && !name.ends_with([' ', '.'])
        && !name.contains(['\\', '/', ':', '*', '?', '"', '<', '>', '|'])
        && !name.chars().any(char::is_control)
}

fn is_workbook_filename(name: &str) -> bool {
    name.rsplit_once('.').is_some_and(|(stem, suffix)| {
        !stem.trim().is_empty()
            && matches!(
                suffix.to_ascii_lowercase().as_str(),
                "xls" | "xlsx" | "xlsm" | "xlsb"
            )
    })
}

fn read_unicode(fields: &mut &[u8]) -> Result<String> {
    let header = fields.get(..3).context("truncated external link text")?;
    let (count, flags) = (usize::from(word(header)), header[2]);
    let value = unicode(&fields[3..], count, flags)?;
    *fields = &fields[3 + count * (usize::from(flags) + 1)..];
    Ok(value)
}

fn read_cached_row(data: &[u8], cache: &mut BTreeMap<Position, Option<Cache>>) -> Result<()> {
    let header = data.get(..4).context("truncated external CRN header")?;
    let row = u32::from(word(&header[2..]));
    ensure!(header[1] <= header[0], "invalid external CRN column range");
    let mut values = &data[4..];
    for col in header[1]..=header[0] {
        let (&kind, rest) = values
            .split_first()
            .context("missing external cached value")?;
        values = rest;
        let value = if kind == 0x02 {
            Some(Cache::Text(read_unicode(&mut values)?))
        } else {
            let body = values.get(..8).context("truncated external cached value")?;
            values = &values[8..];
            match kind {
                0x00 => None,
                0x01 => Some(Cache::Number(
                    super::finite(f64::from_le_bytes(body.try_into()?))?.to_string(),
                )),
                0x04 if body[0] <= 1 => Some(Cache::Boolean(body[0] != 0)),
                0x10 => Some(Cache::Error(error_literal(body[0])?.to_owned())),
                _ => bail!("unsupported external cached value type 0x{kind:02x}"),
            }
        };
        ensure!(
            cache.insert((row, u32::from(col)), value).is_none(),
            "duplicate external cached cell"
        );
    }
    ensure!(values.is_empty(), "supplementary external cache bytes");
    Ok(())
}

fn cell_ref(row: u16, column: u16) -> Result<String> {
    let col = column & 0x3fff;
    ensure!(col < 256, "invalid external reference column");
    let address = row_col_to_cell(u32::from(row), col);
    let split = address
        .find(|ch: char| ch.is_ascii_digit())
        .context("invalid cell address")?;
    let col_marker = if column & 0x4000 == 0 { "$" } else { "" };
    let row_marker = if column & 0x8000 == 0 { "$" } else { "" };
    Ok(format!(
        "{col_marker}{}{row_marker}{}",
        &address[..split],
        &address[split..]
    ))
}

// Calamine's BIFF decoder renders the text of PtgName operands. Use generated
// labels solely in its internal input to render exact external reference text
// in any formula position, without changing the original formula-cache bytes.
pub struct ReferenceLabels {
    original_count: u32,
    labels: BTreeMap<String, u32>,
}

impl ReferenceLabels {
    pub fn new(original_count: usize) -> Result<Self> {
        Ok(Self {
            original_count: u32::try_from(original_count)?,
            labels: BTreeMap::new(),
        })
    }

    pub fn index(&mut self, reference: String) -> Result<u32> {
        let next = self
            .original_count
            .checked_add(u32::try_from(self.labels.len())?)
            .and_then(|value| value.checked_add(1))
            .context("too many external references")?;
        Ok(*self.labels.entry(reference).or_insert(next))
    }

    pub fn write(&self, workbook: &mut Vec<u8>) -> Result<()> {
        let mut references: Vec<_> = self.labels.iter().collect();
        references.sort_unstable_by_key(|(_, index)| **index);
        for (reference, _) in references {
            let chars: Vec<_> = reference.encode_utf16().collect();
            let mut body = vec![0; 15];
            body[3] = u8::try_from(chars.len()).context("external reference too long to decode")?;
            body[4] = 2;
            body[14] = 1; // Unicode BIFF string.
            body.extend(chars.into_iter().flat_map(u16::to_le_bytes));
            body.extend_from_slice(&[0x1c, 0x1d]); // Private operand label; definition is unused.
            write_record(workbook, 0x0018, &body)?;
        }
        Ok(())
    }
}
