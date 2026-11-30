use crate::auto_filter;
use crate::biff::{formula_record, unicode, word, Position};
use crate::package::SHEET_NS;
use anyhow::{bail, ensure, Context, Result};
use calamine::Data;
use roxmltree::Document;
use rust_xlsxwriter::{
    utility::row_col_to_cell, Formula, Table, TableColumn, TableFunction, TableStyle, Worksheet,
};
use std::collections::{BTreeMap, BTreeSet};

pub struct SheetTable {
    pub name: String,
    bounds: [u16; 4],
    headers: Vec<String>,
    totals: Option<Vec<TotalColumn>>,
    autofilter: bool,
    pub filter_active: bool,
    filter_columns: BTreeMap<u16, (bool, String)>,
    sort_state: String,
    style: Option<(TableStyle, u16)>,
    display_name: Option<String>,
}

enum TotalColumn {
    Plain,
    Builtin(TableFunction, u8),
    Label(String),
    Custom(Vec<u8>),
}

impl SheetTable {
    pub fn read_all(
        sheet_records: &[(u16, &[u8])],
        mut report: impl FnMut(usize, anyhow::Error),
    ) -> Vec<Self> {
        let starts = std::iter::once(0)
            .chain(
                sheet_records
                    .iter()
                    .enumerate()
                    .skip(1)
                    .filter_map(|(i, (kind, _))| matches!(kind, 0x0872 | 0x0878).then_some(i)),
            )
            .chain(std::iter::once(sheet_records.len()))
            .collect::<Vec<_>>();
        let mut tables: Vec<Self> = Vec::new();
        let mut ids = BTreeSet::new();
        for window in starts.windows(2) {
            let start = window[0];
            let result = Self::read_group(&sheet_records[start..window[1]], sheet_records)
                .and_then(|group| {
                    if let Some((id, table)) = group {
                        ensure!(!ids.contains(&id), "duplicate BIFF table ID");
                        ensure!(
                            tables
                                .iter()
                                .all(|previous| !previous.overlaps(table.bounds)),
                            "BIFF 表格与前面已迁移的表格重叠"
                        );
                        ids.insert(id);
                        tables.push(table);
                    }
                    Ok(())
                });
            if let Err(error) = result {
                report(start, error);
            }
        }
        tables
    }

    fn read_group(
        group: &[(u16, &[u8])],
        sheet_records: &[(u16, &[u8])],
    ) -> Result<Option<(u32, Self)>> {
        let mut table = None;
        let mut current_id = None;
        let mut records = group.iter().copied().peekable();
        while let Some((kind, data)) = records.next() {
            match kind {
                0x0872 | 0x0878 => {
                    let (id, parsed) = Self::read(kind, data)?;
                    table = Some(parsed);
                    current_id = Some(id);
                }
                0x0877 => {
                    ensure!(
                        data.len() >= 18
                            && word(data) == 0x0877
                            && current_id == Some(dword(&data[14..])),
                        "BIFF table List12 has no matching table definition"
                    );
                    let table = table.as_mut().context("BIFF table List12 without table")?;
                    table.read_list12(word(&data[12..]), &data[18..])?;
                }
                0x0875 => bail!("unsupported continued BIFF table"),
                0x087e if auto_filter::is_table_filter(data) => {
                    let id = current_id
                        .context("BIFF table AutoFilter12 without matching table definition")?;
                    let table = table
                        .as_mut()
                        .context("BIFF table AutoFilter12 without table")?;
                    ensure!(
                        table.autofilter,
                        "BIFF table AutoFilter12 requires filter buttons"
                    );
                    let (column, hidden, condition) = auto_filter::read_advanced(
                        data,
                        table.filter_bounds(),
                        Some(id),
                        &mut records,
                    )?;
                    ensure!(
                        usize::from(column) < table.headers.len(),
                        "BIFF table AutoFilter12 column is out of range"
                    );
                    let (was_hidden, existing) = table.filter_columns.entry(column).or_default();
                    ensure!(
                        existing.is_empty(),
                        "duplicate BIFF table filter for column {column}"
                    );
                    *was_hidden |= hidden;
                    *existing = condition;
                    ensure!(
                        !records.peek().is_some_and(|&(kind, _)| kind == 0x087f),
                        "unexpected continuation after BIFF table AutoFilter12"
                    );
                }
                0x0895 if auto_filter::is_table_sort(data) => {
                    let id = current_id
                        .context("unsupported BIFF sort scope: no matching table definition")?;
                    let table = table.as_mut().context("BIFF table sort without table")?;
                    ensure!(
                        table.sort_state.is_empty(),
                        "duplicate BIFF table sort state"
                    );
                    let [top, bottom, left, right] = table.filter_bounds();
                    table.sort_state = auto_filter::read_sort_state(
                        data,
                        [top + 1, bottom, left, right],
                        Some(id),
                        &mut records,
                    )?;
                    ensure!(
                        !records.peek().is_some_and(|&(kind, _)| kind == 0x087f),
                        "unexpected continuation after BIFF table sort"
                    );
                }
                _ => {}
            }
        }
        if let Some(table) = &mut table {
            if let Some(display_name) = table.display_name.take().filter(|name| !name.is_empty()) {
                ensure!(
                    table.name.is_empty() || table.name == display_name,
                    "BIFF table has conflicting names"
                );
                if table.name.is_empty() {
                    table.name = display_name;
                }
            }
            check_name(&table.name)?;
            ensure!(
                table.filter_active
                    == table
                        .filter_columns
                        .values()
                        .any(|(_, condition)| !condition.is_empty()),
                "BIFF table filter state disagrees with its stored conditions"
            );
            verify_custom_totals(std::slice::from_ref(table), sheet_records)?;
        }
        Ok(current_id.zip(table))
    }

    fn read_list12(&mut self, kind: u16, mut data: &[u8]) -> Result<()> {
        match kind {
            0 => read_unformatted_block_level(&mut data)?,
            1 => {
                ensure!(self.style.is_none(), "duplicate BIFF table style");
                let flags = word(take(&mut data, 2)?);
                let name = text(&mut data)?;
                self.style = Some((builtin_style(&name)?, flags));
            }
            2 => {
                ensure!(
                    self.display_name.is_none(),
                    "duplicate BIFF table display name"
                );
                self.display_name = Some(text(&mut data)?);
                let comment = text(&mut data)?;
                ensure!(comment.is_empty(), "unsupported BIFF table comment");
            }
            _ => bail!("unsupported BIFF table block formatting or List12 type"),
        }
        ensure!(data.is_empty(), "unexpected trailing BIFF List12 data");
        Ok(())
    }

    fn read(kind: u16, data: &[u8]) -> Result<(u32, Self)> {
        let feature12 = kind == 0x0878;
        ensure!(
            data.len() >= 99
                && word(data) == kind
                && word(&data[12..]) == 5
                && word(&data[19..]) == 1,
            "unsupported BIFF table header or multiple ranges"
        );
        let [top, bottom, left, right] = [27, 29, 31, 33].map(|offset| word(&data[offset..]));
        ensure!(
            top < bottom && left <= right && right < 256,
            "invalid BIFF table range"
        );
        let mut feature = &data[35..];
        let declared = dword(&data[21..]) as usize;
        ensure!(
            declared == 0 || declared == feature.len(),
            "truncated BIFF table feature"
        );
        let fixed = take(&mut feature, 64)?;
        let flags = dword(&fixed[28..]);
        let total_row = dword(&fixed[12..]);
        ensure!(
            dword(fixed) == 0
                && dword(&fixed[8..]) == 1
                && total_row <= 1
                && dword(&fixed[20..]) == 64
                // Excel may include fPersistAutoFilter, fLoadEntryId and the
                // reserved T bit in an otherwise ordinary local table. The
                // entryId payload is consumed below; the reserved bit is
                // ignored as required by MS-XLS.
                && flags & !0x00df_0847 == 0,
            "unsupported BIFF table source, totals or layout flags"
        );
        ensure!(
            u32::from(bottom - top) > total_row,
            "BIFF table has no data rows"
        );
        let id = dword(&fixed[4..]);
        ensure!(id != 0, "zero BIFF table ID");
        let autofilter = flags & 2 != 0;
        let filter_active = flags & 0x0800 != 0;
        let name = text(&mut feature)?;
        let count = word(take(&mut feature, 2)?);
        ensure!(
            count == right - left + 1,
            "BIFF table column count disagrees with its range"
        );
        let mut headers = Vec::with_capacity(usize::from(count));
        let mut totals = (total_row == 1).then(|| Vec::with_capacity(usize::from(count)));
        let mut field_ids = BTreeSet::new();
        let mut captions = BTreeSet::new();
        let mut filter_columns = BTreeMap::new();
        let mut has_extended_total = false;
        if flags & (1 << 20) != 0 {
            let entry_id = text(&mut feature)?;
            if dword(fixed) == 2 {
                ensure!(
                    entry_id == dword(&fixed[4..]).to_string(),
                    "BIFF table entry ID disagrees with table ID"
                );
            }
        }
        for column in 0..count {
            let field = take(&mut feature, 36)?;
            let field_id = dword(field);
            ensure!(
                field_id != 0 && field_ids.insert(field_id),
                "invalid BIFF table column ID"
            );
            let field_flags = dword(&field[24..]);
            let subtotal = dword(&field[12..]);
            let loads_label = field_flags & 0x0400 != 0;
            let loads_formula = field_flags & 0x0080 != 0;
            let unsupported = if feature12 { 0x0b4c } else { 0x0fcc };
            ensure!(
                field[4..12] == [0; 8]
                    && dword(&field[16..]) == 0
                    && dword(&field[20..]) == u32::MAX
                    && field_flags & unsupported == 0
                    && (autofilter || field_flags & 3 == 0)
                    && (field_flags & 2 == 0 || field_flags & 1 != 0)
                    && dword(&field[32..]) == u32::MAX,
                "unsupported BIFF table calculated column, formatting or filter flags"
            );
            let _source_name = text(&mut feature)?;
            let caption = text(&mut feature)?;
            ensure!(
                !caption.is_empty()
                    && !caption.chars().any(char::is_control)
                    && captions.insert(caption.to_uppercase()),
                "invalid or duplicate BIFF table column caption"
            );
            // Feat11FieldDataItem stores insert-row formatting before the
            // filter. It does not apply to any saved data row.
            take(&mut feature, dword(&field[28..]) as usize)?;
            if autofilter {
                let filter = take(&mut feature, 6)?;
                let size = dword(filter) as usize;
                ensure!(size <= 2080, "invalid BIFF table filter length");
                let hidden = field_flags & 2 != 0;
                let condition = if size != 0 {
                    let filter = take(&mut feature, size)?;
                    ensure!(
                        size >= 24 && (word(filter) == 0 || word(filter) == column)
                            && field_flags & 1 != 0,
                        "BIFF table filter column does not match its field"
                    );
                    auto_filter::read_criteria(filter)?
                } else {
                    String::new()
                };
                if hidden || !condition.is_empty() {
                    filter_columns.insert(column, (hidden, condition));
                }
            }
            if let Some(totals) = &mut totals {
                if loads_label {
                    ensure!(
                        subtotal == 0 && !loads_formula,
                        "BIFF table total has both a label and a function"
                    );
                    totals.push(TotalColumn::Label(text_limited(&mut feature, 32_767)?));
                    has_extended_total = true;
                } else if loads_formula {
                    ensure!(
                        subtotal == 9,
                        "BIFF custom total formula has inconsistent function code"
                    );
                    let size = usize::from(word(take(&mut feature, 2)?));
                    ensure!(size != 0, "empty BIFF custom table total formula");
                    totals.push(TotalColumn::Custom(take(&mut feature, size)?.to_vec()));
                    has_extended_total = true;
                } else {
                    totals.push(total_function(subtotal)?);
                }
            } else {
                ensure!(
                    subtotal == 0 && !loads_label && !loads_formula,
                    "BIFF table aggregate has no totals row"
                );
            }
            headers.push(caption);
        }
        ensure!(
            !feature12 || has_extended_total,
            "unsupported BIFF Feature12 table without a saved totals label or formula"
        );
        ensure!(feature.is_empty(), "unexpected trailing BIFF table data");
        Ok((
            id,
            Self {
                name,
                bounds: [top, bottom, left, right],
                headers,
                totals,
                autofilter,
                filter_active,
                filter_columns,
                sort_state: String::new(),
                style: None,
                display_name: None,
            },
        ))
    }

    pub fn has_package_metadata(&self) -> bool {
        !self.filter_columns.is_empty() || !self.sort_state.is_empty()
    }

    pub fn overlaps(&self, [top, bottom, left, right]: [u16; 4]) -> bool {
        let [table_top, table_bottom, table_left, table_right] = self.bounds;
        top <= table_bottom && table_top <= bottom && left <= table_right && table_left <= right
    }

    fn filter_bounds(&self) -> [u16; 4] {
        let [top, bottom, left, right] = self.bounds;
        [top, bottom - u16::from(self.totals.is_some()), left, right]
    }

    pub fn patch_xml(&self, xml: &mut String) -> Result<()> {
        let expected = range_address(self.bounds);
        let document = Document::parse(xml)?;
        let root = document.root_element();
        ensure!(
            root.attribute("ref") == Some(expected.as_str()),
            "generated table range differs from source"
        );
        let mut edits = Vec::new();
        if !self.filter_columns.is_empty() {
            let expected = range_address(self.filter_bounds());
            let filter = root
                .children()
                .find(|node| node.has_tag_name((SHEET_NS, "autoFilter")))
                .context("generated Excel table has no AutoFilter")?;
            ensure!(
                filter.attribute("ref") == Some(expected.as_str())
                    && filter.first_element_child().is_none(),
                "unexpected generated table AutoFilter range or content"
            );
            let mut markup = format!("<autoFilter ref=\"{expected}\">");
            for (&column, (hidden, condition)) in &self.filter_columns {
                auto_filter::append_filter_column(&mut markup, column, *hidden, condition)?;
            }
            markup.push_str("</autoFilter>");
            edits.push((filter.range(), markup));
        }
        if !self.sort_state.is_empty() {
            ensure!(
                !root
                    .children()
                    .any(|node| node.has_tag_name((SHEET_NS, "sortState"))),
                "generated table already has a sortState"
            );
            let before = root
                .children()
                .find(|node| node.has_tag_name((SHEET_NS, "tableColumns")))
                .context("generated Excel table has no columns")?
                .range()
                .start;
            edits.push((before..before, self.sort_state.clone()));
        }
        for (range, markup) in edits.into_iter().rev() {
            xml.replace_range(range, &markup);
        }
        Document::parse(xml).context("validate generated table metadata")?;
        Ok(())
    }

    pub fn writer_table(
        &self,
        cells: &BTreeMap<Position, &Data>,
        formulas: &BTreeMap<Position, &String>,
        used_names: &BTreeSet<String>,
    ) -> Result<Table> {
        ensure!(
            !used_names.contains(&self.name.to_uppercase()),
            "duplicate table or workbook name {}",
            self.name
        );
        let [top, bottom, left, right] = self.bounds;
        for (column, caption) in (left..=right).zip(&self.headers) {
            let position = (u32::from(top), u32::from(column));
            ensure!(
                !formulas.contains_key(&position)
                    && matches!(cells.get(&position).copied(), Some(Data::String(text)) if text == caption),
                "BIFF table header cell disagrees with its column caption"
            );
        }
        let mut columns = self
            .headers
            .iter()
            .map(|name| TableColumn::new().set_header(name.as_str()))
            .collect::<Vec<_>>();
        if let Some(totals) = &self.totals {
            for ((header, column), total) in columns.iter_mut().zip(left..=right).zip(totals) {
                let position = (u32::from(bottom), u32::from(column));
                match total {
                    TotalColumn::Builtin(function, subtotal) => {
                        let source = formulas
                            .get(&position)
                            .context("BIFF table aggregate has no saved formula")?;
                        let source_code = source
                            .strip_prefix("SUBTOTAL(")
                            .and_then(|body| body.split_once(','))
                            .and_then(|(code, _)| code.trim().parse::<u8>().ok());
                        ensure!(
                            source_code == Some(*subtotal) || source_code == Some(*subtotal + 100),
                            "BIFF table aggregate disagrees with saved formula"
                        );
                        *header = header.clone().set_total_function(function.clone());
                    }
                    TotalColumn::Label(label) => {
                        let cell = cells.get(&position).copied();
                        let matches = match cell {
                            Some(Data::String(value)) => value == label,
                            Some(Data::Empty) | None => label.is_empty(),
                            _ => false,
                        };
                        ensure!(
                            matches && !formulas.contains_key(&position),
                            "BIFF table totals label disagrees with its cell"
                        );
                        if !label.is_empty() {
                            *header = header.clone().set_total_label(label.as_str());
                        }
                    }
                    TotalColumn::Custom(_) => {
                        let source = formulas
                            .get(&position)
                            .context("missing decoded BIFF custom table total formula")?;
                        *header =
                            header
                                .clone()
                                .set_total_function(TableFunction::Custom(Formula::new(
                                    source.as_str(),
                                )));
                    }
                    TotalColumn::Plain => {
                        if let Some(Data::String(label)) = cells.get(&position).copied() {
                            if !formulas.contains_key(&position) && !label.is_empty() {
                                *header = header.clone().set_total_label(label.as_str());
                            }
                        }
                    }
                }
            }
        }
        let (style, flags) = self.style.clone().unwrap_or((TableStyle::None, 0));
        Ok(Table::new()
            .set_name(self.name.as_str())
            .set_columns(&columns)
            .set_total_row(self.totals.is_some())
            .set_autofilter(self.autofilter)
            .set_style(style)
            .set_first_column(flags & 1 != 0)
            .set_last_column(flags & 2 != 0)
            .set_banded_rows(flags & 4 != 0)
            .set_banded_columns(flags & 8 != 0))
    }

    pub fn write_table(&self, sheet: &mut Worksheet, table: &Table) -> Result<()> {
        let [top, bottom, left, right] = self.bounds;
        sheet.add_table(u32::from(top), left, u32::from(bottom), right, table)?;
        Ok(())
    }
}

fn read_unformatted_block_level(data: &mut &[u8]) -> Result<()> {
    // MS-XLS List12BlockLevel can carry default row/column expansion styles.
    // Accept only the no-format form; non-default DXFs/styles need a real
    // OOXML mapping and must not be silently discarded.
    let block = take(data, 36)?;
    ensure!(
        [0, 8, 16, 24, 28, 32]
            .into_iter()
            .all(|offset| dword(&block[offset..]) == 0)
            && [4, 12, 20].into_iter().all(|offset| i32::from_le_bytes(
                block[offset..offset + 4].try_into().unwrap()
            ) == -1),
        "unsupported BIFF table block-level formatting"
    );
    Ok(())
}

fn verify_custom_totals(tables: &[SheetTable], records: &[(u16, &[u8])]) -> Result<()> {
    let mut expected = BTreeMap::new();
    for table in tables {
        let [_, bottom, left, right] = table.bounds;
        if let Some(totals) = &table.totals {
            for (column, total) in (left..=right).zip(totals) {
                if let TotalColumn::Custom(tokens) = total {
                    let position = (u32::from(bottom), u32::from(column));
                    ensure!(
                        expected.insert(position, tokens.as_slice()).is_none(),
                        "multiple BIFF custom table totals for the same cell"
                    );
                }
            }
        }
    }
    if expected.is_empty() {
        return Ok(());
    }
    // BIFF stores the expression separately from the worksheet formula. Use
    // the already-checked worksheet decoder only when both token streams agree.
    for &(kind, data) in records {
        if kind != 0x0006 || data.len() < 4 {
            continue;
        }
        let position = (u32::from(word(data)), u32::from(word(&data[2..])));
        if let Some(declared) = expected.remove(&position) {
            let (_, flags, tokens) = formula_record(data)?;
            ensure!(
                flags & 8 == 0 && tokens == declared,
                "BIFF custom table total formula disagrees with its cell"
            );
            if expected.is_empty() {
                break;
            }
        }
    }
    ensure!(
        expected.is_empty(),
        "BIFF custom table total has no saved formula cell"
    );
    Ok(())
}

fn range_address([top, bottom, left, right]: [u16; 4]) -> String {
    format!(
        "{}:{}",
        row_col_to_cell(u32::from(top), left),
        row_col_to_cell(u32::from(bottom), right)
    )
}

fn total_function(code: u32) -> Result<TotalColumn> {
    let (function, subtotal) = match code {
        0 => return Ok(TotalColumn::Plain),
        1 => (TableFunction::Average, 1),
        2 => (TableFunction::Count, 3),
        3 => (TableFunction::CountNumbers, 2),
        4 => (TableFunction::Max, 4),
        5 => (TableFunction::Min, 5),
        6 => (TableFunction::Sum, 9),
        7 => (TableFunction::StdDev, 7),
        8 => (TableFunction::Var, 10),
        _ => bail!("unsupported BIFF custom table total function"),
    };
    Ok(TotalColumn::Builtin(function, subtotal))
}

fn check_name(name: &str) -> Result<()> {
    // Use the same name rules as the writer before adding anything to the sheet.
    rust_xlsxwriter::utility::check_name(name).context("unsupported BIFF table name")?;
    let mut chars = name.bytes();
    let prefix = name.bytes().take_while(u8::is_ascii_alphabetic).count();
    ensure!(
        name.len() <= 255
            && chars
                .next()
                .is_some_and(|ch| ch.is_ascii_alphabetic() || ch == b'_')
            && chars.all(|ch| ch.is_ascii_alphanumeric() || matches!(ch, b'_' | b'.'))
            && !(prefix > 0
                && prefix <= 3
                && name.len() > prefix
                && name[prefix..].bytes().all(|ch| ch.is_ascii_digit()))
            && !is_r1c1_name(name),
        "unsupported BIFF table name"
    );
    Ok(())
}

fn builtin_style(name: &str) -> Result<TableStyle> {
    use TableStyle::*;
    const LIGHT: &[TableStyle] = &[
        Light1, Light2, Light3, Light4, Light5, Light6, Light7, Light8, Light9, Light10, Light11,
        Light12, Light13, Light14, Light15, Light16, Light17, Light18, Light19, Light20, Light21,
    ];
    const MEDIUM: &[TableStyle] = &[
        Medium1, Medium2, Medium3, Medium4, Medium5, Medium6, Medium7, Medium8, Medium9, Medium10,
        Medium11, Medium12, Medium13, Medium14, Medium15, Medium16, Medium17, Medium18, Medium19,
        Medium20, Medium21, Medium22, Medium23, Medium24, Medium25, Medium26, Medium27, Medium28,
    ];
    const DARK: &[TableStyle] = &[
        Dark1, Dark2, Dark3, Dark4, Dark5, Dark6, Dark7, Dark8, Dark9, Dark10, Dark11,
    ];
    for (prefix, styles) in [
        ("TableStyleLight", LIGHT),
        ("TableStyleMedium", MEDIUM),
        ("TableStyleDark", DARK),
    ] {
        if let Some(suffix) = name.strip_prefix(prefix) {
            if let Ok(index) = suffix.parse::<usize>() {
                if let Some(style) = index.checked_sub(1).and_then(|index| styles.get(index)) {
                    if suffix == index.to_string() {
                        return Ok(style.clone());
                    }
                }
            }
        }
    }
    bail!("unsupported BIFF custom or unknown table style")
}

fn is_r1c1_name(name: &str) -> bool {
    let upper = name.to_ascii_uppercase();
    upper == "R"
        || upper == "C"
        || upper
            .strip_prefix('R')
            .and_then(|tail| tail.split_once('C'))
            .is_some_and(|(row, col)| {
                row.bytes().all(|ch| ch.is_ascii_digit())
                    && col.bytes().all(|ch| ch.is_ascii_digit())
            })
}

fn take<'a>(source: &mut &'a [u8], length: usize) -> Result<&'a [u8]> {
    let (field, tail) = source
        .split_at_checked(length)
        .context("truncated BIFF table field")?;
    *source = tail;
    Ok(field)
}

fn text(source: &mut &[u8]) -> Result<String> {
    text_limited(source, 255)
}

fn text_limited(source: &mut &[u8], limit: usize) -> Result<String> {
    let header = take(source, 3)?;
    let length = usize::from(word(header));
    ensure!(
        length <= limit && header[2] <= 1,
        "invalid BIFF table text length or encoding"
    );
    unicode(
        take(source, length * (usize::from(header[2]) + 1))?,
        length,
        header[2],
    )
}

fn dword(data: &[u8]) -> u32 {
    u32::from_le_bytes(data[..4].try_into().unwrap())
}

#[cfg(test)]
mod tests {
    use super::SheetTable;

    fn xl_text(output: &mut Vec<u8>, value: &str) {
        let chars = value.encode_utf16().collect::<Vec<_>>();
        output.extend(u16::try_from(chars.len()).unwrap().to_le_bytes());
        output.push(1);
        output.extend(chars.into_iter().flat_map(u16::to_le_bytes));
    }

    fn local_table_feature(filtered: bool) -> Vec<u8> {
        let mut feature = vec![0; 35 + 64];
        feature[..2].copy_from_slice(&0x0872_u16.to_le_bytes());
        feature[12..14].copy_from_slice(&5_u16.to_le_bytes());
        feature[19..21].copy_from_slice(&1_u16.to_le_bytes());
        feature[27..29].copy_from_slice(&0_u16.to_le_bytes());
        feature[29..31].copy_from_slice(&4_u16.to_le_bytes());
        feature[31..33].copy_from_slice(&0_u16.to_le_bytes());
        feature[33..35].copy_from_slice(&1_u16.to_le_bytes());

        let fixed = 35;
        feature[fixed + 4..fixed + 8].copy_from_slice(&1_u32.to_le_bytes());
        feature[fixed + 8..fixed + 12].copy_from_slice(&1_u32.to_le_bytes());
        feature[fixed + 16..fixed + 20].copy_from_slice(&3_u32.to_le_bytes());
        feature[fixed + 20..fixed + 24].copy_from_slice(&64_u32.to_le_bytes());
        // Excel's legal verXL=0xF, fLoadEntryId, and good build marker.
        let flags = 0x005f_0000_u32 | if filtered { 0x0802 } else { 0 };
        feature[fixed + 28..fixed + 32].copy_from_slice(&flags.to_le_bytes());

        xl_text(&mut feature, "ParityTable");
        feature.extend(2_u16.to_le_bytes());
        xl_text(&mut feature, "1"); // entryId required by fLoadEntryId.
        for (id, source_name, caption) in [(1_u32, "1", "Region"), (2, "2", "Amount")] {
            let mut field = [0; 36];
            field[..4].copy_from_slice(&id.to_le_bytes());
            field[20..24].fill(0xff);
            field[32..36].fill(0xff);
            if filtered && id == 1 {
                field[28..32].copy_from_slice(&8_u32.to_le_bytes());
            }
            if filtered && id == 2 {
                field[24..28].copy_from_slice(&1_u32.to_le_bytes());
            }
            feature.extend(field);
            xl_text(&mut feature, source_name);
            xl_text(&mut feature, caption);
            if filtered {
                if id == 1 {
                    feature.extend([0; 8]); // Insert-row DXF.
                    feature.extend([0; 6]); // Empty Feat11FdaAutoFilter.
                } else {
                    let mut filter = [0; 24];
                    // Excel writes a zero iEntry even for the second field.
                    filter[4..6].copy_from_slice(&[4, 4]); // Double, greater than.
                    filter[6..14].copy_from_slice(&5_f64.to_le_bytes());
                    feature.extend(24_u32.to_le_bytes());
                    feature.extend([0; 2]);
                    feature.extend(filter);
                }
            }
        }
        feature
    }

    #[test]
    fn local_excel_table_allows_source_field_names_distinct_from_headers() {
        let table_record = local_table_feature(false);
        let tables = SheetTable::read_all(&[(0x0872, &table_record)], |_, error| {
            panic!("valid local table rejected: {error:#}");
        });

        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].name, "ParityTable");
        assert_eq!(tables[0].headers, ["Region", "Amount"]);
        assert_eq!(tables[0].bounds, [0, 4, 0, 1]);
    }

    #[test]
    fn local_excel_table_reads_the_second_column_filter_after_insert_row_dxf() {
        let table_record = local_table_feature(true);
        let tables = SheetTable::read_all(&[(0x0872, &table_record)], |_, error| {
            panic!("valid local table rejected: {error:#}");
        });

        assert_eq!(tables.len(), 1);
        assert!(tables[0].filter_active);
        assert_eq!(tables[0].filter_columns.len(), 1);
        let (hidden, filter) = &tables[0].filter_columns[&1];
        assert!(!hidden);
        assert_eq!(
            filter,
            "<customFilters><customFilter operator=\"greaterThan\" val=\"5\"/></customFilters>"
        );
    }

    #[test]
    fn local_excel_table_accepts_empty_block_level_formatting_only() {
        let mut block = [0_u8; 36];
        for offset in [4, 12, 20] {
            block[offset..offset + 4].fill(0xff);
        }
        let mut source = block.as_slice();
        assert!(super::read_unformatted_block_level(&mut source).is_ok());
        assert!(source.is_empty());

        block[8] = 1; // Nonzero DXF data length requires a supported mapping.
        let mut source = block.as_slice();
        assert!(super::read_unformatted_block_level(&mut source).is_err());
    }

    #[test]
    fn local_excel_table_accepts_identical_definition_and_display_names() {
        let table_record = local_table_feature(false);
        let mut display_name_record = vec![0; 18];
        display_name_record[..2].copy_from_slice(&0x0877_u16.to_le_bytes());
        display_name_record[12..14].copy_from_slice(&2_u16.to_le_bytes());
        display_name_record[14..18].copy_from_slice(&1_u32.to_le_bytes());
        xl_text(&mut display_name_record, "ParityTable");
        xl_text(&mut display_name_record, "");
        let records = [
            (0x0872, table_record.as_slice()),
            (0x0877, display_name_record.as_slice()),
        ];
        let tables = SheetTable::read_all(&records, |_, error| {
            panic!("identical table names rejected: {error:#}");
        });

        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].name, "ParityTable");
    }

    #[test]
    fn local_excel_table_rejects_conflicting_definition_and_display_names() {
        let table_record = local_table_feature(false);
        let mut display_name_record = vec![0; 18];
        display_name_record[..2].copy_from_slice(&0x0877_u16.to_le_bytes());
        display_name_record[12..14].copy_from_slice(&2_u16.to_le_bytes());
        display_name_record[14..18].copy_from_slice(&1_u32.to_le_bytes());
        xl_text(&mut display_name_record, "DifferentTableName");
        xl_text(&mut display_name_record, "");
        let records = [
            (0x0872, table_record.as_slice()),
            (0x0877, display_name_record.as_slice()),
        ];
        let mut rejected = false;
        let tables = SheetTable::read_all(&records, |_, error| {
            rejected = format!("{error:#}").contains("conflicting names");
        });

        assert!(tables.is_empty());
        assert!(rejected);
    }
}
