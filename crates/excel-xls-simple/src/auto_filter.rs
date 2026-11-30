use crate::biff::{unicode, word};
use crate::biff_names::{FilterRange, Names};
use crate::package::{escape_text, SHEET_NS};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::utility::row_col_to_cell;
use std::collections::BTreeMap;
use std::fmt::Write;

#[derive(Default)]
pub struct AutoFilter {
    range: Option<FilterRange>,
    criteria: BTreeMap<u16, (bool, String)>,
    sort_state: String,
}

impl AutoFilter {
    pub fn read(
        records: &[(u16, &[u8])],
        names: &Names,
        tab: usize,
        sheet: &str,
        table_filter_active: bool,
    ) -> Result<Self> {
        let mut filter_records = Vec::new();
        let mut custom_view = false;
        let mut continued_filter = false;
        for &(kind, data) in records {
            if (kind == 0x0895 && is_table_sort(data)) || (kind == 0x087e && is_table_filter(data))
            {
                continued_filter = false;
                continue;
            }
            match kind {
                0x01aa => custom_view = true,  // UserSViewBegin
                0x01ab => custom_view = false, // UserSViewEnd
                0x009b | 0x009d | 0x009e | 0x087e | 0x0895 => {
                    ensure!(!custom_view, "BIFF AutoFilter in a custom worksheet view");
                    filter_records.push((kind, data));
                }
                0x087f if continued_filter => filter_records.push((kind, data)),
                _ => (),
            }
            continued_filter =
                matches!(kind, 0x087e | 0x0895) || (kind == 0x087f && continued_filter);
        }
        let mut records = filter_records.into_iter();
        let Some((kind, data)) = records.next() else {
            return Ok(Self::default());
        };
        let active = kind == 0x009b;
        let (kind, data) = if active {
            ensure!(data.is_empty(), "invalid BIFF FilterMode record");
            match records.next() {
                Some(record) => record,
                None if table_filter_active => return Ok(Self::default()),
                None => bail!("FilterMode without AutoFilterInfo"),
            }
        } else {
            (kind, data)
        };
        ensure!(
            kind == 0x009d && data.len() == 2,
            "missing or malformed AutoFilterInfo"
        );
        let count = word(data);
        let reference = names.filter_range(tab, sheet)?;
        ensure!(
            (1..=256).contains(&count) && count == reference.width,
            "AutoFilterInfo column count disagrees with its defined range"
        );
        let mut criteria = BTreeMap::new();
        let mut sort_state = String::new();
        while let Some((kind, data)) = records.next() {
            if kind == 0x0895 {
                sort_state = read_sort_state(data, reference.bounds, None, &mut records)?;
                ensure!(
                    records.next().is_none(),
                    "unexpected record after BIFF AutoFilter sort"
                );
                break;
            }
            let (column, hidden, condition) = match kind {
                0x009e => {
                    ensure!(data.len() >= 24, "truncated BIFF AutoFilter record");
                    (word(data), false, read_criteria(data)?)
                }
                0x087e => read_advanced(data, reference.bounds, None, &mut records)?,
                _ => bail!("unsupported advanced or duplicate BIFF AutoFilter record {kind:#06x}"),
            };
            ensure!(
                column < count && !criteria.contains_key(&column),
                "duplicate or out-of-range BIFF AutoFilter column"
            );
            criteria.insert(column, (hidden, condition));
        }
        ensure!(
            !active || table_filter_active || !criteria.is_empty(),
            "active BIFF filter has no criteria"
        );
        Ok(Self {
            range: Some(reference),
            criteria,
            sort_state,
        })
    }

    pub fn is_empty(&self) -> bool {
        self.range.is_none()
    }

    pub fn bounds(&self) -> Option<[u16; 4]> {
        self.range.as_ref().map(|range| range.bounds)
    }

    pub fn is_active(&self) -> bool {
        !self.criteria.is_empty()
    }

    pub fn insert_xml(&self, xml: &mut String) -> Result<()> {
        let Some(reference) = &self.range else {
            return Ok(());
        };
        let mut markup = format!("<autoFilter ref=\"{}\">", reference.a1);
        for (column, (hidden, condition)) in &self.criteria {
            append_filter_column(&mut markup, *column, *hidden, condition)?;
        }
        markup.push_str(&self.sort_state);
        markup.push_str("</autoFilter>");
        let parsed = Document::parse(xml)?;
        let root = parsed.root_element();
        let sheet_data = root
            .children()
            .find(|node| node.has_tag_name((SHEET_NS, "sheetData")))
            .context("missing sheetData for AutoFilter")?;
        ensure!(
            !root
                .children()
                .any(|node| node.has_tag_name((SHEET_NS, "autoFilter"))),
            "worksheet has an existing AutoFilter"
        );
        // OOXML lists autoFilter after sheetProtection and protectedRanges.
        let filter_offset = root
            .children()
            .skip_while(|node| *node != sheet_data)
            .filter(|node| node.is_element())
            .take_while(|node| {
                matches!(
                    node.tag_name().name(),
                    "sheetData"
                        | "sheetCalcPr"
                        | "sheetProtection"
                        | "protectedRanges"
                        | "scenarios"
                )
            })
            .last()
            .unwrap_or(sheet_data)
            .range()
            .end;
        xml.insert_str(filter_offset, &markup);
        Document::parse(xml).context("validate worksheet AutoFilter XML")?;
        Ok(())
    }
}

pub fn append_filter_column(
    xml: &mut String,
    column: u16,
    hidden: bool,
    condition: &str,
) -> Result<()> {
    let arrow = if hidden {
        " hiddenButton=\"1\" showButton=\"0\""
    } else {
        ""
    };
    write!(
        xml,
        "<filterColumn colId=\"{column}\"{arrow}>{condition}</filterColumn>"
    )?;
    Ok(())
}

pub fn set_filter_mode(xml: &mut String) -> Result<()> {
    let parsed = Document::parse(xml)?;
    let first = parsed
        .root_element()
        .first_element_child()
        .context("empty worksheet")?;
    let (offset, markup) = if first.has_tag_name((SHEET_NS, "sheetPr")) {
        ensure!(
            first.attribute("filterMode").is_none(),
            "worksheet has existing filterMode"
        );
        (first.range().start + "<sheetPr".len(), " filterMode=\"1\"")
    } else {
        (first.range().start, "<sheetPr filterMode=\"1\"/>")
    };
    xml.insert_str(offset, markup);
    Ok(())
}

pub fn is_table_sort(data: &[u8]) -> bool {
    data.get(12..14)
        .is_some_and(|flags| word(flags) & 0x0038 == 8)
}

pub fn read_sort_state<'a>(
    data: &[u8],
    bounds: [u16; 4],
    table_id: Option<u32>,
    records: &mut impl Iterator<Item = (u16, &'a [u8])>,
) -> Result<String> {
    ensure!(
        data.len() == 38 && word(data) == 0x0895,
        "invalid BIFF SortData header"
    );
    let flags = word(&data[12..]);
    let scope = if let Some(id) = table_id {
        ensure!(
            dword(&data[34..]) == id,
            "BIFF table sort ID does not match its table definition"
        );
        8
    } else {
        0x0010
    };
    ensure!(
        flags & 0x003c == scope,
        "unsupported BIFF sort scope or alternative sort method"
    );
    let mut sort = sort_range(&data[14..30])?;
    if table_id.is_some() {
        sort = normalize_table_sort_range(sort, bounds)?;
    } else {
        ensure!(
            range_within(sort, bounds),
            "BIFF sort range outside its owner"
        );
    }
    let count = dword(&data[30..]);
    ensure!(
        (1..=64).contains(&count),
        "invalid BIFF sort condition count"
    );
    let by_column = flags & 1 != 0;
    let case_sensitive = flags & 2 != 0;
    let mut sort_extent = sort;
    let mut conditions = Vec::with_capacity(count as usize);
    for _ in 0..count {
        let (_, part) = records
            .next()
            .filter(|(kind, _)| *kind == 0x087f)
            .context("missing BIFF sort continuation")?;
        ensure!(
            part.len() >= 42 && word(part) == 0x087f,
            "invalid BIFF sort continuation"
        );
        let condition = &part[12..];
        let flags = word(condition);
        ensure!(flags & 0x001e == 0, "unsupported BIFF sort condition type");
        ensure!(
            condition.len() == 30 && dword(&condition[26..]) == 0,
            "unsupported BIFF custom sort list"
        );
        let mut key = sort_range(&condition[2..18])?;
        if table_id.is_some() {
            key = normalize_table_sort_range(key, bounds)?;
            sort_extent = union_ranges(sort_extent, key);
        }
        let [r0, r1, c0, c1] = key;
        ensure!(
            range_within(
                key,
                if table_id.is_some() {
                    bounds
                } else {
                    sort.map(|v| v as u16)
                }
            ) && ((by_column && r0 == r1) || (!by_column && c0 == c1)),
            "BIFF sort key outside sort range or spans multiple rows or columns"
        );
        conditions.push(format!(
            "<sortCondition ref=\"{}\" descending=\"{}\"/>",
            sort_address(key),
            flags & 1
        ));
    }
    let mut xml = format!(
        "<sortState ref=\"{}\" columnSort=\"{}\" caseSensitive=\"{}\">",
        sort_address(sort_extent),
        u8::from(by_column),
        u8::from(case_sensitive)
    );
    for condition in conditions {
        xml.push_str(&condition);
    }
    xml.push_str("</sortState>");
    Ok(xml)
}

fn normalize_table_sort_range(mut range: [u32; 4], bounds: [u16; 4]) -> Result<[u32; 4]> {
    if range_within(range, bounds) {
        return Ok(range);
    }
    let shifted = [range[0].checked_add(1), range[1].checked_add(1)];
    if let [Some(first), Some(last)] = shifted {
        range[0] = first;
        range[1] = last;
        if range_within(range, bounds) {
            return Ok(range);
        }
    }
    bail!("BIFF table sort range outside its data rows")
}

fn range_within(range: [u32; 4], bounds: [u16; 4]) -> bool {
    let [first_row, last_row, first_col, last_col] = bounds.map(u32::from);
    range[0] >= first_row && range[1] <= last_row && range[2] >= first_col && range[3] <= last_col
}

fn union_ranges(left: [u32; 4], right: [u32; 4]) -> [u32; 4] {
    [
        left[0].min(right[0]),
        left[1].max(right[1]),
        left[2].min(right[2]),
        left[3].max(right[3]),
    ]
}

fn sort_range(data: &[u8]) -> Result<[u32; 4]> {
    let bounds = [
        dword(data),
        dword(&data[4..]),
        dword(&data[8..]),
        dword(&data[12..]),
    ];
    let [r0, r1, c0, c1] = bounds;
    ensure!(
        r0 <= r1 && r1 < 65_536 && c0 <= c1 && c1 < 256,
        "invalid BIFF sort coordinates"
    );
    Ok(bounds)
}

fn sort_address([r0, r1, c0, c1]: [u32; 4]) -> String {
    format!(
        "{}:{}",
        row_col_to_cell(r0, c0 as u16),
        row_col_to_cell(r1, c1 as u16)
    )
}

pub fn is_table_filter(data: &[u8]) -> bool {
    data.get(40..44)
        .is_some_and(|owner| dword(owner) != u32::MAX)
}

#[cfg(test)]
mod tests {
    use super::read_sort_state;

    fn put_range(record: &mut [u8], offset: usize, range: [u32; 4]) {
        for (index, value) in range.into_iter().enumerate() {
            record[offset + index * 4..offset + index * 4 + 4]
                .copy_from_slice(&value.to_le_bytes());
        }
    }

    #[test]
    fn table_sort_ranges_are_normalized_to_table_data_rows() {
        let mut sort = vec![0; 38];
        sort[..2].copy_from_slice(&0x0895_u16.to_le_bytes());
        sort[12..14].copy_from_slice(&8_u16.to_le_bytes());
        put_range(&mut sort, 14, [0, 3, 0, 0]);
        sort[30..34].copy_from_slice(&1_u32.to_le_bytes());
        sort[34..38].copy_from_slice(&1_u32.to_le_bytes());

        let mut continuation = vec![0; 42];
        continuation[..2].copy_from_slice(&0x087f_u16.to_le_bytes());
        continuation[12..14].copy_from_slice(&1_u16.to_le_bytes());
        put_range(&mut continuation, 14, [0, 3, 1, 1]);
        let mut records = [(0x087f, continuation.as_slice())].into_iter();

        let xml = read_sort_state(&sort, [1, 4, 0, 1], Some(1), &mut records).unwrap();
        assert_eq!(
            xml,
            "<sortState ref=\"A2:B5\" columnSort=\"0\" caseSensitive=\"0\"><sortCondition ref=\"B2:B5\" descending=\"1\"/></sortState>"
        );
    }
}

pub fn read_advanced<'a>(
    data: &[u8],
    bounds: [u16; 4],
    table_id: Option<u32>,
    records: &mut impl Iterator<Item = (u16, &'a [u8])>,
) -> Result<(u16, bool, String)> {
    ensure!(
        data.len() >= 60 && word(data) == 0x087e,
        "invalid BIFF AutoFilter12 header"
    );
    let flags = word(&data[2..]);
    // Excel's older BIFF8 description leaves the FRT range fields at zero.
    // In that layout the local _FilterDatabase is the sole range owner.
    let legacy_header = table_id.is_none() && flags & 3 == 0 && data[4..12] == [0; 8];
    ensure!(
        legacy_header || (flags & 3 == 1 && same_range(&data[4..12], bounds)),
        "BIFF AutoFilter12 range disagrees with its owner"
    );
    let column = word(&data[12..]);
    let hide_arrow = dword(&data[14..]);
    let values = dword(&data[26..]);
    let dates = dword(&data[30..]);
    let scope = if table_id.is_some() { 0 } else { 8 };
    ensure!(
        dword(&data[40..]) == table_id.unwrap_or(u32::MAX),
        "BIFF AutoFilter12 ID disagrees with its owner"
    );
    ensure!(
        data.len() == 60
            && hide_arrow <= 1
            && dword(&data[18..]) == 0
            && dword(&data[22..]) == 0
            && word(&data[34..]) & 15 == scope
            && data[44..] == [0; 16]
            && (values != 0 || dates != 0),
        "unsupported BIFF AutoFilter12 type or scope"
    );
    let mut matches_blank = false;
    let mut entries = String::new();
    for (count, dates_only) in [(values, false), (dates, true)] {
        for _ in 0..count {
            let (_, part) = records
                .next()
                .filter(|(kind, _)| *kind == 0x087f)
                .context("missing BIFF AutoFilter12 continuation")?;
            ensure!(
                part.len() >= 12 && word(part) == 0x087f,
                "invalid BIFF AutoFilter12 continuation"
            );
            let flags = word(&part[2..]) & 3;
            ensure!(
                (flags == 0 && part[4..12] == [0; 8])
                    || (flags <= 1 && same_range(&part[4..12], bounds)),
                "invalid BIFF AutoFilter12 continuation range"
            );
            let body = &part[12..];
            if dates_only {
                append_date_group(&mut entries, body)?;
            } else if body == [12, 2, 0, 0, 0, 0, 0, 0, 0, 0] {
                matches_blank = true;
            } else if body.len() == 10 && body[..2] == [4, 2] {
                let value = f64::from_le_bytes(body[2..].try_into()?);
                ensure!(
                    value.is_finite(),
                    "invalid non-finite BIFF AutoFilter12 numeric criterion"
                );
                write!(entries, "<filter val=\"{value}\"/>")?;
            } else {
                ensure!(
                    body.len() >= 11 && body[..2] == [6, 2] && body[3] == 1,
                    "unsupported BIFF AutoFilter12 value criterion"
                );
                let count = usize::from(body[2]);
                let encoding = body[10];
                ensure!(
                    count != 0
                        && encoding <= 1
                        && body.len() == 11 + count * (1 + usize::from(encoding)),
                    "invalid BIFF AutoFilter12 string criterion"
                );
                let value = unicode(&body[11..], count, encoding)?;
                write!(entries, "<filter val=\"{}\"/>", attribute(&value)?)?;
            }
        }
    }
    let blank = if matches_blank { " blank=\"1\"" } else { "" };
    Ok((
        column,
        hide_arrow == 1,
        format!("<filters{blank}>{entries}</filters>"),
    ))
}

fn append_date_group(xml: &mut String, body: &[u8]) -> Result<()> {
    ensure!(
        body.len() == 24,
        "invalid BIFF AutoFilter12 date grouping length"
    );
    let level = usize::try_from(dword(&body[20..]))?;
    let fields = [
        ("year", u32::from(word(body)), 1..=9999),
        ("month", u32::from(word(&body[2..])), 1..=12),
        ("day", dword(&body[4..]), 1..=31),
        ("hour", u32::from(word(&body[8..])), 0..=23),
        ("minute", u32::from(word(&body[10..])), 0..=59),
        ("second", u32::from(word(&body[12..])), 0..=59),
    ];
    let grouping = fields
        .get(level)
        .context("invalid BIFF AutoFilter12 date grouping level")?
        .0;
    xml.push_str("<dateGroupItem");
    for (name, value, valid) in fields.into_iter().take(level + 1) {
        ensure!(
            valid.contains(&value),
            "invalid BIFF AutoFilter12 date grouping field"
        );
        write!(xml, " {name}=\"{value}\"")?;
    }
    write!(xml, " dateTimeGrouping=\"{grouping}\"/>")?;
    Ok(())
}

fn same_range(bytes: &[u8], bounds: [u16; 4]) -> bool {
    bytes.chunks_exact(2).map(word).eq(bounds)
}

fn dword(bytes: &[u8]) -> u32 {
    u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])
}

pub fn read_criteria(data: &[u8]) -> Result<String> {
    ensure!(data.len() >= 24, "truncated BIFF AutoFilter record");
    let flags = word(&data[2..]);
    if flags & 0x0010 != 0 {
        let value = flags >> 7;
        let percent = flags & 0x0040 != 0;
        ensure!(
            (1..=500).contains(&value) && (!percent || value <= 100) && data.len() == 24,
            "invalid BIFF Top/Bottom filter"
        );
        return Ok(format!(
            "<top10 top=\"{}\" percent=\"{}\" val=\"{value}\"/>",
            u8::from(flags & 0x0020 != 0),
            u8::from(percent)
        ));
    }
    let join = flags & 3;
    ensure!(join <= 1, "unsupported BIFF AutoFilter join");
    let mut strings = &data[24..];
    let first = read_operand(&data[4..14], flags & 4 != 0, &mut strings)?
        .context("AutoFilter has no first criterion")?;
    let second = read_operand(&data[14..24], flags & 8 != 0, &mut strings)?;
    ensure!(
        strings.is_empty(),
        "unexpected bytes after BIFF AutoFilter operands"
    );

    let operands = std::iter::once(&first).chain(second.as_ref());
    if (second.is_none() || join == 1)
        && operands
            .clone()
            .all(|item| matches!(item, Operand::Blank | Operand::Literal(_)))
    {
        let include_blank = operands.clone().any(|item| matches!(item, Operand::Blank));
        let blank = if include_blank { " blank=\"1\"" } else { "" };
        let mut xml = format!("<filters{blank}>");
        for operand in operands {
            if let Operand::Literal(value) = operand {
                write!(xml, "<filter val=\"{}\"/>", attribute(value)?)?;
            }
        }
        xml.push_str("</filters>");
        return Ok(xml);
    }
    let and = if join == 0 && second.is_some() {
        " and=\"1\""
    } else {
        ""
    };
    let mut xml = format!("<customFilters{and}>");
    for operand in operands {
        operand.write_custom(&mut xml)?;
    }
    xml.push_str("</customFilters>");
    Ok(xml)
}

enum Operand {
    Blank,
    NonBlank,
    Literal(String),
    Comparison {
        operator: &'static str,
        value: String,
    },
}

impl Operand {
    fn write_custom(&self, xml: &mut String) -> Result<()> {
        let (operator, value) = match self {
            Self::Blank => bail!("unsupported combination of blank and custom AutoFilter"),
            // Excel-compatible custom filter encoding for all nonblank cells.
            Self::NonBlank => ("notEqual", " ".to_owned()),
            Self::Literal(value) => ("equal", value.replace('~', "~~")),
            Self::Comparison { operator, value } => (*operator, value.clone()),
        };
        write!(
            xml,
            "<customFilter operator=\"{operator}\" val=\"{}\"/>",
            attribute(&value)?
        )?;
        Ok(())
    }
}

fn attribute(value: &str) -> Result<String> {
    Ok(escape_text(value)
        .context("AutoFilter criterion must be representable as XML")?
        .replace('"', "&quot;")
        .replace('\t', "&#9;")
        .replace('\n', "&#10;"))
}

fn read_operand(data: &[u8], simple: bool, strings: &mut &[u8]) -> Result<Option<Operand>> {
    if data[0] == 0 {
        return Ok(None);
    }
    if matches!(data[0], 0x0c | 0x0e) {
        ensure!(
            simple && data[1] == 2,
            "unsupported BIFF blank filter flags"
        );
        return Ok(Some(if data[0] == 0x0c {
            Operand::Blank
        } else {
            Operand::NonBlank
        }));
    }
    let operator = match data[1] {
        1 => "lessThan",
        2 => "equal",
        3 => "lessThanOrEqual",
        4 => "greaterThan",
        5 => "notEqual",
        6 => "greaterThanOrEqual",
        other => bail!("unsupported BIFF AutoFilter comparison {other:#04x}"),
    };
    if data[0] == 6 {
        let count = usize::from(data[6]);
        let mode = data[7];
        let (&encoding, tail) = strings
            .split_first()
            .context("missing AutoFilter Unicode flags")?;
        ensure!(
            count != 0 && encoding <= 1 && mode <= 1 && simple == (mode == 1),
            "invalid BIFF text filter flags or character count"
        );
        let (text, rest) = tail
            .split_at_checked(count * (usize::from(encoding) + 1))
            .context("truncated BIFF AutoFilter text")?;
        *strings = rest;
        let value = unicode(text, count, encoding)?;
        let has_wildcards = value.contains(['?', '*']);
        ensure!(
            has_wildcards == (mode == 0) && (!has_wildcards || matches!(data[1], 2 | 5)),
            "unsupported BIFF AutoFilter text or wildcard comparison"
        );
        return Ok(Some(if simple && data[1] == 2 {
            Operand::Literal(value)
        } else {
            let value = if simple {
                value.replace('~', "~~")
            } else {
                value
            };
            Operand::Comparison { operator, value }
        }));
    }
    let value = match data[0] {
        0x02 => {
            let rk = i32::from_le_bytes(data[2..6].try_into()?);
            let value = if rk & 2 != 0 {
                f64::from(rk >> 2)
            } else {
                f64::from_bits(u64::from((rk as u32) & !3) << 32)
            };
            if rk & 1 != 0 {
                value / 100.0
            } else {
                value
            }
        }
        0x04 => f64::from_le_bytes(data[2..10].try_into()?),
        other => bail!("unsupported BIFF AutoFilter operand {other:#04x}"),
    };
    ensure!(value.is_finite(), "invalid non-finite BIFF filter value");
    Ok(Some(Operand::Comparison {
        operator,
        value: value.to_string(),
    }))
}
