//! MS-OLEPS SummaryInformation creation, last-saved, and last-printed FILETIME properties.
use crate::{part_text, replace_range, XlsxEditor};
use anyhow::{ensure, Context, Result};
use std::{io::Read, path::Path};

const SUMMARY_STREAM: &str = "/\u{0005}SummaryInformation";
const SUMMARY_FMTID: [u8; 16] = [
    0xe0, 0x85, 0x9f, 0xf2, 0xf9, 0x4f, 0x68, 0x10, 0xab, 0x91, 0x08, 0x00, 0x2b, 0x27, 0xb3, 0xd9,
];
const CORE_PART: &str = "docProps/core.xml";
const DCTERMS: &str = "http://purl.org/dc/terms/";
const TICKS_PER_SECOND: u64 = 10_000_000;
const SECONDS_PER_DAY: u64 = 86_400;
const DAYS_PER_400_YEARS: u64 = 146_097;
const LAST_NET48_FILETIME: u64 = 2_650_467_743_999_999_999;

#[derive(Debug, Default, Clone, Copy)]
enum DateProperty {
    #[default]
    Absent,
    Source(u64),
    Unqualified,
}

#[derive(Debug, Default)]
pub(super) struct DocumentDates {
    last_printed: DateProperty,
    created: DateProperty,
    modified: DateProperty,
}

impl DocumentDates {
    pub(super) fn read(path: &Path) -> Self {
        match Self::read_stream(path) {
            Ok(dates) => dates,
            Err(error) => {
                eprintln!("document-dates-unqualified stream=SummaryInformation reason={error:#}");
                Self {
                    last_printed: DateProperty::Unqualified,
                    created: DateProperty::Unqualified,
                    modified: DateProperty::Unqualified,
                }
            }
        }
    }

    fn read_stream(path: &Path) -> Result<Self> {
        let mut container = cfb::open(path)?;
        if !container.exists(SUMMARY_STREAM) {
            return Ok(Self::default());
        }
        let mut stream = Vec::new();
        container
            .open_stream(SUMMARY_STREAM)?
            .read_to_end(&mut stream)?;
        Self::parse(&stream)
    }

    fn parse(stream: &[u8]) -> Result<Self> {
        ensure!(
            stream.len() >= 48
                && stream[..2] == [0xfe, 0xff]
                && matches!(stream[2..4], [0 | 1, 0])
                && read_u32(stream, 24)? == 1
                && stream[28..44] == SUMMARY_FMTID,
            "unmeasured SummaryInformation header"
        );
        let offset = read_u32(stream, 44)?;
        ensure!(
            offset >= 48,
            "SummaryInformation section overlaps its header"
        );
        let section = stream
            .get(offset..)
            .context("SummaryInformation section offset")?;
        let length = read_u32(section, 0)?;
        let entries = read_u32(section, 4)?;
        let section = section
            .get(..length)
            .context("SummaryInformation section size")?;
        ensure!(
            length >= 8 && entries <= (length - 8) / 8,
            "invalid SummaryInformation property table"
        );
        let end_of_table = 8 + entries * 8;
        let mut table = Vec::with_capacity(entries);
        for index in 0..entries {
            let at = 8 + index * 8;
            let id = read_u32(section, at)?;
            let start = read_u32(section, at + 4)?;
            ensure!(
                (end_of_table..length).contains(&start),
                "SummaryInformation property outside its section"
            );
            table.push((start, id));
        }
        table.sort_unstable();
        let mut dates = Self::default();
        let mut seen = [false; 3];
        for (index, &(start, id)) in table.iter().enumerate() {
            let field = match id {
                11 => &mut dates.last_printed,
                12 => &mut dates.created,
                13 => &mut dates.modified,
                _ => continue,
            };
            let seen_id = &mut seen[id - 11];
            ensure!(!*seen_id, "duplicate SummaryInformation property {id}");
            *seen_id = true;
            let end = table.get(index + 1).map_or(length, |&(next, _)| next);
            ensure!(
                index == 0 || table[index - 1].0 != start,
                "overlapping SummaryInformation property {id}"
            );
            *field = decode_date(id, &section[start..end]);
        }
        Ok(dates)
    }

    pub(super) fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        let xml = part_text(&editor.parts, CORE_PART)?;
        let document = roxmltree::Document::parse(&xml)?;
        let mut changes = Vec::new();
        for (name, date) in [("created", self.created), ("modified", self.modified)] {
            let replacement = match date {
                DateProperty::Absent => None,
                DateProperty::Source(ticks) => Some(format_filetime(ticks)),
                DateProperty::Unqualified => continue,
            };
            let mut nodes = document
                .root_element()
                .children()
                .filter(|node| node.has_tag_name((DCTERMS, name)));
            let node = nodes
                .next()
                .with_context(|| format!("missing writer date {name}"))?;
            ensure!(nodes.next().is_none(), "duplicate writer date {name}");
            if let Some(replacement) = replacement {
                let text = node
                    .first_child()
                    .filter(roxmltree::Node::is_text)
                    .with_context(|| format!("missing writer timestamp text {name}"))?;
                changes.push((text.range(), replacement));
            } else {
                changes.push((node.range(), String::new()));
            }
        }
        if let DateProperty::Source(ticks) = self.last_printed {
            let first_date = document
                .root_element()
                .children()
                .find(|node| {
                    node.has_tag_name((DCTERMS, "created"))
                        || node.has_tag_name((DCTERMS, "modified"))
                })
                .context("generated core properties have no date anchor")?;
            let at = first_date.range().start;
            changes.push((
                at..at,
                format!(
                    "<cp:lastPrinted>{}</cp:lastPrinted>",
                    format_filetime(ticks)
                ),
            ));
        }
        if !changes.is_empty() {
            changes.sort_by_key(|(range, _)| (range.start, range.end));
            let mut updated = xml;
            for (range, text) in changes.into_iter().rev() {
                updated = replace_range(&updated, range, &text);
            }
            editor.set_part_text(CORE_PART, &updated)?;
        }
        Ok(())
    }
}

fn read_u32(bytes: &[u8], offset: usize) -> Result<usize> {
    let field = bytes
        .get(offset..)
        .and_then(|field| field.get(..4))
        .context("truncated SummaryInformation integer")?;
    Ok(u32::from_le_bytes(field.try_into()?) as usize)
}

fn decode_date(id: usize, bytes: &[u8]) -> DateProperty {
    if let [0x40, 0, 0, 0, payload @ ..] = bytes {
        if let Some(Ok(value)) = payload.get(..8).map(<[u8; 8]>::try_from) {
            let ticks = u64::from_le_bytes(value);
            if ticks == 0 {
                return DateProperty::Absent;
            }
            if ticks <= LAST_NET48_FILETIME {
                return DateProperty::Source(ticks);
            }
        }
    }
    eprintln!(
        "document-date-unqualified property_id={id} reason=unmeasured-type-or-FILETIME-range"
    );
    DateProperty::Unqualified
}

fn format_filetime(ticks: u64) -> String {
    let seconds = ticks / TICKS_PER_SECOND;
    let days = seconds / SECONDS_PER_DAY;
    // The FILETIME epoch begins a complete 400-year Gregorian cycle.
    let mut year = 1601 + days / DAYS_PER_400_YEARS * 400;
    let mut day = days % DAYS_PER_400_YEARS;
    loop {
        let length = 365 + u64::from(is_leap(year));
        if day < length {
            break;
        }
        year += 1;
        day -= length;
    }
    let mut month = 1;
    for days_in_month in [
        31,
        28 + u64::from(is_leap(year)),
        31,
        30,
        31,
        30,
        31,
        31,
        30,
        31,
        30,
        31,
    ] {
        if day < days_in_month {
            break;
        }
        day -= days_in_month;
        month += 1;
    }
    let hour = seconds / 3600 % 24;
    let minute = seconds / 60 % 60;
    let second = seconds % 60;
    format!(
        "{year:04}-{month:02}-{:02}T{hour:02}:{minute:02}:{second:02}Z",
        day + 1
    )
}

fn is_leap(year: u64) -> bool {
    year % 4 == 0 && (year % 100 != 0 || year % 400 == 0)
}
