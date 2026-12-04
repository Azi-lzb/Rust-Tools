//! Text properties from the two OLE property streams in BIFF workbooks.
use crate::{escape_text, escape_xstring, part_text, replace_range, XlsxEditor};
use anyhow::{ensure, Context, Result};
use roxmltree::Node;
use std::{collections::BTreeMap, io::Read, path::Path};

#[path = "xls_custom_metadata.rs"]
mod custom_metadata;
#[path = "xls_document_headings.rs"]
mod document_headings;
#[path = "xls_extended_properties.rs"]
mod extended_properties;
use custom_metadata::CustomMetadata;
use document_headings::DocumentHeadings;
use extended_properties::ExtendedScalars;

const CORE_PART: &str = "docProps/core.xml";
const APP_PART: &str = "docProps/app.xml";
const DC: &str = "http://purl.org/dc/elements/1.1/";
const CP: &str = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const EP: &str = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const TERMS: &str = "http://purl.org/dc/terms/";
const CP936: &[u8; 48_392] = include_bytes!("document_codepages/cp936.u16le");
const CP1252: &[u8; 512] = include_bytes!("document_codepages/cp1252.u16le");

#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum PropertySet {
    Summary,
    Document,
}

impl PropertySet {
    fn stream(self) -> &'static str {
        match self {
            Self::Summary => "/\u{5}SummaryInformation",
            Self::Document => "/\u{5}DocumentSummaryInformation",
        }
    }

    fn fmtid(self) -> [u8; 16] {
        match self {
            Self::Summary => [
                0xe0, 0x85, 0x9f, 0xf2, 0xf9, 0x4f, 0x68, 0x10, 0xab, 0x91, 0x08, 0x00, 0x2b, 0x27,
                0xb3, 0xd9,
            ],
            Self::Document => [
                0x02, 0xd5, 0xcd, 0xd5, 0x9c, 0x2e, 0x1b, 0x10, 0x93, 0x97, 0x08, 0x00, 0x2b, 0x2c,
                0xf9, 0xae,
            ],
        }
    }
}

#[derive(Clone, Copy)]
struct Field {
    set: PropertySet,
    id: usize,
    prefix: &'static str,
    namespace: &'static str,
    name: &'static str,
    fallback: &'static str,
}

const fn field(
    set: PropertySet,
    id: usize,
    prefix: &'static str,
    namespace: &'static str,
    name: &'static str,
) -> Field {
    Field {
        set,
        id,
        prefix,
        namespace,
        name,
        fallback: "",
    }
}

use PropertySet::{Document, Summary};
const BEFORE_DATES: [Field; 6] = [
    field(Summary, 2, "dc:", DC, "title"),
    field(Summary, 3, "dc:", DC, "subject"),
    field(Summary, 4, "dc:", DC, "creator"),
    field(Summary, 5, "cp:", CP, "keywords"),
    field(Summary, 6, "dc:", DC, "description"),
    field(Summary, 8, "cp:", CP, "lastModifiedBy"),
];
const AFTER_DATES: [Field; 3] = [
    field(Document, 2, "cp:", CP, "category"),
    field(Summary, 9, "cp:", CP, "revision"),
    field(Document, 28, "dc:", DC, "language"),
];
const APPLICATION: Field = Field {
    fallback: "Microsoft Excel",
    ..field(Summary, 18, "", EP, "Application")
};
const TEMPLATE: Field = field(Summary, 7, "", EP, "Template");
const ORGANIZATION: [Field; 2] = [
    field(Document, 14, "", EP, "Manager"),
    field(Document, 15, "", EP, "Company"),
];

#[derive(Debug, Default)]
pub(super) struct DocumentText {
    text: BTreeMap<(PropertySet, usize), Option<String>>,
    scalars: ExtendedScalars,
    headings: DocumentHeadings,
    custom_metadata: CustomMetadata,
}

impl DocumentText {
    pub(super) fn read(path: &Path) -> Self {
        let mut result = Self::default();
        let mut compound = cfb::open(path);
        for set in [Summary, Document] {
            let parsed = compound
                .as_mut()
                .map_err(|e| anyhow::anyhow!(e.to_string()))
                .and_then(|container| {
                    let mut data = Vec::new();
                    if container.exists(set.stream()) {
                        container
                            .open_stream(set.stream())?
                            .read_to_end(&mut data)?;
                    }
                    if set == Document {
                        result.custom_metadata = CustomMetadata::read(container, &data);
                    }
                    let fields = if data.is_empty() {
                        BTreeMap::new()
                    } else {
                        parse_fields(&data, set.fmtid())?
                    };
                    result.scalars.read_set(set, &fields);
                    if set == Document {
                        result.headings = DocumentHeadings::read(&fields);
                    }
                    let codepage = fields.get(&1).and_then(|p| match *p {
                        [2, 0, 0, 0, lo, hi, ..] => Some(u16::from_le_bytes([*lo, *hi])),
                        _ => None,
                    });
                    Ok((
                        fields
                            .into_iter()
                            .filter(|(pid, _)| definitions().any(|f| f.set == set && f.id == *pid))
                            .map(|(pid, raw)| (pid, decode_string(raw, codepage)))
                            .collect::<Vec<_>>(),
                        codepage,
                    ))
                });
            match parsed {
                Ok((fields, codepage)) => {
                    for (id, field) in fields {
                        if field.is_none() {
                            eprintln!("document-text-unqualified stream={:?} property_id={id} codepage={codepage:?}", set.stream());
                        }
                        result.text.insert((set, id), field);
                    }
                }
                Err(error) => {
                    eprintln!(
                        "document-text-unqualified stream={:?} reason={error:#}",
                        set.stream()
                    );
                    result.scalars.unqualified_set(set);
                    result.text.extend(
                        definitions()
                            .filter(|f| f.set == set)
                            .map(|f| ((set, f.id), None)),
                    );
                }
            }
        }
        result
    }

    fn markup(&self, field: Field) -> Option<String> {
        let value = match self.text.get(&(field.set, field.id)) {
            Some(Some(value)) if !value.is_empty() => value.as_str(),
            Some(None) => return None,
            _ => field.fallback,
        };
        let qualified = format!("{}{}", field.prefix, field.name);
        if field.name == "revision" {
            let revision = value
                .trim_matches(|c| matches!(c, ' ' | '\t'..='\r'))
                .parse::<i32>()
                .ok()
                .filter(|n| *n != 0);
            return Some(
                revision.map_or_else(String::new, |n| format!("<{qualified}>{n}</{qualified}>")),
            );
        }
        if value.is_empty() {
            return Some(if field.name == "language" {
                String::new()
            } else {
                format!("<{qualified}/>")
            });
        }
        let data = if field.namespace == EP {
            escape_text(&extended_text(value))
        } else {
            if value.chars().any(|c| xml_control(c) && c != '\r') {
                eprintln!("document-text-unqualified field={qualified} reason=not-representable-as-XML-1.0-text");
                return None;
            }
            escape_text(value).replace('\r', "&#x000d;")
        };
        Some(format!("<{qualified}>{data}</{qualified}>"))
    }

    pub(super) fn apply(&self, editor: &mut XlsxEditor, worksheets: Option<&[&str]>) -> Result<()> {
        let core = part_text(&editor.parts, CORE_PART)?;
        let core = self.group(&core, &BEFORE_DATES, |node| {
            node.has_tag_name((CP, "lastPrinted"))
                || node.has_tag_name((TERMS, "created"))
                || node.has_tag_name((TERMS, "modified"))
        })?;
        let core = self.group(&core, &AFTER_DATES, |_| false)?;
        editor.set_part_text(CORE_PART, &core)?;
        let app = part_text(&editor.parts, APP_PART)?;
        let app = self.group(&app, &[APPLICATION], |node| node.is_element())?;
        let app = self.group(&app, &ORGANIZATION, |node| {
            node.has_tag_name((EP, "Company"))
        })?;
        let app = self.group(&app, &[TEMPLATE], |node| node.has_tag_name((EP, "Manager")))?;
        let app = self.scalars.apply(&app)?;
        let app = self.headings.apply(&app, worksheets)?;
        editor.set_part_text(APP_PART, &app)?;
        self.custom_metadata.write_xml(editor)
    }

    pub(super) fn write_custom_properties(&self, output: &mut rust_xlsxwriter::Workbook) {
        self.custom_metadata.write_properties(output);
    }

    fn group(
        &self,
        xml: &str,
        fields: &[Field],
        anchor: impl Fn(Node<'_, '_>) -> bool,
    ) -> Result<String> {
        patch_group(
            xml,
            fields
                .iter()
                .map(|&field| (field.namespace, field.name, self.markup(field))),
            anchor,
        )
    }
}

fn patch_group(
    xml: &str,
    fields: impl IntoIterator<Item = (&'static str, &'static str, Option<String>)>,
    anchor: impl Fn(Node<'_, '_>) -> bool,
) -> Result<String> {
    let doc = roxmltree::Document::parse(xml)?;
    let root = doc.root_element();
    let end = root.range().start
        + xml[root.range()]
            .rfind("</")
            .context("missing property root end")?;
    let insert = root
        .children()
        .find(|node| anchor(*node))
        .map_or(end, |node| node.range().start);
    let mut edits = Vec::new();
    let mut markup = String::new();
    for (namespace, name, value) in fields {
        if let Some(value) = value {
            let mut matches = root
                .children()
                .filter(|n| n.has_tag_name((namespace, name)));
            if let Some(node) = matches.next() {
                ensure!(
                    matches.next().is_none(),
                    "duplicate generated property {}",
                    name
                );
                edits.push((node.range(), String::new()));
            }
            markup.push_str(&value);
        }
    }
    edits.sort_by_key(|(range, _)| range.start);
    let prior = edits.partition_point(|(range, _)| range.start < insert);
    edits.insert(prior, (insert..insert, markup));
    let mut output = xml.to_owned();
    for (range, replacement) in edits.into_iter().rev() {
        output = replace_range(&output, range, &replacement);
    }
    Ok(output)
}

fn definitions() -> impl Iterator<Item = Field> {
    BEFORE_DATES
        .into_iter()
        .chain(AFTER_DATES)
        .chain([APPLICATION, TEMPLATE])
        .chain(ORGANIZATION)
}

fn parse_fields(stream: &[u8], fmtid: [u8; 16]) -> Result<BTreeMap<usize, &[u8]>> {
    ensure!(
        stream.len() >= 28 && stream[..2] == [0xfe, 0xff] && matches!(stream[2..4], [0 | 1, 0]),
        "invalid property stream header"
    );
    let count = word(stream, 24)?;
    ensure!(
        (1..=2).contains(&count) && stream.len() >= 28 + count * 20,
        "invalid property section count"
    );
    let mut sections = (0..count)
        .map(|i| 28 + i * 20)
        .filter(|&at| stream[at..at + 16] == fmtid);
    let at = sections.next().context("missing property section FMTID")?;
    ensure!(
        sections.next().is_none(),
        "duplicate property section FMTID"
    );
    let offset = word(stream, at + 16)?;
    ensure!(
        offset >= 28 + count * 20,
        "overlapping property stream header"
    );
    let section = stream
        .get(offset..)
        .context("property section offset outside stream")?;
    let len = word(section, 0)?;
    let count = word(section, 4)?;
    let section = section
        .get(..len)
        .context("property section outside stream")?;
    ensure!(
        len >= 8 && count <= (len - 8) / 8,
        "property table outside its section"
    );
    let mut table = Vec::with_capacity(count);
    for i in 0..count {
        let id = word(section, 8 + i * 8)?;
        let start = word(section, 12 + i * 8)?;
        ensure!(
            (8 + count * 8..len).contains(&start),
            "property value offset outside section"
        );
        table.push((start, id));
    }
    table.sort_unstable();
    let mut result = BTreeMap::new();
    for (i, &(start, id)) in table.iter().enumerate() {
        let end = table.get(i + 1).map_or(len, |entry| entry.0);
        ensure!(
            end > start && result.insert(id, &section[start..end]).is_none(),
            "duplicate or overlapping property entry"
        );
    }
    Ok(result)
}

fn word(bytes: &[u8], offset: usize) -> Result<usize> {
    let value = bytes
        .get(offset..)
        .and_then(|tail| tail.get(..4))
        .context("truncated property table integer")?;
    Ok(u32::from_le_bytes(value.try_into()?) as usize)
}

fn decode_string(raw: &[u8], codepage: Option<u16>) -> Option<String> {
    let count = word(raw, 4).ok()?;
    let kind = raw.get(..4)?;
    let data = raw.get(8..)?;
    if kind == [0x1f, 0, 0, 0] {
        if count == 0 {
            return Some(String::new());
        }
        let encoded = data.get(..count.checked_mul(2)?)?.strip_suffix(&[0, 0])?;
        let units: Vec<_> = encoded
            .chunks_exact(2)
            .map(|p| u16::from_le_bytes([p[0], p[1]]))
            .collect();
        return String::from_utf16(&units).ok();
    }
    if kind == [0x1e, 0, 0, 0] && matches!(codepage, Some(936 | 1252)) {
        let encoded = data.get(..count)?;
        if !encoded.is_empty() && encoded.last() != Some(&0) {
            return None;
        }
        return decode_ansi(encoded, codepage?);
    }
    None
}

fn decode_ansi(data: &[u8], codepage: u16) -> Option<String> {
    let mut result = String::new();
    let mut input = data.iter().copied();
    let table: &[u8] = if codepage == 936 { CP936 } else { CP1252 };
    while let Some(byte) = input.next() {
        if byte == 0 {
            continue;
        }
        let index = if codepage == 936 && (0x81..=0xfe).contains(&byte) {
            let offset = match input.next()? {
                tail @ 0x40..=0x7e => usize::from(tail - 0x40),
                tail @ 0x80..=0xfe => usize::from(tail - 0x80) + 63,
                _ => return None,
            };
            256 + usize::from(byte - 0x81) * 190 + offset
        } else {
            usize::from(byte)
        };
        let value = u16::from_le_bytes([table[index * 2], table[index * 2 + 1]]);
        if value == 0xffff {
            return None;
        }
        result.push(char::from_u32(u32::from(value))?);
    }
    Some(result)
}

pub(super) fn xml_control(c: char) -> bool {
    c == '\r' || (c < ' ' && !matches!(c, '\t' | '\n')) || matches!(c, '\u{fffe}' | '\u{ffff}')
}

fn extended_text(text: &str) -> String {
    let mut result = String::new();
    let mut start = 0;
    for (position, control) in text.char_indices().filter(|(_, c)| xml_control(*c)) {
        result.push_str(&escape_xstring(&text[start..position]));
        result.push_str(&format!("_x{:04x}_", u32::from(control)));
        start = position + control.len_utf8();
    }
    result.push_str(&escape_xstring(&text[start..]));
    result
}
