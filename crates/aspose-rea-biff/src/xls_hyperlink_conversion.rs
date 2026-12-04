//! Root worksheet HLink/tooltip conversion, based on public MS-XLS/MS-OSHARED
//! layouts and the fixed net48 observations in report75. No URI resolver,
//! formula calculation or changes to the source cell/string/cache paths.
use anyhow::{bail, ensure, Context, Result};
use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
};

use crate::{
    biff_records::{self, BiffWorkbook},
    escape_attr, part_text, relationships_part_path, sheet_order, upsert_root_child, Part,
    XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};

const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const HLINK_GUID: [u8; 16] = [
    0xd0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0, 0xaa, 0, 0x4b, 0xa9, 0x0b,
];
const URL_GUID: [u8; 16] = [
    0xe0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0, 0xaa, 0, 0x4b, 0xa9, 0x0b,
];
const URL_SERIAL_GUID: [u8; 16] = [
    0x79, 0x58, 0x81, 0xf4, 0x3b, 0x1d, 0x7f, 0x48, 0xaf, 0x2c, 0x82, 0x5d, 0xc4, 0x85, 0x27, 0x63,
];
const MEASURED_URL_CREATE_FLAGS: u32 = 0x0300_aba5;
const FILE_GUID: [u8; 16] = [3, 3, 0, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46];

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
struct Area {
    first_row: u16,
    last_row: u16,
    first_col: u16,
    last_col: u16,
}

impl Area {
    fn read(c: &mut Cursor<'_>) -> Result<Self> {
        let result = Self {
            first_row: c.word()?,
            last_row: c.word()?,
            first_col: c.word()?,
            last_col: c.word()?,
        };
        ensure!(
            result.first_row <= result.last_row
                && result.first_col <= result.last_col
                && result.last_col < 256,
            "UNKNOWN: hyperlink range outside qualified BIFF8 domain"
        );
        Ok(result)
    }
    fn reference(self) -> String {
        fn cell(row: u16, col: u16) -> String {
            let mut column = u32::from(col) + 1;
            let mut letters = Vec::new();
            while column > 0 {
                column -= 1;
                letters.push((b'A' + (column % 26) as u8) as char);
                column /= 26;
            }
            format!(
                "{}{}",
                letters.into_iter().rev().collect::<String>(),
                u32::from(row) + 1
            )
        }
        let first = cell(self.first_row, self.first_col);
        if self.first_row == self.last_row && self.first_col == self.last_col {
            first
        } else {
            format!("{first}:{}", cell(self.last_row, self.last_col))
        }
    }
    fn overlaps(self, other: Self) -> bool {
        self.first_row <= other.last_row
            && other.first_row <= self.last_row
            && self.first_col <= other.last_col
            && other.first_col <= self.last_col
    }
}

struct Cursor<'a> {
    raw: &'a [u8],
    at: usize,
}
impl<'a> Cursor<'a> {
    fn take(&mut self, count: usize) -> Result<&'a [u8]> {
        let end = self
            .at
            .checked_add(count)
            .context("hyperlink size overflow")?;
        let result = self
            .raw
            .get(self.at..end)
            .context("truncated hyperlink field")?;
        self.at = end;
        Ok(result)
    }
    fn word(&mut self) -> Result<u16> {
        Ok(u16::from_le_bytes(self.take(2)?.try_into()?))
    }
    fn dword(&mut self) -> Result<usize> {
        Ok(u32::from_le_bytes(self.take(4)?.try_into()?) as usize)
    }
    fn string(&mut self) -> Result<String> {
        let count = self.dword()?;
        ensure!(count > 0, "empty HyperlinkString length");
        let raw = self.take(count.checked_mul(2).context("hyperlink string overflow")?)?;
        terminated(raw)
    }
}

fn utf16(raw: &[u8]) -> Result<String> {
    ensure!(raw.len().is_multiple_of(2), "odd hyperlink UTF16 length");
    let units: Vec<_> = raw
        .chunks_exact(2)
        .map(|p| u16::from_le_bytes([p[0], p[1]]))
        .collect();
    String::from_utf16(&units).context("invalid hyperlink UTF16")
}

fn terminated(raw: &[u8]) -> Result<String> {
    ensure!(
        raw.len() >= 2 && raw.ends_with(&[0, 0]),
        "missing hyperlink string terminator"
    );
    let text = utf16(&raw[..raw.len() - 2])?;
    ensure!(!text.contains('\0'), "UNKNOWN: embedded hyperlink NUL");
    Ok(text)
}

struct Link {
    area: Area,
    target: Option<String>,
    location: Option<String>,
    display: String,
    tip: Option<String>,
}
#[derive(Default)]
pub(crate) struct Hyperlinks(Vec<(String, Vec<Link>)>);

fn parse_link(raw: &[u8]) -> Result<Link> {
    let mut c = Cursor { raw, at: 0 };
    let area = Area::read(&mut c)?;
    ensure!(c.take(16)? == HLINK_GUID, "UNKNOWN: HLink CLSID");
    ensure!(c.dword()? == 2, "UNKNOWN: hyperlink stream version");
    let flags = c.dword()?;
    ensure!(
        matches!(flags, 0x15 | 0x17 | 0x1c | 0x11f),
        "UNKNOWN: hyperlink flags {flags:#x},optional fields or reserved-bit policy"
    );
    let display = c.string()?;
    let mut file_unicode = false;
    let target = if flags & 1 == 0 {
        None
    } else if flags & 256 != 0 {
        let path = c.string()?;
        ensure!(
            path.starts_with("\\\\"),
            "UNKNOWN: saved-string hyperlink moniker outside qualified UNC domain"
        );
        Some(format!("file:///{path}"))
    } else {
        let guid = c.take(16)?;
        if guid == URL_GUID {
            let length = c.dword()?;
            let raw = c.take(length)?;
            let end = (0..raw.len().saturating_sub(1))
                .step_by(2)
                .find(|&i| raw[i..i + 2] == [0, 0])
                .context("URL moniker has no UTF16 terminator")?;
            let trailer = &raw[end + 2..];
            if !trailer.is_empty() {
                // MS-OSHARED URLMoniker may have exactly one 24-byte serialization
                // trailer. For the measured profile, net48 writes the stored URL.
                ensure!(
                    trailer.len() == 24 && trailer[..16] == URL_SERIAL_GUID,
                    "UNKNOWN: URL moniker trailer"
                );
                let version = u32::from_le_bytes(trailer[16..20].try_into()?);
                let flags = u32::from_le_bytes(trailer[20..24].try_into()?);
                ensure!(
                    version == 0,
                    "UNKNOWN: URL moniker serialization version {version}"
                );
                ensure!(
                    flags == MEASURED_URL_CREATE_FLAGS,
                    "UNKNOWN: unqualified URL moniker creation flags {flags:#010x}"
                );
            }
            Some(utf16(&raw[..end])?)
        } else if guid == FILE_GUID {
            let anti = c.word()?;
            let length = c.dword()?;
            ensure!(
                (1..=32767).contains(&length),
                "invalid file moniker ANSI length"
            );
            let ansi = c.take(length)?;
            ensure!(
                ansi.last() == Some(&0),
                "file moniker ANSI terminator absent"
            );
            ensure!(
                c.word()? == 0xffff && c.word()? == 0xdead,
                "UNKNOWN: file moniker version or server boundary"
            );
            ensure!(
                c.take(20)?.iter().all(|&b| b == 0),
                "UNKNOWN: file moniker reserved fields"
            );
            let unicode_size = c.dword()?;
            let path = if unicode_size == 0 {
                ensure!(
                    ansi[..ansi.len() - 1].is_ascii(),
                    "UNKNOWN: non-ASCII ANSI-only file moniker codepage"
                );
                String::from_utf8(ansi[..ansi.len() - 1].to_vec())?
            } else {
                let count = c.dword()?;
                ensure!(
                    count.checked_add(6) == Some(unicode_size) && c.word()? == 3,
                    "invalid file moniker Unicode extent/key"
                );
                file_unicode = true;
                utf16(c.take(count)?)?
            };
            ensure!(!path.contains('\0'), "UNKNOWN: file moniker embedded NUL");
            if flags & 2 != 0 {
                ensure!(
                    anti == 0
                        && path.as_bytes().get(1) == Some(&b':')
                        && path.as_bytes().get(2) == Some(&b'\\'),
                    "UNKNOWN: absolute file moniker path"
                );
                Some(format!("file:///{path}"))
            } else {
                Some(format!("{}{path}", "..\\".repeat(usize::from(anti))))
            }
        } else {
            bail!("UNKNOWN: unsupported hyperlink moniker CLSID");
        }
    };
    let location = if flags & 8 != 0 {
        Some(c.string()?)
    } else {
        None
    };
    if file_unicode && raw.get(c.at..) == Some(&[0, 0]) {
        // Exact report75 anomaly: retain the known two-byte tail observation;
        // never extend this into generic trailing-byte tolerance.
        eprintln!("hyperlink-source-observation field=FileMoniker.trailing-bytes value=0000 scope=report75-exact-two-byte-tail general-policy=UNKNOWN");
        c.take(2)?;
    }
    ensure!(
        c.at == raw.len(),
        "UNKNOWN: unaccounted HLink trailing bytes"
    );
    let (target, location) = if let Some(target) = target {
        let target = if let Some(location) = location {
            format!("{target}#{location}")
        } else {
            target
        };
        (Some(target.replace(' ', "%20")), None)
    } else if let Some(location) = location {
        if let Some(stripped) = location.strip_prefix('#') {
            if stripped.contains('!') {
                (Some(String::new()), Some(stripped.to_owned()))
            } else {
                (Some(location), None)
            }
        } else {
            (None, Some(location))
        }
    } else {
        bail!("UNKNOWN: hyperlink without moniker or location");
    };
    Ok(Link {
        area,
        target,
        location,
        display,
        tip: None,
    })
}

impl Hyperlinks {
    pub(crate) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub(crate) fn read(path: &Path, workbook: Option<&BiffWorkbook>) -> Result<Self> {
        let stream = biff_records::read_workbook_stream(path)?;
        if stream.get(4..6) != Some(&[0, 6]) {
            return Ok(Self::default());
        }
        let mut result = Vec::new();
        for (name, records) in biff_records::list_worksheet_root_records(&stream)?
            .into_iter()
            .skip(1)
        {
            let (mut links, mut tips) = (Vec::<Link>::new(), BTreeMap::new());
            let mut previous = 0;
            for &(id, offset, len) in &records {
                let raw = &stream[offset + 4..offset + 4 + len];
                match id {
                    0x1b8 => links.push(
                        parse_link(raw)
                            .with_context(|| format!("HLink sheet={name:?} offset={offset}"))?,
                    ),
                    0x800 => {
                        let mut c = Cursor { raw, at: 0 };
                        ensure!(c.word()? == 0x800, "invalid HLinkTooltip record prefix");
                        let area = Area::read(&mut c)?;
                        let text = terminated(&raw[c.at..])?;
                        ensure!(
                            tips.insert(area, text).is_none(),
                            "UNKNOWN: duplicate HLinkTooltip range"
                        );
                    }
                    0x3c if matches!(previous, 0x1b8 | 0x800) => {
                        bail!("UNKNOWN: continued HLink/tooltip record")
                    }
                    _ => {}
                }
                previous = id;
            }
            if links.is_empty() {
                ensure!(tips.is_empty(), "UNKNOWN: orphan hyperlink tooltip");
                continue;
            }
            let workbook =
                workbook.context("UNKNOWN: hyperlinks require qualified BIFF8 workbook strings")?;
            let refs = workbook
                .cell_shared_string_refs
                .iter()
                .find(|(s, _)| s == &name)
                .context("hyperlink worksheet string map absent")?;
            for i in 0..links.len() {
                ensure!(
                    !links[..i]
                        .iter()
                        .any(|old| old.area.overlaps(links[i].area)),
                    "UNKNOWN: duplicate/overlapping source hyperlink ranges"
                );
                let link = &mut links[i];
                link.tip = tips.remove(&link.area);
                let key = (
                    u32::from(link.area.first_row),
                    u32::from(link.area.first_col),
                );
                if let Some(index) = refs.1.get(&key) {
                    let source = workbook
                        .shared_strings
                        .strings
                        .get(*index as usize)
                        .context("hyperlink SST index missing")?;
                    ensure!(
                        source.runs.as_ref().is_none_or(Vec::is_empty)
                            && source.extension.as_ref().is_none_or(Vec::is_empty),
                        "UNKNOWN: rich/phonetic hyperlink display precedence"
                    );
                    ensure!(
                        !source.units.is_empty(),
                        "UNKNOWN: empty string hyperlink display precedence"
                    );
                    link.display = String::from_utf16(&source.units)
                        .context("invalid hyperlink cell display UTF16")?;
                } else {
                    // Qualified fallback is numeric,boolean or blank only. Do
                    // not mistake FORMULA/error/string records for blank.
                    for &(id, offset, len) in &records {
                        if !matches!(
                            id,
                            0x6 | 0x203 | 0x27e | 0xbd | 0x205 | 0x201 | 0xbe | 0x204 | 0xfd
                        ) {
                            continue;
                        }
                        let raw = &stream[offset + 4..offset + 4 + len];
                        ensure!(len >= 6, "truncated hyperlink display cell");
                        let row = u16::from_le_bytes([raw[0], raw[1]]);
                        let first = u16::from_le_bytes([raw[2], raw[3]]);
                        let last = if matches!(id, 0xbd | 0xbe) {
                            u16::from_le_bytes(raw[len - 2..].try_into()?)
                        } else {
                            first
                        };
                        if row == link.area.first_row
                            && first <= link.area.first_col
                            && link.area.first_col <= last
                        {
                            ensure!(
                                matches!(id, 0x203 | 0x27e | 0xbd | 0x201 | 0xbe)
                                    || (id == 0x205 && raw.get(7) == Some(&0)),
                                "UNKNOWN: formula/error/string hyperlink display precedence"
                            );
                        }
                    }
                }
            }
            for link in &links {
                for text in [link.display.as_str(), link.tip.as_deref().unwrap_or("")] {
                    ensure!(
                        text.chars()
                            .all(|c| (c >= ' ' && !matches!(c, '\u{fffe}' | '\u{ffff}'))
                                || matches!(c, '\r' | '\n' | '\t')),
                        "UNKNOWN: unqualified hyperlink text control character"
                    );
                }
                for text in [link.target.as_deref(), link.location.as_deref()]
                    .into_iter()
                    .flatten()
                {
                    ensure!(
                        text.chars()
                            .all(|c| c >= ' ' && !matches!(c, '\u{fffe}' | '\u{ffff}')),
                        "UNKNOWN: unqualified hyperlink address control character"
                    );
                }
            }
            ensure!(
                tips.is_empty(),
                "UNKNOWN: tooltip range has no unique hyperlink"
            );
            result.push((name, links));
        }
        Ok(Self(result))
    }

    pub(crate) fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        for (name, links) in &self.0 {
            let sheet = editor.sheet(name)?.clone();
            let xml = part_text(&editor.parts, &sheet.part)?;
            let document = roxmltree::Document::parse(&xml)?;
            ensure!(
                !document
                    .root_element()
                    .children()
                    .any(|n| n.has_tag_name((MAIN_NS, "hyperlinks"))),
                "UNKNOWN: existing generated hyperlinks must not be overwritten"
            );
            let rel_part = relationships_part_path(&sheet.part);
            let mut relationships = editor
                .parts
                .iter()
                .find(|p| p.name == rel_part)
                .map(|p| String::from_utf8(p.bytes.clone()))
                .transpose()?;
            let mut used = BTreeSet::new();
            if let Some(text) = &relationships {
                let doc = roxmltree::Document::parse(text)?;
                ensure!(
                    doc.root_element().has_tag_name((PACKAGE, "Relationships")),
                    "invalid sheet relationships root"
                );
                for node in doc.root_element().children().filter(|n| n.is_element()) {
                    ensure!(
                        node.has_tag_name((PACKAGE, "Relationship")),
                        "UNKNOWN: non-relationship element in sheet relationships"
                    );
                    ensure!(
                        used.insert(
                            node.attribute("Id")
                                .context("relationship Id missing")?
                                .to_owned()
                        ),
                        "duplicate existing relationship Id"
                    );
                }
            }
            let mut markup = String::new();
            for link in links {
                markup.push_str(&format!(
                    "<hyperlink xmlns=\"{MAIN_NS}\" ref=\"{}\"",
                    link.area.reference()
                ));
                if let Some(target) = &link.target {
                    let mut index = 1usize;
                    while used.contains(&format!("rId{index}")) {
                        index += 1;
                    }
                    let rid = format!("rId{index}");
                    used.insert(rid.clone());
                    markup.push_str(&format!(" xmlns:r=\"{OFFICE_REL_NS}\" r:id=\"{rid}\""));
                    let relation = format!("<Relationship xmlns=\"{PACKAGE}\" Id=\"{rid}\" Type=\"{HYPERLINK}\" Target=\"{}\" TargetMode=\"External\"/>", escape_attr(target));
                    relationships = Some(if let Some(text) = relationships {
                        crate::insert_child_ordered(
                            &text,
                            "Relationships",
                            &relation,
                            None,
                            &["Relationship"],
                        )?
                    } else {
                        format!("<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"{PACKAGE}\">{relation}</Relationships>")
                    });
                }
                if let Some(location) = &link.location {
                    markup.push_str(&format!(" location=\"{}\"", text_attribute(location)));
                }
                if let Some(tip) = &link.tip {
                    if !tip.is_empty() {
                        markup.push_str(&format!(" tooltip=\"{}\"", text_attribute(tip)));
                    }
                }
                if !link.display.is_empty() {
                    markup.push_str(&format!(" display=\"{}\"", text_attribute(&link.display)));
                }
                markup.push_str("/>");
            }
            let updated = upsert_root_child(
                &xml,
                "hyperlinks",
                &BTreeMap::new(),
                &BTreeSet::new(),
                &markup,
                sheet_order(),
            )?;
            editor.set_part_text(&sheet.part, &updated)?;
            if let Some(text) = relationships {
                if editor.parts.iter().any(|p| p.name == rel_part) {
                    editor.set_part_text(&rel_part, &text)?;
                } else {
                    editor.parts.push(Part {
                        name: rel_part,
                        bytes: text.into_bytes(),
                        compression: zip::CompressionMethod::Deflated,
                        is_dir: false,
                    });
                }
            }
        }
        Ok(())
    }
}

fn text_attribute(text: &str) -> String {
    let mut protected = String::new();
    for (at, ch) in text.char_indices() {
        let tail = &text.as_bytes()[at..];
        if ch == '_'
            && tail.len() >= 7
            && tail[1] == b'x'
            && tail[2..6].iter().all(u8::is_ascii_hexdigit)
            && tail[6] == b'_'
        {
            protected.push_str("_x005F_");
        } else if ch == '\r' || ch == '\n' {
            protected.push_str(&format!("_x{:04x}_", u32::from(ch)));
        } else if ch == '\t' {
            protected.push(' ');
        } else {
            protected.push(ch);
        }
    }
    escape_attr(&protected)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn string(out: &mut Vec<u8>, text: &str) {
        let units: Vec<_> = text.encode_utf16().chain(std::iter::once(0)).collect();
        out.extend((units.len() as u32).to_le_bytes());
        for value in units {
            out.extend(value.to_le_bytes());
        }
    }

    fn source_link() -> Vec<u8> {
        let mut raw = vec![0; 8];
        raw.extend(HLINK_GUID);
        raw.extend(2u32.to_le_bytes());
        raw.extend(0x17u32.to_le_bytes());
        string(&mut raw, "Label");
        raw.extend(URL_GUID);
        let text: Vec<_> = "https://example.invalid/a"
            .encode_utf16()
            .chain(std::iter::once(0))
            .flat_map(u16::to_le_bytes)
            .collect();
        raw.extend((text.len() as u32).to_le_bytes());
        raw.extend(text);
        raw
    }

    #[test]
    fn hyperlink_truncations_and_unknown_fields_fail_without_panics() {
        let raw = source_link();
        assert_eq!(
            parse_link(&raw).unwrap().target.as_deref(),
            Some("https://example.invalid/a")
        );
        for end in 0..raw.len() {
            assert!(parse_link(&raw[..end]).is_err(), "prefix{end}");
        }
        for at in [8, 24, 28, 48] {
            let mut corrupt = raw.clone();
            corrupt[at] ^= 0x80;
            assert!(parse_link(&corrupt).is_err(), "unknown field{at}");
        }
        let mut tail = raw.clone();
        tail.extend([0, 0]);
        assert!(
            parse_link(&tail).is_err(),
            "URL tail is not generic padding"
        );
        let mut serialized = raw.clone();
        let size_start = raw
            .windows(URL_GUID.len())
            .position(|field| field == URL_GUID)
            .unwrap()
            + URL_GUID.len();
        let old_length = u32::from_le_bytes(raw[size_start..size_start + 4].try_into().unwrap());
        serialized[size_start..size_start + 4].copy_from_slice(&(old_length + 24).to_le_bytes());
        serialized.extend(URL_SERIAL_GUID);
        serialized.extend(0u32.to_le_bytes());
        serialized.extend(MEASURED_URL_CREATE_FLAGS.to_le_bytes());
        assert_eq!(
            parse_link(&serialized).unwrap().target.as_deref(),
            Some("https://example.invalid/a")
        );
        for end in raw.len()..serialized.len() {
            assert!(
                parse_link(&serialized[..end]).is_err(),
                "trailer prefix {end}"
            );
        }
        for field_offset in [0, 16, 20] {
            let mut malformed = serialized.clone();
            malformed[raw.len() + field_offset] ^= 0x80;
            assert!(
                parse_link(&malformed).is_err(),
                "unknown trailer field {field_offset}"
            );
        }
        let mut range = raw;
        range[6..8].copy_from_slice(&256u16.to_le_bytes());
        assert!(parse_link(&range).is_err(), "BIFF8 column overflow");
    }

    #[test]
    fn hyperlink_xml_import_preserves_unrelated_relationships_and_allocates_unique_ids() {
        let scratch = std::env::temp_dir().join(format!(
            "hyperlink-rel-{}-{}",
            std::process::id(),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        std::fs::create_dir(&scratch).unwrap();
        let path = scratch.join("input.xlsx");
        let mut workbook = rust_xlsxwriter::Workbook::new();
        workbook.add_worksheet().set_name("Data").unwrap();
        workbook.save(&path).unwrap();
        let mut editor = XlsxEditor::open(&path).unwrap();
        let sheet = editor.sheet("Data").unwrap().clone();
        let part = relationships_part_path(&sheet.part);
        let prior = format!("<Relationships xmlns=\"{PACKAGE}\"><!--keep--><Relationship Id=\"rId1\" Type=\"urn:research:other\" Target=\"../drawings/drawing9.xml\"/></Relationships>");
        editor.parts.push(Part {
            name: part.clone(),
            bytes: prior.as_bytes().to_vec(),
            compression: zip::CompressionMethod::Deflated,
            is_dir: false,
        });
        let link = parse_link(&source_link()).unwrap();
        Hyperlinks(vec![("Data".to_owned(), vec![link])])
            .apply(&mut editor)
            .unwrap();
        let updated = part_text(&editor.parts, &part).unwrap();
        assert!(updated.contains("<!--keep-->"));
        let original = roxmltree::Document::parse(&prior).unwrap();
        let doc = roxmltree::Document::parse(&updated).unwrap();
        let children: Vec<_> = doc
            .root_element()
            .children()
            .filter(|n| n.is_element())
            .collect();
        assert_eq!(children.len(), 2);
        assert_eq!(
            children[0]
                .attributes()
                .map(|a| (a.name(), a.value()))
                .collect::<Vec<_>>(),
            original
                .root_element()
                .first_element_child()
                .unwrap()
                .attributes()
                .map(|a| (a.name(), a.value()))
                .collect::<Vec<_>>()
        );
        assert_eq!(children[1].attribute("Id"), Some("rId2"));
        assert_eq!(children[1].attribute("TargetMode"), Some("External"));
        let xml = part_text(&editor.parts, &sheet.part).unwrap();
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let link = doc
            .descendants()
            .find(|n| n.has_tag_name((MAIN_NS, "hyperlink")))
            .unwrap();
        assert_eq!(link.attribute((OFFICE_REL_NS, "id")), Some("rId2"));
        std::fs::remove_dir_all(scratch).unwrap();
    }
}
