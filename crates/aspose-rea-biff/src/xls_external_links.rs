//! BIFF8 external books and their connected OOXML graph.
//! Source identities and path markers come from public SupBook records.
//! No target workbook is opened, calculated, updated or copied as a template.
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Document;
use std::collections::BTreeSet;

const S: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const P: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const MISSING: &str =
    "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing";

#[derive(Default)]
pub(super) struct ExternalBooks(Vec<ExternalBook>);

pub(super) struct ExternalBook {
    pub source_index: usize,
    pub ordinal: usize,
    pub sheets: Vec<String>,
    filename: String,
    has_base_marker: bool,
    names: Vec<ExternalName>,
    used_name_sheets: BTreeSet<usize>,
    cache: Vec<CachedSheet>,
}

struct ExternalName {
    name: String,
    scope: Option<usize>,
    target_sheet: usize,
    geometry: String,
}

struct CachedSheet {
    index: usize,
    rows: Vec<CachedRow>,
}

struct CachedRow {
    row: u16,
    first_column: u8,
    values: Vec<CachedValue>,
}

enum CachedValue {
    Nil,
    Number(f64),
    Text(String),
    Boolean(bool),
    Error(&'static str),
}

fn word(raw: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([raw[at], raw[at + 1]])
}

fn text(raw: &[u8], at: &mut usize, count: usize) -> Result<String> {
    let flags = *raw
        .get(*at)
        .context("truncated external-book string flags")?;
    ensure!(flags <= 1, "UNKNOWN: external-book string flags");
    *at += 1;
    let end = at
        .checked_add(count * (1 + usize::from(flags)))
        .context("external string size overflow")?;
    let bytes = raw
        .get(*at..end)
        .context("truncated external-book string")?;
    *at = end;
    if flags == 0 {
        Ok(bytes.iter().map(|&b| char::from(b)).collect())
    } else {
        let units: Vec<_> = bytes
            .chunks_exact(2)
            .map(|b| u16::from_le_bytes([b[0], b[1]]))
            .collect();
        String::from_utf16(&units).context("invalid external-book UTF-16")
    }
}

impl CachedValue {
    fn read(raw: &[u8], at: &mut usize) -> Result<Self> {
        let tag = *raw.get(*at).context("truncated CRN value type")?;
        *at += 1;
        if tag == 2 {
            let length = raw.get(*at..*at + 2).context("truncated CRN text length")?;
            let count = usize::from(word(length, 0));
            ensure!(count <= 255, "UNKNOWN: CRN text exceeds BIFF8 limit");
            *at += 2;
            return Ok(Self::Text(text(raw, at, count)?));
        }
        let bytes = raw.get(*at..*at + 8).context("truncated fixed CRN value")?;
        *at += 8;
        Ok(match tag {
            0 => Self::Nil,
            1 => {
                let value = f64::from_le_bytes(bytes.try_into()?);
                ensure!(value.is_finite(), "UNKNOWN: nonfinite CRN number");
                Self::Number(value)
            }
            4 => {
                ensure!(bytes[0] <= 1, "invalid CRN boolean");
                Self::Boolean(bytes[0] != 0)
            }
            0x10 => Self::Error(match bytes[0] {
                0x00 => "#NULL!",
                0x07 => "#DIV/0!",
                0x0f => "#VALUE!",
                0x17 => "#REF!",
                0x1d => "#NAME?",
                0x24 => "#NUM!",
                0x2a => "#N/A",
                _ => bail!("UNKNOWN: CRN error code {:#x}", bytes[0]),
            }),
            _ => bail!("UNKNOWN: CRN value type {tag:#x}"),
        })
    }
}

impl CachedRow {
    fn read(raw: &[u8]) -> Result<Self> {
        ensure!(raw.len() >= 4, "truncated CRN row");
        let last = raw[0];
        let first = raw[1];
        ensure!(first <= last, "reversed CRN column bounds");
        let row = word(raw, 2);
        let mut at = 4;
        let values = (first..=last)
            .map(|_| CachedValue::read(raw, &mut at))
            .collect::<Result<Vec<_>>>()?;
        ensure!(at == raw.len(), "UNKNOWN: trailing CRN bytes");
        ensure!(
            values
                .iter()
                .any(|value| !matches!(value, CachedValue::Nil)),
            "UNKNOWN: empty CRN row"
        );
        Ok(Self {
            row,
            first_column: first,
            values,
        })
    }

    fn write(&self, xml: &mut String) -> Result<()> {
        let row = u32::from(self.row) + 1;
        xml.push_str(&format!("<row r=\"{row}\">"));
        // The fixed reference packs populated CRN entries from colFirst;
        // a SerNil consumes a source slot without advancing the written column.
        let mut column = u32::from(self.first_column) + 1;
        for value in &self.values {
            let (kind, text) = match value {
                CachedValue::Nil => continue,
                CachedValue::Number(n) => ("", crate::xls_number_text::g15(*n)?),
                CachedValue::Text(s) => {
                    (" t=\"str\"", crate::escape_text(&crate::escape_xstring(s)))
                }
                CachedValue::Boolean(b) => (" t=\"b\"", u8::from(*b).to_string()),
                CachedValue::Error(e) => (" t=\"e\"", (*e).to_owned()),
            };
            let address = crate::CellCoord::column_name(column);
            xml.push_str(&format!(
                "<cell r=\"{address}{row}\"{kind}><v>{text}</v></cell>"
            ));
            column += 1;
        }
        xml.push_str("</row>");
        Ok(())
    }
}

impl ExternalBook {
    fn read_name(&mut self, raw: &[u8]) -> Result<()> {
        ensure!(raw.len() >= 10, "truncated ExternDocName");
        ensure!(
            word(raw, 0) == 0 && word(raw, 4) == 0,
            "UNKNOWN: ExternDocName flags or reserved bits"
        );
        let scope = usize::from(word(raw, 2)).checked_sub(1);
        if let Some(index) = scope {
            let sheet = self
                .sheets
                .get(index)
                .context("external name scope outside source book")?;
            ensure!(
                !super::needs_quote(sheet),
                "UNKNOWN: quoted external name scope"
            );
        }
        let mut at = 7;
        let name = text(raw, &mut at, usize::from(raw[6]))?;
        ensure!(
            !super::needs_quote(&name)
                && name.is_ascii()
                && !self
                    .names
                    .iter()
                    .any(|prior| prior.scope == scope && prior.name.eq_ignore_ascii_case(&name)),
            "UNKNOWN: external name spelling or duplicate"
        );
        let formula = raw
            .get(at + 2..)
            .context("truncated external name formula")?;
        ensure!(
            usize::from(word(raw, at)) == formula.len()
                && matches!(
                    (formula.first(), formula.len()),
                    (Some(0x3a), 9) | (Some(0x3b), 13)
                ),
            "UNKNOWN: external name definition token/length"
        );
        let target_sheet = usize::from(word(formula, 1));
        let sheet = self
            .sheets
            .get(target_sheet)
            .context("external name target outside source book")?;
        ensure!(
            target_sheet == usize::from(word(formula, 3))
                && sheet.is_ascii()
                && sheet.split(' ').all(|part| !super::needs_quote(part)),
            "UNKNOWN: external name target sheet interval or spelling"
        );
        let cell = |row, col| -> Result<String> {
            ensure!(col <= 255, "UNKNOWN: external name column encoding");
            Ok(format!(
                "${}${}",
                crate::CellCoord::column_name(u32::from(col) + 1),
                u32::from(row) + 1
            ))
        };
        let geometry = if formula[0] == 0x3a {
            cell(word(formula, 5), word(formula, 7))?
        } else {
            let (r0, r1, c0, c1) = (
                word(formula, 5),
                word(formula, 7),
                word(formula, 9),
                word(formula, 11),
            );
            ensure!(r0 <= r1 && c0 <= c1, "UNKNOWN: reversed external name area");
            format!("{}:{}", cell(r0, c0)?, cell(r1, c1)?)
        };
        self.names.push(ExternalName {
            name,
            scope,
            target_sheet,
            geometry,
        });
        Ok(())
    }

    pub fn name_operand(&self, first: i16, last: i16, index: u32) -> Result<String> {
        let index = usize::try_from(index)?
            .checked_sub(1)
            .context("zero PtgNameX index")?;
        let name = self
            .names
            .get(index)
            .context("UNKNOWN: PtgNameX index outside supporting book")?;
        let sheet = match name.scope {
            None if first == -2 && last == -2 => "",
            Some(scope) if first == last && usize::try_from(first).ok() == Some(scope) => {
                &self.sheets[scope]
            }
            _ => bail!("UNKNOWN: PtgNameX scope disagrees with ExternDocName"),
        };
        Ok(format!("[{}]{sheet}!{}", self.ordinal, name.name))
    }

    fn write_names(&self, xml: &mut String) {
        if self.names.is_empty() {
            return;
        }
        xml.push_str("<definedNames>");
        for name in &self.names {
            let sheet = &self.sheets[name.target_sheet];
            let scope = if self.ordinal == 1 {
                sheet.clone()
            } else {
                format!("[{}]{sheet}", self.ordinal)
            };
            // The reference drops the default quotes only for simple sheet names
            // activated by a consumer on this specific supporting book.
            let scope =
                if sheet.contains(' ') || !self.used_name_sheets.contains(&name.target_sheet) {
                    format!("'{scope}'")
                } else {
                    scope
                };
            let owner = name
                .scope
                .map_or_else(String::new, |index| format!(" sheetId=\"{index}\""));
            let refers_to = crate::escape_attr(&format!("{scope}!{}", name.geometry));
            xml.push_str(&format!(
                "<definedName name=\"{}\"{owner} refersTo=\"{refers_to}\"/>",
                crate::escape_attr(&name.name)
            ));
        }
        xml.push_str("</definedNames>");
    }

    fn write_cache(&self, xml: &mut String) -> Result<()> {
        let Some(last) = self.cache.last() else {
            return Ok(());
        };
        xml.push_str("<sheetDataSet>");
        for sheet in &self.cache {
            xml.push_str(&format!("<sheetData sheetId=\"{}\">", sheet.index));
            for row in &sheet.rows {
                row.write(xml)?;
            }
            xml.push_str("</sheetData>");
        }
        // Internal and leading gaps remain absent. The reference only emits
        // placeholders after the last sheet with an external cache table.
        for index in last.index + 1..self.sheets.len() {
            xml.push_str(&format!("<sheetData sheetId=\"{index}\"/>"));
        }
        xml.push_str("</sheetDataSet>");
        Ok(())
    }
}

impl ExternalBooks {
    pub fn read(stream: &[u8]) -> Result<Self> {
        let mut records = crate::biff_records::RecordCursor::new(stream);
        let first = records
            .next()
            .transpose()?
            .context("empty supporting-link stream")?;
        ensure!(
            first.id == 0x809 && first.data.len() >= 4 && first.data[..4] == [0, 6, 5, 0],
            "external books require BIFF8 globals"
        );
        let mut books = Vec::new();
        let mut source_index = 0;
        let mut external_collection = false;
        let mut pending_cache_rows = 0;
        let mut closed = false;
        let mut workbook_names = false;
        for record in records {
            let record = record?;
            let raw = record.data;
            if pending_cache_rows > 0 {
                ensure!(
                    record.id == 0x5a,
                    "XCT must be followed by its complete CRN collection"
                );
                let sheet = books
                    .last_mut()
                    .and_then(|b: &mut ExternalBook| b.cache.last_mut())
                    .context("CRN has no external cache sheet")?;
                let row = CachedRow::read(raw)?;
                ensure!(
                    sheet.rows.last().is_none_or(|prior| prior.row < row.row),
                    "UNKNOWN: duplicate or nonascending CRN rows"
                );
                sheet.rows.push(row);
                pending_cache_rows -= 1;
                continue;
            }
            workbook_names |= record.id == 0x18;
            if record.id == 0x1ae {
                ensure!(raw.len() >= 4, "truncated external SupBook");
                let index = source_index;
                source_index += 1;
                let cch = usize::from(word(raw, 2));
                if cch == 0x401 {
                    ensure!(raw.len() == 4, "malformed SELF SupBook");
                    external_collection = false;
                    continue; // SELF ctab is undefined, not a foreign-sheet count.
                }
                ensure!(
                    (1..=255).contains(&cch),
                    "UNKNOWN: non-simple/add-in supporting link"
                );
                let count = usize::from(word(raw, 0));
                ensure!(count > 0, "UNKNOWN: empty external sheet table");
                let mut at = 4;
                let raw_path = text(raw, &mut at, cch)?;
                let has_base_marker = raw_path.starts_with('\u{1}');
                let filename = raw_path
                    .strip_prefix('\u{1}')
                    .unwrap_or(&raw_path)
                    .to_owned();
                ensure!(
                    !filename.is_empty()
                        && filename
                            .chars()
                            .all(|c| c.is_ascii_alphanumeric() || matches!(c, '.' | '_' | '-')),
                    "UNKNOWN: external path grammar outside qualified simple filenames"
                );
                ensure!(
                    filename != "." && filename != "..",
                    "UNKNOWN: directory-only external target"
                );
                let mut sheets = Vec::with_capacity(count);
                for _ in 0..count {
                    ensure!(at + 2 <= raw.len(), "truncated external sheet name count");
                    let size = usize::from(word(raw, at));
                    at += 2;
                    ensure!(
                        (1..=31).contains(&size),
                        "UNKNOWN: external sheet-name length"
                    );
                    let name = text(raw, &mut at, size)?;
                    ensure!(
                        !name.chars().any(char::is_control) && !sheets.contains(&name),
                        "UNKNOWN: external sheet-name identity"
                    );
                    sheets.push(name);
                }
                ensure!(
                    at == raw.len(),
                    "UNKNOWN: trailing/continued external SupBook data"
                );
                books.push(ExternalBook {
                    source_index: index,
                    ordinal: books.len() + 1,
                    filename,
                    sheets,
                    has_base_marker,
                    names: Vec::new(),
                    used_name_sheets: BTreeSet::new(),
                    cache: Vec::new(),
                });
                external_collection = true;
            } else if external_collection && record.id == 0x59 {
                ensure!(
                    raw.len() == 4,
                    "UNKNOWN: XCT without an explicit sheet index"
                );
                let count = i16::from_le_bytes([raw[0], raw[1]]);
                ensure!(count > 0, "UNKNOWN: empty or invalid-link XCT cache");
                let index = usize::from(word(raw, 2));
                let book = books.last_mut().context("XCT has no external book")?;
                ensure!(
                    index < book.sheets.len(),
                    "XCT sheet index outside external book"
                );
                ensure!(
                    book.cache.last().is_none_or(|sheet| sheet.index < index),
                    "UNKNOWN: duplicate or nonascending XCT sheet index"
                );
                book.cache.push(CachedSheet {
                    index,
                    rows: Vec::new(),
                });
                pending_cache_rows = usize::try_from(count)?;
            } else if matches!(record.id, 0x59 | 0x5a) {
                bail!("UNKNOWN: external cache record outside its supporting-link collection");
            } else if external_collection && record.id == 0x23 {
                books
                    .last_mut()
                    .context("ExternName without a supporting book")?
                    .read_name(raw)?;
            } else if external_collection && record.id == 0x3c {
                bail!("UNKNOWN: continued supporting-link record");
            } else {
                external_collection = false;
            }
            if record.id == 10 {
                closed = true;
                break;
            }
        }
        ensure!(closed, "supporting-link globals lack EOF");
        if books.iter().any(|book| !book.names.is_empty()) {
            ensure!(
                books.len() <= 2 && books.iter().all(|book| book.cache.is_empty()),
                "UNKNOWN: external names with more than two books or with external sheet caches"
            );
        }
        ensure!(books.is_empty() || !workbook_names, "UNKNOWN: workbook defined names with external books require separate binding qualification");
        Ok(Self(books))
    }

    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }
    pub fn get(&self, source_index: usize) -> Option<&ExternalBook> {
        self.0.iter().find(|b| b.source_index == source_index)
    }
    pub fn note_name_sheet_use(
        &mut self,
        source_index: usize,
        first: i16,
        last: i16,
        token: u8,
    ) -> Result<()> {
        let Some(book) = self
            .0
            .iter_mut()
            .find(|book| book.source_index == source_index && !book.names.is_empty())
        else {
            return Ok(());
        };
        if token == 0x39 && first == -2 && last == -2 {
            return Ok(());
        }
        ensure!(
            matches!(token, 0x39 | 0x3a) && first >= 0 && first == last,
            "UNKNOWN: external-name book with non-single-sheet consumer"
        );
        book.used_name_sheets.insert(usize::try_from(first)?);
        Ok(())
    }
    pub fn source_indices(&self) -> BTreeSet<usize> {
        self.0.iter().map(|b| b.source_index).collect()
    }

    pub fn apply(&self, editor: &mut crate::XlsxEditor) -> Result<()> {
        if self.is_empty() {
            return Ok(());
        }
        ensure!(
            editor.workbook_part == "xl/workbook.xml",
            "UNKNOWN: conversion external-book package location"
        );
        ensure!(
            !editor
                .parts
                .iter()
                .any(|p| p.name.starts_with("xl/externalLinks/")),
            "external-book destination parts already exist"
        );
        let mut workbook = crate::part_text(&editor.parts, &editor.workbook_part)?;
        ensure!(
            !Document::parse(&workbook)?
                .descendants()
                .any(|n| n.has_tag_name("externalReferences")),
            "external references already exist"
        );
        let rel_part = crate::relationships_part_path(&editor.workbook_part);
        let rels = crate::part_text(&editor.parts, &rel_part)?;
        let types = crate::part_text(&editor.parts, "[Content_Types].xml")?;
        let doc = Document::parse(&rels)?;
        let mut ids = BTreeSet::new();
        for node in doc.root_element().children().filter(|n| n.is_element()) {
            ensure!(
                node.attribute("Type")
                    .is_none_or(|t| !t.ends_with("/externalLink")),
                "external relationship already exists"
            );
            let id = node.attribute("Id").context("relationship without Id")?;
            ensure!(ids.insert(id.to_owned()), "duplicate relationship Id");
        }
        let mut next_id = 1usize;
        ensure!(
            Document::parse(&workbook)?
                .root_element()
                .lookup_namespace_uri(None)
                == Some(S),
            "unexpected conversion workbook namespace"
        );
        ensure!(
            Document::parse(&workbook)?
                .root_element()
                .lookup_namespace_uri(Some("r"))
                == Some(R),
            "unexpected conversion relationship namespace"
        );
        ensure!(
            doc.root_element().lookup_namespace_uri(None) == Some(P),
            "unexpected package relationship namespace"
        );
        ensure!(
            Document::parse(&types)?
                .root_element()
                .lookup_namespace_uri(None)
                == Some("http://schemas.openxmlformats.org/package/2006/content-types"),
            "unexpected content types namespace"
        );
        let mut references = "<externalReferences>".to_owned();
        let mut new_relationships = String::new();
        let mut new_types = String::new();
        let mut new_parts = Vec::new();
        for book in &self.0 {
            while ids.contains(&format!("rId{next_id}")) {
                next_id += 1;
            }
            let id = format!("rId{next_id}");
            ids.insert(id.clone());
            next_id += 1;
            let filename = format!("externalLink{}.xml", book.ordinal);
            let part_name = format!("xl/externalLinks/{filename}");
            let path_part = format!("xl/externalLinks/_rels/{filename}.rels");
            references.push_str(&format!("<externalReference r:id=\"{id}\"/>"));
            new_relationships.push_str(&format!("<Relationship Id=\"{id}\" Type=\"{R}/externalLink\" Target=\"externalLinks/{filename}\"/>"));
            new_types.push_str(&format!("<Override PartName=\"/{part_name}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml\"/>"));
            let mut xml = format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><externalLink xmlns=\"{S}\"><externalBook xmlns:r=\"{R}\" r:id=\"rId1\"><sheetNames>");
            for sheet in &book.sheets {
                xml.push_str(&format!(
                    "<sheetName val=\"{}\"/>",
                    crate::escape_attr(sheet)
                ));
            }
            xml.push_str("</sheetNames>");
            book.write_names(&mut xml);
            book.write_cache(&mut xml)?;
            xml.push_str("</externalBook></externalLink>");
            let kind = if book.has_base_marker {
                format!("{R}/externalLinkPath")
            } else {
                MISSING.to_owned()
            };
            let path_xml = format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"{P}\"><Relationship Id=\"rId1\" Type=\"{kind}\" Target=\"{}\" TargetMode=\"External\"/></Relationships>", crate::escape_attr(&book.filename));
            for (name, text) in [(part_name, xml), (path_part, path_xml)] {
                Document::parse(&text).context("validate generated external-link XML")?;
                new_parts.push(crate::Part {
                    name,
                    bytes: text.into_bytes(),
                    compression: zip::CompressionMethod::Deflated,
                    is_dir: false,
                });
            }
        }
        references.push_str("</externalReferences>");
        // Workbook schema order is independent of foreign-book ordinal order.
        let document = Document::parse(&workbook)?;
        let root = document.root_element();
        let rank = crate::workbook_order()
            .iter()
            .position(|n| *n == "externalReferences")
            .context("externalReferences schema rank")?;
        let mut at = root.range().start + crate::closing_tag_start(&workbook, root)?;
        for node in root.children().filter(|n| n.is_element()) {
            if crate::workbook_order()
                .iter()
                .position(|n| *n == node.tag_name().name())
                .is_some_and(|n| n > rank)
            {
                at = node.range().start;
                break;
            }
        }
        workbook.insert_str(at, &references);
        let rels = append(&rels, &new_relationships)?;
        let types = append(&types, &new_types)?;
        Document::parse(&workbook)?;
        Document::parse(&rels)?;
        Document::parse(&types)?;
        // All validation precedes the in-memory editor transaction. No source
        // package or external target is written/opened during this mapping.
        editor.set_part_text(&editor.workbook_part.clone(), &workbook)?;
        editor.set_part_text(&rel_part, &rels)?;
        editor.set_part_text("[Content_Types].xml", &types)?;
        editor.parts.extend(new_parts);
        Ok(())
    }
}

fn append(xml: &str, markup: &str) -> Result<String> {
    let doc = Document::parse(xml)?;
    let at = doc.root_element().range().start + crate::closing_tag_start(xml, doc.root_element())?;
    let mut result = xml.to_owned();
    result.insert_str(at, markup);
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::ExternalBooks;
    fn workbook(book: &[u8], extra: Option<u16>) -> Vec<u8> {
        fn record(out: &mut Vec<u8>, id: u16, data: &[u8]) {
            out.extend_from_slice(&id.to_le_bytes());
            out.extend_from_slice(&(data.len() as u16).to_le_bytes());
            out.extend_from_slice(data);
        }
        let mut bytes = Vec::new();
        record(&mut bytes, 0x809, &[0, 6, 5, 0]);
        record(&mut bytes, 0x1ae, book);
        if let Some(id) = extra {
            record(&mut bytes, id, &[0, 0]);
        }
        record(&mut bytes, 10, &[]);
        bytes
    }
    #[test]
    fn rejects_unqualified_link_kinds_and_external_cache_collections() {
        assert!(ExternalBooks::read(&workbook(&[1, 0, 1, 58], None)).is_err());
        assert!(ExternalBooks::read(&workbook(&[1, 0, 1, 0, 0, 0], None)).is_err());
        let mut book = vec![1, 0, 5, 0, 0];
        book.extend_from_slice(b"a.xls");
        book.extend_from_slice(&[1, 0, 0, b'A']);
        for record in [0x18, 0x23, 0x59, 0x5a, 0x3c] {
            assert!(ExternalBooks::read(&workbook(&book, Some(record))).is_err());
        }
        assert!(ExternalBooks::read(&workbook(&book, None)).is_ok());
    }
}
