use crate::biff::{record, unicode, word};
use crate::biff_names::{error_literal, Names};
use crate::pivot_view::PivotView;
use anyhow::{bail, ensure, Context, Result};
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;
use std::io::{Read, Seek};

const CACHE_STORAGE: &str = "/_SX_DB_CUR";
const CACHE_STREAM_ID: u16 = 0x00d5;
const SOURCE_TYPE: u16 = 0x00e3;
const SOURCE_RANGE: u16 = 0x0051;
const SOURCE_NAME: u16 = 0x0052;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

#[derive(Default)]
pub(super) struct PivotParts {
    pub parts: BTreeMap<String, String>,
    pub sheet_relationships: BTreeMap<String, String>,
    pub content_types: String,
    pub workbook_relationships: String,
    workbook_items: String,
    custom_data_formats: BTreeMap<String, String>,
}

impl PivotParts {
    pub fn is_empty(&self) -> bool {
        self.parts.is_empty()
    }

    fn merge(&mut self, cache: Self) {
        self.parts.extend(cache.parts);
        self.custom_data_formats.extend(cache.custom_data_formats);
        for (path, relationships) in cache.sheet_relationships {
            self.sheet_relationships
                .entry(path)
                .or_default()
                .push_str(&relationships);
        }
        self.content_types.push_str(&cache.content_types);
        self.workbook_relationships
            .push_str(&cache.workbook_relationships);
        self.workbook_items.push_str(&cache.workbook_items);
    }

    fn add_cache(
        &mut self,
        cache: usize,
        data: ooxml::CacheParts,
        views: &[(usize, usize, &PivotView)],
    ) -> Result<()> {
        let number = cache + 1;
        let definition = format!("pivotCacheDefinition{number}.xml");
        let records = format!("pivotCacheRecords{number}.xml");
        let relationship = format!("rIdRustToolsPivotCache{number}");
        write!(
            self.workbook_items,
            "<pivotCache xmlns:r=\"{REL}\" cacheId=\"{cache}\" r:id=\"{relationship}\"/>"
        )?;
        write!(self.workbook_relationships, "<Relationship Id=\"{relationship}\" Type=\"{REL}/pivotCacheDefinition\" Target=\"pivotCache/{definition}\"/>")?;
        self.add_part(
            format!("xl/pivotCache/{definition}"),
            "pivotCacheDefinition",
            data.definition,
        )?;
        self.add_part(
            format!("xl/pivotCache/{records}"),
            "pivotCacheRecords",
            data.records,
        )?;
        let relation = format!(
            "<Relationship Id=\"rId1\" Type=\"{REL}/pivotCacheRecords\" Target=\"{records}\"/>"
        );
        self.parts.insert(
            format!("xl/pivotCache/_rels/{definition}.rels"),
            crate::hyperlinks::insert_relationships(String::new(), &relation)?,
        );

        for &(sheet, table, view) in views {
            ensure!(
                view.field_count == data.shared_counts.len()
                    && view.shared_indexes.iter().all(|&(field, index)| data
                        .shared_counts
                        .get(field)
                        .is_some_and(|count| usize::from(index) < *count)),
                "PivotTable view does not match its cache fields or indexes"
            );
            let mut effective_names = BTreeSet::new();
            ensure!(
                view.field_captions.len() == data.field_names.len()
                    && view
                        .field_captions
                        .iter()
                        .zip(&data.field_names)
                        .all(|(caption, name)| {
                            effective_names
                                .insert(caption.as_deref().unwrap_or(name).to_uppercase())
                        }),
                "duplicate PivotTable field caption after binding cache names"
            );
            let name = format!("pivotTable{table}.xml");
            let part = format!("xl/pivotTables/{name}");
            if let Some(code) = &view.custom_data_format {
                self.custom_data_formats.insert(part.clone(), code.clone());
            }
            self.add_part(part, "pivotTable", view.xml.clone())?;
            let relation = format!("<Relationship Id=\"rId1\" Type=\"{REL}/pivotCacheDefinition\" Target=\"../pivotCache/{definition}\"/>");
            self.parts.insert(
                format!("xl/pivotTables/_rels/{name}.rels"),
                crate::hyperlinks::insert_relationships(String::new(), &relation)?,
            );
            let relationships = self
                .sheet_relationships
                .entry(format!("xl/worksheets/_rels/sheet{sheet}.xml.rels"))
                .or_default();
            write!(relationships, "<Relationship Id=\"rIdRustToolsPivotTable{table}\" Type=\"{REL}/pivotTable\" Target=\"../pivotTables/{name}\"/>")?;
        }
        Ok(())
    }

    fn add_part(&mut self, path: String, kind: &str, content: String) -> Result<()> {
        write!(self.content_types, "<Override PartName=\"/{path}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.{kind}+xml\"/>")?;
        roxmltree::Document::parse(&content).context("validate generated PivotTable XML")?;
        ensure!(
            self.parts.insert(path, content).is_none(),
            "duplicate generated PivotTable package part"
        );
        Ok(())
    }

    pub fn has_custom_data_formats(&self) -> bool {
        !self.custom_data_formats.is_empty()
    }

    pub fn bind_data_formats(&mut self, styles: &mut String) -> Result<()> {
        use crate::package::SHEET_NS;
        use roxmltree::Document;

        let root = Document::parse(styles)?;
        let root = root.root_element();
        ensure!(
            root.has_tag_name((SHEET_NS, "styleSheet")),
            "invalid styles part"
        );
        let mut lists = root
            .children()
            .filter(|node| node.has_tag_name((SHEET_NS, "numFmts")));
        let list = lists.next();
        ensure!(
            lists.next().is_none(),
            "multiple generated number format lists"
        );
        let mut definitions = String::new();
        let mut used_ids = BTreeSet::new();
        let mut codes = BTreeMap::new();
        for number_format in list
            .into_iter()
            .flat_map(|node| node.children().filter(|item| item.is_element()))
        {
            ensure!(
                number_format.has_tag_name((SHEET_NS, "numFmt")),
                "unexpected number format element"
            );
            let id = number_format
                .attribute("numFmtId")
                .context("missing number format ID")?
                .parse::<u32>()?;
            let code = number_format
                .attribute("formatCode")
                .context("missing number format code")?;
            ensure!(
                used_ids.insert(id),
                "duplicate generated number format ID {id}"
            );
            if id >= 164 {
                codes.entry(code.to_owned()).or_insert(id);
            }
            definitions.push_str(&styles[number_format.range()]);
        }
        let original_count = used_ids.len();
        let mut next = 164u32;
        for (part, code) in &self.custom_data_formats {
            // Compare the serialized Excel string semantics after XML entity
            // decoding. Literal _xHHHH_ tokens have already been escaped in
            // a correctly written formatCode.
            let escaped = ooxml::attribute(code)?;
            let lookup = format!("<numFmt formatCode=\"{escaped}\"/>");
            let code_node = Document::parse(&lookup)?;
            let encoded = code_node
                .root_element()
                .attribute("formatCode")
                .context("missing serialized PivotTable format code")?;
            let id = if let Some(&existing) = codes.get(encoded) {
                existing
            } else {
                while !used_ids.insert(next) {
                    next = next.checked_add(1).context("number format IDs exhausted")?;
                }
                codes.insert(encoded.to_owned(), next);
                write!(
                    definitions,
                    "<numFmt numFmtId=\"{next}\" formatCode=\"{escaped}\"/>"
                )?;
                next
            };
            let table = self
                .parts
                .get_mut(part)
                .context("missing PivotTable part to bind number format")?;
            let document = Document::parse(table)?;
            let mut fields = document
                .descendants()
                .filter(|node| node.has_tag_name((SHEET_NS, "dataField")));
            let field = fields.next().context("missing PivotTable data field")?;
            ensure!(
                fields.next().is_none() && field.attribute("numFmtId").is_none(),
                "ambiguous PivotTable data field number format"
            );
            let at = field.range().start + "<dataField".len();
            table.insert_str(at, &format!(" numFmtId=\"{id}\""));
        }
        if used_ids.len() != original_count {
            let span = match list {
                Some(list) => list.range(),
                None => {
                    let at = root
                        .first_element_child()
                        .context("missing number format insertion point")?
                        .range()
                        .start;
                    at..at
                }
            };
            styles.replace_range(
                span,
                &format!(
                    "<numFmts count=\"{}\">{definitions}</numFmts>",
                    used_ids.len()
                ),
            );
        }
        Ok(())
    }

    pub fn insert_workbook(&self, xml: &mut String) -> Result<()> {
        use crate::package::SHEET_NS;
        let parse = roxmltree::Document::parse(xml)?;
        let root = parse.root_element();
        ensure!(
            !root
                .children()
                .any(|node| node.has_tag_name((SHEET_NS, "pivotCaches"))),
            "generated workbook already contains pivot caches"
        );
        let after = [
            "smartTagPr",
            "smartTagTypes",
            "webPublishing",
            "fileRecoveryPr",
            "webPublishObjects",
            "extLst",
        ];
        let index = root
            .children()
            .find(|node| {
                node.tag_name().namespace() == Some(SHEET_NS)
                    && after.contains(&node.tag_name().name())
            })
            .map(|node| node.range().start)
            .or_else(|| xml.rfind("</workbook>"))
            .context("missing workbook element after pivot caches")?;
        xml.insert_str(
            index,
            &format!("<pivotCaches>{}</pivotCaches>", self.workbook_items),
        );
        Ok(())
    }
}

#[derive(Debug, PartialEq)]
enum Value {
    Blank,
    Number(f64),
    Boolean(bool),
    Error(&'static str),
    Text(String),
    Date([u16; 6]),
    Index(usize),
}

struct Field {
    name: String,
    shared: Option<Vec<Value>>,
    index_width: usize,
}

struct SourceRange {
    sheet: String,
    first: (u16, u8),
    last: (u16, u8),
    name: Option<(String, bool)>, // Defined name and whether it is sheet-scoped.
}

impl SourceRange {
    fn columns(&self) -> usize {
        usize::from(self.last.1 - self.first.1) + 1
    }
}

/// Validates saved, simple worksheet caches before reporting the current view
/// limitation. Cache IDs come from the workbook globals, never from directory order.
#[cfg(test)]
fn validate_caches<F: Read + Seek>(
    container: &mut cfb::CompoundFile<F>,
    globals: &[(u16, &[u8])],
    sheet_names: &[&str],
    names: &Names,
) -> Result<bool> {
    read_files(
        container,
        globals,
        sheet_names,
        names,
        None,
        |_, id, source, bytes| read_cache(bytes, id, source, |_, _| Ok(()), |_, _, _| ()),
    )
}

pub(super) fn build_parts<F: Read + Seek>(
    container: &mut cfb::CompoundFile<F>,
    globals: &[(u16, &[u8])],
    sheet_names: &[&str],
    defined_names: &Names,
    sheets: &[crate::biff::Sheet],
    omitted: &mut Vec<String>,
) -> PivotParts {
    let mut output = PivotParts::default();
    let mut table_count = 0;
    let mut unbound = std::collections::BTreeMap::<_, Vec<_>>::new();
    let mut names = BTreeSet::new();
    for (sheet, data) in sheets.iter().enumerate() {
        for view in &data.layout.pivot_views {
            if !names.insert(view.name.to_uppercase()) {
                omitted.push(format!(
                    "工作表「{}」的透视表「{}」未迁移：工作簿内名称重复",
                    data.name, view.name
                ));
                continue;
            }
            table_count += 1;
            unbound
                .entry(view.cache_index)
                .or_default()
                .push((sheet + 1, table_count, view));
        }
    }
    let result = read_files(
        container,
        globals,
        sheet_names,
        defined_names,
        Some(&mut |error| omitted.push(format!("透视表缓存未迁移：{error:#}"))),
        |cache, id, source, bytes| {
            let views = unbound
                .remove(&cache)
                .context("UNSUPPORTED: PivotCache without a supported view")?;
            let cache_parts = ooxml::CacheParts::read(bytes, id, source)?;
            let mut staged = PivotParts::default();
            staged.add_cache(cache, cache_parts, &views)?;
            output.merge(staged);
            Ok(())
        },
    );
    if let Err(error) = result {
        omitted.push(format!("透视表缓存读取中断：{error:#}"));
    }
    for (cache, views) in unbound {
        for (sheet, _, view) in views {
            omitted.push(format!(
                "工作表「{}」的透视表「{}」未迁移：缓存索引 {cache} 不可用",
                sheets[sheet - 1].name,
                view.name
            ));
        }
    }
    output
}

fn read_files<F: Read + Seek>(
    container: &mut cfb::CompoundFile<F>,
    globals: &[(u16, &[u8])],
    sheet_names: &[&str],
    names: &Names,
    mut report: Option<&mut dyn FnMut(anyhow::Error)>,
    mut visit: impl FnMut(usize, u16, &SourceRange, &[u8]) -> Result<()>,
) -> Result<bool> {
    let stream_records = globals
        .iter()
        .enumerate()
        .filter(|(_, (kind, _))| *kind == CACHE_STREAM_ID);
    let mut counts = BTreeMap::<_, usize>::new();
    for (_, &(_, data)) in stream_records.clone() {
        if data.len() == 2 {
            *counts.entry(word(data)).or_default() += 1;
        }
    }
    let mut found = false;
    for (cache, (index, &(_, data))) in stream_records.enumerate() {
        found = true;
        let result = (|| -> Result<()> {
            ensure!(data.len() == 2, "invalid BIFF PivotCache stream ID");
            let id = word(data);
            ensure!(
                counts.get(&id) == Some(&1),
                "duplicate PivotCache stream ID {id:04X}"
            );
            ensure!(
                globals
                    .get(index + 1)
                    .is_some_and(|&(kind, data)| kind == SOURCE_TYPE && data == [1, 0]),
                "UNSUPPORTED: PivotCache with a source other than a worksheet range"
            );
            let &(kind, source) = globals
                .get(index + 2)
                .context("UNSUPPORTED: PivotCache requires a local rectangular range")?;
            let source = match kind {
                SOURCE_RANGE => source_range(source, sheet_names)?,
                SOURCE_NAME => named_source(source, sheet_names, names)?,
                _ => bail!("UNSUPPORTED: PivotCache requires a local rectangular range"),
            };
            let path = format!("{CACHE_STORAGE}/{id:04X}");
            let mut stream = container
                .open_stream(path)
                .context("missing BIFF PivotCache stream")?;
            // The current reader only accepts a cache from one BIFF8 sheet.
            const MAX_BYTES: u64 = 128 * 1024 * 1024;
            let mut bytes = Vec::new();
            (&mut stream).take(MAX_BYTES + 1).read_to_end(&mut bytes)?;
            ensure!(
                bytes.len() as u64 <= MAX_BYTES,
                "UNSUPPORTED: oversized BIFF PivotCache"
            );
            visit(cache, id, &source, &bytes)
                .with_context(|| format!("BIFF PivotCache {id:04X}, worksheet {}", source.sheet))
        })();
        if let Err(error) = result {
            match report.as_deref_mut() {
                Some(report) => report(error.context(format!("BIFF 缓存索引 {cache}"))),
                None => return Err(error),
            }
        }
    }
    Ok(found)
}

fn source_range(raw: &[u8], sheet_names: &[&str]) -> Result<SourceRange> {
    ensure!(raw.len() >= 11, "short PivotCache DConRef");
    let sheet = sheet_names[local_sheet(&raw[6..], sheet_names)?];
    let first = (word(raw), raw[4]);
    let last = (word(&raw[2..]), raw[5]);
    ensure!(
        first.0 <= last.0 && first.1 <= last.1,
        "reversed PivotCache source range"
    );
    Ok(SourceRange {
        sheet: sheet.to_owned(),
        first,
        last,
        name: None,
    })
}

fn named_source(raw: &[u8], sheet_names: &[&str], names: &Names) -> Result<SourceRange> {
    ensure!(raw.len() >= 6, "short PivotCache DConName");
    let count = usize::from(word(raw));
    let encoding = raw[2];
    ensure!(
        (1..=255).contains(&count) && encoding <= 1,
        "invalid PivotCache defined name encoding"
    );
    let end = 3 + count * (1 + usize::from(encoding));
    let label = unicode(
        raw.get(3..end)
            .context("truncated PivotCache defined name")?,
        count,
        encoding,
    )?;
    let file = &raw[end..];
    let scope = if file == [0, 0] {
        None
    } else {
        Some(local_sheet(file, sheet_names)?)
    };
    let (canonical_name, sheet, [top, bottom, left, right]) =
        names.pivot_area(&label, scope, sheet_names)?;
    Ok(SourceRange {
        sheet: sheet_names[sheet].to_owned(),
        first: (top, u8::try_from(left)?),
        last: (bottom, u8::try_from(right)?),
        name: Some((canonical_name.to_owned(), scope.is_some())),
    })
}

fn local_sheet(raw: &[u8], sheet_names: &[&str]) -> Result<usize> {
    ensure!(raw.len() >= 3, "truncated PivotCache source file");
    let count = usize::from(word(raw));
    let encoding = raw[2];
    ensure!(
        encoding <= 1 && count >= 2,
        "invalid PivotCache source name encoding"
    );
    let offset = 3 + count * (1 + usize::from(encoding));
    let data = raw
        .get(3..offset)
        .context("truncated PivotCache source name")?;
    let sheet = unicode(data, count, encoding)?;
    let sheet = sheet
        .strip_prefix('\u{2}')
        .context("UNSUPPORTED: PivotCache refers to an external workbook")?;
    let unused_bytes = raw.len().saturating_sub(offset);
    ensure!(
        unused_bytes == 0 || unused_bytes == 1 + usize::from(encoding),
        "invalid PivotCache local source record length"
    );
    sheet_names
        .iter()
        .position(|name| *name == sheet)
        .context("PivotCache range refers to a missing worksheet")
}

/// Decode cache fields and each saved row in source field order. The visitor
/// borrows one reusable row and the shared items, avoiding two full cache copies.
fn read_cache<T>(
    mut bytes: &[u8],
    id: u16,
    source: &SourceRange,
    mut visit_row: impl FnMut(&[Field], &[Value]) -> Result<()>,
    finish: impl FnOnce(Vec<Field>, usize, u16) -> T,
) -> Result<T> {
    let header = expected(&mut bytes, 0x00c6)?; // SXDB
    ensure!(
        header.len() >= 20 && word(&header[4..]) == id,
        "invalid SXDB header or stream ID"
    );
    let row_count = usize::try_from(u32::from_le_bytes(header[..4].try_into()?))?;
    let flags = word(&header[6..]);
    let columns = usize::from(word(&header[10..]));
    ensure!(
        flags & 3 == 1 && word(&header[16..]) == 1,
        "UNSUPPORTED: PivotCache is unsaved, invalid or not a worksheet range"
    );
    ensure!(
        row_count <= 65_535 && (1..=256).contains(&columns),
        "invalid BIFF worksheet cache size"
    );
    ensure!(
        columns == usize::from(word(&header[12..])),
        "UNSUPPORTED: PivotCache includes fields outside its worksheet source"
    );
    ensure!(
        columns == source.columns(),
        "PivotCache field count does not match DConRef width"
    );
    let refresh = expected(&mut bytes, 0x0122)?; // SXDBEx
    ensure!(
        refresh.len() == 12 && refresh[8..] == [0; 4],
        "UNSUPPORTED: cache formulas or malformed SXDBEx"
    );

    let mut fields = Vec::with_capacity(columns);
    let mut names = BTreeSet::new();
    for _ in 0..columns {
        let descriptor = expected(&mut bytes, 0x00c7)?; // SXFDB
        ensure!(descriptor.len() >= 17, "short PivotCache field descriptor");
        let field_flags = word(descriptor);
        ensure!(
            field_flags & 0xe018 == 0 && descriptor[8..12] == [0; 4],
            "UNSUPPORTED: grouped, calculated or server-backed PivotCache field"
        );
        let name = text(&descriptor[14..])?;
        ensure!(
            !name.is_empty() && name.encode_utf16().count() <= 255,
            "empty, oversized or duplicate PivotCache field name"
        );
        let count = usize::from(word(&descriptor[12..]));
        let indexed = field_flags & 1 != 0;
        let wide = field_flags & 0x0200 != 0;
        ensure!(
            (indexed || count == 0) && wide == (count > 255),
            "invalid PivotCache shared item flags"
        );
        let kind = expected(&mut bytes, 0x01bb)?;
        ensure!(kind.len() == 2, "invalid SXFDBType length");
        let shared = if indexed {
            let values = (0..count)
                .map(|_| value(&mut bytes))
                .collect::<Result<Vec<_>>>()?;
            Some(values)
        } else {
            None
        };
        fields.push(Field {
            name,
            shared,
            index_width: if wide { 2 } else { 1 },
        });
    }
    for field in &fields {
        ensure!(
            names.insert(field.name.to_uppercase()),
            "duplicate PivotCache field name"
        );
    }

    let has_indexes = fields.iter().any(|field| field.shared.is_some());
    let mut row = Vec::with_capacity(columns);
    for _ in 0..row_count {
        let mut indexes = if has_indexes {
            expected(&mut bytes, 0x00c8)?
        } else {
            &[]
        };
        row.clear();
        for field in &fields {
            if let Some(items) = &field.shared {
                let (index, tail) = indexes
                    .split_at_checked(field.index_width)
                    .context("short PivotCache shared row indexes")?;
                indexes = tail;
                let index = if index.len() == 1 {
                    usize::from(index[0])
                } else {
                    usize::from(word(index))
                };
                ensure!(
                    index < items.len(),
                    "PivotCache shared item index out of range"
                );
                row.push(Value::Index(index));
            } else {
                row.push(value(&mut bytes)?);
            }
        }
        ensure!(indexes.is_empty(), "extra PivotCache shared row indexes");
        visit_row(&fields, &row)?;
    }
    ensure!(
        expected(&mut bytes, 0x000a)?.is_empty() && bytes.is_empty(),
        "bad PivotCache stream terminator"
    );
    Ok(finish(fields, row_count, flags))
}

fn expected<'a>(bytes: &mut &'a [u8], expected: u16) -> Result<&'a [u8]> {
    let (kind, value) = record(bytes)?;
    ensure!(
        kind == expected,
        "expected PivotCache record {expected:#06x}, found {kind:#06x}"
    );
    Ok(value)
}

fn text(data: &[u8]) -> Result<String> {
    ensure!(
        data.len() >= 3 && data[2] <= 1,
        "UNSUPPORTED: PivotCache string encoding"
    );
    let count = usize::from(word(data));
    ensure!(
        data.len() == 3 + count * (1 + usize::from(data[2])),
        "invalid PivotCache string length"
    );
    unicode(&data[3..], count, data[2])
}

fn value(bytes: &mut &[u8]) -> Result<Value> {
    let (kind, raw) = record(bytes)?;
    Ok(match (kind, raw) {
        (0x00cf, []) => Value::Blank,
        (0x00c9, [_, _, _, _, _, _, _, _]) => {
            let number = f64::from_le_bytes(raw.try_into()?);
            ensure!(number.is_finite(), "non-finite BIFF PivotCache value");
            Value::Number(number)
        }
        (0x00ca, [flag @ (0 | 1), 0]) => Value::Boolean(*flag != 0),
        (0x00cb, [error, 0]) => Value::Error(error_literal(*error)?),
        (0x00cd, _) => Value::Text(text(raw)?),
        (0x00ce, [_, _, _, _, day, hour, minute, second]) => {
            let year = word(raw);
            let month = word(&raw[2..]);
            let leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
            let days = match month {
                1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
                4 | 6 | 9 | 11 => 30,
                2 => 28 + u8::from(leap),
                _ => 0,
            };
            ensure!(
                (1900..=9999).contains(&year)
                    && (1..=days).contains(day)
                    && *hour < 24
                    && *minute < 60
                    && *second < 60,
                "UNSUPPORTED: invalid or time-only BIFF PivotCache date"
            );
            Value::Date([
                year,
                month,
                u16::from(*day),
                u16::from(*hour),
                u16::from(*minute),
                u16::from(*second),
            ])
        }
        _ => bail!("UNSUPPORTED: PivotCache item record {kind:#06x}"),
    })
}

mod ooxml {
    use super::*;
    use crate::package::{escape_text, SHEET_NS};
    use rust_xlsxwriter::utility::row_col_to_cell;
    use std::fmt::Write;

    const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    pub(super) struct CacheParts {
        pub definition: String,
        pub records: String,
        pub shared_counts: Vec<usize>,
        pub field_names: Vec<String>,
    }

    impl CacheParts {
        pub(super) fn read(bytes: &[u8], id: u16, source: &SourceRange) -> Result<Self> {
            let mut records = String::new();
            let mut types = vec![Types::default(); source.columns()];
            let (fields, count, flags) = read_cache(
                bytes,
                id,
                source,
                |_, row| {
                    records.push_str("<r>");
                    for (value, field_types) in row.iter().zip(&mut types) {
                        field_types.include(value);
                        write_value(&mut records, value)?;
                    }
                    records.push_str("</r>");
                    Ok(())
                },
                |fields, count, flags| (fields, count, flags),
            )?;
            let records = format!("<pivotCacheRecords xmlns=\"{SHEET_NS}\" count=\"{count}\">{records}</pivotCacheRecords>");

            let locator = match &source.name {
                Some((name, false)) => format!("name=\"{}\"", attribute(name)?),
                Some((name, true)) => format!(
                    "name=\"{}\" sheet=\"{}\"",
                    attribute(name)?,
                    attribute(&source.sheet)?
                ),
                None => {
                    let first =
                        row_col_to_cell(u32::from(source.first.0), u16::from(source.first.1));
                    let last = row_col_to_cell(u32::from(source.last.0), u16::from(source.last.1));
                    format!(
                        "ref=\"{first}:{last}\" sheet=\"{}\"",
                        attribute(&source.sheet)?
                    )
                }
            };
            let mut definition = format!(
                "<pivotCacheDefinition xmlns=\"{SHEET_NS}\" xmlns:r=\"{REL_NS}\" r:id=\"rId1\" saveData=\"1\" recordCount=\"{count}\" refreshOnLoad=\"{}\" enableRefresh=\"{}\"><cacheSource type=\"worksheet\"><worksheetSource {locator}/></cacheSource><cacheFields count=\"{}\">",
                u8::from(flags & 4 != 0), u8::from(flags & 0x20 != 0), fields.len()
            );
            for (field, mut field_types) in fields.iter().zip(types) {
                let items = field.shared.as_deref().unwrap_or_default();
                for value in items {
                    field_types.include(value);
                }
                write!(
                    definition,
                    "<cacheField name=\"{}\"><sharedItems count=\"{}\"",
                    attribute(&field.name)?,
                    items.len()
                )?;
                field_types.write(&mut definition)?;
                definition.push('>');
                for value in items {
                    write_value(&mut definition, value)?;
                }
                definition.push_str("</sharedItems></cacheField>");
            }
            definition.push_str("</cacheFields></pivotCacheDefinition>");
            Ok(Self {
                definition,
                records,
                shared_counts: fields
                    .iter()
                    .map(|field| field.shared.as_ref().map_or(0, Vec::len))
                    .collect(),
                field_names: fields.into_iter().map(|field| field.name).collect(),
            })
        }
    }

    #[derive(Clone, Default)]
    struct Types {
        mask: u8,
        blank: bool,
        fraction: bool,
        long_text: bool,
    }

    impl Types {
        fn include(&mut self, value: &Value) {
            match value {
                Value::Index(_) => (),
                Value::Blank => self.blank = true,
                Value::Text(text) => {
                    self.mask |= 1;
                    self.long_text |= text.encode_utf16().count() > 255;
                }
                Value::Number(number) => {
                    self.mask |= 2;
                    self.fraction |= number.fract() != 0.0;
                }
                Value::Date(_) => self.mask |= 4,
                Value::Boolean(_) => self.mask |= 8,
                Value::Error(_) => self.mask |= 16,
            }
        }

        fn write(&self, xml: &mut String) -> Result<()> {
            for (key, value) in [
                ("containsBlank", self.blank),
                ("containsDate", self.mask & 4 != 0),
                ("containsNumber", self.mask & 2 != 0),
                ("containsInteger", self.mask == 2 && !self.fraction),
                ("containsMixedTypes", self.mask.count_ones() > 1),
                ("containsNonDate", self.mask & !4 != 0 || self.blank),
                ("containsSemiMixedTypes", self.mask & 1 != 0),
                ("containsString", self.mask & 1 != 0),
                ("longText", self.long_text),
            ] {
                write!(xml, " {key}=\"{}\"", u8::from(value))?;
            }
            Ok(())
        }
    }

    pub(super) fn attribute(text: &str) -> Result<String> {
        Ok(escape_text(text)?
            .replace('"', "&quot;")
            .replace('\t', "&#9;")
            .replace('\r', "&#13;")
            .replace('\n', "&#10;"))
    }

    fn write_value(xml: &mut String, value: &Value) -> Result<()> {
        match value {
            Value::Blank => xml.push_str("<m/>"),
            Value::Number(value) => write!(xml, "<n v=\"{value}\"/>")?,
            Value::Boolean(value) => write!(xml, "<b v=\"{}\"/>", u8::from(*value))?,
            Value::Error(value) => write!(xml, "<e v=\"{value}\"/>")?,
            Value::Text(value) => write!(xml, "<s v=\"{}\"/>", attribute(value)?)?,
            Value::Date([year, month, day, hour, minute, second]) => write!(
                xml,
                "<d v=\"{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}\"/>"
            )?,
            Value::Index(value) => write!(xml, "<x v=\"{value}\"/>")?,
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::biff::write_record;
    use std::io::{Cursor, Write};

    #[test]
    fn pivot_number_formats_reuse_formats_and_leave_cell_ids_unchanged() -> Result<()> {
        use crate::package::SHEET_NS;
        use roxmltree::Document;

        let mut styles = format!(
            r#"<styleSheet xmlns="{SHEET_NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts><fonts count="0"/><cellXfs count="1"><xf numFmtId="164"/></cellXfs></styleSheet>"#
        );
        let mut pivots = PivotParts::default();
        let special = r#"0.000 "元 & 件""#;
        for (part, code) in [("a", "0.000"), ("b", special), ("c", special)] {
            pivots.custom_data_formats.insert(part.into(), code.into());
            pivots.parts.insert(
                part.into(),
                format!(
                    r#"<pivotTableDefinition xmlns="{SHEET_NS}"><dataFields count="1"><dataField fld="0"/></dataFields></pivotTableDefinition>"#
                ),
            );
        }
        pivots.bind_data_formats(&mut styles)?;
        let parsed = Document::parse(&styles)?;
        let list = parsed.root_element().first_element_child().unwrap();
        assert_eq!(list.tag_name().name(), "numFmts");
        assert_eq!(list.attribute("count"), Some("2"));
        let formats = list
            .children()
            .filter(|node| node.is_element())
            .map(|node| {
                (
                    node.attribute("numFmtId").unwrap(),
                    node.attribute("formatCode").unwrap(),
                )
            })
            .collect::<Vec<_>>();
        assert_eq!(formats, [("164", "0.000"), ("165", special)]);
        let xf = parsed
            .descendants()
            .find(|node| node.has_tag_name((SHEET_NS, "xf")))
            .unwrap();
        assert_eq!(xf.attribute("numFmtId"), Some("164"));
        for (part, id) in [("a", "164"), ("b", "165"), ("c", "165")] {
            let parsed = Document::parse(&pivots.parts[part])?;
            let field = parsed
                .descendants()
                .find(|node| node.has_tag_name((SHEET_NS, "dataField")))
                .unwrap();
            assert_eq!(field.attribute("numFmtId"), Some(id));
        }
        Ok(())
    }

    fn field(name: &str, count: u16, bytes: &mut Vec<u8>) -> Result<()> {
        let name_bytes = name.as_bytes();
        let mut descriptor = vec![0; 14];
        let flags: u16 = u16::from(count != 0) | (u16::from(count > 255) << 9);
        descriptor[..2].copy_from_slice(&flags.to_le_bytes());
        descriptor[12..14].copy_from_slice(&count.to_le_bytes());
        descriptor.extend_from_slice(&u16::try_from(name_bytes.len())?.to_le_bytes());
        descriptor.push(0);
        descriptor.extend_from_slice(name_bytes);
        write_record(bytes, 0x00c7, &descriptor)?;
        write_record(bytes, 0x01bb, &[0; 2])?;
        Ok(())
    }

    #[test]
    fn worksheet_cache_reads_shared_indices_and_direct_typed_values() -> Result<()> {
        let mut stream = Vec::new();
        let mut header = [0; 20];
        header[0] = 2;
        header[4] = 9;
        header[6] = 0x25;
        header[10] = 4;
        header[12] = 4;
        header[16] = 1;
        header[18..20].fill(255);
        write_record(&mut stream, 0x00c6, &header)?;
        write_record(&mut stream, 0x0122, &[0; 12])?;
        field("Code", 3, &mut stream)?;
        write_record(&mut stream, 0x00cd, b"\x03\0\x00001")?;
        write_record(&mut stream, 0x00cf, &[])?;
        write_record(&mut stream, 0x00cd, &[0; 3])?;
        field("Direct", 0, &mut stream)?;
        field("Wide", 257, &mut stream)?;
        for i in 0..257 {
            write_record(&mut stream, 0x00c9, &f64::from(i).to_le_bytes())?;
        }
        field("Time", 0, &mut stream)?;

        for (indexes, typed, tail) in [
            (
                [0, 0, 1],
                (0x00ca, [1, 0]),
                Some([0xe8, 7, 2, 0, 29, 12, 30, 0]),
            ),
            ([1, 0, 0], (0x00cb, [7, 0]), None),
        ] {
            write_record(&mut stream, 0x00c8, &indexes)?;
            write_record(&mut stream, typed.0, &typed.1)?;
            if let Some(raw) = tail {
                write_record(&mut stream, 0x00ce, &raw)?;
            } else {
                write_record(&mut stream, 0x00cf, &[])?;
            }
        }
        write_record(&mut stream, 0x000a, &[])?;

        let expected = [
            [
                Value::Index(0),
                Value::Boolean(true),
                Value::Index(256),
                Value::Date([2024, 2, 29, 12, 30, 0]),
            ],
            [
                Value::Index(1),
                Value::Error("#DIV/0!"),
                Value::Index(0),
                Value::Blank,
            ],
        ];
        let source = b"\0\0\x02\0\x02\x05\x05\0\0\x02Data\0";
        let range = source_range(source, &["Data"])?;
        // Excel can omit the optional one-byte local-reference padding even
        // though other writers include it. Both encodings describe the same
        // local worksheet range; extra trailing bytes remain invalid.
        let without_padding = &source[..source.len() - 1];
        let unpadded_range = source_range(without_padding, &["Data"])?;
        assert_eq!(unpadded_range.sheet, range.sheet);
        assert_eq!(unpadded_range.first, range.first);
        assert_eq!(unpadded_range.last, range.last);
        let mut extra_padding = source.to_vec();
        extra_padding.push(0);
        assert!(source_range(&extra_padding, &["Data"])
            .err()
            .context("unexpected extra local source bytes were accepted")?
            .to_string()
            .contains("record length"));
        let mut seen = 0;
        read_cache(
            &stream,
            9,
            &range,
            |fields, row| {
                assert_eq!(row, &expected[seen]);
                assert_eq!(
                    fields[0].shared.as_deref(),
                    Some(
                        [
                            Value::Text("001".into()),
                            Value::Blank,
                            Value::Text(String::new())
                        ]
                        .as_slice()
                    )
                );
                assert_eq!(
                    fields[2].shared.as_ref().unwrap().last(),
                    Some(&Value::Number(256.0))
                );
                seen += 1;
                Ok(())
            },
            |_, _, _| (),
        )?;
        assert_eq!(seen, expected.len());
        let output = ooxml::CacheParts::read(&stream, 9, &range)?;
        check_xml_parts(&output)?;
        let mut container =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        container.create_storage(CACHE_STORAGE)?;
        container
            .create_stream("/_SX_DB_CUR/0009")?
            .write_all(&stream)?;
        let globals: &[(u16, &[u8])] = &[
            (CACHE_STREAM_ID, &[9, 0]),
            (SOURCE_TYPE, &[1, 0]),
            (SOURCE_RANGE, source),
        ];
        let no_names = Names::default();
        assert!(validate_caches(
            &mut container,
            globals,
            &["Data"],
            &no_names
        )?);
        let mut independent = vec![(CACHE_STREAM_ID, &[1, 0][..]), (SOURCE_TYPE, &[2, 0][..])];
        independent.extend_from_slice(globals);
        let mut warnings = Vec::new();
        let mut saved = Vec::new();
        assert!(read_files(
            &mut container,
            &independent,
            &["Data"],
            &no_names,
            Some(&mut |error| warnings.push(format!("{error:#}"))),
            |index, id, source, bytes| {
                let staged = ooxml::CacheParts::read(bytes, id, source)?;
                assert_eq!(staged.records, output.records);
                saved.push((index, id));
                Ok(())
            },
        )?);
        assert_eq!(saved, [(1, 9)]);
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].contains("BIFF 缓存索引 0"));
        assert!(
            validate_caches(&mut container, globals, &["Other"], &no_names)
                .unwrap_err()
                .to_string()
                .contains("missing worksheet")
        );
        let mut wrong_stream = globals.to_vec();
        wrong_stream[0].1 = &[1, 0];
        assert!(validate_caches(&mut container, &wrong_stream, &["Data"], &no_names).is_err());
        let mut external = *source;
        external[9] = 1;
        assert!(source_range(&external, &["Data"])
            .err()
            .expect("external range must fail")
            .to_string()
            .contains("external workbook"));
        assert!(!validate_caches(&mut container, &[], &[], &no_names)?);
        check_named_sources(&mut container, globals, &output.records)?;
        assert!(ooxml::CacheParts::read(&stream, 1, &range).is_err());
        let wrong_width = SourceRange {
            last: (2, 6),
            ..source_range(source, &["Data"])?
        };
        assert!(ooxml::CacheParts::read(&stream, 9, &wrong_width).is_err());
        let mut corrupt = stream.clone();
        let index = corrupt
            .windows(7)
            .position(|bytes| bytes == [0xc8, 0, 3, 0, 0, 0, 1])
            .context("missing test cache row index")?;
        corrupt[index + 6] = 2;
        assert!(read_cache(&corrupt, 9, &range, |_, _| Ok(()), |_, _, _| ())
            .unwrap_err()
            .to_string()
            .contains("out of range"));
        stream[10] |= 2;
        assert!(read_cache(&stream, 9, &range, |_, _| Ok(()), |_, _, _| ())
            .unwrap_err()
            .to_string()
            .contains("invalid or not a worksheet range"));
        Ok(())
    }

    fn check_named_sources(
        container: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
        globals: &[(u16, &[u8])],
        expected_records: &str,
    ) -> Result<()> {
        let label = b"SalesSource";
        let lbl = |local_tab: u16, start_row: u8| {
            let mut record = vec![0; 15];
            record[3] = u8::try_from(label.len()).unwrap();
            record[4] = 11;
            record[8..10].copy_from_slice(&local_tab.to_le_bytes());
            record.extend_from_slice(label);
            record.extend_from_slice(&[0x3b, 0, 0, start_row, 0, start_row + 2, 0, 2, 0, 5, 0]);
            record
        };
        let global = lbl(0, 0);
        let local = lbl(1, 9);
        let misplaced = lbl(2, 0);
        let tabs = ["Data", "Other"];
        let names = Names::read(
            &[&global, &local, &misplaced],
            &tabs,
            &[true],
            &[(0, 0, 0)],
            None,
        )?;
        let mut name_record = vec![u8::try_from(label.len())?, 0, 0];
        name_record.extend_from_slice(b"salessource");
        for (file, expected_sheet, start_row) in [
            (b"\0\0".as_slice(), None, 0),
            (b"\x05\0\0\x02Data\0".as_slice(), Some("Data"), 9),
            (b"\x05\0\0\x02Data".as_slice(), Some("Data"), 9),
        ] {
            let mut source = name_record.clone();
            source.extend_from_slice(file);
            let mut globals = globals.to_vec();
            globals[2] = (SOURCE_NAME, &source);
            assert!(read_files(
                container,
                &globals,
                &tabs,
                &names,
                None,
                |_, id, range, bytes| {
                    assert_eq!(range.sheet, "Data");
                    assert_eq!(range.first, (start_row, 2));
                    assert_eq!(range.last, (start_row + 2, 5));
                    let parts = ooxml::CacheParts::read(bytes, id, range)?;
                    assert_eq!(parts.records, expected_records);
                    let xml = roxmltree::Document::parse(&parts.definition)?;
                    let sheet_source = xml
                        .descendants()
                        .find(|node| {
                            node.has_tag_name((crate::package::SHEET_NS, "worksheetSource"))
                        })
                        .context("missing named worksheet source")?;
                    assert_eq!(sheet_source.attribute("name"), Some("SalesSource"));
                    assert_eq!(sheet_source.attribute("sheet"), expected_sheet);
                    assert_eq!(sheet_source.attribute("ref"), None);
                    Ok(())
                }
            )?);
        }
        for (file, error) in [
            (b"\x06\0\0\x02Other\0".as_slice(), "different sheet"),
            (b"\x05\0\0\x01Data\0".as_slice(), "external workbook"),
            (b"\x05\0\0\x02Data\0\0".as_slice(), "record length"),
        ] {
            let mut source = name_record.clone();
            source.extend_from_slice(file);
            assert!(named_source(&source, &tabs, &names)
                .err()
                .context("invalid named source was accepted")?
                .to_string()
                .contains(error));
        }
        name_record.extend_from_slice(&[0, 0]);
        assert!(named_source(&name_record, &tabs, &Names::default())
            .err()
            .context("missing source definition was accepted")?
            .to_string()
            .contains("missing in the specified scope"));
        Ok(())
    }

    fn check_xml_parts(output: &ooxml::CacheParts) -> Result<()> {
        use crate::package::SHEET_NS;
        use roxmltree::Document;

        let definition = Document::parse(&output.definition)?;
        let root = definition.root_element();
        assert_eq!(root.attribute("recordCount"), Some("2"));
        assert_eq!(root.attribute("refreshOnLoad"), Some("1"));
        assert_eq!(root.attribute("enableRefresh"), Some("1"));
        let find = |tag: &str| {
            root.descendants()
                .find(|node| node.has_tag_name((SHEET_NS, tag)))
                .unwrap()
        };
        let source = find("worksheetSource");
        assert_eq!(source.attribute("ref"), Some("C1:F3"));
        assert_eq!(source.attribute("sheet"), Some("Data"));
        let fields = find("cacheFields");
        assert_eq!(fields.attribute("count"), Some("4"));
        let fields = fields
            .children()
            .filter(|item| item.is_element())
            .collect::<Vec<_>>();
        assert_eq!(fields[0].attribute("name"), Some("Code"));
        let codes = fields[0].first_element_child().unwrap();
        assert_eq!(codes.attribute("containsBlank"), Some("1"));
        let codes = codes
            .children()
            .filter(|item| item.is_element())
            .collect::<Vec<_>>();
        assert_eq!(codes[0].attribute("v"), Some("001"));
        assert!(codes[1].has_tag_name((SHEET_NS, "m")));
        assert_eq!(codes[2].attribute("v"), Some(""));
        let numbers = fields[2].first_element_child().unwrap();
        assert_eq!(numbers.attribute("count"), Some("257"));
        assert_eq!(numbers.attribute("containsInteger"), Some("1"));
        let date = fields[3].first_element_child().unwrap();
        assert_eq!(date.attribute("containsDate"), Some("1"));
        assert_eq!(date.attribute("containsBlank"), Some("1"));

        let records = Document::parse(&output.records)?;
        let root = records.root_element();
        assert_eq!(root.attribute("count"), Some("2"));
        let fields = |row: roxmltree::Node<'_, '_>| {
            row.children()
                .filter(|item| item.is_element())
                .map(|item| {
                    (
                        item.tag_name().name().to_owned(),
                        item.attribute("v").map(str::to_owned),
                    )
                })
                .collect::<Vec<_>>()
        };
        let records = root
            .children()
            .filter(|item| item.is_element())
            .map(fields)
            .collect::<Vec<_>>();
        assert_eq!(
            records[0],
            [
                ("x", Some("0")),
                ("b", Some("1")),
                ("x", Some("256")),
                ("d", Some("2024-02-29T12:30:00"))
            ]
            .map(|(tag, value)| (tag.to_owned(), value.map(str::to_owned)))
        );
        assert_eq!(
            records[1],
            [
                ("x", Some("1")),
                ("e", Some("#DIV/0!")),
                ("x", Some("0")),
                ("m", None)
            ]
            .map(|(tag, value)| (tag.to_owned(), value.map(str::to_owned)))
        );
        Ok(())
    }
}
