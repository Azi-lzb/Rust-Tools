//! Source-qualified COLINFO import, distinct from the public edit setter.
//! Report270 extends the Arial10 import to explicit zero and regular widths.
//! Report273 qualifies explicit defaults independently from explicit ranges.
//! Report84 remains the fallback for separately qualified upper widths.
use crate::{
    biff_records::{list_worksheet_root_records, read_workbook_stream},
    part_text, replace_node, sheet_order, upsert_root_child,
    xls_drawing_grid::{serialized_column_width, ImportedColumn, WorkbookGrid},
    XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use std::{collections::BTreeMap, collections::BTreeSet, path::Path};

#[path = "xls_column_outline_conversion.rs"]
mod column_outline;

struct Range {
    sheet: String,
    first: u32,
    last: u32,
    hidden: bool,
    width: String,
}

#[derive(Clone, Copy)]
struct SourceColumn {
    first: u16,
    last: u16,
    width: u16,
    xf: u16,
    flags: u16,
}

struct SourceColumns {
    explicit: Vec<SourceColumn>,
    tail: Option<SourceColumn>,
    digit_width: u32,
}

#[derive(Default)]
pub(crate) struct ImportedColumns {
    sheets: BTreeMap<String, Vec<ImportedColumn>>,
    defaults: BTreeMap<String, String>,
    source_columns: BTreeMap<String, SourceColumns>,
    upper: Vec<Range>,
    outlines: BTreeMap<String, column_outline::ColumnOutlines>,
}

impl ImportedColumns {
    pub(crate) fn read(path: &Path) -> Result<Self> {
        let stream = read_workbook_stream(path)?;
        let groups = list_worksheet_root_records(&stream)?;
        let mut result = Self::default();
        let mut candidates = Vec::new();
        let mut has_columns = false;
        let mut has_defaults = false;
        let globals = &groups[0].1;
        let font0 = globals
            .iter()
            .find(|&&(kind, _, _)| kind == 0x0031)
            .map(|&(_, at, len)| &stream[at + 4..at + 4 + len]);
        let countries = globals
            .iter()
            .filter(|&&(kind, _, _)| kind == 0x008c)
            .map(|&(_, at, len)| &stream[at + 4..at + 4 + len])
            .collect::<Vec<_>>();
        let digit_width = default_tail_digit_width(font0, &countries);
        let measured_arial10 = digit_width == Some(7) && font0 == Some(ASHE_ARIAL10_FONT);
        for (name, records) in groups.iter().skip(1) {
            let mut ranges = Vec::new();
            let mut source_columns = Vec::new();
            let mut default_tail = None;
            let mut valid_tail_columns = true;
            let mut standard_widths = Vec::new();
            let mut legacy_widths = Vec::new();
            for &(kind, at, len) in records {
                has_defaults |= matches!(kind, 0x0055 | 0x0099);
                if kind == 0x0055 {
                    legacy_widths.push(&stream[at + 4..at + 4 + len]);
                }
                if kind == 0x0099 && len == 2 {
                    standard_widths.push(u16::from_le_bytes([stream[at + 4], stream[at + 5]]));
                }
                if kind == 0x007d && len != 12 {
                    valid_tail_columns = false;
                }
                if kind != 0x007d || len != 12 {
                    continue;
                }
                has_columns = true;
                let data = &stream[at + 4..at + 16];
                let word = |i| u16::from_le_bytes([data[i], data[i + 1]]);
                let column = SourceColumn {
                    first: word(0),
                    last: word(2),
                    width: word(4),
                    xf: word(6),
                    flags: word(8),
                };
                valid_tail_columns &=
                    column.first <= column.last && column.last <= 256 && column.flags & !7 == 0;
                // COLINFO's final word is unused. Its nonzero source bytes
                // occur in the fixed public Arial 12 workbook.
                if column.last == 256 {
                    valid_tail_columns &= default_tail.replace(column).is_none();
                } else {
                    source_columns.push(column);
                    ranges.push((at, column.first, column.last, column.flags));
                    if column.width >= 65024 {
                        candidates.push((
                            name,
                            at,
                            column.first,
                            column.last,
                            column.flags & 1 != 0,
                        ));
                    }
                }
            }
            if let Some(tail) = default_tail {
                if let Some(digit_width) =
                    digit_width.filter(|_| valid_tail_columns && standard_widths.len() <= 1)
                {
                    if let Some(width) = standard_widths.first() {
                        let pixels = crate::xls_drawing_grid::compensated_default_pixels(
                            *width,
                            digit_width,
                        );
                        result.defaults.insert(
                            name.clone(),
                            crate::xls_number_text::g15(pixels / f64::from(digit_width))?,
                        );
                    }
                    result.source_columns.insert(
                        name.clone(),
                        SourceColumns {
                            explicit: source_columns,
                            tail: Some(tail),
                            digit_width,
                        },
                    );
                    continue;
                }
                eprintln!(
                    "unimplemented-source-feature feature=colinfo-default-tail sheet={name:?} status=UNKNOWN_PROFILE"
                );
            }
            if measured_arial10
                && default_tail.is_none()
                && valid_tail_columns
                && standard_widths.is_empty()
                && legacy_widths == [[8, 0]]
                && !source_columns.is_empty()
                && source_columns
                    .iter()
                    .all(|column| column.xf == 15 && column.flags == 2)
                && source_columns
                    .windows(2)
                    .all(|pair| pair[0].last < pair[1].first)
            {
                result.source_columns.insert(
                    name.clone(),
                    SourceColumns {
                        explicit: source_columns,
                        tail: None,
                        digit_width: 7,
                    },
                );
                continue;
            }
            if let Some(outline) = column_outline::ColumnOutlines::read(name, &ranges) {
                result.outlines.insert(name.clone(), outline);
            }
        }
        if !has_columns && !has_defaults {
            return Ok(result);
        }
        let grids = match WorkbookGrid::parse(&stream) {
            Ok(grids) => grids,
            Err(_) if candidates.is_empty() => return Ok(result),
            Err(error) => return Err(error),
        };
        for (sheet, _) in groups.iter().skip(1) {
            if result.source_columns.contains_key(sheet) {
                continue;
            }
            let Ok(grid) = grids.sheet(sheet) else {
                continue;
            };
            if let Some(width) = grid
                .default_column_metrics()
                .and_then(|metrics| metrics.output_width)
            {
                result
                    .defaults
                    .insert(sheet.clone(), crate::xls_number_text::g15(width)?);
            }
            if let Some(columns) = grid.imported_columns() {
                result.sheets.insert(sheet.clone(), columns);
            }
        }
        for (sheet, offset, first, last, hidden) in candidates {
            if result.imports_sheet(sheet) {
                continue;
            }
            let grid = grids.sheet(sheet)?;
            let pixels = grid.upper_import_pixels(first).value();
            if first > last
                || last >= 256
                || pixels.is_none()
                || (first..=last).any(|i| grid.upper_import_pixels(i).value() != pixels)
            {
                eprintln!(
                    "unimplemented-source-feature feature=upper-column-import sheet={sheet:?} source_offset={offset} first={first} last={last} status=UNKNOWN_PROFILE_OR_OVERLAP"
                );
                continue;
            }
            result.upper.push(Range {
                sheet: sheet.clone(),
                first: u32::from(first) + 1,
                last: u32::from(last) + 1,
                hidden,
                width: serialized_column_width(pixels.context("qualified upper column pixels")?),
            });
        }
        Ok(result)
    }

    pub(crate) fn imports_sheet(&self, sheet: &str) -> bool {
        self.sheets.contains_key(sheet) || self.source_columns.contains_key(sheet)
    }

    pub(crate) fn drawing_column_pixels(&self, sheet: &str, index: u16) -> Option<u32> {
        let columns = self.source_columns.get(sheet)?;
        let source = columns
            .explicit
            .iter()
            .copied()
            .find(|column| (column.first..=column.last).contains(&index))
            .or_else(|| columns.tail.filter(|column| index >= column.first))?;
        Some(if source.flags & 1 != 0 {
            0
        } else {
            columns.width(source).0
        })
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.sheets.is_empty()
            && self.defaults.is_empty()
            && self.source_columns.is_empty()
            && self.upper.is_empty()
            && self.outlines.is_empty()
    }

    pub(crate) fn contains_upper(&self, sheet: &str, column: u32) -> bool {
        self.upper
            .iter()
            .any(|r| r.sheet == sheet && (r.first..=r.last).contains(&column))
    }

    pub(crate) fn default_tail_xfs(&self) -> BTreeSet<u16> {
        self.source_columns
            .values()
            .flat_map(|columns| columns.explicit.iter().chain(columns.tail.iter()))
            .map(|column| column.xf)
            .collect()
    }

    pub(crate) fn apply_default_tails(
        &self,
        editor: &mut XlsxEditor,
        styles: &BTreeMap<u16, usize>,
    ) -> Result<()> {
        for (name, columns) in &self.source_columns {
            let part = editor.sheet(name)?.part.clone();
            let xml = part_text(&editor.parts, &part)?;
            let updated = columns
                .write(&xml, styles)
                .with_context(|| format!("preserve COLINFO ranges on worksheet {name:?}"))?;
            editor.set_part_text(&part, &updated)?;
        }
        Ok(())
    }

    pub(crate) fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        for (name, width) in &self.defaults {
            let sheet = editor.sheet(name)?.clone();
            let xml = part_text(&editor.parts, &sheet.part)?;
            let updated = set_default_width(&xml, width)
                .with_context(|| format!("import default width on worksheet {name:?}"))?;
            editor.set_part_text(&sheet.part, &updated)?;
        }
        for (name, columns) in &self.sheets {
            let sheet = editor.sheet(name)?.clone();
            let xml = part_text(&editor.parts, &sheet.part)?;
            let updated = qualified_columns(&xml, columns)
                .with_context(|| format!("import COLINFO on worksheet {name:?}"))?;
            editor.set_part_text(&sheet.part, &updated)?;
        }
        for range in &self.upper {
            let sheet = editor.sheet(&range.sheet)?.clone();
            let xml = part_text(&editor.parts, &sheet.part)?;
            let updated = imported_range(&xml, range)
                .with_context(|| format!("import upper COLINFO on worksheet {:?}", range.sheet))?;
            editor.set_part_text(&sheet.part, &updated)?;
        }
        for (name, outline) in &self.outlines {
            let part = editor.sheet(name)?.part.clone();
            let xml = part_text(&editor.parts, &part)?;
            if let Some(updated) = outline.patch(name, &xml)? {
                editor.set_part_text(&part, &updated)?;
            }
        }
        Ok(())
    }
}

const ASHE_ARIAL10_FONT: &[u8] = b"\xc8\x00\x00\x00\xff\x7f\x90\x01\x00\x00\x00\x00\x00\xe3\x05\x01\x41\x00\x72\x00\x69\x00\x61\x00\x6c\x00";

fn default_tail_digit_width(font: Option<&[u8]>, countries: &[&[u8]]) -> Option<u32> {
    let font = font?;
    let current = match countries {
        [[1, 0, low, high]] => Some(u16::from_le_bytes([*low, *high])),
        _ => None,
    };
    // Frozen public source font packets. Do not infer widths from family names.
    let seven: &[&[u8]] = &[
        ASHE_ARIAL10_FONT,
        b"\xdc\x00\x00\x00\x08\x00\x90\x01\x00\x00\x00\x02\x00\x57\x07\x01\x43\x00\x61\x00\x6c\x00\x69\x00\x62\x00\x72\x00\x69\x00",
        b"\xc8\x00\x00\x00\xff\x7f\x90\x01\x00\x00\x00\x00\x00\x39\x05\x01\x41\x00\x72\x00\x69\x00\x61\x00\x6c\x00",
    ];
    if current == Some(44) {
        if seven.contains(&font) {
            return Some(7);
        }
        if font == b"\xf0\x00\x00\x00\x08\x00\x90\x01\x00\x00\x00\x02\x00\x8b\x05\x01\x41\x00\x72\x00\x69\x00\x61\x00\x6c\x00" {
            return Some(9);
        }
    }
    if font == b"\xdc\x00\x00\x00\x08\x00\x90\x01\x00\x00\x00\x02\x00\x00\x07\x01\x43\x00\x61\x00\x6c\x00\x69\x00\x62\x00\x72\x00\x69\x00" {
        return Some(if matches!(current, Some(1 | 44)) { 7 } else { 8 });
    }
    None
}

pub(crate) fn legacy_explicit_width(width: u16, digits: u32) -> (u32, u32) {
    let raw = u32::from(width);
    let padding = 5 * 256 / digits;
    let nearest = |n, d| (n + d / 2) / d;
    if raw < 256 + padding {
        let hundredths = nearest(raw * digits * 100, 256 * (digits + 5));
        (nearest(hundredths * (digits + 5), 100), hundredths)
    } else {
        let hundredths = nearest((raw - padding) * 100, 256);
        (nearest(hundredths * digits + 500, 100), hundredths)
    }
}

impl SourceColumns {
    fn width(&self, column: SourceColumn) -> (u32, Option<u32>) {
        if self.tail.is_some() {
            (
                (u32::from(column.width) * self.digit_width + 128) / 256,
                None,
            )
        } else {
            let (pixels, hundredths) = legacy_explicit_width(column.width, self.digit_width);
            (pixels, Some(hundredths))
        }
    }

    fn write(&self, xml: &str, styles: &BTreeMap<u16, usize>) -> Result<String> {
        use std::fmt::Write;

        let doc = roxmltree::Document::parse(xml)?;
        let root = doc.root_element();
        ensure!(
            !root.children().any(|n| n.has_tag_name((MAIN_NS, "cols"))),
            "COLINFO default tail conflicts with generated column data"
        );
        let prefix = crate::element_prefix(xml, root)?;
        let convert = |column: SourceColumn| -> Result<_> {
            // The fixed column controls serialize rounded pixel widths.
            let width = self.width(column);
            let style = *styles
                .get(&column.xf)
                .context("missing COLINFO XF mapping")?;
            Ok((width, style, column.flags))
        };
        let mut finite = [None; 256];
        let tail = self.tail.map(convert).transpose()?;
        if let Some((column, attributes)) = self.tail.zip(tail) {
            finite[usize::from(column.first)..].fill(Some(attributes));
        }
        let mut explicit = [false; 256];
        for column in &self.explicit {
            let range = usize::from(column.first)..=usize::from(column.last);
            ensure!(
                explicit[range.clone()].iter().all(|occupied| !occupied),
                "overlapping explicit COLINFO ranges UNKNOWN on default-tail sheet"
            );
            explicit[range.clone()].fill(true);
            finite[range].fill(Some(convert(*column)?));
        }
        let mut ranges: Vec<(usize, usize, ((u32, Option<u32>), usize, u16))> = Vec::new();
        for (index, attributes) in finite.into_iter().enumerate() {
            let Some(attributes) = attributes else {
                continue;
            };
            let column = index + 1;
            if let Some((_, last, previous)) = ranges.last_mut() {
                if *last + 1 == column && *previous == attributes {
                    *last = column;
                    continue;
                }
            }
            ranges.push((column, column, attributes));
        }
        if let Some(tail) = tail {
            if let Some((_, last, attributes)) = ranges.last_mut() {
                if *last == 256 && *attributes == tail {
                    *last = 16_384;
                }
            }
            if ranges.last().is_none_or(|(_, last, _)| *last != 16_384) {
                ranges.push((257, 16_384, tail));
            }
        }
        let mut inner = String::new();
        for (first, last, ((width, _), style, flags)) in ranges {
            write!(
                inner,
                "<{prefix}col min=\"{first}\" max=\"{last}\" width=\"{}\"",
                crate::xls_number_text::g15(f64::from(width) / f64::from(self.digit_width))?
            )?;
            if style != 0 {
                write!(inner, " style=\"{style}\"")?;
            }
            if flags & 1 != 0 {
                inner.push_str(" hidden=\"1\"");
            }
            if flags & 4 != 0 && flags & 1 == 0 {
                inner.push_str(" bestFit=\"1\"");
            }
            if flags & 2 != 0 {
                inner.push_str(" customWidth=\"1\"");
            }
            inner.push_str("/>");
        }
        upsert_root_child(
            xml,
            "cols",
            &BTreeMap::new(),
            &BTreeSet::new(),
            &inner,
            sheet_order(),
        )
    }
}

fn set_default_width(xml: &str, width: &str) -> Result<String> {
    let doc = roxmltree::Document::parse(xml)?;
    let mut formats = doc
        .root_element()
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "sheetFormatPr")));
    let mut updates = BTreeMap::from([("defaultColWidth".to_owned(), width.to_owned())]);
    if let Some(node) = formats.next() {
        ensure!(formats.next().is_none(), "duplicate sheetFormatPr");
        return replace_node(
            xml,
            node,
            &crate::element_inner(xml, node)?,
            &updates,
            &BTreeSet::new(),
        );
    }
    updates.insert("defaultRowHeight".to_owned(), "15".to_owned());
    upsert_root_child(
        xml,
        "sheetFormatPr",
        &updates,
        &BTreeSet::new(),
        "",
        sheet_order(),
    )
}

fn qualified_columns(xml: &str, columns: &[ImportedColumn]) -> Result<String> {
    use std::fmt::Write;

    let doc = roxmltree::Document::parse(xml)?;
    let root = doc.root_element();
    ensure!(
        !root
            .children()
            .any(|node| node.has_tag_name((MAIN_NS, "cols"))),
        "qualified column import conflicts with generated column data"
    );
    let prefix = crate::element_prefix(xml, root)?;
    let mut inner = String::new();
    for column in columns {
        let is_hidden = column.flags & 1 != 0;
        let hidden = if is_hidden { " hidden=\"1\"" } else { "" };
        let best_fit = if column.flags & 4 != 0 && !is_hidden {
            " bestFit=\"1\""
        } else {
            ""
        };
        let custom = if column.flags & 2 != 0 {
            " customWidth=\"1\""
        } else {
            ""
        };
        write!(
            inner,
            "<{prefix}col min=\"{}\" max=\"{}\" width=\"{}\"{hidden}{best_fit}{custom}/>",
            column.first + 1,
            column.last + 1,
            serialized_column_width(column.pixels)
        )?;
    }
    upsert_root_child(
        xml,
        "cols",
        &BTreeMap::new(),
        &BTreeSet::new(),
        &inner,
        sheet_order(),
    )
}

/// Retain other attributes, children and unrelated XML byte-for-byte.
/// Crossing or multiple generated groups require separate mapping evidence.
fn imported_range(xml: &str, range: &Range) -> Result<String> {
    let doc = roxmltree::Document::parse(xml)?;
    let cols = doc
        .root_element()
        .children()
        .filter(|n| n.has_tag_name((MAIN_NS, "cols")))
        .collect::<Vec<_>>();
    ensure!(cols.len() <= 1, "duplicate generated cols UNKNOWN");
    let mut intersecting = Vec::new();
    if let Some(cols) = cols.first() {
        for col in cols.children().filter(|n| n.has_tag_name((MAIN_NS, "col"))) {
            let first = col
                .attribute("min")
                .context("column min missing")?
                .parse::<u32>()?;
            let last = col
                .attribute("max")
                .context("column max missing")?
                .parse::<u32>()?;
            ensure!(first <= last, "reversed generated column group UNKNOWN");
            if first <= range.last && range.first <= last {
                ensure!(
                    first == range.first && last == range.last,
                    "generated group crosses or splits imported COLINFO UNKNOWN"
                );
                intersecting.push(col);
            }
        }
    }
    ensure!(
        intersecting.len() <= 1,
        "overlapping generated columns UNKNOWN"
    );
    let mut attrs = BTreeMap::from([
        ("min".to_owned(), range.first.to_string()),
        ("max".to_owned(), range.last.to_string()),
        ("width".to_owned(), range.width.clone()),
        ("customWidth".to_owned(), "1".to_owned()),
    ]);
    let mut remove = BTreeSet::new();
    if range.hidden {
        attrs.insert("hidden".to_owned(), "1".to_owned());
    } else {
        remove.insert("hidden".to_owned());
    }
    if let Some(col) = intersecting.first() {
        let inner = crate::element_inner(xml, *col)?;
        return replace_node(xml, *col, &inner, &attrs, &remove);
    }
    let hidden = if range.hidden { " hidden=\"1\"" } else { "" };
    let prefix = crate::element_prefix(xml, doc.root_element())?;
    let item = format!(
        "<{prefix}col min=\"{}\" max=\"{}\" width=\"{}\" customWidth=\"1\"{hidden}/>",
        range.first, range.last, range.width
    );
    if cols.is_empty() {
        upsert_root_child(
            xml,
            "cols",
            &BTreeMap::new(),
            &BTreeSet::new(),
            &item,
            sheet_order(),
        )
    } else {
        crate::insert_child_ordered(xml, "cols", &item, None, &["col"])
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn default_tail_writes_through_xfd_without_overwriting_explicit_columns() {
        let xml = format!("<worksheet xmlns=\"{MAIN_NS}\"><sheetData/></worksheet>");
        let mut columns = SourceColumns {
            digit_width: 8,
            explicit: vec![SourceColumn {
                first: 19,
                last: 19,
                width: 1974,
                xf: 15,
                flags: 2,
            }],
            tail: Some(SourceColumn {
                first: 19,
                last: 256,
                width: 2925,
                xf: 133,
                flags: 1,
            }),
        };
        let styles = BTreeMap::from([(15, 0), (133, 62)]);
        let with_overlap = columns.write(&xml, &styles).unwrap();
        assert!(
            with_overlap.contains("<col min=\"20\" max=\"20\" width=\"7.75\" customWidth=\"1\"/>")
        );
        assert!(with_overlap.contains(
            "<col min=\"21\" max=\"16384\" width=\"11.375\" style=\"62\" hidden=\"1\"/>"
        ));
        columns.tail.as_mut().unwrap().first = 256;
        let sentinel_only = columns.write(&xml, &styles).unwrap();
        assert!(sentinel_only.contains(
            "<col min=\"257\" max=\"16384\" width=\"11.375\" style=\"62\" hidden=\"1\"/>"
        ));
    }

    fn range() -> Range {
        Range {
            sheet: "Data".to_owned(),
            first: 3,
            last: 5,
            hidden: true,
            width: "256".to_owned(),
        }
    }

    #[test]
    fn imported_hidden_group_keeps_opaque_attributes_children_and_cells() {
        let xml = format!(
            "<worksheet xmlns=\"{MAIN_NS}\" xmlns:q=\"urn:opaque\"><cols><col min=\"1\" max=\"1\" width=\"7\"/><col min=\"3\" max=\"5\" width=\"8\" q:flag=\"keep\"><q:child v=\"0\"/></col></cols><sheetData><row r=\"1\"><c r=\"H1\" t=\"b\"><f>1+2</f><v>0</v></c></row></sheetData><q:tail/></worksheet>"
        );
        let updated = imported_range(&xml, &range()).unwrap();
        assert!(updated.contains("q:flag=\"keep\""));
        assert!(updated.contains("<q:child v=\"0\"/>"));
        assert!(updated.contains("<col min=\"1\" max=\"1\" width=\"7\"/>"));
        assert_eq!(
            xml.split("<sheetData>").nth(1),
            updated.split("<sheetData>").nth(1)
        );
        let doc = roxmltree::Document::parse(&updated).unwrap();
        let col = doc
            .descendants()
            .find(|n| n.attribute("min") == Some("3"))
            .unwrap();
        assert_eq!(col.attribute("width"), Some("256"));
        assert_eq!(col.attribute("hidden"), Some("1"));
    }

    #[test]
    fn crossing_or_split_groups_are_explicit_errors_without_mutation() {
        for groups in [
            "<col min=\"2\" max=\"5\"/>",
            "<col min=\"3\" max=\"3\"/><col min=\"4\" max=\"5\"/>",
        ] {
            let xml = format!(
                "<worksheet xmlns=\"{MAIN_NS}\"><cols>{groups}</cols><sheetData/></worksheet>"
            );
            let before = xml.clone();
            assert!(imported_range(&xml, &range()).is_err());
            assert_eq!(xml, before);
        }
    }
}
