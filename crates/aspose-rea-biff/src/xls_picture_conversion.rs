//! PNG picture output and shared drawing-part assembly.
//! Unknown source, geometry and dynamic identity fields stay explicit gaps.
use crate::{
    biff_records::list_worksheet_root_records,
    escape_attr, escape_xstring, part_text, relationships_part_path, sheet_order,
    upsert_root_child,
    xls_drawing_grid::{serialized_column_width as column_width, RowMetrics, WorkbookGrid},
    xls_picture_source::{Gap, Media, Picture, Pictures, ANCHOR_FRACTION_LIMITS},
    xls_upper_column_conversion::ImportedColumns,
    Part, XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{ensure, Context, Result};
use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const DRAWING_CONTENT: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const EMU: u64 = 9525;

#[derive(Debug, Default)]
pub(crate) struct Summary {
    pub source: usize,
    pub written: usize,
    pub gaps: usize,
    pub drawings: BTreeMap<String, WorksheetDrawing>,
}

#[derive(Debug)]
pub(crate) struct WorksheetDrawing {
    pub part: String,
    pub relationship_count: usize,
    pub anchors: Vec<DrawingAnchor>,
}

impl WorksheetDrawing {
    pub(crate) fn merge_anchors(&self, xml: &str, frames: &[(usize, String)]) -> Result<String> {
        let first = self
            .anchors
            .first()
            .context("existing drawing has no anchors")?;
        let last = self
            .anchors
            .last()
            .context("existing drawing has no anchors")?;
        let mut ordered = BTreeMap::new();
        // Offsets from the source Workbook stream preserve the object order.
        for anchor in &self.anchors {
            let markup = xml
                .get(anchor.markup_range.clone())
                .context("invalid generated drawing range")?;
            ensure!(
                ordered.insert(anchor.object_offset, markup).is_none(),
                "duplicate drawing object offset"
            );
        }
        for (offset, markup) in frames {
            ensure!(
                ordered.insert(*offset, markup.as_str()).is_none(),
                "duplicate drawing object offset"
            );
        }
        let mut merged = xml
            .get(..first.markup_range.start)
            .context("invalid drawing prefix")?
            .to_owned();
        for markup in ordered.values() {
            merged.push_str(markup);
        }
        merged.push_str(
            xml.get(last.markup_range.end..)
                .context("invalid drawing suffix")?,
        );
        Ok(merged)
    }
}

#[derive(Debug)]
pub(crate) struct DrawingAnchor {
    pub object_offset: usize,
    pub object_id: u16,
    pub markup_range: Range<usize>,
}

pub(crate) struct DrawingGeometry {
    pub(crate) from: [u64; 4],
    pub(crate) to: [u64; 4],
    pub(crate) transform: [u64; 4],
}

struct Frame<'a> {
    source: &'a Picture,
    geometry: DrawingGeometry,
}

fn round(numerator: u64, denominator: u64) -> u64 {
    (numerator * 2 + denominator) / (denominator * 2)
}

pub(crate) fn legacy_geometry(
    sheet: &str,
    a: [u16; 9],
    grids: &WorkbookGrid,
) -> Result<DrawingGeometry> {
    let grid = grids.sheet(sheet)?;
    let mut columns = Vec::new();
    for i in 0..=a[1].max(a[5]) {
        let visible = grid
            .column(i)
            .pixels
            .value()
            .context("picture column metric UNKNOWN")?;
        // Report84 upper-band hidden controls distinguish stored-width
        // anchor fractions from visible prefixes/transform fractions.
        // Other column domains keep their previous qualification.
        let anchor = grid.upper_import_pixels(i).value().unwrap_or(visible);
        columns.push([u64::from(visible), u64::from(anchor)]);
    }
    geometry_with_source_rows(a, &columns, |index| grid.row_metrics(index))
}

pub(crate) fn geometry_from_imported_columns(
    sheet: &str,
    a: [u16; 9],
    grids: &WorkbookGrid,
    imported: &ImportedColumns,
) -> Result<DrawingGeometry> {
    ensure!(
        ANCHOR_FRACTION_LIMITS
            .iter()
            .all(|&(index, limit)| a[index] < limit),
        "imported drawing geometry requires in-cell fractions"
    );
    let mut columns = Vec::new();
    for i in 0..=a[1].max(a[5]) {
        let pixels = imported
            .drawing_column_pixels(sheet, i)
            .context("drawing column outside qualified COLINFO ranges")?;
        columns.push([u64::from(pixels); 2]);
    }
    ensure!(
        (a[2] == 0 || columns[usize::from(a[1])][0] != 0)
            && (a[6] == 0 || columns[usize::from(a[5])][0] != 0),
        "nonzero drawing anchor fractions on invisible columns require separate qualification"
    );
    let grid = grids.sheet(sheet)?;
    geometry_with_source_rows(a, &columns, |index| grid.row_metrics(index))
}

fn geometry_with_source_rows(
    a: [u16; 9],
    columns: &[[u64; 2]],
    row_metrics: impl Fn(u16) -> RowMetrics,
) -> Result<DrawingGeometry> {
    let mut rows = Vec::new();
    for i in 0..=a[3].max(a[7]) {
        let row = row_metrics(i);
        rows.push([
            u64::from(
                row.visible_pixels
                    .value()
                    .context("picture visible row metric UNKNOWN")?,
            ),
            u64::from(
                row.anchor_local_pixels
                    .value()
                    .context("picture anchor row metric UNKNOWN")?,
            ),
            u64::from(
                row.transform_local_pixels
                    .value()
                    .context("picture transform row metric UNKNOWN")?,
            ),
        ]);
    }
    geometry_from_grid(a, columns, &rows)
}

fn geometry_from_grid(
    a: [u16; 9],
    columns: &[[u64; 2]],
    rows: &[[u64; 3]],
) -> Result<DrawingGeometry> {
    let endpoint = |column: u16, dx: u16, row: u16, dy: u16| {
        let col = usize::from(column);
        let row_index = usize::from(row);
        let local_x = columns[col][0] * u64::from(dx);
        let anchor_x = columns[col][1] * u64::from(dx);
        let anchor_y = rows[row_index][1] * u64::from(dy);
        let transform_y = rows[row_index][2] * u64::from(dy);
        (
            [
                u64::from(column),
                round(anchor_x * EMU, 1024),
                u64::from(row),
                round(anchor_y * EMU, 256),
            ],
            columns[..col].iter().map(|c| c[0]).sum::<u64>() * 1024 + local_x,
            rows[..row_index].iter().map(|r| r[0]).sum::<u64>() * 256 + transform_y,
        )
    };
    let (from, x0, y0) = endpoint(a[1], a[2], a[3], a[4]);
    let (to, x1, y1) = endpoint(a[5], a[6], a[7], a[8]);
    ensure!(x1 >= x0 && y1 >= y0, "reversed picture geometry UNKNOWN");
    // Round unrounded length, not the difference of separately rounded ends.
    let transform = [
        round(x0, 1024) * EMU,
        round(y0, 256) * EMU,
        round(x1 - x0, 1024) * EMU,
        round(y1 - y0, 256) * EMU,
    ];
    Ok(DrawingGeometry {
        from,
        to,
        transform,
    })
}

fn frame<'a>(
    picture: &'a Picture,
    grids: &WorkbookGrid,
    imported: &ImportedColumns,
) -> Result<Frame<'a>> {
    let mut a = picture.anchor;
    let signed = ANCHOR_FRACTION_LIMITS
        .iter()
        .any(|&(index, _)| (a[index] as i16) < 0);
    if signed {
        ensure!(a[0] == 0, "signed picture placement mode UNKNOWN");
        // The net48 reference projects negative fractions to their own cell end.
        for (index, limit) in ANCHOR_FRACTION_LIMITS {
            if (a[index] as i16) < 0 {
                a[index] = limit;
            }
            ensure!(a[index] <= limit, "mixed picture offset range UNKNOWN");
        }
    }
    let inside_cell = ANCHOR_FRACTION_LIMITS
        .iter()
        .all(|&(index, limit)| a[index] < limit);
    let grid = grids.sheet(&picture.sheet)?;
    let profile = if matches!(a[0], 0 | 2) && (signed || inside_cell) {
        match (signed, a[0]) {
            (true, _) => grid.picture_signed_uniform_grid(),
            (false, 0) => grid.picture_implicit_uniform_grid(),
            (false, _) => grid.picture_uniform_calibri_grid(),
        }
    } else {
        None
    };
    ensure!(
        !signed || profile.is_some(),
        "signed picture implicit grid UNKNOWN"
    );
    let geometry = if let Some((width, height)) = profile {
        let columns = vec![[u64::from(width); 2]; usize::from(a[1].max(a[5])) + 1];
        let rows = vec![[u64::from(height); 3]; usize::from(a[3].max(a[7])) + 1];
        geometry_from_grid(a, &columns, &rows)?
    } else if let Some(mixed) = grid
        .picture_mixed_columns()
        .filter(|_| a[0] == 0 && inside_cell && a[1].max(a[5]) < 256)
    {
        let columns = (0..=a[1].max(a[5]))
            .map(|index| [u64::from(mixed.pixels(index)); 2])
            .collect::<Vec<_>>();
        geometry_with_source_rows(a, &columns, |index| grid.mixed_picture_rows(index))?
    } else {
        legacy_geometry(&picture.sheet, a, grids).or_else(|reason| {
            if !picture.embedded_object {
                return Err(reason);
            }
            geometry_from_imported_columns(&picture.sheet, a, grids, imported)
                .with_context(|| format!("legacy source grid unavailable: {reason:#}"))
        })?
    };
    Ok(Frame {
        source: picture,
        geometry,
    })
}

pub(crate) fn attribute(text: &str) -> String {
    escape_attr(&escape_xstring(text))
        .replace('\t', "&#x9;")
        .replace('\n', "&#xA;")
}

fn preserve_picture_columns(
    editor: &mut XlsxEditor,
    sheet: &crate::SheetInfo,
    grids: &WorkbookGrid,
    stream: &[u8],
) -> Result<()> {
    let groups = list_worksheet_root_records(stream)?;
    let (_, records) = groups
        .iter()
        .skip(1)
        .find(|(name, _)| name == &sheet.name)
        .context("picture column source missing")?;
    let grid = grids.sheet(&sheet.name)?;
    for &(kind, at, len) in records {
        if kind != 0x007d {
            continue;
        }
        ensure!(len == 12, "invalid picture COLINFO");
        let raw = &stream[at + 4..at + 16];
        if raw[8] & 1 != 0 {
            continue;
        } // Visible0 does not erase a hidden stored width.
        let first = u16::from_le_bytes([raw[0], raw[1]]);
        let last = u16::from_le_bytes([raw[2], raw[3]]);
        for index in first..=last {
            let Some(pixels) = grid.column(index).pixels.value() else {
                continue;
            };
            let width = column_width(pixels);
            let xml = part_text(&editor.parts, &sheet.part)?;
            let doc = roxmltree::Document::parse(&xml)?;
            let cols = doc
                .root_element()
                .children()
                .find(|n| n.has_tag_name((MAIN_NS, "cols")));
            let column = u32::from(index) + 1;
            let current = cols.and_then(|c| {
                c.children().find(|n| {
                    n.has_tag_name((MAIN_NS, "col"))
                        && n.attribute("min")
                            .and_then(|v| v.parse::<u32>().ok())
                            .is_some_and(|v| v <= column)
                        && n.attribute("max")
                            .and_then(|v| v.parse::<u32>().ok())
                            .is_some_and(|v| v >= column)
                })
            });
            let updated = if let Some(node) = current {
                // Changing a grouped range is safe only within the same raw
                // source COLINFO;all its columns have the same stored width.
                ensure!(
                    node.attribute("min")
                        .context("column min missing")?
                        .parse::<u32>()?
                        >= u32::from(first) + 1
                        && node
                            .attribute("max")
                            .context("column max missing")?
                            .parse::<u32>()?
                            <= u32::from(last) + 1,
                    "ambiguous generated column group crosses source COLINFO"
                );
                crate::replace_node(
                    &xml,
                    node,
                    "",
                    &BTreeMap::from([
                        ("width".to_owned(), width),
                        ("customWidth".to_owned(), "1".to_owned()),
                    ]),
                    &BTreeSet::new(),
                )?
            } else {
                ensure!(pixels == 0, "missing nonzero generated source column");
                let item = format!("<col xmlns=\"{MAIN_NS}\" min=\"{column}\" max=\"{column}\" width=\"0\" customWidth=\"1\"/>");
                if cols.is_some() {
                    crate::insert_child_ordered(&xml, "cols", &item, None, &["col"])?
                } else {
                    upsert_root_child(
                        &xml,
                        "cols",
                        &BTreeMap::new(),
                        &BTreeSet::new(),
                        &item,
                        sheet_order(),
                    )?
                }
            };
            editor.set_part_text(&sheet.part, &updated)?;
        }
    }
    Ok(())
}

/// Bounded report83 dependency: row heights do not define used cell bounds.
/// One valid source range must independently agree with actual emitted cells.
/// Returning a reason retains an explicit gap instead of guessing a new range.
fn preserve_picture_dimension(
    editor: &mut XlsxEditor,
    sheet: &crate::SheetInfo,
    stream: &[u8],
) -> Result<Option<&'static str>> {
    let groups = list_worksheet_root_records(stream)?;
    let (_, records) = groups
        .iter()
        .skip(1)
        .find(|(name, _)| name == &sheet.name)
        .context("picture dimension source missing")?;
    let ranges = records
        .iter()
        .filter(|(kind, _, _)| *kind == 0x0200)
        .collect::<Vec<_>>();
    if ranges.len() != 1 || ranges[0].2 != 14 {
        return Ok(Some(
            "used-range policy requires one fourteen-byte root DIMENSIONS",
        ));
    }
    let at = ranges[0].1;
    let data = &stream[at + 4..at + 18];
    let first_row = u32::from_le_bytes([data[0], data[1], data[2], data[3]]);
    let last_row = u32::from_le_bytes([data[4], data[5], data[6], data[7]]);
    let first_column = u32::from(u16::from_le_bytes([data[8], data[9]]));
    let last_column = u32::from(u16::from_le_bytes([data[10], data[11]]));
    if first_row >= last_row
        || last_row > 65536
        || first_column >= last_column
        || last_column > 256
        || data[12..14] != [0, 0]
    {
        return Ok(Some(
            "empty/invalid/reserved source DIMENSIONS is unqualified",
        ));
    }
    let source_bounds = [first_row + 1, last_row, first_column + 1, last_column];
    let xml = part_text(&editor.parts, &sheet.part)?;
    let doc = roxmltree::Document::parse(&xml)?;
    let dimensions = doc
        .root_element()
        .children()
        .filter(|n| n.has_tag_name((MAIN_NS, "dimension")))
        .collect::<Vec<_>>();
    let tables = doc
        .root_element()
        .children()
        .filter(|n| n.has_tag_name((MAIN_NS, "sheetData")))
        .collect::<Vec<_>>();
    if dimensions.len() != 1 || tables.len() != 1 {
        return Ok(Some(
            "missing/duplicate target dimension or sheetData is unqualified",
        ));
    }
    let mut bounds: Option<[u32; 4]> = None;
    for row in tables[0]
        .children()
        .filter(|n| n.has_tag_name((MAIN_NS, "row")))
    {
        for cell in row.children().filter(|n| n.has_tag_name((MAIN_NS, "c"))) {
            let Some(reference) = cell.attribute("r") else {
                return Ok(Some(
                    "target cell without reference cannot qualify used bounds",
                ));
            };
            let Ok(coord) = crate::CellCoord::parse(reference) else {
                return Ok(Some(
                    "invalid target cell reference cannot qualify used bounds",
                ));
            };
            let current = bounds.get_or_insert([coord.row, coord.row, coord.col, coord.col]);
            current[0] = current[0].min(coord.row);
            current[1] = current[1].max(coord.row);
            current[2] = current[2].min(coord.col);
            current[3] = current[3].max(coord.col);
        }
    }
    if bounds != Some(source_bounds) {
        return Ok(Some("source DIMENSIONS disagrees with emitted cells;stale/missing/empty range remains UNKNOWN"));
    }
    // Net48 omits spans on qualified source-empty ROWs. The fresh writer
    // repeats a cell-block span on height-only rows; do not preserve that
    // unrelated generated attribute or remove any source cell/unknown child.
    // Validate every edit before committing any target bytes.
    let mut edits = Vec::new();
    for row in tables[0]
        .children()
        .filter(|n| n.has_tag_name((MAIN_NS, "row")))
    {
        if row.attribute("spans").is_none()
            || row.children().any(|n| n.has_tag_name((MAIN_NS, "c")))
        {
            continue;
        }
        let Some(index) = row
            .attribute("r")
            .and_then(|v| v.parse::<u32>().ok())
            .and_then(|v| v.checked_sub(1))
            .and_then(|v| u16::try_from(v).ok())
        else {
            return Ok(Some("invalid empty target ROW index;spans policy UNKNOWN"));
        };
        let sources = records
            .iter()
            .filter(|(kind, at, len)| {
                *kind == 0x0208
                    && *len == 16
                    && u16::from_le_bytes([stream[at + 4], stream[at + 5]]) == index
            })
            .collect::<Vec<_>>();
        if sources.len() != 1 || stream[sources[0].1 + 6..sources[0].1 + 10] != [0, 0, 0, 0] {
            return Ok(Some("empty target ROW lacks one qualified colMic/colMac-zero source ROW;spans policy UNKNOWN"));
        }
        let inner = crate::element_inner(&xml, row)?;
        let changed = crate::replace_markup(
            &xml[row.range()],
            &inner,
            &BTreeMap::new(),
            &BTreeSet::from(["spans".to_owned()]),
        )?;
        edits.push((row.range(), changed));
    }
    let start = crate::CellCoord {
        row: source_bounds[0],
        col: source_bounds[2],
    }
    .reference();
    let end = crate::CellCoord {
        row: source_bounds[1],
        col: source_bounds[3],
    }
    .reference();
    let reference = if start == end {
        start
    } else {
        format!("{start}:{end}")
    };
    let dimension = dimensions[0];
    if dimension.attribute("ref") != Some(reference.as_str()) {
        let inner = crate::element_inner(&xml, dimension)?;
        let updated = crate::replace_markup(
            &xml[dimension.range()],
            &inner,
            &BTreeMap::from([("ref".to_owned(), reference)]),
            &BTreeSet::new(),
        )?;
        edits.push((dimension.range(), updated));
    }
    if !edits.is_empty() {
        edits.sort_by_key(|(range, _)| range.start);
        let mut updated = String::with_capacity(xml.len());
        let mut cursor = 0;
        for (range, changed) in edits {
            ensure!(range.start >= cursor, "overlapping picture row/range edits");
            updated.push_str(&xml[cursor..range.start]);
            updated.push_str(&changed);
            cursor = range.end;
        }
        updated.push_str(&xml[cursor..]);
        editor.set_part_text(&sheet.part, &updated)?;
    }
    Ok(None)
}

#[cfg(test)]
mod picture_dimension_tests {
    use super::*;

    static NEXT_CONTEXT: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);

    fn context() -> (XlsxEditor, crate::SheetInfo, Vec<u8>) {
        let scratch = std::env::temp_dir().join(format!(
            "picture-dimension-{}-{}-{}",
            std::process::id(),
            NEXT_CONTEXT.fetch_add(1, std::sync::atomic::Ordering::Relaxed),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        std::fs::create_dir(&scratch).unwrap();
        let file = scratch.join("authored.xlsx");
        let mut workbook = rust_xlsxwriter::Workbook::new();
        workbook.add_worksheet().set_name("Data").unwrap();
        workbook.save(&file).unwrap();
        let editor = XlsxEditor::open(&file).unwrap();
        let sheet = editor.sheet("Data").unwrap().clone();
        let source = std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/picture-reference-001/inputs/single-default.xls");
        let stream = crate::biff_records::read_workbook_stream(&source).unwrap();
        (editor, sheet, stream)
    }

    #[test]
    fn qualified_dimension_changes_only_reference_and_retains_opaque_cells_and_markup() {
        let (mut editor, sheet, stream) = context();
        // Authored typed-value/unknown-markup sentinels,not formula answers.
        let original = format!(
            r#"<s:worksheet xmlns:s="{MAIN_NS}" xmlns:u="urn:opaque"><s:dimension ref="A1:J3" u:keep="yes"><u:opaque>漢字</u:opaque></s:dimension><s:sheetData><s:row r="1"><s:c r="A1" t="b"><s:v>0</s:v></s:c><s:c r="D1" t="e"><s:v>#N/A</s:v></s:c><s:c r="J1" t="inlineStr"><s:is><s:t/></s:is></s:c></s:row><s:row r="3" ht="409.5" customHeight="1"/></s:sheetData><u:after keep="all"/></s:worksheet>"#
        );
        editor.set_part_text(&sheet.part, &original).unwrap();
        assert_eq!(
            preserve_picture_dimension(&mut editor, &sheet, &stream).unwrap(),
            None
        );
        let changed = part_text(&editor.parts, &sheet.part).unwrap();
        let before = roxmltree::Document::parse(&original).unwrap();
        let after = roxmltree::Document::parse(&changed).unwrap();
        let a = before
            .root_element()
            .children()
            .find(|n| n.has_tag_name((MAIN_NS, "dimension")))
            .unwrap();
        let b = after
            .root_element()
            .children()
            .find(|n| n.has_tag_name((MAIN_NS, "dimension")))
            .unwrap();
        assert_eq!(b.attribute("ref"), Some("A1:J1"));
        assert_eq!(b.attribute(("urn:opaque", "keep")), Some("yes"));
        assert_eq!(
            crate::element_inner(&original, a).unwrap(),
            crate::element_inner(&changed, b).unwrap()
        );
        assert_eq!(&original[..a.range().start], &changed[..b.range().start]);
        assert_eq!(&original[a.range().end..], &changed[b.range().end..]);
        assert_eq!(
            preserve_picture_dimension(&mut editor, &sheet, &stream).unwrap(),
            None
        );
        assert_eq!(part_text(&editor.parts, &sheet.part).unwrap(), changed);
    }

    #[test]
    fn qualified_source_empty_row_drops_only_span_and_retains_opaque_row_content() {
        let (mut editor, sheet, _) = context();
        let source = std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/picture-reference-001/inputs/row-column-custom.xls");
        let stream = crate::biff_records::read_workbook_stream(&source).unwrap();
        let original = format!(
            r#"<s:worksheet xmlns:s="{MAIN_NS}" xmlns:u="urn:opaque"><s:dimension ref="A1:J1"/><s:sheetData><s:row r="1" spans="1:10"><s:c r="A1" t="b"><s:v>0</s:v></s:c><s:c r="J1" t="inlineStr"><s:is><s:t/></s:is></s:c></s:row><s:row r="3" spans="1:10" ht="20" customHeight="1" hidden="1" u:keep="yes"><u:opaque>漢字</u:opaque></s:row></s:sheetData></s:worksheet>"#
        );
        editor.set_part_text(&sheet.part, &original).unwrap();
        assert_eq!(
            preserve_picture_dimension(&mut editor, &sheet, &stream).unwrap(),
            None
        );
        let updated = part_text(&editor.parts, &sheet.part).unwrap();
        let a = roxmltree::Document::parse(&original).unwrap();
        let b = roxmltree::Document::parse(&updated).unwrap();
        let old = a
            .descendants()
            .find(|n| n.has_tag_name((MAIN_NS, "row")) && n.attribute("r") == Some("3"))
            .unwrap();
        let new = b
            .descendants()
            .find(|n| n.has_tag_name((MAIN_NS, "row")) && n.attribute("r") == Some("3"))
            .unwrap();
        assert_eq!(new.attribute("spans"), None);
        let attributes = |node: roxmltree::Node<'_, '_>| {
            node.attributes()
                .filter(|a| a.name() != "spans")
                .map(|a| {
                    (
                        a.namespace().map(str::to_owned),
                        a.name().to_owned(),
                        a.value().to_owned(),
                    )
                })
                .collect::<Vec<_>>()
        };
        assert_eq!(attributes(old), attributes(new));
        assert_eq!(
            crate::element_inner(&original, old).unwrap(),
            crate::element_inner(&updated, new).unwrap()
        );
        assert_eq!(
            &original[..old.range().start],
            &updated[..new.range().start]
        );
        assert_eq!(&original[old.range().end..], &updated[new.range().end..]);
    }

    #[test]
    fn unqualified_ranges_return_explicit_reason_without_mutating_any_target_byte() {
        let (mut editor, sheet, stream) = context();
        let valid_cells = r#"<sheetData><row r="1"><c r="A1"/><c r="J1"/></row></sheetData>"#;
        let controls = [
            valid_cells.to_owned(),
            format!(r#"<dimension ref="A1:J3"/><dimension ref="A1:J3"/>{valid_cells}"#),
            r#"<dimension ref="A1:J3"/><sheetData/>"#.to_owned(),
            r#"<dimension ref="A1:J3"/><sheetData><row r="1"><c r="A1"/><c r="J2"/></row></sheetData>"#.to_owned(),
            r#"<dimension ref="A1:J3"/><sheetData><row r="1"><c r="invalid"/></row></sheetData>"#.to_owned(),
            r#"<dimension ref="A1:J3"/><sheetData><row r="1"><c/></row></sheetData>"#.to_owned(),
            r#"<dimension ref="A1:J3"/><sheetData><row r="1"><c r="A1"/><c r="J1"/></row><row r="3" spans="1:10"/></sheetData>"#.to_owned(),
        ];
        for inner in controls {
            let xml = format!(r#"<worksheet xmlns="{MAIN_NS}">{inner}</worksheet>"#);
            editor.set_part_text(&sheet.part, &xml).unwrap();
            assert!(preserve_picture_dimension(&mut editor, &sheet, &stream)
                .unwrap()
                .is_some());
            assert_eq!(part_text(&editor.parts, &sheet.part).unwrap(), xml);
        }
        let records = list_worksheet_root_records(&stream).unwrap();
        let at = records
            .iter()
            .find(|(name, _)| name == "Data")
            .unwrap()
            .1
            .iter()
            .find(|(id, _, _)| *id == 0x0200)
            .unwrap()
            .1;
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><dimension ref="A1:J3"/>{valid_cells}</worksheet>"#
        );
        for change in [(at + 4 + 12, 1), (at + 4 + 4, 0)] {
            let mut malformed = stream.clone();
            malformed[change.0] = change.1;
            editor.set_part_text(&sheet.part, &xml).unwrap();
            assert!(preserve_picture_dimension(&mut editor, &sheet, &malformed)
                .unwrap()
                .is_some());
            assert_eq!(part_text(&editor.parts, &sheet.part).unwrap(), xml);
        }
    }
}

fn markup(frame: &Frame<'_>, rid: usize) -> String {
    let source = frame.source;
    let edit = match source.anchor[0] {
        2 => " editAs=\"oneCell\"",
        3 => " editAs=\"absolute\"",
        _ => "",
    };
    let mut xml = format!("<xdr:twoCellAnchor{edit}>");
    for (name, endpoint) in [("from", frame.geometry.from), ("to", frame.geometry.to)] {
        xml.push_str(&format!("<xdr:{name}><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:{name}>", endpoint[0], endpoint[1], endpoint[2], endpoint[3]));
    }
    xml.push_str(&format!(
        "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{}\" name=\"{}\"",
        source.object_id,
        attribute(&source.name)
    ));
    if let Some(description) = &source.description {
        if !description.is_empty() {
            xml.push_str(&format!(" descr=\"{}\"", attribute(description)));
        }
    }
    // creationId has no established source mapping and varies in reference
    // outputs. It is not invented, copied, normalized or called equivalent.
    xml.push_str("/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>");
    xml.push_str(&format!("<xdr:blipFill><a:blip r:embed=\"rId{rid}\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm"));
    if source.rotation != 0 {
        xml.push_str(&format!(" rot=\"{}\"", source.rotation));
    }
    if source.shape_flags & 0x40 != 0 {
        xml.push_str(" flipH=\"1\"");
    }
    if source.shape_flags & 0x80 != 0 {
        xml.push_str(" flipV=\"1\"");
    }
    let t = frame.geometry.transform;
    xml.push_str(&format!("><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm><a:prstGeom prst=\"rect\"/></xdr:spPr></xdr:pic><xdr:clientData", t[0], t[1], t[2], t[3]));
    if source.object_flags & 1 == 0 {
        xml.push_str(" fLocksWithSheet=\"0\"");
    }
    if source.object_flags & 16 == 0 {
        xml.push_str(" fPrintsWithSheet=\"0\"");
    }
    xml.push_str("/></xdr:twoCellAnchor>");
    xml
}

pub(crate) fn append_part(editor: &mut XlsxEditor, name: &str, bytes: Vec<u8>) -> Result<()> {
    ensure!(
        !editor.parts.iter().any(|p| p.name == name),
        "refusing existing generated picture part {name}"
    );
    editor.parts.push(Part {
        name: name.to_owned(),
        bytes,
        compression: zip::CompressionMethod::Deflated,
        is_dir: false,
    });
    Ok(())
}

pub(crate) fn add_relationship(
    editor: &mut XlsxEditor,
    owner: &str,
    target: &str,
) -> Result<String> {
    let part = relationships_part_path(owner);
    let existing = editor
        .parts
        .iter()
        .find(|p| p.name == part)
        .map(|p| String::from_utf8(p.bytes.clone()))
        .transpose()?;
    let mut used = BTreeSet::new();
    if let Some(text) = &existing {
        let doc = roxmltree::Document::parse(text)?;
        ensure!(
            doc.root_element().has_tag_name((PACKAGE, "Relationships")),
            "invalid source worksheet relationships"
        );
        for n in doc.root_element().children().filter(|n| n.is_element()) {
            ensure!(
                n.has_tag_name((PACKAGE, "Relationship")),
                "unknown worksheet relationship node"
            );
            ensure!(
                used.insert(
                    n.attribute("Id")
                        .context("existing relationship lacks Id")?
                        .to_owned()
                ),
                "duplicate existing relationship Id"
            );
        }
    }
    let index = (1usize..)
        .find(|i| !used.contains(&format!("rId{i}")))
        .context("relationship allocation overflow")?;
    let rid = format!("rId{index}");
    let relation = format!("<Relationship xmlns=\"{PACKAGE}\" Id=\"{rid}\" Type=\"{OFFICE_REL_NS}/drawing\" Target=\"{}\"/>", escape_attr(target));
    if let Some(text) = existing {
        let updated = crate::insert_child_ordered(
            &text,
            "Relationships",
            &relation,
            None,
            &["Relationship"],
        )?;
        editor.set_part_text(&part, &updated)?;
    } else {
        append_part(
            editor,
            &part,
            format!("<Relationships xmlns=\"{PACKAGE}\">{relation}</Relationships>").into_bytes(),
        )?;
    }
    Ok(rid)
}

pub(crate) fn content_type(
    editor: &mut XlsxEditor,
    kind: &str,
    key: &str,
    value: &str,
    content: &str,
) -> Result<()> {
    let part = "[Content_Types].xml";
    let xml = part_text(&editor.parts, part)?;
    let doc = roxmltree::Document::parse(&xml)?;
    ensure!(
        doc.root_element().has_tag_name((CONTENT, "Types")),
        "invalid content types root"
    );
    let found = doc
        .root_element()
        .children()
        .find(|n| n.has_tag_name((CONTENT, kind)) && n.attribute(key) == Some(value));
    if let Some(node) = found {
        ensure!(
            node.attribute("ContentType") == Some(content),
            "conflicting picture content type"
        );
    } else {
        let mark = format!(
            "<{kind} xmlns=\"{CONTENT}\" {key}=\"{}\" ContentType=\"{content}\"/>",
            escape_attr(value)
        );
        let xml =
            crate::insert_child_ordered(&xml, "Types", &mark, None, &["Default", "Override"])?;
        editor.set_part_text(part, &xml)?;
    }
    Ok(())
}

fn gap(sheet: &str, offset: usize, field: &'static str, reason: impl Into<String>) -> Gap {
    Gap {
        sheet: sheet.to_owned(),
        offset,
        field,
        reason: reason.into(),
    }
}

impl Pictures {
    pub(crate) fn apply(
        &self,
        editor: &mut XlsxEditor,
        imported: &ImportedColumns,
    ) -> Result<Summary> {
        let mut gaps: Vec<Gap> = Vec::new();
        let mut summary = Summary {
            source: self.source_count,
            ..Summary::default()
        };
        let grids = if self.pictures.is_empty() {
            None
        } else {
            match WorkbookGrid::parse_pictures(&self.stream) {
                Ok(grids) => Some(grids),
                Err(error) => {
                    gaps.push(gap("", 0, "picture grid", format!("{error:#}")));
                    None
                }
            }
        };
        let sheets = editor.sheets.clone();
        let mut drawing_index = 0usize;
        let mut referenced_media = BTreeSet::new();
        for sheet in &sheets {
            let selected: Vec<_> = self
                .pictures
                .iter()
                .filter(|p| p.sheet == sheet.name)
                .collect();
            let mut frames = Vec::new();
            for picture in &selected {
                if selected
                    .iter()
                    .filter(|p| p.object_id == picture.object_id)
                    .count()
                    != 1
                {
                    gaps.push(gap(
                        &sheet.name,
                        picture.offset,
                        "Obj.id",
                        "duplicate source picture IDs;reference tolerance is not certified valid",
                    ));
                    continue;
                }
                if picture.pib == 0
                    || self
                        .media
                        .get(picture.pib - 1)
                        .and_then(Option::as_ref)
                        .is_none()
                {
                    gaps.push(gap(
                        &sheet.name,
                        picture.offset,
                        "pib",
                        "zero/out-of-range/unqualified image store",
                    ));
                    continue;
                }
                let value = grids
                    .as_ref()
                    .context("source grid unavailable")
                    .and_then(|grids| frame(picture, grids, imported));
                match value {
                    Ok(frame) => frames.push(frame),
                    Err(error) => gaps.push(gap(
                        &sheet.name,
                        picture.offset,
                        "picture geometry",
                        format!("{error:#}"),
                    )),
                }
            }
            let shapes = self.shapes.get(&sheet.name).map_or(&[][..], Vec::as_slice);
            if frames.is_empty() && shapes.is_empty() {
                continue;
            }
            if let Some(first) = frames.first() {
                preserve_picture_columns(
                    editor,
                    sheet,
                    grids.as_ref().context("qualified picture grid missing")?,
                    &self.stream,
                )?;
                if let Some(reason) = preserve_picture_dimension(editor, sheet, &self.stream)? {
                    gaps.push(gap(
                        &sheet.name,
                        first.source.offset,
                        "worksheet dimension",
                        reason,
                    ));
                }
            }
            drawing_index += 1;
            let part = format!("xl/drawings/drawing{drawing_index}.xml");
            let mut xml = format!("<?xml version=\"1.0\" encoding=\"UTF-8\"?><xdr:wsDr xmlns:xdr=\"{XDR}\" xmlns:a=\"{A}\" xmlns:r=\"{OFFICE_REL_NS}\">");
            let mut relationships = format!("<Relationships xmlns=\"{PACKAGE}\">");
            let mut pibs = Vec::new();
            let mut objects = Vec::with_capacity(frames.len() + shapes.len());
            for frame in &frames {
                let pib = frame.source.pib;
                let rid = if let Some(i) = pibs.iter().position(|&p| p == pib) {
                    i + 1
                } else {
                    pibs.push(pib);
                    referenced_media.insert(pib);
                    let rid = pibs.len();
                    let media = self.media[pib - 1]
                        .as_ref()
                        .context("qualified picture media missing")?;
                    let (extension, _, _) = media.storage();
                    relationships.push_str(&format!("<Relationship Id=\"rId{rid}\" Type=\"{OFFICE_REL_NS}/image\" Target=\"../media/image{pib}.{extension}\"/>"));
                    rid
                };
                objects.push((
                    frame.source.offset,
                    frame.source.object_id,
                    Cow::Owned(markup(frame, rid)),
                ));
                gaps.push(gap(
                    &sheet.name,
                    frame.source.offset,
                    "cNvPr.creationId",
                    "unmapped dynamic reference identity;omission remains a full-tree difference",
                ));
                gaps.push(gap(&sheet.name, frame.source.offset, "property inheritance", "observed default picture profile only;general inheritance/effects remain unqualified"));
            }
            for shape in shapes {
                if objects.iter().any(|(_, id, _)| *id == shape.id) {
                    eprintln!(
                        "drawing-source-gap sheet={:?} offset={} reason=conflicting drawing Obj ID",
                        sheet.name, shape.offset
                    );
                    continue;
                }
                objects.push((shape.offset, shape.id, Cow::Borrowed(shape.markup.as_str())));
            }
            if !shapes.is_empty() {
                objects.sort_by_key(|(offset, _, _)| *offset);
            }
            let mut anchors = Vec::with_capacity(objects.len());
            for (object_offset, object_id, markup) in objects {
                let start = xml.len();
                xml.push_str(&markup);
                anchors.push(DrawingAnchor {
                    object_offset,
                    object_id,
                    markup_range: start..xml.len(),
                });
            }
            xml.push_str("</xdr:wsDr>");
            relationships.push_str("</Relationships>");
            let sheet_xml = part_text(&editor.parts, &sheet.part)?;
            let doc = roxmltree::Document::parse(&sheet_xml)?;
            ensure!(
                !doc.root_element()
                    .children()
                    .any(|n| n.has_tag_name((MAIN_NS, "drawing"))),
                "refusing existing generated worksheet drawing"
            );
            let rid = add_relationship(
                editor,
                &sheet.part,
                &format!("../drawings/drawing{drawing_index}.xml"),
            )?;
            let attrs = BTreeMap::from([
                ("xmlns:r".to_owned(), OFFICE_REL_NS.to_owned()),
                ("r:id".to_owned(), rid),
            ]);
            let updated = upsert_root_child(
                &sheet_xml,
                "drawing",
                &attrs,
                &BTreeSet::new(),
                "",
                sheet_order(),
            )?;
            editor.set_part_text(&sheet.part, &updated)?;
            append_part(editor, &part, xml.into_bytes())?;
            if !pibs.is_empty() {
                append_part(
                    editor,
                    &relationships_part_path(&part),
                    relationships.into_bytes(),
                )?;
            }
            content_type(
                editor,
                "Override",
                "PartName",
                &format!("/{part}"),
                DRAWING_CONTENT,
            )?;
            summary.drawings.insert(
                sheet.name.clone(),
                WorksheetDrawing {
                    part,
                    relationship_count: pibs.len(),
                    anchors,
                },
            );
            summary.written += frames.len();
        }
        let mut content_types = BTreeSet::new();
        for (i, media) in self.media.iter().enumerate() {
            let Some(media) = media else { continue };
            let pib = i + 1;
            if matches!(media, Media::Jpeg(_)) && !referenced_media.contains(&pib) {
                continue;
            }
            let (extension, content, bytes) = media.storage();
            append_part(
                editor,
                &format!("xl/media/image{pib}.{extension}"),
                bytes.to_vec(),
            )?;
            content_types.insert((extension, content));
        }
        for (extension, content) in content_types {
            content_type(editor, "Default", "Extension", extension, content)?;
        }
        summary.gaps = self.gaps.len() + gaps.len();
        for issue in self.gaps.iter().chain(&gaps) {
            eprintln!("picture-source-gap sheet={:?} source_offset={} field={:?} reason={:?} status=UNKNOWN", issue.sheet, issue.offset, issue.field, issue.reason);
        }
        eprintln!("picture-conversion source={} written={} unwritten={} gap_fields={} fidelity=INCOMPLETE", summary.source, summary.written, summary.source.saturating_sub(summary.written), summary.gaps);
        Ok(summary)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn fractional_length_is_not_rounded_endpoint_difference() {
        assert_eq!(round(7 * 64, 1024), 0);
        assert_eq!(round(9 * 64, 1024), 1);
        assert_eq!(round((9 - 7) * 64, 1024), 0);
        assert_eq!(round((16 - 8) * 64, 1024), 1);
        assert_eq!(
            attribute("_x0041_\u{1}&\""),
            "_x005F_x0041__x0001_&amp;&quot;"
        );
    }

    #[test]
    fn source_pixel_and_serialized_column_width_are_distinct_units() {
        assert_eq!(column_width(0), "0");
        assert_eq!(column_width(3), "0.428571428571429");
        assert_eq!(column_width(7), "1");
        assert_eq!(column_width(30), "4.28571428571429");
        assert_eq!(column_width(111), "15.8571428571429");
    }
}
