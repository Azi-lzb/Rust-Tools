use crate::{
    cell_range_reference, element_inner, escape_attr, parse_cell_range, part_text,
    read_cell_record, replace_markup, replace_node, rich_string_payload, sheet_order, string_items,
    upsert_root_child,
    xlsx_cell_style::{cell_format, number_format},
    xlsx_date_value::date_format,
    xlsx_differential_styles::qualified_prefix,
    xlsx_worker_import::WorkerImportRange,
    CellCoord, WorksheetAxis, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

type Attributes = BTreeMap<String, Option<String>>;
type Dimensions = BTreeMap<u32, Attributes>;
type Rectangle = (CellCoord, CellCoord);

const PRINT_MIN_WIDTH: usize = 13;
const PRINT_MAX_WIDTH: usize = 60;
const PRINT_WIDTH_PADDING: usize = 3;
const PRINT_DATE_LENGTH: usize = 19;
const PRINT_WIDE_ASCII: &str = "MWmw@%";

#[derive(Default)]
pub(super) struct ImportedLayout {
    rows: Dimensions,
    columns: Dimensions,
    merges: Vec<Rectangle>,
    notes: BTreeMap<String, (String, String)>,
}

impl ImportedLayout {
    pub(super) fn notes_only(
        editor: &XlsxEditor,
        sheet: &str,
        range: &str,
        start: &str,
    ) -> Result<Self> {
        let range = parse_cell_range(range)?;
        let start = CellCoord::parse(start)?;
        let notes = copied_notes(editor, sheet, range, start)?;
        Ok(Self {
            notes,
            ..Self::default()
        })
    }

    pub(super) fn capture(editor: &XlsxEditor, edit: &WorkerImportRange) -> Result<Self> {
        let mut layout = Self::default();
        let want_rows = edit.copy_row_heights || edit.copy_row_hidden;
        let want_cols = edit.copy_column_widths || edit.copy_column_hidden;
        if !want_rows && !want_cols && !edit.copy_merges && !edit.copy_comments {
            return Ok(layout);
        }
        let range = parse_cell_range(&edit.source_range)?;
        let origin = CellCoord::parse(&edit.target_start)?;
        let row_offset = i64::from(origin.row) - i64::from(range.0.row);
        let col_offset = i64::from(origin.col) - i64::from(range.0.col);
        let part = &editor.sheet(&edit.source_sheet)?.part;
        let xml = part_text(&editor.parts, part)?;
        let doc = Document::parse(&xml)?;
        let root = doc.root_element();
        if want_rows {
            let grid = child(root, "sheetData").context("missing source grid")?;
            for row in grid
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "row")))
            {
                let number: u32 = node_number(row, "r")?;
                if !edit.copy_all_row_dimensions && !(range.0.row..=range.1.row).contains(&number) {
                    continue;
                }
                if ![
                    "ht",
                    "customHeight",
                    "hidden",
                    "outlineLevel",
                    "s",
                    "thickTop",
                    "thickBot",
                    "collapsed",
                ]
                .iter()
                .any(|&name| row.attribute(name).is_some())
                {
                    continue;
                }
                let mut patch = Attributes::new();
                if edit.copy_row_heights {
                    let height = valid_dimension(row.attribute("ht"), 409.5)?;
                    patch.insert(
                        "customHeight".to_owned(),
                        height.as_ref().map(|_| "1".to_owned()),
                    );
                    patch.insert("ht".to_owned(), height);
                }
                add_flags(
                    row,
                    edit.copy_row_hidden,
                    edit.copy_outline_levels,
                    &mut patch,
                )?;
                layout
                    .rows
                    .insert(shift_index(number, row_offset, WorksheetAxis::Rows)?, patch);
            }
        }
        if want_cols {
            let ranges = child(root, "cols");
            let static_print = edit.transfer_profile.is_static_print();
            if static_print && edit.copy_column_widths {
                for column in range.0.col..=range.1.col {
                    let target = shift_index(column, col_offset, WorksheetAxis::Columns)?;
                    layout.columns.insert(
                        target,
                        Attributes::from([
                            ("width".to_owned(), Some("13".to_owned())),
                            ("customWidth".to_owned(), Some("1".to_owned())),
                        ]),
                    );
                }
            }
            for col in ranges
                .into_iter()
                .flat_map(|node| node.children())
                .filter(|node| node.has_tag_name((MAIN_NS, "col")))
            {
                let mut first: u32 = node_number(col, "min")?;
                let mut last: u32 = node_number(col, "max")?;
                ensure!(
                    first != 0 && first <= last && last <= WorksheetAxis::Columns.limit(),
                    "invalid source columns"
                );
                if static_print {
                    last = first;
                }
                if !edit.copy_all_column_dimensions {
                    first = first.max(range.0.col);
                    last = last.min(range.1.col);
                }
                let mut patch = Attributes::new();
                if edit.copy_column_widths {
                    let width = valid_dimension(col.attribute("width"), 255.0)?
                        .unwrap_or_else(|| "13".to_owned());
                    patch.insert("width".to_owned(), Some(width));
                    patch.insert("customWidth".to_owned(), Some("1".to_owned()));
                }
                add_flags(
                    col,
                    edit.copy_column_hidden,
                    edit.copy_outline_levels,
                    &mut patch,
                )?;
                for number in first..=last {
                    layout.columns.insert(
                        shift_index(number, col_offset, WorksheetAxis::Columns)?,
                        patch.clone(),
                    );
                }
            }
        }
        if edit.copy_merges {
            for merged in sheet_merges(root)? {
                if overlaps(merged, range) {
                    ensure!(
                        contains(range, merged.0) && contains(range, merged.1),
                        "import cuts through source merge"
                    );
                    layout.merges.push((
                        shift_cell(merged.0, row_offset, col_offset)?,
                        shift_cell(merged.1, row_offset, col_offset)?,
                    ));
                }
            }
        }
        if edit.copy_comments {
            layout.notes = copied_notes(editor, &edit.source_sheet, range, origin)?;
            for address in layout.notes.keys() {
                let target = CellCoord::parse(address)?;
                ensure!(
                    !layout
                        .merges
                        .iter()
                        .any(|&merged| contains(merged, target) && target != merged.0),
                    "cannot copy a note on a merged non-anchor"
                );
            }
        }
        Ok(layout)
    }

    pub(super) fn apply(self, editor: &mut XlsxEditor, target: &str) -> Result<()> {
        for (address, (text, author)) in self.notes {
            editor.set_worker_comment(target, &address, Some(&text), Some(&author))?;
        }
        if !self.rows.is_empty() || !self.columns.is_empty() || !self.merges.is_empty() {
            let part = editor.sheet(target)?.part.clone();
            let mut xml = part_text(&editor.parts, &part)?;
            {
                let doc = Document::parse(&xml)?;
                ensure!(
                    child(doc.root_element(), "sheetProtection").is_none(),
                    "import to protected worksheet"
                );
            }
            if !self.rows.is_empty() {
                xml = apply_rows(&xml, self.rows)?;
            }
            if !self.columns.is_empty() {
                xml = apply_columns(&xml, self.columns)?;
            }
            if !self.merges.is_empty() {
                xml = apply_merges(&xml, &self.merges)?;
            }
            editor.set_part_text(&part, &xml)?;
        }
        Ok(())
    }
}

fn copied_notes(
    editor: &XlsxEditor,
    sheet: &str,
    range: Rectangle,
    origin: CellCoord,
) -> Result<BTreeMap<String, (String, String)>> {
    let row_offset = i64::from(origin.row) - i64::from(range.0.row);
    let col_offset = i64::from(origin.col) - i64::from(range.0.col);
    let mut notes = BTreeMap::new();
    for (address, note) in editor.read_worker_comments(sheet)? {
        let cell = CellCoord::parse(&address)?;
        if contains(range, cell) {
            notes.insert(shift_cell(cell, row_offset, col_offset)?.reference(), note);
        }
    }
    Ok(notes)
}

pub(super) fn fit_static_print_columns(editor: &mut XlsxEditor, sheet: &str) -> Result<()> {
    let part = editor.sheet(sheet)?.part.clone();
    let xml = part_text(&editor.parts, &part)?;
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    let grid = child(root, "sheetData").context("missing static print worksheet grid")?;
    let spans = sheet_merges(root)?
        .into_iter()
        .map(|(first, last)| ((first.row, first.col), last.col))
        .collect::<BTreeMap<_, _>>();
    let styles = editor
        .styles_part
        .as_deref()
        .map(|part| part_text(&editor.parts, part))
        .transpose()?;
    let styles_doc = styles.as_deref().map(Document::parse).transpose()?;
    let strings = editor
        .shared_strings_part
        .as_deref()
        .map(|part| part_text(&editor.parts, part))
        .transpose()?;
    let string_doc = strings.as_deref().map(Document::parse).transpose()?;
    let shared = string_doc
        .as_ref()
        .map(|doc| string_items(doc).collect::<Vec<_>>());
    let mut dates = BTreeMap::new();
    let mut widths = BTreeMap::<u32, usize>::new();
    for cell in grid
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "c")))
    {
        let at = CellCoord::parse(
            cell.attribute("r")
                .context("missing static print cell address")?,
        )?;
        let record = read_cell_record(
            cell,
            || Ok(String::new()),
            |index, _| {
                let node = shared
                    .as_ref()
                    .and_then(|entries| entries.get(index))
                    .context("invalid static print shared string")?;
                Ok(Some(rich_string_payload(*node)?))
            },
        )?;
        let Some(value) = record.value.filter(|value| !value.is_empty()) else {
            continue;
        };
        let length = match record.value_type.as_deref() {
            Some("b") => print_length(if matches!(value.as_str(), "1" | "true") {
                "True"
            } else {
                "False"
            }),
            Some("d") => PRINT_DATE_LENGTH,
            None | Some("n") => {
                let index = cell
                    .attribute("s")
                    .map(str::parse::<usize>)
                    .transpose()?
                    .unwrap_or(0);
                let dated = if let Some(&dated) = dates.get(&index) {
                    dated
                } else {
                    let dated = if let Some(styles) = &styles_doc {
                        let root = styles.root_element();
                        let (id, code) = number_format(root, cell_format(root, index)?)?;
                        date_format(id, code)
                    } else {
                        false
                    };
                    dates.insert(index, dated);
                    dated
                };
                if dated {
                    PRINT_DATE_LENGTH
                } else {
                    print_length(&display_number(value.parse()?))
                }
            }
            _ => print_length(&value),
        };
        if length == 0 {
            continue;
        }
        let last = *spans.get(&(at.row, at.col)).unwrap_or(&at.col);
        let width = (length + PRINT_WIDTH_PADDING)
            .div_ceil((last - at.col + 1) as usize)
            .clamp(PRINT_MIN_WIDTH, PRINT_MAX_WIDTH);
        for column in at.col..=last {
            widths
                .entry(column)
                .and_modify(|saved| *saved = (*saved).max(width))
                .or_insert(width);
        }
    }
    if widths.is_empty() {
        return Ok(());
    }
    let widths = widths
        .into_iter()
        .map(|(column, width)| {
            let patch = Attributes::from([
                ("width".to_owned(), Some(width.to_string())),
                ("customWidth".to_owned(), Some("1".to_owned())),
            ]);
            (column, patch)
        })
        .collect();
    editor.set_part_text(&part, &apply_columns(&xml, widths)?)
}

fn print_length(value: &str) -> usize {
    value
        .split('\n')
        .map(|line| {
            line.trim_end()
                .chars()
                .map(|ch| {
                    if ch.is_ascii() && !PRINT_WIDE_ASCII.contains(ch) {
                        1
                    } else {
                        2
                    }
                })
                .sum()
        })
        .max()
        .unwrap_or(0)
}

fn display_number(number: f64) -> String {
    if number != 0.0 && number.abs() < 1e-4 {
        let exponent = format!("{number:e}");
        if let Some((digits, scale)) = exponent.split_once('e') {
            if let Ok(scale) = scale.parse::<i32>() {
                return format!("{digits}e{scale:+03}");
            }
        }
    }
    number.to_string()
}

fn apply_rows(xml: &str, mut requests: Dimensions) -> Result<String> {
    let doc = Document::parse(xml)?;
    let grid = child(doc.root_element(), "sheetData").context("missing destination grid")?;
    let prefix = qualified_prefix(xml, grid)?;
    let mut rendered = BTreeMap::new();
    for row in grid.children().filter(Node::is_element) {
        ensure!(
            row.has_tag_name((MAIN_NS, "row")),
            "unknown destination grid element"
        );
        let number: u32 = node_number(row, "r")?;
        let raw = &xml[row.range()];
        let value = if let Some(patch) = requests.remove(&number) {
            let (attrs, removes) = separate(patch);
            replace_markup(raw, &element_inner(xml, row)?, &attrs, &removes)?
        } else {
            raw.to_owned()
        };
        ensure!(
            rendered.insert(number, value).is_none(),
            "duplicate destination row"
        );
    }
    for (number, patch) in requests {
        rendered.insert(
            number,
            format!(r#"<{prefix}row r="{number}"{}/>"#, render_attrs(&patch)),
        );
    }
    let inner = rendered.into_values().collect::<String>();
    replace_node(xml, grid, &inner, &BTreeMap::new(), &BTreeSet::new())
}

fn apply_columns(xml: &str, mut requests: Dimensions) -> Result<String> {
    let doc = Document::parse(xml)?;
    let root = doc.root_element();
    let cols = child(root, "cols");
    let prefix = qualified_prefix(xml, cols.unwrap_or(root))?;
    let mut rendered = BTreeMap::new();
    let mut previous = 0;
    for col in cols
        .into_iter()
        .flat_map(|node| node.children())
        .filter(Node::is_element)
    {
        ensure!(
            col.has_tag_name((MAIN_NS, "col")),
            "unsupported destination column metadata"
        );
        let first: u32 = node_number(col, "min")?;
        let last: u32 = node_number(col, "max")?;
        ensure!(
            first > previous && first <= last && last <= WorksheetAxis::Columns.limit(),
            "invalid destination column spans"
        );
        previous = last;
        let overlapping = requests
            .range(first..=last)
            .map(|(&index, _)| index)
            .collect::<Vec<_>>();
        if overlapping.is_empty() {
            rendered.insert(first, xml[col.range()].to_owned());
            continue;
        }
        let mut start = first;
        for column in overlapping {
            if start < column {
                rendered.insert(
                    start,
                    column_span(xml, col, start, column - 1, Attributes::new())?,
                );
            }
            let patch = requests.remove(&column).context("missing column patch")?;
            rendered.insert(column, column_span(xml, col, column, column, patch)?);
            start = column + 1;
        }
        if start <= last {
            rendered.insert(
                start,
                column_span(xml, col, start, last, Attributes::new())?,
            );
        }
    }
    for (column, patch) in requests {
        rendered.insert(
            column,
            format!(
                r#"<{prefix}col min="{column}" max="{column}"{}/>"#,
                render_attrs(&patch)
            ),
        );
    }
    let inner = rendered.into_values().collect::<String>();
    upsert_root_child(
        xml,
        "cols",
        &BTreeMap::new(),
        &BTreeSet::new(),
        &inner,
        sheet_order(),
    )
}

fn column_span(
    xml: &str,
    source: Node<'_, '_>,
    first: u32,
    last: u32,
    mut patch: Attributes,
) -> Result<String> {
    patch.insert("min".to_owned(), Some(first.to_string()));
    patch.insert("max".to_owned(), Some(last.to_string()));
    let (attrs, removes) = separate(patch);
    replace_markup(
        &xml[source.range()],
        &element_inner(xml, source)?,
        &attrs,
        &removes,
    )
}

fn apply_merges(xml: &str, requested: &[Rectangle]) -> Result<String> {
    let doc = Document::parse(xml)?;
    let root = doc.root_element();
    let block = child(root, "mergeCells");
    let prefix = qualified_prefix(xml, block.unwrap_or(root))?;
    let mut known = sheet_merges(root)?;
    let mut inner = block
        .map(|node| element_inner(xml, node))
        .transpose()?
        .unwrap_or_default();
    for &range in requested {
        if known.contains(&range) {
            continue;
        }
        ensure!(
            !known.iter().any(|&other| overlaps(range, other)),
            "overlapping destination merges"
        );
        inner.push_str(&format!(
            r#"<{prefix}mergeCell ref="{}"/>"#,
            cell_range_reference(range.0, range.1)
        ));
        known.push(range);
    }
    let count = BTreeMap::from([("count".to_owned(), known.len().to_string())]);
    upsert_root_child(
        xml,
        "mergeCells",
        &count,
        &BTreeSet::new(),
        &inner,
        sheet_order(),
    )
}

fn sheet_merges(root: Node<'_, '_>) -> Result<Vec<Rectangle>> {
    child(root, "mergeCells")
        .into_iter()
        .flat_map(|node| node.children())
        .filter(|node| node.has_tag_name((MAIN_NS, "mergeCell")))
        .map(|merge| {
            parse_cell_range(
                merge
                    .attribute("ref")
                    .context("missing merge coordinates")?,
            )
        })
        .collect()
}

fn valid_dimension(value: Option<&str>, max: f64) -> Result<Option<String>> {
    if let Some(value) = value {
        let number: f64 = value.parse().context("invalid source dimension")?;
        ensure!(
            number.is_finite() && (0.0..=max).contains(&number),
            "source dimension out of bounds"
        );
        Ok(Some(value.to_owned()))
    } else {
        Ok(None)
    }
}

fn add_flags(
    node: Node<'_, '_>,
    hidden: bool,
    outlined: bool,
    patch: &mut Attributes,
) -> Result<()> {
    if hidden {
        let flag = node.attribute("hidden").unwrap_or("0");
        ensure!(
            matches!(flag, "0" | "1" | "true" | "false"),
            "invalid hidden flag"
        );
        patch.insert("hidden".to_owned(), Some(flag.to_owned()));
    }
    if outlined {
        let level: u8 = node.attribute("outlineLevel").unwrap_or("0").parse()?;
        ensure!(level <= 7, "invalid outline level");
        patch.insert("outlineLevel".to_owned(), Some(level.to_string()));
    }
    Ok(())
}

fn node_number(node: Node<'_, '_>, name: &str) -> Result<u32> {
    Ok(node
        .attribute(name)
        .with_context(|| format!("missing {name} attribute"))?
        .parse()?)
}

fn shift_index(index: u32, offset: i64, axis: WorksheetAxis) -> Result<u32> {
    let number = i64::from(index) + offset;
    ensure!(
        (1..=i64::from(axis.limit())).contains(&number),
        "imported dimension outside worksheet"
    );
    Ok(number as u32)
}

fn shift_cell(cell: CellCoord, rows: i64, columns: i64) -> Result<CellCoord> {
    Ok(CellCoord {
        row: shift_index(cell.row, rows, WorksheetAxis::Rows)?,
        col: shift_index(cell.col, columns, WorksheetAxis::Columns)?,
    })
}

fn contains((first, last): Rectangle, cell: CellCoord) -> bool {
    (first.row..=last.row).contains(&cell.row) && (first.col..=last.col).contains(&cell.col)
}

fn overlaps((a, b): Rectangle, (c, d): Rectangle) -> bool {
    a.row <= d.row && c.row <= b.row && a.col <= d.col && c.col <= b.col
}

fn render_attrs(patch: &Attributes) -> String {
    patch
        .iter()
        .filter_map(|(name, value)| Some(format!(r#" {name}="{}""#, escape_attr(value.as_ref()?))))
        .collect()
}

fn separate(patch: Attributes) -> (BTreeMap<String, String>, BTreeSet<String>) {
    let mut attrs = BTreeMap::new();
    let mut removes = BTreeSet::new();
    for (name, value) in patch {
        if let Some(value) = value {
            attrs.insert(name, value);
        } else {
            removes.insert(name);
        }
    }
    (attrs, removes)
}

fn child<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    node.children()
        .find(|child| child.has_tag_name((MAIN_NS, name)))
}
