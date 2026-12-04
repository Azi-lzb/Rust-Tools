use super::{
    cell_range_reference, closing_tag_start, escape_text, escape_xstring, include_dimension_coord,
    independent_calc::shared::Groups, literal_cell_markup, parse_cell_range, part_text,
    replace_markup, replace_or_create_cell, start_tag_end, string_items,
    xlsx_differential_styles::qualified_prefix, xlsx_number_format_edit::number_format_style,
    CellCoord, CellValue, WorksheetAxis, XlsxEditor, XlsxNumberFormat, MAIN_NS,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

/// A write to an unoccupied coordinate in an existing worksheet.
#[derive(Clone, Debug, PartialEq)]
pub struct XlsxAppendCell {
    pub sheet: String,
    pub address: String,
    pub value: XlsxAppendValue,
}

#[derive(Clone, Debug, PartialEq)]
pub enum XlsxAppendValue {
    Literal(CellValue),
    Formula(String),
    /// A serial expressed in the destination workbook's date system.
    DateTime {
        serial: String,
        number_format: String,
    },
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum XlsxWriteMode {
    Append,
    OverwriteExisting,
}

pub(crate) struct XlsxBatchCell {
    pub edit: XlsxAppendCell,
    pub mode: XlsxWriteMode,
}

type Cells<'a> = BTreeMap<u32, (&'a XlsxAppendValue, XlsxWriteMode)>;
type RowEdits<'a> = BTreeMap<u32, Cells<'a>>;
type Bounds = (CellCoord, CellCoord);
type XmlEdits = Vec<(Range<usize>, String)>;

impl XlsxEditor {
    /// Apply a batch of append cells once per worksheet. Candidate publication
    /// remains the caller's responsibility. Existing formulas are not evaluated.
    pub fn apply_append_batch(&mut self, edits: &[XlsxAppendCell]) -> Result<()> {
        self.apply_writes(edits.iter().map(|edit| (edit, XlsxWriteMode::Append)))
    }

    pub(crate) fn apply_cell_batch(&mut self, edits: &[XlsxBatchCell]) -> Result<()> {
        self.apply_writes(edits.iter().map(|op| (&op.edit, op.mode)))
    }

    fn apply_writes<'a>(
        &mut self,
        edits: impl Iterator<Item = (&'a XlsxAppendCell, XlsxWriteMode)>,
    ) -> Result<()> {
        let mut edits = edits.peekable();
        if edits.peek().is_none() {
            return Ok(());
        }
        ensure!(
            !self.parts.iter().any(|part| {
                part.name
                    .split('/')
                    .next()
                    .is_some_and(|name| name.eq_ignore_ascii_case("_xmlsignatures"))
            }),
            "batch append to a signed workbook is unsupported"
        );

        let mut sheets = BTreeMap::<&str, RowEdits<'_>>::new();
        let mut has_overwrite = false;
        let mut uses_dates = false;
        let mut adds_formula = false;
        for (edit, mode) in edits {
            if mode == XlsxWriteMode::OverwriteExisting {
                overwrite_value(&edit.value)?;
                has_overwrite = true;
            }
            uses_dates |= matches!(edit.value, XlsxAppendValue::DateTime { .. });
            adds_formula |= matches!(edit.value, XlsxAppendValue::Formula(_));
            let part = self.sheet(&edit.sheet)?.part.as_str();
            let coord = CellCoord::parse(&edit.address)?;
            let row = sheets
                .entry(part)
                .or_default()
                .entry(coord.row)
                .or_default();
            ensure!(
                row.insert(coord.col, (&edit.value, mode)).is_none(),
                "duplicate append destination {:?}!{}",
                edit.sheet,
                coord.reference()
            );
        }

        if has_overwrite {
            let rels = part_text(&self.parts, "_rels/.rels")?;
            let doc = Document::parse(&rels).context("parse package relationships")?;
            ensure!(
                !doc.root_element().children().any(|node| {
                    node.has_tag_name("Relationship")
                        && node
                            .attribute("Type")
                            .is_some_and(|kind| kind.ends_with("/digital-signature/origin"))
                }),
                "batch overwrite of a signed workbook is unsupported"
            );
        }

        let mut styles = DateStyles::default();
        if uses_dates {
            let part = self
                .styles_part
                .as_deref()
                .context("date append requires a workbook styles part")?;
            styles.xml = Some(part_text(&self.parts, part)?);
        }

        let mut parts = Vec::with_capacity(sheets.len());
        let mut bounds = Vec::with_capacity(sheets.len());
        let mut strings = SharedValues {
            editor: self,
            writable: None,
        };
        for (part, rows) in sheets {
            let xml = part_text(&self.parts, part)?;
            let (updated, dimension) = edit_worksheet(&xml, &rows, &mut styles, &mut strings)
                .with_context(|| format!("apply batch to worksheet part {part}"))?;
            parts.push((part.to_owned(), updated));
            if let Some(dimension) = dimension {
                bounds.push((part.to_owned(), dimension));
            }
        }
        if styles.changed {
            parts.push((
                self.styles_part
                    .clone()
                    .context("date append requires a workbook styles part")?,
                styles.xml.context("missing staged styles")?,
            ));
        }
        let chain = if adds_formula {
            self.prepare_calculation_chain_removal(&mut parts)?
        } else {
            None
        };
        let updates = parts
            .into_iter()
            .map(|(name, xml)| {
                let index = self
                    .parts
                    .iter()
                    .position(|part| part.name == name)
                    .with_context(|| format!("missing append part {name}"))?;
                Ok((index, xml.into_bytes()))
            })
            .collect::<Result<Vec<_>>>()?;

        for (index, bytes) in updates {
            self.parts[index].bytes = bytes;
        }
        if let Some(chain) = chain {
            self.parts.retain(|part| part.name != chain);
        }
        self.dimension_bounds.extend(bounds);
        Ok(())
    }
}

struct SharedValues<'a> {
    editor: &'a XlsxEditor,
    writable: Option<Vec<bool>>,
}

impl SharedValues<'_> {
    fn writable(&mut self, index: usize) -> Result<bool> {
        if self.writable.is_none() {
            let part = self
                .editor
                .shared_strings_part
                .as_deref()
                .context("shared string target has no shared strings part")?;
            let xml = part_text(&self.editor.parts, part)?;
            let doc = Document::parse(&xml).context("parse shared strings")?;
            self.writable = Some(string_items(&doc).map(plain_nonempty_text).collect());
        }
        Ok(self
            .writable
            .as_ref()
            .and_then(|entries| entries.get(index))
            == Some(&true))
    }
}

#[derive(Default)]
struct DateStyles {
    xml: Option<String>,
    changed: bool,
    by_base: BTreeMap<usize, BTreeMap<String, usize>>,
}

impl DateStyles {
    fn index(&mut self, base: usize, format: &str) -> Result<usize> {
        let cached = self.by_base.entry(base).or_default();
        if let Some(&index) = cached.get(format) {
            return Ok(index);
        }
        let xml = self
            .xml
            .as_mut()
            .context("date append requires a workbook styles part")?;
        let (index, updated) = number_format_style(xml, base, XlsxNumberFormat::Custom(format))?;
        self.changed |= *xml != updated;
        *xml = updated;
        cached.insert(format.to_owned(), index);
        Ok(index)
    }
}

fn main_child<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    node.children()
        .find(|child| child.has_tag_name((MAIN_NS, name)))
}

fn edit_worksheet(
    xml: &str,
    edits: &RowEdits<'_>,
    styles: &mut DateStyles,
    strings: &mut SharedValues<'_>,
) -> Result<(String, Option<Bounds>)> {
    let document = Document::parse(xml).context("parse worksheet XML")?;
    let root = document.root_element();
    ensure!(
        root.has_tag_name((MAIN_NS, "worksheet")),
        "unexpected worksheet root"
    );
    ensure!(
        main_child(root, "sheetProtection").is_none(),
        "batch append to a protected worksheet is unsupported"
    );
    let mut data = root
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "sheetData")));
    let grid = data.next().context("worksheet has no sheetData")?;
    ensure!(data.next().is_none(), "duplicate worksheet sheetData");
    let edits_by_cell = || edits.values().flat_map(|row| row.values());
    let appends = edits_by_cell().any(|(_, mode)| *mode == XlsxWriteMode::Append);
    let overwrites = edits_by_cell().any(|(_, mode)| *mode == XlsxWriteMode::OverwriteExisting);
    let dimension = appends.then(|| main_child(root, "dimension")).flatten();
    let mut bounds: Option<Bounds> = dimension
        .and_then(|node| node.attribute("ref"))
        .map(parse_cell_range)
        .transpose()?;
    let rows = inspect_grid(root, grid, edits, &mut bounds, overwrites)?;
    let uses_dates =
        edits_by_cell().any(|(value, _)| matches!(value, XlsxAppendValue::DateTime { .. }));
    let columns = if uses_dates {
        column_styles(root)?
    } else {
        Vec::new()
    };

    let mut changes = Vec::new();
    let mut pending = edits.iter().peekable();
    let grid_prefix = qualified_prefix(xml, grid)?;
    for (number, row) in rows {
        let mut preceding = String::new();
        while pending.peek().is_some_and(|entry| *entry.0 < number) {
            let (&r, cells) = pending.next().expect("checked pending row");
            preceding.push_str(&new_row(r, cells, &grid_prefix, &columns, styles)?);
        }
        if !preceding.is_empty() {
            let at = row.range().start;
            changes.push((at..at, preceding));
        }
        if pending.peek().is_some_and(|entry| *entry.0 == number) {
            let (_, cells) = pending.next().expect("checked pending row");
            patch_row(
                xml,
                row,
                number,
                cells,
                &columns,
                styles,
                strings,
                &mut changes,
            )?;
        }
    }
    let mut following = String::new();
    for (&number, cells) in pending {
        following.push_str(&new_row(number, cells, &grid_prefix, &columns, styles)?);
    }
    insert_at_end(xml, grid, None, following, &mut changes)?;
    if !appends {
        return Ok((splice_xml(xml, changes)?, None));
    }
    for (&row, cells) in edits {
        for &col in cells.keys() {
            include_dimension_coord(&mut bounds, CellCoord { row, col });
        }
    }
    let bounds = bounds.context("batch append worksheet without any cells")?;
    let reference = cell_range_reference(bounds.0, bounds.1);
    if let Some(dimension) = dimension {
        if dimension.attribute("ref") != Some(reference.as_str()) {
            let range = dimension.range();
            let updated = replace_markup(
                &xml[range.clone()],
                "",
                &BTreeMap::from([("ref".to_owned(), reference)]),
                &BTreeSet::new(),
            )?;
            changes.push((range, updated));
        }
    } else {
        let at = root
            .children()
            .find(|node| node.is_element() && !node.has_tag_name((MAIN_NS, "sheetPr")))
            .context("worksheet without children")?
            .range()
            .start;
        let prefix = qualified_prefix(xml, root)?;
        changes.push((at..at, format!(r#"<{prefix}dimension ref="{reference}"/>"#)));
    }
    Ok((splice_xml(xml, changes)?, Some(bounds)))
}

fn inspect_grid<'a, 'input>(
    root: Node<'a, 'input>,
    grid: Node<'a, 'input>,
    edits: &RowEdits<'_>,
    bounds: &mut Option<Bounds>,
    overwrites: bool,
) -> Result<Vec<(u32, Node<'a, 'input>)>> {
    for merged in main_child(root, "mergeCells")
        .into_iter()
        .flat_map(|node| node.children())
        .filter(|node| node.has_tag_name((MAIN_NS, "mergeCell")))
    {
        let reference = merged.attribute("ref").context("missing merge reference")?;
        let limits = parse_cell_range(reference)?;
        check_footprint(edits, limits, "merged range", reference)?;
        include_dimension_coord(bounds, limits.0);
        include_dimension_coord(bounds, limits.1);
    }

    let mut rows = Vec::new();
    let mut last_row = 0;
    let mut shared = overwrites.then(Groups::default);
    for row in grid.children().filter(Node::is_element) {
        ensure!(
            row.has_tag_name((MAIN_NS, "row")),
            "unexpected worksheet grid element"
        );
        let number: u32 = row
            .attribute("r")
            .context("row address is missing")?
            .parse()?;
        ensure!(
            last_row < number && number <= WorksheetAxis::Rows.limit(),
            "invalid worksheet row order or address"
        );
        last_row = number;
        let mut last_col = 0;
        let mut extension_seen = false;
        for cell in row.children().filter(Node::is_element) {
            if cell.has_tag_name((MAIN_NS, "extLst")) {
                extension_seen = true;
                continue;
            }
            ensure!(
                !extension_seen && cell.has_tag_name((MAIN_NS, "c")),
                "unexpected worksheet row element"
            );
            let coord = cell_coord(cell)?;
            ensure!(
                coord.row == number && last_col < coord.col,
                "invalid worksheet cell order or address"
            );
            last_col = coord.col;
            include_dimension_coord(bounds, coord);
            let mut formulas = cell
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "f")));
            if let Some(formula) = formulas.next() {
                let reference = formula.attribute("ref");
                let limits = reference.map(parse_cell_range).transpose()?;
                if let Some((limits, reference)) = limits.zip(reference) {
                    check_footprint(edits, limits, "formula range", reference)?;
                }
                if let Some(shared) = &mut shared {
                    ensure!(
                        formulas.next().is_none(),
                        "duplicate formula declarations at {}",
                        coord.reference()
                    );
                    match formula.attribute("t") {
                        Some("shared") => shared.record(coord, formula)?,
                        Some("array" | "dataTable") => ensure!(
                            limits.is_some_and(|(first, _)| first == coord),
                            "unsupported grouped formula geometry at {}",
                            coord.reference()
                        ),
                        Some("normal") | None => {}
                        Some(kind) => {
                            bail!("unsupported formula type {kind:?} at {}", coord.reference())
                        }
                    }
                }
            }
        }
        rows.push((number, row));
    }
    if let Some(shared) = shared {
        for member in shared.members()? {
            member?;
        }
    }
    Ok(rows)
}

fn check_footprint(
    edits: &RowEdits<'_>,
    (first, last): Bounds,
    kind: &str,
    reference: &str,
) -> Result<()> {
    for (&row, cells) in edits.range(first.row..=last.row) {
        if let Some((&col, _)) = cells.range(first.col..=last.col).next() {
            bail!(
                "append destination {} intersects {kind} {reference}",
                CellCoord { row, col }.reference()
            );
        }
    }
    Ok(())
}

fn cell_coord(node: Node<'_, '_>) -> Result<CellCoord> {
    CellCoord::parse(
        node.attribute("r")
            .context("worksheet cell address is missing")?,
    )
}

pub(super) fn column_styles(root: Node<'_, '_>) -> Result<Vec<usize>> {
    let limit = WorksheetAxis::Columns.limit() as usize;
    let mut result = vec![0; limit + 1];
    for col in root
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "cols")))
        .flat_map(|cols| cols.children())
        .filter(|node| node.has_tag_name((MAIN_NS, "col")))
    {
        let Some(style) = col.attribute("style") else {
            continue;
        };
        let min: usize = col
            .attribute("min")
            .context("missing column lower bound")?
            .parse()?;
        let max: usize = col
            .attribute("max")
            .context("missing column upper bound")?
            .parse()?;
        ensure!(
            1 <= min && min <= max && max <= limit,
            "invalid styled column range"
        );
        result[min..=max].fill(style.parse().context("invalid column style")?);
    }
    Ok(result)
}

fn new_row(
    row: u32,
    cells: &Cells<'_>,
    prefix: &str,
    columns: &[usize],
    styles: &mut DateStyles,
) -> Result<String> {
    let mut markup = format!(r#"<{prefix}row r="{row}">"#);
    for (&col, &(value, mode)) in cells {
        let coord = CellCoord { row, col };
        require_append(mode, coord)?;
        let column_style = columns.get(col as usize).copied().unwrap_or(0);
        markup.push_str(&render_cell(
            "",
            prefix,
            coord,
            value,
            column_style,
            styles,
        )?);
    }
    markup.push_str(&format!("</{prefix}row>"));
    Ok(markup)
}

fn patch_row(
    xml: &str,
    row: Node<'_, '_>,
    number: u32,
    cells: &Cells<'_>,
    columns: &[usize],
    styles: &mut DateStyles,
    strings: &mut SharedValues<'_>,
    changes: &mut XmlEdits,
) -> Result<()> {
    let prefix = qualified_prefix(xml, row)?;
    let row_style = if matches!(row.attribute("customFormat"), Some("1" | "true")) {
        parse_style(row.attribute("s"))?
    } else {
        None
    };
    let default_style = |col: u32| {
        row_style
            .or_else(|| columns.get(col as usize).copied())
            .unwrap_or(0)
    };
    let mut pending = cells.iter().peekable();
    for cell in row
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "c")))
    {
        let coord = cell_coord(cell)?;
        let mut preceding = String::new();
        while pending.peek().is_some_and(|entry| *entry.0 < coord.col) {
            let (&col, &(value, mode)) = pending.next().expect("checked pending cell");
            let coord = CellCoord { row: number, col };
            require_append(mode, coord)?;
            preceding.push_str(&render_cell(
                "",
                &prefix,
                coord,
                value,
                default_style(col),
                styles,
            )?);
        }
        if !preceding.is_empty() {
            let at = cell.range().start;
            changes.push((at..at, preceding));
        }
        if pending.peek().is_some_and(|entry| *entry.0 == coord.col) {
            let (_, &(value, mode)) = pending.next().expect("checked pending cell");
            if mode == XlsxWriteMode::OverwriteExisting {
                overwrite_cell(xml, cell, coord, overwrite_value(value)?, strings, changes)?;
                continue;
            }
            check_empty_cell(cell, coord)?;
            let base =
                parse_style(cell.attribute("s"))?.unwrap_or_else(|| default_style(coord.col));
            let range = cell.range();
            let prefix = qualified_prefix(xml, cell)?;
            let updated = render_cell(&xml[range.clone()], &prefix, coord, value, base, styles)?;
            changes.push((range, updated));
        }
    }
    let mut following = String::new();
    for (&col, &(value, mode)) in pending {
        let coord = CellCoord { row: number, col };
        require_append(mode, coord)?;
        following.push_str(&render_cell(
            "",
            &prefix,
            coord,
            value,
            default_style(col),
            styles,
        )?);
    }
    let extension = main_child(row, "extLst").map(|node| node.range().start);
    insert_at_end(xml, row, extension, following, changes)
}

fn require_append(mode: XlsxWriteMode, coord: CellCoord) -> Result<()> {
    ensure!(
        mode == XlsxWriteMode::Append,
        "overwrite destination {} does not exist",
        coord.reference()
    );
    Ok(())
}

fn overwrite_value(value: &XlsxAppendValue) -> Result<&CellValue> {
    match value {
        XlsxAppendValue::Literal(
            value @ (CellValue::Text(_)
            | CellValue::Number(_)
            | CellValue::Boolean(_)
            | CellValue::Blank),
        ) => Ok(value),
        _ => bail!("overwrite requires a text, decimal, boolean or blank value"),
    }
}

fn overwrite_cell(
    xml: &str,
    cell: Node<'_, '_>,
    coord: CellCoord,
    value: &CellValue,
    strings: &mut SharedValues<'_>,
    changes: &mut XmlEdits,
) -> Result<()> {
    let mut children = cell.children().filter(Node::is_element);
    let old = children.next().with_context(|| {
        format!(
            "overwrite destination {} has no stored value",
            coord.reference()
        )
    })?;
    ensure!(
        cell.attributes().all(|attribute| {
            attribute.namespace().is_none() && matches!(attribute.name(), "r" | "s" | "t" | "ph")
        }) && children.next().is_none()
            && cell
                .children()
                .all(|node| !node.is_text()
                    || node.text().is_some_and(|text| text.trim().is_empty())),
        "overwrite destination {} has unsupported cell metadata or content",
        coord.reference()
    );
    let kind = cell.attribute_node("t");
    let ordinary = match kind.as_ref().map(|attribute| attribute.value()) {
        Some("inlineStr") => old.has_tag_name((MAIN_NS, "is")) && plain_nonempty_text(old),
        kind if old.has_tag_name((MAIN_NS, "v")) => {
            if let Some(raw) = scalar_text(old) {
                match kind {
                    None | Some("n") => raw.parse::<f64>().is_ok_and(f64::is_finite),
                    Some("b") => matches!(raw, "0" | "1" | "true" | "false"),
                    Some("s") => match raw.parse() {
                        Ok(index) => strings.writable(index)?,
                        Err(_) => false,
                    },
                    Some("str") => true,
                    _ => false,
                }
            } else {
                false
            }
        }
        _ => false,
    };
    ensure!(
        ordinary,
        "overwrite destination {} is not an ordinary nonempty value",
        coord.reference()
    );

    let prefix = qualified_prefix(xml, cell)?;
    let (markup, attrs) = literal_markup(value, &prefix)?;
    changes.push((old.range(), markup));
    let replacement = attrs.get("t").context("literal has no type")?;
    match kind {
        Some(t) if t.value() == replacement || (t.value() == "n" && replacement.is_empty()) => {}
        Some(t) if replacement.is_empty() => changes.push((t.range(), String::new())),
        Some(t) => changes.push((t.range_value(), replacement.clone())),
        None if !replacement.is_empty() => {
            let at = start_tag_end(xml, cell.range().start)? - 1;
            changes.push((at..at, format!(" t=\"{replacement}\"")));
        }
        None => {}
    }
    Ok(())
}

fn scalar_text<'a>(node: Node<'a, '_>) -> Option<&'a str> {
    if node.attributes().any(|attr| {
        !(attr.namespace() == Some("http://www.w3.org/XML/1998/namespace")
            && attr.name() == "space")
    }) {
        return None;
    }
    let mut children = node.children();
    let text = children.next().filter(Node::is_text)?.text()?;
    (!text.is_empty() && children.next().is_none()).then_some(text)
}

fn plain_nonempty_text(node: Node<'_, '_>) -> bool {
    let mut children = node.children().filter(Node::is_element);
    children
        .next()
        .filter(|text| text.has_tag_name((MAIN_NS, "t")))
        .and_then(scalar_text)
        .is_some()
        && children.next().is_none()
        && node.attributes().len() == 0
}

fn parse_style(style: Option<&str>) -> Result<Option<usize>> {
    style
        .map(|value| value.parse().context("invalid cell or row style"))
        .transpose()
}

fn check_empty_cell(cell: Node<'_, '_>, coord: CellCoord) -> Result<()> {
    let has_metadata = cell.attributes().any(|attribute| {
        attribute.namespace().is_some() || !matches!(attribute.name(), "r" | "s" | "t" | "ph")
    });
    let empty = !has_metadata
        && matches!(cell.attribute("t"), None | Some("n"))
        && cell.children().all(|node| {
            !node.is_element()
                || node.has_tag_name((MAIN_NS, "v"))
                    && node.children().all(|child| !child.is_element())
                    && node.text().is_none_or(str::is_empty)
        });
    ensure!(
        empty,
        "append destination {} already has content or metadata",
        coord.reference()
    );
    Ok(())
}

fn render_cell(
    old: &str,
    prefix: &str,
    coord: CellCoord,
    value: &XlsxAppendValue,
    base: usize,
    styles: &mut DateStyles,
) -> Result<String> {
    let (markup, attributes) = match value {
        XlsxAppendValue::Literal(value) => literal_markup(value, prefix)?,
        XlsxAppendValue::Formula(formula) => {
            let formula = formula.strip_prefix('=').unwrap_or(formula);
            ensure!(!formula.trim().is_empty(), "formula cannot be empty");
            ensure!(
                formula.chars().all(|ch| matches!(ch, '\t' | '\n' | '\r')
                    || ch >= ' ' && !matches!(ch, '\u{fffe}' | '\u{ffff}')),
                "formula contains a non-XML character"
            );
            (
                format!(
                    "<{prefix}f>{}</{prefix}f><{prefix}v/>",
                    escape_text(formula).replace('\r', "&#xD;")
                ),
                BTreeMap::from([("t".to_owned(), String::new())]),
            )
        }
        XlsxAppendValue::DateTime {
            serial,
            number_format,
        } => {
            let (markup, mut attrs) =
                literal_cell_markup(&CellValue::Number(serial.clone()), prefix)?;
            attrs.insert(
                "s".to_owned(),
                styles.index(base, number_format)?.to_string(),
            );
            (markup, attrs)
        }
    };
    if old.is_empty() {
        return replace_or_create_cell(
            &format!("<{prefix}c/>"),
            coord,
            &markup,
            &attributes,
            prefix,
        );
    }
    replace_or_create_cell(old, coord, &markup, &attributes, prefix)
}

fn literal_markup(value: &CellValue, prefix: &str) -> Result<(String, BTreeMap<String, String>)> {
    if let CellValue::Text(text) = value {
        literal_cell_markup(&CellValue::Text(escape_xstring(text)), prefix)
    } else {
        literal_cell_markup(value, prefix)
    }
}

pub(super) fn insert_at_end(
    xml: &str,
    node: Node<'_, '_>,
    anchor: Option<usize>,
    content: String,
    changes: &mut XmlEdits,
) -> Result<()> {
    if content.is_empty() {
        return Ok(());
    }
    let range = node.range();
    let old = &xml[range.clone()];
    let close = closing_tag_start(xml, node)?;
    if close == range.len() {
        let updated = replace_markup(old, &content, &BTreeMap::new(), &BTreeSet::new())?;
        changes.push((range, updated));
    } else {
        let at = anchor.unwrap_or(range.start + close);
        changes.push((at..at, content));
    }
    Ok(())
}

pub(super) fn splice_xml(xml: &str, mut changes: XmlEdits) -> Result<String> {
    changes.sort_by_key(|(range, _)| (range.start, range.end));
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    for (range, replacement) in changes {
        ensure!(range.start >= cursor, "overlapping worksheet edits");
        output.push_str(&xml[cursor..range.start]);
        output.push_str(&replacement);
        cursor = range.end;
    }
    output.push_str(&xml[cursor..]);
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::*;
    use rust_xlsxwriter::{Format, Formula, Workbook};

    fn operation(sheet: &str, address: &str, value: XlsxAppendValue) -> XlsxAppendCell {
        XlsxAppendCell {
            sheet: sheet.to_owned(),
            address: address.to_owned(),
            value,
        }
    }

    fn overwrite(sheet: &str, address: &str, value: CellValue) -> XlsxBatchCell {
        XlsxBatchCell {
            edit: operation(sheet, address, XlsxAppendValue::Literal(value)),
            mode: XlsxWriteMode::OverwriteExisting,
        }
    }

    #[test]
    fn append_batch_preserves_existing_cells_and_creates_ordered_rows() -> Result<()> {
        let mut workbook = Workbook::new();
        let bold = Format::new().set_bold();
        let data = workbook.add_worksheet();
        data.set_name("Data")?;
        data.write_formula(0, 0, Formula::new("=1+2").set_result("3"))?;
        data.write_blank(2, 2, &bold)?;
        data.write_number(7, 3, 8)?;
        workbook
            .add_worksheet()
            .set_name("Other")?
            .write_string(0, 0, "keep")?;
        let mut editor = XlsxEditor::from_workbook(&mut workbook)?;
        let source_formula = editor.read_cell("Data", "A1")?;
        let source_parts = editor
            .parts
            .iter()
            .map(|p| (p.name.clone(), p.bytes.clone()))
            .collect::<BTreeMap<_, _>>();
        let date = XlsxAppendValue::DateTime {
            serial: "45598.5".to_owned(),
            number_format: "yyyy-mm-dd h:mm:ss".to_owned(),
        };
        let text = " 前缀\r_x0041_ & < > ";
        editor
            .apply_append_batch(&[
                operation(
                    "Data",
                    "L10",
                    XlsxAppendValue::Formula("='Other'!A1".to_owned()),
                ),
                operation("Data", "C3", date.clone()),
                operation(
                    "Data",
                    "B5",
                    XlsxAppendValue::Literal(CellValue::Text(text.to_owned())),
                ),
                operation(
                    "Data",
                    "A3",
                    XlsxAppendValue::Literal(CellValue::Boolean(true)),
                ),
                operation("Data", "D8", XlsxAppendValue::Literal(CellValue::Blank)),
            ])
            .unwrap_err();
        assert!(editor
            .parts
            .iter()
            .all(|p| source_parts[&p.name] == p.bytes));
        editor.apply_append_batch(&[
            operation(
                "Data",
                "L10",
                XlsxAppendValue::Formula("='Other'!A1".to_owned()),
            ),
            operation("Data", "C3", date),
            operation(
                "Data",
                "B5",
                XlsxAppendValue::Literal(CellValue::Text(text.to_owned())),
            ),
            operation(
                "Data",
                "A3",
                XlsxAppendValue::Literal(CellValue::Boolean(true)),
            ),
        ])?;

        assert_eq!(editor.read_cell("Data", "A1")?, source_formula);
        assert_eq!(
            editor.read_cell("Data", "B5")?.unwrap().value.as_deref(),
            Some(text)
        );
        assert_eq!(
            editor.read_cell("Data", "L10")?.unwrap().formula.as_deref(),
            Some("'Other'!A1")
        );
        let style = editor.read_cell_style("Data", "C3")?.unwrap();
        assert_eq!(
            style.custom_number_format.as_deref(),
            Some("yyyy-mm-dd h:mm:ss")
        );
        assert!(style.font.unwrap().bold);
        let touched = editor.sheet("Data")?.part.clone();
        let styles = editor.styles_part.as_deref().unwrap();
        for part in &editor.parts {
            if part.name != touched && part.name != styles {
                assert_eq!(source_parts[&part.name], part.bytes, "{}", part.name);
            }
        }
        let xml = part_text(&editor.parts, &touched)?;
        let document = Document::parse(&xml)?;
        assert_eq!(
            main_child(document.root_element(), "dimension")
                .unwrap()
                .attribute("ref"),
            Some("A1:L10")
        );
        assert_eq!(
            main_child(document.root_element(), "sheetData")
                .unwrap()
                .children()
                .filter_map(|row| row.attribute("r"))
                .collect::<Vec<_>>(),
            ["1", "3", "5", "8", "10"]
        );
        Ok(())
    }

    #[test]
    fn append_batch_refuses_protected_footprints_and_duplicate_destinations() -> Result<()> {
        use super::super::replace_node;

        let mut workbook = Workbook::new();
        workbook.add_worksheet().set_name("First")?;
        workbook.add_worksheet().set_name("Second")?.merge_range(
            7,
            0,
            7,
            1,
            "Merged",
            &Format::new(),
        )?;
        let mut editor = XlsxEditor::from_workbook(&mut workbook)?;
        let part = editor.sheet("Second")?.part.clone();
        let xml = part_text(&editor.parts, &part)?;
        let document = Document::parse(&xml)?;
        let grid = main_child(document.root_element(), "sheetData").unwrap();
        let content = r#"<row r="2"><c r="A2"><f t="array" ref="A2:A4">ROW(A2:A4)</f><v>2</v></c></row><row r="5"><c r="B5"><f t="shared" ref="B5:B7" si="0">A5</f><v>0</v></c></row><row r="8"><c r="A8" t="inlineStr"><is><t>Merged</t></is></c></row>"#;
        let updated = replace_node(&xml, grid, content, &BTreeMap::new(), &BTreeSet::new())?;
        editor.set_part_text(&part, &updated)?;
        let old_first = part_text(&editor.parts, &editor.sheet("First")?.part)?;
        let one = XlsxAppendValue::Literal(CellValue::Number("1".to_owned()));
        for target in ["A3", "B6", "A8", "B8"] {
            assert!(
                editor
                    .apply_append_batch(&[
                        operation("First", "B2", one.clone()),
                        operation("Second", target, one.clone()),
                    ])
                    .is_err(),
                "{target}"
            );
            assert_eq!(part_text(&editor.parts, &part)?, updated);
            assert_eq!(
                part_text(&editor.parts, &editor.sheet("First")?.part)?,
                old_first
            );
        }
        assert!(editor
            .apply_append_batch(&[
                operation("First", "B2", one.clone()),
                operation("First", "$b$2", one),
            ])
            .is_err());
        Ok(())
    }

    #[test]
    fn append_batch_expands_an_empty_prefixed_grid() -> Result<()> {
        let xml = format!(r#"<p:worksheet xmlns:p="{MAIN_NS}"><p:sheetData/></p:worksheet>"#);
        let value = XlsxAppendValue::Literal(CellValue::Error("#N/A".to_owned()));
        let mut workbook = Workbook::new();
        workbook.add_worksheet().set_name("Data")?;
        let mut editor = XlsxEditor::from_workbook(&mut workbook)?;
        let part = editor.sheet("Data")?.part.clone();
        editor.set_part_text(&part, &xml)?;
        editor.apply_append_batch(&[operation("Data", "B4", value)])?;
        let patched = part_text(&editor.parts, &part)?;
        let document = Document::parse(&patched)?;
        let sheet = document.root_element();
        let dim = sheet.first_element_child().unwrap();
        assert!(dim.has_tag_name((MAIN_NS, "dimension")));
        assert_eq!(dim.attribute("ref"), Some("B4"));
        let cell = document
            .descendants()
            .find(|node| node.has_tag_name((MAIN_NS, "c")))
            .unwrap();
        assert_eq!(cell.attribute("r"), Some("B4"));
        assert_eq!(main_child(cell, "v").unwrap().text(), Some("#N/A"));
        Ok(())
    }

    #[test]
    fn overwrite_preserves_cell_markup_dimension_and_other_parts() -> Result<()> {
        let mut workbook = Workbook::new();
        workbook
            .add_worksheet()
            .set_name("Data")?
            .write_string(0, 0, "source")?;
        let mut editor = XlsxEditor::from_workbook(&mut workbook)?;
        let part = editor.sheet("Data")?.part.clone();
        let xml = format!(
            concat!(
                "<p:worksheet xmlns:p='{}'><p:dimension ref = 'A1:C1' />",
                "<p:sheetData><p:row r='1'>",
                "<p:c r = 'A1' s = '0' t = 's'><!-- keep --><p:v>0</p:v> </p:c>",
                "<p:c r='B1' t='inlineStr'><p:is><p:t>keep</p:t></p:is></p:c>",
                "<p:c r='C1' t='n'><p:v>17</p:v></p:c>",
                "</p:row></p:sheetData></p:worksheet>"
            ),
            MAIN_NS
        );
        editor.set_part_text(&part, &xml)?;
        let originals = editor
            .parts
            .iter()
            .map(|part| (part.name.clone(), part.bytes.clone()))
            .collect::<BTreeMap<_, _>>();
        editor.apply_cell_batch(&[
            overwrite("Data", "A1", CellValue::Boolean(true)),
            overwrite("Data", "B1", CellValue::Blank),
            overwrite("Data", "C1", CellValue::Number("1.250".to_owned())),
        ])?;
        assert_eq!(
            part_text(&editor.parts, &part)?,
            xml.replace(
                "t = 's'><!-- keep --><p:v>0</p:v>",
                "t = 'b'><!-- keep --><p:v>1</p:v>"
            )
            .replace("t='inlineStr'><p:is><p:t>keep</p:t></p:is>", ">")
            .replace("<p:v>17</p:v>", "<p:v>1.250</p:v>")
        );
        for sibling in editor.parts.iter().filter(|p| p.name != part) {
            assert_eq!(sibling.bytes, originals[&sibling.name], "{}", sibling.name);
        }
        Ok(())
    }

    #[test]
    fn overwrite_rejects_missing_values_and_grouped_cells_atomically() -> Result<()> {
        let mut workbook = Workbook::new();
        workbook.add_worksheet().set_name("Data")?;
        let mut editor = XlsxEditor::from_workbook(&mut workbook)?;
        let part = editor.sheet("Data")?.part.clone();
        let xml = format!(
            concat!(
                "<worksheet xmlns='{}'><sheetData>",
                "<row r='1'><c r='A1'><v>5</v></c><c r='B1' s='0' /></row>",
                "<row r='2'><c r='A2'><f t='array' ref='A2:A3'>ROW(A2:A3)</f><v>2</v></c></row>",
                "<row r='3'><c r='A3'><v>3</v></c><c r='B3' vm='1'><v>7</v></c></row>",
                "</sheetData></worksheet>"
            ),
            MAIN_NS
        );
        editor.set_part_text(&part, &xml)?;
        let one = CellValue::Number("1".to_owned());
        for target in ["B1", "A2", "A3", "B3", "C1", "A4"] {
            let append = XlsxBatchCell {
                edit: operation("Data", "C2", XlsxAppendValue::Literal(one.clone())),
                mode: XlsxWriteMode::Append,
            };
            assert!(
                editor
                    .apply_cell_batch(&[append, overwrite("Data", target, one.clone())])
                    .is_err(),
                "{target}"
            );
            assert_eq!(part_text(&editor.parts, &part)?, xml);
        }
        let duplicate = XlsxBatchCell {
            edit: operation("Data", "$a$1", XlsxAppendValue::Literal(CellValue::Blank)),
            mode: XlsxWriteMode::Append,
        };
        assert!(editor
            .apply_cell_batch(&[overwrite("Data", "A1", one.clone()), duplicate])
            .is_err());
        let displaced = xml.replace("ref='A2:A3'", "ref='A3:A4'");
        editor.set_part_text(&part, &displaced)?;
        assert!(editor
            .apply_cell_batch(&[overwrite("Data", "A1", one)])
            .is_err());
        assert_eq!(part_text(&editor.parts, &part)?, displaced);
        Ok(())
    }
}
