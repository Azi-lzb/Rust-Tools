use crate::xlsx_append_batch::{column_styles, insert_at_end, splice_xml};
use crate::xlsx_differential_styles::qualified_prefix;
use crate::{
    cell_range_reference, include_dimension_coord, normalize_argb, parse_cell_range, part_text,
    start_tag_end, update_markup_attributes, update_start_tag, CellCoord, WorksheetAxis,
    XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;
use std::ops::Range;

pub(crate) struct XlsxFillCell {
    pub(crate) sheet: String,
    pub(crate) address: String,
    pub(crate) argb: String,
}

type Columns = BTreeMap<u32, String>;
type Rows = BTreeMap<u32, Columns>;
type Bounds = (CellCoord, CellCoord);
type XmlEdits = Vec<(Range<usize>, String)>;

impl XlsxEditor {
    pub(crate) fn apply_fill_batch(&mut self, edits: &[XlsxFillCell]) -> Result<()> {
        if edits.is_empty() {
            return Ok(());
        }
        let package_relationships = part_text(&self.parts, "_rels/.rels")?;
        let relationships = Document::parse(&package_relationships)?;
        ensure!(
            !self.parts.iter().any(|part| {
                part.name
                    .split('/')
                    .next()
                    .is_some_and(|name| name.eq_ignore_ascii_case("_xmlsignatures"))
            }) && !relationships.root_element().children().any(|node| {
                node.has_tag_name("Relationship")
                    && node
                        .attribute("Type")
                        .is_some_and(|kind| kind.ends_with("/digital-signature/origin"))
            }),
            "batch fill of a signed workbook is unsupported",
        );
        let grouped = self.group_fill_edits(edits)?;
        let style_part = self
            .styles_part
            .as_deref()
            .context("workbook has no styles part")?;
        let style_xml = part_text(&self.parts, style_part)?;
        let doc = Document::parse(&style_xml).context("parse styles before batch fill")?;
        let mut styles = FillStyles::new(&style_xml, &doc)?;

        let mut updates = Vec::with_capacity(grouped.len() + 1);
        for (part, rows) in grouped {
            let xml = part_text(&self.parts, part)?;
            let updated = fill_worksheet(&xml, &rows, &mut styles)
                .with_context(|| format!("apply fills on worksheet part {part}"))?;
            if updated != xml {
                updates.push((part.to_owned(), updated.into_bytes()));
            }
        }
        if let Some(xml) = styles.finish()? {
            updates.push((style_part.to_owned(), xml.into_bytes()));
        }
        let indexed = updates
            .into_iter()
            .map(|(part, xml)| {
                let index = self
                    .parts
                    .iter()
                    .position(|item| item.name == part)
                    .with_context(|| format!("batch fill part disappeared: {part}"))?;
                Ok((index, part, xml))
            })
            .collect::<Result<Vec<_>>>()?;
        for (index, part, bytes) in indexed {
            self.parts[index].bytes = bytes;
            self.dimension_bounds.remove(&part);
        }
        Ok(())
    }

    pub(crate) fn verify_fill_batch(&self, edits: &[XlsxFillCell]) -> Result<()> {
        if edits.is_empty() {
            return Ok(());
        }
        let grouped = self.group_fill_edits(edits)?;
        let part = self
            .styles_part
            .as_deref()
            .context("workbook has no styles part")?;
        let style_xml = part_text(&self.parts, part)?;
        let doc = Document::parse(&style_xml).context("read saved fill styles")?;
        let styles = FillStyles::new(&style_xml, &doc)?;
        for (part, mut pending) in grouped {
            let xml = part_text(&self.parts, part)?;
            let doc = Document::parse(&xml).context("read saved fill worksheet")?;
            let grid =
                child(doc.root_element(), "sheetData").context("worksheet lacks sheetData")?;
            for row in grid
                .children()
                .filter(|row| row.has_tag_name((MAIN_NS, "row")))
            {
                let number = row_number(row)?;
                let Some(columns) = pending.get_mut(&number) else {
                    continue;
                };
                for cell in row
                    .children()
                    .filter(|cell| cell.has_tag_name((MAIN_NS, "c")))
                {
                    let coord = cell_coordinate(cell)?;
                    if let Some(expected) = columns.remove(&coord.col) {
                        let index =
                            style_index(cell)?.context("target has no explicit fill style")?;
                        ensure!(
                            styles.installed_color(index)? == Some(expected.as_str()),
                            "fill mismatch at {part}!{}",
                            coord.reference(),
                        );
                    }
                }
                ensure!(
                    columns.is_empty(),
                    "fill targets missing after write in {part} row {number}"
                );
                pending.remove(&number);
            }
            ensure!(
                pending.is_empty(),
                "fill target rows missing after write in {part}"
            );
        }
        Ok(())
    }

    fn group_fill_edits<'a>(&'a self, edits: &[XlsxFillCell]) -> Result<BTreeMap<&'a str, Rows>> {
        let mut grouped = BTreeMap::<_, Rows>::new();
        for edit in edits {
            let part = self.sheet(&edit.sheet)?.part.as_str();
            let at = CellCoord::parse(&edit.address)?;
            ensure!(
                at.reference() == edit.address,
                "fill target must use canonical A1 notation"
            );
            let color = normalize_argb(&edit.argb)?;
            ensure!(
                grouped
                    .entry(part)
                    .or_default()
                    .entry(at.row)
                    .or_default()
                    .insert(at.col, color)
                    .is_none(),
                "duplicate fill target {:?}!{}",
                edit.sheet,
                edit.address,
            );
        }
        Ok(grouped)
    }
}

fn child<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    node.children()
        .find(|child| child.has_tag_name((MAIN_NS, name)))
}

fn single_child<'a, 'input>(
    node: Node<'a, 'input>,
    name: &str,
) -> Result<Option<Node<'a, 'input>>> {
    let mut children = node
        .children()
        .filter(|child| child.has_tag_name((MAIN_NS, name)));
    let first = children.next();
    ensure!(children.next().is_none(), "duplicate {name} declaration");
    Ok(first)
}

fn solid_color(fill: Node<'_, '_>) -> Option<String> {
    let pattern = child(fill, "patternFill")?;
    if pattern.attribute("patternType") != Some("solid") {
        return None;
    }
    let foreground = child(pattern, "fgColor")?;
    if !foreground.attributes().all(|attr| {
        attr.namespace().is_none()
            && (attr.name() == "rgb"
                || (attr.name() == "tint" && attr.value().parse::<f64>() == Ok(0.0)))
    }) {
        return None;
    }
    normalize_argb(foreground.attribute("rgb")?).ok()
}

struct FillStyles<'a, 'input> {
    xml: &'input str,
    fills_node: Node<'a, 'input>,
    xfs_node: Node<'a, 'input>,
    fills: Vec<Option<String>>,
    xfs: Vec<Node<'a, 'input>>,
    fill_index: BTreeMap<String, usize>,
    original_xf_index: BTreeMap<&'input str, usize>,
    new_xf_index: BTreeMap<String, usize>,
    added_fills: String,
    added_xfs: String,
    choices: BTreeMap<(usize, String), usize>,
}

impl<'a, 'input> FillStyles<'a, 'input> {
    fn new(xml: &'input str, doc: &'a Document<'input>) -> Result<Self> {
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "styleSheet")),
            "unexpected styles root"
        );
        let fills_node = single_child(root, "fills")?.context("styles lacks fills")?;
        let xfs_node = single_child(root, "cellXfs")?.context("styles lacks cellXfs")?;
        let fills = fills_node
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "fill")))
            .map(solid_color)
            .collect::<Vec<_>>();
        let xfs = xfs_node
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "xf")))
            .collect::<Vec<_>>();
        ensure!(
            !fills.is_empty() && !xfs.is_empty(),
            "styles lacks a default fill or XF"
        );

        let mut fill_index = BTreeMap::new();
        for (index, color) in fills.iter().enumerate() {
            if let Some(color) = color {
                fill_index.entry(color.clone()).or_insert(index);
            }
        }
        let mut original_xf_index = BTreeMap::new();
        for (index, node) in xfs.iter().enumerate() {
            original_xf_index.entry(&xml[node.range()]).or_insert(index);
        }
        Ok(Self {
            xml,
            fills_node,
            xfs_node,
            fills,
            xfs,
            fill_index,
            original_xf_index,
            new_xf_index: BTreeMap::new(),
            added_fills: String::new(),
            added_xfs: String::new(),
            choices: BTreeMap::new(),
        })
    }

    fn installed_color(&self, index: usize) -> Result<Option<&str>> {
        let xf = self
            .xfs
            .get(index)
            .context("cell style index exceeds cellXfs")?;
        let fill: usize = xf
            .attribute("fillId")
            .unwrap_or("0")
            .parse()
            .context("invalid fillId")?;
        let color = self
            .fills
            .get(fill)
            .context("cell fill index exceeds fills")?;
        Ok(if matches!(xf.attribute("applyFill"), Some("1" | "true")) {
            color.as_deref()
        } else {
            None
        })
    }

    fn style(&mut self, base: usize, color: &str) -> Result<usize> {
        let key = (base, color.to_owned());
        if let Some(&index) = self.choices.get(&key) {
            return Ok(index);
        }
        if self.installed_color(base)? == Some(color) {
            self.choices.insert(key, base);
            return Ok(base);
        }
        let fill = if let Some(&index) = self.fill_index.get(color) {
            index
        } else {
            let prefix = qualified_prefix(self.xml, self.fills_node)?;
            write!(
                self.added_fills,
                r#"<{prefix}fill><{prefix}patternFill patternType="solid"><{prefix}fgColor rgb="{color}"/><{prefix}bgColor/></{prefix}patternFill></{prefix}fill>"#
            )?;
            let index = self.fills.len();
            self.fills.push(Some(color.to_owned()));
            self.fill_index.insert(color.to_owned(), index);
            index
        };
        let markup = update_markup_attributes(
            &self.xml[self.xfs[base].range()],
            &BTreeMap::from([
                ("fillId".to_owned(), fill.to_string()),
                ("applyFill".to_owned(), "1".to_owned()),
            ]),
        )?;
        let index = if let Some(&index) = self.original_xf_index.get(markup.as_str()) {
            index
        } else if let Some(&index) = self.new_xf_index.get(&markup) {
            index
        } else {
            let index = self.xfs.len() + self.new_xf_index.len();
            self.added_xfs.push_str(&markup);
            self.new_xf_index.insert(markup, index);
            index
        };
        self.choices.insert(key, index);
        Ok(index)
    }

    fn finish(self) -> Result<Option<String>> {
        let mut changes = Vec::new();
        append_records(
            self.xml,
            self.fills_node,
            self.fills.len(),
            self.added_fills,
            &mut changes,
        )?;
        append_records(
            self.xml,
            self.xfs_node,
            self.xfs.len() + self.new_xf_index.len(),
            self.added_xfs,
            &mut changes,
        )?;
        if changes.is_empty() {
            Ok(None)
        } else {
            splice_xml(self.xml, changes).map(Some)
        }
    }
}

fn append_records(
    xml: &str,
    table: Node<'_, '_>,
    count: usize,
    records: String,
    edits: &mut XmlEdits,
) -> Result<()> {
    if records.is_empty() {
        return Ok(());
    }
    let start = table.range().start;
    let end = start_tag_end(xml, start)?;
    edits.push((
        start..end,
        update_start_tag(
            &xml[start..end],
            &BTreeMap::from([("count".to_owned(), count.to_string())]),
            &BTreeSet::new(),
        )?,
    ));
    insert_at_end(xml, table, None, records, edits)
}

fn row_number(row: Node<'_, '_>) -> Result<u32> {
    let number = row
        .attribute("r")
        .context("row address is missing")?
        .parse::<u32>()?;
    ensure!(
        (1..=WorksheetAxis::Rows.limit()).contains(&number),
        "row outside XLSX grid"
    );
    Ok(number)
}

fn cell_coordinate(cell: Node<'_, '_>) -> Result<CellCoord> {
    let address = cell
        .attribute("r")
        .context("worksheet cell address is missing")?;
    let coord = CellCoord::parse(address)?;
    ensure!(
        coord.reference() == address,
        "noncanonical cell coordinate {address:?}"
    );
    Ok(coord)
}

fn style_index(node: Node<'_, '_>) -> Result<Option<usize>> {
    node.attribute("s")
        .map(|value| value.parse().context("invalid style index"))
        .transpose()
}

fn styled_empty(prefix: &str, row: u32, col: u32, index: usize, markup: &mut String) -> Result<()> {
    let address = CellCoord { row, col }.reference();
    write!(markup, r#"<{prefix}c r="{address}" s="{index}"/>"#)?;
    Ok(())
}

fn missing_row(
    prefix: &str,
    row: u32,
    cells: &Columns,
    columns: &[usize],
    styles: &mut FillStyles<'_, '_>,
    markup: &mut String,
) -> Result<()> {
    write!(markup, r#"<{prefix}row r="{row}">"#)?;
    for (&col, color) in cells {
        styled_empty(
            prefix,
            row,
            col,
            styles.style(columns[col as usize], color)?,
            markup,
        )?;
    }
    write!(markup, "</{prefix}row>")?;
    Ok(())
}

fn fill_worksheet(xml: &str, requested: &Rows, styles: &mut FillStyles<'_, '_>) -> Result<String> {
    let doc = Document::parse(xml).context("parse worksheet before batch fill")?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((MAIN_NS, "worksheet")),
        "unexpected worksheet root"
    );
    ensure!(
        child(root, "sheetProtection").is_none(),
        "batch fill of protected worksheet is unsupported"
    );
    let grid = single_child(root, "sheetData")?.context("worksheet lacks sheetData")?;
    let dimension = single_child(root, "dimension")?;
    let mut bounds = dimension
        .and_then(|node| node.attribute("ref"))
        .map(parse_cell_range)
        .transpose()?;
    for merge in child(root, "mergeCells")
        .into_iter()
        .flat_map(|node| node.children())
        .filter(|node| node.has_tag_name((MAIN_NS, "mergeCell")))
    {
        let (first, last) = parse_cell_range(
            merge
                .attribute("ref")
                .context("merge reference is missing")?,
        )?;
        ensure!(
            requested
                .range(first.row..=last.row)
                .all(|(_, row)| { row.range(first.col..=last.col).next().is_none() }),
            "fill target intersects merged range {}",
            cell_range_reference(first, last)
        );
        include_dimension_coord(&mut bounds, first);
        include_dimension_coord(&mut bounds, last);
    }
    let mut changes = Vec::new();
    let columns = column_styles(root)?;
    let prefix = qualified_prefix(xml, grid)?;
    let mut pending = requested.iter().peekable();
    let mut previous = 0;
    let mut added = false;
    for row in grid.children().filter(Node::is_element) {
        ensure!(
            row.has_tag_name((MAIN_NS, "row")),
            "unexpected worksheet grid element"
        );
        let number = row_number(row)?;
        ensure!(number > previous, "invalid worksheet row order");
        previous = number;
        let mut preceding = String::new();
        while pending.peek().is_some_and(|entry| *entry.0 < number) {
            let (&row, edits) = pending.next().expect("pending row checked");
            missing_row(&prefix, row, edits, &columns, styles, &mut preceding)?;
        }
        if !preceding.is_empty() {
            let at = row.range().start;
            changes.push((at..at, preceding));
            added = true;
        }
        let requested = pending
            .next_if(|entry| *entry.0 == number)
            .map(|(_, cells)| cells);
        added |= fill_row(
            xml,
            row,
            number,
            requested,
            &columns,
            styles,
            &mut bounds,
            &mut changes,
        )?;
    }
    let mut following = String::new();
    for (&row, edits) in pending {
        missing_row(&prefix, row, edits, &columns, styles, &mut following)?;
    }
    added |= !following.is_empty();
    insert_at_end(xml, grid, None, following, &mut changes)?;
    if added {
        for (&row, cells) in requested {
            for &col in cells.keys() {
                include_dimension_coord(&mut bounds, CellCoord { row, col });
            }
        }
        update_dimension(
            xml,
            root,
            dimension,
            bounds.context("new fill has no worksheet dimension")?,
            &mut changes,
        )?;
    }
    splice_xml(xml, changes)
}

#[allow(clippy::too_many_arguments)]
fn fill_row(
    xml: &str,
    row: Node<'_, '_>,
    number: u32,
    requested: Option<&Columns>,
    columns: &[usize],
    styles: &mut FillStyles<'_, '_>,
    bounds: &mut Option<Bounds>,
    changes: &mut XmlEdits,
) -> Result<bool> {
    let row_style = if matches!(row.attribute("customFormat"), Some("1" | "true")) {
        style_index(row)?
    } else {
        None
    };
    let default_style = |col: u32| row_style.unwrap_or(columns[col as usize]);
    let mut pending = requested.into_iter().flatten().peekable();
    let prefix = if requested.is_some() {
        qualified_prefix(xml, row)?
    } else {
        String::new()
    };
    let mut previous = 0;
    let mut extension = None;
    let mut added = false;
    for cell in row.children().filter(Node::is_element) {
        if cell.has_tag_name((MAIN_NS, "extLst")) && extension.is_none() {
            extension = Some(cell.range().start);
            continue;
        }
        ensure!(
            extension.is_none() && cell.has_tag_name((MAIN_NS, "c")),
            "unexpected worksheet row element"
        );
        let at = cell_coordinate(cell)?;
        ensure!(
            at.row == number && at.col > previous,
            "invalid worksheet cell order or address"
        );
        previous = at.col;
        include_dimension_coord(bounds, at);
        let mut preceding = String::new();
        while pending.peek().is_some_and(|entry| *entry.0 < at.col) {
            let (&col, color) = pending.next().expect("pending column checked");
            styled_empty(
                &prefix,
                number,
                col,
                styles.style(default_style(col), color)?,
                &mut preceding,
            )?;
        }
        let start = cell.range().start;
        if !preceding.is_empty() {
            changes.push((start..start, preceding));
            added = true;
        }
        if let Some((_, color)) = pending.next_if(|entry| *entry.0 == at.col) {
            let original = style_index(cell)?;
            let index = styles.style(original.unwrap_or_else(|| default_style(at.col)), color)?;
            if original != Some(index) {
                let end = start_tag_end(xml, start)?;
                let tag = update_start_tag(
                    &xml[start..end],
                    &BTreeMap::from([("s".to_owned(), index.to_string())]),
                    &BTreeSet::new(),
                )?;
                changes.push((start..end, tag));
            }
        }
    }
    let mut following = String::new();
    for (&col, color) in pending {
        styled_empty(
            &prefix,
            number,
            col,
            styles.style(default_style(col), color)?,
            &mut following,
        )?;
    }
    added |= !following.is_empty();
    insert_at_end(xml, row, extension, following, changes)?;
    Ok(added)
}

fn update_dimension(
    xml: &str,
    root: Node<'_, '_>,
    dimension: Option<Node<'_, '_>>,
    (first, last): Bounds,
    changes: &mut XmlEdits,
) -> Result<()> {
    let reference = cell_range_reference(first, last);
    if let Some(dimension) = dimension {
        if dimension.attribute("ref") != Some(reference.as_str()) {
            let start = dimension.range().start;
            let end = start_tag_end(xml, start)?;
            changes.push((
                start..end,
                update_start_tag(
                    &xml[start..end],
                    &BTreeMap::from([("ref".to_owned(), reference)]),
                    &BTreeSet::new(),
                )?,
            ));
        }
    } else {
        let at = root
            .children()
            .find(|node| node.is_element() && !node.has_tag_name((MAIN_NS, "sheetPr")))
            .context("worksheet has no element after its properties")?
            .range()
            .start;
        let prefix = qualified_prefix(xml, root)?;
        changes.push((at..at, format!(r#"<{prefix}dimension ref="{reference}"/>"#)));
    }
    Ok(())
}
