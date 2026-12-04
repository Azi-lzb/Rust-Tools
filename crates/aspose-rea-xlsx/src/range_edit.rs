//! Sparse rectangular edits to a worksheet.

use super::{
    apply_xml_edits, cell_range_reference, direct_child, element_prefix, escape_text, formula_refs,
    parse_cell_range, rebuild_dimension, replace_markup, sheet_order, start_tag_end,
    update_start_tag, upsert_root_child,
    worksheet_rule_edit::{self, RangeRuleEdit},
    CellCoord, WorksheetAxis, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Clone, Copy, Eq, PartialEq)]
pub(super) struct Rectangle {
    low: CellCoord,
    high: CellCoord,
}

impl Rectangle {
    pub fn parse(reference: &str) -> Result<Self> {
        let (low, high) = parse_cell_range(reference)?;
        Ok(Self { low, high })
    }

    pub fn enclosing(first: CellCoord, last: CellCoord) -> Self {
        Self {
            low: CellCoord {
                row: first.row.min(last.row),
                col: first.col.min(last.col),
            },
            high: CellCoord {
                row: first.row.max(last.row),
                col: first.col.max(last.col),
            },
        }
    }

    pub fn encloses(self, part: Self) -> bool {
        self.contains(part.low) && self.contains(part.high)
    }

    pub fn bounds(self) -> (CellCoord, CellCoord) {
        (self.low, self.high)
    }

    fn contains(self, point: CellCoord) -> bool {
        self.contains_row(point.row) && (self.low.col..=self.high.col).contains(&point.col)
    }

    fn contains_row(self, row: u32) -> bool {
        (self.low.row..=self.high.row).contains(&row)
    }

    pub fn intersects(self, other: Self) -> bool {
        self.low.row <= other.high.row
            && self.high.row >= other.low.row
            && self.low.col <= other.high.col
            && self.high.col >= other.low.col
    }
}

#[derive(Clone, Copy)]
pub(super) struct Transfer {
    pub from: Rectangle,
    pub to: Rectangle,
}

impl Transfer {
    pub fn new(source: &str, destination: &str) -> Result<Self> {
        let from = Rectangle::parse(source)?;
        let low = CellCoord::parse(destination)?;
        let high = CellCoord {
            row: low.row + from.high.row - from.low.row,
            col: low.col + from.high.col - from.low.col,
        };
        ensure!(
            high.row <= WorksheetAxis::Rows.limit() && high.col <= WorksheetAxis::Columns.limit(),
            "range destination is outside XLSX grid"
        );
        Ok(Self {
            from,
            to: Rectangle { low, high },
        })
    }

    fn delta(self) -> (i64, i64) {
        (
            i64::from(self.to.low.row) - i64::from(self.from.low.row),
            i64::from(self.to.low.col) - i64::from(self.from.low.col),
        )
    }

    pub fn relocated(self, coordinate: CellCoord) -> CellCoord {
        CellCoord {
            row: self.to.low.row + coordinate.row - self.from.low.row,
            col: self.to.low.col + coordinate.col - self.from.low.col,
        }
    }
}

#[derive(Clone, Copy)]
pub(super) enum TransferKind {
    Copy {
        same_sheet: bool,
        source_buttons: bool,
        destination_buttons: bool,
    },
    Move {
        verified_buttons: bool,
    },
}

type Cells = BTreeMap<u32, String>;
type Rows = BTreeMap<u32, Cells>;

pub(super) fn paste(
    source: &str,
    destination: &str,
    transfer: Transfer,
    kind: TransferKind,
) -> Result<String> {
    let src = Document::parse(source).context("parse source worksheet before range edit")?;
    let dest =
        Document::parse(destination).context("parse destination worksheet before range edit")?;
    let (source_buttons, destination_buttons) = match kind {
        TransferKind::Copy {
            source_buttons,
            destination_buttons,
            ..
        } => (source_buttons, destination_buttons),
        TransferKind::Move { verified_buttons } => (verified_buttons, verified_buttons),
    };
    check_worksheet_features(src.root_element(), true, source_buttons)?;
    check_worksheet_features(dest.root_element(), true, destination_buttons)?;
    let src_data = worksheet_data(src.root_element())?;
    let dest_data = worksheet_data(dest.root_element())?;
    disjoint_links(src.root_element(), transfer.from)?;
    disjoint_links(dest.root_element(), transfer.to)?;
    let prefix = worksheet_prefix(destination, dest.root_element())?;
    let mut snapshot = Rows::new();
    let delta = match kind {
        TransferKind::Copy { .. } => transfer.delta(),
        TransferKind::Move { .. } => (0, 0),
    };
    for (r, row) in rows(src_data)? {
        if !transfer.from.contains_row(r) {
            continue;
        }
        for (c, cell) in cells(row, r)? {
            let point = CellCoord { row: r, col: c };
            if transfer.from.contains(point) {
                let coordinate = transfer.relocated(point);
                snapshot.entry(coordinate.row).or_default().insert(
                    coordinate.col,
                    relocate_cell(source, cell, coordinate, &prefix, delta)?,
                );
            }
        }
    }
    let affected = [transfer.to, transfer.from];
    let cleared = match kind {
        TransferKind::Copy { .. } => &affected[..1],
        TransferKind::Move { .. } => &affected[..],
    };
    let xml = update_grid(destination, dest_data, &prefix, cleared, snapshot, false)?;
    let xml = transfer_merges(&xml, src.root_element(), transfer, kind)?;
    let rules = match kind {
        TransferKind::Copy { same_sheet, .. } => RangeRuleEdit::Copy { same_sheet },
        TransferKind::Move { .. } => RangeRuleEdit::Move,
    };
    let xml = worksheet_rule_edit::edit_range_rules(xml, src.root_element(), transfer, rules)?;
    if xml == destination {
        Ok(xml)
    } else {
        rebuild_dimension(&xml, true)
    }
}

pub(super) fn require_reference_scope(
    xml: &str,
    sheet: &str,
    edited: &str,
    transfer: Transfer,
    verified_buttons: bool,
) -> Result<()> {
    let worksheet = Document::parse(xml)?;
    let root = worksheet.root_element();
    check_worksheet_features(root, true, verified_buttons)?;
    for (link, _) in links(root)? {
        if let Some(location) = link.attribute("location") {
            let local = location.strip_prefix('#').unwrap_or(location);
            let rewritten =
                formula_refs::rewrite_moved_range(local, Some(sheet), edited, transfer)?;
            ensure!(
                rewritten == local,
                "range move would affect a hyperlink destination"
            );
        }
    }
    Ok(())
}

pub(super) fn clear(
    xml: &str,
    area: Rectangle,
    retain_styles: bool,
    verified_buttons: bool,
) -> Result<String> {
    let workbook = Document::parse(xml).context("parse worksheet before range clear")?;
    let root = workbook.root_element();
    check_worksheet_features(root, retain_styles, verified_buttons)?;
    ensure!(
        retain_styles || direct_child(root, "drawing").is_none(),
        "range clear of styles with a drawing is unsupported"
    );
    let data = worksheet_data(root)?;
    disjoint_links(root, area)?;
    let prefix = worksheet_prefix(xml, root)?;
    let output = update_grid(xml, data, &prefix, &[area], Rows::new(), retain_styles)?;
    if output == xml {
        Ok(output)
    } else {
        rebuild_dimension(&output, true)
    }
}

fn update_grid(
    xml: &str,
    data: Node<'_, '_>,
    prefix: &str,
    affected: &[Rectangle],
    mut snapshot: Rows,
    retain_styles: bool,
) -> Result<String> {
    let mut edits = Vec::new();
    for (r, row) in rows(data)? {
        let new_rows = snapshot.split_off(&r);
        let before = std::mem::replace(&mut snapshot, new_rows);
        let preceding = render_rows(before, prefix);
        let added = snapshot.remove(&r).unwrap_or_default();
        if !affected.iter().any(|range| range.contains_row(r)) {
            if !preceding.is_empty() {
                edits.push((row.range().start..row.range().start, preceding));
            }
            continue;
        }
        let mut rendered = Cells::new();
        let mut changed = !added.is_empty();
        for (c, cell) in cells(row, r)? {
            if affected
                .iter()
                .any(|range| range.contains(CellCoord { row: r, col: c }))
            {
                validate_cell(cell)?;
                changed = true;
                if retain_styles {
                    if let Some(style) = cell.attribute("s").filter(|style| *style != "0") {
                        let style = style.parse::<u32>().context("invalid cell style index")?;
                        let coord = CellCoord { row: r, col: c }.reference();
                        rendered.insert(c, format!("<{prefix}c r=\"{coord}\" s=\"{style}\"/>"));
                    }
                }
            } else {
                rendered.insert(c, xml[cell.range()].to_owned());
            }
        }
        if changed {
            rendered.extend(added);
            let range = row.range();
            let markup = replace_markup(
                &xml[range.clone()],
                &rendered.into_values().collect::<String>(),
                &BTreeMap::new(),
                &BTreeSet::from(["spans".to_owned()]),
            )?;
            edits.push((range, preceding + &markup));
        } else if !preceding.is_empty() {
            edits.push((row.range().start..row.range().start, preceding));
        }
    }
    let mut xml = apply_xml_edits(xml, edits);
    if !snapshot.is_empty() {
        let document = Document::parse(&xml)?;
        let data = worksheet_data(document.root_element())?;
        let range = data.range();
        let raw = &xml[range.clone()];
        let mut remaining = render_rows(snapshot, prefix);
        if !raw.ends_with("/>") {
            let close = raw.rfind("</").context("missing sheet data end")?;
            xml.insert_str(range.start + close, &remaining);
        } else {
            remaining = replace_markup(raw, &remaining, &BTreeMap::new(), &BTreeSet::new())?;
            xml.replace_range(range, &remaining);
        }
    }
    Ok(xml)
}

fn render_rows(rows: Rows, prefix: &str) -> String {
    rows.into_iter()
        .map(|(r, cells)| {
            let markup = cells.into_values().collect::<String>();
            format!("<{prefix}row r=\"{r}\">{markup}</{prefix}row>")
        })
        .collect()
}

fn transfer_merges(
    xml: &str,
    source: Node<'_, '_>,
    change: Transfer,
    kind: TransferKind,
) -> Result<String> {
    let dest = Document::parse(xml)?;
    let root = dest.root_element();
    let old = rectangles(root)?;
    let mut revised: Vec<_> = old
        .iter()
        .copied()
        .filter(|part| {
            !(change.to.encloses(*part)
                || matches!(kind, TransferKind::Move { .. }) && change.from.encloses(*part))
        })
        .collect();
    for merge in rectangles(source)?
        .into_iter()
        .filter(|part| change.from.encloses(*part))
    {
        let translated =
            Rectangle::enclosing(change.relocated(merge.low), change.relocated(merge.high));
        ensure!(
            !revised.iter().any(|area| translated.intersects(*area)),
            "translated merge intersects an existing merge"
        );
        revised.push(translated);
    }
    if revised == old {
        return Ok(xml.to_owned());
    }
    if revised.is_empty() {
        let part = direct_child(root, "mergeCells")
            .context("missing merge list")?
            .range();
        return Ok(super::replace_range(xml, part, ""));
    }
    let prefix = worksheet_prefix(xml, root)?;
    let changes = revised
        .iter()
        .map(|area| {
            let reference = cell_range_reference(area.low, area.high);
            format!("<{prefix}mergeCell ref=\"{reference}\"/>")
        })
        .collect::<String>();
    upsert_root_child(
        xml,
        "mergeCells",
        &BTreeMap::from([("count".to_owned(), revised.len().to_string())]),
        &BTreeSet::new(),
        &changes,
        sheet_order(),
    )
}

fn rectangles(root: Node<'_, '_>) -> Result<Vec<Rectangle>> {
    direct_child(root, "mergeCells")
        .into_iter()
        .flat_map(|list| list.children().filter(Node::is_element))
        .map(|node| {
            ensure!(
                node.has_tag_name((MAIN_NS, "mergeCell")) && node.attributes().len() == 1,
                "unsupported merge cell markup"
            );
            Rectangle::parse(node.attribute("ref").context("merge has no range")?)
        })
        .collect()
}

fn worksheet_prefix(xml: &str, root: Node<'_, '_>) -> Result<String> {
    let prefix = element_prefix(xml, root)?;
    Ok(if prefix.is_empty() {
        prefix
    } else {
        format!("{prefix}:")
    })
}

fn links<'a, 'input>(root: Node<'a, 'input>) -> Result<Vec<(Node<'a, 'input>, Rectangle)>> {
    let mut containers = root
        .children()
        .filter(|node| node.has_tag_name("hyperlinks"));
    let Some(links) = containers.next() else {
        return Ok(Vec::new());
    };
    ensure!(
        containers.next().is_none() && links.has_tag_name((MAIN_NS, "hyperlinks")),
        "ambiguous worksheet hyperlink list"
    );
    links
        .children()
        .filter(Node::is_element)
        .map(|link| {
            ensure!(
                link.has_tag_name((MAIN_NS, "hyperlink")),
                "unsupported hyperlink markup"
            );
            let anchor =
                Rectangle::parse(link.attribute("ref").context("hyperlink anchor missing")?)?;
            Ok((link, anchor))
        })
        .collect()
}

fn disjoint_links(root: Node<'_, '_>, area: Rectangle) -> Result<()> {
    for (_, anchor) in links(root)? {
        ensure!(
            !anchor.intersects(area),
            "range edit intersects a hyperlink anchor"
        );
    }
    Ok(())
}

fn worksheet_data<'a, 'input>(root: Node<'a, 'input>) -> Result<Node<'a, 'input>> {
    ensure!(
        root.has_tag_name((MAIN_NS, "worksheet")),
        "unexpected range edit worksheet"
    );
    direct_child(root, "sheetData").context("worksheet has no sheetData")
}

fn check_worksheet_features(
    root: Node<'_, '_>,
    permits_classic_rules: bool,
    verified_buttons: bool,
) -> Result<()> {
    const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    for child in root.children().filter(Node::is_element) {
        let name = child.tag_name().name();
        let supported = match name {
            "drawing" => child.has_tag_name((MAIN_NS, "drawing")),
            "conditionalFormatting" | "dataValidations" => {
                permits_classic_rules && child.tag_name().namespace() == Some(MAIN_NS)
            }
            "legacyDrawing" => verified_buttons && child.has_tag_name((MAIN_NS, "legacyDrawing")),
            "AlternateContent" => {
                verified_buttons
                    && child.has_tag_name((MC_NS, "AlternateContent"))
                    && child
                        .descendants()
                        .any(|node| node.has_tag_name((MAIN_NS, "controls")))
            }
            "legacyDrawingHF" | "tableParts" | "pivotTableParts" | "controls" | "oleObjects"
            | "extLst" => false,
            _ => true,
        };
        ensure!(
            supported,
            "range edit with worksheet feature {name:?} is unsupported"
        );
    }
    Ok(())
}

fn rows<'a, 'input>(data: Node<'a, 'input>) -> Result<Vec<(u32, Node<'a, 'input>)>> {
    let mut ordered = Vec::new();
    for row in data.children().filter(Node::is_element) {
        ensure!(
            row.has_tag_name((MAIN_NS, "row")),
            "unknown sheet data element during range edit"
        );
        let r = row
            .attribute("r")
            .context("range edit requires explicit row numbers")?
            .parse::<u32>()?;
        ensure!(
            (1..=WorksheetAxis::Rows.limit()).contains(&r)
                && ordered.last().is_none_or(|(prior, _)| *prior < r),
            "invalid worksheet row order"
        );
        ordered.push((r, row));
    }
    Ok(ordered)
}

fn cells<'a, 'input>(row: Node<'a, 'input>, r: u32) -> Result<Vec<(u32, Node<'a, 'input>)>> {
    let mut ordered = Vec::new();
    for cell in row.children() {
        if cell.is_text() && cell.text().is_some_and(|value| value.trim().is_empty()) {
            continue;
        }
        ensure!(
            cell.has_tag_name((MAIN_NS, "c")),
            "unsupported row markup during range edit"
        );
        let p = CellCoord::parse(
            cell.attribute("r")
                .context("range edit requires explicit cell addresses")?,
        )?;
        ensure!(
            p.row == r && ordered.last().is_none_or(|(prior, _)| *prior < p.col),
            "invalid worksheet cell order"
        );
        ordered.push((p.col, cell));
    }
    Ok(ordered)
}

fn validate_cell(cell: Node<'_, '_>) -> Result<()> {
    ensure!(cell.attributes().all(|attr| attr.namespace().is_none()
            && matches!(attr.name(), "r" | "s" | "t" | "ph")), "range edit encountered cell metadata");
    for child in cell.children().filter(Node::is_element) {
        ensure!(
            child.tag_name().namespace() == Some(MAIN_NS)
                && matches!(child.tag_name().name(), "f" | "v" | "is"),
            "unsupported cell content during range edit"
        );
        if child.has_tag_name((MAIN_NS, "f")) {
            ensure!(
                child
                    .attributes()
                    .all(|attr| attr.name() == "t" && attr.value() == "normal")
                    && !child.children().any(|node| node.is_element()),
                "range edit encountered a formula group"
            );
        }
    }
    Ok(())
}

fn relocate_cell(
    xml: &str,
    cell: Node<'_, '_>,
    destination: CellCoord,
    prefix: &str,
    delta: (i64, i64),
) -> Result<String> {
    validate_cell(cell)?;
    let expected = prefix.strip_suffix(':').unwrap_or("");
    for node in cell.descendants().filter(Node::is_element) {
        let prefix = element_prefix(xml, node)?;
        ensure!(
            node.tag_name().namespace() == Some(MAIN_NS) && prefix == expected,
            "source and destination range markup use different namespaces"
        );
    }
    let mut markup = xml[cell.range()].to_owned();
    if let Some(formula) = direct_child(cell, "f").filter(|_| delta != (0, 0)) {
        let start = cell.range().start;
        let effective = formula_refs::copy_formula(
            formula.text().context("empty formula during copy")?,
            delta.0,
            delta.1,
        )?;
        let relative = formula.range().start - start..formula.range().end - start;
        let new = replace_markup(
            &markup[relative.clone()],
            &escape_text(&effective),
            &BTreeMap::new(),
            &BTreeSet::new(),
        )?;
        markup.replace_range(relative, &new);
    }
    let end = start_tag_end(&markup, 0)?;
    let attrs = BTreeMap::from([("r".to_owned(), destination.reference())]);
    let tag = update_start_tag(&markup[..end], &attrs, &BTreeSet::new())?;
    markup.replace_range(..end, &tag);
    Ok(markup)
}
