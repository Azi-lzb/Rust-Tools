//! Preserve classic conditional formatting and data validation during worksheet edits.

use super::{
    apply_xml_edits, cell_range_reference, direct_child, escape_text, formula_refs,
    parse_cell_range, range_edit::Transfer, replace_markup, start_tag_end, transform_cell_range,
    update_start_tag, AxisShift, CellCoord, WorksheetAxis, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

type Area = (CellCoord, CellCoord);

#[derive(Clone, Copy)]
pub(super) enum RangeRuleEdit {
    Copy { same_sheet: bool },
    Move,
}

pub(super) fn edit_range_rules(
    xml: String,
    source: Node<'_, '_>,
    transfer: Transfer,
    edit: RangeRuleEdit,
) -> Result<String> {
    let incoming = transfer.from.bounds();
    let cross_sheet_copy = matches!(edit, RangeRuleEdit::Copy { same_sheet: false });
    if cross_sheet_copy {
        let rules = source
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "conditionalFormatting")))
            .chain(
                direct_child(source, "dataValidations")
                    .into_iter()
                    .flat_map(|collection| collection.children().filter(Node::is_element)),
            );
        for rule in rules {
            ensure!(
                applied_areas(rule)?
                    .into_iter()
                    .all(|area| intersect(area, incoming).is_none()),
                "copying worksheet rules to another sheet is unsupported"
            );
        }
    }
    edit_rule_collections(xml, !cross_sheet_copy, |xml, rule, conditional| {
        transfer_rule(xml, rule, transfer, edit, conditional)
    })
}

type RuleUpdate = (std::ops::Range<usize>, String);

fn edit_rule_collections(
    xml: String,
    conditionals: bool,
    mut revise: impl FnMut(&str, Node<'_, '_>, bool) -> Result<Option<RuleUpdate>>,
) -> Result<String> {
    let document = Document::parse(&xml).context("parse worksheet rules")?;
    let root = document.root_element();
    let mut edits = Vec::new();
    if conditionals {
        for group in root
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "conditionalFormatting")))
        {
            if let Some(update) = revise(&xml, group, true)? {
                edits.push(update);
            }
        }
    }
    if let Some(collection) = direct_child(root, "dataValidations") {
        let mut updates = Vec::new();
        let mut count = 0;
        for rule in collection.children().filter(Node::is_element) {
            ensure!(
                rule.has_tag_name((MAIN_NS, "dataValidation")),
                "unknown data validation element"
            );
            match revise(&xml, rule, false)? {
                Some(update) => {
                    count += usize::from(!update.1.is_empty());
                    updates.push(update);
                }
                None => count += 1,
            }
        }
        if !updates.is_empty() {
            let range = collection.range();
            let replacement = if count == 0 {
                String::new()
            } else {
                for (span, _) in &mut updates {
                    *span = span.start - range.start..span.end - range.start;
                }
                let modified = apply_xml_edits(&xml[range.clone()], updates);
                set_attribute(&modified, "count", count.to_string())?
            };
            edits.push((range, replacement));
        }
    }
    if edits.is_empty() {
        Ok(xml)
    } else {
        Ok(apply_xml_edits(&xml, edits))
    }
}

pub(super) fn delete_rules(
    xml: String,
    worksheet: &str,
    target: &str,
    edited: bool,
    shift: AxisShift,
) -> Result<String> {
    edit_rule_collections(xml, true, |xml, rule, conditional| {
        let areas = applied_areas(rule)?;
        let range = rule.range();
        let mut mapped = Vec::new();
        for &(start, end) in &areas {
            let retained = if edited {
                transform_cell_range(start, end, shift)
            } else {
                Some((start, end))
            };
            if let Some((start, mut after)) = retained {
                let last = axis_of(end, shift.axis);
                if edited && !conditional && last >= shift.first && last <= shift.last {
                    set_axis(&mut after, shift.axis, shift.first);
                }
                mapped.push((start, after));
            }
        }
        if mapped.is_empty() {
            return Ok(Some((range, String::new())));
        }
        let mut formulas = Vec::new();
        if conditional {
            ensure!(
                !matches!(rule.attribute("pivot"), Some("1" | "true")),
                "deleting cells with pivot rules is unsupported"
            );
            for item in rule.children().filter(Node::is_element) {
                ensure!(
                    item.has_tag_name((MAIN_NS, "cfRule"))
                        && matches!(item.attribute("type"), Some("expression" | "cellIs")),
                    "row/column deletion with an unsupported conditional rule"
                );
                for child in item.children().filter(Node::is_element) {
                    ensure!(
                        child.has_tag_name((MAIN_NS, "formula")),
                        "unsupported conditional rule content"
                    );
                    formulas.push(child);
                }
            }
        } else {
            for child in rule.children().filter(Node::is_element) {
                ensure!(
                    child.has_tag_name((MAIN_NS, "formula1"))
                        || child.has_tag_name((MAIN_NS, "formula2")),
                    "unsupported data validation formula element"
                );
                formulas.push(child);
            }
        }
        let mut updates = Vec::new();
        for formula in formulas {
            let original = formula_text(formula)?;
            let revised = if conditional {
                deleted_conditional_formula(
                    original, &areas, &mapped, worksheet, target, edited, shift,
                )?
            } else {
                formula_refs::rewrite_formula(original, Some(worksheet), target, shift)?
            };
            if revised != original {
                let text = formula
                    .first_child()
                    .context("worksheet rule formula text is missing")?
                    .range();
                updates.push((
                    text.start - range.start..text.end - range.start,
                    escape_text(&revised),
                ));
            }
        }
        let range_changed = mapped != areas;
        if !range_changed && updates.is_empty() {
            return Ok(None);
        }
        let markup = apply_xml_edits(&xml[range.clone()], updates);
        if !range_changed {
            return Ok(Some((range, markup)));
        }
        mapped.sort_by_key(|&(start, end)| (start.row, start.col, end.row, end.col));
        let sqref = mapped
            .iter()
            .map(|&(start, end)| cell_range_reference(start, end))
            .collect::<Vec<_>>()
            .join(" ");
        Ok(Some((range, set_attribute(&markup, "sqref", sqref)?)))
    })
}

fn deleted_conditional_formula(
    formula: &str,
    original: &[Area],
    retained: &[Area],
    worksheet: &str,
    target: &str,
    edited: bool,
    shift: AxisShift,
) -> Result<String> {
    let old = application_origin(original).context("conditional formatting has no input origin")?;
    let new =
        application_origin(retained).context("conditional formatting has no output origin")?;
    let original_point = |mut point| {
        let position = axis_of(point, shift.axis);
        if edited && position >= shift.first {
            set_axis(&mut point, shift.axis, position + shift.count());
        }
        point
    };
    let rebase = |source, from: CellCoord, to: CellCoord| {
        formula_refs::rebase_formula(
            source,
            i64::from(to.row) - i64::from(from.row),
            i64::from(to.col) - i64::from(from.col),
        )
    };
    let rewrite = |point| {
        let expanded = rebase(formula, old, original_point(point))?;
        formula_refs::rewrite_formula(&expanded, Some(worksheet), target, shift)
    };
    let template = rewrite(new)?;
    let mut boundaries = BTreeSet::new();
    for first in [shift.first, shift.last + 1] {
        let boundary = AxisShift {
            first,
            last: first,
            ..shift
        };
        boundaries.extend(formula_refs::relative_crossings(
            formula,
            worksheet,
            target,
            boundary,
            axis_of(old, shift.axis),
        )?);
    }
    for &(start, end) in retained {
        let axis_start = axis_of(start, shift.axis);
        let axis_end = axis_of(end, shift.axis);
        let mut checks = BTreeSet::from([axis_start, axis_end]);
        ensure!(
            !edited
                || axis_start >= shift.first
                || axis_end < shift.first
                || boundaries
                    .range(shift.first..=shift.last + 1)
                    .next()
                    .is_none(),
            "deletion splits the relative conditional rule"
        );
        for boundary in boundaries
            .iter()
            .copied()
            .chain(std::iter::once(shift.first))
        {
            let checked = if edited && boundary > shift.last {
                boundary - shift.count()
            } else {
                boundary
            };
            checks.extend(
                [checked.saturating_sub(1), checked]
                    .into_iter()
                    .filter(|candidate| (axis_start..=axis_end).contains(candidate)),
            );
        }
        for axis_position in checks {
            let mut point = start;
            set_axis(&mut point, shift.axis, axis_position);
            ensure!(
                rewrite(point)? == rebase(&template, new, point)?,
                "deletion splits the relative conditional rule"
            );
        }
    }
    Ok(template)
}

fn applied_areas(rule: Node<'_, '_>) -> Result<Vec<Area>> {
    let result = rule
        .attribute("sqref")
        .context("worksheet rule has no applied range")?
        .split_ascii_whitespace()
        .map(parse_cell_range)
        .collect::<Result<Vec<_>>>()?;
    ensure!(
        !result.is_empty(),
        "worksheet rule has an empty applied range"
    );
    Ok(result)
}

fn transfer_rule(
    xml: &str,
    rule: Node<'_, '_>,
    transfer: Transfer,
    edit: RangeRuleEdit,
    conditional: bool,
) -> Result<Option<(std::ops::Range<usize>, String)>> {
    let areas = applied_areas(rule)?;
    let from = transfer.from.bounds();
    let to = transfer.to.bounds();
    let moving = matches!(edit, RangeRuleEdit::Move);
    let same_sheet = !matches!(edit, RangeRuleEdit::Copy { same_sheet: false });
    let incoming: Vec<_> = if same_sheet {
        areas
            .iter()
            .filter_map(|&area| intersect(area, from))
            .collect()
    } else {
        Vec::new()
    };
    let clear_target = !moving || !conditional;
    if incoming.is_empty()
        && (!clear_target || areas.iter().all(|&area| intersect(area, to).is_none()))
    {
        return Ok(None);
    }
    ensure!(
        !same_sheet || intersect(from, to).is_none(),
        "overlapping transfer with worksheet rules is unsupported"
    );
    ensure!(
        !matches!(rule.attribute("pivot"), Some("1" | "true"))
            && !rule.descendants().any(|node| node.has_tag_name("extLst")),
        "pivot or extended worksheet rules cannot be transferred"
    );
    let mut retained = Vec::new();
    for &area in &areas {
        if moving {
            let mut remaining = Vec::new();
            subtract(area, from, &mut remaining);
            for part in remaining {
                if clear_target {
                    subtract(part, to, &mut retained);
                } else {
                    retained.push(part);
                }
            }
        } else {
            subtract(area, to, &mut retained);
        }
    }
    if moving && !conditional && from.0.col == 1 && from.1.col == WorksheetAxis::Columns.limit() {
        // After full-row overwrite, join the adjacent validation strips
        // that start directly below the destination.
        let mut tail = Vec::new();
        retained.retain(|&area| {
            if area.0.row != to.1.row + 1 {
                return true;
            }
            append_moved_area(&mut tail, area);
            false
        });
        retained.extend(tail);
    }
    for &(start, end) in &incoming {
        let moved = (transfer.relocated(start), transfer.relocated(end));
        if moving {
            append_moved_area(&mut retained, moved);
        } else {
            retained.push(moved);
        }
    }
    retained.sort_by_key(|&(start, end)| (start.row, start.col, end.row, end.col));
    let range = rule.range();
    let Some(origin) = application_origin(&retained) else {
        return Ok(Some((range, String::new())));
    };
    let old = application_origin(&areas).context("worksheet rule had no application origin")?;
    let new_reference = retained
        .iter()
        .map(|&(start, end)| cell_range_reference(start, end))
        .collect::<Vec<_>>()
        .join(" ");
    let mut formulas = Vec::new();
    if conditional {
        for item in rule.children().filter(Node::is_element) {
            ensure!(
                item.has_tag_name((MAIN_NS, "cfRule"))
                    && matches!(item.attribute("type"), Some("expression" | "cellIs")),
                "transferring a conditional rule with unsupported type is unsafe"
            );
            for formula in item.children().filter(Node::is_element) {
                ensure!(
                    formula.has_tag_name((MAIN_NS, "formula")),
                    "unsupported conditional rule content"
                );
                formulas.push(formula);
            }
        }
    } else {
        for formula in rule.children().filter(Node::is_element) {
            ensure!(
                formula.has_tag_name((MAIN_NS, "formula1"))
                    || formula.has_tag_name((MAIN_NS, "formula2")),
                "unsupported data validation formula element"
            );
            formulas.push(formula);
        }
    }
    let mut updates = Vec::new();
    // A moved validation retains its formula text even when its applied origin changes.
    if origin != old && !(moving && !conditional && !incoming.is_empty()) {
        let rows = i64::from(origin.row) - i64::from(old.row);
        let columns = i64::from(origin.col) - i64::from(old.col);
        for formula in formulas {
            let before = formula_text(formula)?;
            let after = formula_refs::rebase_formula(before, rows, columns)?;
            if after != before {
                let entry = formula
                    .first_child()
                    .context("worksheet rule formula text is missing")?
                    .range();
                updates.push((
                    entry.start - range.start..entry.end - range.start,
                    escape_text(&after),
                ));
            }
        }
    }
    let markup = apply_xml_edits(&xml[range.clone()], updates);
    Ok(Some((
        range,
        set_attribute(&markup, "sqref", new_reference)?,
    )))
}

fn append_moved_area(areas: &mut Vec<Area>, mut moved: Area) {
    while let Some((index, joint)) = areas
        .iter()
        .enumerate()
        .find_map(|(index, &area)| combined(area, moved).map(|joint| (index, joint)))
    {
        areas.swap_remove(index);
        moved = joint;
    }
    areas.push(moved);
}

fn combined(a: Area, b: Area) -> Option<Area> {
    let (al, ah) = a;
    let (bl, bh) = b;
    if intersect(a, b).is_some_and(|inside| inside == a) {
        return Some(b);
    }
    if intersect(a, b).is_some_and(|inside| inside == b) {
        return Some(a);
    }
    if al.col == bl.col && ah.col == bh.col && al.row <= bh.row + 1 && bl.row <= ah.row + 1 {
        return Some((
            CellCoord {
                row: al.row.min(bl.row),
                col: al.col,
            },
            CellCoord {
                row: ah.row.max(bh.row),
                col: ah.col,
            },
        ));
    }
    if al.row == bl.row && ah.row == bh.row && al.col <= bh.col + 1 && bl.col <= ah.col + 1 {
        return Some((
            CellCoord {
                row: al.row,
                col: al.col.min(bl.col),
            },
            CellCoord {
                row: ah.row,
                col: ah.col.max(bh.col),
            },
        ));
    }
    None
}

fn set_attribute(markup: &str, name: &str, value: String) -> Result<String> {
    let end = start_tag_end(markup, 0)?;
    let tag = update_start_tag(
        &markup[..end],
        &BTreeMap::from([(name.to_owned(), value)]),
        &BTreeSet::new(),
    )?;
    Ok(tag + &markup[end..])
}

fn intersect((a, b): Area, (c, d): Area) -> Option<Area> {
    let low = CellCoord {
        row: a.row.max(c.row),
        col: a.col.max(c.col),
    };
    let high = CellCoord {
        row: b.row.min(d.row),
        col: b.col.min(d.col),
    };
    (low.row <= high.row && low.col <= high.col).then_some((low, high))
}

fn subtract(area: Area, removed: Area, output: &mut Vec<Area>) {
    let Some((first, last)) = intersect(area, removed) else {
        output.push(area);
        return;
    };
    let (low, high) = area;
    let mut piece = |r1, c1, r2, c2| {
        if r1 <= r2 && c1 <= c2 {
            output.push((
                CellCoord { row: r1, col: c1 },
                CellCoord { row: r2, col: c2 },
            ));
        }
    };
    piece(low.row, low.col, first.row - 1, high.col);
    piece(first.row, low.col, last.row, first.col - 1);
    piece(first.row, last.col + 1, last.row, high.col);
    piece(last.row + 1, low.col, high.row, high.col);
}

pub(super) fn shift_rules(
    xml: &str,
    worksheet: &str,
    target: &str,
    edited: bool,
    shift: AxisShift,
) -> Result<String> {
    let document = Document::parse(xml).context("parse conditional formatting before insertion")?;
    let root = document.root_element();
    let groups: Vec<_> = root
        .descendants()
        .filter(|node| node.has_tag_name("conditionalFormatting"))
        .collect();
    let mut edits = Vec::new();
    shift_validations(xml, root, worksheet, target, edited, shift, &mut edits)?;
    let mut highest = 0;
    for group in &groups {
        ensure!(
            group.parent() == Some(root) && group.has_tag_name((MAIN_NS, "conditionalFormatting")),
            "extended conditional formatting is unsupported during insertion"
        );
        ensure!(
            !matches!(group.attribute("pivot"), Some("1" | "true")),
            "pivot conditional formatting is unsupported during insertion"
        );
        for rule in group.children().filter(Node::is_element) {
            ensure!(
                rule.has_tag_name((MAIN_NS, "cfRule")),
                "unknown conditional formatting rule element"
            );
            highest = highest.max(priority(rule)?);
            ensure!(
                !rule
                    .descendants()
                    .any(|node| node.has_tag_name("cfvo")
                        && node.attribute("type") == Some("formula")),
                "formula thresholds in conditional formatting are unsupported during insertion"
            );
        }
    }

    let mut copies = Vec::new();
    for &group in &groups {
        let source_reference = group
            .attribute("sqref")
            .context("conditional formatting has no range")?;
        let original = source_reference
            .split_ascii_whitespace()
            .map(parse_cell_range)
            .collect::<Result<Vec<_>>>()?;
        let old_origin =
            application_origin(&original).context("conditional formatting range is empty")?;
        let formulas: Vec<_> = group
            .children()
            .filter(Node::is_element)
            .flat_map(|rule| {
                rule.children()
                    .filter(|node| node.has_tag_name((MAIN_NS, "formula")))
            })
            .collect();
        let mut cuts = BTreeSet::new();
        for &formula in &formulas {
            let formula = formula_text(formula)?;
            for crossing in formula_refs::relative_crossings(
                formula,
                worksheet,
                target,
                shift,
                axis_of(old_origin, shift.axis),
            )? {
                // The inserted interval joins the section preceding the old
                // coordinate at the insertion point.
                let crossing = if edited && crossing >= shift.first {
                    crossing + shift.count()
                } else {
                    crossing
                };
                cuts.insert(crossing);
            }
        }
        let areas = if edited {
            original
                .iter()
                .map(|&(start, end)| {
                    map_applied_area((start, end), shift)
                        .context("conditional formatting range would move outside the grid")
                })
                .collect::<Result<Vec<_>>>()?
        } else {
            original.clone()
        };
        // The fixed reference partitions column runs only when the crossing
        // occurs inside an applied area. Row runs can also split between areas.
        let cuts: Vec<_> = cuts
            .into_iter()
            .filter(|cut| {
                shift.axis == WorksheetAxis::Rows
                    || areas.iter().any(|&(start, end)| {
                        axis_of(start, shift.axis) < *cut && *cut <= axis_of(end, shift.axis)
                    })
            })
            .collect();
        let mut sections = partition(&areas, &cuts, shift.axis);
        if sections.len() > 1 {
            ensure!(
                group.children().filter(Node::is_element).all(|rule| {
                    matches!(
                        rule.attribute("type"),
                        Some(
                            "expression"
                                | "cellIs"
                                | "containsText"
                                | "notContainsText"
                                | "beginsWith"
                                | "endsWith"
                        )
                    )
                }),
                "insertion splits a conditional rule with range-dependent statistics"
            );
        } else if areas == original {
            sections = vec![original.clone()];
        }
        let mut clones = Vec::new();
        for (index, section) in sections.into_iter().enumerate() {
            let mut prior_origin = application_origin(&section)
                .context("conditional formatting section has no origin")?;
            if edited && axis_of(prior_origin, shift.axis) >= shift.first + shift.count() {
                let prior = axis_of(prior_origin, shift.axis) - shift.count();
                set_axis(&mut prior_origin, shift.axis, prior);
            }
            let (rows, columns) = (
                i64::from(prior_origin.row) - i64::from(old_origin.row),
                i64::from(prior_origin.col) - i64::from(old_origin.col),
            );
            let range = group.range();
            let mut updates = Vec::new();
            for &formula in &formulas {
                let source = formula_text(formula)?;
                let rebased = formula_refs::rebase_formula(source, rows, columns)?;
                let result =
                    formula_refs::rewrite_formula(&rebased, Some(worksheet), target, shift)?;
                if result != source {
                    let entry = formula
                        .first_child()
                        .context("missing conditional formula text node")?;
                    updates.push((
                        entry.range().start - range.start..entry.range().end - range.start,
                        escape_text(&result),
                    ));
                }
            }
            if index != 0 {
                for rule in group.children().filter(Node::is_element) {
                    let replacement = highest
                        .checked_add(priority(rule)?)
                        .and_then(|value| value.checked_add(1))
                        .filter(|value| *value <= i32::MAX as u32)
                        .context("conditional formatting priority exceeds the supported limit")?;
                    let attr = rule
                        .attributes()
                        .find(|attr| attr.name() == "priority")
                        .context("conditional rule has no priority attribute")?;
                    let range_attr = attr.range_value();
                    updates.push((
                        range_attr.start - range.start..range_attr.end - range.start,
                        replacement.to_string(),
                    ));
                }
            }
            let sqref = if section == original {
                source_reference.to_owned()
            } else {
                section
                    .iter()
                    .map(|&(start, end)| cell_range_reference(start, end))
                    .collect::<Vec<_>>()
                    .join(" ")
            };
            if index == 0 && sqref == source_reference && updates.is_empty() {
                continue;
            }
            let markup = apply_xml_edits(&xml[range.clone()], updates);
            let start = super::start_tag_end(&markup, 0)?;
            let end = markup
                .rfind("</")
                .context("conditional formatting has no closing tag")?;
            let rendered = replace_markup(
                &markup,
                &markup[start..end],
                &BTreeMap::from([("sqref".to_owned(), sqref)]),
                &BTreeSet::new(),
            )?;
            if index == 0 {
                edits.push((range, rendered));
            } else {
                clones.push(rendered);
            }
        }
        copies.push(clones);
    }
    let extra = copies.into_iter().rev().flatten().collect::<String>();
    if !extra.is_empty() {
        let end = groups.last().unwrap().range().end;
        edits.push((end..end, extra));
    }
    Ok(apply_xml_edits(xml, edits))
}

type XmlEdits = Vec<(std::ops::Range<usize>, String)>;

fn shift_validations(
    xml: &str,
    root: Node<'_, '_>,
    worksheet: &str,
    target: &str,
    edited: bool,
    shift: AxisShift,
    edits: &mut XmlEdits,
) -> Result<()> {
    for collection in root
        .descendants()
        .filter(|node| node.has_tag_name("dataValidations"))
    {
        ensure!(
            collection.parent() == Some(root)
                && collection.has_tag_name((MAIN_NS, "dataValidations")),
            "extended data validation is unsupported during insertion"
        );
        for rule in collection.children().filter(Node::is_element) {
            ensure!(
                rule.has_tag_name((MAIN_NS, "dataValidation")),
                "unknown data validation element"
            );
            let range = rule.range();
            let source_reference = rule
                .attribute("sqref")
                .context("data validation has no range")?;
            let mut changes = BTreeMap::new();
            if edited {
                let original = source_reference
                    .split_ascii_whitespace()
                    .map(parse_cell_range)
                    .collect::<Result<Vec<_>>>()?;
                ensure!(!original.is_empty(), "data validation range is empty");
                let mapped = original
                    .iter()
                    .map(|&area| {
                        map_applied_area(area, shift)
                            .context("data validation range would move outside the grid")
                    })
                    .collect::<Result<Vec<_>>>()?;
                if mapped != original {
                    let mut mapped = mapped;
                    mapped.sort_by_key(|&(start, end)| (start.row, start.col, end.row, end.col));
                    let sqref = mapped
                        .iter()
                        .map(|&(start, end)| cell_range_reference(start, end))
                        .collect::<Vec<_>>()
                        .join(" ");
                    changes.insert("sqref".to_owned(), sqref);
                }
            }
            let mut updates = Vec::new();
            for formula in rule.children().filter(Node::is_element) {
                ensure!(
                    formula.has_tag_name((MAIN_NS, "formula1"))
                        || formula.has_tag_name((MAIN_NS, "formula2")),
                    "unsupported data validation formula element"
                );
                let source = formula_text(formula)?;
                let rewritten =
                    formula_refs::rewrite_formula(source, Some(worksheet), target, shift)?;
                if rewritten != source {
                    let entry = formula
                        .first_child()
                        .context("missing data validation formula text node")?;
                    updates.push((
                        entry.range().start - range.start..entry.range().end - range.start,
                        escape_text(&rewritten),
                    ));
                }
            }
            if changes.is_empty() && updates.is_empty() {
                continue;
            }
            let markup = apply_xml_edits(&xml[range.clone()], updates);
            let end = super::start_tag_end(&markup, 0)?;
            let updated_tag = super::update_start_tag(&markup[..end], &changes, &BTreeSet::new())?;
            edits.push((range, format!("{updated_tag}{}", &markup[end..])));
        }
    }
    Ok(())
}

fn map_applied_area((start, mut end): Area, shift: AxisShift) -> Option<Area> {
    if axis_of(end, shift.axis) + 1 == shift.first {
        set_axis(&mut end, shift.axis, shift.last);
        Some((start, end))
    } else {
        transform_cell_range(start, end, shift)
    }
}

fn priority(rule: Node<'_, '_>) -> Result<u32> {
    let value = rule
        .attribute("priority")
        .context("conditional rule has no priority")?
        .parse::<u32>()
        .context("invalid conditional formatting priority")?;
    ensure!(
        (1..=i32::MAX as u32).contains(&value),
        "conditional formatting priority is outside the supported range"
    );
    Ok(value)
}

fn formula_text<'a>(node: Node<'a, '_>) -> Result<&'a str> {
    ensure!(
        node.children().count() == 1 && node.first_child().is_some_and(|child| child.is_text()),
        "complex worksheet rule formula markup is unsupported during insertion"
    );
    node.text().context("worksheet rule has no formula text")
}

fn application_origin(areas: &[Area]) -> Option<CellCoord> {
    Some(CellCoord {
        row: areas.iter().map(|area| area.0.row).min()?,
        col: areas.iter().map(|area| area.0.col).min()?,
    })
}

fn axis_of(cell: CellCoord, axis: WorksheetAxis) -> u32 {
    match axis {
        WorksheetAxis::Rows => cell.row,
        WorksheetAxis::Columns => cell.col,
    }
}

fn set_axis(cell: &mut CellCoord, axis: WorksheetAxis, value: u32) {
    match axis {
        WorksheetAxis::Rows => cell.row = value,
        WorksheetAxis::Columns => cell.col = value,
    }
}

fn partition(areas: &[Area], cuts: &[u32], axis: WorksheetAxis) -> Vec<Vec<Area>> {
    let mut buckets: BTreeMap<usize, Vec<Area>> = BTreeMap::new();
    for &(start, end) in areas {
        let mut low = axis_of(start, axis);
        let high = axis_of(end, axis);
        let mut bucket = cuts.partition_point(|cut| *cut <= low);
        for boundary in cuts[bucket..]
            .iter()
            .copied()
            .take_while(|cut| *cut <= high)
            .chain(std::iter::once(high + 1))
        {
            let (mut lo, mut hi) = (start, end);
            set_axis(&mut lo, axis, low);
            set_axis(&mut hi, axis, boundary - 1);
            buckets.entry(bucket).or_default().push((lo, hi));
            low = boundary;
            bucket += 1;
        }
    }
    let cross_axis = match axis {
        WorksheetAxis::Rows => WorksheetAxis::Columns,
        WorksheetAxis::Columns => WorksheetAxis::Rows,
    };
    buckets
        .into_values()
        .map(|mut section| {
            section.sort_by_key(|&(a, b)| (a.row, a.col, b.row, b.col));
            let mut merged: Vec<Area> = Vec::new();
            for range in section {
                if let Some(previous) = merged.iter_mut().rev().find(|prior| {
                    axis_of(prior.0, cross_axis) == axis_of(range.0, cross_axis)
                        && axis_of(prior.1, cross_axis) == axis_of(range.1, cross_axis)
                        && axis_of(prior.1, axis) >= axis_of(range.0, axis)
                }) {
                    let end = axis_of(previous.1, axis).max(axis_of(range.1, axis));
                    set_axis(&mut previous.1, axis, end);
                } else {
                    merged.push(range);
                }
            }
            merged
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn insert_rows() -> AxisShift {
        AxisShift {
            axis: WorksheetAxis::Rows,
            first: 5,
            last: 6,
            inserting: true,
        }
    }

    #[test]
    fn conditional_split_follows_the_relative_reference_crossing() {
        let input = concat!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<conditionalFormatting sqref="C2:C8"><cfRule type="expression" priority="2" dxfId="0">"#,
            r#"<formula>A1&gt;0</formula></cfRule></conditionalFormatting></worksheet>"#,
        );
        let edited = shift_rules(input, "Data Set", "Data Set", true, insert_rows()).unwrap();
        let document = Document::parse(&edited).unwrap();
        let groups: Vec<_> = document
            .root_element()
            .children()
            .filter(Node::is_element)
            .collect();
        assert_eq!(groups.len(), 2);
        for (group, expected) in groups
            .into_iter()
            .zip([("C2:C7", "2", "A1>0"), ("C8:C10", "5", "A7>0")])
        {
            let rule = group.first_element_child().unwrap();
            assert_eq!(
                (
                    group.attribute("sqref"),
                    rule.attribute("priority"),
                    rule.first_element_child().unwrap().text()
                ),
                (Some(expected.0), Some(expected.1), Some(expected.2))
            );
            assert_eq!(rule.attribute("dxfId"), Some("0"));
        }
    }

    #[test]
    fn validation_extends_at_the_insert_boundary_and_keeps_one_rule() {
        let input = concat!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<dataValidations count="1"><dataValidation type="custom" sqref="C2:C4" promptTitle="Enter value">"#,
            r#"<formula1>SUM(A1:A6)&gt;0</formula1></dataValidation></dataValidations></worksheet>"#,
        );
        let edited = shift_rules(input, "Data Set", "Data Set", true, insert_rows()).unwrap();
        let document = Document::parse(&edited).unwrap();
        let collection = document.root_element().first_element_child().unwrap();
        assert_eq!(collection.children().filter(Node::is_element).count(), 1);
        let rule = collection.first_element_child().unwrap();
        assert_eq!(rule.attribute("sqref"), Some("C2:C6"));
        assert_eq!(rule.attribute("promptTitle"), Some("Enter value"));
        assert_eq!(
            rule.first_element_child().unwrap().text(),
            Some("SUM(A1:A8)>0")
        );
    }
}
