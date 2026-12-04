//! Move shared formula members while retaining their typed cached values.

use super::{
    apply_xml_edits, cell_range_reference, escape_text, formula_refs,
    independent_calc::shared::Groups,
    range_edit::{Rectangle, Transfer},
    replace_markup, transform_cell_range, AxisShift, CellCoord, WorksheetAxis, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};

struct Member<'a, 'input> {
    position: CellCoord,
    original: CellCoord,
    formula: Node<'a, 'input>,
    expression: String,
}

pub(super) fn read_member_formula(document: &Document<'_>, coord: CellCoord) -> Result<String> {
    let (groups, _) = read_groups(document)?;
    for member in groups.members()? {
        let (address, _, master) = member?;
        if address == coord {
            return translate(&master.text, master.address, coord);
        }
    }
    anyhow::bail!(
        "shared formula member {} has no declaration",
        coord.reference()
    )
}

pub(super) struct MemberFormulaIndex {
    members: BTreeMap<(u32, u32), (CellCoord, std::sync::Arc<str>)>,
}

impl MemberFormulaIndex {
    pub(super) fn from_worksheet(document: &Document<'_>) -> Result<Self> {
        let (groups, _) = read_groups(document)?;
        let members = groups
            .members()?
            .map(|member| {
                let (address, _, master) = member?;
                Ok((
                    (address.row, address.col),
                    (master.address, master.text.clone()),
                ))
            })
            .collect::<Result<_>>()?;
        Ok(Self { members })
    }

    pub(super) fn formula(&self, address: CellCoord) -> Result<String> {
        let (anchor, text) = self
            .members
            .get(&(address.row, address.col))
            .with_context(|| {
                format!(
                    "shared formula member {} has no declaration",
                    address.reference()
                )
            })?;
        translate(text, *anchor, address)
    }
}

pub(super) fn shift_groups(
    xml: &str,
    worksheet: &str,
    target: &str,
    edited: bool,
    shift: AxisShift,
) -> Result<String> {
    let document = Document::parse(xml).context("parse worksheet shared formulas")?;
    let (groups, nodes) = read_groups(&document)?;
    let mut rewritten = BTreeMap::new();
    for member in groups.members()? {
        let (original, id, master) = member?;
        let formula = nodes[&(original.row, original.col)];
        let expanded = translate(&master.text, master.address, original)?;
        let expression = formula_refs::rewrite_formula(&expanded, Some(worksheet), target, shift)
            .with_context(|| {
            format!(
                "rewrite shared formula {worksheet}!{}",
                original.reference()
            )
        })?;
        let position = if edited {
            transform_cell_range(original, original, shift)
                .context("shared formula member would move outside the grid")?
                .0
        } else {
            original
        };
        rewritten
            .entry(id)
            .or_insert_with(|| (master, Vec::new()))
            .1
            .push(Member {
                original,
                position,
                formula,
                expression,
            });
    }
    let mut highest = rewritten.last_key_value().map_or(0, |(&index, _)| index);
    let mut edits = Vec::new();
    for (index, (master, mut members)) in rewritten {
        members.sort_by_key(|row| (row.position.row, row.position.col));
        let anchor = members
            .iter()
            .find(|member| member.original == master.address)
            .context("missing shared group master member")?;
        let (lo, hi) = master.range;
        let cut = edited
            && match shift.axis {
                WorksheetAxis::Rows => lo.row < shift.first && shift.first <= hi.row,
                WorksheetAxis::Columns => lo.col < shift.first && shift.first <= hi.col,
            };
        let original_group = (!cut)
            .then(|| reusable_group(anchor, &members))
            .transpose()?
            .unwrap_or(false);
        if original_group {
            let bounds = if edited {
                transform_cell_range(lo, hi, shift)
                    .context("shared formula range would move outside the grid")?
            } else {
                (lo, hi)
            };
            let reference = cell_range_reference(bounds.0, bounds.1);
            for member in &members {
                let master = (member.original == anchor.original).then_some(reference.as_str());
                render(xml, member, Some(index), master, &mut edits)?;
            }
            continue;
        }

        // The existing grid remains sparse. Discontinuities in the mapped
        // members and in their translated expressions start new runs.
        let vertical = lo.col == hi.col;
        let mut borrowed_index = false;
        let mut start = 0;
        while start < members.len() {
            let base = &members[start];
            let mut end = start + 1;
            while end < members.len()
                && adjacent(members[end - 1].position, members[end].position, vertical)
                && translate(&base.expression, base.position, members[end].position)?
                    == members[end].expression
            {
                end += 1;
            }
            if end - start >= 4 {
                let id = if borrowed_index {
                    highest = highest
                        .checked_add(1)
                        .context("too many shared formula groups")?;
                    highest
                } else {
                    borrowed_index = true;
                    index
                };
                let reference = cell_range_reference(base.position, members[end - 1].position);
                for (ordinal, member) in members[start..end].iter().enumerate() {
                    render(
                        xml,
                        member,
                        Some(id),
                        (ordinal == 0).then_some(reference.as_str()),
                        &mut edits,
                    )?;
                }
            } else {
                for member in &members[start..end] {
                    render(xml, member, None, None, &mut edits)?;
                }
            }
            start = end;
        }
    }
    Ok(apply_xml_edits(xml, edits))
}

type FormulaNodes<'a, 'input> = BTreeMap<(u32, u32), Node<'a, 'input>>;

/// Resolve the members of a shared formula before its master is replaced.
/// A follower can be replaced without changing the master's declaration.
pub(super) fn prepare_cell_replacement(
    xml: &str,
    coord: CellCoord,
) -> Result<(Cow<'_, str>, bool)> {
    let document = Document::parse(xml).context("parse worksheet before cell replacement")?;
    for formula in document.descendants().filter(|node| {
        node.has_tag_name((MAIN_NS, "f"))
            && matches!(node.attribute("t"), Some("array" | "dataTable"))
    }) {
        if let Some(reference) = formula.attribute("ref") {
            let (first, last) = super::parse_cell_range(reference)?;
            ensure!(
                !(first.row..=last.row).contains(&coord.row)
                    || !(first.col..=last.col).contains(&coord.col),
                "cell replacement intersects an array or data-table formula"
            );
        }
    }
    let Some(formula) =
        super::find_cell(&document, coord).and_then(|cell| super::direct_child(cell, "f"))
    else {
        return Ok((Cow::Borrowed(xml), false));
    };
    match formula.attribute("t") {
        None | Some("normal") => return Ok((Cow::Borrowed(xml), true)),
        Some("shared") if formula.attribute("ref").is_none() => {
            return Ok((Cow::Borrowed(xml), true));
        }
        Some("shared") => {}
        _ => anyhow::bail!("unsupported formula kind for direct cell replacement"),
    }
    let id: u32 = formula
        .attribute("si")
        .context("shared formula master has no group index")?
        .parse()?;
    let (groups, nodes) = read_groups(&document)?;
    let mut edits = Vec::new();
    for member in groups.members()? {
        let (position, index, master) = member?;
        if index != id || position == coord {
            continue;
        }
        let member = Member {
            position,
            original: position,
            formula: nodes[&(position.row, position.col)],
            expression: translate(&master.text, master.address, position)?,
        };
        render(xml, &member, None, None, &mut edits)?;
    }
    Ok((Cow::Owned(apply_xml_edits(xml, edits)), true))
}

fn read_groups<'a, 'input>(
    document: &'a Document<'input>,
) -> Result<(Groups, FormulaNodes<'a, 'input>)> {
    let mut groups = Groups::default();
    let mut nodes = BTreeMap::new();
    for formula in document
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "f")) && node.attribute("t") == Some("shared"))
    {
        let cell = formula
            .parent()
            .filter(|cell| cell.has_tag_name((MAIN_NS, "c")))
            .context("shared formula is outside its cell")?;
        let address = CellCoord::parse(
            cell.attribute("r")
                .context("shared formula cell has no address")?,
        )?;
        ensure!(
            nodes.insert((address.row, address.col), formula).is_none(),
            "duplicate shared formula cell {}",
            address.reference()
        );
        groups.record(address, formula)?;
    }
    Ok((groups, nodes))
}

pub(super) fn require_stationary_range_groups(
    xml: &str,
    owner: &str,
    target: &str,
    edited: bool,
    transfer: Transfer,
) -> Result<()> {
    let document = Document::parse(xml).context("parse worksheet shared formulas before move")?;
    let (groups, _) = read_groups(&document)?;
    let mut checked = BTreeSet::new();
    for member in groups.members()? {
        let (address, id, master) = member?;
        if edited && checked.insert(id) {
            let bounds = Rectangle::enclosing(master.range.0, master.range.1);
            ensure!(
                !transfer.from.intersects(bounds) && !transfer.to.intersects(bounds),
                "range move intersects a shared formula group"
            );
        }
        let expression = translate(&master.text, master.address, address)?;
        let revised =
            formula_refs::rewrite_moved_range(&expression, Some(owner), target, transfer)?;
        ensure!(
            revised == expression,
            "range move affects a reference in shared formula {owner}!{}",
            address.reference()
        );
    }
    Ok(())
}

pub(super) fn require_intact_deletion_groups(
    xml: &str,
    owner: &str,
    target: &str,
    edited: bool,
    shift: AxisShift,
) -> Result<()> {
    let document =
        Document::parse(xml).context("parse worksheet shared formulas before deletion")?;
    let (groups, _) = read_groups(&document)?;
    let mut checked = BTreeSet::new();
    for member in groups.members()? {
        let (address, id, master) = member?;
        if edited && checked.insert(id) {
            let (start, end) = master.range;
            let on_axis = |coordinate: CellCoord| match shift.axis {
                WorksheetAxis::Rows => coordinate.row,
                WorksheetAxis::Columns => coordinate.col,
            };
            ensure!(
                on_axis(end) < shift.first || on_axis(start) > shift.last,
                "row/column deletion cuts a shared formula group"
            );
        }
        if edited {
            continue;
        }
        let expression = translate(&master.text, master.address, address)?;
        let revised = formula_refs::rewrite_formula(&expression, Some(owner), target, shift)?;
        ensure!(
            revised == expression,
            "row/column deletion affects a reference in shared formula {owner}!{}",
            address.reference()
        );
    }
    Ok(())
}

fn reusable_group(base: &Member<'_, '_>, members: &[Member<'_, '_>]) -> Result<bool> {
    for member in members {
        if translate(&base.expression, base.position, member.position)? != member.expression {
            return Ok(false);
        }
    }
    Ok(true)
}

fn translate(formula: &str, from: CellCoord, to: CellCoord) -> Result<String> {
    formula_refs::rebase_formula(
        formula,
        i64::from(to.row) - i64::from(from.row),
        i64::from(to.col) - i64::from(from.col),
    )
}

fn adjacent(left: CellCoord, right: CellCoord, vertical: bool) -> bool {
    if vertical {
        left.col == right.col && left.row + 1 == right.row
    } else {
        left.row == right.row && left.col + 1 == right.col
    }
}

fn render(
    xml: &str,
    member: &Member<'_, '_>,
    group: Option<u32>,
    reference: Option<&str>,
    edits: &mut Vec<(std::ops::Range<usize>, String)>,
) -> Result<()> {
    let node = member.formula;
    let index = group.map(|id| id.to_string());
    let old_index = node.attribute("si");
    let old_reference = node.attribute("ref");
    let text = if reference.is_some() || group.is_none() {
        &member.expression
    } else {
        ""
    };
    if group.is_some() && old_index == index.as_deref() && old_reference == reference {
        if reference.is_none() || node.text().unwrap_or("") == text {
            return Ok(());
        }
    }
    let mut attrs = BTreeMap::new();
    let mut remove = BTreeSet::new();
    if let Some(id) = index {
        attrs.insert("si".to_owned(), id);
        if let Some(reference) = reference {
            attrs.insert("ref".to_owned(), reference.to_owned());
        } else {
            remove.insert("ref".to_owned());
        }
    } else {
        remove.extend(["t", "si", "ref"].map(str::to_owned));
    }
    let range = node.range();
    let replacement = replace_markup(&xml[range.clone()], &escape_text(text), &attrs, &remove)?;
    edits.push((range, replacement));
    Ok(())
}
