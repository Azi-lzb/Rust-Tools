//! Find formula caches affected by an edited region without recalculating values.

use super::{
    data_table, dynamic, formula_text, names::Names, prepare_calculation_worksheet,
    read_formulas_in_worksheet, refs::Area, structured, syntax, Address, CellOrder, Expr, Position,
    Reference,
};
use crate::{
    apply_xml_edits, parse_cell_range, part_text, start_tag_end, update_start_tag, CellCoord,
    XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet, VecDeque};

#[derive(Default)]
pub struct CacheInvalidation {
    pub affected: Vec<(String, String)>,
    pub opaque: Vec<(String, String)>,
}

impl XlsxEditor {
    /// Resolve the worksheet's logical coordinates before editing a range
    /// whose dependent caches will be invalidated.
    pub fn prepare_calculation_edit(&mut self, sheet: &str) -> Result<()> {
        let part = self.sheet(sheet)?.part.clone();
        let xml = part_text(&self.parts, &part)?;
        let doc = Document::parse(&xml)?;
        if let Some(repaired) = prepare_calculation_worksheet(&xml, &doc)? {
            self.apply_range_parts(vec![(part.clone(), repaired)], &part)?;
        }
        Ok(())
    }

    /// Clear caches that can depend on an edited range, without changing formulas or calc settings.
    /// Formulas with dependencies that cannot be resolved statically are cleared conservatively.
    pub fn invalidate_formula_caches(
        &mut self,
        sheet: &str,
        reference: &str,
    ) -> Result<CacheInvalidation> {
        let (first, last) = parse_cell_range(reference)?;
        let lookup = |name: &str| {
            self.sheets()
                .iter()
                .position(|info| info.name.eq_ignore_ascii_case(name))
                .with_context(|| format!("unknown worksheet {name:?}"))
        };
        let source = lookup(sheet)?;
        let changed = Area::single(address(source, first))
            .span(Area::single(address(source, last)))
            .expect("same worksheet");
        let part = self.sheets()[source].part.clone();
        self.invalidate_matching_formula_caches(&|area| area.intersects(changed), &part, false)
    }

    /// Invalidate proven dependencies for a batch of literal edits. A scanner
    /// error leaves all caches intact so the caller can mark the workbook for
    /// recalculation instead of making a partial invalidation.
    pub(crate) fn invalidate_literal_edit_caches<'a>(
        &mut self,
        edits: impl Iterator<Item = (&'a str, &'a str)>,
    ) -> Result<CacheInvalidation> {
        let mut points = BTreeSet::new();
        for (sheet, cell) in edits {
            let index = self
                .sheets()
                .iter()
                .position(|info| info.name == sheet)
                .with_context(|| format!("unknown worksheet {sheet:?}"))?;
            points.insert(address(index, CellCoord::parse(cell)?));
        }
        if points.is_empty() {
            return Ok(CacheInvalidation::default());
        }
        let match_area = |area: Area| {
            let (sheet, (row, col)) = area.cells().next().expect("nonempty area");
            let bottom = row + area.height() as u32 - 1;
            points
                .range((sheet, (row, col))..=(sheet, (bottom, 16_384)))
                .any(|&point| area.contains(point))
        };
        let part = self.sheets()[points.first().expect("nonempty edits").0]
            .part
            .clone();
        self.invalidate_matching_formula_caches(&match_area, &part, true)
    }

    fn invalidate_matching_formula_caches(
        &mut self,
        modified: &dyn Fn(Area) -> bool,
        worksheet: &str,
        preserve_unknown: bool,
    ) -> Result<CacheInvalidation> {
        let lookup = |name: &str| {
            self.sheets()
                .iter()
                .position(|info| info.name.eq_ignore_ascii_case(name))
                .with_context(|| format!("unknown worksheet {name:?}"))
        };
        let workbook = part_text(&self.parts, &self.workbook_part)?;
        let manifest = Document::parse(&workbook)?;
        let names = Names::read(&manifest, self.sheets().len())?;
        let structured_tables = structured::Tables::read(self)?;
        let mut references: BTreeMap<usize, Vec<(Area, Address)>> = BTreeMap::new();
        let mut pending = VecDeque::new();
        let mut affected = BTreeSet::new();
        let mut opaque = BTreeSet::new();
        let mut fixed_groups: BTreeMap<Address, Vec<Address>> = BTreeMap::new();
        let mut fixed_members = BTreeSet::new();
        let mut tables = data_table::Tables::default();
        let mut cell_order = CellOrder::default();
        let mut repaired_parts = BTreeMap::new();
        for (index, info) in self.sheets().iter().enumerate() {
            let xml = part_text(&self.parts, &info.part)?;
            let doc = Document::parse(&xml)?;
            let repaired = if preserve_unknown {
                ensure!(
                    prepare_calculation_worksheet(&xml, &doc)?.is_none(),
                    "cannot determine cache dependencies without rewriting worksheet {:?}",
                    info.name
                );
                None
            } else {
                prepare_calculation_worksheet(&xml, &doc)
                    .with_context(|| format!("resolve coordinates for worksheet {:?}", info.name))?
            };
            let repaired_doc = repaired.as_deref().map(Document::parse).transpose()?;
            let mut dynamic = dynamic::Arrays::default();
            let sheet = read_formulas_in_worksheet(
                &info.name,
                repaired_doc.as_ref().unwrap_or(&doc).root_element(),
                BTreeMap::new(),
                &mut dynamic,
                index,
                &BTreeSet::new(),
                Some((&mut cell_order, &mut tables)),
            )?;
            if let Some(repaired) = repaired {
                repaired_parts.insert(index, repaired);
            }
            dynamic.verify_sheet(index, &sheet)?;
            tables.verify_sheet(index, &sheet, &dynamic)?;
            ensure!(
                sheet.excluded.is_empty(),
                "cannot invalidate array or data-table caches on worksheet {:?}",
                info.name
            );
            for (&member, group) in &dynamic.legacy.members {
                if member == group.anchor {
                    continue;
                }
                fixed_members.insert(member);
                fixed_groups.entry(group.anchor).or_default().push(member);
                if modified(Area::single(member)) && affected.insert(group.anchor) {
                    pending.push_back(group.anchor);
                }
            }
            for (position, formula) in sheet.formulas {
                let owner = (index, position);
                let bindings = Bindings {
                    lookup: &lookup,
                    names: &names,
                    structured_tables: &structured_tables,
                    owner,
                    require_known_footprints: preserve_unknown,
                };
                let mut dependencies = BTreeSet::new();
                let parsed = formula_text(&formula.text)
                    .and_then(|text| syntax::parse(&text, formula.offset));
                let inferred = parsed.and_then(|expr| {
                    collect(
                        &expr,
                        index,
                        &bindings,
                        &mut NameVisits::default(),
                        &mut dependencies,
                        0,
                    )
                });
                let unresolved = if let Err(error) = inferred {
                    if preserve_unknown {
                        return Err(error).with_context(|| {
                            format!(
                                "unresolved dependencies in worksheet {:?} at {}",
                                info.name,
                                CellCoord {
                                    row: position.0,
                                    col: position.1
                                }
                                .reference()
                            )
                        });
                    }
                    opaque.insert(owner);
                    true
                } else {
                    false
                };
                let depends_on_edit = unresolved
                    || modified(Area::single(owner))
                    || dependencies.iter().copied().any(modified);
                if depends_on_edit && affected.insert(owner) {
                    pending.push_back(owner);
                }
                for area in dependencies {
                    references
                        .entry(area.sheet)
                        .or_default()
                        .push((area, owner));
                }
            }
        }
        for (&owner, &anchor) in &tables.members {
            if modified(Area::single(owner)) && affected.insert(owner) {
                pending.push_back(owner);
            }
            for area in tables.references(anchor, owner).map(Area::single) {
                if modified(area) && affected.insert(owner) {
                    pending.push_back(owner);
                }
                references
                    .entry(area.sheet)
                    .or_default()
                    .push((area, owner));
            }
        }
        while let Some(prospect) = pending.pop_front() {
            if let Some(members) = fixed_groups.get(&prospect) {
                for &member in members {
                    if affected.insert(member) {
                        pending.push_back(member);
                    }
                }
            }
            if let Some(edges) = references.get(&prospect.0) {
                for (area, owner) in edges {
                    if area.contains(prospect) && affected.insert(*owner) {
                        pending.push_back(*owner);
                    }
                }
            }
        }

        let mut updates = Vec::new();
        for (index, info) in self.sheets().iter().enumerate() {
            let repaired = repaired_parts.remove(&index);
            let planned: BTreeSet<_> = affected
                .range((index, (0, 0))..(index + 1, (0, 0)))
                .map(|(_, at)| *at)
                .collect();
            if planned.is_empty() {
                if let Some(repaired) = repaired {
                    updates.push((info.part.clone(), repaired));
                }
                continue;
            }
            let addresses = (index, (0, 0))..(index + 1, (0, 0));
            let group_members = tables
                .members
                .range(addresses.clone())
                .map(|(address, _)| address.1)
                .chain(fixed_members.range(addresses).map(|address| address.1))
                .collect();
            let publish_repair = repaired.is_some();
            let xml = match repaired {
                Some(xml) => xml,
                None => part_text(&self.parts, &info.part)?,
            };
            let revised = clear_caches(&xml, planned, &group_members)
                .with_context(|| format!("clear affected caches on worksheet {:?}", info.name))?;
            if publish_repair || revised != xml {
                updates.push((info.part.clone(), revised));
            }
        }
        let display = |&(index, (row, col)): &Address| {
            (
                self.sheets()[index].name.clone(),
                CellCoord { row, col }.reference(),
            )
        };
        let result = CacheInvalidation {
            affected: affected.iter().map(display).collect(),
            opaque: opaque.iter().map(display).collect(),
        };
        self.apply_range_parts(updates, worksheet)?;
        Ok(result)
    }
}

fn address(sheet: usize, cell: CellCoord) -> Address {
    (sheet, (cell.row, cell.col))
}

fn resolve(
    reference: &Reference,
    owner: usize,
    lookup: &dyn Fn(&str) -> Result<usize>,
) -> Result<Area> {
    let index = reference
        .sheet
        .as_deref()
        .map(lookup)
        .transpose()?
        .unwrap_or(owner);
    Ok(Area::single(address(index, reference.cell)))
}

fn direct_reference_area(
    expr: &Expr,
    sheet: usize,
    lookup: &dyn Fn(&str) -> Result<usize>,
) -> Result<Area> {
    match expr {
        Expr::Reference(point) => resolve(point, sheet, lookup),
        Expr::Range(first, last) => {
            let (Expr::Reference(first), Expr::Reference(last)) = (first.as_ref(), last.as_ref())
            else {
                anyhow::bail!("dynamically bound reference range");
            };
            let lo = resolve(first, sheet, lookup)?;
            let hi = resolve(last, lo.sheet, lookup)?;
            lo.span(hi).context("range crosses worksheet boundaries")
        }
        _ => anyhow::bail!("dynamically bound reference area"),
    }
}

struct Bindings<'a> {
    lookup: &'a dyn Fn(&str) -> Result<usize>,
    names: &'a Names,
    structured_tables: &'a structured::Tables,
    owner: Address,
    require_known_footprints: bool,
}

#[derive(Default)]
struct NameVisits {
    active: BTreeSet<(usize, usize)>,
    expanded: BTreeSet<(usize, usize)>,
}

fn collect(
    expr: &Expr,
    sheet: usize,
    bindings: &Bindings<'_>,
    visits: &mut NameVisits,
    areas: &mut BTreeSet<Area>,
    depth: usize,
) -> Result<()> {
    ensure!(depth < super::MAX_DEPTH, "formula dependency nesting limit");
    match expr {
        Expr::Reference(point) => {
            areas.insert(resolve(point, sheet, bindings.lookup)?);
        }
        Expr::StructuredReference(reference) => {
            if let Ok(Some(area)) = bindings
                .structured_tables
                .resolve(reference, Some(bindings.owner))
            {
                areas.insert(area);
            }
        }
        Expr::Range(_, _) => {
            areas.insert(direct_reference_area(expr, sheet, bindings.lookup)?);
        }
        Expr::Name {
            sheet: scope,
            label,
        } => {
            let lookup_scope = scope
                .as_deref()
                .map(bindings.lookup)
                .transpose()?
                .unwrap_or(sheet);
            let Some(definition) = bindings.names.resolve(lookup_scope, label) else {
                if scope.is_none() {
                    if let Some(area) = bindings.structured_tables.named_data(label) {
                        areas.extend(area.ok().flatten());
                        return Ok(());
                    }
                }
                anyhow::bail!("unresolved defined name");
            };
            let owner = definition.scope.unwrap_or(lookup_scope);
            let identity = (definition.index, owner);
            if !visits.expanded.contains(&identity) {
                ensure!(
                    visits.active.insert(identity),
                    "circular defined-name dependency"
                );
                let binding = syntax::parse_defined_name(&formula_text(&definition.definition)?)?;
                collect(&binding, owner, bindings, visits, areas, depth + 1)?;
                visits.active.remove(&identity);
                visits.expanded.insert(identity);
            }
        }
        Expr::Unary(_, child) => collect(child, sheet, bindings, visits, areas, depth + 1)?,
        Expr::Binary(_, left, right) | Expr::Intersection(left, right) => {
            collect(left, sheet, bindings, visits, areas, depth + 1)?;
            collect(right, sheet, bindings, visits, areas, depth + 1)?;
        }
        Expr::Call(name, args) if name == "ROW" => {
            for argument in args {
                match argument {
                    Expr::Reference(_) | Expr::OmittedArgument => {}
                    Expr::Range(first, last)
                        if matches!(
                            (first.as_ref(), last.as_ref()),
                            (Expr::Reference(_), Expr::Reference(_))
                        ) => {}
                    _ => collect(argument, sheet, bindings, visits, areas, depth + 1)?,
                }
            }
        }
        Expr::Call(name, arguments) => {
            ensure!(
                matches!(
                    name.as_str(),
                    "SUM"
                        | "SUBTOTAL"
                        | "FORMULATEXT"
                        | "_XLFN.FORMULATEXT"
                        | "IF"
                        | "IFERROR"
                        | "IFNA"
                        | "SWITCH"
                        | "IFS"
                        | "AND"
                        | "OR"
                        | "NOT"
                        | "SUMIF"
                        | "SUMIFS"
                        | "COUNT"
                        | "COUNTA"
                        | "COUNTIF"
                        | "COUNTIFS"
                        | "COUNTBLANK"
                        | "MIN"
                        | "MAX"
                        | "AVERAGE"
                        | "AVERAGEIF"
                        | "AVERAGEIFS"
                        | "SUMPRODUCT"
                        | "VLOOKUP"
                        | "HLOOKUP"
                        | "INDEX"
                        | "MATCH"
                        | "LOOKUP"
                        | "XLOOKUP"
                        | "_XLFN.XLOOKUP"
                        | "XMATCH"
                        | "_XLFN.XMATCH"
                        | "ISNA"
                        | "ISERROR"
                        | "ISNUMBER"
                        | "ISTEXT"
                        | "ISBLANK"
                        | "ISLOGICAL"
                        | "TRIM"
                        | "TEXT"
                        | "LEN"
                        | "LEFT"
                        | "RIGHT"
                        | "MID"
                        | "CONCAT"
                        | "CONCATENATE"
                        | "UPPER"
                        | "LOWER"
                        | "EXACT"
                        | "VALUE"
                        | "SEARCH"
                        | "FIND"
                        | "SUBSTITUTE"
                        | "ABS"
                        | "INT"
                        | "ROUND"
                        | "ROUNDUP"
                        | "ROUNDDOWN"
                        | "MOD"
                        | "SQRT"
                        | "NOW"
                        | "TODAY"
                        | "YEAR"
                        | "MONTH"
                        | "DAY"
                        | "DATE"
                        | "FALSE"
                        | "TRUE"
                ),
                "unresolved function dependencies"
            );
            if let [criteria, _, values] = arguments.as_slice() {
                ensure!(
                    !bindings.require_known_footprints || name != "LOOKUP",
                    "LOOKUP result vector may extend beyond its declared reference"
                );
                if bindings.require_known_footprints
                    && matches!(name.as_str(), "SUMIF" | "AVERAGEIF")
                {
                    let criteria = direct_reference_area(criteria, sheet, bindings.lookup)?;
                    let values = direct_reference_area(values, sheet, bindings.lookup)?;
                    let (_, first_col, last_col) = criteria.column_span();
                    let first = values.cells().next().expect("nonempty values area");
                    let last = (
                        first.0,
                        (
                            first.1 .0 + criteria.height() as u32 - 1,
                            first.1 .1 + last_col - first_col,
                        ),
                    );
                    ensure!(
                        last.1 .0 <= 1_048_576 && last.1 .1 <= 16_384,
                        "conditional sum range exceeds the grid"
                    );
                    areas.insert(
                        Area::single(first)
                            .span(Area::single(last))
                            .expect("same sheet"),
                    );
                }
            }
            for item in arguments {
                collect(item, sheet, bindings, visits, areas, depth + 1)?;
            }
        }
        Expr::Literal(_)
        | Expr::ArrayConstant(_)
        | Expr::OmittedArgument
        | Expr::ThreeDimensionalReference { .. }
        | Expr::Union(_)
        | Expr::ReferenceOutsideGrid => (),
    }
    Ok(())
}

fn clear_caches(
    xml: &str,
    mut planned: BTreeSet<Position>,
    group_members: &BTreeSet<Position>,
) -> Result<String> {
    let worksheet = Document::parse(xml)?;
    let mut edits = Vec::new();
    for cell in worksheet
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "c")))
    {
        let mut formulas = cell
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "f")));
        let formula = formulas.next();
        let reference = cell.attribute("r");
        if formula.is_none() && (group_members.is_empty() || reference.is_none()) {
            continue;
        }
        let at = CellCoord::parse(reference.context("formula cell has no address")?)?;
        let position = (at.row, at.col);
        if (formula.is_none() && !group_members.contains(&position)) || !planned.remove(&position) {
            continue;
        }
        let mut cache = cell
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "v")));
        let cached = cache.next();
        ensure!(
            formulas.next().is_none()
                && cache.next().is_none()
                && cell.attribute("vm").is_none()
                && cell.attribute("cm").is_none()
                && !cell
                    .children()
                    .any(|node| node.has_tag_name((MAIN_NS, "is"))),
            "unsupported cache layout at {}",
            at.reference()
        );
        if let Some(previous) = cached {
            edits.push((previous.range(), String::new()));
        }
        if cell.attribute("t").is_some() {
            let start = cell.range().start;
            let tag = start..start_tag_end(xml, start)?;
            let replacement = update_start_tag(
                &xml[tag.clone()],
                &BTreeMap::new(),
                &BTreeSet::from(["t".to_owned()]),
            )?;
            edits.push((tag, replacement));
        }
    }
    ensure!(
        planned
            .iter()
            .all(|position| group_members.contains(position)),
        "affected formula cell missing before cache invalidation"
    );
    Ok(apply_xml_edits(xml, edits))
}
