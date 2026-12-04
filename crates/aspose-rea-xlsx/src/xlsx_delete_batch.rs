use crate::{
    apply_xml_edits, formula_refs, part_text, start_tag_end, update_start_tag, upsert_root_child,
    validate_axis_interval, workbook_order, CellCoord, WorksheetAxis, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

pub(crate) struct XlsxDeleteRows {
    pub(crate) sheet: String,
    pub(crate) first_row: u32,
    pub(crate) count: u32,
}

pub(crate) struct DeleteSummary {
    pub(crate) requested_rows: u64,
    pub(crate) cleared_caches: usize,
    pub(crate) requires_recalc: bool,
}

impl XlsxEditor {
    /// Apply a DeleteRows-only Worker plan on a private workbook snapshot.
    /// Coordinates are interpreted against the state after each prior edit.
    pub(crate) fn apply_delete_batch(&mut self, edits: &[XlsxDeleteRows]) -> Result<DeleteSummary> {
        ensure!(!edits.is_empty(), "nonempty deletion plan required");
        self.check_delete_signature()?;
        let targets = self.delete_targets(edits)?;
        let (risk, had_saved_cache) = self.structural_cache_risk(&targets, false)?;
        for edit in edits {
            self.delete_rows_keeping_caches(&edit.sheet, edit.first_row, edit.count)
                .with_context(|| {
                    format!(
                        "delete {} row(s) at {:?}!{}",
                        edit.count, edit.sheet, edit.first_row
                    )
                })?;
        }
        let cleared_caches = if risk { self.clear_delete_caches()? } else { 0 };
        let requires_recalc = risk || had_saved_cache;
        if requires_recalc {
            self.mark_structural_recalculation()?;
        }
        Ok(DeleteSummary {
            requested_rows: edits.iter().map(|edit| u64::from(edit.count)).sum(),
            cleared_caches,
            requires_recalc,
        })
    }

    pub(crate) fn verify_delete_batch(
        &self,
        edits: &[XlsxDeleteRows],
        summary: &DeleteSummary,
    ) -> Result<()> {
        let targets = self.delete_targets(edits)?;
        self.verify_structural_candidate(&targets, summary.cleared_caches, summary.requires_recalc)
    }

    pub(super) fn verify_structural_candidate(
        &self,
        targets: &BTreeMap<&str, u32>,
        cleared_caches: usize,
        requires_recalc: bool,
    ) -> Result<()> {
        for info in &self.sheets {
            if !targets.contains_key(info.name.as_str()) && cleared_caches == 0 {
                continue;
            }
            let xml = part_text(&self.parts, &info.part)?;
            let document = Document::parse(&xml).context("reopen deletion worksheet")?;
            if targets.contains_key(info.name.as_str()) {
                check_delete_grid(document.root_element())?;
            }
            if cleared_caches != 0 {
                for (cell, _) in formula_cells(&document) {
                    ensure!(
                        child(cell, "v").is_none()
                            && child(cell, "is").is_none()
                            && cell.attribute("t").is_none(),
                        "surviving cache after invalidating deletion at {:?}!{}",
                        info.name,
                        cell.attribute("r").unwrap_or("?"),
                    );
                }
            }
        }
        if requires_recalc {
            let xml = part_text(&self.parts, &self.workbook_part)?;
            let doc = Document::parse(&xml)?;
            let calc = child(doc.root_element(), "calcPr").context("missing saved calcPr")?;
            ensure!(
                matches!(calc.attribute("forceFullCalc"), Some("1" | "true"))
                    && matches!(calc.attribute("fullCalcOnLoad"), Some("1" | "true")),
                "saved workbook lacks full recalculation flags",
            );
        }
        Ok(())
    }

    pub(super) fn mark_structural_recalculation(&mut self) -> Result<()> {
        let workbook = self.workbook_part.clone();
        let xml = part_text(&self.parts, &workbook)?;
        let changed = upsert_root_child(
            &xml,
            "calcPr",
            &BTreeMap::from([
                ("fullCalcOnLoad".to_owned(), "1".to_owned()),
                ("forceFullCalc".to_owned(), "1".to_owned()),
            ]),
            &BTreeSet::new(),
            "",
            workbook_order(),
        )?;
        self.set_part_text(&workbook, &changed)
    }

    pub(super) fn check_delete_signature(&self) -> Result<()> {
        let relationships = part_text(&self.parts, "_rels/.rels")?;
        let document = Document::parse(&relationships)?;
        ensure!(
            !self.parts.iter().any(|part| part
                .name
                .split('/')
                .next()
                .is_some_and(|name| { name.eq_ignore_ascii_case("_xmlsignatures") }))
                && !document.root_element().children().any(|node| {
                    node.has_tag_name("Relationship")
                        && node
                            .attribute("Type")
                            .is_some_and(|kind| kind.ends_with("/digital-signature/origin"))
                }),
            "row deletion of a signed workbook is unsupported",
        );
        Ok(())
    }

    fn delete_targets<'a>(&'a self, edits: &[XlsxDeleteRows]) -> Result<BTreeMap<&'a str, u32>> {
        let mut targets = BTreeMap::new();
        for edit in edits {
            let info = self.sheet(&edit.sheet)?;
            validate_axis_interval(edit.first_row, edit.count, WorksheetAxis::Rows.limit())?;
            targets
                .entry(info.name.as_str())
                .and_modify(|first: &mut u32| *first = (*first).min(edit.first_row))
                .or_insert(edit.first_row);
        }
        Ok(targets)
    }

    pub(super) fn structural_cache_risk(
        &self,
        targets: &BTreeMap<&str, u32>,
        anchored_print_names: bool,
    ) -> Result<(bool, bool)> {
        let names = targets.keys().copied().collect::<Vec<_>>();
        let mut risk = false;
        let mut had_saved_cache = false;
        let workbook = part_text(&self.parts, &self.workbook_part)?;
        let document =
            Document::parse(&workbook).context("inspect defined names before row deletion")?;
        for node in document
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "definedName")))
        {
            if anchored_print_names && is_layout_print_name(node) {
                continue;
            }
            let Some(formula) = node.text() else { continue };
            let owner = node
                .attribute("localSheetId")
                .map(|value| {
                    let index: usize =
                        value.parse().context("invalid defined-name localSheetId")?;
                    Ok::<_, anyhow::Error>(
                        self.sheets
                            .get(index)
                            .context("defined-name localSheetId out of range")?
                            .name
                            .as_str(),
                    )
                })
                .transpose()?;
            risk |= formula_refs::references_deleted_rows(formula, owner, &names)
                .with_context(|| format!("inspect defined name {:?}", node.attribute("name")))?;
        }
        for info in &self.sheets {
            let xml = part_text(&self.parts, &info.part)?;
            let document = Document::parse(&xml)
                .with_context(|| format!("inspect worksheet {:?}", info.name))?;
            let target_row = targets.get(info.name.as_str()).copied();
            if target_row.is_some() {
                ensure!(
                    child(document.root_element(), "sheetProtection").is_none(),
                    "row deletion of protected worksheet {:?} is unsupported",
                    info.name
                );
                check_delete_grid(document.root_element())?;
            }
            for (cell, formula) in formula_cells(&document) {
                let reference = cell.attribute("r").context("formula cell lacks address")?;
                let at = CellCoord::parse(reference)?;
                risk |= target_row.is_some_and(|first| at.row >= first);
                had_saved_cache |= child(cell, "v").is_some_and(|v| v.text().is_some())
                    || child(cell, "is").is_some();
                if let Some(text) = formula.text() {
                    risk |= formula_refs::references_deleted_rows(text, Some(&info.name), &names)
                        .with_context(|| {
                        format!("inspect formula {:?}!{reference}", info.name)
                    })?;
                }
            }
        }
        Ok((risk, had_saved_cache))
    }

    pub(super) fn clear_delete_caches(&mut self) -> Result<usize> {
        let mut updates = Vec::new();
        let mut count = 0;
        for info in &self.sheets {
            let xml = part_text(&self.parts, &info.part)?;
            let (updated, n) = clear_ordinary_caches(&xml)
                .with_context(|| format!("clear row deletion caches on {:?}", info.name))?;
            count += n;
            if n != 0 {
                updates.push((info.part.clone(), updated));
            }
        }
        for (part, xml) in updates {
            self.set_part_text(&part, &xml)?;
        }
        Ok(count)
    }
}

pub(super) fn is_layout_print_name(node: Node<'_, '_>) -> bool {
    node.attribute("localSheetId").is_some()
        && node.attribute("name").is_some_and(|name| {
            name.eq_ignore_ascii_case("_xlnm.Print_Area")
                || name.eq_ignore_ascii_case("_xlnm.Print_Titles")
        })
}

fn child<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    node.children()
        .find(|child| child.has_tag_name((MAIN_NS, name)))
}

fn formula_cells<'a, 'input>(
    doc: &'a Document<'input>,
) -> impl Iterator<Item = (Node<'a, 'input>, Node<'a, 'input>)> + 'a {
    doc.descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "c")))
        .filter_map(|cell| child(cell, "f").map(|formula| (cell, formula)))
}

fn check_delete_grid(root: Node<'_, '_>) -> Result<()> {
    ensure!(
        root.has_tag_name((MAIN_NS, "worksheet")),
        "unexpected deletion worksheet root"
    );
    let mut grids = root
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "sheetData")));
    let grid = grids.next().context("deletion worksheet lacks sheetData")?;
    ensure!(grids.next().is_none(), "duplicate worksheet sheetData");
    let mut last_row = 0;
    for row in grid.children().filter(Node::is_element) {
        ensure!(
            row.has_tag_name((MAIN_NS, "row")),
            "unexpected worksheet grid element"
        );
        let label = row.attribute("r").context("row address is missing")?;
        let number: u32 = label.parse().context("invalid row number")?;
        ensure!(
            last_row < number
                && number <= WorksheetAxis::Rows.limit()
                && label == number.to_string(),
            "noncanonical worksheet row order or number"
        );
        last_row = number;
        let mut last_column = 0;
        for cell in row.children().filter(Node::is_element) {
            ensure!(
                cell.has_tag_name((MAIN_NS, "c")),
                "unexpected worksheet row element"
            );
            let label = cell.attribute("r").context("cell address is missing")?;
            let at = CellCoord::parse(label)?;
            ensure!(
                at.row == number && at.col > last_column && label == at.reference(),
                "noncanonical worksheet cell order or address"
            );
            last_column = at.col;
        }
    }
    Ok(())
}

fn clear_ordinary_caches(xml: &str) -> Result<(String, usize)> {
    let doc = Document::parse(xml)?;
    let mut patches = Vec::new();
    let mut count = 0;
    for (cell, formula) in formula_cells(&doc) {
        let mut values = cell
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "v")));
        let value = values.next();
        ensure!(
            matches!(formula.attribute("t"), None | Some("normal" | "shared"))
                && cell
                    .children()
                    .filter(|node| node.has_tag_name((MAIN_NS, "f")))
                    .count()
                    == 1
                && values.next().is_none()
                && child(cell, "is").is_none()
                && cell.attribute("cm").is_none()
                && cell.attribute("vm").is_none(),
            "unsupported formula cache layout at {}",
            cell.attribute("r").unwrap_or("?"),
        );
        if let Some(value) = value {
            patches.push((value.range(), String::new()));
        }
        let typed = cell.attribute("t").is_some();
        if typed {
            let start = cell.range().start;
            let end = start_tag_end(xml, start)?;
            patches.push((
                start..end,
                update_start_tag(
                    &xml[start..end],
                    &BTreeMap::new(),
                    &BTreeSet::from(["t".to_owned()]),
                )?,
            ));
        }
        count += usize::from(value.is_some() || typed);
    }
    Ok((apply_xml_edits(xml, patches), count))
}
