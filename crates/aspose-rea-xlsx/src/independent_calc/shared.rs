use super::{formula_content, CellCoord, Formula, Position};
use crate::{
    apply_xml_edits, cell_range_reference, include_dimension_coord, parse_cell_range, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::{
    cmp::Reverse,
    collections::{BTreeMap, BTreeSet, BinaryHeap},
    ops::Range,
    sync::Arc,
};

#[derive(Default)]
pub(crate) struct Groups {
    masters: BTreeMap<u32, Master>,
    members: Vec<(CellCoord, u32)>,
}

pub(crate) struct Master {
    pub(crate) address: CellCoord,
    pub(crate) range: (CellCoord, CellCoord),
    pub(crate) text: Arc<str>,
    declaration_offset: usize,
    reference: Range<usize>,
}

/// Reconcile stale master ranges after worksheet rows and cells have logical addresses.
pub(super) fn normalize_ranges(xml: &str, doc: &Document<'_>) -> Result<Option<String>> {
    let Some(data) = doc
        .root_element()
        .children()
        .find(|node| node.has_tag_name((MAIN_NS, "sheetData")))
    else {
        return Ok(None);
    };
    let mut groups = Groups::default();
    let mut markers = Vec::new();
    let mut undeclared_masters = BTreeSet::new();
    for formula in data
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "f")) && node.attribute("t") == Some("shared"))
    {
        let cell = formula
            .parent()
            .filter(|node| node.has_tag_name((MAIN_NS, "c")))
            .context("shared formula is outside its cell")?;
        let address = CellCoord::parse(
            cell.attribute("r")
                .context("shared formula cell has no address")?,
        )?;
        let index = groups.record_master(address, formula)?;
        if formula.attribute("ref").is_none()
            && formula.children().any(|child| {
                child.is_text() && child.text().is_some_and(|text| !text.trim().is_empty())
            })
        {
            undeclared_masters.insert(index);
        }
        markers.push((address, index, formula.range()));
    }

    let mut edits = Vec::new();
    let mut logical_bounds = BTreeMap::new();
    for (address, index, marker) in markers {
        match groups.masters.get(&index) {
            Some(master) if marker.start >= master.declaration_offset => {
                // A range already containing its master is a valid envelope. A
                // displaced master instead starts a new envelope from its members.
                let bounds = logical_bounds.entry(index).or_insert_with(|| {
                    range_contains(master.range, master.address).then_some(master.range)
                });
                include_dimension_coord(bounds, address);
            }
            Some(_) => edits.push((marker, String::new())),
            None if undeclared_masters.contains(&index) => edits.push((marker, String::new())),
            None => return Err(missing_master(address, index)),
        }
    }
    for (index, bounds) in logical_bounds {
        let master = &groups.masters[&index];
        if let Some((start, end)) = bounds.filter(|bounds| *bounds != master.range) {
            edits.push((master.reference.clone(), cell_range_reference(start, end)));
        }
    }
    Ok((!edits.is_empty()).then(|| apply_xml_edits(xml, edits)))
}

impl Groups {
    pub(crate) fn record(&mut self, address: CellCoord, node: Node<'_, '_>) -> Result<()> {
        let index = self.record_master(address, node)?;
        self.members.push((address, index));
        Ok(())
    }

    fn record_master(&mut self, address: CellCoord, node: Node<'_, '_>) -> Result<u32> {
        let index = node
            .attribute("si")
            .with_context(|| format!("shared formula at {} has no si", address.reference()))?
            .parse::<u32>()
            .with_context(|| format!("invalid shared formula si at {}", address.reference()))?;
        if let Some(reference) = node.attribute_node("ref") {
            let range = parse_cell_range(reference.value())?;
            let text = formula_content(node);
            ensure!(
                !text.trim().is_empty(),
                "missing shared formula master text at {}",
                address.reference()
            );
            ensure!(
                self.masters
                    .insert(
                        index,
                        Master {
                            address,
                            range,
                            text: text.into(),
                            declaration_offset: node.range().start,
                            reference: reference.range_value(),
                        },
                    )
                    .is_none(),
                "duplicate shared formula master for si={index}"
            );
        }
        Ok(index)
    }

    pub(super) fn bind(self, formulas: &mut BTreeMap<Position, Formula>) -> Result<()> {
        for member in self.members_by_index() {
            let (address, _, master) = member?;
            formulas.insert(
                (address.row, address.col),
                Formula {
                    text: Arc::clone(&master.text),
                    offset: (
                        address.row as i32 - master.address.row as i32,
                        address.col as i32 - master.address.col as i32,
                    ),
                    contains_subtotal: Default::default(),
                },
            );
        }
        Ok(())
    }

    pub(crate) fn members(
        &self,
    ) -> Result<impl Iterator<Item = Result<(CellCoord, u32, &Master)>> + '_> {
        self.validate_master_ranges()?;
        Ok(self.members_by_index())
    }

    fn members_by_index(&self) -> impl Iterator<Item = Result<(CellCoord, u32, &Master)>> + '_ {
        self.members.iter().copied().map(|(address, index)| {
            let master = self
                .masters
                .get(&index)
                .ok_or_else(|| missing_master(address, index))?;
            ensure!(
                range_contains(master.range, address),
                "shared formula at {} is outside its master range for si={index}",
                address.reference()
            );
            Ok((address, index, master))
        })
    }

    fn validate_master_ranges(&self) -> Result<()> {
        let mut records: Vec<_> = self.masters.iter().collect();
        records.sort_unstable_by_key(|(_, master)| master.range.0.row);
        let mut endings = BinaryHeap::new();
        let mut active = BTreeMap::new();
        for (index, master) in records {
            let (first, last) = master.range;
            while let Some(&Reverse((row, column))) = endings.peek() {
                if row >= first.row {
                    break;
                }
                endings.pop();
                active.remove(&column);
            }
            ensure!(
                active
                    .range(..=last.col)
                    .next_back()
                    .is_none_or(|(_, &end)| end < first.col),
                "overlapping shared formula master range for si={index}"
            );
            active.insert(first.col, last.col);
            endings.push(Reverse((last.row, first.col)));
        }
        Ok(())
    }
}

fn range_contains((first, last): (CellCoord, CellCoord), address: CellCoord) -> bool {
    (first.row..=last.row).contains(&address.row) && (first.col..=last.col).contains(&address.col)
}

fn missing_master(address: CellCoord, index: u32) -> anyhow::Error {
    anyhow::anyhow!(
        "shared formula at {} has no master for si={index}",
        address.reference()
    )
}

#[cfg(test)]
mod tests {
    use super::{normalize_ranges, BTreeMap, CellCoord, Document, Groups, MAIN_NS};

    fn worksheet(rows: &str) -> String {
        format!("<worksheet xmlns='{MAIN_NS}'><sheetData>{rows}</sheetData></worksheet>")
    }

    #[test]
    fn repairs_displaced_master_and_extends_valid_envelope_without_populating_gaps() {
        let xml = worksheet(concat!(
            "<row r='2'><c r='C2'><f t='shared' si='5' ref = 'C5:D7' ca='1'>B5&amp;B7</f><v>91</v></c></row>",
            "<row r='4'><c r='D4'><f t='shared' si='17' ref='C4:D8'>ROW()</f><v>92</v></c></row>",
            "<row r='5'><c r='C5'><v>93</v></c><c r='F5'><f t='shared' si='17'/><v>94</v></c></row>",
            "<row r='8'><c r='C8'><f t='shared' si='5'/><v>95</v></c></row>"
        ));
        let normalized = normalize_ranges(&xml, &Document::parse(&xml).unwrap())
            .unwrap()
            .unwrap();
        assert_eq!(
            normalized,
            xml.replace("C5:D7", "C2:C8").replace("C4:D8", "C4:F8")
        );
        assert!(
            normalize_ranges(&normalized, &Document::parse(&normalized).unwrap())
                .unwrap()
                .is_none()
        );
    }

    #[test]
    fn calculation_uses_explicit_group_indices_even_when_envelopes_overlap() {
        let xml = worksheet(concat!(
            "<row r='2'><c r='C2'><f t='shared' si='5' ref='C2:C8'>B2+1</f></c></row>",
            "<row r='3'><c r='C3'><f t='shared' si='7' ref='C3:C7'>B3+2</f></c></row>",
            "<row r='4'><c r='C4'><f t='shared' si='5'/></c></row>",
            "<row r='5'><c r='C5'><f t='shared' si='7'/></c></row>"
        ));
        let doc = Document::parse(&xml).unwrap();
        assert!(normalize_ranges(&xml, &doc).unwrap().is_none());
        let mut groups = Groups::default();
        for formula in doc
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "f")))
        {
            let address =
                CellCoord::parse(formula.parent().unwrap().attribute("r").unwrap()).unwrap();
            groups.record(address, formula).unwrap();
        }
        assert!(groups.members().is_err());
        let mut formulas = BTreeMap::new();
        groups.bind(&mut formulas).unwrap();
        assert_eq!(formulas.len(), 4);
        assert_eq!(formulas[&(4, 3)].text.as_ref(), "B2+1");
        assert_eq!(formulas[&(5, 3)].text.as_ref(), "B3+2");
    }

    #[test]
    fn strips_measured_unbound_markers_and_preserves_cached_values() {
        let early = "<f t='shared' si='5'/>";
        let missing_ref = "<f t='shared' si='7'>B3+2</f>";
        let unbound = "<f t='shared' si='7'/>";
        let xml = worksheet(&format!(
            concat!(
                "<row r='2'><c r='C2'>{}<v>901</v></c></row>",
                "<row r='3'><c r='C3'><f t='shared' si='5' ref='C2:C8'>B3+1</f><v>902</v></c>",
                "<c r='D3' t='str'>{}<v>keep</v></c></row>",
                "<row r='4'><c r='C4'><f t='shared' si='5'/><v>903</v></c>",
                "<c r='D4'>{}<v>904</v></c></row>"
            ),
            early, missing_ref, unbound
        ));
        let normalized = normalize_ranges(&xml, &Document::parse(&xml).unwrap())
            .unwrap()
            .unwrap();
        assert_eq!(
            normalized,
            xml.replacen(early, "", 1)
                .replace(missing_ref, "")
                .replace(unbound, "")
        );
    }

    #[test]
    fn rejects_shared_members_without_a_unique_master() {
        let follower = "<c r='A2'><f t='shared' si='5'/></c>";
        let master = "<c r='A2'><f t='shared' si='5' ref='A2:B2'>1</f></c>";
        let second = "<c r='B2'><f t='shared' si='5' ref='A2:B2'>2</f></c>";
        for (cells, expected) in [
            (follower.to_owned(), "has no master for si=5"),
            (
                format!("{master}{second}"),
                "duplicate shared formula master for si=5",
            ),
        ] {
            let xml = worksheet(&format!("<row r='2'>{cells}</row>"));
            let error = normalize_ranges(&xml, &Document::parse(&xml).unwrap())
                .unwrap_err()
                .to_string();
            assert!(error.contains(expected), "{error}");
        }
    }
}
