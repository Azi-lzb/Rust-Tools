use super::{as_number, numeric_result, Address, Calculation, Expr, Sheet, Value, MAX_VISITS};
use crate::independent_calc::CalculationError;
use crate::{parse_cell_range, part_text, CellCoord, XlsxEditor, MAIN_NS};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

const DYNAMIC_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

pub(super) fn is_member_marker(cell: Node<'_, '_>, formula: Node<'_, '_>) -> bool {
    cell.attribute("cm").is_none()
        && formula.first_child().is_none()
        && formula.attributes().len() == 1
        && matches!(formula.attribute("ca"), Some("1" | "true"))
}

pub(super) fn metadata_indices(editor: &XlsxEditor) -> Result<BTreeSet<usize>> {
    let Some(path) = super::rich_error::metadata_path(editor)? else {
        return Ok(BTreeSet::new());
    };
    let xml = part_text(&editor.parts, &path)?;
    let doc = Document::parse(&xml).context("read sheet metadata")?;
    let root = doc.root_element();
    let Some(types) = root
        .children()
        .find(|node| node.has_tag_name((MAIN_NS, "metadataTypes")))
    else {
        return Ok(BTreeSet::new());
    };
    let Some(type_index) = types
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "metadataType")))
        .position(|node| {
            node.attribute("name") == Some("XLDAPR")
                && matches!(node.attribute("cellMeta"), Some("1" | "true"))
        })
        .map(|index| index + 1)
    else {
        return Ok(BTreeSet::new());
    };
    let future = root.children().find(|node| {
        node.has_tag_name((MAIN_NS, "futureMetadata")) && node.attribute("name") == Some("XLDAPR")
    });
    let Some((future, cell_metadata)) = future.zip(
        root.children()
            .find(|node| node.has_tag_name((MAIN_NS, "cellMetadata"))),
    ) else {
        return Ok(BTreeSet::new());
    };
    let dynamic: BTreeSet<_> = future
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "bk")))
        .enumerate()
        .filter(|(_, block)| {
            block.descendants().any(|node| {
                node.has_tag_name((DYNAMIC_NS, "dynamicArrayProperties"))
                    && matches!(node.attribute("fDynamic"), Some("1" | "true"))
            })
        })
        .map(|(index, _)| index)
        .collect();
    Ok(cell_metadata
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "bk")))
        .enumerate()
        .filter(|(_, block)| {
            let mut records = block
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "rc")));
            records.next().is_some_and(|record| {
                records.next().is_none()
                    && record.attribute("t").and_then(|value| value.parse().ok())
                        == Some(type_index)
                    && record
                        .attribute("v")
                        .and_then(|value| value.parse::<usize>().ok())
                        .is_some_and(|index| dynamic.contains(&index))
            })
        })
        .map(|(index, _)| index + 1)
        .collect())
}

#[derive(Default)]
pub(super) struct Arrays {
    pub(super) anchors: BTreeMap<Address, (usize, usize)>,
    pub(super) original: BTreeMap<Address, Address>,
    pub(super) members: BTreeMap<Address, Address>,
    pub(super) original_errors: BTreeSet<Address>,
    pub(super) inactive_markers: BTreeSet<Address>,
    pub(super) legacy: super::legacy_array::FixedArrays,
    results: BTreeMap<Address, Spill>,
}

struct Spill {
    shape: (usize, usize),
    values: Vec<Value>,
}

fn positions(
    (sheet, (row, col)): Address,
    (height, width): (usize, usize),
) -> impl Iterator<Item = Address> {
    (row..row + height as u32)
        .flat_map(move |r| (col..col + width as u32).map(move |c| (sheet, (r, c))))
}

impl Arrays {
    pub(super) fn for_scenario(&self) -> Self {
        Self {
            anchors: self.anchors.clone(),
            original: self.original.clone(),
            members: self.members.clone(),
            original_errors: self.original_errors.clone(),
            inactive_markers: self.inactive_markers.clone(),
            legacy: self.legacy.for_scenario(),
            results: BTreeMap::new(),
        }
    }

    pub(super) fn is_anchor(
        &self,
        address: Address,
        metadata: &BTreeSet<usize>,
        cell: Node<'_, '_>,
    ) -> bool {
        (cell.attribute("vm").is_none() || self.original_errors.contains(&address))
            && cell
                .attribute("cm")
                .and_then(|value| value.parse().ok())
                .is_some_and(|index| metadata.contains(&index))
    }

    pub(super) fn record(
        &mut self,
        sheet: usize,
        metadata: &BTreeSet<usize>,
        cell: Node<'_, '_>,
        formula: Node<'_, '_>,
        at: CellCoord,
    ) -> Result<bool> {
        let anchor = (sheet, (at.row, at.col));
        if !self.is_anchor(anchor, metadata, cell) {
            return Ok(false);
        }
        let (first, last) = parse_cell_range(
            formula
                .attribute("ref")
                .context("dynamic array formula has no range")?,
        )?;
        ensure!(first == at, "dynamic array formula is outside its anchor");
        let shape = (
            (last.row - first.row + 1) as usize,
            (last.col - first.col + 1) as usize,
        );
        ensure!(
            shape
                .0
                .checked_mul(shape.1)
                .is_some_and(|size| size <= MAX_VISITS - self.members.len()),
            "dynamic array extent exceeds calculation budget"
        );
        self.anchors.insert(anchor, shape);
        for address in positions(anchor, shape) {
            ensure!(
                self.members.insert(address, anchor).is_none(),
                "overlapping dynamic arrays"
            );
        }
        Ok(true)
    }

    pub(super) fn verify_sheet(&self, sheet_index: usize, sheet: &Sheet) -> Result<()> {
        let addresses = (sheet_index, (1, 1))..=(sheet_index, (1_048_576, 16_384));
        for (&address, &anchor) in self.members.range(addresses.clone()) {
            ensure!(
                !sheet.is_grouped(address.1)
                    && (address == anchor || !sheet.formulas.contains_key(&address.1)),
                "dynamic array overlaps another formula on worksheet {:?}",
                sheet.name
            );
        }
        for (&address, member) in self.legacy.members.range(addresses) {
            ensure!(
                !self.members.contains_key(&address)
                    && !sheet.is_grouped(address.1)
                    && (address == member.anchor || !sheet.formulas.contains_key(&address.1)),
                "fixed array overlaps another formula on worksheet {:?}",
                sheet.name
            );
        }
        Ok(())
    }

    pub(super) fn result_shape(&self, anchor: Address) -> Result<(usize, usize)> {
        Ok(self
            .results
            .get(&anchor)
            .context("dynamic array result is missing")?
            .shape)
    }

    pub(super) fn result(&self, anchor: Address, position: super::Position) -> Result<Value> {
        let result = self
            .results
            .get(&anchor)
            .context("dynamic array result is missing")?;
        let (row, col) = (
            (position.0 - anchor.1 .0) as usize,
            (position.1 - anchor.1 .1) as usize,
        );
        let (height, width) = result.shape;
        if row < height && col < width {
            Ok(result.values[row * width + col].clone())
        } else {
            Ok(Value::Blank)
        }
    }
}

impl Calculation {
    pub(super) fn refresh_dynamic_layout(&mut self) -> Result<BTreeSet<Address>> {
        let anchors: Vec<_> = self.dynamic.anchors.keys().copied().collect();
        let mut invalidated = BTreeSet::new();
        let mut seen_shapes = BTreeSet::new();
        loop {
            for &anchor in &anchors {
                self.cell(anchor, 0)?;
            }
            let shapes = anchors
                .iter()
                .map(|&anchor| Ok((anchor, self.dynamic.result_shape(anchor)?)))
                .collect::<Result<Vec<_>>>()?;
            let mut members = BTreeMap::new();
            for &(anchor, shape) in &shapes {
                for address in positions(anchor, shape) {
                    ensure!(
                        members.len() < MAX_VISITS,
                        "dynamic layout exceeds calculation budget"
                    );
                    ensure!(
                        members.insert(address, anchor).is_none(),
                        "overlapping dynamic results"
                    );
                }
            }
            if members == self.dynamic.members {
                return Ok(invalidated);
            }
            ensure!(seen_shapes.insert(shapes), "unstable dynamic array layout");
            self.dynamic.members = members;
            invalidated.extend(self.memo.keys().copied());
            self.memo.clear();
            self.read_history.discard_all_memo();
            self.dynamic.results.clear();
        }
    }

    pub(super) fn evaluate_dynamic(
        &mut self,
        anchor: Address,
        expr: &Expr,
        depth: usize,
    ) -> Result<Value> {
        let (mut shape, mut values) = match expr {
            Expr::Call(name, args) if matches!(name.as_str(), "SEQUENCE" | "_XLFN.SEQUENCE") => {
                self.sequence(anchor.0, args, depth)?
            }
            _ => self.dynamic_values(anchor.0, expr, depth)?,
        };
        let sheet = &self.sheets[anchor.0];
        let out_of_grid = shape.0 > (1_048_577 - anchor.1 .0) as usize
            || shape.1 > (16_385 - anchor.1 .1) as usize;
        let occupied = !out_of_grid
            && positions(anchor, shape).any(|address| {
                if address == anchor {
                    return false;
                }
                let old_owner = self.dynamic.original.get(&address).copied();
                old_owner.is_some_and(|owner| owner != anchor)
                    || (old_owner.is_none() && sheet.values.contains_key(&address.1))
                    || sheet.formulas.contains_key(&address.1)
                    || sheet.is_grouped(address.1)
                    || self.dynamic.legacy.members.contains_key(&address)
                    || self.tables.members.contains_key(&address)
                    || self.inputs.contains_key(&address)
            });
        if out_of_grid || occupied {
            shape = (1, 1);
            values = vec![Value::Error(CalculationError::Spill)];
        }
        for value in &mut values {
            if matches!(value, Value::Blank) {
                *value = Value::Number(0.0);
            }
        }
        let head = values[0].clone();
        self.dynamic.results.insert(anchor, Spill { shape, values });
        Ok(head)
    }

    fn sequence(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<((usize, usize), Vec<Value>)> {
        ensure!(
            (1..=4).contains(&args.len()),
            "unsupported SEQUENCE arguments"
        );
        let mut params = [1.0; 4];
        for (param, arg) in params.iter_mut().zip(args) {
            if !matches!(arg, Expr::OmittedArgument) {
                match as_number(self.eval(sheet, arg, depth)?) {
                    Ok(value) => *param = value,
                    Err(error) => return Ok(((1, 1), vec![Value::Error(error)])),
                }
            }
        }
        let [rows, cols, start, step] = params;
        let (rows, cols) = (rows as usize, cols as usize);
        if rows == 0 || cols == 0 {
            return Ok(((1, 1), vec![Value::Error(CalculationError::Value)]));
        }
        let size = rows
            .checked_mul(cols)
            .filter(|&size| size <= MAX_VISITS)
            .context("SEQUENCE extent exceeds calculation budget")?;
        let mut values = Vec::with_capacity(size);
        for index in 0..size {
            self.visit(depth)?;
            values.push(numeric_result(start + index as f64 * step));
        }
        Ok(((rows, cols), values))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::independent_calc::{read_formulas_with_groups, NumericEdit};
    use calamine::Data;

    #[test]
    fn blocked_spill_is_a_typed_error_until_the_footprint_is_clear() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
<row r="1"><c r="B1" cm="1"><f t="array" ref="B1">_xlfn.SEQUENCE(A1,1,10)</f><v>10</v></c><c r="C1"><f>SUM(B1#)</f></c><c r="D1"><f>IFERROR(B1,77)</f></c></row>
<row r="2"><c r="B2"><v>99</v></c></row>
</sheetData></worksheet>"#
        );
        let mut arrays = Arrays::default();
        let sheet = read_formulas_with_groups(
            "Data",
            &xml,
            BTreeMap::from([((1, 1), Data::Int(2)), ((2, 2), Data::Int(99))]),
            &mut arrays,
            0,
            &BTreeSet::from([1]),
            None,
        )
        .unwrap();
        arrays.original = arrays.members.clone();
        let mut calc = Calculation::from_sheets(vec![sheet]);
        calc.dynamic = arrays;
        let evaluate = |calc: &mut Calculation| {
            calc.preview(
                "Data",
                &["B1".into(), "B2".into(), "C1".into(), "D1".into()],
            )
            .unwrap()
            .into_iter()
            .map(|result| result.calculated)
            .collect::<Vec<_>>()
        };
        assert_eq!(
            evaluate(&mut calc),
            [
                Value::Error(CalculationError::Spill),
                Value::Number(99.0),
                Value::Error(CalculationError::Spill),
                Value::Number(77.0),
            ]
        );
        calc.edit(&NumericEdit {
            sheet: "Data".into(),
            cell: "A1".into(),
            number: 1.0,
        })
        .unwrap();
        assert_eq!(
            evaluate(&mut calc),
            [10.0, 99.0, 10.0, 10.0].map(Value::Number)
        );
    }

    #[test]
    fn resizing_spills_refreshes_old_and_new_members_and_hash_references() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
<row r="1"><c r="B1" cm="1"><f t="array" ref="B1:B2">_xlfn.SEQUENCE(A1,1,10)</f><v>10</v></c><c r="C1"><f>B3+1</f></c><c r="D1"><f>SUM(B1#)</f></c></row>
<row r="2"><c r="B2"><v>99</v></c></row>
</sheetData></worksheet>"#
        );
        let mut arrays = Arrays::default();
        let sheet = read_formulas_with_groups(
            "Data",
            &xml,
            BTreeMap::from([((1, 1), Data::Int(1)), ((2, 2), Data::Int(99))]),
            &mut arrays,
            0,
            &BTreeSet::from([1]),
            None,
        )
        .unwrap();
        arrays.verify_sheet(0, &sheet).unwrap();
        arrays.original = arrays.members.clone();
        let mut calc = Calculation::from_sheets(vec![sheet]);
        calc.dynamic = arrays;
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Data", &["C1".into(), "D1".into(), "B2".into()])
                .unwrap()
                .into_iter()
                .map(|item| item.calculated)
                .collect::<Vec<_>>()
        };
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(1.0), Value::Number(10.0), Value::Blank]
        );
        calc.edit(&NumericEdit {
            sheet: "Data".into(),
            cell: "A1".into(),
            number: 3.0,
        })
        .unwrap();
        assert_eq!(
            evaluate(&mut calc),
            [
                Value::Number(13.0),
                Value::Number(33.0),
                Value::Number(11.0)
            ]
        );
    }

    #[test]
    fn existing_dynamic_members_recalculate_and_invalidate_their_consumers() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
<row r="1"><c r="B1" cm="1"><f t="array" ref="B1:B2">_xlfn.SEQUENCE(2,1,A1)</f><v>98</v></c><c r="C1"><f>B2*10</f></c></row>
<row r="2"><c r="B2"><v>99</v></c></row>
</sheetData></worksheet>"#
        );
        let mut arrays = Arrays::default();
        let sheet = read_formulas_with_groups(
            "Data",
            &xml,
            BTreeMap::from([((1, 1), Data::Int(2)), ((2, 2), Data::Int(99))]),
            &mut arrays,
            0,
            &BTreeSet::from([1]),
            None,
        )
        .unwrap();
        arrays.verify_sheet(0, &sheet).unwrap();
        arrays.original = arrays.members.clone();
        let mut calc = Calculation::from_sheets(vec![sheet]);
        calc.dynamic = arrays;
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Data", &["C1".into(), "B2".into()])
                .unwrap()
                .into_iter()
                .map(|item| item.calculated)
                .collect::<Vec<_>>()
        };
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
        };
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(30.0), Value::Number(3.0)]
        );
        assert!(edit(&mut calc, "B2", 7.0).is_err());
        assert_eq!(
            edit(&mut calc, "A1", 5.0).unwrap(),
            [("Data".into(), "B1".into()), ("Data".into(), "C1".into())]
        );
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(60.0), Value::Number(6.0)]
        );
    }
}
