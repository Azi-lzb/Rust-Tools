use super::{
    as_logical, refs::Area, Address, Calculation, CalculationError, Expr, Value, MAX_VISITS,
};
use crate::{parse_cell_range, CellCoord, WorksheetAxis};
use anyhow::{ensure, Context, Result};
use roxmltree::Node;
use std::collections::{BTreeMap, BTreeSet};

type Shape = (usize, usize);

#[derive(Clone, Copy)]
pub(super) struct Member {
    pub(super) anchor: Address,
    pub(super) shadow: bool,
}

#[derive(Default)]
pub(super) struct FixedArrays {
    pub(super) anchors: BTreeSet<Address>,
    pub(super) members: BTreeMap<Address, Member>,
    results: BTreeMap<Address, Values>,
}

impl FixedArrays {
    pub(super) fn record(
        &mut self,
        sheet: usize,
        formula: Node<'_, '_>,
        at: CellCoord,
    ) -> Result<()> {
        let (first, last) = parse_cell_range(
            formula
                .attribute("ref")
                .context("fixed array formula has no range")?,
        )?;
        let shape = (
            (last.row - first.row + 1) as usize,
            (last.col - first.col + 1) as usize,
        );
        let size = checked_size(shape)?;
        let last_row = at.row + shape.0 as u32 - 1;
        let last_col = at.col + shape.1 as u32 - 1;
        ensure!(
            last_row <= WorksheetAxis::Rows.limit() && last_col <= WorksheetAxis::Columns.limit(),
            "fixed array output from {} exceeds the worksheet grid",
            at.reference(),
        );
        let anchor = (sheet, (at.row, at.col));
        let projection = Area::single(anchor)
            .span(Area::single((sheet, (last_row, last_col))))
            .expect("fixed output is on its owner's worksheet");
        let declared_origin = (sheet, (first.row, first.col));
        let declared_end = (sheet, (last.row, last.col));
        let declaration = Area::single(declared_origin)
            .span(Area::single(declared_end))
            .expect("fixed declaration is on its owner's worksheet");
        ensure!(
            declared_origin == anchor || !projection.intersects(declaration),
            "fixed array declaration partially overlaps the output at {}",
            at.reference()
        );
        // When a logical row moves the formula cell, a distinct declared range
        // can also expose the same formula with #N/A values at its old addresses.
        let relocated = declared_origin != anchor;
        let members = || {
            projection
                .cells()
                .map(move |address| {
                    (
                        address,
                        Member {
                            anchor,
                            shadow: false,
                        },
                    )
                })
                .chain(
                    relocated
                        .then_some(declaration)
                        .into_iter()
                        .flat_map(Area::cells)
                        .map(move |address| {
                            (
                                address,
                                Member {
                                    anchor,
                                    shadow: true,
                                },
                            )
                        }),
                )
        };
        ensure!(
            self.members.len() + size * if relocated { 2 } else { 1 } <= MAX_VISITS,
            "fixed array extent exceeds calculation budget",
        );
        ensure!(
            members().all(|(address, _)| !self.members.contains_key(&address)),
            "overlapping fixed array at {}",
            at.reference(),
        );
        self.anchors.insert(anchor);
        self.members.extend(members());
        Ok(())
    }

    pub(super) fn for_scenario(&self) -> Self {
        Self {
            anchors: self.anchors.clone(),
            members: self.members.clone(),
            results: BTreeMap::new(),
        }
    }

    pub(super) fn result(&self, address: Address) -> Result<Value> {
        let member = self
            .members
            .get(&address)
            .context("fixed array member is missing")?;
        if member.shadow {
            return Ok(Value::Error(CalculationError::NA));
        }
        let values = self
            .results
            .get(&member.anchor)
            .context("fixed array result is missing")?;
        let (_, (base_row, base_col)) = member.anchor;
        let (_, (row, col)) = address;
        Ok(cache_value(
            values.at((row - base_row) as usize, (col - base_col) as usize),
        ))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn partially_relocated_fixed_array_is_rejected_without_registering_members() {
        let xml = roxmltree::Document::parse(r#"<f t="array" ref="C3:C5">ROW(C3:C5)</f>"#).unwrap();
        let mut arrays = FixedArrays::default();
        let error = arrays
            .record(0, xml.root_element(), CellCoord { row: 2, col: 3 })
            .unwrap_err();
        assert!(error.to_string().contains("partially overlaps"));
        assert!(arrays.anchors.is_empty());
        assert!(arrays.members.is_empty());
    }
}

fn checked_size((rows, cols): Shape) -> Result<usize> {
    rows.checked_mul(cols)
        .filter(|&size| size > 0 && size <= MAX_VISITS)
        .context("fixed array extent exceeds calculation budget")
}

fn projected_index((height, width): Shape, row: usize, col: usize) -> Option<usize> {
    let row = if height == 1 { 0 } else { row };
    let col = if width == 1 { 0 } else { col };
    (row < height && col < width).then_some(row * width + col)
}

struct Values {
    shape: Shape,
    cells: Vec<Value>,
}

impl Values {
    fn scalar(value: Value) -> Self {
        Self {
            shape: (1, 1),
            cells: vec![value],
        }
    }

    fn at(&self, row: usize, col: usize) -> Value {
        projected_index(self.shape, row, col)
            .map(|index| self.cells[index].clone())
            .unwrap_or(Value::Error(CalculationError::NA))
    }
}

fn cache_value(value: Value) -> Value {
    match value {
        Value::Blank => Value::Number(0.0),
        other => other,
    }
}

impl Calculation {
    pub(super) fn evaluate_legacy_array(
        &mut self,
        anchor: Address,
        expr: &Expr,
        depth: usize,
    ) -> Result<Value> {
        let source = self.legacy_values(anchor.0, expr, depth)?;
        let head = cache_value(source.at(0, 0));
        self.dynamic.legacy.results.insert(anchor, source);
        Ok(head)
    }

    fn legacy_values(&mut self, sheet: usize, expr: &Expr, depth: usize) -> Result<Values> {
        if let Expr::Call(name, args) = expr {
            match name.as_str() {
                "ROW" => {
                    self.visit(depth)?;
                    let (first, last) = match self.row_span(sheet, args, depth + 1)? {
                        Ok(span) => span,
                        Err(error) => return Ok(Values::scalar(Value::Error(error))),
                    };
                    let shape = ((last - first + 1) as usize, 1);
                    let mut cells = Vec::with_capacity(checked_size(shape)?);
                    for row in first..=last {
                        self.visit(depth)?;
                        cells.push(Value::Number(f64::from(row)));
                    }
                    return Ok(Values { shape, cells });
                }
                "IF" => {
                    self.visit(depth)?;
                    return self.legacy_if(sheet, args, depth + 1);
                }
                _ => {}
            }
        }
        if matches!(expr, Expr::OmittedArgument) {
            return Ok(Values::scalar(Value::Number(0.0)));
        }
        let (shape, cells) = self.dynamic_values(sheet, expr, depth)?;
        ensure!(
            cells.len() == checked_size(shape)?,
            "invalid fixed array result shape"
        );
        Ok(Values { shape, cells })
    }

    fn legacy_if(&mut self, sheet: usize, args: &[Expr], depth: usize) -> Result<Values> {
        let [test, yes, otherwise @ ..] = args else {
            return Ok(Values::scalar(Value::Error(CalculationError::Value)));
        };
        if otherwise.len() > 1 {
            return Ok(Values::scalar(Value::Error(CalculationError::Value)));
        }
        let Values {
            shape: condition_shape,
            cells,
        } = self.legacy_values(sheet, test, depth)?;
        let conditions: Vec<_> = cells.into_iter().map(as_logical).collect();
        let yes = conditions
            .iter()
            .any(|value| matches!(value, Ok(true)))
            .then(|| self.legacy_values(sheet, yes, depth))
            .transpose()?;
        let no = if conditions.iter().any(|value| matches!(value, Ok(false))) {
            Some(match otherwise.first() {
                Some(no) => self.legacy_values(sheet, no, depth)?,
                None => Values::scalar(Value::Boolean(false)),
            })
        } else {
            None
        };
        let shape = yes
            .iter()
            .chain(no.iter())
            .fold(condition_shape, |(rows, cols), branch| {
                (rows.max(branch.shape.0), cols.max(branch.shape.1))
            });
        let mut cells = Vec::with_capacity(checked_size(shape)?);
        for row in 0..shape.0 {
            for col in 0..shape.1 {
                self.visit(depth)?;
                let condition =
                    projected_index(condition_shape, row, col).map(|index| &conditions[index]);
                let value = match condition {
                    Some(Ok(true)) => yes.as_ref().expect("true branch is used").at(row, col),
                    Some(Ok(false)) => no.as_ref().expect("false branch is used").at(row, col),
                    Some(Err(error)) => Value::Error(error.clone()),
                    None => Value::Error(CalculationError::NA),
                };
                cells.push(value);
            }
        }
        Ok(Values { shape, cells })
    }
}
