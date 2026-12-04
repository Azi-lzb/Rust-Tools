use super::{
    as_number, formula_text, numeric_result, syntax, Aggregate, AggregateState, Calculation,
    CalculationError, CellCoord, CellOrder, Expr, Formula, Operand, ReadKind, Value, MAIN_NS,
};
use anyhow::Result;
use roxmltree::Node;
use std::sync::Arc;

impl CellOrder {
    pub(super) fn read_hidden_rows(&mut self, sheet: usize, data: Node<'_, '_>) {
        let rows = data
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "row")));
        let mut previous = 0_u32;
        for row in rows {
            let index = row
                .attribute("r")
                .and_then(|index| index.parse::<u32>().ok())
                .or_else(|| {
                    let first = row
                        .children()
                        .find(|node| node.has_tag_name((MAIN_NS, "c")))?;
                    CellCoord::parse(first.attribute("r")?)
                        .ok()
                        .map(|cell| cell.row)
                })
                .unwrap_or_else(|| previous.saturating_add(1));
            if matches!(row.attribute("hidden"), Some("1" | "true")) {
                Arc::make_mut(&mut self.hidden_rows).insert((sheet, index));
            }
            previous = index;
        }
    }
}

impl Formula {
    fn contains_subtotal(&self) -> bool {
        *self.contains_subtotal.get_or_init(|| {
            formula_text(&self.text).is_ok_and(|text| {
                text.as_bytes()
                    .windows(8)
                    .any(|word| word.eq_ignore_ascii_case(b"SUBTOTAL"))
                    && syntax::parse(&text, self.offset).is_ok_and(|expr| contains_subtotal(&expr))
            })
        })
    }
}

fn contains_subtotal(expr: &Expr) -> bool {
    match expr {
        Expr::Call(name, args) => name == "SUBTOTAL" || args.iter().any(contains_subtotal),
        Expr::Union(areas) => areas.iter().any(contains_subtotal),
        Expr::Unary(_, operand) => contains_subtotal(operand),
        Expr::ThreeDimensionalReference { area, .. } => contains_subtotal(area),
        Expr::Binary(_, left, right)
        | Expr::Range(left, right)
        | Expr::Intersection(left, right) => contains_subtotal(left) || contains_subtotal(right),
        _ => false,
    }
}

impl Calculation {
    pub(super) fn subtotal(&mut self, sheet: usize, args: &[Expr], depth: usize) -> Result<Value> {
        let [code, references @ ..] = args else {
            return Ok(Value::Error(CalculationError::Value));
        };
        if references.is_empty() {
            return Ok(Value::Error(CalculationError::Value));
        }
        let selector = match code {
            Expr::ArrayConstant(rows) => rows[0][0].clone(),
            _ => self.eval(sheet, code, depth)?,
        };
        let code = match as_number(selector) {
            Ok(code) => code.trunc() as i32,
            Err(error) => return Ok(Value::Error(error)),
        };
        let ignore_hidden = (101..=111).contains(&code);
        let Some(mut reducer) = Reducer::new(if ignore_hidden { code - 100 } else { code }) else {
            return Ok(Value::Error(CalculationError::Value));
        };
        for reference in references {
            if matches!(
                reference,
                Expr::ArrayConstant(_) | Expr::ThreeDimensionalReference { .. } | Expr::Union(_)
            ) {
                return Ok(Value::Error(CalculationError::Value));
            }
            let area = match self.operand(sheet, reference, depth)? {
                Operand::Reference(area) => area,
                Operand::Scalar(Value::Error(error)) => return Ok(Value::Error(error)),
                Operand::Scalar(_) => return Ok(Value::Error(CalculationError::Value)),
            };
            let occupied = self.sparse_cells(area)?;
            self.record_area_read(area, ReadKind::Aggregate);
            for address @ (target_sheet, position) in area.cells_with(occupied) {
                if ignore_hidden
                    && self
                        .cell_order
                        .hidden_rows
                        .contains(&(target_sheet, position.0))
                {
                    self.visit(depth)?;
                    continue;
                }
                if self.sheets[target_sheet]
                    .formulas
                    .get(&position)
                    .is_some_and(Formula::contains_subtotal)
                {
                    self.visit(depth)?;
                    continue;
                }
                if let Err(error) = reducer.record(self.cell(address, depth)?) {
                    return Ok(Value::Error(error));
                }
            }
        }
        Ok(reducer.finish())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::independent_calc::{data_table, dynamic, read_formulas_with_groups, NumericEdit};
    use calamine::Data;
    use std::collections::{BTreeMap, BTreeSet};

    #[test]
    fn subtotal_distinguishes_hidden_rows_and_formula_identity_after_edits() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
                <row r="1"><c r="A1"><v>2</v></c>
                <c r="B1"><f>SUBTOTAL({{9,109}},A1:A6)</f></c></row>
                <row r="2" hidden="true"><c r="A2"><v>3</v></c>
                <c r="B2"><f>SUBTOTAL(109,A1:A6)</f></c></row>
                <row r="3"><c r="A3"><f>SUBTOTAL(9,A1:A2)</f></c>
                <c r="B3"><f>SUBTOTAL(3,A1:A6)</f></c></row>
                <row r="4"><c r="A4"><f>IF(FALSE,SUBTOTAL(9,A1:A2),30)</f></c>
                <c r="B4"><f>SUBTOTAL(9,B4,A1)</f></c></row>
                <row r="5"><c r="A5"><f>A3</f></c></row>
                <row r="6"><c r="A6"><f>"SUBTOTAL(9,A1)"</f></c></row>
                </sheetData></worksheet>"#
        );
        let mut order = CellOrder::default();
        let data = read_formulas_with_groups(
            "Data",
            &xml,
            BTreeMap::from([((1, 1), Data::Int(2)), ((2, 1), Data::Int(3))]),
            &mut dynamic::Arrays::default(),
            0,
            &BTreeSet::new(),
            Some((&mut order, &mut data_table::Tables::default())),
        )
        .unwrap();
        let mut calc = Calculation::from_sheets(vec![data]);
        calc.cell_order = order;
        let positions = ["B1", "B2", "B3", "B4"].map(str::to_owned);
        let results = |calc: &mut Calculation| {
            calc.preview("Data", &positions)
                .unwrap()
                .into_iter()
                .map(|position| position.calculated)
                .collect::<Vec<_>>()
        };
        assert_eq!(results(&mut calc), [10.0, 7.0, 4.0, 2.0].map(Value::Number));
        calc.edit(&NumericEdit {
            sheet: "Data".into(),
            cell: "A2".into(),
            number: 8.0,
        })
        .unwrap();
        assert_eq!(
            results(&mut calc),
            [20.0, 12.0, 4.0, 2.0].map(Value::Number)
        );
    }
}

enum Reducer {
    Basic(Aggregate, AggregateState),
    Mean {
        mean: f64,
        count: usize,
    },
    Product(Option<f64>),
    Deviation {
        sample: bool,
        total: f64,
        values: Vec<f64>,
    },
    Variance {
        sample: bool,
        total: f64,
        squares: f64,
        count: usize,
    },
}

impl Reducer {
    fn new(code: i32) -> Option<Self> {
        let kind = match code {
            1 => {
                return Some(Self::Mean {
                    mean: 0.0,
                    count: 0,
                })
            }
            2 => Aggregate::Count,
            3 => Aggregate::CountA,
            4 => Aggregate::Max,
            5 => Aggregate::Min,
            6 => return Some(Self::Product(None)),
            7 | 8 => {
                return Some(Self::Deviation {
                    sample: code == 7,
                    total: 0.0,
                    values: Vec::new(),
                })
            }
            9 => Aggregate::Sum,
            10 | 11 => {
                return Some(Self::Variance {
                    sample: code == 10,
                    total: 0.0,
                    squares: 0.0,
                    count: 0,
                })
            }
            _ => return None,
        };
        Some(Self::Basic(kind, AggregateState::default()))
    }

    fn record(&mut self, value: Value) -> Result<(), CalculationError> {
        if let Self::Basic(kind, state) = self {
            return state.record(*kind, value, true);
        }
        let number = match value {
            Value::Number(number) => number,
            Value::Error(error) => return Err(error),
            _ => return Ok(()),
        };
        match self {
            Self::Mean { mean, count } => {
                *count += 1;
                *mean += (number - *mean) / *count as f64;
            }
            Self::Product(product) => *product = Some(product.unwrap_or(1.0) * number),
            Self::Deviation { total, values, .. } => {
                *total += number;
                values.push(number);
            }
            Self::Variance {
                total,
                squares,
                count,
                ..
            } => {
                *count += 1;
                *total += number;
                *squares += number * number;
            }
            Self::Basic(..) => unreachable!(),
        }
        Ok(())
    }

    fn finish(self) -> Value {
        // The reference uses centered deviations for STDEV but raw moments
        // for VAR. Computing either as the square of the other changes results.
        let value = match self {
            Self::Basic(kind, state) => return state.finish(kind),
            Self::Mean { mean, count } if count != 0 => mean,
            Self::Product(product) => product.unwrap_or(0.0),
            Self::Deviation {
                sample,
                total,
                values,
            } if values.len() > usize::from(sample) => {
                let center = total / values.len() as f64;
                let squares = values.iter().fold(0.0, |sum, value| {
                    let offset = value - center;
                    sum + offset * offset
                });
                (squares / (values.len() - usize::from(sample)) as f64).sqrt()
            }
            Self::Variance {
                sample,
                total,
                squares,
                count,
            } if count > usize::from(sample) => {
                if sample {
                    (squares - total * total / count as f64) / (count - 1) as f64
                } else {
                    let center = total / count as f64;
                    squares / count as f64 - center * center
                }
            }
            _ => return Value::Error(CalculationError::Div0),
        };
        numeric_result(value)
    }
}
