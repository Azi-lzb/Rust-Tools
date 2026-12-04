use super::{
    as_logical, as_number, text, Calculation, CalculationError, CellCoord, Expr, Operand, Value,
    WorksheetAxis,
};
use anyhow::{ensure, Context, Result};

impl Calculation {
    pub(super) fn address_function(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        if !(2..=5).contains(&args.len()) {
            return Ok(Value::Error(CalculationError::Value));
        }
        let mut parameters = [0, 0, 1];
        for (parameter, expression) in parameters.iter_mut().zip(args) {
            if !matches!(expression, Expr::OmittedArgument) {
                *parameter = match as_number(self.eval(sheet, expression, depth)?) {
                    Ok(value) => value.trunc() as i64,
                    Err(error) => return Ok(Value::Error(error)),
                };
            }
        }
        let [row, col, absolute] = parameters;
        if !(1..=i64::from(WorksheetAxis::Rows.limit())).contains(&row)
            || !(1..=i64::from(WorksheetAxis::Columns.limit())).contains(&col)
            || !(1..=4).contains(&absolute)
        {
            return Ok(Value::Error(CalculationError::Value));
        }
        let a1 = match args.get(3) {
            None | Some(Expr::OmittedArgument) => true,
            Some(expression) => match as_logical(self.eval(sheet, expression, depth)?) {
                Ok(value) => value,
                Err(error) => return Ok(Value::Error(error)),
            },
        };
        let absolute_row = absolute <= 2;
        let absolute_col = absolute == 1 || absolute == 3;
        let mut address = if a1 {
            a1_address(row as u32, col as u32, absolute_row, absolute_col)
        } else {
            let coordinate = |value: i64, absolute| {
                if absolute {
                    value.to_string()
                } else {
                    format!("[{value}]")
                }
            };
            format!(
                "R{}C{}",
                coordinate(row, absolute_row),
                coordinate(col, absolute_col)
            )
        };
        if let Some(sheet_name) = args.get(4).filter(|arg| !matches!(arg, Expr::OmittedArgument)) {
            let units = match text::units(self.eval(sheet, sheet_name, depth)?) {
                Ok(units) => units,
                Err(error) => return Ok(Value::Error(error)),
            };
            let name = match String::from_utf16(&units) {
                Ok(name) => name,
                Err(_) => return Ok(Value::Error(CalculationError::Value)),
            };
            address = format!("{}!{address}", address_qualifier(&name));
        }
        Ok(Value::Text(address))
    }

    pub(super) fn cell_information(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let [info, reference] = args else {
            anyhow::bail!("unsupported function or arguments CELL without an explicit reference");
        };
        let kind = self.eval(sheet, info, depth)?;
        if let Value::Error(error) = kind {
            return Ok(Value::Error(error));
        }
        ensure!(
            matches!(&kind, Value::Text(text) if text.eq_ignore_ascii_case("address")),
            "unsupported function or arguments CELL information type"
        );

        let area = match self.operand(sheet, reference, depth)? {
            Operand::Reference(area) => area,
            Operand::Scalar(Value::Error(error)) => return Ok(Value::Error(error)),
            Operand::Scalar(_) => return Ok(Value::Error(CalculationError::Value)),
        };
        // Excel prefixes cross-sheet CELL results with the workbook identity.
        ensure!(area.sheet == sheet, "unsupported function or arguments CELL cross-sheet address");
        let (_, (row, col)) = area.cells().next().context("empty CELL reference")?;
        Ok(Value::Text(a1_address(row, col, true, true)))
    }
}

fn a1_address(row: u32, col: u32, absolute_row: bool, absolute_col: bool) -> String {
    let row_prefix = if absolute_row { "$" } else { "" };
    let col_prefix = if absolute_col { "$" } else { "" };
    format!("{col_prefix}{}{row_prefix}{row}", CellCoord::column_name(col))
}

fn address_qualifier(name: &str) -> String {
    let upper = name.to_ascii_uppercase();
    let r1c1 = upper.strip_prefix('R').and_then(|text| text.split_once('C')).is_some_and(
        |(row, col)| row.bytes().all(|byte| byte.is_ascii_digit()) && col.bytes().all(|byte| byte.is_ascii_digit()),
    );
    let bare_sheet = |name: &str| {
        !name.starts_with(|ch: char| ch.is_ascii_digit())
            && name.chars().all(|ch| ch.is_alphanumeric() || matches!(ch, '_' | '.'))
    };
    let simple_book = name.strip_prefix('[').and_then(|name| name.split_once(']')).is_some_and(
        |(workbook, sheet)| !workbook.is_empty()
            && workbook.chars().all(|ch| ch.is_alphanumeric() || matches!(ch, '_' | '.'))
            && bare_sheet(sheet),
    );
    if simple_book || (bare_sheet(name) && !r1c1
        && !matches!(upper.as_str(), "TRUE" | "FALSE")
        && CellCoord::parse(name).is_err())
    {
        name.to_owned()
    } else {
        crate::quoted_sheet_name(name)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::independent_calc::{Data, Formula, NumericEdit, Sheet};
    use std::collections::BTreeMap;

    #[test]
    fn address_and_cell_match_explicit_excel_reference_examples() {
        let cases = [
            ("ADDRESS(2,3)", Value::Text("$C$2".into())),
            ("ADDRESS(2.8,3.9,2.7)", Value::Text("C$2".into())),
            ("ADDRESS(2,3,3,FALSE)", Value::Text("R[2]C3".into())),
            ("ADDRESS(2,3,4)", Value::Text("C2".into())),
            ("ADDRESS(2,3,,FALSE)", Value::Text("R2C3".into())),
            (
                r#"ADDRESS(2,3,1,FALSE,"EXCEL SHEET")"#,
                Value::Text("'EXCEL SHEET'!R2C3".into()),
            ),
            ("ADDRESS(2,3,0)", Value::Error(CalculationError::Value)),
            ("ADDRESS(1048577,3)", Value::Error(CalculationError::Value)),
            ("COLUMN()", Value::Number(1.0)),
            ("COLUMN(E5:F6)", Value::Number(5.0)),
            (r#"CELL("address",C5:D7)"#, Value::Text("$C$5".into())),
            (r#"CELL("address",5)"#, Value::Error(CalculationError::Value)),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Results".into(),
            values: BTreeMap::new(),
            formulas: cases
                .iter()
                .enumerate()
                .map(|(row, (text, _))| ((row as u32 + 1, 1), Formula::ordinary((*text).into())))
                .collect(),
            excluded: Vec::new(),
        }]);
        for (row, (text, expected)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (row as u32 + 1, 1)), 0).unwrap(),
                expected,
                "{text}"
            );
        }
    }

    #[test]
    fn indirect_retargets_after_editing_the_address_input() {
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Results".into(),
            values: BTreeMap::from([
                ((1, 2), Data::Int(10)),
                ((2, 2), Data::Int(20)),
                ((1, 3), Data::Int(1)),
            ]),
            formulas: BTreeMap::from([((1, 1), Formula::ordinary(r#"INDIRECT("B"&C1)"#.into()))]),
            excluded: Vec::new(),
        }]);
        assert_eq!(calculation.cell((0, (1, 1)), 0).unwrap(), Value::Number(10.0));
        calculation
            .edit(&NumericEdit {
                sheet: "Results".into(),
                cell: "C1".into(),
                number: 2.0,
            })
            .unwrap();
        assert_eq!(calculation.cell((0, (1, 1)), 0).unwrap(), Value::Number(20.0));
    }
}
