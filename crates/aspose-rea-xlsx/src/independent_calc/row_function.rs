use super::{
    as_logical, as_number, refs::Operand, syntax, Calculation, CalculationError, Expr, Value,
    WorksheetAxis,
};
use anyhow::{Context, Result};

impl Calculation {
    pub(super) fn coordinate_function(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
        axis: WorksheetAxis,
    ) -> Result<Value> {
        Ok(match self.coordinate_span(sheet, args, depth, axis)? {
            Ok((first, _)) => Value::Number(f64::from(first)),
            Err(error) => Value::Error(error),
        })
    }

    pub(super) fn row_span(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Result<(u32, u32), CalculationError>> {
        self.coordinate_span(sheet, args, depth, WorksheetAxis::Rows)
    }

    pub(super) fn rows_columns_function(
        &mut self,
        sheet: usize,
        name: &str,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let [argument] = args else {
            return Ok(Value::Error(CalculationError::Value));
        };
        let (rows, columns) = match argument {
            Expr::ArrayConstant(rows) => (rows.len(), rows[0].len()),
            _ => match self.row_operand(sheet, argument, depth)? {
                Operand::Reference(area) => (area.height() as usize, area.width() as usize),
                Operand::Scalar(Value::Error(error)) => return Ok(Value::Error(error)),
                Operand::Scalar(_) => (1, 1),
            },
        };
        Ok(Value::Number(if name == "ROWS" { rows } else { columns } as f64))
    }

    fn coordinate_span(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
        axis: WorksheetAxis,
    ) -> Result<Result<(u32, u32), CalculationError>> {
        Ok(match args {
            [] => {
                let frame = self
                    .reads
                    .last()
                    .context("ROW or COLUMN requires a formula address")?;
                let (_, (row, col)) = frame.address;
                let coordinate = match axis {
                    WorksheetAxis::Rows => row,
                    WorksheetAxis::Columns => col,
                };
                Ok((coordinate, coordinate))
            }
            [reference] => match self.row_operand(sheet, reference, depth)? {
                Operand::Reference(area) => {
                    let (_, (row, col)) =
                        area.cells().next().context("empty coordinate reference")?;
                    let (first, count) = match axis {
                        WorksheetAxis::Rows => (row, area.height()),
                        WorksheetAxis::Columns => (col, area.width()),
                    };
                    Ok((first, first + count as u32 - 1))
                }
                Operand::Scalar(Value::Error(error)) => Err(error),
                Operand::Scalar(_) => Err(CalculationError::Ref),
            },
            _ => Err(CalculationError::Value),
        })
    }

    fn row_operand(&mut self, sheet: usize, expr: &Expr, depth: usize) -> Result<Operand> {
        self.visit(depth)?;
        let next = depth + 1;
        Ok(match expr {
            Expr::ThreeDimensionalReference {
                first_sheet,
                last_sheet,
                area,
            } => match (self.sheet_index(first_sheet), self.sheet_index(last_sheet)) {
                (Ok(first), Ok(_)) => self.row_operand(first, area, next)?,
                _ => row_error(CalculationError::Ref),
            },
            Expr::ArrayConstant(_)
            | Expr::Union(_)
            | Expr::ReferenceOutsideGrid
            | Expr::OmittedArgument => row_error(CalculationError::Ref),
            Expr::Call(name, args) if name == "IF" => match args.as_slice() {
                [test, yes] | [test, yes, _] => {
                    match self.select_if_branch(sheet, test, yes, args.get(2), next)? {
                        Ok(Some(selected)) => self.row_operand(sheet, selected, next)?,
                        Ok(None) => row_error(CalculationError::Ref),
                        Err(error) => row_error(error),
                    }
                }
                _ => row_error(CalculationError::Value),
            },
            Expr::Call(name, args) if name == "CHOOSE" && args.len() >= 2 => {
                match as_number(self.eval(sheet, &args[0], next)?) {
                    Ok(index) if index.trunc() >= 1.0 && index.trunc() < args.len() as f64 => {
                        self.row_operand(sheet, &args[index as usize], next)?
                    }
                    Ok(_) => row_error(CalculationError::Value),
                    Err(error) => row_error(error),
                }
            }
            Expr::Call(name, args) if name == "INDIRECT" => {
                self.indirect_operand(sheet, args, next)?
            }
            Expr::Call(name, args) if name == "INDEX" => {
                if let [Expr::ArrayConstant(rows), row, column] = args.as_slice() {
                    self.row_index_array_operand(sheet, rows, row, column, next)?
                } else {
                    self.operand(sheet, expr, next)?
                }
            }
            _ => self.operand(sheet, expr, next)?,
        })
    }

    pub(super) fn indirect_operand(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Operand> {
        if let Some(frame) = self.reads.last_mut() {
            frame.volatile_dependency = true;
        }
        let [address, rest @ ..] = args else {
            return Ok(row_error(CalculationError::Value));
        };
        let text = match self.eval(sheet, address, depth)? {
            Value::Text(text) => text,
            Value::Utf16Text(units) => match String::from_utf16(&units) {
                Ok(text) => text,
                Err(_) => return Ok(row_error(CalculationError::Ref)),
            },
            Value::Error(error) => return Ok(row_error(error)),
            _ => return Ok(row_error(CalculationError::Ref)),
        };
        match rest {
            [] | [Expr::OmittedArgument] => {}
            [style] => match as_logical(self.eval(sheet, style, depth)?) {
                Ok(true) => {}
                Ok(false) => anyhow::bail!("unsupported function or arguments INDIRECT with R1C1 reference"),
                Err(error) => return Ok(row_error(error)),
            },
            _ => return Ok(row_error(CalculationError::Value)),
        }
        let text = text.trim();
        let Ok(reference) = syntax::parse(text, (0, 0)) else {
            return Ok(row_error(CalculationError::Ref));
        };
        if text.starts_with('=') || !self.is_indirect_reference(&reference) {
            return Ok(row_error(CalculationError::Ref));
        }
        Ok(match self.operand(sheet, &reference, depth)? {
            Operand::Scalar(Value::Error(CalculationError::Name)) => {
                row_error(CalculationError::Ref)
            }
            value => value,
        })
    }

    fn is_indirect_reference(&self, expr: &Expr) -> bool {
        match expr {
            Expr::Reference(reference) => reference
                .sheet
                .as_deref()
                .is_none_or(|name| self.sheet_index(name).is_ok()),
            Expr::Name { sheet, .. } => sheet
                .as_deref()
                .is_none_or(|name| self.sheet_index(name).is_ok()),
            Expr::StructuredReference(_) => true,
            Expr::Range(first, last) => {
                self.is_indirect_reference(first) && self.is_indirect_reference(last)
            }
            _ => false,
        }
    }

    fn row_index_array_operand(
        &mut self,
        sheet: usize,
        rows: &[Vec<Value>],
        row: &Expr,
        column: &Expr,
        depth: usize,
    ) -> Result<Operand> {
        let mut indices = [0; 2];
        for (index, expr) in indices.iter_mut().zip([row, column]) {
            if !matches!(expr, Expr::OmittedArgument) {
                *index = match as_number(self.eval(sheet, expr, depth)?) {
                    Ok(number) => number as i64,
                    Err(error) => return Ok(row_error(error)),
                };
            }
        }
        Ok(match indices {
            [row, col] if row < 0 || col < 0 => row_error(CalculationError::Value),
            [row, col] if row > 0 && col > 0 => rows
                .get(row as usize - 1)
                .and_then(|cells| cells.get(col as usize - 1))
                .cloned()
                .map(Operand::Scalar)
                .unwrap_or_else(|| row_error(CalculationError::Ref)),
            _ => row_error(CalculationError::Ref),
        })
    }
}

fn row_error(error: CalculationError) -> Operand {
    Operand::Scalar(Value::Error(error))
}
