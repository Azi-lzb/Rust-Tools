use super::{array_binary, ProductValues};
use crate::independent_calc::{
    as_number, decimal, numeric_result, unary, Binary, Calculation, CalculationError, Unary, Value,
};
use anyhow::Result;
use std::collections::BTreeSet;

#[derive(Clone, Copy)]
pub(super) enum UnaryMap {
    Operator(Unary),
    Abs,
    Int,
}

impl UnaryMap {
    pub(super) fn apply(self, value: Value) -> Value {
        match self {
            Self::Operator(op) => unary(op, value),
            Self::Abs | Self::Int => match as_number(value) {
                Ok(number) if matches!(self, Self::Abs) => numeric_result(number.abs()),
                Ok(number) => numeric_result(number.floor()),
                Err(error) => Value::Error(error),
            },
        }
    }
}

#[derive(Clone, Copy)]
pub(super) enum BinaryMap {
    Operator(Binary),
    Round(decimal::Rounding),
}

impl BinaryMap {
    pub(super) fn apply(self, left: Value, right: Value) -> Result<Value> {
        match self {
            Self::Operator(op) => array_binary(op, left, right),
            Self::Round(mode) => {
                let result = as_number(left).and_then(|value| {
                    as_number(right).map(|places| decimal::round(value, places, mode))
                });
                Ok(result.unwrap_or_else(Value::Error))
            }
        }
    }
}

// A computed array may be asked for columns beyond its original width by a
// later square projection. Keep the row-dependent calculation for that region.
pub(in crate::independent_calc::refs) struct Column {
    height: usize,
    expression: ColumnExpression,
}

enum ColumnExpression {
    Constant(Value),
    Vector(Box<ProductValues>),
    Unary(UnaryMap, Box<Column>),
    Binary(BinaryMap, Box<[Column; 2]>),
    Bounded(Box<Column>),
}

impl Column {
    pub(super) fn constant(height: usize, value: Value) -> Self {
        Self {
            height,
            expression: ColumnExpression::Constant(value),
        }
    }

    pub(super) fn vector(values: ProductValues) -> Self {
        Self {
            height: values.shape().0,
            expression: ColumnExpression::Vector(Box::new(values)),
        }
    }

    pub(super) fn unary(height: usize, op: UnaryMap, input: Self) -> Box<Self> {
        Box::new(Self {
            height,
            expression: ColumnExpression::Unary(op, Box::new(input)),
        })
    }

    pub(super) fn binary(height: usize, op: BinaryMap, left: Self, right: Self) -> Box<Self> {
        Box::new(Self {
            height,
            expression: ColumnExpression::Binary(op, Box::new([left, right])),
        })
    }

    pub(super) fn bounded(height: usize, column: Box<Self>) -> Self {
        if column.height == height {
            *column
        } else {
            Self {
                height,
                expression: ColumnExpression::Bounded(column),
            }
        }
    }

    pub(super) fn breaks(&self, end: usize, rows: &mut BTreeSet<usize>) {
        if self.height == 1 {
            return;
        }
        let limit = self.height.min(end);
        if limit < end {
            rows.insert(limit);
        }
        match &self.expression {
            ColumnExpression::Constant(_) => {}
            ColumnExpression::Vector(values) => {
                if let ProductValues::Sparse { defaults, .. } = values.as_ref() {
                    rows.extend(defaults.row_starts().take_while(|&start| start < limit));
                }
                for (row, _) in values.entries().take_while(|(row, _)| *row < limit) {
                    rows.insert(row);
                    if row + 1 < limit {
                        rows.insert(row + 1);
                    }
                }
            }
            ColumnExpression::Unary(_, input) | ColumnExpression::Bounded(input) => {
                input.breaks(limit, rows);
            }
            ColumnExpression::Binary(_, inputs) => {
                for input in inputs.iter() {
                    input.breaks(limit, rows);
                }
            }
        }
    }

    pub(super) fn evaluate(
        &self,
        calc: &mut Calculation,
        row: usize,
        depth: usize,
    ) -> Result<Value> {
        calc.visit(depth)?;
        let row = if self.height == 1 { 0 } else { row };
        if row >= self.height {
            return Ok(Value::Error(CalculationError::NA));
        }
        let next = depth + 1;
        match &self.expression {
            ColumnExpression::Constant(value) => Ok(value.clone()),
            ColumnExpression::Vector(values) => Ok(values.get(row).clone()),
            ColumnExpression::Unary(op, input) => Ok(op.apply(input.evaluate(calc, row, next)?)),
            ColumnExpression::Binary(op, inputs) => {
                let left = inputs[0].evaluate(calc, row, next)?;
                let right = inputs[1].evaluate(calc, row, next)?;
                op.apply(left, right)
            }
            ColumnExpression::Bounded(input) => input.evaluate(calc, row, next),
        }
    }
}
