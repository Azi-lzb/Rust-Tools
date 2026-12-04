use super::{binary, Area, Calculation, Expr, Operand, Value};
use crate::independent_calc::{as_number, decimal, numeric_result, Binary, MAX_VISITS};
use crate::independent_calc::{CalculationError, DeferredFormula, ReadKind};
use anyhow::{bail, ensure, Result};
use std::{collections::BTreeSet, ops::Range};

mod column;
mod defaults;
mod intersection;
use column::{BinaryMap, Column, UnaryMap};
use defaults::{AdditionMode, Grid};

#[derive(Clone)]
pub(super) struct ArrayCell {
    value: Value,
    sourced: bool,
}

impl ArrayCell {
    fn from_value(value: Value) -> Self {
        let sourced = !matches!(value, Value::Blank);
        Self { value, sourced }
    }

    fn generated(value: Value) -> Self {
        Self {
            value,
            sourced: false,
        }
    }

    fn map(self, operation: UnaryMap) -> Self {
        Self {
            value: operation.apply(self.value),
            sourced: self.sourced,
        }
    }

    fn combine(self, other: Self, operation: BinaryMap) -> Result<Self> {
        Ok(Self {
            value: operation.apply(self.value, other.value)?,
            sourced: self.sourced || other.sourced,
        })
    }
}

#[derive(Clone, Copy)]
enum ArrayContext {
    Values,
    SumProduct,
}

impl ArrayContext {
    fn keeps_outside(self, (height, width): (usize, usize)) -> bool {
        width > 1 || (matches!(self, Self::SumProduct) && height > 1)
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum ArrayOrigin {
    Literal,
    Area(Area),
    Combined,
}

impl ArrayOrigin {
    fn combine(self, other: Self) -> Self {
        match (self, other) {
            (Self::Literal, source) | (source, Self::Literal) => source,
            (left, right) if left == right => left,
            _ => Self::Combined,
        }
    }
}

pub(super) enum ProductValues {
    Scalar(Value),
    Array {
        shape: (usize, usize),
        cells: Vec<ArrayCell>,
        outside: Option<Box<Column>>,
        origin: ArrayOrigin,
    },
    Sparse {
        shape: (usize, usize),
        defaults: Grid<ArrayCell>,
        entries: Vec<(usize, ArrayCell)>,
        outside: Option<Box<Column>>,
        origin: ArrayOrigin,
    },
}

impl ProductValues {
    pub(super) fn shape(&self) -> (usize, usize) {
        match self {
            Self::Scalar(_) => (1, 1),
            Self::Array { shape, .. } | Self::Sparse { shape, .. } => *shape,
        }
    }

    fn origin(&self) -> ArrayOrigin {
        match self {
            Self::Scalar(_) => ArrayOrigin::Literal,
            Self::Array { origin, .. } | Self::Sparse { origin, .. } => *origin,
        }
    }

    fn entries(&self) -> impl Iterator<Item = (usize, &ArrayCell)> {
        let (dense, sparse): (&[ArrayCell], &[(usize, ArrayCell)]) = match self {
            Self::Scalar(_) => (&[], &[]),
            Self::Array { cells, .. } => (cells, &[]),
            Self::Sparse { entries, .. } => (&[], entries),
        };
        dense
            .iter()
            .enumerate()
            .chain(sparse.iter().map(|(index, value)| (*index, value)))
    }

    fn background(&self, row: usize, col: usize) -> &Value {
        match self {
            Self::Scalar(value) => value,
            Self::Sparse { defaults, .. } => &defaults.get(row, col).value,
            Self::Array { .. } => &Value::Blank,
        }
    }

    fn is_sparse(&self) -> bool {
        matches!(self, Self::Sparse { .. })
    }

    fn find_cell(
        &self,
        range: Range<usize>,
        matches: impl Fn(&ArrayCell) -> bool,
    ) -> Option<(usize, &ArrayCell)> {
        match self {
            Self::Scalar(_) => None,
            Self::Array { cells, .. } => cells[range.clone()]
                .iter()
                .position(&matches)
                .map(|offset| (range.start + offset, &cells[range.start + offset])),
            Self::Sparse {
                shape,
                defaults,
                entries,
                ..
            } => {
                let begin = entries.partition_point(|(index, _)| *index < range.start);
                let mut best = entries[begin..]
                    .iter()
                    .take_while(|(index, _)| *index < range.end)
                    .find(|(_, cell)| matches(cell))
                    .map(|(index, cell)| (*index, cell));
                let width = shape.1;
                for (rows, cols, cell) in defaults.tiles(*shape) {
                    if !matches(cell) {
                        continue;
                    }
                    // Jump over the preceding rows. The remaining search only walks
                    // explicit overrides before reaching its first default.
                    'tile: for row in rows.start.max(range.start / width)..rows.end {
                        let start = row * width;
                        if start + cols.start >= range.end {
                            break;
                        }
                        for col in cols.start.max(range.start.saturating_sub(start))..cols.end {
                            let index = start + col;
                            if index >= range.end || best.is_some_and(|(known, _)| known <= index) {
                                break 'tile;
                            }
                            if entries.binary_search_by_key(&index, |(at, _)| *at).is_err() {
                                best = Some((index, cell));
                                break 'tile;
                            }
                        }
                    }
                }
                best
            }
        }
    }

    fn first_error_from(&self, start: usize) -> Option<(usize, CalculationError)> {
        self.first_error_where(start, |_| true)
    }

    fn first_error_where(
        &self,
        start: usize,
        accepts: impl Fn(&ArrayCell) -> bool,
    ) -> Option<(usize, CalculationError)> {
        let (height, width) = self.shape();
        let (position, cell) = self.find_cell(start..height * width, |cell| {
            matches!(cell.value, Value::Error(_)) && accepts(cell)
        })?;
        let Value::Error(error) = &cell.value else {
            unreachable!()
        };
        Some((position, error.clone()))
    }

    fn scalar_error(&self, argument: &Expr) -> Option<&CalculationError> {
        let value = match (self, argument) {
            (Self::Scalar(value), _) => value,
            (
                Self::Array {
                    shape: (1, 1),
                    cells,
                    ..
                },
                Expr::ArrayConstant(_),
            ) => &cells[0].value,
            _ => return None,
        };
        match value {
            Value::Error(error) => Some(error),
            _ => None,
        }
    }

    fn pair_error(
        &self,
        other: &Self,
        position: usize,
        first: CalculationError,
    ) -> CalculationError {
        if self.shape() != other.shape() || position == 0 {
            return first;
        }
        let Some((earlier, second)) = other.first_error_from(0) else {
            return first;
        };
        if earlier < position && intersection::trailing_numeric_sources(self, position) {
            return second;
        }
        // A right-hand error in a gap advances the left operand over its
        // next sourced cell. Computed fills do not close the source gap.
        if self.error_follows_source_gap(earlier, position) {
            return self
                .first_error_from(position + 1)
                .map_or(second, |(_, error)| error);
        }
        first
    }

    fn error_follows_source_gap(&self, earlier: usize, position: usize) -> bool {
        earlier < position
            && self.array_cell(position).sourced
            && self
                .find_cell(earlier..position, |cell| cell.sourced)
                .is_none()
    }

    pub(super) fn into_dense(self) -> Result<Vec<Value>> {
        Ok(match self {
            Self::Scalar(value) => vec![value],
            Self::Array { cells, .. } => cells.into_iter().map(|cell| cell.value).collect(),
            Self::Sparse {
                shape,
                defaults,
                entries,
                ..
            } => {
                let length = shape.0 * shape.1;
                ensure!(
                    length <= MAX_VISITS,
                    "dynamic array extent exceeds calculation budget"
                );
                let mut cells = (0..length)
                    .map(|index| defaults.get(index / shape.1, index % shape.1).value.clone())
                    .collect::<Vec<_>>();
                for (index, value) in entries {
                    cells[index] = value.value;
                }
                cells
            }
        })
    }

    fn map(mut self, operation: UnaryMap, context: ArrayContext) -> Self {
        let (height, width) = self.shape();
        let outside = context
            .keeps_outside((height, width))
            .then(|| Column::unary(height, operation, self.take_outside()));
        let apply = |cell: ArrayCell| cell.map(operation);
        match self {
            Self::Scalar(value) => Self::Scalar(operation.apply(value)),
            Self::Array {
                shape,
                cells,
                origin,
                ..
            } => Self::Array {
                shape,
                cells: cells.into_iter().map(apply).collect(),
                outside,
                origin,
            },
            Self::Sparse {
                shape,
                defaults,
                entries,
                origin,
                ..
            } => Self::Sparse {
                shape,
                defaults: defaults.map(apply),
                entries: entries
                    .into_iter()
                    .map(|(index, value)| (index, apply(value)))
                    .collect(),
                outside,
                origin,
            },
        }
    }

    fn take_outside(&mut self) -> Column {
        let height = self.shape().0;
        let column = match self {
            Self::Array { outside, .. } | Self::Sparse { outside, .. } => outside.take(),
            Self::Scalar(_) => unreachable!("an outside column requires an array"),
        };
        match column {
            Some(column) => Column::bounded(height, column),
            None => Column::constant(height, Value::Blank),
        }
    }

    fn into_column(self, context: ArrayContext) -> Column {
        match self {
            Self::Scalar(value) => Column::constant(1, value),
            array if !context.keeps_outside(array.shape()) => Column::vector(array),
            mut array => array.take_outside(),
        }
    }

    pub(super) fn get(&self, index: usize) -> &Value {
        match self {
            Self::Scalar(value) => value,
            _ => &self.array_cell(index).value,
        }
    }

    fn array_cell(&self, index: usize) -> &ArrayCell {
        match self {
            Self::Scalar(_) => unreachable!("an array cell requires an array"),
            Self::Array { cells, .. } => &cells[index],
            Self::Sparse {
                shape,
                defaults,
                entries,
                ..
            } => entries
                .binary_search_by_key(&index, |(index, _)| *index)
                .ok()
                .map_or_else(
                    || defaults.get(index / shape.1, index % shape.1),
                    |position| &entries[position].1,
                ),
        }
    }

    fn at(&self, target: (usize, usize), row: usize, column: usize) -> ArrayCell {
        let (height, width) = self.shape();
        let row = if height == 1 { 0 } else { row };
        let column = if width == 1 { 0 } else { column };
        if row >= height || column >= width {
            return ArrayCell::generated(Value::Error(CalculationError::NA));
        }
        if let Self::Scalar(value) = self {
            return ArrayCell::generated(value.clone());
        }
        let mut cell = self.array_cell(row * width + column).clone();
        if (height, width) == (1, 1) && target != (1, 1) {
            cell.sourced = false;
        }
        cell
    }

    fn broadcasts(&self, target: (usize, usize)) -> bool {
        let (height, width) = self.shape();
        (height == 1 && target.0 != 1) || (width == 1 && target.1 != 1)
    }

    fn breaks(
        &self,
        target: (usize, usize),
        rows: &mut BTreeSet<usize>,
        cols: &mut BTreeSet<usize>,
    ) {
        if let Self::Sparse { defaults, .. } = self {
            defaults.add_breaks(rows, cols);
        }
        let (height, width) = self.shape();
        for (size, extent, cuts) in [
            (height, target.0, &mut *rows),
            (width, target.1, &mut *cols),
        ] {
            if size != 1 && size < extent {
                cuts.insert(size);
            }
        }
        if self.broadcasts(target) {
            for (index, _) in self.entries() {
                let (row, col) = (index / width, index % width);
                for (position, size, extent, cuts) in [
                    (row, height, target.0, &mut *rows),
                    (col, width, target.1, &mut *cols),
                ] {
                    if size > 1 || extent == 1 {
                        cuts.insert(position);
                        if position + 1 < extent {
                            cuts.insert(position + 1);
                        }
                    }
                }
            }
        }
    }

    fn mapped_background(&self, target: (usize, usize), row: usize, col: usize) -> ArrayCell {
        if self.broadcasts(target) {
            return self.at(target, row, col);
        }
        let (height, width) = self.shape();
        if row >= height || col >= width {
            return ArrayCell::generated(Value::Error(CalculationError::NA));
        }
        match self {
            Self::Sparse { defaults, .. } => defaults.get(row, col).clone(),
            _ => ArrayCell::generated(self.background(row, col).clone()),
        }
    }
}

fn numeric_product<'a>(values: impl Iterator<Item = &'a Value>) -> f64 {
    let mut product = 1.0;
    for value in values {
        let Value::Number(number) = value else {
            return 0.0;
        };
        product *= number;
    }
    product
}

fn array_binary(op: Binary, left: Value, right: Value) -> Result<Value> {
    if matches!(
        op,
        Binary::Add | Binary::Subtract | Binary::Multiply | Binary::Divide | Binary::Power
    ) && matches!(right, Value::Error(_))
    {
        if let Err(error) = as_number(left.clone()) {
            return Ok(Value::Error(error));
        }
    }
    binary(op, left, right)
}

impl Calculation {
    fn square_matrix(
        &mut self,
        mut matrix: ProductValues,
        side: usize,
        depth: usize,
    ) -> Result<ProductValues> {
        ensure!(side.checked_mul(side).is_some(), "array extent overflows");
        let (height, width) = matrix.shape();
        let column = matrix.take_outside();
        let mut rows = BTreeSet::from([0]);
        let mut cols = BTreeSet::from([0, width]);
        if let ProductValues::Sparse { defaults, .. } = &matrix {
            defaults.add_breaks(&mut rows, &mut cols);
            rows.retain(|&row| row < side);
        }
        column.breaks(side, &mut rows);
        if height < side {
            rows.insert(height);
        }
        let defaults = Grid::build(rows, cols, |row, col| {
            self.visit(depth)?;
            if row >= height {
                Ok(ArrayCell::generated(Value::Error(CalculationError::NA)))
            } else if col >= width {
                Ok(ArrayCell::generated(column.evaluate(
                    self,
                    row,
                    depth + 1,
                )?))
            } else {
                Ok(matrix.mapped_background((height, width), row, col))
            }
        })?;
        let entries = matrix
            .entries()
            .take_while(|(index, _)| index / width < side)
            .map(|(index, value)| {
                self.visit(depth)?;
                Ok((index / width * side + index % width, value.clone()))
            })
            .collect::<Result<_>>()?;
        Ok(ProductValues::Sparse {
            shape: (side, side),
            defaults,
            entries,
            outside: Some(Box::new(column)),
            origin: ArrayOrigin::Combined,
        })
    }

    fn map_product_pair(
        &mut self,
        mut left: ProductValues,
        mut right: ProductValues,
        depth: usize,
        operation: BinaryMap,
        context: ArrayContext,
    ) -> Result<ProductValues> {
        if let (ProductValues::Scalar(a), ProductValues::Scalar(b)) = (&left, &right) {
            return Ok(ProductValues::Scalar(
                operation.apply(a.clone(), b.clone())?,
            ));
        }
        // A row wider than a two-dimensional operand sets both result axes.
        // The original operand order still determines the operation.
        let square_side = |(height, width), (rows, cols)| {
            (height > 1 && width > 1 && rows == 1 && cols > width).then_some(cols)
        };
        if let Some(side) = square_side(left.shape(), right.shape()) {
            left = self.square_matrix(left, side, depth)?;
        } else if let Some(side) = square_side(right.shape(), left.shape()) {
            right = self.square_matrix(right, side, depth)?;
        }
        let a = left.shape();
        let b = right.shape();
        let shape = (a.0.max(b.0), a.1.max(b.1));
        let origin = left.origin().combine(right.origin());
        let mut output = if left.is_sparse() || right.is_sparse() {
            ensure!(
                shape.0.checked_mul(shape.1).is_some(),
                "array extent overflows"
            );
            let mut rows = BTreeSet::from([0]);
            let mut cols = BTreeSet::from([0]);
            left.breaks(shape, &mut rows, &mut cols);
            right.breaks(shape, &mut rows, &mut cols);
            let defaults = Grid::build(rows, cols, |row, col| {
                self.visit(depth)?;
                left.mapped_background(shape, row, col)
                    .combine(right.mapped_background(shape, row, col), operation)
            })?;
            let mut indices = BTreeSet::new();
            for value in [&left, &right] {
                if !value.broadcasts(shape) {
                    let width = value.shape().1;
                    indices.extend(
                        value
                            .entries()
                            .map(|(index, _)| index / width * shape.1 + index % width),
                    );
                }
            }
            let mut entries = Vec::with_capacity(indices.len());
            for index in indices {
                self.visit(depth)?;
                entries.push((
                    index,
                    left.at(shape, index / shape.1, index % shape.1)
                        .combine(right.at(shape, index / shape.1, index % shape.1), operation)?,
                ));
            }
            ProductValues::Sparse {
                shape,
                defaults,
                entries,
                outside: None,
                origin,
            }
        } else {
            let mut cells = Vec::new();
            for row in 0..shape.0 {
                for column in 0..shape.1 {
                    self.visit(depth)?;
                    cells.push(
                        left.at(shape, row, column)
                            .combine(right.at(shape, row, column), operation)?,
                    );
                }
            }
            ProductValues::Array {
                shape,
                cells,
                outside: None,
                origin,
            }
        };
        if context.keeps_outside(shape) {
            // In SUMPRODUCT a height mismatch is visible from the first projected
            // column, even when a later square projection clips the missing rows.
            let outside = if matches!(context, ArrayContext::SumProduct)
                && a.0 > 1
                && b.0 > 1
                && a.0 != b.0
            {
                Box::new(Column::constant(
                    shape.0,
                    Value::Error(CalculationError::NA),
                ))
            } else {
                Column::binary(
                    shape.0,
                    operation,
                    left.into_column(context),
                    right.into_column(context),
                )
            };
            match &mut output {
                ProductValues::Array { outside: slot, .. }
                | ProductValues::Sparse { outside: slot, .. } => *slot = Some(outside),
                ProductValues::Scalar(_) => unreachable!("an outside column requires an array"),
            }
        }
        Ok(output)
    }

    pub(in crate::independent_calc) fn sumproduct(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        // Array materialization in this SUMPRODUCT cannot supply its own prior
        // reads. Aggregates in the arguments perform separate range reads.
        let prior_read_count = self.read_history.position();
        let mut factors = Vec::with_capacity(args.len());
        let mut earliest_array_error = None;
        for arg in args {
            let previous = self
                .reads
                .last_mut()
                .map(|frame| std::mem::replace(&mut frame.in_sumproduct_argument, true));
            let result = self.array_values(sheet, arg, depth, ArrayContext::SumProduct);
            if let (Some(frame), Some(previous)) = (self.reads.last_mut(), previous) {
                frame.in_sumproduct_argument = previous;
            }
            let values = match result {
                Ok(values) => values,
                Err(diagnostic) if diagnostic.is::<DeferredFormula>() => return Err(diagnostic),
                Err(diagnostic) => match earliest_array_error {
                    Some((_, _, error)) => return Ok(Value::Error(error)),
                    None => return Err(diagnostic),
                },
            };
            if let Some(error) = values.scalar_error(arg) {
                return Ok(Value::Error(error.clone()));
            }
            if earliest_array_error.is_none() {
                earliest_array_error = values
                    .first_error_from(0)
                    .map(|(position, error)| (factors.len(), position, error));
            }
            factors.push(values);
        }
        if let Some((factor, position, error)) = earliest_array_error {
            if let Some(error) = intersection::singleton_sourced_error(&factors) {
                return Ok(Value::Error(error));
            }
            if let Some(error) =
                intersection::mismatched_numeric_error(&factors, (factor, position))
            {
                return Ok(Value::Error(error));
            }
            if factors.len() >= 3 {
                if let Some(value) = intersection::resolve_errors(
                    &factors,
                    |area| {
                        self.reads.last_mut().is_some_and(|frame| {
                            let (matches, local) = self.read_history.matches_before_or_during(
                                area,
                                frame.address,
                                frame.observed_from,
                                prior_read_count,
                            );
                            frame.consumes_read_history |= !local;
                            matches
                        })
                    },
                    (factor, position),
                ) {
                    return Ok(value);
                }
            }
            let error = match factors.as_slice() {
                [left, right] if factor == 0 => left.pair_error(right, position, error),
                _ => error,
            };
            return Ok(Value::Error(error));
        }
        let shape = factors[0].shape();
        if factors.iter().any(|values| values.shape() != shape) {
            return Ok(Value::Error(CalculationError::Value));
        }
        if factors.iter().any(|values| match values {
            ProductValues::Scalar(Value::Number(_)) => false,
            ProductValues::Scalar(Value::Blank) => factors.len() == 1,
            ProductValues::Scalar(_) => true,
            ProductValues::Array { .. } | ProductValues::Sparse { .. } => false,
        }) {
            return Ok(Value::Error(CalculationError::Value));
        }

        let length = shape.0 * shape.1;
        if !factors.iter().any(ProductValues::is_sparse) {
            let mut sum = 0.0;
            for index in 0..length {
                self.visit(depth)?;
                sum += numeric_product(factors.iter().map(|value| value.get(index)));
            }
            return Ok(numeric_result(sum));
        }
        let mut rows = BTreeSet::from([0]);
        let mut cols = BTreeSet::from([0]);
        let mut indices = BTreeSet::new();
        for values in &factors {
            if let ProductValues::Sparse { defaults, .. } = values {
                defaults.add_breaks(&mut rows, &mut cols);
            }
            indices.extend(values.entries().map(|(index, _)| index));
        }
        let defaults = Grid::build(rows, cols, |row, col| {
            self.visit(depth)?;
            Ok(numeric_product(
                factors.iter().map(|factor| factor.background(row, col)),
            ))
        })?;
        let mode = defaults.addition_mode();
        let mut sum = 0.0;
        let mut next_index = 0;
        for index in indices {
            self.sum_product_gap(&mut sum, &defaults, &mode, shape, next_index..index, depth)?;
            self.visit(depth)?;
            sum += numeric_product(factors.iter().map(|value| value.get(index)));
            next_index = index + 1;
        }
        self.sum_product_gap(&mut sum, &defaults, &mode, shape, next_index..length, depth)?;
        Ok(numeric_result(sum))
    }

    fn sum_product_gap(
        &mut self,
        sum: &mut f64,
        defaults: &Grid<f64>,
        mode: &AdditionMode,
        shape: (usize, usize),
        positions: Range<usize>,
        depth: usize,
    ) -> Result<()> {
        if positions.is_empty() {
            return Ok(());
        }
        let subtotal = match mode {
            AdditionMode::Uniform(value) => *value * positions.len() as f64,
            _ if mode.exact_for(*sum, positions.len()) => {
                defaults.subtotal(shape, positions.clone(), || self.visit(depth))?
            }
            _ => f64::NAN,
        };
        if subtotal.is_finite() && (*sum + subtotal).is_finite() {
            *sum += subtotal;
            return Ok(());
        }
        // Keep row-major order when grouping could change rounding or
        // overflow. These additions read no cells and evaluate no formulas.
        const ADDITIONS_PER_VISIT: usize = 32;
        for start in positions.clone().step_by(ADDITIONS_PER_VISIT) {
            self.visit(depth)?;
            for index in start..(start + ADDITIONS_PER_VISIT).min(positions.end) {
                *sum += defaults.get(index / shape.1, index % shape.1);
            }
        }
        Ok(())
    }

    pub(super) fn product_values(
        &mut self,
        sheet: usize,
        expr: &Expr,
        depth: usize,
    ) -> Result<ProductValues> {
        self.array_values(sheet, expr, depth, ArrayContext::Values)
    }

    fn array_values(
        &mut self,
        sheet: usize,
        expr: &Expr,
        depth: usize,
        context: ArrayContext,
    ) -> Result<ProductValues> {
        self.visit(depth)?;
        let next = depth + 1;
        match expr {
            Expr::ArrayConstant(rows) => Ok(ProductValues::Array {
                shape: (rows.len(), rows[0].len()),
                cells: rows
                    .iter()
                    .flatten()
                    .cloned()
                    .map(ArrayCell::from_value)
                    .collect(),
                outside: None,
                origin: ArrayOrigin::Literal,
            }),
            Expr::OmittedArgument => {
                Ok(ProductValues::Scalar(Value::Error(CalculationError::Value)))
            }
            Expr::Unary(op, child) => Ok(self
                .array_values(sheet, child, next, context)?
                .map(UnaryMap::Operator(*op), context)),
            Expr::Binary(op, left, right) => {
                let left = self.array_values(sheet, left, next, context)?;
                let right = self.array_values(sheet, right, next, context)?;
                self.map_product_pair(left, right, depth, BinaryMap::Operator(*op), context)
            }
            Expr::Call(name, args)
                if name == "ROW" && matches!(context, ArrayContext::SumProduct) =>
            {
                let (first, last) = match self.row_span(sheet, args, next)? {
                    Ok(span) => span,
                    Err(error) => return Ok(ProductValues::Scalar(Value::Error(error))),
                };
                if first == last {
                    return Ok(ProductValues::Scalar(Value::Number(f64::from(first))));
                }
                let cells = (first..=last)
                    .map(|row| {
                        self.visit(next)?;
                        Ok(ArrayCell::generated(Value::Number(f64::from(row))))
                    })
                    .collect::<Result<Vec<_>>>()?;
                Ok(ProductValues::Array {
                    shape: (cells.len(), 1),
                    cells,
                    outside: None,
                    origin: ArrayOrigin::Literal,
                })
            }
            Expr::Call(name, args) if matches!(name.as_str(), "ABS" | "INT") && args.len() == 1 => {
                let op = if name == "ABS" {
                    UnaryMap::Abs
                } else {
                    UnaryMap::Int
                };
                Ok(self
                    .array_values(sheet, &args[0], next, context)?
                    .map(op, context))
            }
            Expr::Call(name, args) if name == "CHOOSE" && args.len() >= 2 => {
                match as_number(self.eval(sheet, &args[0], next)?) {
                    Ok(index) if index.trunc() >= 1.0 && index.trunc() < args.len() as f64 => {
                        self.array_values(sheet, &args[index as usize], next, context)
                    }
                    Ok(_) => Ok(ProductValues::Scalar(Value::Error(CalculationError::Value))),
                    Err(error) => Ok(ProductValues::Scalar(Value::Error(error))),
                }
            }
            Expr::Call(name, args)
                if name == "IF" && matches!(context, ArrayContext::SumProduct) =>
            {
                let [test, yes, otherwise @ ..] = args.as_slice() else {
                    bail!("IF requires a condition and a true branch");
                };
                ensure!(otherwise.len() <= 1, "IF accepts at most three arguments");
                match self.select_if_branch(sheet, test, yes, otherwise.first(), next)? {
                    Ok(Some(Expr::OmittedArgument)) => {
                        Ok(ProductValues::Scalar(Value::Number(0.0)))
                    }
                    Ok(Some(selected)) => self.array_values(sheet, selected, next, context),
                    Ok(None) => Ok(ProductValues::Scalar(Value::Boolean(false))),
                    Err(error) => Ok(ProductValues::Scalar(Value::Error(error))),
                }
            }
            Expr::Call(name, args)
                if !matches!(
                    name.as_str(),
                    "INDEX"
                        | "OFFSET"
                        | "SUM"
                        | "AVERAGE"
                        | "MIN"
                        | "MAX"
                        | "COUNT"
                        | "COUNTA"
                        | "COUNTBLANK"
                        | "SUMPRODUCT"
                ) && !args.is_empty() =>
            {
                let (Some(mode), [value, places]) =
                    (decimal::Rounding::from_function(name), args.as_slice())
                else {
                    bail!("unsupported array function {name} in SUMPRODUCT");
                };
                let mut argument = |expr: &Expr| {
                    if matches!(expr, Expr::OmittedArgument) {
                        Ok(ProductValues::Scalar(Value::Number(0.0)))
                    } else {
                        self.array_values(sheet, expr, next, context)
                    }
                };
                let value = argument(value)?;
                let places = argument(places)?;
                self.map_product_pair(value, places, depth, BinaryMap::Round(mode), context)
            }
            _ => match self.operand(sheet, expr, next)? {
                Operand::Scalar(value) => Ok(ProductValues::Scalar(value)),
                Operand::Reference(area) if area.first == area.last => Ok(ProductValues::Scalar(
                    self.cell((area.sheet, area.first), next)?,
                )),
                Operand::Reference(area) => {
                    let shape = (area.height() as usize, area.width() as usize);
                    let occupied = self.sparse_cells(area)?;
                    self.record_area_read(area, ReadKind::Array);
                    if let Some(occupied) = occupied {
                        ensure!(
                            shape.0.checked_mul(shape.1).is_some(),
                            "array extent overflows"
                        );
                        let entries = occupied
                            .into_iter()
                            .map(|address| {
                                let cell = ArrayCell::from_value(self.cell(address, next)?);
                                Ok((area.position(address), cell))
                            })
                            .collect::<Result<Vec<_>>>()?;
                        return Ok(ProductValues::Sparse {
                            shape,
                            defaults: Grid::uniform(ArrayCell::generated(Value::Blank)),
                            entries,
                            outside: None,
                            origin: ArrayOrigin::Area(area),
                        });
                    }
                    let cells = area
                        .cells()
                        .map(|address| self.cell(address, next).map(ArrayCell::from_value))
                        .collect::<Result<Vec<_>>>()?;
                    Ok(ProductValues::Array {
                        shape,
                        cells,
                        outside: None,
                        origin: ArrayOrigin::Area(area),
                    })
                }
            },
        }
    }
}
