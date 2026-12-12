use super::{
    as_logical, as_number, binary, formula_text, syntax, text, Address, Calculation, Expr,
    Position, Value,
};
use crate::independent_calc::CalculationError;
use anyhow::{ensure, Context, Result};
use std::cmp::Ordering;

mod criteria;
mod modern_lookup;
mod product;

pub(super) type ColumnSpan = (usize, u32, u32);

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct Area {
    pub(super) sheet: usize,
    first: Position,
    last: Position,
}

impl Area {
    pub(super) fn column_span(self) -> ColumnSpan {
        (self.sheet, self.first.1, self.last.1)
    }

    pub(super) fn matches_prior_read_for_blanks(self, earlier: Self) -> bool {
        if self.sheet != earlier.sheet {
            return false;
        }
        if self == earlier {
            return true;
        }
        if self.width() == 1 && earlier.width() != 1 {
            return false;
        }
        let top = self.first.0.max(earlier.first.0);
        let bottom = self.last.0.min(earlier.last.0);
        let left = self.first.1.max(earlier.first.1);
        let right = self.last.1.min(earlier.last.1);
        if top > bottom || left > right {
            return false;
        }
        let (rows, cols) = (i64::from(bottom - top + 1), i64::from(right - left + 1));
        let (height, width) = (self.height(), self.width());
        if rows * cols < height * width / 2 || (rows, cols) == (height, width) {
            return false;
        }
        let (read_height, read_width) = (earlier.height(), earlier.width());
        let inner_rows = earlier.first.0 > self.first.0 && earlier.last.0 < self.last.0;
        let inner_cols = earlier.first.1 > self.first.1 && earlier.last.1 < self.last.1;
        if rows == height {
            return read_height < 2 * height && (!inner_cols || read_height > height);
        }
        if cols == width {
            return read_width < 2 * width && (!inner_rows || read_width > width);
        }
        let crosses_rows = earlier.first.0 < self.first.0 || earlier.last.0 > self.last.0;
        let crosses_cols = earlier.first.1 < self.first.1 || earlier.last.1 > self.last.1;
        if (inner_rows || inner_cols) && !(inner_rows && crosses_cols || inner_cols && crosses_rows)
        {
            return false;
        }
        let missing_rows = height - rows;
        let missing_cols = width - cols;
        let excess =
            (read_height - 2 * rows) * missing_cols + (read_width - 2 * cols) * missing_rows;
        excess < missing_rows * missing_cols
    }

    pub(super) fn covers(self, target: Self) -> bool {
        self.sheet == target.sheet
            && self.first.0 <= target.first.0
            && self.first.1 <= target.first.1
            && self.last.0 >= target.last.0
            && self.last.1 >= target.last.1
    }

    pub(super) fn single((sheet, address): Address) -> Self {
        Self {
            sheet,
            first: address,
            last: address,
        }
    }

    pub(super) fn span(self, other: Self) -> Option<Self> {
        (self.sheet == other.sheet).then(|| Self {
            sheet: self.sheet,
            first: (
                self.first.0.min(other.first.0),
                self.first.1.min(other.first.1),
            ),
            last: (self.last.0.max(other.last.0), self.last.1.max(other.last.1)),
        })
    }

    pub(super) fn cells(self) -> impl Iterator<Item = Address> {
        (self.first.0..=self.last.0).flat_map(move |row| {
            (self.first.1..=self.last.1).map(move |col| (self.sheet, (row, col)))
        })
    }

    pub(super) fn cells_with(
        self,
        occupied: Option<Vec<Address>>,
    ) -> impl Iterator<Item = Address> {
        let dense = occupied.is_none().then_some(self);
        occupied
            .into_iter()
            .flatten()
            .chain(dense.into_iter().flat_map(Self::cells))
    }

    pub(super) fn contains(self, (sheet, (row, col)): Address) -> bool {
        self.sheet == sheet
            && (self.first.0..=self.last.0).contains(&row)
            && (self.first.1..=self.last.1).contains(&col)
    }

    pub(super) fn intersects(self, other: Self) -> bool {
        self.sheet == other.sheet
            && self.first.0 <= other.last.0
            && self.last.0 >= other.first.0
            && self.first.1 <= other.last.1
            && self.last.1 >= other.first.1
    }

    fn intersection(self, other: Self) -> Option<Self> {
        self.intersects(other).then(|| Self {
            sheet: self.sheet,
            first: (
                self.first.0.max(other.first.0),
                self.first.1.max(other.first.1),
            ),
            last: (self.last.0.min(other.last.0), self.last.1.min(other.last.1)),
        })
    }

    pub(super) fn count(self) -> u64 {
        (self.height() * self.width()) as u64
    }

    fn spans_axis(self) -> bool {
        self.covers_all_rows() || (self.first.1 == 1 && self.last.1 == 16_384)
    }

    fn covers_all_rows(self) -> bool {
        self.first.0 == 1 && self.last.0 == 1_048_576
    }

    fn position(self, (_, (row, col)): Address) -> usize {
        (row - self.first.0) as usize * self.width() as usize + (col - self.first.1) as usize
    }

    fn map_address(self, target: Self, (_, (row, col)): Address) -> Address {
        (
            target.sheet,
            (
                target.first.0 + row - self.first.0,
                target.first.1 + col - self.first.1,
            ),
        )
    }

    pub(super) fn height(self) -> i64 {
        i64::from(self.last.0 - self.first.0 + 1)
    }
    pub(super) fn width(self) -> i64 {
        i64::from(self.last.1 - self.first.1 + 1)
    }

    fn vector_axis(self) -> Option<Axis> {
        match (self.height(), self.width()) {
            (1, 1) => None,
            (1, _) => Some(Axis::Column),
            (_, 1) => Some(Axis::Row),
            _ => None,
        }
    }

    fn vector_offset(
        self,
        index: usize,
        fallback: Option<Axis>,
    ) -> Result<Address, CalculationError> {
        if self.height() > 1 && self.width() > 1 {
            return Err(CalculationError::NA);
        }
        let axis = self.vector_axis().or(fallback).unwrap_or(Axis::Row);
        let (row, col) = match axis {
            Axis::Row => (index as i64, 0),
            Axis::Column => (0, index as i64),
        };
        let cell = self.offset(row, col, 1, 1)?;
        Ok((cell.sheet, cell.first))
    }

    fn intersect_cell(self, anchor: Option<Position>) -> Option<Address> {
        let (row, col) = if self.first == self.last {
            self.first
        } else {
            let (row, col) = anchor?;
            if self.first.1 == self.last.1 && (self.first.0..=self.last.0).contains(&row) {
                (row, self.first.1)
            } else if self.first.0 == self.last.0 && (self.first.1..=self.last.1).contains(&col) {
                (self.first.0, col)
            } else {
                return None;
            }
        };
        Some((self.sheet, (row, col)))
    }

    fn index(self, row: i64, col: i64) -> Result<Self, CalculationError> {
        if row < 0 || col < 0 {
            return Err(CalculationError::Value);
        }
        if row > self.height() || col > self.width() {
            return Err(CalculationError::Ref);
        }
        let first = (
            if row == 0 {
                self.first.0
            } else {
                self.first.0 + row as u32 - 1
            },
            if col == 0 {
                self.first.1
            } else {
                self.first.1 + col as u32 - 1
            },
        );
        let last = (
            if row == 0 { self.last.0 } else { first.0 },
            if col == 0 { self.last.1 } else { first.1 },
        );
        Ok(Self {
            sheet: self.sheet,
            first,
            last,
        })
    }

    fn offset(self, row: i64, col: i64, height: i64, width: i64) -> Result<Self, CalculationError> {
        fn bounds(first: u32, shift: i64, length: i64, limit: i64) -> Option<(u32, u32)> {
            if length <= 0 {
                return None;
            }
            let low = i64::from(first).checked_add(shift)?;
            let high = low.checked_add(length - 1)?;
            (low >= 1 && high <= limit).then_some((low as u32, high as u32))
        }
        let (first_row, last_row) =
            bounds(self.first.0, row, height, 1_048_576).ok_or(CalculationError::Ref)?;
        let (first_col, last_col) =
            bounds(self.first.1, col, width, 16_384).ok_or(CalculationError::Ref)?;
        Ok(Self {
            sheet: self.sheet,
            first: (first_row, first_col),
            last: (last_row, last_col),
        })
    }
}

pub(super) enum Operand {
    Scalar(Value),
    Reference(Area),
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Axis {
    Row,
    Column,
}

enum LookupValues {
    Scalar(Value),
    Vector(Axis, Vec<Value>),
    Sparse(Axis, usize, Vec<(usize, Value)>),
}

impl LookupValues {
    fn shape(&self) -> Option<(Axis, usize)> {
        match self {
            Self::Scalar(_) => None,
            Self::Vector(axis, values) => Some((*axis, values.len())),
            Self::Sparse(axis, len, _) => Some((*axis, *len)),
        }
    }

    fn at(&self, index: usize) -> Value {
        match self {
            Self::Scalar(value) => value.clone(),
            Self::Vector(_, values) => values[index].clone(),
            Self::Sparse(_, _, values) => values
                .binary_search_by_key(&index, |(index, _)| *index)
                .ok()
                .map_or(Value::Blank, |index| values[index].1.clone()),
        }
    }

    fn entries(&self) -> impl Iterator<Item = (usize, &Value)> {
        let (scalar, dense, sparse): (Option<&Value>, &[Value], &[(usize, Value)]) = match self {
            Self::Scalar(value) => (Some(value), &[], &[]),
            Self::Vector(_, values) => (None, values, &[]),
            Self::Sparse(_, _, values) => (None, &[], values),
        };
        scalar
            .into_iter()
            .map(|value| (0, value))
            .chain(dense.iter().enumerate())
            .chain(sparse.iter().map(|(index, value)| (*index, value)))
    }
}

impl Operand {
    fn error(error: CalculationError) -> Self {
        Self::Scalar(Value::Error(error))
    }

    fn structured(area: Result<Option<Area>, CalculationError>) -> Self {
        match area {
            Ok(Some(area)) => Self::Reference(area),
            Ok(None) => Self::Scalar(Value::Blank),
            Err(error) => Self::error(error),
        }
    }

    fn area(self) -> Result<Area, CalculationError> {
        match self {
            Self::Reference(area) => Ok(area),
            Self::Scalar(Value::Error(error)) => Err(error),
            Self::Scalar(_) => Err(CalculationError::Value),
        }
    }
}

impl Calculation {
    pub(super) fn sparse_cells(&mut self, area: Area) -> Result<Option<Vec<Address>>> {
        if !area.spans_axis() {
            return Ok(None);
        }
        let data = &self.sheets[area.sheet];
        ensure!(
            !data.excluded.iter().any(|(first, last)| {
                first.row <= area.last.0
                    && last.row >= area.first.0
                    && first.col <= area.last.1
                    && last.col >= area.first.1
            }),
            "unsupported grouped formula in whole-axis reference on worksheet {:?}",
            data.name
        );
        let rows = (area.first.0, 1)..=(area.last.0, 16_384);
        let cells = data
            .values
            .range(rows.clone())
            .map(|(&key, _)| (area.sheet, key))
            .chain(data.formulas.range(rows).map(|(&key, _)| (area.sheet, key)))
            .filter(|address| !self.cell_order.skipped_cells.contains(address))
            .chain(
                self.dynamic
                    .members
                    .range((area.sheet, (area.first.0, 1))..=(area.sheet, (area.last.0, 16_384)))
                    .map(|(&key, _)| key),
            )
            .chain(
                self.dynamic
                    .legacy
                    .members
                    .range((area.sheet, (area.first.0, 1))..=(area.sheet, (area.last.0, 16_384)))
                    .map(|(&key, _)| key),
            )
            .chain(
                self.inputs
                    .range((area.sheet, (area.first.0, 1))..=(area.sheet, (area.last.0, 16_384)))
                    .map(|(&key, _)| key),
            )
            .chain(
                self.tables
                    .members
                    .range((area.sheet, (area.first.0, 1))..=(area.sheet, (area.last.0, 16_384)))
                    .map(|(&key, _)| key),
            )
            .chain(self.scenario_inputs.keys().copied());
        let unique: std::collections::BTreeSet<_> =
            cells.filter(|&address| area.contains(address)).collect();
        if let Some(frame) = self.reads.last_mut() {
            frame.ranges.insert(area);
        }
        Ok(Some(unique.into_iter().collect()))
    }

    pub(super) fn operand(&mut self, sheet: usize, expr: &Expr, depth: usize) -> Result<Operand> {
        self.visit(depth)?;
        let next = depth + 1;
        Ok(match expr {
            Expr::Reference(reference) => {
                Operand::Reference(Area::single(self.location(sheet, reference)?))
            }
            Expr::StructuredReference(reference) => {
                let caller = self.reads.last().map(|frame| frame.address);
                Operand::structured(self.structured_tables.resolve(reference, caller))
            }
            Expr::Range(first, last) => {
                let first = match self.operand(sheet, first, next)?.area() {
                    Ok(area) => area,
                    Err(error) => return Ok(Operand::error(error)),
                };
                let endpoint_sheet = match last.as_ref() {
                    Expr::Reference(r) if r.sheet.is_none() => first.sheet,
                    _ => sheet,
                };
                let last = match self.operand(endpoint_sheet, last, next)?.area() {
                    Ok(area) => area,
                    Err(error) => return Ok(Operand::error(error)),
                };
                match first.span(last) {
                    Some(area) => Operand::Reference(area),
                    None => Operand::error(CalculationError::Ref),
                }
            }
            Expr::Intersection(left, right) => {
                let left = match self.operand(sheet, left, next)?.area() {
                    Ok(area) => area,
                    Err(error) => return Ok(Operand::error(error)),
                };
                let right = match self.operand(sheet, right, next)?.area() {
                    Ok(area) => area,
                    Err(error) => return Ok(Operand::error(error)),
                };
                match left.intersection(right) {
                    Some(area) => Operand::Reference(area),
                    None => Operand::error(CalculationError::Null),
                }
            }
            Expr::Name {
                sheet: scope,
                label,
            } => {
                let lookup = match scope {
                    Some(name) => self.sheet_index(name)?,
                    None => sheet,
                };
                let Some(definition) = self.names.resolve(lookup, label) else {
                    if scope.is_none() {
                        if let Some(area) = self.structured_tables.named_data(label) {
                            return Ok(Operand::structured(area));
                        }
                    }
                    return Ok(Operand::error(CalculationError::Name));
                };
                let lookup = definition.scope.unwrap_or(lookup);
                ensure!(
                    self.active_names.insert((definition.index, lookup)),
                    "circular defined name {label:?}"
                );
                let result = formula_text(&definition.definition)
                    .and_then(|s| syntax::parse_defined_name(&s))
                    .and_then(|e| self.operand(lookup, &e, next))
                    .with_context(|| format!("evaluate defined name {label:?}"));
                self.active_names.remove(&(definition.index, lookup));
                result?
            }
            Expr::Call(name, args) if name == "INDIRECT" => {
                self.indirect_operand(sheet, args, next)?
            }
            Expr::Call(name, args) if name == "INDEX" || name == "OFFSET" => {
                match self.area_function(sheet, name, args, next)? {
                    Ok(area) => Operand::Reference(area),
                    Err(error) => Operand::error(error),
                }
            }
            Expr::Call(name, args) if matches!(name.as_str(), "XLOOKUP" | "_XLFN.XLOOKUP") => {
                self.xlookup(sheet, args, next)?
            }
            Expr::Call(name, args)
                if matches!(name.as_str(), "ANCHORARRAY" | "_XLFN.ANCHORARRAY") =>
            {
                let [argument] = args.as_slice() else {
                    return Ok(Operand::error(CalculationError::Value));
                };
                let area = match self.operand(sheet, argument, next)?.area() {
                    Ok(area) if area.count() == 1 => area,
                    Ok(_) => return Ok(Operand::error(CalculationError::Ref)),
                    Err(error) => return Ok(Operand::error(error)),
                };
                let anchor = (area.sheet, area.first);
                if !self.dynamic.anchors.contains_key(&anchor) {
                    return Ok(Operand::error(CalculationError::Ref));
                }
                if let Value::Error(CalculationError::Spill) = self.cell(anchor, next)? {
                    return Ok(Operand::error(CalculationError::Spill));
                }
                let (rows, cols) = self.dynamic.result_shape(anchor)?;
                match area.offset(0, 0, rows as i64, cols as i64) {
                    Ok(area) => Operand::Reference(area),
                    Err(error) => Operand::error(error),
                }
            }
            Expr::Call(name, args) if name == "CHOOSE" && args.len() >= 2 => {
                let selected = as_number(self.eval(sheet, &args[0], next)?);
                match selected {
                    Ok(index) if index.trunc() >= 1.0 && index.trunc() < args.len() as f64 => {
                        self.operand(sheet, &args[index as usize], next)?
                    }
                    Ok(_) => Operand::error(CalculationError::Value),
                    Err(error) => Operand::error(error),
                }
            }
            _ => Operand::Scalar(self.eval_scalar(sheet, expr, depth)?),
        })
    }

    pub(super) fn eval(&mut self, sheet: usize, expr: &Expr, depth: usize) -> Result<Value> {
        let operand = self.operand(sheet, expr, depth)?;
        self.evaluate_operand(operand, depth)
    }

    pub(super) fn eval_formula(
        &mut self,
        sheet: usize,
        expr: &Expr,
        depth: usize,
    ) -> Result<Value> {
        let operand = self.operand(sheet, expr, depth)?;
        match (expr, operand) {
            (Expr::Call(name, _), Operand::Reference(area))
                if matches!(name.as_str(), "XLOOKUP" | "_XLFN.XLOOKUP") =>
            {
                self.cell((area.sheet, area.first), depth + 1)
            }
            (_, operand) => self.evaluate_operand(operand, depth),
        }
    }

    pub(super) fn dynamic_values(
        &mut self,
        sheet: usize,
        expr: &Expr,
        depth: usize,
    ) -> Result<((usize, usize), Vec<Value>)> {
        if let Expr::Call(name, _) = expr {
            if matches!(name.as_str(), "XLOOKUP" | "_XLFN.XLOOKUP") {
                return Ok(match self.operand(sheet, expr, depth)? {
                    Operand::Scalar(value) => ((1, 1), vec![value]),
                    Operand::Reference(area) => {
                        let shape = (area.height() as usize, area.width() as usize);
                        let values = area
                            .cells()
                            .map(|address| self.cell(address, depth + 1))
                            .collect::<Result<_>>()?;
                        (shape, values)
                    }
                });
            }
        }
        let values = self.product_values(sheet, expr, depth)?;
        Ok((values.shape(), values.into_dense()?))
    }

    pub(super) fn evaluate_operand(&mut self, operand: Operand, depth: usize) -> Result<Value> {
        match operand {
            Operand::Scalar(value) => Ok(value),
            Operand::Reference(area) => {
                let position = self.reads.last().map(|frame| frame.address.1);
                match area.intersect_cell(position) {
                    Some(address) => self.cell(address, depth + 1),
                    None => Ok(Value::Error(CalculationError::Value)),
                }
            }
        }
    }

    fn area_function(
        &mut self,
        sheet: usize,
        name: &str,
        args: &[Expr],
        depth: usize,
    ) -> Result<Result<Area, CalculationError>> {
        let valid_arity = if name == "INDEX" {
            (2..=4).contains(&args.len())
        } else {
            (3..=5).contains(&args.len())
        };
        ensure!(valid_arity, "unsupported function or arguments {name}");
        let base = match self.operand(sheet, &args[0], depth)?.area() {
            Ok(area) => area,
            Err(error) => return Ok(Err(error)),
        };
        let mut parameters = [None; 4];
        for (value, expr) in parameters.iter_mut().zip(&args[1..]) {
            if matches!(expr, Expr::OmittedArgument) {
                *value = Some(0);
                continue;
            }
            match as_number(self.eval(sheet, expr, depth)?) {
                Ok(arg) => *value = Some(arg as i64),
                Err(error) => return Ok(Err(error)),
            }
        }
        let [row, col, third, fourth] = parameters;
        if name == "OFFSET" {
            return Ok(base.offset(
                row.unwrap_or(0),
                col.unwrap_or(0),
                third.unwrap_or_else(|| base.height()),
                fourth.unwrap_or_else(|| base.width()),
            ));
        }
        if third.is_some_and(|area| area != 1) {
            return Ok(Err(CalculationError::Ref));
        }
        Ok(match (row, col) {
            (Some(index), None) if base.height() == 1 => base.index(1, index),
            (Some(index), None) if base.width() == 1 => base.index(index, 1),
            (_, None) => Err(CalculationError::Ref),
            (row, Some(col)) => base.index(row.unwrap_or(0), col),
        })
    }

    pub(super) fn lookup_match(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let needle = match self.eval(sheet, &args[0], depth)? {
            Value::Blank => Value::Number(0.0),
            value => value,
        };
        if matches!(needle, Value::Error(_)) {
            return Ok(needle);
        }
        let area = match self.operand(sheet, &args[1], depth)?.area() {
            Ok(area) if area.height() == 1 || area.width() == 1 => area,
            Ok(_) => return Ok(Value::Error(CalculationError::NA)),
            Err(error) => return Ok(Value::Error(error)),
        };
        let mode = match args.get(2) {
            None => 1,
            Some(arg) => match as_number(self.eval(sheet, arg, depth)?) {
                Ok(value) => (value as i64).signum(),
                Err(error) => return Ok(Value::Error(error)),
            },
        };
        let wildcard = if mode == 0 {
            match &needle {
                Value::Text(value) if value.contains(['*', '?', '~']) => {
                    Some(Wildcard::parse(value))
                }
                _ => None,
            }
        } else {
            None
        };
        let mut found = None;
        let occupied = self.sparse_cells(area)?;
        for address in area.cells_with(occupied) {
            let position = area.position(address);
            let candidate = self.cell(address, depth)?;
            if matches!(candidate, Value::Blank) || !same_lookup_type(&needle, &candidate) {
                continue;
            }
            if let Some(wildcard) = &wildcard {
                if let Value::Text(value) = candidate {
                    if wildcard.matches(&value, self, depth)? {
                        return Ok(Value::Number((position + 1) as f64));
                    }
                }
                continue;
            }
            if mode == 0 {
                if text::equal(candidate, needle.clone())? {
                    return Ok(Value::Number((position + 1) as f64));
                }
                continue;
            }
            let order = text::compare(candidate, needle.clone())?;
            match (mode, order) {
                (1, Ordering::Greater) | (-1, Ordering::Less) => break,
                _ => found = Some(position + 1),
            }
        }
        Ok(found
            .map(|position| Value::Number(position as f64))
            .unwrap_or(Value::Error(CalculationError::NA)))
    }

    pub(super) fn lookup_vector(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let needle = self.eval(sheet, &args[0], depth)?;
        if matches!(needle, Value::Error(_)) {
            return Ok(needle);
        }
        let data = match self.lookup_values(sheet, &args[1], depth)? {
            Ok(data) => data,
            Err(error) => return Ok(Value::Error(error)),
        };
        let shape = data.shape();
        let mut keys = Vec::new();
        for (index, value) in data.entries() {
            self.visit(depth)?;
            if !matches!(value, Value::Blank) && same_lookup_type(&needle, value) {
                keys.push((value.clone(), index));
            }
        }
        let selected = if matches!(&args[1], Expr::Binary(..)) {
            let mut best: Option<(&Value, usize)> = None;
            for (value, index) in &keys {
                if text::compare(value.clone(), needle.clone())?.is_gt() {
                    continue;
                }
                if let Some((previous, _)) = best {
                    if text::compare(value.clone(), previous.clone())?.is_lt() {
                        continue;
                    }
                }
                best = Some((value, *index));
            }
            best.map(|(_, index)| index)
        } else {
            self.approximate_table_lookup(&needle, &keys, depth)?
        };
        let Some(index) = selected else {
            return Ok(Value::Error(CalculationError::NA));
        };
        let Some(result) = args.get(2) else {
            return Ok(data.at(index));
        };
        match self.operand(sheet, result, depth)?.area() {
            Ok(area) => match area.vector_offset(index, shape.map(|(axis, _)| axis)) {
                Ok(address) => self.cell(address, depth),
                Err(error) => Ok(Value::Error(error)),
            },
            Err(error) => Ok(Value::Error(error)),
        }
    }

    pub(super) fn lookup_table(
        &mut self,
        sheet: usize,
        horizontal: bool,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let needle = match self.eval(sheet, &args[0], depth)? {
            Value::Blank => Value::Number(0.0),
            error @ Value::Error(_) => return Ok(error),
            value => value,
        };
        let table = match self.operand(sheet, &args[1], depth)?.area() {
            Ok(table) => table,
            Err(error) => return Ok(Value::Error(error)),
        };
        let index = match as_number(self.eval(sheet, &args[2], depth)?) {
            Ok(value) => value as i64,
            Err(error) => return Ok(Value::Error(error)),
        };
        if index < 1 {
            return Ok(Value::Error(CalculationError::Value));
        }
        let (keys, output) = if horizontal {
            ((1, 0), (index, 0))
        } else {
            ((0, 1), (0, index))
        };
        let keys = table
            .index(keys.0, keys.1)
            .expect("first key row or column");
        let output = match table.index(output.0, output.1) {
            Ok(area) => area,
            Err(error) => return Ok(Value::Error(error)),
        };
        let approximate = match args.get(3) {
            Some(arg) => match as_logical(self.eval(sheet, arg, depth)?) {
                Ok(flag) => flag,
                Err(error) => return Ok(Value::Error(error)),
            },
            None => true,
        };
        let wildcard = match &needle {
            Value::Text(pattern) if !approximate && pattern.contains(['*', '?', '~']) => {
                Some(Wildcard::parse(pattern))
            }
            _ => None,
        };
        let mut selected = None;
        let mut approximate_keys = Vec::new();
        let occupied = self.sparse_cells(keys)?;
        for key_address in keys.cells_with(occupied) {
            let output_address = keys.map_address(output, key_address);
            let value = self.cell(key_address, depth)?;
            if matches!(value, Value::Blank) || !same_lookup_type(&needle, &value) {
                continue;
            }
            if approximate {
                approximate_keys.push((value, output_address));
                continue;
            }
            let matches = if let Some(pattern) = &wildcard {
                match &value {
                    Value::Text(value) => pattern.matches(value, self, depth)?,
                    _ => false,
                }
            } else {
                text::equal(value, needle.clone())?
            };
            if matches {
                selected = Some(output_address);
                break;
            }
        }
        if approximate {
            selected = self.approximate_table_lookup(&needle, &approximate_keys, depth)?;
        }
        let Some(address) = selected else {
            return Ok(Value::Error(CalculationError::NA));
        };
        Ok(match self.cell(address, depth)? {
            Value::Blank => Value::Number(0.0),
            value => value,
        })
    }

    fn approximate_table_lookup<T: Copy>(
        &mut self,
        needle: &Value,
        keys: &[(Value, T)],
        depth: usize,
    ) -> Result<Option<T>> {
        let (mut first, mut end) = (0, keys.len());
        while first < end {
            self.visit(depth)?;
            let middle = first + (end - first - 1) / 2;
            match text::compare(keys[middle].0.clone(), needle.clone())? {
                Ordering::Less => first = middle + 1,
                Ordering::Greater => end = middle,
                Ordering::Equal => {
                    let mut result = keys[middle].1;
                    for (value, address) in &keys[middle + 1..] {
                        self.visit(depth)?;
                        if !text::compare(value.clone(), needle.clone())?.is_eq() {
                            break;
                        }
                        result = *address;
                    }
                    return Ok(Some(result));
                }
            }
        }
        Ok(first.checked_sub(1).map(|index| keys[index].1))
    }

    fn lookup_values(
        &mut self,
        sheet: usize,
        expression: &Expr,
        depth: usize,
    ) -> Result<Result<LookupValues, CalculationError>> {
        self.visit(depth)?;
        if let Expr::Binary(op, left, right) = expression {
            let left = match self.lookup_values(sheet, left, depth + 1)? {
                Ok(values) => values,
                Err(error) => return Ok(Err(error)),
            };
            let right = match self.lookup_values(sheet, right, depth + 1)? {
                Ok(values) => values,
                Err(error) => return Ok(Err(error)),
            };
            let a = left.shape();
            let b = right.shape();
            if a.is_some() && b.is_some() && a != b {
                return Ok(Err(CalculationError::Value));
            }
            return Ok(Ok(match a.or(b) {
                None => LookupValues::Scalar(binary(*op, left.at(0), right.at(0))?),
                Some((axis, len)) => {
                    let mut values = Vec::new();
                    for i in 0..len {
                        self.visit(depth)?;
                        values.push(binary(*op, left.at(i), right.at(i))?);
                    }
                    LookupValues::Vector(axis, values)
                }
            }));
        }
        Ok(Ok(match self.operand(sheet, expression, depth + 1)? {
            Operand::Scalar(value) => LookupValues::Scalar(value),
            Operand::Reference(area) => match area.vector_axis() {
                Some(axis) => {
                    if let Some(occupied) = self.sparse_cells(area)? {
                        let values = occupied
                            .into_iter()
                            .map(|address| {
                                self.cell(address, depth + 1)
                                    .map(|value| (area.position(address), value))
                            })
                            .collect::<Result<_>>()?;
                        LookupValues::Sparse(axis, area.count() as usize, values)
                    } else {
                        let values = area
                            .cells()
                            .map(|address| self.cell(address, depth + 1))
                            .collect::<Result<_>>()?;
                        LookupValues::Vector(axis, values)
                    }
                }
                None if area.first == area.last => {
                    LookupValues::Scalar(self.cell((area.sheet, area.first), depth + 1)?)
                }
                None => return Ok(Err(CalculationError::NA)),
            },
        }))
    }
}

fn same_lookup_type(left: &Value, right: &Value) -> bool {
    matches!(
        (left, right),
        (
            Value::Number(_) | Value::Blank,
            Value::Number(_) | Value::Blank
        ) | (
            Value::Text(_) | Value::Utf16Text(_),
            Value::Text(_) | Value::Utf16Text(_)
        ) | (Value::Boolean(_), Value::Boolean(_))
    )
}

#[derive(Clone, Copy)]
enum Token {
    Any,
    Star,
    Literal(u16),
}

struct Wildcard {
    tokens: Vec<Token>,
    #[cfg(target_os = "linux")]
    portable_escapes: bool,
}

impl Wildcard {
    fn parse(pattern: &str) -> Self {
        let mut units = pattern.encode_utf16().peekable();
        let mut tokens = Vec::new();
        while let Some(unit) = units.next() {
            tokens.push(match unit {
                42 => Token::Star,
                63 => Token::Any,
                126 if matches!(units.peek(), Some(42 | 63 | 126)) => {
                    Token::Literal(units.next().expect("escaped wildcard"))
                }
                _ => Token::Literal(unit),
            });
        }
        Self {
            tokens,
            // Excel treats other uses of the tilde differently depending on the rest of the pattern.
            #[cfg(target_os = "linux")]
            portable_escapes: pattern.split('~').skip(1).all(|tail| tail.starts_with(['*', '?'])),
        }
    }

    fn matches(&self, input: &str, calc: &mut Calculation, depth: usize) -> Result<bool> {
        #[cfg(target_os = "linux")]
        if !self.portable_escapes {
            return Err(super::TextCollationUnavailable.into());
        }
        let input: Vec<_> = input.encode_utf16().collect();
        let (mut token, mut pos, mut retry) = (0, 0, None);
        while pos < input.len() {
            calc.visit(depth)?;
            let matches = match self.tokens.get(token) {
                Some(Token::Star) => {
                    token += 1;
                    retry = Some((token, pos));
                    continue;
                }
                Some(Token::Any) => true,
                Some(Token::Literal(target)) => text::wildcard_units_equal(*target, input[pos])?,
                None => false,
            };
            if matches {
                token += 1;
                pos += 1;
            } else if let Some((after_star, start)) = retry {
                pos = start + 1;
                token = after_star;
                retry = Some((token, pos));
            } else {
                return Ok(false);
            }
        }
        Ok(self.tokens[token..]
            .iter()
            .all(|token| matches!(token, Token::Star)))
    }
}
