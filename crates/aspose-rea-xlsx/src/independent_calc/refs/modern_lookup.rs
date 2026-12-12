use super::product::ProductValues;
use super::{
    as_number, same_lookup_type, text, Area, Axis, Calculation, Expr, Operand, Value, Wildcard,
};
use crate::independent_calc::CalculationError;
use anyhow::{bail, Result};
use std::cmp::Ordering;

enum LookupInput {
    Reference(Area),
    Values(ProductValues),
}

impl LookupInput {
    fn shape(&self) -> (usize, usize) {
        match self {
            Self::Reference(area) => (area.height() as usize, area.width() as usize),
            Self::Values(values) => values.shape(),
        }
    }

    fn value(&self, index: usize, calc: &mut Calculation, depth: usize) -> Result<Value> {
        match self {
            Self::Reference(area) => match area.vector_offset(index, None) {
                Ok(address) => calc.cell(address, depth),
                Err(error) => Ok(Value::Error(error)),
            },
            Self::Values(values) => {
                calc.visit(depth)?;
                Ok(values.get(index).clone())
            }
        }
    }

    fn result(&self, axis: Axis, index: usize) -> Result<Operand> {
        let offset = index as i64 + 1;
        Ok(match self {
            Self::Reference(area) => {
                let selected = match axis {
                    Axis::Row => area.index(offset, 0),
                    Axis::Column => area.index(0, offset),
                };
                match selected {
                    Ok(area) => Operand::Reference(area),
                    Err(error) => Operand::error(error),
                }
            }
            Self::Values(values) => {
                let (height, width) = values.shape();
                if (axis == Axis::Row && width != 1) || (axis == Axis::Column && height != 1) {
                    bail!("XLOOKUP computed result needs dynamic array support");
                }
                Operand::Scalar(values.get(index).clone())
            }
        })
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum MatchMode {
    Exact,
    Smaller,
    Larger,
    Wildcard,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Search {
    Forward,
    Reverse,
    Ascending,
    Descending,
}

impl Calculation {
    pub(in crate::independent_calc) fn xmatch(
        &mut self,
        sheet: usize,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let key = self.lookup_key(sheet, &args[0], depth)?;
        if matches!(key, Value::Error(_)) {
            return Ok(key);
        }
        let keys = self.modern_input(sheet, &args[1], depth)?;
        let (rows, columns) = keys.shape();
        if (rows > 1 && columns > 1)
            || (rows * columns > 1 && matches!(args[1], Expr::Unary(..) | Expr::Binary(..)))
        {
            return Ok(Value::Error(CalculationError::Value));
        }
        let (mode, search) = match self.lookup_modes(sheet, args.get(2), args.get(3), depth)? {
            Ok(settings) => settings,
            Err(error) => return Ok(Value::Error(error)),
        };
        Ok(self
            .modern_find(&key, &keys, mode, search, depth)?
            .map_or(Value::Error(CalculationError::NA), |index| {
                Value::Number((index + 1) as f64)
            }))
    }

    pub(super) fn xlookup(&mut self, sheet: usize, args: &[Expr], depth: usize) -> Result<Operand> {
        if !(3..=6).contains(&args.len()) {
            bail!("unsupported XLOOKUP arguments");
        }
        let key = self.lookup_key(sheet, &args[0], depth)?;
        if matches!(key, Value::Error(_)) {
            return Ok(Operand::Scalar(key));
        }
        let keys = self.modern_input(sheet, &args[1], depth)?;
        let (key_rows, key_columns) = keys.shape();
        if key_rows > 1 && key_columns > 1 {
            return Ok(Operand::error(CalculationError::Value));
        }
        let result = self.modern_input(sheet, &args[2], depth)?;
        let (rows, columns) = result.shape();
        let axis = if key_columns > 1 || (key_rows == 1 && rows > 1) {
            Axis::Column
        } else {
            Axis::Row
        };
        let compatible = match axis {
            Axis::Row => key_rows == rows,
            Axis::Column => key_columns == columns,
        };
        if !compatible {
            return Ok(Operand::error(CalculationError::Value));
        }
        let (mode, search) = match self.lookup_modes(sheet, args.get(4), args.get(5), depth)? {
            Ok(settings) => settings,
            Err(error) => return Ok(Operand::error(error)),
        };
        if let Some(index) = self.modern_find(&key, &keys, mode, search, depth)? {
            return result.result(axis, index);
        }
        match args.get(3) {
            Some(fallback) if !matches!(fallback, Expr::OmittedArgument) => {
                let value = self.operand(sheet, fallback, depth)?;
                Ok(
                    if matches!(value, Operand::Reference(area) if area.count() > 1) {
                        Operand::error(CalculationError::Value)
                    } else {
                        value
                    },
                )
            }
            _ => Ok(Operand::error(CalculationError::NA)),
        }
    }

    fn lookup_key(&mut self, sheet: usize, expr: &Expr, depth: usize) -> Result<Value> {
        if matches!(expr, Expr::OmittedArgument) {
            return Ok(Value::Blank);
        }
        let input = self.modern_input(sheet, expr, depth)?;
        if input.shape() != (1, 1) {
            bail!("lookup keys with more than one element need dynamic array support");
        }
        input.value(0, self, depth)
    }

    fn modern_input(&mut self, sheet: usize, expr: &Expr, depth: usize) -> Result<LookupInput> {
        if matches!(
            expr,
            Expr::ArrayConstant(_) | Expr::Unary(..) | Expr::Binary(..)
        ) {
            return Ok(LookupInput::Values(
                self.product_values(sheet, expr, depth)?,
            ));
        }
        Ok(match self.operand(sheet, expr, depth)? {
            Operand::Reference(area) => LookupInput::Reference(area),
            Operand::Scalar(value) => LookupInput::Values(ProductValues::Scalar(value)),
        })
    }

    fn lookup_modes(
        &mut self,
        sheet: usize,
        matching: Option<&Expr>,
        search: Option<&Expr>,
        depth: usize,
    ) -> Result<Result<(MatchMode, Search), CalculationError>> {
        let mut mode = |expr: Option<&Expr>, default| -> Result<Result<i64, CalculationError>> {
            match expr {
                None | Some(Expr::OmittedArgument) => Ok(Ok(default)),
                Some(arg) => {
                    Ok(as_number(self.eval(sheet, arg, depth)?).map(|number| number as i64))
                }
            }
        };
        let matching = match mode(matching, 0)? {
            Ok(0) => MatchMode::Exact,
            Ok(-1) => MatchMode::Smaller,
            Ok(1) => MatchMode::Larger,
            Ok(2) => MatchMode::Wildcard,
            Ok(_) => return Ok(Err(CalculationError::Value)),
            Err(error) => return Ok(Err(error)),
        };
        let search = match mode(search, 1)? {
            Ok(1) => Search::Forward,
            Ok(-1) => Search::Reverse,
            Ok(2) => Search::Ascending,
            Ok(-2) => Search::Descending,
            Ok(_) => return Ok(Err(CalculationError::Value)),
            Err(error) => return Ok(Err(error)),
        };
        Ok(Ok((matching, search)))
    }

    fn modern_find(
        &mut self,
        key: &Value,
        input: &LookupInput,
        mode: MatchMode,
        search: Search,
        depth: usize,
    ) -> Result<Option<usize>> {
        let (rows, columns) = input.shape();
        let len = rows * columns;
        let wildcard = match (mode, key) {
            (MatchMode::Wildcard, Value::Text(pattern)) => Some(Wildcard::parse(pattern)),
            _ => None,
        };
        let blank = matches!(key, Value::Blank);
        if !blank
            && mode != MatchMode::Wildcard
            && matches!(search, Search::Ascending | Search::Descending)
        {
            if let LookupInput::Reference(area) = input {
                if let Some(frame) = self.reads.last_mut() {
                    frame.ranges.insert(*area);
                }
            }
            return self.modern_binary_find(key, input, len, mode, search, depth);
        }
        let occupied = match input {
            LookupInput::Reference(area) => self.sparse_cells(*area)?,
            _ => None,
        };
        let positions: Box<dyn DoubleEndedIterator<Item = usize>> = match (input, occupied) {
            (LookupInput::Reference(area), Some(occupied)) => {
                let area = *area;
                Box::new(occupied.into_iter().map(move |addr| area.position(addr)))
            }
            _ => Box::new(0..len),
        };
        let reverse = search == Search::Reverse;
        let positions: Box<dyn Iterator<Item = usize>> = if reverse {
            Box::new(positions.rev())
        } else {
            positions
        };
        let mut best: Option<(usize, Value)> = None;
        let mut expected = if reverse { len as i64 - 1 } else { 0 };
        for index in positions {
            if blank && index as i64 != expected {
                break;
            }
            let value = input.value(index, self, depth)?;
            if blank {
                if matches!(value, Value::Blank) {
                    break;
                }
                expected += if reverse { -1 } else { 1 };
                continue;
            }
            if matches!(value, Value::Blank) || !same_lookup_type(key, &value) {
                continue;
            }
            if let Some(wildcard) = &wildcard {
                if let Value::Text(value) = value {
                    if wildcard.matches(&value, self, depth)? {
                        return Ok(Some(index));
                    }
                }
                continue;
            }
            if mode == MatchMode::Exact {
                if text::equal(value, key.clone())? {
                    return Ok(Some(index));
                }
                continue;
            }
            let order = text::compare(value.clone(), key.clone())?;
            if order == Ordering::Equal {
                return Ok(Some(index));
            }
            if (order == Ordering::Less && mode == MatchMode::Smaller)
                || (order == Ordering::Greater && mode == MatchMode::Larger)
            {
                let replace = match &best {
                    None => true,
                    Some((_, incumbent)) => {
                        text::compare(incumbent.clone(), value.clone())? == order
                    }
                };
                if replace {
                    best = Some((index, value));
                }
            }
        }
        if blank && (0..len as i64).contains(&expected) {
            let index = expected as usize;
            // The fixed reference reports blank matches from the search end.
            return Ok(Some(if reverse { len - index - 1 } else { index }));
        }
        Ok(best.map(|(index, _)| index))
    }

    fn modern_binary_find(
        &mut self,
        key: &Value,
        input: &LookupInput,
        len: usize,
        mode: MatchMode,
        search: Search,
        depth: usize,
    ) -> Result<Option<usize>> {
        let descending = search == Search::Descending;
        let mut compare = |index| -> Result<Ordering> {
            let value = input.value(index, self, depth)?;
            let order = if matches!(value, Value::Blank | Value::Error(_)) {
                Ordering::Greater
            } else {
                text::compare(value, key.clone())?
            };
            Ok(if descending { order.reverse() } else { order })
        };
        let (mut low, mut high) = (0, len);
        while low < high {
            let mid = low + (high - low - 1) / 2;
            match compare(mid)? {
                Ordering::Less => low = mid + 1,
                Ordering::Greater => high = mid,
                Ordering::Equal => {
                    // The fixed reference resumes across equal keys only for descending search.
                    if !descending || mid + 1 == high || compare(mid + 1)? != Ordering::Equal {
                        return Ok(Some(mid));
                    }
                    low = mid + 2;
                    while low < high {
                        let mid = low + (high - low) / 2;
                        if compare(mid)? == Ordering::Equal {
                            low = mid + 1;
                        } else {
                            high = mid;
                        }
                    }
                    return Ok(Some(low - 1));
                }
            }
        }
        let index = match (mode, descending) {
            (MatchMode::Smaller, false) | (MatchMode::Larger, true) => low.checked_sub(1),
            (MatchMode::Larger, false) | (MatchMode::Smaller, true) => (low < len).then_some(low),
            _ => None,
        };
        if let Some(index) = index {
            let value = input.value(index, self, depth)?;
            if !matches!(value, Value::Blank) && same_lookup_type(key, &value) {
                return Ok(Some(index));
            }
        }
        Ok(None)
    }
}
