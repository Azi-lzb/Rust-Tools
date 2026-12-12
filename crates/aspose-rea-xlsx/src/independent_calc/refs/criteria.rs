use super::{text, Area, Calculation, Expr, Operand, Value, Wildcard};
use crate::independent_calc::CalculationError;
use crate::independent_calc::{numeric_result, Aggregate, AggregateState, ReadKind};
use anyhow::Result;
use std::cmp::Ordering;

#[derive(Clone, Copy)]
enum Relation {
    Equal,
    NotEqual,
    Less,
    LessEqual,
    Greater,
    GreaterEqual,
}

impl Relation {
    fn accepts(self, order: Option<Ordering>) -> bool {
        match self {
            Self::Equal => order == Some(Ordering::Equal),
            Self::NotEqual => order != Some(Ordering::Equal),
            Self::Less => order == Some(Ordering::Less),
            Self::LessEqual => order.is_some_and(|value| !value.is_gt()),
            Self::Greater => order == Some(Ordering::Greater),
            Self::GreaterEqual => order.is_some_and(|value| !value.is_lt()),
        }
    }
}

enum Criterion {
    Empty,
    Blank(bool),
    Never,
    Compare(Relation, Value, Option<Wildcard>),
}

impl Criterion {
    fn parse(value: Value) -> Self {
        let Value::Text(source) = value else {
            let target = if matches!(value, Value::Blank) {
                Value::Number(0.0)
            } else {
                value
            };
            return Self::Compare(Relation::Equal, target, None);
        };
        if source.is_empty() {
            return Self::Empty;
        }
        let (op, body) = [
            ("<>", Relation::NotEqual),
            ("<=", Relation::LessEqual),
            (">=", Relation::GreaterEqual),
            ("=", Relation::Equal),
            ("<", Relation::Less),
            (">", Relation::Greater),
        ]
        .into_iter()
        .find_map(|(prefix, op)| source.strip_prefix(prefix).map(|tail| (op, tail)))
        .unwrap_or((Relation::Equal, &source));
        if body.is_empty() {
            return match op {
                Relation::Equal => Self::Blank(true),
                Relation::NotEqual => Self::Blank(false),
                _ => Self::Never,
            };
        }
        if let Some(number) = number(body) {
            return Self::Compare(op, Value::Number(number), None);
        }
        let target = match body.to_ascii_uppercase().as_str() {
            "TRUE" => Value::Boolean(true),
            "FALSE" => Value::Boolean(false),
            "#N/A" => Value::Error(CalculationError::NA),
            "#REF!" => Value::Error(CalculationError::Ref),
            "#DIV/0!" => Value::Error(CalculationError::Div0),
            "#NULL!" => Value::Error(CalculationError::Null),
            "#VALUE!" => Value::Error(CalculationError::Value),
            "#NUM!" => Value::Error(CalculationError::Num),
            "#NAME?" => Value::Error(CalculationError::Name),
            _ => Value::Text(body.to_owned()),
        };
        let wildcard = if matches!(&target, Value::Text(_))
            && matches!(op, Relation::Equal | Relation::NotEqual)
            && body.contains(['*', '?', '~'])
        {
            Some(Wildcard::parse(body))
        } else {
            None
        };
        Self::Compare(op, target, wildcard)
    }

    fn matches(&self, cell: &Value, calc: &mut Calculation, depth: usize) -> Result<bool> {
        let (op, target, wildcard) = match self {
            Self::Empty => {
                return Ok(matches!(cell, Value::Blank)
                    || matches!(cell, Value::Text(text) if text.is_empty()));
            }
            Self::Blank(expected) => return Ok(matches!(cell, Value::Blank) == *expected),
            Self::Never => return Ok(false),
            Self::Compare(op, target, wildcard) => (op, target, wildcard),
        };
        let order = match (cell, target) {
            (Value::Number(a), Value::Number(b)) => a.partial_cmp(b),
            (Value::Text(a), Value::Number(b)) if matches!(op, Relation::Equal) => {
                number(a).and_then(|a| a.partial_cmp(b))
            }
            (Value::Boolean(a), Value::Boolean(b)) => Some(a.cmp(b)),
            (Value::Error(a), Value::Error(b)) if a == b => Some(Ordering::Equal),
            (Value::Text(input), Value::Text(_)) if wildcard.is_some() => {
                let wildcard = wildcard.as_ref().expect("available wildcard");
                wildcard
                    .matches(input, calc, depth)?
                    .then_some(Ordering::Equal)
            }
            (Value::Text(_) | Value::Utf16Text(_), Value::Text(_) | Value::Utf16Text(_)) => {
                if matches!(op, Relation::Equal | Relation::NotEqual) {
                    return Ok(text::equal(cell.clone(), target.clone())?
                        == matches!(op, Relation::Equal));
                }
                Some(text::compare(cell.clone(), target.clone())?)
            }
            _ => None,
        };
        Ok(op.accepts(order))
    }
}

fn number(text: &str) -> Option<f64> {
    let text = text.trim();
    if let Ok(value) = text.parse::<f64>() {
        return value.is_finite().then_some(value);
    }
    if !text.chars().any(|character| {
        matches!(character, '０'..='９' | '＋' | '－' | '．' | 'Ｅ' | 'ｅ' | '％' | '，' | '＄')
    }) {
        return None;
    }

    // Excel treats number-shaped criteria as numbers. Narrow these characters
    // only for numeric coercion; the regular text comparison preserves width.
    let ascii: String = text.chars().map(text::narrow_fullwidth_ascii).collect();
    let percent = ascii.ends_with('%');
    if percent && ascii.contains('$') {
        return None;
    }
    let body = ascii.strip_suffix('%').unwrap_or(&ascii);
    let signed_currency;
    let body = if let Some(magnitude) = body.strip_prefix("-$") {
        signed_currency = format!("-{magnitude}");
        &signed_currency
    } else if let Some(magnitude) = body.strip_prefix("+$") {
        signed_currency = format!("+{magnitude}");
        &signed_currency
    } else {
        body.strip_prefix('$').unwrap_or(body)
    };
    let ungrouped;
    let body = if body.contains(',') {
        let unsigned = body.trim_start_matches(['-', '+']);
        let (integer, decimals) = unsigned.split_once('.').unwrap_or((unsigned, ""));
        let mut groups = integer.split(',');
        let first = groups.next()?;
        if !(1..=3).contains(&first.len())
            || !first.bytes().all(|byte| byte.is_ascii_digit())
            || !groups.all(|part| part.len() == 3 && part.bytes().all(|byte| byte.is_ascii_digit()))
            || decimals.contains(',')
        {
            return None;
        }
        ungrouped = body.replace(',', "");
        ungrouped.as_str()
    } else {
        body
    };
    let value = if percent {
        let (mantissa, exponent) = match body.split_once(['e', 'E']) {
            Some((mantissa, exponent)) => (mantissa, exponent.parse::<i32>().ok()?.checked_sub(2)?),
            None => (body, -2),
        };
        // Parse the final decimal once to preserve exact numeric criteria such as ３５％.
        format!("{mantissa}e{exponent}").parse::<f64>().ok()?
    } else {
        body.parse::<f64>().ok()?
    };
    value.is_finite().then_some(value)
}

fn range(value: Operand) -> Result<Area, CalculationError> {
    match value {
        Operand::Reference(area) => Ok(area),
        Operand::Scalar(Value::Error(error)) => Err(error),
        Operand::Scalar(_) => Err(CalculationError::Ref),
    }
}

impl Calculation {
    pub(in crate::independent_calc) fn conditional_aggregate(
        &mut self,
        sheet: usize,
        aggregate: Aggregate,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let area = match range(self.operand(sheet, &args[0], depth)?) {
            Ok(area) => area,
            Err(error) => return Ok(Value::Error(error)),
        };
        let criterion = Criterion::parse(self.eval(sheet, &args[1], depth)?);
        let value_area = if let Some(argument) = args.get(2) {
            let values = match range(self.operand(sheet, argument, depth)?) {
                Ok(values) => values,
                Err(error) => return Ok(Value::Error(error)),
            };
            match values.offset(0, 0, area.height(), area.width()) {
                Ok(mapped) => Some(mapped),
                Err(error) => return Ok(Value::Error(error)),
            }
        } else {
            None
        };
        let counting = matches!(aggregate, Aggregate::Count);
        let mut count = 0.0;
        let mut total = AggregateState::default();
        let mut occupied = self.sparse_cells(area)?;
        let kind = if counting {
            ReadKind::Criterion
        } else {
            ReadKind::Aggregate
        };
        self.record_area_read(value_area.unwrap_or(area), kind);
        if let Some(cells) = &mut occupied {
            if criterion.matches(&Value::Blank, self, depth)? {
                if counting {
                    count += (area.count() - cells.len() as u64) as f64;
                } else if let Some(output) = value_area {
                    let listed = self.sparse_cells(output)?.expect("same whole-axis extent");
                    cells.extend(
                        listed
                            .into_iter()
                            .map(|address| output.map_address(area, address)),
                    );
                    cells.sort_unstable();
                    cells.dedup();
                }
            }
        }
        for address in area.cells_with(occupied) {
            let destination =
                value_area.map_or(address, |target| area.map_address(target, address));
            let value = self.cell(address, depth)?;
            if !criterion.matches(&value, self, depth)? {
                continue;
            }
            if counting {
                count += 1.0;
            } else {
                if destination == address && matches!(value, Value::Error(_)) {
                    continue;
                }
                let value = if destination == address {
                    value
                } else {
                    self.cell(destination, depth)?
                };
                if let Err(error) = total.record(aggregate, value, true) {
                    return Ok(Value::Error(error));
                }
            }
        }
        Ok(if counting {
            numeric_result(count)
        } else {
            total.finish(aggregate)
        })
    }

    pub(in crate::independent_calc) fn multi_criteria_aggregate(
        &mut self,
        sheet: usize,
        aggregate: Aggregate,
        value: Option<&Expr>,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        let value_area = if let Some(value) = value {
            match range(self.operand(sheet, value, depth)?) {
                Ok(area) => Some(area),
                Err(error) => return Ok(Value::Error(error)),
            }
        } else {
            None
        };
        let mut criteria: Vec<(Area, Criterion)> = Vec::with_capacity(args.len() / 2);
        let mut invalid_range = None;
        for pair in args.chunks_exact(2) {
            let area = match range(self.operand(sheet, &pair[0], depth)?) {
                Ok(area) => area,
                Err(error) => {
                    invalid_range = Some(error);
                    break;
                }
            };
            if let Some(base) = value_area.or_else(|| criteria.first().map(|(area, _)| *area)) {
                if (base.height(), base.width()) != (area.height(), area.width()) {
                    invalid_range = Some(CalculationError::Value);
                    break;
                }
            }
            let criterion = Criterion::parse(self.eval(sheet, &pair[1], depth)?);
            criteria.push((area, criterion));
        }

        // Nested criterion expressions finish before validated ranges become visible.
        // A later invalid range still leaves the validated prefix visible.
        for (area, _) in &criteria {
            self.record_area_read(*area, ReadKind::Criterion);
        }
        if let Some(error) = invalid_range {
            return Ok(Value::Error(error));
        }
        let base = value_area.unwrap_or(criteria[0].0);
        let mut occupied = self.sparse_cells(base)?;
        if let Some(area) = value_area {
            self.record_area_read(area, ReadKind::Aggregate);
        }
        let mut count = 0.0;
        if let Some(cells) = &mut occupied {
            for (area, _) in &criteria {
                if *area != base {
                    let listed = self.sparse_cells(*area)?.expect("same whole-axis extent");
                    cells.extend(
                        listed
                            .into_iter()
                            .map(|address| area.map_address(base, address)),
                    );
                }
            }
            cells.sort_unstable();
            cells.dedup();
            if value_area.is_none() {
                let mut blank_matches = true;
                for (_, criterion) in &criteria {
                    if !criterion.matches(&Value::Blank, self, depth)? {
                        blank_matches = false;
                        break;
                    }
                }
                if blank_matches {
                    count = (base.count() - cells.len() as u64) as f64;
                }
            }
        }

        let mut total = AggregateState::default();
        'positions: for address in base.cells_with(occupied) {
            for (area, criterion) in &criteria {
                let candidate = self.cell(base.map_address(*area, address), depth)?;
                if !criterion.matches(&candidate, self, depth)? {
                    continue 'positions;
                }
            }
            if value_area.is_none() {
                count += 1.0;
            } else if let Err(error) = total.record(aggregate, self.cell(address, depth)?, true) {
                return Ok(Value::Error(error));
            }
        }
        Ok(if value_area.is_none() {
            numeric_result(count)
        } else {
            total.finish(aggregate)
        })
    }
}
