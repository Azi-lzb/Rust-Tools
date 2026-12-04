use super::{numeric_result, Area, ArrayCell, ArrayOrigin, CalculationError, ProductValues, Value};

#[derive(Clone, Copy)]
struct Bounds {
    top: usize,
    left: usize,
    bottom: usize,
    right: usize,
}

impl Bounds {
    fn full((height, width): (usize, usize)) -> Self {
        Self {
            top: 0,
            left: 0,
            bottom: height,
            right: width,
        }
    }

    fn include(&mut self, (top, left): (usize, usize), (bottom, right): (usize, usize)) {
        self.top = self.top.min(top);
        self.left = self.left.min(left);
        self.bottom = self.bottom.max(bottom);
        self.right = self.right.max(right);
    }

    fn intersect(&mut self, other: Self) {
        self.top = self.top.max(other.top);
        self.left = self.left.max(other.left);
        self.bottom = self.bottom.min(other.bottom);
        self.right = self.right.min(other.right);
    }

    fn covers(&self, (height, width): (usize, usize)) -> bool {
        self.top == 0 && self.left == 0 && self.bottom == height && self.right == width
    }

    fn is_empty(&self) -> bool {
        self.top >= self.bottom || self.left >= self.right
    }

    fn contains(&self, row: usize, col: usize) -> bool {
        (self.top..self.bottom).contains(&row) && (self.left..self.right).contains(&col)
    }

    fn overlaps(&self, other: &Self) -> bool {
        self.top < other.bottom
            && other.top < self.bottom
            && self.left < other.right
            && other.left < self.right
    }

    fn single_position(&self, width: usize) -> Option<usize> {
        (self.top + 1 == self.bottom && self.left + 1 == self.right)
            .then(|| self.top * width + self.left)
    }
}

fn source_support(cell: &ArrayCell) -> bool {
    cell.sourced || matches!(cell.value, Value::Number(number) if number != 0.0)
}

fn active(cell: &ArrayCell) -> bool {
    source_support(cell) || matches!(cell.value, Value::Error(_))
}

fn occupied_bounds(factor: &ProductValues, supports: impl Fn(&ArrayCell) -> bool) -> Bounds {
    let (height, width) = factor.shape();
    let mut bounds = Bounds {
        top: height,
        left: width,
        bottom: 0,
        right: 0,
    };
    for (index, _) in factor.entries().filter(|(_, cell)| supports(cell)) {
        let (row, col) = (index / width, index % width);
        bounds.include((row, col), (row + 1, col + 1));
    }
    if let ProductValues::Sparse {
        defaults, entries, ..
    } = factor
    {
        // A supported default fills its tile except at explicit inactive cells.
        // Start from each edge and stop at the first supported cell.
        let present = |row: usize, col: usize| {
            let index = row * width + col;
            entries
                .binary_search_by_key(&index, |(at, _)| *at)
                .map_or(true, |entry| supports(&entries[entry].1))
        };
        for (rows, cols, _) in defaults
            .tiles((height, width))
            .filter(|(_, _, cell)| supports(cell))
        {
            let row_has_cell = |row: &usize| cols.clone().any(|col| present(*row, col));
            let col_has_cell = |col: &usize| rows.clone().any(|row| present(row, *col));
            let Some(top) = rows.clone().find(row_has_cell) else {
                continue;
            };
            let bottom = rows.clone().rev().find(row_has_cell).unwrap();
            let left = cols.clone().find(col_has_cell).unwrap();
            let right = cols.rev().find(col_has_cell).unwrap();
            bounds.include((top, left), (bottom + 1, right + 1));
        }
    }
    bounds
}

fn numeric_source_start(factor: &ProductValues, position: usize, length: usize) -> Option<usize> {
    if factor.array_cell(position).sourced {
        return None;
    }
    let (start, _) = factor.find_cell(0..length, |cell| cell.sourced)?;
    factor
        .find_cell(start..length, |cell| {
            cell.sourced && !matches!(cell.value, Value::Number(_))
        })
        .is_none()
        .then_some(start)
}

pub(super) fn trailing_numeric_sources(factor: &ProductValues, position: usize) -> bool {
    if position < 2 {
        return false;
    }
    let (height, width) = factor.shape();
    let length = height * width;
    let Some(start) = numeric_source_start(factor, position, length) else {
        return false;
    };
    start < position
        && factor
            .find_cell(start + 1..position, |cell| cell.sourced)
            .is_some()
        && factor
            .find_cell(position + 1..length, |cell| cell.sourced)
            .is_none()
}

pub(super) fn singleton_sourced_error(factors: &[ProductValues]) -> Option<CalculationError> {
    if factors.len() < 2 || matches!(factors, [left, right] if left.shape() == right.shape()) {
        return None;
    }
    let mut first_sourced = None;
    for factor in factors {
        let (height, width) = factor.shape();
        let length = height * width;
        let Some((position, error)) = factor.first_error_where(0, |cell| cell.sourced) else {
            // A range made entirely of generated errors can end evaluation
            // before the later operand with one source-backed cell.
            if first_sourced.is_none()
                && factor.first_error_from(0).is_some()
                && factor.find_cell(0..length, source_support).is_none()
            {
                return None;
            }
            continue;
        };
        first_sourced.get_or_insert(error);
        if factor.first_error_where(0, |cell| !cell.sourced).is_none()
            || factor.find_cell(0..position, |cell| cell.sourced).is_some()
            || factor
                .find_cell(position + 1..length, |cell| cell.sourced)
                .is_some()
        {
            continue;
        }
        return first_sourced;
    }
    None
}

pub(super) fn mismatched_numeric_error(
    factors: &[ProductValues],
    (index, position): (usize, usize),
) -> Option<CalculationError> {
    let first = &factors[index];
    let shape = first.shape();
    if factors.iter().all(|factor| factor.shape() == shape)
        || first.array_cell(position).sourced
        || source_error(first).is_some()
    {
        return None;
    }
    let length = shape.0 * shape.1;
    if first.find_cell(0..length, |cell| cell.sourced).is_some() {
        if first
            .find_cell(0..length, |cell| {
                cell.sourced && !matches!(cell.value, Value::Number(_))
            })
            .is_some()
        {
            return None;
        }
    } else if shape.0 == 1
        || first.find_cell(0..length, source_support).is_some()
        || !(matches!(factors[0], ProductValues::Scalar(_))
            || factors.iter().any(|factor| {
                !matches!(factor, ProductValues::Scalar(_)) && factor.shape() != shape
            }))
    {
        return None;
    }

    Some(first_source_error(&factors[index + 1..]).unwrap_or(CalculationError::Value))
}

fn first_numeric_tail(
    factors: &[ProductValues],
    overlap: &Bounds,
    position: usize,
) -> Option<Value> {
    let [first, following, later @ ..] = factors else {
        return None;
    };
    let (height, width) = first.shape();
    let shape = (height, width);
    let length = height * width;
    let source = numeric_source_start(first, position, length)?;
    first.find_cell(source.max(position) + 1..length, |cell| cell.sourced)?;
    let bounds = occupied_bounds(following, source_support);
    if bounds.is_empty()
        || following
            .first_error_where(0, |cell| !cell.sourced)
            .is_none()
    {
        return None;
    }
    if height == 1 {
        // On one row an entirely generated error ends the source scan.
        if let Some((offset, error)) = later.iter().enumerate().find_map(|(offset, factor)| {
            let (_, error) = factor.first_error_where(0, |cell| !cell.sourced)?;
            factor
                .find_cell(0..length, source_support)
                .is_none()
                .then_some((offset, error))
        }) {
            return Some(Value::Error(
                first_source_error(&factors[1..2 + offset]).unwrap_or(error),
            ));
        }
    }
    if !bounds.covers(shape) {
        return Some(Value::Error(
            first_source_error(&factors[1..]).unwrap_or(CalculationError::Value),
        ));
    }

    full_numeric_tail(factors, overlap)
}

fn full_numeric_tail(factors: &[ProductValues], overlap: &Bounds) -> Option<Value> {
    let (height, width) = factors[0].shape();
    let shape = (height, width);
    let length = height * width;
    let zero_only = |factor: &ProductValues| {
        factor
            .find_cell(0..length, |cell| match cell.value {
                Value::Blank => false,
                Value::Number(number) => number != 0.0,
                _ => true,
            })
            .is_none()
    };
    let outside_first =
        |at: usize| !occupied_bounds(&factors[0], source_support).contains(at / width, at % width);
    let later = &factors[2..];
    let projected = later.iter().enumerate().find_map(|(offset, factor)| {
        let (_, error) = factor.first_error_where(0, |cell| !cell.sourced)?;
        let bounds = occupied_bounds(factor, source_support);
        (!bounds.covers(shape)).then_some((offset, error, bounds.is_empty()))
    });
    if let Some((offset, error, empty)) = projected {
        let projected_index = 2 + offset;
        let zero_before = later[..offset].iter().any(zero_only) && {
            let mut prefix = Bounds::full(shape);
            for factor in &factors[..projected_index] {
                prefix.intersect(occupied_bounds(factor, active));
            }
            prefix.is_empty() || prefix.single_position(width).is_some_and(outside_first)
        };
        // A wholly generated operand usually ends the scan. An earlier zero
        // can skip it and let a later source error take precedence.
        let source_end = if empty && !zero_before {
            projected_index
        } else {
            factors.len()
        };
        if let Some(error) = first_source_error(&factors[1..source_end]) {
            return Some(Value::Error(error));
        }
        if zero_before {
            return Some(Value::Number(0.0));
        }
        return Some(Value::Error(if empty {
            error
        } else {
            CalculationError::Value
        }));
    }
    if later
        .iter()
        .any(|factor| factor.first_error_where(0, |cell| !cell.sourced).is_some())
    {
        return None;
    }

    let point = overlap.single_position(width);
    let valid_point = point.filter(|&at| {
        factors[..2]
            .iter()
            .all(|factor| !matches!(factor.array_cell(at).value, Value::Error(_)))
    });
    if let Some(at) = valid_point {
        // With a single valid coordinate, errors at that coordinate can
        // take precedence over errors elsewhere in the source ranges.
        if let Some(value) = later.iter().find_map(|factor| {
            let cell = factor.array_cell(at);
            (cell.sourced && matches!(cell.value, Value::Error(_))).then(|| cell.value.clone())
        }) {
            return Some(value);
        }
    }

    let gaps_only = overlap.is_empty() || point.is_some_and(outside_first);
    let has_zero = later.iter().any(zero_only);
    if gaps_only || has_zero {
        if let Some(error) = first_source_error(&factors[1..]) {
            return Some(Value::Error(error));
        }
    }
    (has_zero && (gaps_only || valid_point.is_some())).then_some(Value::Number(0.0))
}

fn all_nonzero_numeric(factor: &ProductValues, length: usize) -> bool {
    factor
        .find_cell(
            0..length,
            |cell| !matches!(cell.value, Value::Number(number) if number != 0.0),
        )
        .is_none()
}

fn full_computed_source_error(
    factors: &[ProductValues],
    (height, width): (usize, usize),
    position: usize,
) -> Option<CalculationError> {
    let (first, later) = factors.split_first()?;
    if !first.array_cell(0).sourced {
        return None;
    }
    first.first_error_where(0, |cell| !cell.sourced)?;
    let length = height * width;
    first.find_cell(1..length, |cell| cell.sourced)?;

    let mut numeric = false;
    let mut competing_error = false;
    let mut shared_generated = false;
    let mut earlier_stored = None;
    for factor in later {
        if all_nonzero_numeric(factor, length) {
            numeric = true;
            continue;
        }
        let (at, error) = factor.first_error_from(0)?;
        let sourced = factor.array_cell(at).sourced;
        if factor.first_error_where(0, |cell| !cell.sourced).is_none()
            && (!sourced
                || at >= position
                || factor
                    .find_cell(0..length, |cell| match cell.value {
                        Value::Number(value) => value == 0.0,
                        Value::Error(_) => !cell.sourced,
                        _ => true,
                    })
                    .is_some())
        {
            return None;
        }
        if !competing_error && sourced && at < position {
            earlier_stored = Some(error);
        }
        shared_generated |= !sourced && at == position && source_error(factor).is_some();
        competing_error = true;
    }
    if !competing_error || !numeric {
        return None;
    }
    let stored = source_error(first);
    // Competing first generated errors at the same coordinate can be
    // reached before either operand's later stored error.
    if stored.is_some() && shared_generated && !first.array_cell(position).sourced {
        return first.first_error_from(0).map(|(_, error)| error);
    }
    stored.or(earlier_stored)
}

fn full_numeric_error(
    factors: &[ProductValues],
    (index, position): (usize, usize),
) -> Option<CalculationError> {
    let (first, later) = factors[index..].split_first()?;
    let shape = first.shape();
    let length = shape.0 * shape.1;
    let start = numeric_source_start(first, position, length)?;
    first.find_cell(start + 1..length, |cell| cell.sourced)?;
    if index > 0 && shape.0 > 1 && !occupied_bounds(first, source_support).covers(shape) {
        // A shortened multirow operand can still pick up stored errors
        // beyond an entirely generated range in the later-operand path.
        return None;
    }
    let mut shortened = false;
    let mut stored = None;
    for factor in later {
        let bounds = occupied_bounds(factor, source_support);
        if bounds.is_empty() {
            return stored
                .or_else(|| (shape.0 > 1 && shortened).then_some(CalculationError::Value))
                .or_else(|| factor.first_error_from(0).map(|(_, error)| error));
        }
        shortened |= !bounds.covers(shape);
        stored = stored.or_else(|| source_error(factor));
    }
    if index > 0
        || first
            .find_cell(position + 1..length, |cell| cell.sourced)
            .is_some()
    {
        return None;
    }
    if shortened {
        return Some(stored.unwrap_or(CalculationError::Value));
    }

    let (earliest, error) = factors
        .iter()
        .filter_map(|factor| factor.first_error_from(0))
        .min_by_key(|(at, _)| *at)?;
    if earliest < position {
        if let Some((factor, (at, stored))) = factors[1..]
            .iter()
            .find_map(|factor| Some((factor, factor.first_error_from(0)?)))
        {
            // A sourced error in the first failing tail operand retains its
            // priority at a backed coordinate or before that operand starts.
            if factor.array_cell(at).sourced
                && (factor.array_cell(earliest).sourced
                    || factor.find_cell(0..earliest, |cell| cell.sourced).is_none())
            {
                return Some(stored);
            }
        }
    }
    Some(error)
}

fn stored_error_before_numeric_gap(
    factors: &[ProductValues],
    position: usize,
) -> Option<CalculationError> {
    let (first, later) = factors.split_first()?;
    let ArrayOrigin::Area(area) = first.origin() else {
        return None;
    };
    if position == 0
        || area.spans_axis()
        || !matches!(
            first.array_cell(position).value,
            Value::Error(CalculationError::Div0)
        )
    {
        return None;
    }
    let (height, width) = first.shape();
    let length = height * width;
    if numeric_source_start(first, position, length)? >= position {
        return None;
    }

    let sourced_number = |cell: &ArrayCell| cell.sourced && matches!(cell.value, Value::Number(_));
    let mut numeric_prefix = false;
    let mut stored = None;
    for factor in later {
        if let Some((at, error)) = factor.first_error_from(0) {
            if at >= position
                && error == CalculationError::Div0
                && !factor.array_cell(at).sourced
                && factor
                    .find_cell(0..position, |cell| !sourced_number(cell))
                    .is_none()
                && factor
                    .find_cell(position..length, |cell| {
                        cell.sourced && !sourced_number(cell)
                    })
                    .is_none()
            {
                numeric_prefix = true;
                continue;
            }
            if factor.first_error_where(0, |cell| !cell.sourced).is_some() {
                return None;
            }
            stored.get_or_insert((at, error));
        } else {
            // A later range can preserve the numeric prefix before a shared
            // gap or extend it to the end of the declared range.
            numeric_prefix |= (sourced_number(factor.array_cell(length - 1))
                || factor
                    .find_cell(0..position, |cell| !sourced_number(cell))
                    .is_none())
                && factor
                    .find_cell(0..length, |cell| {
                        !matches!(cell.value, Value::Number(_) | Value::Blank)
                    })
                    .is_none();
        }
    }
    let (at, error) = stored?;
    (numeric_prefix && at < position).then_some(error)
}

fn stored_error_before_competing_ranges(
    factors: &[ProductValues],
    position: usize,
) -> Option<CalculationError> {
    let (first, later) = factors.split_first()?;
    let start = first.array_cell(0);
    if !start.sourced
        || !matches!(start.value, Value::Number(value) if value != 0.0)
        || first.array_cell(position).sourced
    {
        return None;
    }
    let (_, stored) = first.first_error_where(position + 1, |cell| cell.sourced)?;
    let (tail, middle) = later.split_last()?;
    // A stored error at the start of an intervening range can expose the
    // first range's stored error beyond its generated gap.
    if middle.iter().any(|factor| {
        let start = factor.array_cell(0);
        start.sourced && matches!(start.value, Value::Error(_))
    }) {
        return Some(stored);
    }

    // The first stored cell of the terminal range can be reached through
    // generated errors. A usable value before that cell changes the order.
    let (height, width) = tail.shape();
    let (index, cell) = tail.find_cell(0..height * width, |cell| cell.sourced)?;
    if !matches!(cell.value, Value::Error(_))
        || tail
            .find_cell(0..index, |cell| !matches!(cell.value, Value::Error(_)))
            .is_some()
    {
        return None;
    }
    first_source_error(middle).map(|_| stored)
}

fn trailing_partial_overlap(later: &[ProductValues], overlap: &Bounds) -> Option<Value> {
    let [following, remaining @ ..] = later else {
        return None;
    };
    let shape = following.shape();
    let generates_error =
        |factor: &ProductValues| factor.first_error_where(0, |cell| !cell.sourced).is_some();
    let following_generates = generates_error(following);
    let remaining_generate = remaining.iter().any(generates_error);
    if !overlap.is_empty() {
        if overlap.single_position(shape.1).is_some() || !following_generates || remaining_generate
        {
            return None;
        }
        let source = occupied_bounds(following, source_support);
        return (!source.is_empty() && !source.covers(shape))
            .then(|| Value::Error(first_source_error(later).unwrap_or(CalculationError::Value)));
    }
    if !following_generates && !remaining_generate {
        return Some(first_source_error(later).map_or(Value::Number(0.0), Value::Error));
    }
    if shape.0 == 1 {
        return None;
    }

    let mut shortened = false;
    let mut shortened_before_blank = None;
    for factor in later {
        let source = occupied_bounds(factor, source_support);
        let generated = generates_error(factor);
        if source.is_empty() {
            if generated || shortened_before_blank.is_some() {
                return None;
            }
            shortened_before_blank = Some(shortened);
        } else {
            shortened |= generated && !source.covers(shape);
        }
    }
    let shortened_before_blank = shortened_before_blank?;
    Some(match first_source_error(later) {
        Some(error) => Value::Error(error),
        None if shortened_before_blank => Value::Error(CalculationError::Value),
        None => Value::Number(0.0),
    })
}

fn stored_error_after_prefix(
    factors: &[ProductValues],
    overlap: &Bounds,
    (index, position): (usize, usize),
) -> Option<CalculationError> {
    if index == 0 || overlap.is_empty() {
        return None;
    }
    let (preceding, suffix) = factors.split_at(index);
    let [factor, later @ ..] = suffix else {
        return None;
    };
    let shape = factor.shape();
    if shape == (1, 1) {
        return None;
    }
    let cell = factor.array_cell(position);
    let Value::Error(error) = &cell.value else {
        return None;
    };
    if !cell.sourced {
        let stored = source_error(factor)?;
        if occupied_bounds(factor, |cell| cell.sourced).covers(shape) {
            return None;
        }
        let length = shape.0 * shape.1;
        // A generated error can extend beyond the first faulty operand's
        // source rectangle. With only numeric references around it, keep the
        // operand's first stored error within that smaller rectangle.
        let numeric_references = preceding.iter().chain(later).all(|reference| {
            matches!(reference.origin(), ArrayOrigin::Area(_))
                && reference
                    .find_cell(0..length, |cell| {
                        !matches!(
                            (cell.sourced, &cell.value),
                            (true, Value::Number(_)) | (false, Value::Blank)
                        )
                    })
                    .is_none()
        });
        return numeric_references.then_some(stored);
    }
    if later.is_empty() {
        return None;
    }

    let single_point = overlap.single_position(shape.1).is_some_and(|point| {
        position < point
            && preceding.iter().all(|operand| {
                let cell = operand.array_cell(point);
                cell.sourced && matches!(cell.value, Value::Number(_))
            })
    });
    let earlier_gap = || {
        later
            .iter()
            .filter_map(|operand| operand.first_error_from(0).map(|(at, _)| at))
            .min()
            .is_some_and(|earliest| factor.error_follows_source_gap(earliest, position))
    };
    if !single_point && (position == 0 || !earlier_gap()) {
        return None;
    }

    // Generated errors can fill a region whose actual sources cover only
    // part of the declared range. Keep the earlier stored error in that case.
    later
        .iter()
        .any(|operand| {
            operand.first_error_where(0, |cell| !cell.sourced).is_some()
                && !occupied_bounds(operand, source_support).covers(shape)
        })
        .then(|| error.clone())
}

fn generated_error_before_first_source(
    factors: &[ProductValues],
    overlap: &Bounds,
    first_error: (usize, usize),
) -> Option<Value> {
    let (0, position) = first_error else {
        return None;
    };
    let [first, following, _, ..] = factors else {
        return None;
    };
    if overlap.is_empty() {
        return None;
    }
    let (height, width) = first.shape();
    let length = height * width;
    let (start, _) = first.find_cell(0..length, |cell| cell.sourced)?;
    if position >= start
        || first
            .find_cell(start + 1..length, |cell| cell.sourced)
            .is_none()
    {
        return None;
    }

    let mut source = occupied_bounds(first, source_support);
    if source.overlaps(overlap) {
        if overlap.single_position(width).is_some() {
            return None;
        }
        source.intersect(*overlap);
        let point = source.single_position(width)?;
        if !first.array_cell(point).sourced {
            return None;
        }
        // The first operand's actual coverage contracts the common rectangle.
        // At its sole sourced position, a zero or text exposes stored tail errors first.
        return Some(product_at_with_errors(factors, point, |_, remaining| {
            first_source_error(remaining).or_else(|| first_error_in(remaining))
        }));
    }
    if !matches!(
        first.array_cell(overlap.top * width + overlap.left).value,
        Value::Error(_)
    ) {
        return None;
    }

    let generated_only = |factor: &ProductValues| {
        let (_, error) = factor.first_error_from(0)?;
        factor
            .find_cell(0..length, source_support)
            .is_none()
            .then_some(error)
    };
    let later = &factors[1..];
    // The common rectangle only sees generated errors from the first
    // operand. Scan the first operand's sources before considering the tail.
    let error = source_error(first)
        .or_else(|| generated_only(following))
        .or_else(|| first_source_error(later))
        .or_else(|| {
            if height == 1 {
                later.iter().find_map(generated_only)
            } else {
                None
            }
        });
    Some(error.map_or(Value::Number(0.0), Value::Error))
}

fn single_sourced_cell(factor: &ProductValues, length: usize) -> Option<(usize, &ArrayCell)> {
    let (position, cell) = factor.find_cell(0..length, |cell| cell.sourced)?;
    factor
        .find_cell(position + 1..length, |cell| cell.sourced)
        .is_none()
        .then_some((position, cell))
}

fn singleton_reference_product(factors: &[ProductValues], shape: (usize, usize)) -> Option<Value> {
    let (first, later) = factors.split_first()?;
    if !matches!(first.origin(), ArrayOrigin::Area(_)) {
        return None;
    }
    let length = shape.0 * shape.1;
    let (position, cell) = single_sourced_cell(first, length)?;
    if first
        .find_cell(0..length, |cell| {
            !cell.sourced && !matches!(cell.value, Value::Blank)
        })
        .is_some()
    {
        return None;
    }

    let mut clipped = false;
    for factor in later {
        factor.first_error_where(0, |cell| !cell.sourced)?;
        let bounds = occupied_bounds(factor, source_support);
        if bounds.is_empty() {
            return None;
        }
        clipped |= !bounds.covers(shape);
    }
    if let Value::Error(error) = &cell.value {
        return Some(Value::Error(error.clone()));
    }
    if clipped {
        return Some(Value::Error(
            first_source_error(later).unwrap_or(CalculationError::Value),
        ));
    }
    Some(product_at_with_errors(factors, position, |_, remaining| {
        first_source_error(remaining)
    }))
}

fn generated_tail_at_source_point(
    first: &ProductValues,
    later: &[ProductValues],
    point: usize,
    direct_reference: &impl Fn(&ProductValues) -> bool,
    read_prior_range: &mut impl FnMut(Area) -> bool,
) -> Option<Value> {
    let (height, width) = first.shape();
    let length = height * width;
    if first
        .find_cell(0..point, |cell| {
            cell.sourced && !matches!(cell.value, Value::Number(_) | Value::Error(_))
        })
        .is_some()
    {
        return None;
    }

    let outside_sources = height > 1
        && !occupied_bounds(first, |cell| cell.sourced).contains(point / width, point % width);
    let mut reference_seen = false;
    let mut generated_seen = false;
    let mut selected = source_error(first);
    for factor in later {
        let cell = factor.array_cell(point);
        if direct_reference(factor) {
            reference_seen = true;
            match &cell.value {
                Value::Number(_) => {}
                Value::Error(error) => {
                    selected.get_or_insert_with(|| error.clone());
                }
                _ => return None,
            }
            continue;
        }
        let Value::Error(error) = &cell.value else {
            return None;
        };
        if cell.sourced
            || factor
                .find_cell(0..length, |cell| {
                    cell.sourced || !matches!(&cell.value, Value::Error(other) if other == error)
                })
                .is_some()
        {
            return None;
        }
        generated_seen = true;
        // Outside the first operand's source rectangle, a preceding
        // reference defers this error until its own area has already been read.
        if selected.is_none()
            && (!reference_seen
                || !outside_sources
                || matches!(factor.origin(), ArrayOrigin::Area(area) if read_prior_range(area)))
        {
            selected = Some(error.clone());
        }
    }
    (reference_seen && generated_seen).then(|| selected.map_or(Value::Number(0.0), Value::Error))
}

fn ordered_source_point(
    factors: &[ProductValues],
    overlap: &Bounds,
    first_error_in_head: bool,
    read_prior_range: &mut impl FnMut(Area) -> bool,
) -> Option<Value> {
    let [first, following, third, tail @ ..] = factors else {
        return None;
    };
    let shape = first.shape();
    let length = shape.0 * shape.1;
    let point = overlap.single_position(shape.1)?;
    let nonzero = |value: &Value| matches!(value, Value::Number(number) if *number != 0.0);
    let cell = first.array_cell(point);
    let point_error = matches!(cell.value, Value::Error(_));
    let sourced_reference = |factor: &ProductValues| {
        matches!(factor.origin(), ArrayOrigin::Area(_))
            && factor
                .find_cell(0..length, |cell| {
                    !cell.sourced && !matches!(cell.value, Value::Blank)
                })
                .is_none()
    };
    let single_source = |factor: &ProductValues| {
        factor.array_cell(point).sourced
            && factor.find_cell(0..point, |cell| cell.sourced).is_none()
            && factor
                .find_cell(point + 1..length, |cell| cell.sourced)
                .is_none()
    };
    let later = &factors[1..];
    let direct_reference =
        |factor: &ProductValues| single_source(factor) && sourced_reference(factor);
    let has_single_reference = || later.iter().any(&direct_reference);
    if first_error_in_head
        && cell.sourced
        && matches!(cell.value, Value::Number(0.0))
        && first.first_error_from(0).is_some_and(|(index, error)| {
            error == CalculationError::Div0 && !first.array_cell(index).sourced
        })
        && later.iter().all(|factor| {
            factor.array_cell(point).sourced
                && factor.first_error_where(0, |cell| !cell.sourced).is_none()
        })
    {
        // A sourced zero at the shared point leaves only storage-backed
        // errors in operand order. Division errors in the gaps do not win.
        return Some(first_source_error(factors).map_or(Value::Number(0.0), Value::Error));
    }
    if first_error_in_head
        && first.array_cell(0).sourced
        && first.first_error_where(0, |cell| !cell.sourced).is_some()
        && occupied_bounds(first, source_support).covers(shape)
        && clipped_tail_with_single_reference(later, shape, &direct_reference)
    {
        return Some(Value::Error(
            first_source_error(factors).unwrap_or(CalculationError::Value),
        ));
    }
    if !cell.sourced {
        if !point_error {
            return None;
        }
        let (start, _) = first.find_cell(0..point, |cell| cell.sourced)?;
        first.find_cell(start + 1..point, |cell| cell.sourced)?;
        if first
            .find_cell(point + 1..length, |cell| cell.sourced)
            .is_some()
        {
            return None;
        }
        let generated = generated_tail_at_source_point(
            first,
            later,
            point,
            &direct_reference,
            read_prior_range,
        );
        if generated.is_some() || start != 0 || !has_single_reference() {
            return generated;
        }
        // Otherwise read the stored errors in operand order when the first
        // operand has a source at its origin.
        return first_source_error(factors).map(Value::Error);
    }
    if !(nonzero(&cell.value) || (first_error_in_head && point_error)) {
        return None;
    }
    let point_product = || {
        product_at_with_errors(factors, point, |_, remaining| {
            first_source_error(remaining).or_else(|| first_error_in(remaining))
        })
    };
    let head_error = first_error_in_head
        .then(|| first.first_error_where(0, |cell| cell.sourced))
        .flatten();
    if !first_error_in_head || head_error.is_some() {
        if head_error.is_none()
            && (!has_single_reference()
                || first
                    .find_cell(0..length, |cell| {
                        !matches!(
                            (cell.sourced, &cell.value),
                            (true, Value::Number(_)) | (false, Value::Blank)
                        )
                    })
                    .is_some())
        {
            return None;
        }

        let mut generated = false;
        let mut clipped = false;
        for (index, factor) in later.iter().enumerate() {
            let Some((_, error)) = factor.first_error_where(0, |cell| !cell.sourced) else {
                continue;
            };
            generated = true;
            if factor.find_cell(0..length, |cell| cell.sourced).is_none() {
                if let Some((_, error)) = head_error {
                    return Some(Value::Error(error));
                }
                if later[..index].iter().any(|earlier| {
                    earlier.first_error_where(0, |cell| !cell.sourced).is_some()
                        && single_sourced_cell(earlier, length)
                            .is_some_and(|(_, cell)| matches!(cell.value, Value::Number(_)))
                }) {
                    // A computed singleton has its own tail and prior-read rules,
                    // including when its numeric source is outside the common point.
                    return None;
                }
                // An entirely generated operand ends the source scan.
                return Some(Value::Error(
                    first_source_error(&later[..index]).unwrap_or(error),
                ));
            } else if !occupied_bounds(factor, source_support).covers(shape) {
                if let Some((_, error)) = head_error {
                    return Some(Value::Error(error));
                }
                clipped = true;
            }
        }
        if clipped {
            return Some(Value::Error(
                first_source_error(later).unwrap_or(CalculationError::Value),
            ));
        }
        if point_error {
            let ArrayOrigin::Area(area) = first.origin() else {
                return None;
            };
            if !generated || !has_single_reference() {
                return None;
            }
            if let Some((position, error)) = head_error {
                // A prior read can expose an earlier stored error across the row
                // boundary before the calculation reaches the common coordinate.
                if position < point
                    && position % shape.1 > point % shape.1
                    && read_prior_range(area)
                {
                    return Some(Value::Error(error));
                }
            }
            return Some(cell.value.clone());
        }
        return (generated && (head_error.is_none() || has_single_reference())).then(point_product);
    }

    // With a complete computed range before a sole stored zero, the cell
    // at the common coordinate decides whether the product is zero or an error.
    if matches!(third.get(point), Value::Number(0.0))
        && sourced_reference(third)
        && single_source(third)
        && following
            .first_error_where(0, |cell| !cell.sourced)
            .is_some()
        && source_error(following).is_some()
        && occupied_bounds(following, source_support).covers(shape)
        && tail
            .iter()
            .all(|factor| sourced_reference(factor) && factor.first_error_from(0).is_none())
    {
        return Some(product_at(factors, point));
    }

    // A direct single-cell source after a numeric reference prefix establishes
    // the common coordinate before any of the later array expressions.
    let mut earlier = factors[1..].iter();
    loop {
        let factor = earlier.next()?;
        if !sourced_reference(factor) {
            return None;
        }
        if !matches!(factor.get(point), Value::Error(_)) && single_source(factor) {
            break;
        }
        if !nonzero(factor.get(point)) {
            return None;
        }
    }

    if let Some(factor) = factors.iter().find(|factor| !nonzero(factor.get(point))) {
        let cell = factor.array_cell(point);
        if !cell.sourced
            && matches!(cell.value, Value::Error(_))
            && !occupied_bounds(factor, source_support).covers(shape)
        {
            if let Some(error) = source_error(factor) {
                return Some(Value::Error(error));
            }
        }
    }
    Some(point_product())
}

fn clipped_tail_with_single_reference(
    later: &[ProductValues],
    shape: (usize, usize),
    direct_reference: &impl Fn(&ProductValues) -> bool,
) -> bool {
    let mut reference = false;
    let mut clipped = false;
    for factor in later {
        if direct_reference(factor) {
            if reference {
                return false;
            }
            reference = true;
        } else if factor.first_error_where(0, |cell| !cell.sourced).is_some() {
            let bounds = occupied_bounds(factor, source_support);
            if clipped || bounds.is_empty() || bounds.covers(shape) {
                return false;
            }
            clipped = true;
        } else if !all_nonzero_numeric(factor, shape.0 * shape.1) {
            return false;
        }
    }
    reference && clipped
}

fn error_after_rectangular_read(
    factors: &[ProductValues],
    overlap: &Bounds,
    read_prior_range: &mut impl FnMut(Area) -> bool,
) -> Option<CalculationError> {
    let [head, following, remaining @ ..] = factors else {
        return None;
    };
    let ArrayOrigin::Area(area) = head.origin() else {
        return None;
    };
    let (height, width) = head.shape();
    if area.spans_axis() || height < 3 || width < 2 {
        return None;
    }
    let implicit = head.array_cell(0);
    if implicit.sourced || matches!(implicit.value, Value::Blank) {
        return None;
    }
    let length = height * width;
    let (start, source) = head.find_cell(0..length, |cell| cell.sourced)?;
    let (row, col) = (start / width, start % width);
    let head_bounds = occupied_bounds(head, |cell| cell.sourced);
    if head_bounds.bottom <= row + 2
        || head_bounds.left == col
        || head
            .find_cell(
                (head_bounds.bottom - 1) * width..(head_bounds.bottom - 1) * width + col,
                |cell| cell.sourced,
            )
            .is_some()
        || !factors[1..].iter().any(|factor| {
            factor
                .first_error_where(0, |cell| cell.sourced)
                .is_some_and(|(at, _)| at < start)
        })
    {
        return None;
    }

    // A prior rectangle read can retain the starting column for subsequent
    // rows. Explicit cells to its left still count toward the source bounds.
    let projected = (row + 1..head_bounds.bottom).find_map(|r| {
        let (at, cell) = head.find_cell(r * width + col..(r + 1) * width, |cell| {
            cell.sourced && matches!(cell.value, Value::Error(_))
        })?;
        let Value::Error(error) = &cell.value else {
            return None;
        };
        Some((at, error.clone()))
    });
    let candidate = if let Some((at, error)) = projected {
        let sourced_following = occupied_bounds(following, |cell| cell.sourced);
        if !sourced_following.contains(at / width, at % width)
            || matches!(implicit.value, Value::Error(_))
            || (matches!(source.value, Value::Error(_))
                && matches!(following.array_cell(start).value, Value::Number(0.0))
                && following.array_cell(start).sourced)
            || overlap.single_position(width).is_some_and(|point| {
                matches!(head.array_cell(point).value, Value::Error(_))
                    && factors[1..]
                        .iter()
                        .any(|factor| matches!(factor.array_cell(point).value, Value::Error(_)))
            })
        {
            return None;
        }
        error
    } else {
        let (at, error) = following.first_error_where(0, |cell| cell.sourced)?;
        if matches!(source.value, Value::Error(_))
            || !head_bounds.contains(at / width, at % width)
            || (matches!(implicit.value, Value::Number(value) if value != 0.0)
                && remaining.iter().any(|factor| {
                    factor
                        .first_error_where(0, |cell| cell.sourced)
                        .is_some_and(|(other, _)| other < at)
                }))
        {
            return None;
        }
        error
    };
    read_prior_range(area).then_some(candidate)
}

fn stored_error_before_generated_tail(factors: &[ProductValues]) -> Option<CalculationError> {
    let (tail, prefix) = factors.split_last()?;
    let first = tail.array_cell(0);
    if first.sourced || !matches!(first.value, Value::Error(_)) {
        return None;
    }
    // A reference prefix can retain its first stored error when the tail
    // starts with a generated error. Computed prefixes have their own rules.
    let length = tail.shape().0 * tail.shape().1;
    if prefix.iter().any(|factor| {
        !matches!(factor.origin(), ArrayOrigin::Area(_))
            || factor
                .find_cell(0..length, |cell| {
                    !cell.sourced && !matches!(cell.value, Value::Blank)
                })
                .is_some()
    }) {
        return None;
    }
    source_error(prefix.first()?)
}

pub(super) fn resolve_errors(
    factors: &[ProductValues],
    mut read_prior_range: impl FnMut(Area) -> bool,
    first_error: (usize, usize),
) -> Option<Value> {
    let (height, width) = factors[0].shape();
    if factors
        .iter()
        .any(|factor| factor.shape() != (height, width))
    {
        return None;
    }
    if let Some(value) = singleton_reference_product(factors, (height, width)) {
        return Some(value);
    }
    if first_error.0 == 0 {
        if let Some(error) = stored_error_before_generated_tail(factors) {
            return Some(Value::Error(error));
        }
    }
    let empty_prefix = height > 1
        && factors[..first_error.0]
            .iter()
            .any(|factor| factor.find_cell(0..height * width, active).is_none());
    let mut overlap = Bounds::full((height, width));
    let mut prefix_intersects = false;
    for (index, factor) in factors.iter().enumerate() {
        if index == first_error.0 {
            prefix_intersects = true;
        }
        overlap.intersect(occupied_bounds(factor, active));
        if overlap.is_empty() {
            break;
        }
    }
    if first_error.0 == 0 {
        if let Some(error) = error_after_rectangular_read(factors, &overlap, &mut read_prior_range)
        {
            return Some(Value::Error(error));
        }
    }
    if overlap.is_empty() && first_error.0 == 0 {
        if let Some(value) =
            disjoint_computed_result(factors, (height, width), &mut read_prior_range)
        {
            return Some(value);
        }
    }
    if height > 1 && !prefix_intersects {
        let (factor, later) = factors[first_error.0..].split_first()?;
        let length = height * width;
        if let ArrayOrigin::Area(area) = factor.origin() {
            let wholly_generated = !area.spans_axis()
                && factor
                    .find_cell(0..length, |cell| {
                        cell.sourced || !matches!(cell.value, Value::Error(_))
                    })
                    .is_none();
            if wholly_generated
                && !later
                    .iter()
                    .any(|factor| factor.first_error_where(0, |cell| !cell.sourced).is_some())
            {
                // A multirow prefix has already lost its common coverage.
                // Only a prior read exposes this entirely generated operand.
                let error = if read_prior_range(area) {
                    factor.first_error_from(0).map(|(_, error)| error)
                } else {
                    first_source_error(later)
                };
                return Some(error.map_or(Value::Number(0.0), Value::Error));
            }
        }
    }
    if let Some(error) = stored_error_after_prefix(factors, &overlap, first_error) {
        return Some(Value::Error(error));
    }
    if let Some(value) =
        ordered_source_point(factors, &overlap, first_error.0 == 0, &mut read_prior_range)
    {
        return Some(value);
    }
    if first_error.0 == 0 {
        if let Some(error) = stored_error_before_numeric_gap(factors, first_error.1) {
            return Some(Value::Error(error));
        }
    }
    if overlap.covers((height, width)) {
        if first_error.0 == 0 {
            if let Some(error) = full_computed_source_error(factors, (height, width), first_error.1)
                .or_else(|| stored_error_before_competing_ranges(factors, first_error.1))
            {
                return Some(Value::Error(error));
            }
        }
        if let Some(error) = full_numeric_error(factors, first_error) {
            return Some(Value::Error(error));
        }
    } else if first_error.0 == 0 {
        let value = if trailing_numeric_sources(&factors[0], first_error.1) {
            trailing_partial_overlap(&factors[1..], &overlap)
        } else {
            first_numeric_tail(factors, &overlap, first_error.1)
        };
        if let Some(value) = value {
            return Some(value);
        }
    }
    if let Some(value) = generated_error_before_first_source(factors, &overlap, first_error) {
        return Some(value);
    }
    if first_error.0 > 0 && !empty_prefix {
        if let Some(value) = later_numeric_result(factors, &overlap, first_error, prefix_intersects)
        {
            return Some(value);
        }
    }
    if let Some(value) = singleton_numeric(
        factors,
        &overlap,
        (height, width),
        first_error,
        prefix_intersects,
        read_prior_range,
    ) {
        return Some(value);
    }
    if empty_prefix {
        return Some(
            first_source_error(&factors[first_error.0..]).map_or(Value::Number(0.0), Value::Error),
        );
    }
    if overlap.is_empty() {
        return disjoint_errors(factors, first_error.0, first_error.1, height * width);
    }
    if let Some(position) = overlap.single_position(width) {
        return single_cell(factors, overlap, (height, width), position);
    }
    multiple_cells(
        factors,
        (height, width),
        overlap.covers((height, width)),
        first_error,
    )
}

fn singleton_numeric(
    factors: &[ProductValues],
    overlap: &Bounds,
    (height, width): (usize, usize),
    (first, error_position): (usize, usize),
    prefix_intersects: bool,
    mut read_empty_range: impl FnMut(Area) -> bool,
) -> Option<Value> {
    let factor = &factors[first];
    let length = height * width;
    if factor.array_cell(error_position).sourced {
        return None;
    }
    let (position, cell) = single_sourced_cell(factor, length)?;
    if !matches!(cell.value, Value::Number(_)) {
        return None;
    }
    let later = &factors[first + 1..];
    if first != 0 {
        // Look at the tail in operand order even when generated values span
        // the full shape. Earlier rectangles determine the fallback.
        let fallback = if prefix_intersects {
            Value::Error(CalculationError::Value)
        } else {
            Value::Number(0.0)
        };
        let error =
            later_numeric_source_error(factor, later, error_position, Some(&mut read_empty_range));
        return Some(error.map_or(fallback, Value::Error));
    }
    if overlap.covers((height, width)) {
        return match later_errors(later, (height, width)) {
            LaterErrors::Full => Some(product_at_with_errors(factors, position, |_, remaining| {
                first_source_error(remaining)
            })),
            LaterErrors::Shortened(error) => error.map(Value::Error),
        };
    }
    if later
        .iter()
        .any(|factor| factor.first_error_where(0, |cell| !cell.sourced).is_some())
    {
        return Some(mixed_singleton_numeric(
            factors,
            overlap,
            (height, width),
            position,
            read_empty_range,
        ));
    }
    if overlap.contains(position / width, position % width) {
        return Some(product_at(factors, position));
    }
    let error = later.iter().find_map(|factor| factor.first_error_from(0));
    Some(error.map_or(Value::Number(0.0), |(_, error)| Value::Error(error)))
}

fn mixed_singleton_numeric(
    factors: &[ProductValues],
    overlap: &Bounds,
    shape: (usize, usize),
    position: usize,
    mut read_empty_range: impl FnMut(Area) -> bool,
) -> Value {
    let (height, width) = shape;
    let (row, col) = (position / width, position % width);
    let later = &factors[1..];
    let mut reachable = true;
    let mut preceding_error = None;
    for factor in later {
        let bounds = occupied_bounds(factor, source_support);
        if !bounds.covers(shape) {
            if let Some((_, error)) = factor.first_error_where(0, |cell| !cell.sourced) {
                if bounds.is_empty() {
                    // A matching earlier range read can retain the generated
                    // error from these blanks outside the selected position.
                    if height == 1
                        || reachable
                        || matches!(factor.origin(), ArrayOrigin::Area(area) if read_empty_range(area))
                    {
                        return Value::Error(preceding_error.unwrap_or(error));
                    }
                }
                return first_source_error(later).map_or_else(
                    || {
                        if reachable {
                            Value::Error(CalculationError::Value)
                        } else {
                            Value::Number(0.0)
                        }
                    },
                    Value::Error,
                );
            }
        }
        if preceding_error.is_none() {
            preceding_error = source_error(factor);
        }
        reachable &= bounds.contains(row, col);
    }
    if overlap.contains(row, col) {
        return product_at_with_errors(factors, position, |_, remaining| {
            first_source_error(remaining)
        });
    }
    first_source_error(later).map_or(Value::Number(0.0), Value::Error)
}

fn first_source_error(factors: &[ProductValues]) -> Option<CalculationError> {
    factors.iter().find_map(source_error)
}

fn source_error(factor: &ProductValues) -> Option<CalculationError> {
    factor
        .first_error_where(0, |cell| cell.sourced)
        .map(|(_, error)| error)
}

fn disjoint_computed_result(
    factors: &[ProductValues],
    shape: (usize, usize),
    read_prior_range: &mut impl FnMut(Area) -> bool,
) -> Option<Value> {
    let (first, later) = factors.split_first()?;
    first.first_error_where(0, |cell| !cell.sourced)?;
    let length = shape.0 * shape.1;
    let (start, _) = first.find_cell(0..length, |cell| cell.sourced)?;
    first.find_cell(start + 1..length, |cell| cell.sourced)?;

    if let Some(error) = source_error(first) {
        return Some(Value::Error(error));
    }
    let mut shared_sources = occupied_bounds(first, source_support);
    let mut computed = false;
    let mut clipped = false;
    for factor in later {
        if let Some(error) = source_error(factor) {
            return Some(Value::Error(error));
        }
        let bounds = occupied_bounds(factor, source_support);
        if let Some((_, error)) = factor.first_error_where(0, |cell| !cell.sourced) {
            computed = true;
            if bounds.is_empty() {
                // On a multirow range, a prefix with no common source skips
                // a wholly generated operand until its area has been read.
                let reachable = shape.0 == 1
                    || !shared_sources.is_empty()
                    || matches!(factor.origin(), ArrayOrigin::Area(area) if read_prior_range(area));
                if reachable {
                    return Some(Value::Error(error));
                }
                continue;
            }
            shared_sources.intersect(bounds);
            clipped |= !shared_sources.is_empty() && !bounds.covers(shape);
        } else {
            shared_sources.intersect(bounds);
        }
    }
    computed.then_some(if clipped {
        Value::Error(CalculationError::Value)
    } else {
        Value::Number(0.0)
    })
}

fn disjoint_errors(
    factors: &[ProductValues],
    first_factor: usize,
    position: usize,
    length: usize,
) -> Option<Value> {
    let factor = &factors[first_factor];
    // A generated error before an existing cell can be skipped when the
    // operands have no common support. Errors produced by stored zeroes
    // and errors after the last stored cell follow the ordinary path.
    if factor.array_cell(position).sourced
        || factor
            .find_cell(position + 1..length, |cell| cell.sourced)
            .is_none()
    {
        return None;
    }
    if let Some((_, error)) = factor.first_error_where(position + 1, |cell| cell.sourced) {
        return Some(Value::Error(error));
    }

    // Region order with several computed defaults and no source error
    // in the first failing operand still depends on the later operands.
    let later = &factors[first_factor + 1..];
    if later
        .iter()
        .any(|factor| factor.first_error_where(0, |cell| !cell.sourced).is_some())
    {
        return None;
    }
    let error = later.iter().find_map(|factor| factor.first_error_from(0));
    Some(error.map_or(Value::Number(0.0), |(_, error)| Value::Error(error)))
}

fn multiple_cells(
    factors: &[ProductValues],
    (height, width): (usize, usize),
    full_overlap: bool,
    (first_factor, position): (usize, usize),
) -> Option<Value> {
    if full_overlap && !factors[first_factor].array_cell(position).sourced {
        if let Some(error) = full_overlap_error(&factors[first_factor..], (height, width), position)
        {
            return Some(Value::Error(error));
        }
    }

    let mut earliest_later = height * width;
    let mut selected = None;
    for factor in factors.iter().rev() {
        let Some((position, error)) = factor.first_error_from(0) else {
            continue;
        };
        if factor.error_follows_source_gap(earliest_later, position) {
            if let Some((_, error)) = factor.first_error_from(position + 1) {
                selected = Some(error);
            }
        } else {
            selected = Some(error);
        }
        earliest_later = earliest_later.min(position);
    }
    selected.map(Value::Error)
}

fn later_numeric_result(
    factors: &[ProductValues],
    overlap: &Bounds,
    (index, position): (usize, usize),
    prefix_intersects: bool,
) -> Option<Value> {
    let (first, later) = factors[index..].split_first()?;
    let shape = first.shape();
    let length = shape.0 * shape.1;
    if first.array_cell(position).sourced {
        return None;
    }
    let (source, _) = first.find_cell(0..length, |cell| cell.sourced)?;
    first.find_cell(source + 1..length, |cell| cell.sourced)?;
    if first
        .find_cell(source..length, |cell| {
            cell.sourced && !matches!(cell.value, Value::Number(_))
        })
        .is_some()
    {
        return None;
    }
    if !prefix_intersects || !occupied_bounds(first, source_support).covers(shape) {
        let error = later_numeric_source_error(first, later, position, None);
        let fallback = if prefix_intersects {
            Value::Error(CalculationError::Value)
        } else {
            Value::Number(0.0)
        };
        return Some(error.map_or(fallback, Value::Error));
    }

    if later.is_empty() {
        return None;
    }
    let mut later_bounds = Bounds::full(shape);
    let mut first_empty = None;
    let mut first_sourced_error = None;
    let mut shortened_with_generated_error = false;
    for factor in later {
        let bounds = occupied_bounds(factor, source_support);
        if bounds.is_empty() && first_empty.is_none() {
            let generates_error = factor.first_error_from(0).is_some();
            first_empty = Some((generates_error, first_sourced_error.clone()));
        }
        if !bounds.covers(shape) && !shortened_with_generated_error {
            shortened_with_generated_error =
                factor.first_error_where(0, |cell| !cell.sourced).is_some();
        }
        first_sourced_error = first_sourced_error.or_else(|| source_error(factor));
        later_bounds.intersect(bounds);
    }

    if later_bounds.covers(shape) {
        return first_sourced_error
            .and_then(|error| earlier_later_error(later, position, error))
            .map(Value::Error);
    }
    let (_, original_error) = first.first_error_from(position)?;
    if later_bounds.is_empty() {
        let error = match first_empty {
            Some((true, before_empty)) => Some(before_empty.unwrap_or(original_error)),
            Some((false, _)) => first_sourced_error,
            None => first_sourced_error.or_else(|| first_error_in(later).map(|_| original_error)),
        };
        return Some(error.map_or(Value::Number(0.0), Value::Error));
    }
    // A generated error extends a shortened tail operand. If only a full
    // operand generates errors, the shortened source still sets the bounds.
    if shortened_with_generated_error {
        return Some(Value::Error(
            first_sourced_error.unwrap_or(CalculationError::Value),
        ));
    }
    if overlap.is_empty() {
        return Some(first_sourced_error.map_or(Value::Number(0.0), Value::Error));
    }
    if let Some(at) = overlap.single_position(shape.1) {
        return Some(product_at_with_errors(factors, at, |factor, remaining| {
            if factor < index {
                return first_sourced_error;
            }
            first_error_in(remaining)
        }));
    }

    let earlier_source_error = later.iter().any(|factor| {
        factor
            .first_error_where(0, |cell| cell.sourced)
            .is_some_and(|(at, _)| at < position)
    });
    Some(Value::Error(if earlier_source_error {
        first_sourced_error.unwrap_or(original_error)
    } else {
        original_error
    }))
}

fn later_numeric_source_error(
    first: &ProductValues,
    later: &[ProductValues],
    position: usize,
    mut read_empty_range: Option<&mut dyn FnMut(Area) -> bool>,
) -> Option<CalculationError> {
    let horizontal = first.shape().0 == 1;
    if !horizontal && read_empty_range.is_none() {
        return first_source_error(later);
    }
    for factor in later {
        if let Some(error) = source_error(factor) {
            return Some(error);
        }
        let Some((_, error)) = factor.first_error_where(0, |cell| !cell.sourced) else {
            continue;
        };
        if !occupied_bounds(factor, source_support).is_empty() {
            continue;
        }
        if let Some(read) = read_empty_range.as_deref_mut() {
            // A reached empty operand retains its own error before any later
            // stored error. On multiple rows this requires a matching read.
            if horizontal || matches!(factor.origin(), ArrayOrigin::Area(area) if read(area)) {
                return Some(error);
            }
        } else if horizontal {
            return first.first_error_from(position).map(|(_, error)| error);
        }
    }
    None
}

fn earlier_later_error(
    later: &[ProductValues],
    position: usize,
    source_error: CalculationError,
) -> Option<CalculationError> {
    let mut first_later_sourced = None;
    let mut cutoff = position;
    for factor in later {
        let Some((at, _)) = factor.first_error_from(0) else {
            continue;
        };
        let sourced = factor.array_cell(at).sourced;
        let first_sourced = *first_later_sourced.get_or_insert(sourced);
        if at < cutoff {
            // An earlier implicit error lowers the cutoff. If the first
            // following error is sourced, a later array can still cross it.
            if first_sourced || sourced {
                return Some(source_error);
            }
            cutoff = at;
        }
    }
    None
}

fn full_overlap_error(
    factors: &[ProductValues],
    shape: (usize, usize),
    position: usize,
) -> Option<CalculationError> {
    let (height, width) = shape;
    let length = height * width;
    let (first, later) = factors.split_first()?;
    if let Some((source, error)) = first.first_error_where(position + 1, |cell| cell.sourced) {
        let only_source = first.find_cell(0..source, |cell| cell.sourced).is_none()
            && first
                .find_cell(source + 1..length, |cell| cell.sourced)
                .is_none();
        // Implicit errors can extend the later operand to its declared bounds.
        if only_source
            || later
                .iter()
                .any(|factor| !occupied_bounds(factor, source_support).covers(shape))
        {
            return Some(error);
        }
        return None;
    }

    let (source, _) = first.find_cell(0..length, |cell| cell.sourced)?;
    first.find_cell((source.max(position) + 1)..length, |cell| cell.sourced)?;
    match later_errors(later, shape) {
        LaterErrors::Full => None,
        LaterErrors::Shortened(error) => error,
    }
}

enum LaterErrors {
    Full,
    Shortened(Option<CalculationError>),
}

fn later_errors(later: &[ProductValues], shape: (usize, usize)) -> LaterErrors {
    let mut reduced = false;
    let mut source_error = None;
    for factor in later {
        let bounds = occupied_bounds(factor, source_support);
        if bounds.is_empty() {
            // When no source-backed values remain, an earlier shortened column
            // or matrix can still leave a value error. A row retains its first
            // implicit error unless a source error already took precedence.
            return LaterErrors::Shortened(
                source_error
                    .or_else(|| (shape.0 > 1 && reduced).then_some(CalculationError::Value)),
            );
        }
        reduced |= !bounds.covers(shape);
        if source_error.is_none() {
            source_error = factor
                .first_error_where(0, |cell| cell.sourced)
                .map(|(_, error)| error);
        }
        if reduced && source_error.is_some() {
            return LaterErrors::Shortened(source_error);
        }
    }
    if reduced {
        LaterErrors::Shortened(Some(CalculationError::Value))
    } else {
        LaterErrors::Full
    }
}

fn single_cell(
    factors: &[ProductValues],
    overlap: Bounds,
    (height, width): (usize, usize),
    position: usize,
) -> Option<Value> {
    // With a fourth matrix factor, the initial occupied column and a
    // trailing occupied row can change how the leading matrix is traversed.
    if factors.len() > 3 && width > 1 {
        let first = &factors[0];
        let length = height * width;
        let next_row = overlap.bottom * width;
        if first
            .find_cell(0..overlap.top * width, |cell| active(cell))
            .is_some_and(|(index, _)| index % width > overlap.left)
            && first
                .find_cell(next_row..length, |cell| active(cell))
                .is_some()
        {
            return None;
        }
    }

    Some(product_at(factors, position))
}

fn product_at(factors: &[ProductValues], position: usize) -> Value {
    product_at_with_errors(factors, position, |_, remaining| first_error_in(remaining))
}

fn first_error_in(factors: &[ProductValues]) -> Option<CalculationError> {
    factors
        .iter()
        .find_map(|factor| factor.first_error_from(0).map(|(_, error)| error))
}

fn product_at_with_errors(
    factors: &[ProductValues],
    position: usize,
    first_error: impl FnOnce(usize, &[ProductValues]) -> Option<CalculationError>,
) -> Value {
    let mut product = 1.0;
    for (index, factor) in factors.iter().enumerate() {
        match factor.get(position) {
            Value::Number(number) if *number != 0.0 => product *= number,
            Value::Error(error) => return Value::Error(error.clone()),
            _ => {
                return first_error(index, &factors[index..])
                    .map_or(Value::Number(0.0), Value::Error);
            }
        }
    }
    numeric_result(product)
}
