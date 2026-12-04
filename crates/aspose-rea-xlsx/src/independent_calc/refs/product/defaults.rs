use anyhow::Result;
use std::{collections::BTreeSet, ops::Range};

pub(in crate::independent_calc::refs) struct Grid<T> {
    rows: Vec<usize>,
    cols: Vec<usize>,
    values: Vec<T>,
}

impl<T> Grid<T> {
    pub(super) fn uniform(value: T) -> Self {
        Self {
            rows: vec![0],
            cols: vec![0],
            values: vec![value],
        }
    }

    pub(super) fn build(
        rows: BTreeSet<usize>,
        cols: BTreeSet<usize>,
        mut evaluate: impl FnMut(usize, usize) -> Result<T>,
    ) -> Result<Self> {
        let mut values = Vec::new();
        for &row in &rows {
            for &col in &cols {
                values.push(evaluate(row, col)?);
            }
        }
        Ok(Self {
            rows: rows.into_iter().collect(),
            cols: cols.into_iter().collect(),
            values,
        })
    }

    pub(super) fn map<U>(self, evaluate: impl Fn(T) -> U) -> Grid<U> {
        Grid {
            rows: self.rows,
            cols: self.cols,
            values: self.values.into_iter().map(evaluate).collect(),
        }
    }

    pub(super) fn add_breaks(&self, rows: &mut BTreeSet<usize>, cols: &mut BTreeSet<usize>) {
        rows.extend(&self.rows);
        cols.extend(&self.cols);
    }

    pub(super) fn row_starts(&self) -> impl Iterator<Item = usize> + '_ {
        self.rows.iter().copied()
    }

    pub(super) fn get(&self, row: usize, col: usize) -> &T {
        let row_band = self.rows.partition_point(|&start| start <= row) - 1;
        let col_band = self.cols.partition_point(|&start| start <= col) - 1;
        &self.values[row_band * self.cols.len() + col_band]
    }

    pub(super) fn tiles(
        &self,
        shape: (usize, usize),
    ) -> impl Iterator<Item = (Range<usize>, Range<usize>, &T)> {
        self.rows.iter().enumerate().flat_map(move |(r, &row)| {
            let bottom = self.rows.get(r + 1).copied().unwrap_or(shape.0);
            self.cols.iter().enumerate().map(move |(c, &col)| {
                let right = self.cols.get(c + 1).copied().unwrap_or(shape.1);
                (
                    row..bottom,
                    col..right,
                    &self.values[r * self.cols.len() + c],
                )
            })
        })
    }
}

impl Grid<f64> {
    pub(super) fn addition_mode(&self) -> AdditionMode {
        let first = self.values[0];
        if self.values.iter().all(|&value| value == first) {
            return AdditionMode::Uniform(first);
        }
        // Store the finest binary unit shared by every nonzero value.
        let exponent =
            self.values
                .iter()
                .filter(|&&value| value != 0.0)
                .try_fold(1023, |smallest, &value| {
                    let bits = value.to_bits();
                    let exponent = ((bits >> 52) & 0x7ff) as i32;
                    let mantissa = (bits & ((1_u64 << 52) - 1)) | (1_u64 << 52);
                    (exponent != 0 && exponent != 0x7ff).then(|| {
                        smallest.min(exponent - 1023 - 52 + mantissa.trailing_zeros() as i32)
                    })
                });
        if let Some(exponent) = exponent.filter(|&value| value >= -1022) {
            let unit = f64::from_bits(((exponent + 1023) as u64) << 52);
            let maximum = self
                .values
                .iter()
                .map(|value| value.abs() / unit)
                .fold(0.0, f64::max);
            if maximum <= EXACT_INTEGER_LIMIT as f64 {
                return AdditionMode::Exact {
                    unit,
                    maximum: maximum as i64,
                };
            }
        }
        AdditionMode::Sequential
    }

    pub(super) fn subtotal(
        &self,
        shape: (usize, usize),
        positions: Range<usize>,
        mut visit: impl FnMut() -> Result<()>,
    ) -> Result<f64> {
        if self.values.len() == 1 {
            return Ok(self.values[0] * positions.len() as f64);
        }
        let (start_row, start_col) = (positions.start / shape.1, positions.start % shape.1);
        let (end_row, end_col) = (positions.end / shape.1, positions.end % shape.1);
        if start_row == end_row {
            return self.row_subtotal(start_row, start_col..end_col, shape.1, &mut visit);
        }

        let mut sum = self.row_subtotal(start_row, start_col..shape.1, shape.1, &mut visit)?;
        let mut row = start_row + 1;
        while row < end_row {
            let band = self.rows.partition_point(|&start| start <= row);
            let bottom = self.rows.get(band).copied().unwrap_or(end_row).min(end_row);
            sum += self.row_subtotal(row, 0..shape.1, shape.1, &mut visit)? * (bottom - row) as f64;
            row = bottom;
        }
        if end_col != 0 {
            sum += self.row_subtotal(end_row, 0..end_col, shape.1, &mut visit)?;
        }
        Ok(sum)
    }

    fn row_subtotal(
        &self,
        row: usize,
        cols: Range<usize>,
        width: usize,
        visit: &mut impl FnMut() -> Result<()>,
    ) -> Result<f64> {
        let row_band = self.rows.partition_point(|&start| start <= row) - 1;
        let mut sum = 0.0;
        let mut col = cols.start;
        while col < cols.end {
            visit()?;
            let band = self.cols.partition_point(|&start| start <= col);
            let right = self.cols.get(band).copied().unwrap_or(width).min(cols.end);
            sum += self.values[row_band * self.cols.len() + band - 1] * (right - col) as f64;
            col = right;
        }
        Ok(sum)
    }
}

const EXACT_INTEGER_LIMIT: i64 = 1 << 53;

pub(super) enum AdditionMode {
    Uniform(f64),
    Exact { unit: f64, maximum: i64 },
    Sequential,
}

impl AdditionMode {
    pub(super) fn exact_for(&self, sum: f64, count: usize) -> bool {
        let Self::Exact { unit, maximum } = *self else {
            return false;
        };
        let units = sum / unit;
        units.fract() == 0.0
            && units.abs() <= EXACT_INTEGER_LIMIT as f64
            && units * unit == sum
            && i128::from(units.abs() as i64) + i128::from(maximum) * count as i128
                <= i128::from(EXACT_INTEGER_LIMIT)
    }
}
