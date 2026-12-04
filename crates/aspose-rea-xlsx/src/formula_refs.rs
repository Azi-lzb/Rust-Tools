//! Reference updates for structural worksheet edits.

use super::{
    range_edit::{Rectangle, Transfer},
    AxisShift, CellCoord, WorksheetAxis,
};
use anyhow::{bail, ensure, Context, Result};
use std::ops::Range;

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum Reference {
    Cell(CellCoord),
    Row(u32),
    Column(u32),
}

#[derive(Clone, Debug)]
struct Qualifier {
    raw: String,
    sheet: String,
}

#[derive(Clone, Debug)]
struct Endpoint {
    range: Range<usize>,
    raw: String,
    reference: Reference,
}

struct ReferenceSpan {
    range: Range<usize>,
    qualifier: Option<Qualifier>,
    first: Endpoint,
    second: Option<Endpoint>,
    second_qualifier: Option<Qualifier>,
    separator: String,
}

impl ReferenceSpan {
    fn first_sheet<'a>(&'a self, default_sheet: Option<&'a str>) -> Option<&'a str> {
        self.qualifier
            .as_ref()
            .map(|item| item.sheet.as_str())
            .or(default_sheet)
    }

    fn render(&self, first: Reference, second: Option<Reference>, absolute_column: bool) -> String {
        let mut result = self
            .qualifier
            .as_ref()
            .map_or_else(String::new, |item| item.raw.clone());
        result.push_str(&render_reference(&self.first, first, absolute_column));
        if let Some((template, reference)) = self.second.as_ref().zip(second) {
            result.push_str(&self.separator);
            if let Some(qualifier) = &self.second_qualifier {
                result.push_str(&qualifier.raw);
            }
            result.push_str(&render_reference(template, reference, absolute_column));
        }
        result
    }

    fn lost(&self) -> String {
        format!(
            "{}#REF!",
            self.qualifier.as_ref().map_or("", |item| item.raw.as_str())
        )
    }
}

/// Check a formula for explicit dependencies on worksheets being changed by a Worker delete.
pub(super) fn references_deleted_rows(
    formula: &str,
    owner: Option<&str>,
    targets: &[&str],
) -> Result<bool> {
    let bytes = formula.as_bytes();
    let mut cursor = 0;
    while let Some(&byte) = bytes.get(cursor) {
        if byte == b'"' {
            cursor = skip_string(bytes, cursor)?;
            continue;
        }
        if byte == b'\'' {
            let (qualifier, end) = parse_qualifier(bytes, cursor)?;
            if let Some(qualifier) = qualifier {
                ensure!(
                    !qualifier.sheet.contains([':', '[', ']']),
                    "3D or external worksheet references are unsupported during row deletion"
                );
                cursor = end;
                continue;
            }
        }
        if is_sheet_char(byte) && is_reference_boundary_before(bytes, cursor) {
            let end = bytes[cursor..]
                .iter()
                .position(|&byte| !is_sheet_char(byte))
                .map_or(bytes.len(), |offset| cursor + offset);
            let tail = skip_ascii_space(bytes, end);
            if bytes.get(tail) == Some(&b'(') {
                let name = formula[cursor..end].rsplit('.').next().unwrap_or_default();
                ensure!(
                    !name.eq_ignore_ascii_case("INDIRECT") && !name.eq_ignore_ascii_case("OFFSET"),
                    "unresolved dynamic worksheet reference during row deletion"
                );
            }
            cursor = end;
            continue;
        }
        cursor += 1;
    }

    let mut dependent = false;
    for span in reference_spans(formula)? {
        ensure!(
            !(span.qualifier.is_some() && formula[..span.range.start].trim_end().ends_with(':'))
                && !(span.qualifier.is_none() && span.second_qualifier.is_some()),
            "ambiguous 3D or mixed-sheet range is unsupported during row deletion"
        );
        let first = span
            .first_sheet(owner)
            .context("unqualified references in a global defined name are unsupported")?;
        if let Some(second) = &span.second_qualifier {
            ensure!(
                same_sheet(first, &second.sheet),
                "ranges spanning different worksheets are unsupported during row deletion"
            );
        }
        dependent |= targets.iter().any(|target| same_sheet(first, target));
    }
    Ok(dependent)
}

/// Rewrite A1 references affected by a structural change on one worksheet.
///
/// `default_sheet` is the sheet containing a cell formula, or the sheet scope
/// of a local defined name. Global names pass `None`; unqualified cell/range
/// references in them are refused because their sheet context is ambiguous.
pub(super) fn rewrite_formula(
    formula: &str,
    default_sheet: Option<&str>,
    target_sheet: &str,
    shift: AxisShift,
) -> Result<String> {
    rewrite_spans(formula, |span| {
        let first_sheet = span.first_sheet(default_sheet);
        let second_sheet = span
            .second_qualifier
            .as_ref()
            .map(|item| item.sheet.as_str())
            .or(first_sheet);
        ensure!(
            span.qualifier.is_some() || default_sheet.is_some(),
            "unqualified references in global defined names are unsupported during structural edits"
        );
        if span.second.is_some() {
            if let (Some(first), Some(second)) = (first_sheet, second_sheet) {
                ensure!(
                    same_sheet(first, second),
                    "ranges spanning different worksheets are unsupported during structural edits"
                );
            }
        }
        if !first_sheet.is_some_and(|name| same_sheet(name, target_sheet)) {
            return Ok(None);
        }
        let first = span.first.reference;
        let replacement = if let Some(second) = &span.second {
            let second = second.reference;
            let absolute_column = clipped_full_width(first, second, shift);
            transform_range(first, second, shift)
                .map(|(first, second)| span.render(first, Some(second), absolute_column))
        } else {
            transform_single(first, shift).map(|first| span.render(first, None, false))
        };
        Ok(Some(replacement.unwrap_or_else(|| span.lost())))
    })
}

/// Relocate references to a cut rectangle and invalidate references completely
/// overwritten by the paste. Partial ranges retain their original extent.
pub(super) fn rewrite_moved_range(
    formula: &str,
    default_sheet: Option<&str>,
    target_sheet: &str,
    transfer: Transfer,
) -> Result<String> {
    rewrite_spans(formula, |span| {
        let first_sheet = span.first_sheet(default_sheet).context(
            "unqualified references in global defined names are unsupported during range moves",
        )?;
        if let Some(second) = &span.second_qualifier {
            ensure!(
                same_sheet(first_sheet, &second.sheet),
                "ranges spanning different worksheets are unsupported during range moves"
            );
        }
        if !same_sheet(first_sheet, target_sheet) {
            return Ok(None);
        }
        let first = span.first.reference;
        let second = span.second.as_ref().map(|endpoint| endpoint.reference);
        let area = Rectangle::enclosing(
            reference_corner(first, false),
            reference_corner(second.unwrap_or(first), true),
        );
        let move_reference = |reference| {
            let position = transfer.relocated(reference_corner(reference, false));
            match reference {
                Reference::Cell(_) => Reference::Cell(position),
                Reference::Row(_) => Reference::Row(position.row),
                Reference::Column(_) => Reference::Column(position.col),
            }
        };
        let updated = if transfer.from.encloses(area) {
            span.render(move_reference(first), second.map(move_reference), false)
        } else if transfer.to.encloses(area) {
            span.lost()
        } else {
            return Ok(None);
        };
        Ok(Some(updated))
    })
}

fn reference_corner(reference: Reference, upper: bool) -> CellCoord {
    match reference {
        Reference::Cell(cell) => cell,
        Reference::Row(row) => CellCoord {
            row,
            col: if upper {
                WorksheetAxis::Columns.limit()
            } else {
                1
            },
        },
        Reference::Column(col) => CellCoord {
            row: if upper {
                WorksheetAxis::Rows.limit()
            } else {
                1
            },
            col,
        },
    }
}

/// Translate relative A1 coordinates as a formula's application origin moves.
pub(super) fn rebase_formula(formula: &str, rows: i64, columns: i64) -> Result<String> {
    translate_relative(formula, rows, columns, false)
}

/// Translate a copied cell's formula using the range-copy grid boundary behavior.
pub(super) fn copy_formula(formula: &str, rows: i64, columns: i64) -> Result<String> {
    translate_relative(formula, rows, columns, true)
}

fn translate_relative(formula: &str, rows: i64, columns: i64, copying: bool) -> Result<String> {
    if rows == 0 && columns == 0 {
        return Ok(formula.to_owned());
    }
    rewrite_spans(formula, |span| {
        let clip_both_ends = span.second.is_some() || span.qualifier.is_some();
        let translate = |endpoint: &Endpoint| {
            translate_endpoint(endpoint, |axis, index| {
                let delta = match axis {
                    WorksheetAxis::Rows => rows,
                    WorksheetAxis::Columns => columns,
                };
                let moved = i64::from(index) + delta;
                let limit = i64::from(axis.limit());
                if !copying {
                    return (1..=limit).contains(&moved).then_some(moved as u32);
                }
                if clip_both_ends {
                    return Some(moved.clamp(1, limit) as u32);
                }
                if moved < 1 {
                    return None;
                }
                // A local single-cell reference keeps its row when copied past
                // the last row. An overflowing column clips at the last column.
                if axis == WorksheetAxis::Rows && moved > limit {
                    return Some(index);
                }
                Some(moved.min(limit) as u32)
            })
        };
        let first = translate(&span.first);
        let last = span.second.as_ref().and_then(translate);
        let result = match first {
            Some(first) if span.second.is_none() || last.is_some() => {
                span.render(first, last, false)
            }
            _ if copying => span.lost(),
            _ => bail!("relative formula translation is outside the grid"),
        };
        Ok(Some(result))
    })
}

fn translate_endpoint(
    endpoint: &Endpoint,
    mut changed: impl FnMut(WorksheetAxis, u32) -> Option<u32>,
) -> Option<Reference> {
    let mut coordinate = |axis, index| {
        if is_absolute(endpoint, axis) {
            Some(index)
        } else {
            changed(axis, index)
        }
    };
    match endpoint.reference {
        Reference::Cell(cell) => Some(Reference::Cell(CellCoord {
            row: coordinate(WorksheetAxis::Rows, cell.row)?,
            col: coordinate(WorksheetAxis::Columns, cell.col)?,
        })),
        Reference::Row(row) => coordinate(WorksheetAxis::Rows, row).map(Reference::Row),
        Reference::Column(col) => coordinate(WorksheetAxis::Columns, col).map(Reference::Column),
    }
}

/// Find positions in the old application domain where relative references
/// start crossing an insertion boundary.
pub(super) fn relative_crossings(
    formula: &str,
    formula_sheet: &str,
    target_sheet: &str,
    shift: AxisShift,
    origin: u32,
) -> Result<Vec<u32>> {
    let mut result = Vec::new();
    for span in reference_spans(formula)? {
        if !span
            .first_sheet(Some(formula_sheet))
            .is_some_and(|sheet| same_sheet(sheet, target_sheet))
        {
            continue;
        }
        for endpoint in std::iter::once(&span.first).chain(span.second.as_ref()) {
            if is_absolute(endpoint, shift.axis) {
                continue;
            }
            let coordinate = match (endpoint.reference, shift.axis) {
                (Reference::Cell(cell), WorksheetAxis::Rows) => cell.row,
                (Reference::Cell(cell), WorksheetAxis::Columns) => cell.col,
                (Reference::Row(row), WorksheetAxis::Rows) => row,
                (Reference::Column(col), WorksheetAxis::Columns) => col,
                _ => continue,
            };
            let crossing = i64::from(shift.first) + i64::from(origin) - i64::from(coordinate);
            if (1..=i64::from(shift.axis.limit())).contains(&crossing) {
                result.push(crossing as u32);
            }
        }
    }
    Ok(result)
}

fn is_absolute(endpoint: &Endpoint, axis: WorksheetAxis) -> bool {
    let raw = endpoint.raw.as_bytes();
    let initial_anchor = raw.first() == Some(&b'$');
    if axis == WorksheetAxis::Rows && matches!(endpoint.reference, Reference::Cell(_)) {
        raw[usize::from(initial_anchor)..]
            .iter()
            .find(|letter| !letter.is_ascii_alphabetic())
            == Some(&b'$')
    } else {
        initial_anchor
    }
}

fn rewrite_spans(
    formula: &str,
    mut rewrite: impl FnMut(&ReferenceSpan) -> Result<Option<String>>,
) -> Result<String> {
    let mut updated = formula.to_owned();
    for span in reference_spans(formula)?.iter().rev() {
        if let Some(replacement) = rewrite(span)? {
            if replacement != formula[span.range.clone()] {
                updated.replace_range(span.range.clone(), &replacement);
            }
        }
    }
    Ok(updated)
}

fn reference_spans(formula: &str) -> Result<Vec<ReferenceSpan>> {
    let bytes = formula.as_bytes();
    let mut spans = Vec::new();
    let mut cursor = 0usize;

    while cursor < bytes.len() {
        if bytes[cursor] == b'"' {
            cursor = skip_string(bytes, cursor)?;
            continue;
        }
        if bytes[cursor] == b'[' {
            bail!("external or structured references are unsupported during structural edits");
        }
        if bytes[cursor] == b'#' {
            cursor = skip_error_token(bytes, cursor);
            continue;
        }
        if bytes[cursor] == b'!' {
            bail!("unsupported worksheet qualifier during structural edits");
        }
        if !is_reference_boundary_before(bytes, cursor) {
            cursor += 1;
            continue;
        }

        let (qualifier, endpoint_start) = parse_qualifier(bytes, cursor)?;
        let Some(first_endpoint) = parse_endpoint(bytes, endpoint_start) else {
            if qualifier.is_some() {
                cursor = endpoint_start;
            } else {
                cursor += 1;
            }
            continue;
        };
        if matches!(first_endpoint.reference, Reference::Cell(_))
            && bytes.get(first_endpoint.range.end) == Some(&b'(')
        {
            cursor = first_endpoint.range.end;
            continue;
        }

        let mut range_end = first_endpoint.range.end;
        let mut second_endpoint = None;
        let mut second_qualifier = None;
        let mut separator = String::new();
        let colon = skip_ascii_space(bytes, range_end);
        if bytes.get(colon) == Some(&b':') {
            let second_start = skip_ascii_space(bytes, colon + 1);
            let (parsed_qualifier, endpoint_start) = parse_qualifier(bytes, second_start)?;
            if let Some(endpoint) = parse_endpoint(bytes, endpoint_start) {
                ensure!(
                    std::mem::discriminant(&first_endpoint.reference)
                        == std::mem::discriminant(&endpoint.reference),
                    "mixed cell, row, or column range is unsupported during structural edits"
                );
                separator = formula[range_end..second_start].to_owned();
                range_end = endpoint.range.end;
                second_qualifier = parsed_qualifier;
                second_endpoint = Some(endpoint);
            }
        }

        if second_endpoint.is_none() && !matches!(first_endpoint.reference, Reference::Cell(_)) {
            cursor = range_end;
            continue;
        }
        spans.push(ReferenceSpan {
            range: cursor..range_end,
            qualifier,
            first: first_endpoint,
            second: second_endpoint,
            second_qualifier,
            separator,
        });
        cursor = range_end;
    }
    Ok(spans)
}

/// Validate the formula tokens before moving a formula to another workbook.
/// Quotes and escaped quotes in text are separate from worksheet qualifiers.
pub(super) fn transfer_sheet_names(formula: &str) -> Result<Vec<String>> {
    let spans = reference_spans(formula)?;
    let mut sheets = Vec::new();
    for span in &spans {
        ensure!(
            !(span.qualifier.is_some() && formula[..span.range.start].trim_end().ends_with(':'))
                && !(span.qualifier.is_none() && span.second_qualifier.is_some()),
            "ambiguous 3D or mixed-sheet range in formula import"
        );
        if let Some(first) = &span.qualifier {
            ensure!(
                !first.sheet.contains([':', '[', ']'])
                    && span
                        .second_qualifier
                        .as_ref()
                        .is_none_or(|last| same_sheet(&first.sheet, &last.sheet)),
                "external, 3D or mixed-sheet references in formula import"
            );
            if !sheets
                .iter()
                .any(|name: &String| same_sheet(name, &first.sheet))
            {
                sheets.push(first.sheet.clone());
            }
        }
    }

    let bytes = formula.as_bytes();
    let mut spans = spans.iter().peekable();
    let mut cursor = 0;
    while let Some(&byte) = bytes.get(cursor) {
        if spans.peek().is_some_and(|span| span.range.start == cursor) {
            cursor = spans.next().expect("current reference").range.end;
        } else if byte == b'"' {
            cursor = skip_string(bytes, cursor)?;
        } else if byte.is_ascii_digit()
            || byte == b'.' && bytes.get(cursor + 1).is_some_and(u8::is_ascii_digit)
        {
            cursor = transfer_number_end(bytes, cursor);
        } else if byte == b'#' {
            let error = ["#DIV/0!", "#VALUE!", "#N/A", "#NUM!", "#NAME?", "#NULL!"]
                .into_iter()
                .find(|token| formula[cursor..].starts_with(token))
                .context("unresolved reference, spill or unknown error token in formula import")?;
            cursor += error.len();
        } else if is_sheet_char(byte) {
            let end = bytes[cursor..]
                .iter()
                .position(|&byte| !is_sheet_char(byte))
                .map_or(bytes.len(), |offset| cursor + offset);
            let token = &formula[cursor..end];
            let call = bytes.get(skip_ascii_space(bytes, end)) == Some(&b'(');
            let known = if call {
                matches!(
                    token.to_ascii_uppercase().as_str(),
                    "ABS"
                        | "AND"
                        | "AVERAGE"
                        | "AVERAGEIF"
                        | "CHOOSE"
                        | "COLUMN"
                        | "COLUMNS"
                        | "CONCATENATE"
                        | "COUNT"
                        | "COUNTA"
                        | "COUNTIF"
                        | "COUNTIFS"
                        | "DATE"
                        | "DAY"
                        | "HLOOKUP"
                        | "IF"
                        | "IFERROR"
                        | "IFNA"
                        | "INDEX"
                        | "INT"
                        | "ISBLANK"
                        | "ISERROR"
                        | "ISNA"
                        | "ISNUMBER"
                        | "ISTEXT"
                        | "LEFT"
                        | "LEN"
                        | "LOOKUP"
                        | "MATCH"
                        | "MAX"
                        | "MID"
                        | "MIN"
                        | "MOD"
                        | "MONTH"
                        | "NA"
                        | "NOT"
                        | "OR"
                        | "PI"
                        | "POWER"
                        | "PRODUCT"
                        | "RIGHT"
                        | "ROUND"
                        | "ROUNDDOWN"
                        | "ROUNDUP"
                        | "ROW"
                        | "ROWS"
                        | "SIGN"
                        | "SQRT"
                        | "SUBSTITUTE"
                        | "SUM"
                        | "SUMIF"
                        | "SUMIFS"
                        | "SUMPRODUCT"
                        | "TEXT"
                        | "TIME"
                        | "TRIM"
                        | "VLOOKUP"
                        | "YEAR"
                )
            } else {
                token.eq_ignore_ascii_case("TRUE") || token.eq_ignore_ascii_case("FALSE")
            };
            ensure!(
                known,
                "unknown name, function or dynamic reference {token:?} in formula import"
            );
            cursor = end;
        } else {
            ensure!(
                byte.is_ascii_whitespace() || b"+-*/^&=<>(),;%:".contains(&byte),
                "unsupported or unresolved formula token in cross-workbook formula transfer"
            );
            cursor += 1;
        }
    }
    Ok(sheets)
}

fn transfer_number_end(bytes: &[u8], start: usize) -> usize {
    let digits_end = |mut cursor: usize| {
        while bytes.get(cursor).is_some_and(u8::is_ascii_digit) {
            cursor += 1;
        }
        cursor
    };
    let mut end = digits_end(start);
    if bytes.get(end) == Some(&b'.') {
        end = digits_end(end + 1);
    }
    if matches!(bytes.get(end), Some(b'e' | b'E')) {
        let digits = end + 1 + usize::from(matches!(bytes.get(end + 1), Some(b'+' | b'-')));
        let next = digits_end(digits);
        if next != digits {
            end = next;
        }
    }
    end
}

fn skip_string(bytes: &[u8], start: usize) -> Result<usize> {
    let mut cursor = start + 1;
    while cursor < bytes.len() {
        if bytes[cursor] == b'"' {
            if bytes.get(cursor + 1) == Some(&b'"') {
                cursor += 2;
            } else {
                return Ok(cursor + 1);
            }
        } else {
            cursor += 1;
        }
    }
    bail!("unterminated formula string during structural edits")
}

fn skip_error_token(bytes: &[u8], start: usize) -> usize {
    let mut cursor = start + 1;
    while cursor < bytes.len()
        && !bytes[cursor].is_ascii_whitespace()
        && !b"+-*/^&=<>(),;".contains(&bytes[cursor])
    {
        cursor += 1;
    }
    cursor
}

fn parse_qualifier(bytes: &[u8], start: usize) -> Result<(Option<Qualifier>, usize)> {
    if bytes.get(start) == Some(&b'\'') {
        let mut cursor = start + 1;
        let mut sheet = String::new();
        let mut chunk_start = cursor;
        while cursor < bytes.len() {
            if bytes[cursor] == b'\'' {
                sheet.push_str(
                    std::str::from_utf8(&bytes[chunk_start..cursor])
                        .context("invalid UTF-8 in quoted worksheet reference")?,
                );
                if bytes.get(cursor + 1) == Some(&b'\'') {
                    sheet.push('\'');
                    cursor += 2;
                    chunk_start = cursor;
                    continue;
                }
                if bytes.get(cursor + 1) == Some(&b'!') {
                    let end = cursor + 2;
                    return Ok((
                        Some(Qualifier {
                            raw: String::from_utf8_lossy(&bytes[start..end]).into_owned(),
                            sheet,
                        }),
                        end,
                    ));
                }
                return Ok((None, start));
            }
            cursor += 1;
        }
        bail!("unterminated quoted worksheet reference during structural edits")
    }

    if !bytes.get(start).is_some_and(|byte| is_sheet_char(*byte)) {
        return Ok((None, start));
    }
    let mut cursor = start;
    while bytes.get(cursor).is_some_and(|byte| is_sheet_char(*byte)) {
        cursor += 1;
    }
    if bytes.get(cursor) == Some(&b'!') {
        let sheet = String::from_utf8_lossy(&bytes[start..cursor]).into_owned();
        let end = cursor + 1;
        return Ok((
            Some(Qualifier {
                raw: String::from_utf8_lossy(&bytes[start..end]).into_owned(),
                sheet,
            }),
            end,
        ));
    }
    Ok((None, start))
}

fn parse_endpoint(bytes: &[u8], start: usize) -> Option<Endpoint> {
    let mut cursor = start;
    if bytes.get(cursor) == Some(&b'$') {
        cursor += 1;
    }
    let body_start = cursor;
    while bytes.get(cursor).is_some_and(u8::is_ascii_alphabetic) {
        cursor += 1;
    }
    if cursor > body_start {
        let letters_end = cursor;
        if bytes.get(cursor) == Some(&b'$') {
            cursor += 1;
        }
        let digits_start = cursor;
        while bytes.get(cursor).is_some_and(u8::is_ascii_digit) {
            cursor += 1;
        }
        if cursor > digits_start {
            let raw = String::from_utf8_lossy(&bytes[start..cursor]).into_owned();
            let coord = CellCoord::parse(&raw).ok()?;
            if !is_reference_boundary_after(bytes, cursor) {
                return None;
            }
            return Some(Endpoint {
                range: start..cursor,
                raw,
                reference: Reference::Cell(coord),
            });
        }
        if !is_reference_boundary_after(bytes, letters_end) {
            return None;
        }
        let raw = String::from_utf8_lossy(&bytes[start..letters_end]).into_owned();
        let col = CellCoord::parse(&format!("{}1", raw.replace('$', "")))
            .ok()?
            .col;
        return Some(Endpoint {
            range: start..letters_end,
            raw,
            reference: Reference::Column(col),
        });
    }

    cursor = body_start;
    while bytes.get(cursor).is_some_and(u8::is_ascii_digit) {
        cursor += 1;
    }
    if cursor == body_start || !is_reference_boundary_after(bytes, cursor) {
        return None;
    }
    let raw = String::from_utf8_lossy(&bytes[start..cursor]).into_owned();
    let row = raw.trim_start_matches('$').parse::<u32>().ok()?;
    (1..=1_048_576).contains(&row).then_some(Endpoint {
        range: start..cursor,
        raw,
        reference: Reference::Row(row),
    })
}

fn transform_single(reference: Reference, shift: AxisShift) -> Option<Reference> {
    let axis = shift.axis;
    let index = match (reference, axis) {
        (Reference::Cell(coord), WorksheetAxis::Rows) => coord.row,
        (Reference::Cell(coord), WorksheetAxis::Columns) => coord.col,
        (Reference::Row(row), WorksheetAxis::Rows) => row,
        (Reference::Row(row), WorksheetAxis::Columns) => return Some(Reference::Row(row)),
        (Reference::Column(col), WorksheetAxis::Columns) => col,
        (Reference::Column(col), WorksheetAxis::Rows) => return Some(Reference::Column(col)),
    };
    let mapped = shift.map_index(index)?;
    Some(match reference {
        Reference::Cell(coord) if axis == WorksheetAxis::Rows => Reference::Cell(CellCoord {
            row: mapped,
            col: coord.col,
        }),
        Reference::Cell(coord) => Reference::Cell(CellCoord {
            row: coord.row,
            col: mapped,
        }),
        Reference::Row(_) => Reference::Row(mapped),
        Reference::Column(_) => Reference::Column(mapped),
    })
}

fn transform_range(
    start: Reference,
    end: Reference,
    shift: AxisShift,
) -> Option<(Reference, Reference)> {
    let axis = shift.axis;
    match (start, end) {
        (Reference::Cell(start), Reference::Cell(end)) => {
            let (low, high, reversed) = match axis {
                WorksheetAxis::Rows => (
                    start.row.min(end.row),
                    start.row.max(end.row),
                    start.row > end.row,
                ),
                WorksheetAxis::Columns => (
                    start.col.min(end.col),
                    start.col.max(end.col),
                    start.col > end.col,
                ),
            };
            let (new_low, new_high) = map_reference_interval(shift, low, high)?;
            if shift.inserting && new_low == 1 && new_high == axis.limit() {
                return Some(match axis {
                    WorksheetAxis::Rows => {
                        (Reference::Column(start.col), Reference::Column(end.col))
                    }
                    WorksheetAxis::Columns => (Reference::Row(start.row), Reference::Row(end.row)),
                });
            }
            let (first_axis, second_axis) = if reversed {
                (new_high, new_low)
            } else {
                (new_low, new_high)
            };
            let (start, end) = match axis {
                WorksheetAxis::Rows => (
                    CellCoord {
                        row: first_axis,
                        col: start.col,
                    },
                    CellCoord {
                        row: second_axis,
                        col: end.col,
                    },
                ),
                WorksheetAxis::Columns => (
                    CellCoord {
                        row: start.row,
                        col: first_axis,
                    },
                    CellCoord {
                        row: end.row,
                        col: second_axis,
                    },
                ),
            };
            Some((Reference::Cell(start), Reference::Cell(end)))
        }
        (Reference::Row(start), Reference::Row(end)) if axis == WorksheetAxis::Rows => {
            let (low, high) = map_reference_interval(shift, start.min(end), start.max(end))?;
            Some(if start > end {
                (Reference::Row(high), Reference::Row(low))
            } else {
                (Reference::Row(low), Reference::Row(high))
            })
        }
        (Reference::Row(start), Reference::Row(end))
            if shift.inserting && shift.axis == WorksheetAxis::Columns && shift.first == 1 =>
        {
            Some((
                Reference::Cell(CellCoord {
                    row: start,
                    col: shift.map_index(1)?,
                }),
                Reference::Cell(CellCoord {
                    row: end,
                    col: axis.limit(),
                }),
            ))
        }
        (Reference::Column(start), Reference::Column(end)) if axis == WorksheetAxis::Columns => {
            let (low, high) = map_reference_interval(shift, start.min(end), start.max(end))?;
            Some(if start > end {
                (Reference::Column(high), Reference::Column(low))
            } else {
                (Reference::Column(low), Reference::Column(high))
            })
        }
        (start, end) => Some((start, end)),
    }
}

fn clipped_full_width(start: Reference, end: Reference, shift: AxisShift) -> bool {
    if !shift.inserting || shift.axis != WorksheetAxis::Columns || shift.first != 1 {
        return false;
    }
    match (start, end) {
        (Reference::Row(_), Reference::Row(_)) => true,
        (Reference::Cell(start), Reference::Cell(end)) => {
            start.col.min(end.col) == 1 && start.col.max(end.col) == shift.axis.limit()
        }
        _ => false,
    }
}

fn map_reference_interval(shift: AxisShift, low: u32, high: u32) -> Option<(u32, u32)> {
    if !shift.inserting {
        return shift.map_interval(low, high);
    }
    let limit = shift.axis.limit();
    if shift.axis == WorksheetAxis::Rows && low == 1 && high == limit {
        return Some((low, high));
    }
    let new_low = shift.map_index(low)?;
    let new_high = if high < shift.first {
        high
    } else {
        (high + shift.count()).min(limit)
    };
    Some((new_low, new_high))
}

fn render_reference(
    template: &Endpoint,
    updated: Reference,
    force_column_absolute: bool,
) -> String {
    let initial_anchor = template.raw.starts_with('$');
    let row_absolute = is_absolute(template, WorksheetAxis::Rows);
    match (template.reference, updated) {
        (Reference::Cell(_) | Reference::Row(_), Reference::Cell(new)) => {
            let column_absolute = force_column_absolute || initial_anchor;
            let column = CellCoord::column_name(new.col);
            format!(
                "{}{}{}{}",
                if column_absolute { "$" } else { "" },
                column,
                if row_absolute { "$" } else { "" },
                new.row
            )
        }
        (Reference::Cell(_) | Reference::Row(_), Reference::Row(row)) => {
            format!("{}{}", if row_absolute { "$" } else { "" }, row)
        }
        (Reference::Cell(_) | Reference::Column(_), Reference::Column(col)) => format!(
            "{}{}",
            if template.raw.starts_with('$') {
                "$"
            } else {
                ""
            },
            CellCoord::column_name(col)
        ),
        _ => unreachable!("reference type was checked before rendering"),
    }
}

fn skip_ascii_space(bytes: &[u8], mut cursor: usize) -> usize {
    while bytes.get(cursor).is_some_and(u8::is_ascii_whitespace) {
        cursor += 1;
    }
    cursor
}

fn same_sheet(left: &str, right: &str) -> bool {
    left.eq_ignore_ascii_case(right)
}

fn is_sheet_char(byte: u8) -> bool {
    byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'.')
}

fn is_reference_boundary_before(bytes: &[u8], cursor: usize) -> bool {
    cursor == 0
        || !bytes[cursor - 1].is_ascii_alphanumeric()
            && !matches!(bytes[cursor - 1], b'_' | b'.' | b'$')
}

fn is_reference_boundary_after(bytes: &[u8], cursor: usize) -> bool {
    bytes
        .get(cursor)
        .is_none_or(|byte| !byte.is_ascii_alphanumeric() && !matches!(*byte, b'_' | b'.'))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn deletion(axis: WorksheetAxis, first: u32, last: u32) -> AxisShift {
        AxisShift {
            axis,
            first,
            last,
            inserting: false,
        }
    }

    #[test]
    fn rewrites_formula_cell_and_range_references_in_target_scope() {
        let formula = "SUM($A$2:A4)+'Data Sheet'!B7+C8+\"A9\"";
        assert_eq!(
            rewrite_formula(
                formula,
                Some("Data Sheet"),
                "Data Sheet",
                deletion(WorksheetAxis::Rows, 3, 4),
            )
            .unwrap(),
            "SUM($A$2:A2)+'Data Sheet'!B5+C6+\"A9\""
        );
    }

    #[test]
    fn deleted_cells_become_ref_errors_and_quoted_sheet_names_match() {
        assert_eq!(
            rewrite_formula(
                "'Data Sheet'!A2",
                Some("Other"),
                "Data Sheet",
                deletion(WorksheetAxis::Rows, 2, 2),
            )
            .unwrap(),
            "'Data Sheet'!#REF!"
        );
        assert_eq!(
            rewrite_formula(
                "'Other Sheet'!A4",
                Some("Data Sheet"),
                "Data Sheet",
                deletion(WorksheetAxis::Rows, 2, 2),
            )
            .unwrap(),
            "'Other Sheet'!A4"
        );
        assert_eq!(
            rewrite_formula(
                "'数据表''s'!A4",
                Some("Summary"),
                "数据表's",
                deletion(WorksheetAxis::Rows, 2, 2),
            )
            .unwrap(),
            "'数据表''s'!A3"
        );
    }

    #[test]
    fn rewrites_whole_row_and_column_ranges_and_rejects_ambiguous_names() {
        assert_eq!(
            rewrite_formula(
                "SUM($1:$4)+SUM(A:A)",
                Some("Data"),
                "Data",
                deletion(WorksheetAxis::Rows, 2, 2),
            )
            .unwrap(),
            "SUM($1:$3)+SUM(A:A)"
        );
        assert!(rewrite_formula("A1", None, "Data", deletion(WorksheetAxis::Rows, 2, 2),).is_err());
        assert!(rewrite_formula(
            "[Book.xlsx]Data!A1",
            Some("Data"),
            "Data",
            deletion(WorksheetAxis::Rows, 2, 2),
        )
        .is_err());
    }
}
