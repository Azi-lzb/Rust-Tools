//! Structural row/column deletion reference updates.

use super::{CellCoord, DeletionAxis};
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

/// Rewrite A1 references affected by deleting rows or columns from a sheet.
///
/// `default_sheet` is the sheet containing a cell formula, or the sheet scope
/// of a local defined name. Global names pass `None`; unqualified cell/range
/// references in them are refused because their sheet context is ambiguous.
pub(super) fn rewrite_formula(
    formula: &str,
    default_sheet: Option<&str>,
    target_sheet: &str,
    axis: DeletionAxis,
    first: u32,
    last: u32,
) -> Result<String> {
    let bytes = formula.as_bytes();
    let count = last - first + 1;
    let mut edits = Vec::new();
    let mut cursor = 0usize;

    while cursor < bytes.len() {
        if bytes[cursor] == b'"' {
            cursor = skip_string(bytes, cursor)?;
            continue;
        }
        if bytes[cursor] == b'[' {
            bail!("external or structured references are unsupported during row/column deletion");
        }
        if bytes[cursor] == b'#' {
            cursor = skip_error_token(bytes, cursor);
            continue;
        }
        if bytes[cursor] == b'!' {
            bail!("unsupported worksheet qualifier during row/column deletion");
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
                    "mixed cell, row, or column range is unsupported during deletion"
                );
                separator = formula[range_end..second_start].to_owned();
                range_end = endpoint.range.end;
                second_qualifier = parsed_qualifier;
                second_endpoint = Some(endpoint);
            }
        }

        let first_effective_sheet = qualifier
            .as_ref()
            .map(|item| item.sheet.as_str())
            .or(default_sheet);
        let second_effective_sheet = second_qualifier
            .as_ref()
            .map(|item| item.sheet.as_str())
            .or_else(|| qualifier.as_ref().map(|item| item.sheet.as_str()))
            .or(default_sheet);
        if second_endpoint.is_none() && !matches!(first_endpoint.reference, Reference::Cell(_)) {
            cursor = range_end;
            continue;
        }
        if qualifier.is_none() && default_sheet.is_none() {
            bail!("unqualified references in global defined names are unsupported during deletion");
        }
        if second_endpoint.is_some()
            && first_effective_sheet.is_some()
            && second_effective_sheet.is_some()
            && !same_sheet(
                first_effective_sheet.unwrap(),
                second_effective_sheet.unwrap(),
            )
        {
            bail!("ranges spanning different worksheets are unsupported during deletion");
        }

        let first_targets =
            first_effective_sheet.is_some_and(|name| same_sheet(name, target_sheet));
        let second_targets = second_endpoint.is_some()
            && second_effective_sheet.is_some_and(|name| same_sheet(name, target_sheet));
        if first_targets != second_targets && second_endpoint.is_some() {
            bail!("ranges spanning different worksheet scopes are unsupported during deletion");
        }

        if first_targets {
            let replacement = if let Some(second) = &second_endpoint {
                match transform_range(
                    first_endpoint.reference,
                    second.reference,
                    axis,
                    first,
                    last,
                    count,
                ) {
                    Some((start, end)) => format!(
                        "{}{}{}{}{}",
                        qualifier.as_ref().map_or("", |item| item.raw.as_str()),
                        render_reference(&first_endpoint, start),
                        separator,
                        second_qualifier
                            .as_ref()
                            .map_or("", |item| item.raw.as_str()),
                        render_reference(second, end)
                    ),
                    None => format!(
                        "{}#REF!",
                        qualifier.as_ref().map_or("", |item| item.raw.as_str())
                    ),
                }
            } else {
                match transform_single(first_endpoint.reference, axis, first, last, count) {
                    Some(reference) => format!(
                        "{}{}",
                        qualifier.as_ref().map_or("", |item| item.raw.as_str()),
                        render_reference(&first_endpoint, reference)
                    ),
                    None => format!(
                        "{}#REF!",
                        qualifier.as_ref().map_or("", |item| item.raw.as_str())
                    ),
                }
            };
            let original = &formula[cursor..range_end];
            if replacement != original {
                edits.push((cursor..range_end, replacement));
            }
            cursor = range_end;
        } else {
            cursor = range_end;
        }
    }

    let mut updated = formula.to_owned();
    edits.sort_by(|left, right| right.0.start.cmp(&left.0.start));
    for (range, replacement) in edits {
        updated.replace_range(range, &replacement);
    }
    Ok(updated)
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
    bail!("unterminated formula string during row/column deletion")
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
        bail!("unterminated quoted worksheet reference during deletion")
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

fn transform_single(
    reference: Reference,
    axis: DeletionAxis,
    first: u32,
    last: u32,
    count: u32,
) -> Option<Reference> {
    let index = match (reference, axis) {
        (Reference::Cell(coord), DeletionAxis::Rows) => coord.row,
        (Reference::Cell(coord), DeletionAxis::Columns) => coord.col,
        (Reference::Row(row), DeletionAxis::Rows) => row,
        (Reference::Row(row), DeletionAxis::Columns) => return Some(Reference::Row(row)),
        (Reference::Column(col), DeletionAxis::Columns) => col,
        (Reference::Column(col), DeletionAxis::Rows) => return Some(Reference::Column(col)),
    };
    let mapped = remap_index(index, first, last, count)?;
    Some(match reference {
        Reference::Cell(coord) if axis == DeletionAxis::Rows => Reference::Cell(CellCoord {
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
    axis: DeletionAxis,
    first: u32,
    last: u32,
    count: u32,
) -> Option<(Reference, Reference)> {
    match (start, end) {
        (Reference::Cell(start), Reference::Cell(end)) => {
            let (low, high, reversed) = match axis {
                DeletionAxis::Rows => (
                    start.row.min(end.row),
                    start.row.max(end.row),
                    start.row > end.row,
                ),
                DeletionAxis::Columns => (
                    start.col.min(end.col),
                    start.col.max(end.col),
                    start.col > end.col,
                ),
            };
            let (new_low, new_high) = transform_interval(low, high, first, last, count)?;
            let (first_axis, second_axis) = if reversed {
                (new_high, new_low)
            } else {
                (new_low, new_high)
            };
            let (start, end) = match axis {
                DeletionAxis::Rows => (
                    CellCoord {
                        row: first_axis,
                        col: start.col,
                    },
                    CellCoord {
                        row: second_axis,
                        col: end.col,
                    },
                ),
                DeletionAxis::Columns => (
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
        (Reference::Row(start), Reference::Row(end)) if axis == DeletionAxis::Rows => {
            let (low, high) =
                transform_interval(start.min(end), start.max(end), first, last, count)?;
            Some(if start > end {
                (Reference::Row(high), Reference::Row(low))
            } else {
                (Reference::Row(low), Reference::Row(high))
            })
        }
        (Reference::Column(start), Reference::Column(end)) if axis == DeletionAxis::Columns => {
            let (low, high) =
                transform_interval(start.min(end), start.max(end), first, last, count)?;
            Some(if start > end {
                (Reference::Column(high), Reference::Column(low))
            } else {
                (Reference::Column(low), Reference::Column(high))
            })
        }
        (start, end) => Some((start, end)),
    }
}

fn render_reference(template: &Endpoint, updated: Reference) -> String {
    match (template.reference, updated) {
        (Reference::Cell(_), Reference::Cell(new)) => {
            let raw = template.raw.as_bytes();
            let column_absolute = raw.first() == Some(&b'$');
            let start = usize::from(column_absolute);
            let mut letters_end = start;
            while raw.get(letters_end).is_some_and(u8::is_ascii_alphabetic) {
                letters_end += 1;
            }
            let row_absolute = raw.get(letters_end) == Some(&b'$');
            let column = CellCoord::column_name(new.col);
            format!(
                "{}{}{}{}",
                if column_absolute { "$" } else { "" },
                column,
                if row_absolute { "$" } else { "" },
                new.row
            )
        }
        (Reference::Row(_), Reference::Row(row)) => {
            format!(
                "{}{}",
                if template.raw.starts_with('$') {
                    "$"
                } else {
                    ""
                },
                row
            )
        }
        (Reference::Column(_), Reference::Column(col)) => format!(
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

fn transform_interval(
    low: u32,
    high: u32,
    first: u32,
    last: u32,
    count: u32,
) -> Option<(u32, u32)> {
    if high < first {
        return Some((low, high));
    }
    if low > last {
        return Some((low - count, high - count));
    }
    let new_low = if low < first { low } else { first };
    let new_high = if high > last {
        high - count
    } else {
        first.checked_sub(1)?
    };
    (new_low <= new_high).then_some((new_low, new_high))
}

fn remap_index(index: u32, first: u32, last: u32, count: u32) -> Option<u32> {
    if index < first {
        Some(index)
    } else if index <= last {
        None
    } else {
        Some(index - count)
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

    #[test]
    fn rewrites_formula_cell_and_range_references_in_target_scope() {
        let formula = "SUM($A$2:A4)+'Data Sheet'!B7+C8+\"A9\"";
        assert_eq!(
            rewrite_formula(
                formula,
                Some("Data Sheet"),
                "Data Sheet",
                DeletionAxis::Rows,
                3,
                4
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
                DeletionAxis::Rows,
                2,
                2
            )
            .unwrap(),
            "'Data Sheet'!#REF!"
        );
        assert_eq!(
            rewrite_formula(
                "'Other Sheet'!A4",
                Some("Data Sheet"),
                "Data Sheet",
                DeletionAxis::Rows,
                2,
                2
            )
            .unwrap(),
            "'Other Sheet'!A4"
        );
        assert_eq!(
            rewrite_formula(
                "'数据表''s'!A4",
                Some("Summary"),
                "数据表's",
                DeletionAxis::Rows,
                2,
                2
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
                DeletionAxis::Rows,
                2,
                2
            )
            .unwrap(),
            "SUM($1:$3)+SUM(A:A)"
        );
        assert!(rewrite_formula("A1", None, "Data", DeletionAxis::Rows, 2, 2).is_err());
        assert!(rewrite_formula(
            "[Book.xlsx]Data!A1",
            Some("Data"),
            "Data",
            DeletionAxis::Rows,
            2,
            2
        )
        .is_err());
    }
}
