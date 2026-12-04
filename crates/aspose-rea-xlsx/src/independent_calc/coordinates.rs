use std::collections::BTreeSet;
use std::ops::Range;

use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};

use crate::{rebuild_dimension, start_tag_end, CellCoord, WorksheetAxis, MAIN_NS};

type XmlEdits = Vec<(Range<usize>, String)>;

pub(super) fn normalize_worksheet(xml: &str, doc: &Document<'_>) -> Result<Option<String>> {
    let worksheet = doc.root_element();
    ensure!(
        worksheet.has_tag_name((MAIN_NS, "worksheet")),
        "unqualified worksheet namespace"
    );
    let Some(data) = worksheet
        .children()
        .find(|node| node.has_tag_name((MAIN_NS, "sheetData")))
    else {
        return Ok(None);
    };

    let mut previous_row = 0;
    let mut edits = XmlEdits::new();
    let mut cells_changed = false;
    for row in data
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "row")))
    {
        let number = match row.attribute("r") {
            Some(raw) => bounded_decimal(raw, WorksheetAxis::Rows.limit())
                .with_context(|| format!("invalid worksheet row coordinate {raw:?}"))?,
            None => next_coordinate(previous_row, WorksheetAxis::Rows.limit())
                .context("implicit worksheet row exceeds the grid")?,
        };
        if number <= previous_row {
            cells_changed |= cells(row).next().is_some();
            edits.push((row.range(), String::new()));
            continue;
        }
        previous_row = number;

        let row_address = number.to_string();
        let row_changed = coordinate_source(xml, row) != Some(row_address.as_str());
        if row_changed {
            edits.push(coordinate_edit(xml, row, row_address.clone())?);
        }
        cells_changed |= normalize_row(xml, row, number, &row_address, row_changed, &mut edits)?;
    }

    if edits.is_empty() {
        return Ok(None);
    }
    // The non-overlapping edits are recorded in XML order, so even a sheet with
    // every address omitted can be rewritten in one pass.
    let mut normalized = String::with_capacity(xml.len());
    let mut cursor = 0;
    for (range, replacement) in edits {
        normalized.push_str(&xml[cursor..range.start]);
        normalized.push_str(&replacement);
        cursor = range.end;
    }
    normalized.push_str(&xml[cursor..]);
    if cells_changed {
        normalized = rebuild_dimension(&normalized, true)?;
    }
    Ok(Some(normalized))
}

fn normalize_row(
    xml: &str,
    row: Node<'_, '_>,
    number: u32,
    row_address: &str,
    row_changed: bool,
    edits: &mut XmlEdits,
) -> Result<bool> {
    let mut needs_coordinates = row_changed;
    let mut out_of_order = false;
    let mut previous_column = 0;
    if !row_changed {
        for cell in cells(row) {
            let Some((column, canonical)) = explicit_cell(xml, cell, row_address)? else {
                needs_coordinates = true;
                break;
            };
            if !canonical {
                needs_coordinates = true;
                break;
            }
            out_of_order |= column <= previous_column;
            previous_column = column;
        }
    }

    let original_edits = edits.len();
    if needs_coordinates {
        let mut previous_column = 0;
        for cell in cells(row) {
            let (column, canonical) = match explicit_cell(xml, cell, row_address)? {
                Some(explicit) => explicit,
                None => (
                    next_coordinate(previous_column, WorksheetAxis::Columns.limit()).with_context(
                        || format!("implicit cell in row {number} exceeds the grid"),
                    )?,
                    false,
                ),
            };
            if column <= previous_column {
                edits.push((cell.range(), String::new()));
                continue;
            }
            previous_column = column;
            if !canonical {
                let address = CellCoord {
                    row: number,
                    col: column,
                }
                .reference();
                edits.push(coordinate_edit(xml, cell, address)?);
            }
        }
    } else if out_of_order {
        // The calculation scan uses the original order of distinct cells on an
        // already-addressed row. Keep that order while resolving exact ties.
        let mut seen = BTreeSet::new();
        for cell in cells(row) {
            let (column, _) = explicit_cell(xml, cell, row_address)?
                .context("addressed cell missing its coordinate")?;
            if !seen.insert(column) {
                edits.push((cell.range(), String::new()));
            }
        }
    }
    Ok(edits.len() != original_edits)
}

fn cells<'a, 'input>(row: Node<'a, 'input>) -> impl Iterator<Item = Node<'a, 'input>> {
    row.children()
        .filter(|cell| cell.has_tag_name((MAIN_NS, "c")))
}

fn explicit_cell(xml: &str, cell: Node<'_, '_>, row: &str) -> Result<Option<(u32, bool)>> {
    let Some(attribute) = cell.attribute_node("r") else {
        return Ok(None);
    };
    let raw = attribute.value();
    let invalid = || format!("invalid worksheet cell coordinate {raw:?} in row {row}");
    let split = raw
        .bytes()
        .position(|byte| !byte.is_ascii_alphabetic())
        .with_context(invalid)?;
    let (letters, digits) = raw.split_at(split);
    let column = letters
        .bytes()
        .try_fold(0_u32, |column, letter| {
            let number = u32::from(letter.to_ascii_uppercase() - b'A' + 1);
            let column = column * 26 + number;
            (column <= WorksheetAxis::Columns.limit()).then_some(column)
        })
        .filter(|column| *column > 0)
        .with_context(invalid)?;
    if digits != row {
        bounded_decimal(digits, WorksheetAxis::Rows.limit()).with_context(invalid)?;
    }
    let canonical = digits == row
        && letters.bytes().all(|byte| byte.is_ascii_uppercase())
        && &xml[attribute.range_value()] == raw;
    Ok(Some((column, canonical)))
}

fn bounded_decimal(raw: &str, limit: u32) -> Option<u32> {
    if raw.is_empty() || !raw.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    raw.parse::<u32>()
        .ok()
        .filter(|number| (1..=limit).contains(number))
}

fn next_coordinate(previous: u32, limit: u32) -> Option<u32> {
    (previous < limit).then_some(previous + 1)
}

fn coordinate_source<'a>(xml: &'a str, node: Node<'_, '_>) -> Option<&'a str> {
    node.attribute_node("r")
        .map(|attribute| &xml[attribute.range_value()])
}

fn coordinate_edit(
    xml: &str,
    node: Node<'_, '_>,
    address: String,
) -> Result<(Range<usize>, String)> {
    if let Some(attribute) = node.attribute_node("r") {
        return Ok((attribute.range_value(), address));
    }
    let end = start_tag_end(xml, node.range().start)?;
    let at = if xml.as_bytes()[end - 2] == b'/' {
        end - 2
    } else {
        end - 1
    };
    Ok((at..at, format!(" r=\"{address}\"")))
}

#[cfg(test)]
mod tests {
    use super::{normalize_worksheet, Document, MAIN_NS};

    fn normalize(body: &str) -> anyhow::Result<Option<String>> {
        let xml =
            format!("<s:worksheet xmlns:s=\"{MAIN_NS}\" xmlns:k=\"urn:keep\">{body}</s:worksheet>");
        let doc = Document::parse(&xml)?;
        normalize_worksheet(&xml, &doc)
    }

    #[test]
    fn parent_rows_and_accepted_columns_own_placement() {
        let xml = normalize(concat!(
            "<s:dimension ref='A1:E15'/><s:sheetData>",
            "<s:row r='0002' k:keep = 'x' />",
            "<s:row><s:c r='C15' k:keep = 'y'><s:v>1</s:v></s:c>",
            "<s:c r='A15'><s:v>2</s:v></s:c>",
            "<s:c><s:v>3</s:v></s:c>",
            "<s:c r='D15'><s:f>DROP()</s:f><s:v>4</s:v></s:c>",
            "<s:c r='E15'><s:f>ROW()</s:f><s:v>5</s:v></s:c></s:row>",
            "<s:row r='2'><s:c r='invalid'/></s:row><s:row r='3'/>",
            "<s:row><s:c/></s:row></s:sheetData><k:keep xml:space='preserve'> x </k:keep>"
        ))
        .unwrap()
        .unwrap();
        assert_eq!(
            xml,
            format!(
                concat!(
                    "<s:worksheet xmlns:s=\"{}\" xmlns:k=\"urn:keep\">",
                    "<s:dimension ref='A3:E4'/><s:sheetData>",
                    "<s:row r='2' k:keep = 'x' />",
                    "<s:row r=\"3\"><s:c r='C3' k:keep = 'y'><s:v>1</s:v></s:c>",
                    "<s:c r=\"D3\"><s:v>3</s:v></s:c>",
                    "<s:c r='E3'><s:f>ROW()</s:f><s:v>5</s:v></s:c></s:row>",
                    "<s:row r=\"4\"><s:c r=\"A4\"/></s:row></s:sheetData>",
                    "<k:keep xml:space='preserve'> x </k:keep></s:worksheet>"
                ),
                MAIN_NS
            )
        );
    }

    #[test]
    fn canonical_descending_cells_stay_in_order_and_first_duplicate_wins() {
        let distinct = concat!(
            "<s:row r='7'><s:c r='C7'/><s:c r='A7'/>",
            "<s:c r='B7'><s:v>first</s:v></s:c>"
        );
        assert!(
            normalize(&format!("<s:sheetData>{distinct}</s:row></s:sheetData>"))
                .unwrap()
                .is_none()
        );
        let normalized = normalize(&format!(
            "<s:sheetData>{distinct}<s:c r='B7'><s:v>duplicate</s:v></s:c></s:row></s:sheetData>"
        ))
        .unwrap()
        .unwrap();
        assert!(normalized.contains(&format!("{distinct}</s:row>")));
        assert!(normalized.contains("<s:dimension ref=\"A7:C7\"/>"));
    }

    #[test]
    fn present_invalid_coordinates_are_errors_and_implicit_overflow_is_distinct() {
        for (rows, expected) in [
            ("<s:row r='0'/>", "invalid worksheet row coordinate"),
            ("<s:row r=''/>", "invalid worksheet row coordinate"),
            ("<s:row r='1048576'/><s:row/>", "implicit worksheet row"),
            (
                "<s:row r='1'><s:c r='A0'/></s:row>",
                "invalid worksheet cell coordinate",
            ),
            (
                "<s:row r='1'><s:c r='XFE1'/></s:row>",
                "invalid worksheet cell coordinate",
            ),
            (
                "<s:row r='1'><s:c r='XFD1'/><s:c/></s:row>",
                "implicit cell in row 1",
            ),
        ] {
            let error = normalize(&format!("<s:sheetData>{rows}</s:sheetData>"))
                .unwrap_err()
                .to_string();
            assert!(error.contains(expected), "{error}");
        }
    }
}
