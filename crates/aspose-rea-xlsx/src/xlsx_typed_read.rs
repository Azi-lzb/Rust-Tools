use crate::xlsx_cell_style::{cell_format, cell_style_index, number_format};
use crate::xlsx_date_value::{date_format, iso_date_serial, numeric_date};
use crate::{
    direct_child, part_text, read_cell_record, rich_string_payload,
    shared_formula_edit::MemberFormulaIndex, string_items, CellCoord, CellRecord, XlsxDateTime,
    XlsxEditor,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Clone, Debug, PartialEq)]
pub enum XlsxReadValue {
    Number(f64),
    Text(String),
    Boolean(bool),
    Error(String),
    DateTime(XlsxDateTime),
}

#[derive(Clone, Debug, PartialEq)]
pub struct TypedCellRecord {
    pub formula: Option<String>,
    /// Resolved literal or stored formula cache. An absent cache has no value.
    pub value: Option<XlsxReadValue>,
}

impl XlsxEditor {
    /// Reads cell semantics using the workbook date system and the cell's number format.
    /// Formula values are read from the existing cache.
    pub fn read_typed_cell(
        &self,
        sheet_name: &str,
        reference: &str,
    ) -> Result<Option<TypedCellRecord>> {
        self.with_cell(sheet_name, reference, |document, cell, coord| {
            typed_record(
                cell,
                self.cell_record(document, cell, coord)?,
                || self.has_date_format(cell),
                || self.uses_1904_dates(),
            )
            .with_context(|| format!("interpret XLSX cell {sheet_name}!{reference}"))
        })
    }

    /// Reads several positions from one worksheet in request order.
    /// Duplicate positions are preserved and absent cells produce empty entries.
    pub fn read_typed_cells(
        &self,
        sheet_name: &str,
        references: &[&str],
    ) -> Result<Vec<Option<TypedCellRecord>>> {
        let sheet = self.sheet(sheet_name)?;
        let coords = references
            .iter()
            .map(|reference| CellCoord::parse(reference))
            .collect::<Result<Vec<_>>>()?;
        if coords.is_empty() {
            return Ok(Vec::new());
        }
        let xml = part_text(&self.parts, &sheet.part)?;
        let document = Document::parse(&xml).context("parse worksheet XML")?;
        let mut remaining = coords
            .iter()
            .map(|c| (c.row, c.col))
            .collect::<BTreeSet<_>>();
        let mut found = BTreeMap::new();
        for cell in document.descendants().filter(|node| node.has_tag_name("c")) {
            let Some(coord) = cell.attribute("r").and_then(|r| CellCoord::parse(r).ok()) else {
                continue;
            };
            let key = (coord.row, coord.col);
            if remaining.remove(&key) {
                found.insert(key, cell);
                if remaining.is_empty() {
                    break;
                }
            }
        }

        let strings_xml = if found.values().any(|cell| {
            cell.attribute("t") == Some("s")
                && direct_child(*cell, "v")
                    .and_then(|node| node.text())
                    .is_some_and(|value| value.parse::<usize>().is_ok())
        }) {
            self.shared_strings_part
                .as_ref()
                .map(|part| part_text(&self.parts, part))
                .transpose()?
        } else {
            None
        };
        let strings_document = strings_xml
            .as_deref()
            .map(Document::parse)
            .transpose()
            .context("parse sharedStrings.xml")?;
        let strings = strings_document
            .as_ref()
            .map(|doc| string_items(doc).collect::<Vec<_>>());
        let mut member_index = None;
        let style_xml = self
            .styles_part
            .as_ref()
            .map(|part| part_text(&self.parts, part));
        let mut styles = None;
        let mut date_formats = BTreeMap::new();
        let mut date1904 = None;
        coords
            .into_iter()
            .zip(references)
            .map(|(coord, reference)| {
                let Some(&cell) = found.get(&(coord.row, coord.col)) else {
                    return Ok(None);
                };
                let record = read_cell_record(
                    cell,
                    || match member_index
                        .get_or_insert_with(|| MemberFormulaIndex::from_worksheet(&document))
                    {
                        Ok(index) => index.formula(coord),
                        Err(_) => crate::shared_formula_edit::read_member_formula(&document, coord),
                    },
                    |index, stored| match &strings {
                        Some(items) => items
                            .get(index)
                            .copied()
                            .map(rich_string_payload)
                            .transpose(),
                        None => Ok(Some(stored.to_owned())),
                    },
                )?;
                typed_record(
                    cell,
                    record,
                    || {
                        let index = cell_style_index(cell)?;
                        if let Some(&matched) = date_formats.get(&index) {
                            return Ok(matched);
                        }
                        let matched = match &style_xml {
                            Some(Ok(xml)) => {
                                if styles.is_none() {
                                    styles = Some(
                                        Document::parse(xml)
                                            .context("parse styles for cell value")?,
                                    );
                                }
                                let style = styles.as_ref().expect("styles were parsed");
                                style_is_date(style.root_element(), index)?
                            }
                            Some(Err(error)) => bail!("{error:#}"),
                            None => {
                                ensure!(index == 0, "cell style without a styles part");
                                false
                            }
                        };
                        date_formats.insert(index, matched);
                        Ok(matched)
                    },
                    || {
                        if let Some(epoch) = date1904 {
                            return Ok(epoch);
                        }
                        let epoch = self.uses_1904_dates()?;
                        date1904 = Some(epoch);
                        Ok(epoch)
                    },
                )
                .map(Some)
                .with_context(|| format!("interpret XLSX cell {sheet_name}!{reference}"))
            })
            .collect()
    }

    fn has_date_format(&self, cell: Node<'_, '_>) -> Result<bool> {
        let style_id = cell_style_index(cell)?;
        let Some(part) = &self.styles_part else {
            ensure!(style_id == 0, "cell style without a styles part");
            return Ok(false);
        };
        let xml = part_text(&self.parts, part)?;
        let styles = Document::parse(&xml).context("parse styles for cell value")?;
        style_is_date(styles.root_element(), style_id)
    }

    fn uses_1904_dates(&self) -> Result<bool> {
        let xml = part_text(&self.parts, &self.workbook_part)?;
        let workbook = Document::parse(&xml).context("parse workbook date system")?;
        match direct_child(workbook.root_element(), "workbookPr")
            .and_then(|n| n.attribute("date1904"))
        {
            Some("1" | "true") => Ok(true),
            None | Some("0" | "false") => Ok(false),
            _ => bail!("invalid workbook date1904 flag"),
        }
    }
}

fn typed_record(
    cell: Node<'_, '_>,
    record: CellRecord,
    is_date_format: impl FnOnce() -> Result<bool>,
    date_system: impl FnOnce() -> Result<bool>,
) -> Result<TypedCellRecord> {
    let value = record
        .value
        .map(|value| typed_value(cell, value, is_date_format, date_system))
        .transpose()?
        .flatten();
    Ok(TypedCellRecord {
        formula: record.formula,
        value,
    })
}

fn style_is_date(root: Node<'_, '_>, index: usize) -> Result<bool> {
    let format = cell_format(root, index)?;
    let (id, custom) = number_format(root, format)?;
    Ok(date_format(id, custom))
}

fn typed_value(
    cell: Node<'_, '_>,
    value: String,
    is_date_format: impl FnOnce() -> Result<bool>,
    date_system: impl FnOnce() -> Result<bool>,
) -> Result<Option<XlsxReadValue>> {
    Ok(Some(match cell.attribute("t") {
        None | Some("n" | "d") => {
            let explicit_date = cell.attribute("t") == Some("d");
            if value.trim().is_empty() {
                return Ok(None);
            }
            let is_date = is_date_format()?;
            let date1904 = if explicit_date || is_date {
                date_system()?
            } else {
                false
            };
            let serial = if explicit_date {
                let Some(serial) = iso_date_serial(&value, date1904)? else {
                    return Ok(None);
                };
                serial
            } else {
                let number: f64 = value.trim().parse().context("invalid numeric value")?;
                ensure!(number.is_finite(), "non-finite numeric value");
                number
            };
            if is_date {
                if let Some(date) = numeric_date(serial, date1904)? {
                    return Ok(Some(XlsxReadValue::DateTime(date)));
                }
            }
            XlsxReadValue::Number(serial)
        }
        Some("s" | "str" | "inlineStr") => XlsxReadValue::Text(value),
        Some("b") => XlsxReadValue::Boolean(match value.trim() {
            "1" | "true" => true,
            "0" | "false" => false,
            _ => bail!("invalid boolean value"),
        }),
        Some("e") => XlsxReadValue::Error(value),
        Some(other) => bail!("unknown cell type {other:?}"),
    }))
}
