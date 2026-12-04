use super::{refs::Area, Address, CalculationError};
use crate::{
    decode_xstring, internal_relationship_target, parse_cell_range, part_text,
    relationships_part_path, XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::BTreeMap;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Rows {
    All,
    Headers,
    Data,
    Totals,
    Current,
    HeadersAndData,
    DataAndTotals,
}

#[derive(Debug)]
pub(super) struct Reference {
    table: Option<String>,
    rows: Rows,
    columns: Option<(String, Option<String>)>,
}

enum Item {
    Rows(Rows),
    Column(String),
}

fn take(tail: &mut &str, token: char) -> bool {
    if let Some(rest) = tail.trim_start().strip_prefix(token) {
        *tail = rest;
        true
    } else {
        false
    }
}

fn item_body(tail: &mut &str) -> Result<Item> {
    let mut name = String::new();
    let mut escaped = false;
    let mut keyword = false;
    for (index, ch) in tail.char_indices() {
        if escaped {
            ensure!(
                matches!(ch, '\'' | '[' | ']' | '#' | '@'),
                "invalid structured-reference escape"
            );
            name.push(ch);
            escaped = false;
            continue;
        }
        match ch {
            '\'' => escaped = true,
            '[' => bail!("nested bracket in structured-reference item"),
            ']' => {
                *tail = &tail[index + 1..];
                let name = name.trim();
                if !keyword {
                    return Ok(Item::Column(name.to_owned()));
                }
                return Ok(Item::Rows(match name.to_ascii_lowercase().as_str() {
                    "#all" => Rows::All,
                    "#headers" => Rows::Headers,
                    "#data" => Rows::Data,
                    "#totals" | "#total row" => Rows::Totals,
                    "#this row" => Rows::Current,
                    _ => bail!("unsupported structured-reference selector {name:?}"),
                }));
            }
            '#' if name.trim().is_empty() => {
                keyword = true;
                name.push(ch);
            }
            _ => name.push(ch),
        }
    }
    bail!("unclosed structured-reference item")
}

fn bracketed_item(tail: &mut &str) -> Result<Item> {
    ensure!(take(tail, '['), "missing structured-reference item");
    item_body(tail)
}

fn last_column(tail: &mut &str) -> Result<Option<String>> {
    if !take(tail, ':') {
        return Ok(None);
    }
    match bracketed_item(tail)? {
        Item::Column(name) if !name.is_empty() => Ok(Some(name)),
        _ => bail!("structured-reference column range has no ending column"),
    }
}

pub(super) fn parse(table: Option<String>, tail: &mut &str) -> Result<Reference> {
    ensure!(
        take(tail, '['),
        "missing structured-reference opening bracket"
    );
    let mut rows = None;
    let columns = if take(tail, '@') {
        rows = Some(Rows::Current);
        if tail.trim_start().starts_with('[') {
            let Item::Column(first) = bracketed_item(tail)? else {
                bail!("expected column after structured-reference @");
            };
            let last = last_column(tail)?;
            ensure!(take(tail, ']'), "unclosed current-row reference");
            Some((first, last))
        } else {
            match item_body(tail)? {
                Item::Column(name) => Some((name, None)),
                _ => bail!("expected column after structured-reference @"),
            }
        }
    } else if tail.trim_start().starts_with('[') {
        loop {
            match bracketed_item(tail)? {
                Item::Rows(selection) => {
                    rows = Some(match (rows, selection) {
                        (None, selection) => selection,
                        (Some(Rows::Headers), Rows::Data) => Rows::HeadersAndData,
                        (Some(Rows::Data), Rows::Totals) => Rows::DataAndTotals,
                        _ => bail!("unsupported combination of structured-reference selectors"),
                    });
                    if take(tail, ']') {
                        break None;
                    }
                    ensure!(
                        take(tail, ','),
                        "missing structured-reference item separator"
                    );
                }
                Item::Column(first) => {
                    let last = last_column(tail)?;
                    ensure!(take(tail, ']'), "unclosed structured-reference range");
                    break Some((first, last));
                }
            }
        }
    } else {
        match item_body(tail)? {
            Item::Column(name) if name.is_empty() => None,
            Item::Column(name) => Some((name, None)),
            Item::Rows(selection) => {
                rows = Some(selection);
                None
            }
        }
    };
    ensure!(
        columns.as_ref().is_none_or(|(first, _)| !first.is_empty()),
        "empty structured-reference column"
    );
    Ok(Reference {
        table,
        rows: rows.unwrap_or(Rows::Data),
        columns,
    })
}

struct Table {
    sheet: usize,
    top: u32,
    bottom: u32,
    left: u32,
    right: u32,
    headers: u32,
    totals: u32,
    columns: BTreeMap<String, u32>,
}

impl Table {
    fn read(sheet: usize, node: Node<'_, '_>) -> Result<Self> {
        ensure!(node.has_tag_name((MAIN_NS, "table")), "invalid table part");
        let (first, last) = parse_cell_range(node.attribute("ref").context("table has no range")?)?;
        let count = |name, default| -> Result<u32> {
            node.attribute(name)
                .unwrap_or(default)
                .parse()
                .with_context(|| format!("invalid table {name}"))
        };
        let headers = count("headerRowCount", "1")?;
        let totals = count("totalsRowCount", "0")?;
        ensure!(
            headers
                .checked_add(totals)
                .is_some_and(|rows| rows <= last.row - first.row + 1),
            "table headers and totals exceed its range"
        );
        let definition = node
            .children()
            .find(|child| child.has_tag_name((MAIN_NS, "tableColumns")))
            .context("table has no column definitions")?;
        let mut columns = BTreeMap::new();
        for (index, column) in definition
            .children()
            .filter(|child| child.has_tag_name((MAIN_NS, "tableColumn")))
            .enumerate()
        {
            ensure!(
                index < (last.col - first.col + 1) as usize,
                "table has extra columns"
            );
            let name = decode_xstring(column.attribute("name").context("unnamed table column")?)?;
            ensure!(
                columns
                    .insert(name.to_lowercase(), first.col + index as u32)
                    .is_none(),
                "duplicate table column {name:?}"
            );
        }
        ensure!(
            columns.len() == (last.col - first.col + 1) as usize,
            "table columns do not match its range"
        );
        Ok(Self {
            sheet,
            top: first.row,
            bottom: last.row,
            left: first.col,
            right: last.col,
            headers,
            totals,
            columns,
        })
    }

    fn contains(&self, (sheet, (row, col)): Address) -> bool {
        self.sheet == sheet
            && (self.top..=self.bottom).contains(&row)
            && (self.left..=self.right).contains(&col)
    }

    fn select(
        &self,
        rows: Rows,
        columns: Option<&(String, Option<String>)>,
        caller_row: Option<u32>,
    ) -> std::result::Result<Option<Area>, CalculationError> {
        use CalculationError::{Ref, Value};
        let first_data = self.top + self.headers;
        let last_data = self.bottom - self.totals;
        let (top, bottom) = match rows {
            Rows::All => (self.top, self.bottom),
            Rows::Data => (first_data, last_data),
            Rows::Headers if self.headers > 0 => (self.top, first_data - 1),
            Rows::Totals if self.totals > 0 => (last_data + 1, self.bottom),
            Rows::Headers | Rows::Totals => return Err(Ref),
            Rows::HeadersAndData => (self.top, last_data),
            Rows::DataAndTotals => (first_data, self.bottom),
            Rows::Current => {
                let row = caller_row
                    .filter(|row| (first_data..=last_data).contains(row))
                    .ok_or(Value)?;
                (row, row)
            }
        };
        let (left, right) = match columns {
            None => (self.left, self.right),
            Some((start, end)) => {
                let left = *self.columns.get(&start.to_lowercase()).ok_or(Ref)?;
                let right = match end {
                    Some(name) => *self.columns.get(&name.to_lowercase()).ok_or(Ref)?,
                    None => left,
                };
                (left, right)
            }
        };
        Ok((top <= bottom && left <= right)
            .then(|| rectangle(self.sheet, top, left, bottom, right)))
    }
}

fn rectangle(sheet: usize, top: u32, left: u32, bottom: u32, right: u32) -> Area {
    Area::single((sheet, (top, left)))
        .span(Area::single((sheet, (bottom, right))))
        .expect("table rectangle is on one worksheet")
}

#[derive(Default)]
pub(super) struct Tables {
    tables: BTreeMap<String, Table>,
}

impl Tables {
    pub(super) fn read(editor: &XlsxEditor) -> Result<Self> {
        let mut tables = BTreeMap::new();
        let kind = format!("{OFFICE_REL_NS}/table");
        for (sheet, info) in editor.sheets().iter().enumerate() {
            let links_path = relationships_part_path(&info.part);
            let Some(links) = editor.parts.iter().find(|part| part.name == links_path) else {
                continue;
            };
            let doc = Document::parse(std::str::from_utf8(&links.bytes)?)
                .context("parse worksheet relationships for tables")?;
            if !doc
                .root_element()
                .children()
                .any(|rel| rel.attribute("Type") == Some(kind.as_str()))
            {
                continue;
            }
            let xml = part_text(&editor.parts, &info.part)?;
            let sheet_xml = Document::parse(&xml).context("parse worksheet table parts")?;
            let Some(parts) = sheet_xml
                .root_element()
                .children()
                .find(|node| node.has_tag_name((MAIN_NS, "tableParts")))
            else {
                continue;
            };
            for item in parts
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "tablePart")))
            {
                let id = item
                    .attribute((OFFICE_REL_NS, "id"))
                    .context("table part has no relationship")?;
                let path = internal_relationship_target(&editor.parts, &info.part, id, &kind)?;
                let xml = part_text(&editor.parts, &path)?;
                let table =
                    Document::parse(&xml).with_context(|| format!("parse table part {path:?}"))?;
                let root = table.root_element();
                let name = root
                    .attribute("displayName")
                    .context("table has no display name")?;
                let definition =
                    Table::read(sheet, root).with_context(|| format!("read table {name:?}"))?;
                ensure!(
                    tables.insert(name.to_lowercase(), definition).is_none(),
                    "duplicate table name {name:?}"
                );
            }
        }
        Ok(Self { tables })
    }

    pub(super) fn resolve(
        &self,
        reference: &Reference,
        caller: Option<Address>,
    ) -> std::result::Result<Option<Area>, CalculationError> {
        let table = match &reference.table {
            Some(name) => self.tables.get(&name.to_lowercase()),
            None => caller
                .and_then(|address| self.tables.values().find(|table| table.contains(address))),
        }
        .ok_or(CalculationError::Name)?;
        table.select(
            reference.rows,
            reference.columns.as_ref(),
            caller.map(|(_, (row, _))| row),
        )
    }

    pub(super) fn named_data(
        &self,
        name: &str,
    ) -> Option<std::result::Result<Option<Area>, CalculationError>> {
        self.tables
            .get(&name.to_lowercase())
            .map(|table| table.select(Rows::Data, None, None))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::independent_calc::syntax::{self, Expr};

    #[test]
    fn structured_reference_selects_sections_and_resolves_current_row() {
        let xml = format!(
            r#"<table xmlns="{MAIN_NS}" displayName="Sales" ref="B5:D8" totalsRowCount="1">
              <tableColumns><tableColumn name="Qty"/><tableColumn name="Price [USD]"/>
                <tableColumn name="Amount"/></tableColumns>
            </table>"#
        );
        let document = Document::parse(&xml).unwrap();
        let table = Table::read(0, document.root_element()).unwrap();
        let tables = Tables {
            tables: BTreeMap::from([("sales".to_owned(), table)]),
        };
        let resolve = |formula, owner| {
            let Expr::StructuredReference(reference) = syntax::parse(formula, (4, 7)).unwrap()
            else {
                panic!("missing structured-reference expression");
            };
            tables.resolve(&reference, Some(owner))
        };
        assert_eq!(
            resolve(
                "Sales[[#Headers],[#Data],[Price '[USD']]:[Amount]]",
                (1, (3, 1))
            ),
            Ok(Some(rectangle(0, 5, 3, 7, 4)))
        );
        assert_eq!(
            resolve("[@[Price '[USD']]]", (0, (6, 4))),
            Ok(Some(Area::single((0, (6, 3)))))
        );
        assert_eq!(
            resolve("sAlEs[@qty]", (1, (7, 1))),
            Ok(Some(Area::single((0, (7, 2)))))
        );
        assert_eq!(
            resolve("Sales[@Qty]", (0, (8, 4))),
            Err(CalculationError::Value)
        );
        assert_eq!(
            resolve("Sales[[#Totals],[Amount]]", (1, (1, 1))),
            Ok(Some(Area::single((0, (8, 4)))))
        );
    }
}
