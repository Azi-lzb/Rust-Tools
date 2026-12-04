use crate::{
    append_style_entry, ensure_editable_merge_target, escape_attr, expand_dimension, find_cell,
    insert_child_ordered, part_text, set_cell_markup, update_markup_attributes,
    xlsx_cell_style::{cell_format, cell_style_index, child},
    xlsx_differential_styles::qualified_prefix,
    CellCoord, XlsxEditor,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum XlsxNumberFormat<'a> {
    BuiltIn(u32),
    Custom(&'a str),
}

impl XlsxEditor {
    /// Assigns the number format while preserving the cell value, formula cache,
    /// existing style fields, and styles shared by other cells.
    pub fn set_cell_number_format(
        &mut self,
        sheet_name: &str,
        reference: &str,
        format: XlsxNumberFormat<'_>,
    ) -> Result<()> {
        let sheet_part = self.sheet(sheet_name)?.part.clone();
        let sheet_xml = part_text(&self.parts, &sheet_part)?;
        let sheet = Document::parse(&sheet_xml).context("parse worksheet before format edit")?;
        let coord = CellCoord::parse(reference)?;
        ensure_editable_merge_target(sheet.root_element(), coord)?;
        let cell = find_cell(&sheet, coord);
        let current_index = cell.map(cell_style_index).transpose()?.unwrap_or(0);

        let styles_part = self
            .styles_part
            .clone()
            .context("workbook has no styles part")?;
        let original_styles = part_text(&self.parts, &styles_part)?;
        let (new_index, styles_xml) = number_format_style(&original_styles, current_index, format)?;
        if cell.is_some() && new_index == current_index && styles_xml == original_styles {
            return Ok(());
        }

        let worksheet = set_cell_markup(&sheet_xml, coord, |markup, _| {
            update_markup_attributes(
                markup,
                &BTreeMap::from([("s".to_owned(), new_index.to_string())]),
            )
        })?;
        let (worksheet, bounds) = if cell.is_none() {
            let cached_bounds = self.dimension_bounds.get(&sheet_part).copied();
            let (worksheet, bounds) = expand_dimension(&worksheet, coord, cached_bounds)?;
            (worksheet, Some(bounds))
        } else {
            (worksheet, None)
        };

        if styles_xml != original_styles {
            self.set_part_text(&styles_part, &styles_xml)?;
        }
        self.set_part_text(&sheet_part, &worksheet)?;
        if let Some(bounds) = bounds {
            self.dimension_bounds.insert(sheet_part, bounds);
        }
        Ok(())
    }
}

pub(super) fn number_format_style(
    xml: &str,
    current_index: usize,
    format: XlsxNumberFormat<'_>,
) -> Result<(usize, String)> {
    let (format_id, mut styles_xml) = select_number_format(xml, format)?;
    let styles = Document::parse(&styles_xml).context("parse styles before format assignment")?;
    let root = styles.root_element();
    let xf = cell_format(root, current_index)?.context("workbook has no cell format records")?;
    let existing_id: u32 = xf
        .attribute("numFmtId")
        .unwrap_or("0")
        .parse()
        .context("invalid cell numFmtId")?;
    if existing_id == format_id && matches!(xf.attribute("applyNumberFormat"), Some("1" | "true")) {
        return Ok((current_index, styles_xml));
    }
    let new_xf = update_markup_attributes(
        &styles_xml[xf.range()],
        &BTreeMap::from([
            ("numFmtId".to_owned(), format_id.to_string()),
            ("applyNumberFormat".to_owned(), "1".to_owned()),
        ]),
    )?;
    let xfs = child(root, "cellXfs").context("workbook has no cell format records")?;
    let records = xfs.children().filter(|node| {
        node.has_tag_name("xf") && node.tag_name().namespace() == xfs.tag_name().namespace()
    });
    if let Some(index) = records
        .clone()
        .position(|node| styles_xml[node.range()] == new_xf)
    {
        return Ok((index, styles_xml));
    }
    let index = records.count();
    styles_xml = append_style_entry(&styles_xml, "cellXfs", "xf", &new_xf)?;
    Ok((index, styles_xml))
}

pub(super) fn select_number_format(
    xml: &str,
    format: XlsxNumberFormat<'_>,
) -> Result<(u32, String)> {
    let document = Document::parse(xml).context("parse workbook number format table")?;
    let root = document.root_element();
    let mut tables = root.children().filter(|node| {
        node.has_tag_name("numFmts") && node.tag_name().namespace() == root.tag_name().namespace()
    });
    let table = tables.next();
    ensure!(
        tables.next().is_none(),
        "duplicate workbook number format table"
    );
    let mut definitions = BTreeMap::new();
    for entry in table
        .into_iter()
        .flat_map(|table| table.children())
        .filter(|node| {
            node.has_tag_name("numFmt")
                && node.tag_name().namespace() == root.tag_name().namespace()
        })
    {
        let id: u32 = entry
            .attribute("numFmtId")
            .context("number format without id")?
            .parse()
            .context("invalid workbook number format id")?;
        let code = entry
            .attribute("formatCode")
            .context("number format without code")?;
        ensure!(
            definitions.insert(id, code).is_none(),
            "duplicate number format id {id}"
        );
    }
    let code = match format {
        XlsxNumberFormat::BuiltIn(id) => {
            ensure!(id < 164, "built-in number format id must be below 164");
            ensure!(
                !definitions.contains_key(&id),
                "built-in number format id {id} has a custom definition"
            );
            return Ok((id, xml.to_owned()));
        }
        XlsxNumberFormat::Custom(code) => code,
    };
    ensure!(!code.is_empty(), "number format code is empty");
    ensure!(
        code.chars().all(|char| matches!(char, '\t' | '\n' | '\r')
            || (char >= '\u{20}' && char != '\u{FFFE}' && char != '\u{FFFF}')),
        "number format code contains a non-XML character"
    );
    if let Some((&id, _)) = definitions.iter().find(|(_, existing)| **existing == code) {
        return Ok((id, xml.to_owned()));
    }
    let mut occupied: BTreeSet<u32> = definitions.keys().copied().collect();
    for format in ["cellStyleXfs", "cellXfs"]
        .into_iter()
        .filter_map(|name| child(root, name))
        .flat_map(|table| table.children())
        .filter(|node| {
            node.has_tag_name("xf") && node.tag_name().namespace() == root.tag_name().namespace()
        })
    {
        if let Some(id) = format.attribute("numFmtId") {
            occupied.insert(id.parse().context("invalid XF number format id")?);
        }
    }
    let id = (164..)
        .find(|id| !occupied.contains(id))
        .context("no unused custom number format id")?;
    let prefix = qualified_prefix(xml, table.unwrap_or(root))?;
    let encoded = escape_attr(code)
        .replace('\t', "&#x9;")
        .replace('\n', "&#xA;")
        .replace('\r', "&#xD;");
    let entry = format!("<{prefix}numFmt numFmtId=\"{id}\" formatCode=\"{encoded}\"/>");
    let changed = if table.is_some() {
        append_style_entry(xml, "numFmts", "numFmt", &entry)?
    } else {
        let data = format!("<{prefix}numFmts count=\"1\">{entry}</{prefix}numFmts>");
        insert_child_ordered(
            xml,
            "styleSheet",
            &data,
            None,
            &[
                "numFmts",
                "fonts",
                "fills",
                "borders",
                "cellStyleXfs",
                "cellXfs",
                "cellStyles",
                "dxfs",
                "tableStyles",
                "colors",
                "extLst",
            ],
        )?
    };
    Ok((id, changed))
}
