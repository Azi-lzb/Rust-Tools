use crate::{part_text, XlsxEditor};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::BTreeMap;

#[derive(Clone, Debug, Default, PartialEq)]
pub struct XlsxCellStyle {
    pub index: usize,
    pub number_format_id: u32,
    pub custom_number_format: Option<String>,
    pub font: Option<XlsxStyleFont>,
    pub fill: Option<XlsxStyleFill>,
    pub format_xml: Option<String>,
    pub base_format_xml: Option<String>,
    pub border_xml: Option<String>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct XlsxStyleFont {
    pub name: Option<String>,
    pub point_size: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub color: BTreeMap<String, String>,
    pub xml: String,
}

#[derive(Clone, Debug, PartialEq)]
pub struct XlsxStyleFill {
    pub pattern: Option<String>,
    pub foreground: BTreeMap<String, String>,
    pub background: BTreeMap<String, String>,
    pub xml: String,
}

impl XlsxEditor {
    /// Returns the stored style of an existing cell and its referenced records.
    /// Theme colors and inherited or rendered formatting can be derived from the
    /// source package. The returned values retain their original style references.
    pub fn read_cell_style(
        &self,
        sheet_name: &str,
        reference: &str,
    ) -> Result<Option<XlsxCellStyle>> {
        self.with_cell(sheet_name, reference, |_, cell, _| {
            self.stored_style(cell)
                .with_context(|| format!("read XLSX style for {sheet_name}!{reference}"))
        })
    }

    fn stored_style(&self, cell: Node<'_, '_>) -> Result<XlsxCellStyle> {
        let index = cell_style_index(cell)?;
        let Some(part) = &self.styles_part else {
            ensure!(index == 0, "cell style without a styles part");
            return Ok(XlsxCellStyle::default());
        };
        let xml = part_text(&self.parts, part)?;
        let document = Document::parse(&xml).context("parse XLSX styles")?;
        let root = document.root_element();
        let Some(format) = cell_format(root, index)? else {
            return Ok(XlsxCellStyle::default());
        };
        let (number_format_id, number_format) = number_format(root, Some(format))?;
        let base_format = format
            .attribute("xfId")
            .map(|value| value.parse().context("invalid base style index"))
            .transpose()?
            .map(|index| style_record(root, "cellStyleXfs", "xf", index))
            .transpose()?
            .flatten();
        let font = style_record(root, "fonts", "font", style_index(format, "fontId")?)?
            .map(|record| read_font(&xml, record))
            .transpose()?;
        let fill = style_record(root, "fills", "fill", style_index(format, "fillId")?)?
            .map(|record| read_fill(&xml, record));
        let border = style_record(root, "borders", "border", style_index(format, "borderId")?)?;
        Ok(XlsxCellStyle {
            index,
            number_format_id,
            custom_number_format: number_format.map(str::to_owned),
            font,
            fill,
            format_xml: Some(xml[format.range()].to_owned()),
            base_format_xml: base_format.map(|node| xml[node.range()].to_owned()),
            border_xml: border.map(|node| xml[node.range()].to_owned()),
        })
    }
}

pub(crate) fn cell_style_index(cell: Node<'_, '_>) -> Result<usize> {
    style_index(cell, "s").context("invalid cell style id")
}

pub(crate) fn cell_format<'a, 'input>(
    root: Node<'a, 'input>,
    index: usize,
) -> Result<Option<Node<'a, 'input>>> {
    style_record(root, "cellXfs", "xf", index)
}

pub(crate) fn number_format<'a, 'input>(
    root: Node<'a, 'input>,
    format: Option<Node<'a, 'input>>,
) -> Result<(u32, Option<&'a str>)> {
    let Some(format) = format else {
        return Ok((0, None));
    };
    let id: u32 = format
        .attribute("numFmtId")
        .unwrap_or("0")
        .parse()
        .context("invalid cell numFmtId")?;
    let custom = child(root, "numFmts")
        .and_then(|table| {
            table.children().find(|item| {
                item.has_tag_name("numFmt")
                    && item.tag_name().namespace() == table.tag_name().namespace()
                    && item
                        .attribute("numFmtId")
                        .and_then(|value| value.parse().ok())
                        == Some(id)
            })
        })
        .and_then(|item| item.attribute("formatCode"));
    Ok((id, custom))
}

fn style_index(node: Node<'_, '_>, attribute: &str) -> Result<usize> {
    node.attribute(attribute)
        .unwrap_or("0")
        .parse()
        .with_context(|| format!("invalid style attribute {attribute}"))
}

fn style_record<'a, 'input>(
    root: Node<'a, 'input>,
    table: &str,
    record: &str,
    index: usize,
) -> Result<Option<Node<'a, 'input>>> {
    let Some(table_node) = child(root, table) else {
        ensure!(index == 0, "style index {index} without {table} table");
        return Ok(None);
    };
    let node = table_node
        .children()
        .filter(|node| {
            node.has_tag_name(record)
                && node.tag_name().namespace() == table_node.tag_name().namespace()
        })
        .nth(index)
        .with_context(|| format!("style index {index} exceeds {table} table"))?;
    Ok(Some(node))
}

pub(crate) fn child<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    node.children().find(|child| {
        child.has_tag_name(name) && child.tag_name().namespace() == node.tag_name().namespace()
    })
}

fn read_font(xml: &str, font: Node<'_, '_>) -> Result<XlsxStyleFont> {
    let point_size = child(font, "sz")
        .and_then(|node| node.attribute("val"))
        .map(|value| value.parse().context("invalid font point size"))
        .transpose()?;
    Ok(XlsxStyleFont {
        name: child(font, "name")
            .and_then(|node| node.attribute("val"))
            .map(str::to_owned),
        point_size,
        bold: font_flag(font, "b")?,
        italic: font_flag(font, "i")?,
        color: color_attrs(child(font, "color")),
        xml: xml[font.range()].to_owned(),
    })
}

fn font_flag(font: Node<'_, '_>, name: &str) -> Result<bool> {
    let Some(node) = child(font, name) else {
        return Ok(false);
    };
    match node.attribute("val") {
        Some("1" | "true") | None => Ok(true),
        Some("0" | "false") => Ok(false),
        Some(other) => bail!("invalid {name} font flag {other:?}"),
    }
}

fn read_fill(xml: &str, fill: Node<'_, '_>) -> XlsxStyleFill {
    let pattern = child(fill, "patternFill");
    XlsxStyleFill {
        pattern: pattern.map(|node| node.attribute("patternType").unwrap_or("none").to_owned()),
        foreground: color_attrs(pattern.and_then(|node| child(node, "fgColor"))),
        background: color_attrs(pattern.and_then(|node| child(node, "bgColor"))),
        xml: xml[fill.range()].to_owned(),
    }
}

fn color_attrs(node: Option<Node<'_, '_>>) -> BTreeMap<String, String> {
    node.into_iter()
        .flat_map(|node| node.attributes())
        .filter(|item| item.namespace().is_none())
        .map(|item| (item.name().to_owned(), item.value().to_owned()))
        .collect()
}
