use crate::{decode_xstring, direct_child, part_text, validate_cell_range, XlsxEditor, MAIN_NS};
use anyhow::{bail, Context, Result};
use roxmltree::{Document, Node};

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct XlsxWorksheetRules {
    pub validation: Vec<XlsxDataValidation>,
    pub conditional: Vec<XlsxConditionalFormat>,
    /// Original XML for rule records stored outside the main worksheet namespace.
    pub extension_rules: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxDataValidation {
    pub areas: Vec<String>,
    pub kind: String,
    pub operator: String,
    pub error_style: String,
    pub allow_blank: bool,
    pub in_cell_dropdown: bool,
    pub show_input_message: bool,
    pub show_error_message: bool,
    pub input_title: String,
    pub input_message: String,
    pub error_title: String,
    pub error_message: String,
    pub formula1: String,
    pub formula2: String,
    pub source_xml: String,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxConditionalFormat {
    pub areas: Vec<String>,
    pub rules: Vec<XlsxConditionalRule>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxConditionalRule {
    pub kind: String,
    pub operator: Option<String>,
    pub priority: u32,
    pub stop_if_true: bool,
    pub formulas: Vec<String>,
    pub differential_style_id: Option<u32>,
    pub source_xml: String,
}

impl XlsxEditor {
    /// Reads worksheet validation and conditional formatting from the package.
    pub fn read_worksheet_rules(&self, sheet_name: &str) -> Result<XlsxWorksheetRules> {
        let sheet = self.sheet(sheet_name)?;
        let xml = part_text(&self.parts, &sheet.part)?;
        let worksheet = Document::parse(&xml).context("parse worksheet rules")?;
        let root = worksheet.root_element();
        let mut records = XlsxWorksheetRules::default();
        if let Some(validations) = direct_child(root, "dataValidations") {
            for rule in validations
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "dataValidation")))
            {
                records.validation.push(validation(rule, &xml)?);
            }
        }
        for group in root
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "conditionalFormatting")))
        {
            let rules = group
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "cfRule")))
                .map(|node| conditional(node, &xml))
                .collect::<Result<_>>()?;
            records.conditional.push(XlsxConditionalFormat {
                areas: areas(group)?,
                rules,
            });
        }
        records.extension_rules.extend(
            worksheet
                .descendants()
                .filter(|node| {
                    node.is_element()
                        && node.tag_name().namespace() != Some(MAIN_NS)
                        && matches!(
                            node.tag_name().name(),
                            "dataValidation" | "conditionalFormatting"
                        )
                })
                .map(|node| xml[node.range()].to_owned()),
        );
        Ok(records)
    }
}

fn validation(node: Node<'_, '_>, xml: &str) -> Result<XlsxDataValidation> {
    let kind = node.attribute("type").unwrap_or("none");
    let text = |name| decode_xstring(node.attribute(name).unwrap_or_default());
    let formula = |name| {
        direct_child(node, name)
            .and_then(|child| child.text())
            .unwrap_or_default()
    };
    let source_formula = formula("formula1");
    let formula1 = if kind == "list" {
        list_literal(source_formula).unwrap_or_else(|| source_formula.to_owned())
    } else {
        source_formula.to_owned()
    };
    Ok(XlsxDataValidation {
        areas: areas(node)?,
        kind: kind.to_owned(),
        operator: node.attribute("operator").unwrap_or("between").to_owned(),
        error_style: node.attribute("errorStyle").unwrap_or("stop").to_owned(),
        allow_blank: flag(node, "allowBlank")?,
        in_cell_dropdown: kind == "list" && !flag(node, "showDropDown")?,
        show_input_message: flag(node, "showInputMessage")?,
        show_error_message: flag(node, "showErrorMessage")?,
        input_title: text("promptTitle")?,
        input_message: text("prompt")?,
        error_title: text("errorTitle")?,
        error_message: text("error")?,
        formula1,
        formula2: formula("formula2").to_owned(),
        source_xml: xml[node.range()].to_owned(),
    })
}

fn conditional(node: Node<'_, '_>, xml: &str) -> Result<XlsxConditionalRule> {
    Ok(XlsxConditionalRule {
        kind: node
            .attribute("type")
            .context("conditional rule has no type")?
            .to_owned(),
        operator: node.attribute("operator").map(str::to_owned),
        priority: node
            .attribute("priority")
            .context("conditional rule has no priority")?
            .parse()
            .context("invalid conditional rule priority")?,
        stop_if_true: flag(node, "stopIfTrue")?,
        formulas: node
            .children()
            .filter(|child| child.has_tag_name((MAIN_NS, "formula")))
            .map(|child| child.text().unwrap_or_default().to_owned())
            .collect(),
        differential_style_id: node
            .attribute("dxfId")
            .map(str::parse)
            .transpose()
            .context("invalid conditional rule differential style index")?,
        source_xml: xml[node.range()].to_owned(),
    })
}

fn areas(node: Node<'_, '_>) -> Result<Vec<String>> {
    let ranges = node
        .attribute("sqref")
        .context("worksheet rule has no range")?;
    ranges
        .split_ascii_whitespace()
        .map(|area| {
            validate_cell_range(area)?;
            Ok(area.to_owned())
        })
        .collect()
}

fn flag(node: Node<'_, '_>, field: &str) -> Result<bool> {
    match node.attribute(field) {
        None | Some("0" | "false") => Ok(false),
        Some("1" | "true") => Ok(true),
        _ => bail!("invalid worksheet rule Boolean {field}"),
    }
}

pub(crate) fn list_literal(formula: &str) -> Option<String> {
    let body = formula.strip_prefix('"')?.strip_suffix('"')?;
    let mut output = String::with_capacity(body.len());
    let mut rest = body.chars();
    while let Some(ch) = rest.next() {
        if ch == '"' && rest.next() != Some('"') {
            return None;
        }
        output.push(ch);
    }
    Some(output)
}
