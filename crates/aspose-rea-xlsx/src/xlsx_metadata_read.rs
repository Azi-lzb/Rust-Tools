use crate::{
    direct_child, internal_relationship_target, part_text, validate_cell_range, XlsxEditor,
    MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};

const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const VML_EXCEL_NS: &str = "urn:schemas-microsoft-com:office:excel";

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxDefinedName {
    pub name: String,
    /// Workbook XML spelling. Shape macro references have no definedName element.
    pub stored_name: Option<String>,
    /// Zero-based worksheet position for sheet-local names.
    pub local_sheet_id: Option<usize>,
    pub formula: String,
    pub visible: bool,
}

impl XlsxEditor {
    /// Reads workbook and sheet names with the verified built-in name aliases.
    /// Local drawing macro references are exposed as global names with an empty formula.
    pub fn read_defined_names(&self) -> Result<Vec<XlsxDefinedName>> {
        let xml = part_text(&self.parts, &self.workbook_part)?;
        let book = Document::parse(&xml).context("parse workbook names")?;
        let root = book.root_element();
        let mut names = Vec::new();
        if let Some(table) = direct_child(root, "definedNames") {
            for item in table
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "definedName")))
            {
                let stored = item.attribute("name").context("defined name has no name")?;
                let local_sheet_id = item
                    .attribute("localSheetId")
                    .map(str::parse::<usize>)
                    .transpose()
                    .context("invalid defined name worksheet index")?;
                ensure!(
                    local_sheet_id.is_none_or(|index| index < self.sheets.len()),
                    "defined name worksheet index outside the workbook"
                );
                let name = match stored {
                    "_xlnm.Print_Area" => "Print_Area",
                    "_xlnm.Print_Titles" => "Print_Titles",
                    "_xlnm._FilterDatabase" => "_FilterDatabase",
                    _ => stored,
                };
                let visible = match item.attribute("hidden") {
                    None | Some("0" | "false") => true,
                    Some("1" | "true") => false,
                    _ => bail!("invalid defined name hidden flag"),
                };
                names.push(XlsxDefinedName {
                    name: name.to_owned(),
                    stored_name: Some(stored.to_owned()),
                    local_sheet_id,
                    formula: item.text().unwrap_or_default().to_owned(),
                    visible,
                });
            }
        }
        let globals: BTreeSet<_> = names
            .iter()
            .filter(|name| name.local_sheet_id.is_none())
            .map(|name| name.name.to_ascii_lowercase())
            .collect();
        let mut macros = BTreeMap::new();
        for sheet in &self.sheets {
            let xml = part_text(&self.parts, &sheet.part)?;
            let worksheet = Document::parse(&xml).context("parse worksheet name sources")?;
            collect_macro_names(&worksheet, &mut macros);
            for drawing in worksheet.root_element().children().filter(|node| {
                node.has_tag_name((MAIN_NS, "drawing"))
                    || node.has_tag_name((MAIN_NS, "legacyDrawing"))
            }) {
                let id = drawing
                    .attribute((OFFICE_REL_NS, "id"))
                    .context("drawing has no relationship id")?;
                let kind = if drawing.has_tag_name("drawing") {
                    format!("{OFFICE_REL_NS}/drawing")
                } else {
                    format!("{OFFICE_REL_NS}/vmlDrawing")
                };
                let part = internal_relationship_target(&self.parts, &sheet.part, id, &kind)?;
                let doc = part_text(&self.parts, &part)?;
                let doc = Document::parse(&doc).context("parse drawing name sources")?;
                collect_macro_names(&doc, &mut macros);
            }
        }
        names.extend(
            macros
                .into_iter()
                .filter(|(key, _)| !globals.contains(key))
                .map(|(_, name)| XlsxDefinedName {
                    name,
                    stored_name: None,
                    local_sheet_id: None,
                    formula: String::new(),
                    visible: true,
                }),
        );
        Ok(names)
    }

    pub fn read_merged_ranges(&self, sheet_name: &str) -> Result<Vec<String>> {
        let sheet = self.sheet(sheet_name)?;
        let xml = part_text(&self.parts, &sheet.part)?;
        let worksheet = Document::parse(&xml).context("parse worksheet merged ranges")?;
        let Some(merges) = direct_child(worksheet.root_element(), "mergeCells") else {
            return Ok(Vec::new());
        };
        merges
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "mergeCell")))
            .map(|node| {
                let reference = node.attribute("ref").context("merged range has no ref")?;
                validate_cell_range(reference)?;
                Ok(reference.to_owned())
            })
            .collect()
    }
}

fn collect_macro_names(document: &Document<'_>, macros: &mut BTreeMap<String, String>) {
    for node in document.descendants().filter(|node| node.is_element()) {
        let value = if node.has_tag_name((VML_EXCEL_NS, "FmlaMacro")) {
            node.text()
        } else if matches!(node.tag_name().namespace(), Some(MAIN_NS | DRAWING_NS)) {
            node.attribute("macro")
        } else {
            None
        };
        if let Some(name) = value
            .and_then(|text| text.strip_prefix("[0]!"))
            .filter(|name| {
                !name.is_empty()
                    && name
                        .bytes()
                        .all(|byte| byte.is_ascii_alphanumeric() || byte == b'_')
            })
        {
            macros
                .entry(name.to_ascii_lowercase())
                .or_insert_with(|| name.to_owned());
        }
    }
}
