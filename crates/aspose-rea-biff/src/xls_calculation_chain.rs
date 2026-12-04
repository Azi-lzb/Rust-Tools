//! Emit the fixed reference's chain for one formula-bearing worksheet.
use crate::xls_array_conversion::Arrays;
use crate::xls_formula_result::FormulaResults;
use crate::{closing_tag_start, part_text, relationships_part_path, CellCoord, Part, XlsxEditor};
use crate::{MAIN_NS, OFFICE_REL_NS};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::BTreeSet;

const CHAIN_PART: &str = "xl/calcChain.xml";
const REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPES_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";

pub(super) fn write(
    editor: &mut XlsxEditor,
    source: &FormulaResults,
    arrays: &Arrays,
) -> Result<()> {
    let Some(name) = source.sole_formula_worksheet() else {
        // The choice between formula-bearing worksheets remains unqualified.
        return Ok(());
    };
    let (groups, members) = arrays.counts();
    let Some(scalars) = source.count().checked_sub(members) else {
        return Ok(());
    };
    let mut first: Option<(CellCoord, bool)> = None;
    let mut written = BTreeSet::new();
    let mut written_arrays = 0;
    for sheet in &editor.sheets {
        let xml = part_text(&editor.parts, &sheet.part)?;
        let doc =
            Document::parse(&xml).context("read generated worksheet for calculation chain")?;
        for formula in doc.descendants().filter(|node| {
            node.has_tag_name((MAIN_NS, "f"))
                && node
                    .parent()
                    .is_some_and(|cell| cell.has_tag_name((MAIN_NS, "c")))
                && node
                    .ancestors()
                    .any(|ancestor| ancestor.has_tag_name((MAIN_NS, "sheetData")))
        }) {
            if sheet.name != name {
                return Ok(());
            }
            let coord = CellCoord::parse(
                formula
                    .parent()
                    .and_then(|cell| cell.attribute("r"))
                    .context("calculation chain formula lacks a cell coordinate")?,
            )?;
            if !source.contains(name, coord.row - 1, coord.col - 1)
                || !written.insert((coord.row, coord.col))
            {
                return Ok(());
            }
            let array = match formula.attribute("t") {
                None | Some("shared") => false,
                Some("array") if arrays.contains(name, coord.row - 1, coord.col - 1) => true,
                _ => return Ok(()),
            };
            written_arrays += usize::from(array);
            if first.is_none_or(|(prior, _)| (coord.row, coord.col) < (prior.row, prior.col)) {
                first = Some((coord, array));
            }
        }
    }
    let Some((coord, array)) = first else {
        return Ok(());
    };
    // Array members are materialized without an f element. Require all
    // remaining scalar and shared positions and every array anchor before
    // selecting an entry, so missing formulas cannot change the choice.
    if written.len() != scalars + groups || written_arrays != groups {
        return Ok(());
    }
    let id: u32 = editor
        .sheet(name)?
        .sheet_id
        .parse()
        .context("invalid generated calculation chain sheet ID")?;
    ensure!(
        id != 0 && id <= i32::MAX as u32,
        "invalid calculation chain sheet ID"
    );
    let array = if array { " a=\"1\"" } else { "" };
    let entry = format!(
        "<c r=\"{}\" i=\"{id}\" l=\"1\"{array} />",
        coord.reference()
    );

    ensure!(
        editor.workbook_part == "xl/workbook.xml",
        "unexpected generated workbook location"
    );
    ensure!(
        !editor.parts.iter().any(|part| part.name == CHAIN_PART),
        "generated calculation chain already exists"
    );
    let relationships = relationships_part_path(&editor.workbook_part);
    let mut rel_xml = part_text(&editor.parts, &relationships)?;
    let mut type_xml = part_text(&editor.parts, "[Content_Types].xml")?;
    let rel_doc = Document::parse(&rel_xml)?;
    let type_doc = Document::parse(&type_xml)?;
    let rel_root = rel_doc.root_element();
    let type_root = type_doc.root_element();
    ensure!(
        rel_root.has_tag_name((REL_NS, "Relationships"))
            && rel_root.lookup_namespace_uri(None) == Some(REL_NS),
        "unexpected generated workbook relationships"
    );
    ensure!(
        type_root.has_tag_name((TYPES_NS, "Types"))
            && type_root.lookup_namespace_uri(None) == Some(TYPES_NS),
        "unexpected generated content types"
    );
    let rel_type = format!("{OFFICE_REL_NS}/calcChain");
    let mut ids = BTreeSet::new();
    for node in rel_root.children().filter(Node::is_element) {
        ensure!(
            node.attribute("Type") != Some(rel_type.as_str()),
            "calculation chain relationship already exists"
        );
        ensure!(
            ids.insert(node.attribute("Id").context("relationship without ID")?),
            "duplicate relationship ID"
        );
    }
    ensure!(
        !type_root
            .children()
            .any(|node| node.attribute("PartName") == Some("/xl/calcChain.xml")),
        "calculation chain content type already exists"
    );
    let id = (1..)
        .map(|n| format!("rId{n}"))
        .find(|id| !ids.contains(id.as_str()))
        .context("no available calculation chain relationship ID")?;
    let rel_end = rel_root.range().start + closing_tag_start(&rel_xml, rel_root)?;
    let type_end = type_root.range().start + closing_tag_start(&type_xml, type_root)?;
    rel_xml.insert_str(
        rel_end,
        &format!("<Relationship Id=\"{id}\" Type=\"{rel_type}\" Target=\"calcChain.xml\"/>"),
    );
    type_xml.insert_str(type_end, "<Override PartName=\"/xl/calcChain.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml\"/>");
    let xml = format!("<?xml version=\"1.0\" encoding=\"utf-8\"?><calcChain xmlns=\"{MAIN_NS}\">{entry}</calcChain>");
    Document::parse(&rel_xml)?;
    Document::parse(&type_xml)?;
    Document::parse(&xml)?;
    editor.set_part_text(&relationships, &rel_xml)?;
    editor.set_part_text("[Content_Types].xml", &type_xml)?;
    editor.parts.push(Part {
        name: CHAIN_PART.to_owned(),
        bytes: xml.into_bytes(),
        compression: zip::CompressionMethod::Deflated,
        is_dir: false,
    });
    Ok(())
}
