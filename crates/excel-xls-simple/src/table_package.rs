use crate::{biff::Position, hyperlinks, package::SHEET_NS, tables::SheetTable};
use anyhow::{Context, Result, ensure};
use calamine::{Reader, Xlsx};
use roxmltree::Document;
use rust_xlsxwriter::Workbook;
use std::{
    collections::{BTreeMap, BTreeSet},
    io::{Cursor, Read, Write},
};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORKBOOK_RELS: &str = "xl/_rels/workbook.xml.rels";
const TYPES: &str = "[Content_Types].xml";

pub(super) fn attach_tables(
    candidate: &[u8],
    inventory: &[(String, Vec<SheetTable>)],
) -> Result<Vec<u8>> {
    let mut archive = ZipArchive::new(Cursor::new(candidate))?;
    ensure!(
        !archive
            .file_names()
            .any(|name| name.starts_with("xl/tables/")),
        "转换候选已含 Excel 表格，无法安全重复附加"
    );
    let workbook_xml = read_xml(&mut archive, "xl/workbook.xml")?;
    let relations_xml = read_xml(&mut archive, WORKBOOK_RELS)?;
    let workbook = Document::parse(&workbook_xml)?;
    let relations = Document::parse(&relations_xml)?;
    let mut used_names = workbook
        .descendants()
        .filter(|node| node.has_tag_name((SHEET_NS, "definedName")))
        .filter_map(|node| node.attribute("name").map(str::to_uppercase))
        .collect::<BTreeSet<_>>();
    let mut values = Xlsx::new(Cursor::new(candidate))?;
    // Generate table XML using the same writer as the extended converter.
    // Only its table parts are included in the final workbook.
    let mut writer = Workbook::new();
    let mut output_parts = BTreeMap::new();
    let mut tables_in_order = Vec::new();
    let mut content_types = read_xml(&mut archive, TYPES)?;

    for (sheet_name, tables) in inventory {
        let source = values.worksheet_range(sheet_name)?;
        let formulas = values.worksheet_formula(sheet_name)?;
        let cells: BTreeMap<Position, _> = source
            .start()
            .into_iter()
            .flat_map(|(r0, c0)| {
                source
                    .used_cells()
                    .map(move |(r, c, value)| ((r0 + r as u32, c0 + c as u32), value))
            })
            .collect();
        let formulas: BTreeMap<Position, _> = formulas
            .start()
            .into_iter()
            .flat_map(|(r0, c0)| {
                formulas
                    .used_cells()
                    .map(move |(r, c, value)| ((r0 + r as u32, c0 + c as u32), value))
            })
            .collect();
        let sheet = workbook
            .descendants()
            .find(|node| {
                node.has_tag_name((SHEET_NS, "sheet")) && node.attribute("name") == Some(sheet_name)
            })
            .context("转换候选缺少表格所在工作表")?;
        let id = sheet
            .attribute((REL_NS, "id"))
            .context("缺少工作表关系 ID")?;
        let mut worksheets = relations
            .root_element()
            .children()
            .filter(|rel| rel.attribute("Id") == Some(id));
        let rel = worksheets.next().context("找不到表格所在工作表关系")?;
        ensure!(
            worksheets.next().is_none()
                && rel.attribute("Type") == Some(&format!("{REL_NS}/worksheet"))
                && rel.attribute("TargetMode").is_none(),
            "表格所在工作表关系无效"
        );
        let target = rel.attribute("Target").context("缺少工作表目标")?;
        let target = target.strip_prefix("/xl/").unwrap_or(target);
        let leaf = target
            .strip_prefix("worksheets/")
            .context("无效的工作表路径")?;
        ensure!(
            leaf.ends_with(".xml") && !leaf.contains(['/', '\\', ':']),
            "无效的工作表文件名"
        );
        let sheet_part = format!("xl/worksheets/{leaf}");
        let sheet_rels = format!("xl/worksheets/_rels/{leaf}.rels");
        let mut xml = read_xml(&mut archive, &sheet_part)?;
        let document = Document::parse(&xml)?;
        let root = document.root_element();
        ensure!(
            root.has_tag_name((SHEET_NS, "worksheet"))
                && !root
                    .children()
                    .any(|node| node.has_tag_name((SHEET_NS, "tableParts"))),
            "转换候选的工作表已含 Excel 表格或结构无效"
        );
        let insert = root
            .children()
            .find(|node| node.has_tag_name((SHEET_NS, "extLst")))
            .map(|node| node.range().start)
            .or_else(|| xml.rfind("</"))
            .context("工作表缺少结束标记")?;
        let existing_rels = if archive.file_names().any(|name| name == sheet_rels) {
            read_xml(&mut archive, &sheet_rels)?
        } else {
            String::new()
        };
        let mut relationship_fragment = String::new();
        let mut table_parts = format!(
            "<tableParts xmlns=\"{SHEET_NS}\" xmlns:r=\"{REL_NS}\" count=\"{}\">",
            tables.len()
        );
        let writer_sheet = writer.add_worksheet();
        for table in tables {
            let generated = table.writer_table(&cells, &formulas, &used_names)?;
            table.write_table(writer_sheet, &generated)?;
            used_names.insert(table.name.to_uppercase());
            tables_in_order.push(table);
            let n = tables_in_order.len();
            let rel_id = format!("rIdRustToolsLegacyTable{n}");
            ensure!(
                !existing_rels.contains(&format!("\"{rel_id}\"")),
                "Excel 表格关系 ID 冲突"
            );
            table_parts.push_str(&format!("<tablePart r:id=\"{rel_id}\"/>"));
            relationship_fragment.push_str(&format!(
                "<Relationship Id=\"{rel_id}\" Type=\"{REL_NS}/table\" Target=\"../tables/table{n}.xml\"/>"
            ));
            let end = content_types
                .rfind("</Types>")
                .context("内容类型缺少结束标记")?;
            content_types.insert_str(end, &format!(
                "<Override PartName=\"/xl/tables/table{n}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>"
            ));
        }
        table_parts.push_str("</tableParts>");
        xml.insert_str(insert, &table_parts);
        Document::parse(&xml)?;
        output_parts.insert(sheet_part, xml);
        output_parts.insert(
            sheet_rels,
            hyperlinks::insert_relationships(existing_rels, &relationship_fragment)?,
        );
    }
    let generated_bytes = writer.save_to_buffer()?;
    let mut generated = ZipArchive::new(Cursor::new(&generated_bytes[..]))?;
    for (idx, table) in tables_in_order.into_iter().enumerate() {
        let part = format!("xl/tables/table{}.xml", idx + 1);
        let mut xml = read_xml(&mut generated, &part)?;
        table.patch_xml(&mut xml)?;
        output_parts.insert(part, xml);
    }
    output_parts.insert(TYPES.to_owned(), content_types);

    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    for index in 0..archive.len() {
        let part = archive.by_index(index)?;
        if let Some(xml) = output_parts.remove(part.name()) {
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else {
            output.raw_copy_file(part)?;
        }
    }
    for (part, xml) in output_parts {
        output.start_file(part, options)?;
        output.write_all(xml.as_bytes())?;
    }
    Ok(output.finish()?.into_inner())
}

fn read_xml(archive: &mut ZipArchive<Cursor<&[u8]>>, name: &str) -> Result<String> {
    let mut xml = String::new();
    archive.by_name(name)?.read_to_string(&mut xml)?;
    Ok(xml)
}
