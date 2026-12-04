//! Source SST identities, UTF-16 rich runs and frozen Spire text serialization.
use crate::{
    biff_records::BiffWorkbook, direct_child, element_inner, element_prefix, escape_attr,
    part_text, relationships_part_path, replace_markup, replace_node, CellCoord, Part, XlsxEditor,
    MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Default)]
pub(crate) struct TextMappingSummary {
    pub rebound_cells: usize,
    pub rich_cells: usize,
}

pub(crate) fn validate(data: &BiffWorkbook) -> Result<()> {
    for text in &data.shared_strings.strings {
        ensure!(
            text.units.len() <= 32767,
            "SST text exceeds Excel UTF-16 limit"
        );
        let mut previous = None;
        if let Some(runs) = &text.runs {
            for &(start, font) in runs {
                ensure!(
                    usize::from(start) <= text.units.len() && previous.is_none_or(|p| p < start),
                    "invalid SST rich-run position/order"
                );
                previous = Some(start);
                // SPEC/DYNAMIC: an end marker has undefined FONT; ignore it.
                if usize::from(start) < text.units.len() {
                    ensure!(
                        crate::xls_font_conversion::font_index(font)? < data.styles.fonts.len(),
                        "rich run references missing FONT"
                    );
                }
            }
        }
    }
    Ok(())
}

fn text_xml(units: &[u16], p: &str) -> String {
    let mut text = String::new();
    let mut i = 0;
    while i < units.len() {
        let u = units[i];
        // Equivalent ST_Xstring spelling, retaining compatibility with readers
        // that do not decode surrogate escapes. Never join across run seams.
        if (0xD800..=0xDBFF).contains(&u)
            && i + 1 < units.len()
            && (0xDC00..=0xDFFF).contains(&units[i + 1])
        {
            let scalar =
                0x10000 + ((u32::from(u) - 0xD800) << 10) + (u32::from(units[i + 1]) - 0xDC00);
            text.push(char::from_u32(scalar).unwrap());
            i += 2;
            continue;
        }
        let escape_literal = u == 95
            && i + 7 <= units.len()
            && units[i + 1] == 120
            && units[i + 2..i + 6]
                .iter()
                .all(|u| *u <= 127 && (*u as u8).is_ascii_hexdigit())
            && units[i + 6] == 95;
        if escape_literal {
            text.push_str("_x005F_");
        } else if u == 9 {
            text.push(' ');
        } else if (u < 32 && !matches!(u, 10 | 13))
            || (0xD800..=0xDFFF).contains(&u)
            || matches!(u, 0xFFFE | 0xFFFF)
        {
            text.push_str(&format!("_x{u:04X}_"));
        } else {
            match u {
                38 => text.push_str("&amp;"),
                60 => text.push_str("&lt;"),
                62 => text.push_str("&gt;"),
                _ => text.push(char::from_u32(u.into()).unwrap()),
            }
        }
        i += 1;
    }
    let preserve = units.first().is_some_and(|u| matches!(u, 9 | 10 | 13 | 32))
        || units.last().is_some_and(|u| matches!(u, 9 | 10 | 13 | 32));
    format!(
        "<{p}t{}>{text}</{p}t>",
        if preserve {
            " xml:space=\"preserve\""
        } else {
            ""
        }
    )
}

fn string_xml(
    data: &BiffWorkbook,
    index: usize,
    p: &str,
    fonts: &BTreeMap<u16, String>,
) -> Result<String> {
    let text = &data.shared_strings.strings[index];
    let runs = text.runs.as_deref().unwrap_or_default();
    let mut body = String::new();
    if runs.is_empty() || text.units.is_empty() {
        body.push_str(&text_xml(&text.units, p));
    } else {
        let mut start = 0;
        let mut font = None;
        for &(end, next_font) in runs {
            let end = usize::from(end);
            if start < end {
                let properties = font
                    .map(|f| fonts.get(&f).cloned().context("missing prepared rich FONT"))
                    .transpose()?
                    .unwrap_or_default();
                body.push_str(&format!(
                    "<{p}r>{properties}{}</{p}r>",
                    text_xml(&text.units[start..end], p)
                ));
            }
            start = end;
            font = Some(next_font);
        }
        if start < text.units.len() {
            let properties = font
                .map(|f| fonts.get(&f).cloned().context("missing prepared rich FONT"))
                .transpose()?
                .unwrap_or_default();
            body.push_str(&format!(
                "<{p}r>{properties}{}</{p}r>",
                text_xml(&text.units[start..], p)
            ));
        }
    }
    // DYNAMIC: frozen ExtRst types/alignment controls are not emitted by the
    // reference. Original extension bytes remain in the model and evidence.
    Ok(format!("<{p}si>{body}</{p}si>"))
}

fn writer_is_equivalent(data: &BiffWorkbook) -> bool {
    let mut identities = BTreeSet::new();
    data.shared_strings.strings.iter().all(|t| {
        t.runs.is_none()
            && t.extension.is_none()
            && identities.insert(t.units.as_slice())
            && !t.units.is_empty()
            && t.units.iter().all(|&u| {
                u >= 32
                    && !(0xD800..=0xDFFF).contains(&u)
                    && !matches!(u, 0xFFFE | 0xFFFF)
                    && (u == 32 || !char::from_u32(u.into()).unwrap().is_whitespace())
            })
    })
}

fn prefixed(xml: &str, node: roxmltree::Node<'_, '_>) -> Result<String> {
    let p = element_prefix(xml, node)?;
    Ok(if p.is_empty() { p } else { format!("{p}:") })
}

impl XlsxEditor {
    fn ensure_conversion_strings_part(&mut self) -> Result<String> {
        if let Some(part) = &self.shared_strings_part {
            return Ok(part.clone());
        }
        let folder = self
            .workbook_part
            .rsplit_once('/')
            .map(|v| v.0)
            .unwrap_or("");
        let part = if folder.is_empty() {
            "sharedStrings.xml".to_owned()
        } else {
            format!("{folder}/sharedStrings.xml")
        };
        ensure!(
            !self.parts.iter().any(|p| p.name == part),
            "unbound sharedStrings part already exists"
        );
        let rels_path = relationships_part_path(&self.workbook_part);
        let rels = part_text(&self.parts, &rels_path)?;
        let doc = Document::parse(&rels)?;
        let root = doc.root_element();
        let p = prefixed(&rels, root)?;
        let mut n = 0;
        while root
            .children()
            .any(|r| r.attribute("Id") == Some(format!("rIdSstImport{n}").as_str()))
        {
            n += 1;
        }
        let mut inner = element_inner(&rels, root)?;
        inner.push_str(&format!("<{p}Relationship Id=\"rIdSstImport{n}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>"));
        let rels = replace_node(&rels, root, &inner, &BTreeMap::new(), &BTreeSet::new())?;
        self.set_part_text(&rels_path, &rels)?;
        let types = part_text(&self.parts, "[Content_Types].xml")?;
        let doc = Document::parse(&types)?;
        let root = doc.root_element();
        let p = prefixed(&types, root)?;
        let mut inner = element_inner(&types, root)?;
        inner.push_str(&format!("<{p}Override PartName=\"/{}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>",escape_attr(&part)));
        let types = replace_node(&types, root, &inner, &BTreeMap::new(), &BTreeSet::new())?;
        self.set_part_text("[Content_Types].xml", &types)?;
        self.parts.push(Part {
            name: part.clone(),
            bytes: format!("<sst xmlns=\"{MAIN_NS}\"/>").into_bytes(),
            compression: zip::CompressionMethod::Deflated,
            is_dir: false,
        });
        self.shared_strings_part = Some(part.clone());
        Ok(part)
    }

    pub(crate) fn apply_biff_shared_strings(
        &mut self,
        data: &BiffWorkbook,
    ) -> Result<TextMappingSummary> {
        if data.shared_strings.strings.is_empty() || writer_is_equivalent(data) {
            return Ok(TextMappingSummary::default());
        }
        let part = self.ensure_conversion_strings_part()?;
        let old = part_text(&self.parts, &part)?;
        let doc = Document::parse(&old)?;
        let root = doc.root_element();
        let p = prefixed(&old, root)?;
        let old_items: Vec<_> = root
            .children()
            .filter(|n| n.is_element() && n.tag_name().name() == "si")
            .map(|n| old[n.range()].to_owned())
            .collect();
        let mut rich_fonts = BTreeMap::new();
        for text in &data.shared_strings.strings {
            for &(start, font) in text.runs.as_deref().unwrap_or_default() {
                if usize::from(start) < text.units.len() && !rich_fonts.contains_key(&font) {
                    rich_fonts.insert(
                        font,
                        crate::xls_font_conversion::rich_font_xml(&data.styles, font, &p)?,
                    );
                }
            }
        }
        let mut items = (0..data.shared_strings.strings.len())
            .map(|i| string_xml(data, i, &p, &rich_fonts))
            .collect::<Result<Vec<_>>>()?;
        let mut fallbacks = BTreeMap::new();
        let mut references = 0;
        let mut summary = TextMappingSummary::default();
        for (name, source_refs) in &data.cell_shared_string_refs {
            let sheet = self.sheet(name)?.clone();
            let xml = part_text(&self.parts, &sheet.part)?;
            let worksheet = Document::parse(&xml)?;
            let mut edits = Vec::new();
            let mut found = BTreeSet::new();
            for cell in worksheet.descendants().filter(|n| {
                n.has_tag_name((MAIN_NS, "c"))
                    && n.parent().is_some_and(|p| p.has_tag_name((MAIN_NS, "row")))
            }) {
                let coord = CellCoord::parse(
                    cell.attribute("r")
                        .context("converted text cell lacks reference")?,
                )?;
                let source = source_refs.get(&(coord.row - 1, coord.col - 1));
                let index = if let Some(&index) = source {
                    ensure!(
                        direct_child(cell, "f").is_none(),
                        "LABELSST aliases converted formula"
                    );
                    found.insert((coord.row - 1, coord.col - 1));
                    summary.rebound_cells += 1;
                    let text = &data.shared_strings.strings[index as usize];
                    summary.rich_cells += usize::from(
                        !text.units.is_empty() && text.runs.as_ref().is_some_and(|r| !r.is_empty()),
                    );
                    index as usize
                } else if cell.attribute("t") == Some("s") {
                    let index = direct_child(cell, "v")
                        .and_then(|v| v.text())
                        .context("converted string lacks SST reference")?
                        .parse::<usize>()?;
                    if let Some(&mapped) = fallbacks.get(&index) {
                        mapped
                    } else {
                        let value = old_items
                            .get(index)
                            .context("converted string reference outside SST")?
                            .clone();
                        let mapped = items.len();
                        items.push(value);
                        fallbacks.insert(index, mapped);
                        mapped
                    }
                } else {
                    continue;
                };
                references += 1;
                let cp = prefixed(&xml, cell)?;
                let changed = replace_markup(
                    &xml[cell.range()],
                    &format!("<{cp}v>{index}</{cp}v>"),
                    &BTreeMap::from([("t".to_owned(), "s".to_owned())]),
                    &BTreeSet::new(),
                )?;
                edits.push((cell.range(), changed));
            }
            ensure!(
                found.len() == source_refs.len(),
                "converted worksheet lost a LABELSST cell"
            );
            let mut changed = String::with_capacity(xml.len());
            let mut offset = 0;
            for (range, markup) in edits {
                ensure!(range.start >= offset, "overlapping SST cell edits");
                changed.push_str(&xml[offset..range.start]);
                changed.push_str(&markup);
                offset = range.end;
            }
            changed.push_str(&xml[offset..]);
            self.set_part_text(&sheet.part, &changed)?;
        }
        let sst = replace_node(
            &old,
            root,
            &items.concat(),
            &BTreeMap::from([
                ("count".to_owned(), references.to_string()),
                ("uniqueCount".to_owned(), items.len().to_string()),
            ]),
            &BTreeSet::new(),
        )?;
        self.set_part_text(&part, &sst)?;
        Ok(summary)
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn creates_missing_shared_string_part_relationship_and_content_type() {
        use super::*;
        use std::io::Read;
        let dir = std::env::temp_dir().join(format!(
            "spire-sst-part-{}-{}",
            std::process::id(),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        std::fs::create_dir(&dir).unwrap();
        let seed = dir.join("seed.xlsx");
        let output = dir.join("converted.xlsx");
        let mut workbook = rust_xlsxwriter::Workbook::new();
        workbook
            .add_worksheet()
            .write_blank(0, 0, &rust_xlsxwriter::Format::new().set_bold())
            .unwrap();
        workbook.save(&seed).unwrap();
        let mut editor = XlsxEditor::open(&seed).unwrap();
        assert!(editor.shared_strings_part.is_none());
        let source = BiffWorkbook {
            shared_strings: crate::xls_strings::SharedStringTable {
                total: 1,
                strings: vec![crate::xls_strings::SharedStringRecord::default()],
            },
            cell_shared_string_refs: vec![("Sheet1".to_owned(), BTreeMap::from([((0, 0), 0)]))],
            ..Default::default()
        };
        assert_eq!(
            editor
                .apply_biff_shared_strings(&source)
                .unwrap()
                .rebound_cells,
            1
        );
        editor.save(&output).unwrap();
        let mut archive = zip::ZipArchive::new(std::fs::File::open(&output).unwrap()).unwrap();
        for (name, element, key, value) in [
            (
                "xl/_rels/workbook.xml.rels",
                "Relationship",
                "Type",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
            ),
            (
                "[Content_Types].xml",
                "Override",
                "ContentType",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
            ),
        ] {
            let mut xml = String::new();
            archive
                .by_name(name)
                .unwrap()
                .read_to_string(&mut xml)
                .unwrap();
            let doc = Document::parse(&xml).unwrap();
            assert_eq!(
                doc.descendants()
                    .filter(|n| n.has_tag_name(element) && n.attribute(key) == Some(value))
                    .count(),
                1
            );
        }
        let mut xml = String::new();
        archive
            .by_name("xl/sharedStrings.xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        let doc = Document::parse(&xml).unwrap();
        assert_eq!(doc.root_element().attribute("uniqueCount"), Some("1"));
        drop(archive);
        let reopened = XlsxEditor::open(&output).unwrap();
        assert!(reopened.shared_strings_part.is_some());
        std::fs::remove_file(output).unwrap();
        std::fs::remove_file(seed).unwrap();
        std::fs::remove_dir(dir).unwrap();
    }
}
