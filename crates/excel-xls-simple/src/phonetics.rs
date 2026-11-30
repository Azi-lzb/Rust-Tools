use crate::biff::word;
use crate::package::{cell_nodes, SHEET_NS};
use crate::style::StyleRecords;
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::BTreeMap;
use std::io::{Read, Seek};
use zip::ZipArchive;

#[derive(Clone)]
pub struct PhoneticProperties {
    font: String,
    kind: &'static str,
    alignment: &'static str,
}

impl PhoneticProperties {
    pub fn empty_extension(data: &[u8], styles: &StyleRecords<'_>) -> Result<Self> {
        // Excel also stores two zero padding bytes for empty ExtRst payloads.
        ensure!(
            matches!(data.len(), 14 | 16)
                && word(data) == 1
                && usize::from(word(&data[2..])) + 4 == data.len()
                && data[8..].iter().all(|&byte| byte == 0),
            "含实际注音文字、标注范围或未识别的 ExtRst"
        );
        Self::read(&data[4..8], styles)
    }

    pub fn sheet_default(data: &[u8], styles: &StyleRecords<'_>) -> Result<Self> {
        ensure!(
            data.len() == 6 && word(&data[4..]) == 0,
            "源表包含可见注音范围或未识别的 PhoneticInfo"
        );
        Self::read(&data[..4], styles)
    }

    fn read(data: &[u8], styles: &StyleRecords<'_>) -> Result<Self> {
        let settings = word(&data[2..]);
        Ok(Self {
            font: styles.phonetic_font_xml(word(data))?,
            kind: [
                "halfwidthKatakana",
                "fullwidthKatakana",
                "Hiragana",
                "noConversion",
            ][usize::from(settings & 3)],
            alignment: ["noControl", "left", "center", "distributed"]
                [usize::from((settings >> 2) & 3)],
        })
    }

    fn xml(&self, font_id: usize) -> String {
        format!(
            r#"<phoneticPr fontId="{font_id}" type="{}" alignment="{}"/>"#,
            self.kind, self.alignment
        )
    }
}

#[derive(Default)]
pub struct SheetPhonetics {
    pub default: Option<PhoneticProperties>,
    pub cells: BTreeMap<String, (String, PhoneticProperties)>,
}

impl SheetPhonetics {
    pub(super) fn is_empty(&self) -> bool {
        self.default.is_none() && self.cells.is_empty()
    }
}

#[derive(Default)]
pub(super) struct PackagePhonetics {
    fonts: Vec<String>,
    strings: Vec<String>,
    pub sheets: BTreeMap<String, SheetPatch>,
}

impl PackagePhonetics {
    pub fn prepare<R: Read + Seek>(
        sheets: &[crate::biff::Sheet],
        zip: &mut ZipArchive<R>,
        omitted: &mut Vec<String>,
    ) -> Result<Self> {
        let mut package = Self::default();
        if sheets.iter().all(|sheet| sheet.layout.phonetics.is_empty()) {
            return Ok(package);
        }
        let mut styles = zip_text(zip, "xl/styles.xml")?;
        let document = Document::parse(&styles)?;
        let fonts = document
            .root_element()
            .children()
            .find(|n| n.has_tag_name((SHEET_NS, "fonts")))
            .context("缺少生成的字体表")?;
        let mut font_ids = fonts
            .children()
            .filter(Node::is_element)
            .enumerate()
            .map(|(id, font)| (styles[font.range()].to_owned(), id))
            .collect::<BTreeMap<_, _>>();
        let previous_font_count = fonts.children().filter(Node::is_element).count();
        let uses_strings = sheets
            .iter()
            .any(|sheet| !sheet.layout.phonetics.cells.is_empty());
        let mut strings = if uses_strings {
            zip_text(zip, "xl/sharedStrings.xml")?
        } else {
            String::new()
        };
        let strings_doc = uses_strings
            .then(|| Document::parse(&strings))
            .transpose()?;
        let items: Vec<_> = strings_doc
            .iter()
            .flat_map(|doc| doc.root_element().children())
            .filter(|node| node.has_tag_name((SHEET_NS, "si")))
            .collect();
        let mut rebindings = BTreeMap::new();
        let mut properties_xml = |settings: &PhoneticProperties| {
            let id = *font_ids.entry(settings.font.clone()).or_insert_with(|| {
                let id = previous_font_count + package.fonts.len();
                package.fonts.push(settings.font.clone());
                id
            });
            settings.xml(id)
        };
        for (index, sheet) in sheets.iter().enumerate() {
            let data = &sheet.layout.phonetics;
            if data.is_empty() {
                continue;
            }
            let path = format!("xl/worksheets/sheet{}.xml", index + 1);
            let mut patch = SheetPatch::default();
            patch.default = data.default.as_ref().map(&mut properties_xml);
            if !data.cells.is_empty() {
                let sheet_xml = zip_text(zip, &path)?;
                let doc = Document::parse(&sheet_xml)?;
                let mut matched = 0;
                for cell in cell_nodes(&doc) {
                    let address = cell.attribute("r").unwrap_or_default();
                    let Some((expected, settings)) = data.cells.get(address) else {
                        continue;
                    };
                    let entry =
                        shared_index(cell).and_then(|index| Some((index, *items.get(index)?)));
                    let Some((old, item)) = entry.filter(|(_, item)| {
                        item.descendants()
                            .filter(|node| node.has_tag_name((SHEET_NS, "t")))
                            .filter_map(|node| node.text())
                            .flat_map(str::bytes)
                            .eq(expected.bytes())
                    }) else {
                        continue;
                    };
                    let Some(inner) = strings[item.range()]
                        .strip_prefix("<si>")
                        .and_then(|item| item.strip_suffix("</si>"))
                    else {
                        continue;
                    };
                    let attributes = properties_xml(settings);
                    let new = *rebindings
                        .entry((old, attributes.clone()))
                        .or_insert_with(|| {
                            let id = items.len() + package.strings.len();
                            package
                                .strings
                                .push(format!("<si>{inner}{attributes}</si>"));
                            id
                        });
                    patch.cells.insert(address.to_owned(), (old, new));
                    matched = patch.cells.len();
                }
                if matched != data.cells.len() {
                    omitted.push(format!(
                        "工作表「{}」有 {} 个单元格的注音设置无法与生成的共享字符串核对，保留基础文字",
                        sheet.name, data.cells.len() - matched
                    ));
                }
            }
            package.sheets.insert(path, patch);
        }
        // Validate both tables before a worksheet can reference the new IDs.
        package.patch_styles(&mut styles)?;
        package.patch_strings(&mut strings)?;
        Ok(package)
    }

    pub fn has_fonts(&self) -> bool {
        !self.fonts.is_empty()
    }

    pub fn has_strings(&self) -> bool {
        !self.strings.is_empty()
    }

    pub fn patch_styles(&self, xml: &mut String) -> Result<()> {
        if !self.has_fonts() {
            return Ok(());
        }
        let doc = Document::parse(xml)?;
        let fonts = doc
            .root_element()
            .children()
            .find(|n| n.has_tag_name((SHEET_NS, "fonts")))
            .context("缺少生成的字体表")?;
        let edits = append_children(xml, fonts, "count", "</fonts>", &self.fonts)?;
        apply(xml, edits);
        Ok(())
    }

    pub fn patch_strings(&self, xml: &mut String) -> Result<()> {
        if !self.has_strings() {
            return Ok(());
        }
        let doc = Document::parse(xml)?;
        let edits = append_children(
            xml,
            doc.root_element(),
            "uniqueCount",
            "</sst>",
            &self.strings,
        )?;
        apply(xml, edits);
        Ok(())
    }
}

#[derive(Default)]
pub(super) struct SheetPatch {
    default: Option<String>,
    cells: BTreeMap<String, (usize, usize)>,
}

impl SheetPatch {
    pub fn patch_xml(self, xml: &mut String) -> Result<()> {
        let doc = Document::parse(xml)?;
        let mut edits = Vec::new();
        for cell in cell_nodes(&doc) {
            let Some(&(source, target)) = cell
                .attribute("r")
                .and_then(|address| self.cells.get(address))
            else {
                continue;
            };
            ensure!(
                shared_index(cell) == Some(source),
                "生成的共享字符串索引变化"
            );
            let value = cell
                .children()
                .find(|node| node.has_tag_name((SHEET_NS, "v")))
                .and_then(|node| node.first_child())
                .context("缺少共享字符串索引")?;
            edits.push((value.range(), target.to_string()));
        }
        ensure!(
            edits.len() == self.cells.len(),
            "找不到需要迁移注音的单元格"
        );
        if let Some(default) = self.default {
            let next = doc
                .root_element()
                .children()
                .find(|node| {
                    node.tag_name().namespace() == Some(SHEET_NS)
                        && matches!(
                            node.tag_name().name(),
                            "conditionalFormatting"
                                | "dataValidations"
                                | "hyperlinks"
                                | "printOptions"
                                | "pageMargins"
                        )
                })
                .context("找不到工作表注音设置插入点")?
                .range()
                .start;
            edits.push((next..next, default));
        }
        apply(xml, edits);
        Ok(())
    }
}

type Edit = (std::ops::Range<usize>, String);

fn shared_index(cell: Node<'_, '_>) -> Option<usize> {
    if cell.attribute("t") != Some("s") {
        return None;
    }
    cell.children()
        .find(|node| node.has_tag_name((SHEET_NS, "v")))?
        .text()?
        .parse()
        .ok()
}

fn append_children(
    xml: &str,
    parent: Node<'_, '_>,
    count: &str,
    closing: &str,
    items: &[String],
) -> Result<Vec<Edit>> {
    let total = parent.children().filter(Node::is_element).count() + items.len();
    let count = parent
        .attribute_node(count)
        .context("生成的 XML 缺少计数属性")?;
    let end = parent.range().end;
    ensure!(xml[..end].ends_with(closing), "生成的 XML 缺少闭合标签");
    let at = end - closing.len();
    Ok(vec![
        (count.range_value(), total.to_string()),
        (at..at, items.concat()),
    ])
}

fn apply(xml: &mut String, mut edits: Vec<Edit>) {
    edits.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
    for (range, value) in edits {
        xml.replace_range(range, &value);
    }
}

fn zip_text<R: Read + Seek>(zip: &mut ZipArchive<R>, path: &str) -> Result<String> {
    let mut text = String::new();
    zip.by_name(path)?.read_to_string(&mut text)?;
    Ok(text)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::collections::BTreeSet;

    #[test]
    fn phonetics_preserves_empty_settings_and_reports_nonempty_annotations() -> Result<()> {
        let font = [
            180, 0, 0, 0, 255, 127, 144, 1, 0, 0, 0, 0, 134, 0, 2, 0, b'A', b'B',
        ];
        let mut styles = StyleRecords::default();
        styles.read(0x31, &font, &mut BTreeSet::new())?;
        let mut raw = [1, 0, 12, 0, 0, 0, 0x37, 0, 0, 0, 0, 0, 0, 0, 0, 0];
        let props = PhoneticProperties::empty_extension(&raw, &styles)?;
        assert!(props.font.contains(r#"<sz val="9"/><name val="AB"/>"#));
        assert!(props.font.contains(r#"<charset val="134"/>"#));
        assert_eq!(
            props.xml(5),
            r#"<phoneticPr fontId="5" type="noConversion" alignment="left"/>"#
        );
        let sheet = PhoneticProperties::sheet_default(&[0, 0, 0x37, 0, 0, 0], &styles)?;
        assert_eq!(sheet.xml(5), props.xml(5));
        raw[10] = 1;
        assert!(PhoneticProperties::empty_extension(&raw, &styles).is_err());
        assert!(PhoneticProperties::sheet_default(&[0, 0, 0x37, 0, 1, 0], &styles).is_err());
        Ok(())
    }
}
