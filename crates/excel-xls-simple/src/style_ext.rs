use crate::biff::word;
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::{Color, FontScheme};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Default)]
pub(super) struct Records<'a> {
    pub crc: Vec<&'a [u8]>,
    pub xfs: Vec<&'a [u8]>,
}

type Properties<'a> = BTreeMap<u16, &'a [u8]>;

impl<'a> Records<'a> {
    pub fn properties(
        &self,
        base: &[&[u8]],
        notices: &mut Vec<String>,
    ) -> BTreeMap<u16, Properties<'a>> {
        if self.xfs.is_empty() {
            return BTreeMap::new();
        }
        if let Err(error) = self.check_crc(base) {
            notices.push(format!("高级样式扩展未迁移，已使用 BIFF 基础样式：{error}"));
            return BTreeMap::new();
        }
        let mut result = BTreeMap::new();
        let mut duplicates = BTreeSet::new();
        for &record in &self.xfs {
            match read_xf(record, base.len()) {
                Ok((index, props)) => {
                    if duplicates.contains(&index) || result.insert(index, props).is_some() {
                        if duplicates.insert(index) {
                            notices.push(format!("XF {index} 的高级样式记录重复，已使用基础样式"));
                        }
                        result.remove(&index);
                    }
                }
                Err(error) => notices.push(format!("一条高级样式记录未迁移：{error}")),
            }
        }
        result
    }

    fn check_crc(&self, base: &[&[u8]]) -> Result<()> {
        let [record] = self.crc.as_slice() else {
            bail!("缺少或重复的 XFCRC");
        };
        ensure!(
            record.len() == 20 && word(record) == 0x087c,
            "XFCRC 记录无效"
        );
        ensure!(
            usize::from(word(&record[14..])) == base.len() && (16..=4050).contains(&base.len()),
            "XFCRC 的样式数量不符"
        );
        let expected = u32::from_le_bytes(record[16..20].try_into()?);
        // MS-OSHARED 2.4.3, polynomial 0xAF, initial value zero.
        let mut crc = 0u32;
        for &byte in base.iter().flat_map(|xf| xf.iter()) {
            crc ^= u32::from(byte) << 24;
            for _ in 0..8 {
                crc = (crc << 1) ^ if crc & 0x8000_0000 != 0 { 0xAF } else { 0 };
            }
        }
        ensure!(crc == expected, "XFCRC 校验不匹配");
        Ok(())
    }
}

fn read_xf(raw: &[u8], base_count: usize) -> Result<(u16, Properties<'_>)> {
    ensure!(raw.len() >= 20 && word(raw) == 0x087d, "XFExt 记录头无效");
    let index = word(&raw[14..]);
    ensure!(
        usize::from(index) < base_count,
        "XFExt 引用了不存在的 XF {index}"
    );
    let count = word(&raw[18..]);
    let mut remaining = &raw[20..];
    let mut props = BTreeMap::new();
    for _ in 0..count {
        let header = remaining.get(..4).context("ExtProp 记录头截断")?;
        let kind = word(header);
        let size = usize::from(word(&header[2..]));
        let value = remaining.get(4..size).context("ExtProp 长度无效")?;
        ensure!(
            props.insert(kind, value).is_none(),
            "XF {index} 的 ExtProp {kind:#06x} 重复"
        );
        remaining = &remaining[size..];
    }
    ensure!(remaining.is_empty(), "XF {index} 的 ExtProp 数量或长度不符");
    Ok((index, props))
}

#[derive(Default)]
pub(super) struct OOXMLStyles {
    pub theme: Option<String>,
    theme_version: u32,
    colors: BTreeMap<u32, String>,
    gradients: BTreeMap<u32, String>,
    by_attributes: BTreeMap<String, u32>,
    reserved_rgb: BTreeSet<u32>,
    next_marker: u32,
}

impl OOXMLStyles {
    pub fn new(
        theme: Option<(&str, u32)>,
        indexed_rgb: impl Iterator<Item = u32>,
        props: &BTreeMap<u16, Properties<'_>>,
    ) -> Self {
        let mut reserved_rgb = indexed_rgb.collect::<BTreeSet<_>>();
        for data in props.values().flat_map(|p| p.values()) {
            if data.len() == 16 && word(data) == 2 {
                reserved_rgb.insert(u32::from_be_bytes([0, data[4], data[5], data[6]]));
            }
        }
        let theme = theme.filter(|(xml, _)| valid_theme_xml(xml));
        Self {
            theme: theme.map(|(xml, _)| xml.to_owned()),
            theme_version: theme.map_or(0, |(_, version)| version),
            reserved_rgb,
            next_marker: 0xfb_0000,
            ..Default::default()
        }
    }

    pub fn needs_style_patch(&self) -> bool {
        !self.colors.is_empty() || !self.gradients.is_empty()
    }

    pub fn has_theme(&self) -> bool {
        self.theme.is_some()
    }

    pub fn workbook_xml(&self, xml: &mut String) -> Result<()> {
        let document = Document::parse(xml)?;
        let props = document
            .root_element()
            .children()
            .find(|node| node.has_tag_name((crate::package::SHEET_NS, "workbookPr")))
            .context("missing generated workbook properties for theme version")?;
        let version = props.attribute_node("defaultThemeVersion");
        // Excel uses this flag to choose a built-in theme even when a theme
        // part is present. A custom BIFF theme has no flag in Excel SaveAs.
        match (version, self.theme_version) {
            (Some(attribute), 0) => xml.replace_range(attribute.range(), ""),
            (Some(attribute), version) => {
                xml.replace_range(attribute.range_value(), &version.to_string())
            }
            (None, 0) => (),
            (None, version) => {
                let start = props.range().start + "<workbookPr".len();
                xml.insert_str(start, &format!(r#" defaultThemeVersion="{version}""#));
            }
        }
        Ok(())
    }

    pub fn color(
        &mut self,
        raw: &[u8],
        indexed_rgb: impl FnOnce(u32) -> Option<u32>,
    ) -> Result<Option<Color>> {
        ensure!(raw.len() == 16, "FullColorExt 长度无效");
        let kind = word(raw);
        let tint = i16::from_le_bytes(raw[2..4].try_into()?);
        let value = u32::from_le_bytes(raw[4..8].try_into()?);
        let rgb = match kind {
            0 if value == 0 && tint == 0 => return Ok(Some(Color::Automatic)),
            4 if value == 0 && tint == 0 => return Ok(None),
            1 => Some(indexed_rgb(value).context("扩展颜色索引无法解析")?),
            2 => Some(u32::from_be_bytes([0, raw[4], raw[5], raw[6]])),
            3 if value < 12 => {
                ensure!(self.has_theme(), "无法安全迁移源主题");
                None
            }
            _ => bail!("FullColorExt 色彩类型或主题索引无效"),
        };
        if let Some(rgb) = rgb.filter(|_| tint == 0) {
            return Ok(Some(Color::RGB(rgb)));
        }
        let mut attributes = rgb.map_or_else(
            || format!(r#"theme="{value}""#),
            |rgb| format!(r#"rgb="FF{rgb:06X}""#),
        );
        if tint != 0 {
            let tint = (f64::from(tint) / 32767.0).max(-1.0);
            attributes.push_str(&format!(r#" tint="{tint}""#));
        }

        // The writer only supports predefined theme shades. Use a private RGB
        // outside the source palette and replace it in the generated style part.
        let marker = if let Some(marker) = self.by_attributes.get(&attributes) {
            *marker
        } else {
            let marker = self.allocate_marker()?;
            self.colors.insert(marker, attributes.clone());
            self.by_attributes.insert(attributes, marker);
            marker
        };
        Ok(Some(Color::RGB(marker)))
    }

    pub fn gradient(
        &mut self,
        raw: &[u8],
        indexed_rgb: impl Fn(u32) -> Option<u32>,
    ) -> Result<Color> {
        let fill = crate::gradient::read(raw, self.has_theme(), indexed_rgb)?;
        let marker = if let Some(marker) = self.by_attributes.get(&fill) {
            *marker
        } else {
            let marker = self.allocate_marker()?;
            self.gradients.insert(marker, fill.clone());
            self.by_attributes.insert(fill, marker);
            marker
        };
        Ok(Color::RGB(marker))
    }

    fn allocate_marker(&mut self) -> Result<u32> {
        while self.reserved_rgb.contains(&self.next_marker) {
            self.next_marker += 1;
        }
        ensure!(self.next_marker <= 0xff_ffff, "扩展样式颜色过多");
        let marker = self.next_marker;
        self.next_marker += 1;
        Ok(marker)
    }

    pub fn style_xml(&self, xml: &mut String) -> Result<()> {
        let document = Document::parse(xml)?;
        let mut edits = Vec::new();
        for parent in document
            .root_element()
            .children()
            .filter(|node| matches!(node.tag_name().name(), "fonts" | "fills" | "borders"))
        {
            for node in parent
                .descendants()
                .filter(|node| matches!(node.tag_name().name(), "color" | "fgColor" | "bgColor"))
            {
                let Some(rgb) = node
                    .attribute("rgb")
                    .and_then(|rgb| rgb.get(2..))
                    .and_then(|rgb| u32::from_str_radix(rgb, 16).ok())
                else {
                    continue;
                };
                // Keep fill IDs and cell style indexes as assigned by rust_xlsxwriter.
                let solid_fill = node.parent_element().filter(|pattern| {
                    parent.has_tag_name("fills")
                        && node.has_tag_name("fgColor")
                        && pattern.has_tag_name("patternFill")
                        && pattern.attribute("patternType") == Some("solid")
                });
                if let (Some(fill), Some(pattern)) = (self.gradients.get(&rgb), solid_fill) {
                    edits.push((pattern.range(), fill.clone()));
                } else if let Some(attributes) = self.colors.get(&rgb) {
                    edits.push((
                        node.range(),
                        format!("<{} {attributes}/>", node.tag_name().name()),
                    ));
                }
            }
        }
        edits.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
        for (range, text) in edits {
            xml.replace_range(range, &text);
        }
        Ok(())
    }
}

fn valid_theme_xml(xml: &str) -> bool {
    const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let Ok(document) = Document::parse(xml) else {
        return false;
    };
    let root = document.root_element();
    root.has_tag_name((DRAWING, "theme"))
        && root
            .children()
            .filter(|n| n.has_tag_name((DRAWING, "themeElements")))
            .any(|n| {
                ["clrScheme", "fontScheme", "fmtScheme"]
                    .into_iter()
                    .all(|name| {
                        n.children()
                            .filter(|c| c.has_tag_name((DRAWING, name)))
                            .count()
                            == 1
                    })
            })
        && !root
            .descendants()
            .any(|n| n.attributes().any(|a| a.namespace() == Some(REL)))
}

pub(super) fn font_scheme(data: &[u8]) -> Result<FontScheme> {
    // Excel also emits the scheme as a single byte in XFExt.
    Ok(match data {
        [0] | [0, 0] => FontScheme::None,
        [1] | [1, 0] => FontScheme::Headings,
        [2] | [2, 0] => FontScheme::Body,
        _ => bail!("字体主题绑定无效"),
    })
}

#[cfg(test)]
mod tests {
    use super::{font_scheme, OOXMLStyles, Records};
    use anyhow::Result;
    use rust_xlsxwriter::{Color, FontScheme};
    use std::collections::BTreeMap;

    #[test]
    fn xfext_bad_property_and_bad_checksum_keep_other_styles_safe() {
        let base = [0u8; 20];
        let base = [&base[..]; 16];
        let mut crc = [0u8; 20];
        crc[..2].copy_from_slice(&0x087cu16.to_le_bytes());
        crc[14] = 16;

        let mut good = vec![0u8; 20];
        good[..2].copy_from_slice(&0x087du16.to_le_bytes());
        good[14] = 2;
        good[18] = 1;
        good.extend_from_slice(&[0x0e, 0, 5, 0, 2]);
        let mut bad = good.clone();
        bad[14] = 3;
        bad[22] = 3; // ExtProp cannot be shorter than its header.

        let records = Records {
            crc: vec![&crc],
            xfs: vec![&good, &bad],
        };
        let mut notices = Vec::new();
        let parsed = records.properties(&base, &mut notices);
        assert_eq!(parsed[&2][&0x0e], &[2]);
        assert!(!parsed.contains_key(&3));
        assert!(notices.iter().any(|text| text.contains("ExtProp 长度无效")));

        crc[16] = 1;
        let records = Records {
            crc: vec![&crc],
            xfs: vec![&good],
        };
        let mut notices = Vec::new();
        assert!(records.properties(&base, &mut notices).is_empty());
        assert!(notices.iter().any(|text| text.contains("XFCRC 校验不匹配")));
    }

    #[test]
    fn xfext_theme_color_and_tint_only_replace_private_style_colors() -> Result<()> {
        let embedded = r#"<theme xmlns="http://schemas.openxmlformats.org/drawingml/2006/main">
            <themeElements><clrScheme/><fontScheme/><fmtScheme/></themeElements></theme>"#;
        let mut styles = OOXMLStyles::new(
            Some((embedded, 202300)),
            [0xfb_0000].into_iter(),
            &BTreeMap::new(),
        );
        let mut color = [0u8; 16];
        color[..2].copy_from_slice(&3u16.to_le_bytes());
        color[2..4].copy_from_slice(&(-32768i16).to_le_bytes());
        color[4] = 9;
        assert_eq!(styles.color(&color, |_| None)?, Some(Color::RGB(0xfb_0001)));
        let mut xml = r#"<styleSheet><fonts><font><color rgb="FFFB0001"/></font>
            <font><color rgb="FFFB0000"/></font></fonts><dxfs><color rgb="FFFB0001"/></dxfs></styleSheet>"#.to_owned();
        styles.style_xml(&mut xml)?;
        assert!(xml.contains(r#"<color theme="9" tint="-1"/>"#));
        assert!(xml.contains(r#"<color rgb="FFFB0000"/>"#));
        assert!(xml.contains(r#"<dxfs><color rgb="FFFB0001"/></dxfs>"#));
        assert_eq!(font_scheme(&[2])?, FontScheme::Body);
        assert_eq!(font_scheme(&[1, 0])?, FontScheme::Headings);
        assert!(font_scheme(&[3]).is_err());
        assert!(OOXMLStyles::default().color(&color, |_| None).is_err());
        let mut book = format!(
            r#"<workbook xmlns="{}"><workbookPr defaultThemeVersion="124226"/></workbook>"#,
            crate::package::SHEET_NS
        );
        styles.workbook_xml(&mut book)?;
        assert!(book.contains(r#"defaultThemeVersion="202300""#));
        styles.theme_version = 0;
        styles.workbook_xml(&mut book)?;
        assert!(!book.contains("defaultThemeVersion"));
        Ok(())
    }
}
