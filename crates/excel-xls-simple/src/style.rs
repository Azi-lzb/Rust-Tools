use crate::biff::{unicode, word};
use crate::style_ext::{self, OOXMLStyles};
use crate::theme::ThemePalette;
use anyhow::{ensure, Context, Result};
use rust_xlsxwriter::{
    Color, Format, FormatAlign as Align, FormatBorder as Border, FormatDiagonalBorder as Diagonal,
    FormatPattern as Pattern, FormatScript, FormatUnderline,
};
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

// BIFF8 default indexed palette (indices 8–63).
const PALETTE: [u32; 56] = [
    0x000000, 0xffffff, 0xff0000, 0x00ff00, 0x0000ff, 0xffff00, 0xff00ff, 0x00ffff, 0x800000,
    0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xc0c0c0, 0x808080, 0x9999ff, 0x993366,
    0xffffcc, 0xccffff, 0x660066, 0xff8080, 0x0066cc, 0xccccff, 0x000080, 0xff00ff, 0xffff00,
    0x00ffff, 0x800080, 0x800000, 0x008080, 0x0000ff, 0x00ccff, 0xccffff, 0xccffcc, 0xffff99,
    0x99ccff, 0xff99cc, 0xcc99ff, 0xffcc99, 0x3366ff, 0x33cccc, 0x99cc00, 0xffcc00, 0xff9900,
    0xff6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366,
    0x333399, 0x333333,
];

#[derive(Default)]
pub struct StyleRecords<'a> {
    fonts: Vec<&'a [u8]>,
    xfs: Vec<&'a [u8]>,
    custom: BTreeMap<u16, String>,
    table_styles: Vec<&'a [u8]>,
    palette: Vec<u32>,
    extensions: style_ext::Records<'a>,
    pub theme: ThemePalette<'a>,
}

impl<'a> StyleRecords<'a> {
    pub fn read(
        &mut self,
        kind: u16,
        data: &'a [u8],
        _notices: &mut BTreeSet<&'static str>,
    ) -> Result<()> {
        self.theme.record(kind, data);
        match kind {
            0x0031 => {
                self.fonts.push(data);
                ensure!(data.len() >= 16, "truncated BIFF8 FONT");
            }
            0x00e0 => {
                self.xfs.push(data);
                ensure!(data.len() == 20, "invalid BIFF8 XF");
            }
            0x041e => {
                ensure!(data.len() >= 5, "truncated BIFF8 FORMAT");
                self.custom.insert(
                    word(data),
                    unicode(&data[5..], usize::from(word(&data[2..])), data[4])?,
                );
            }
            0x088e => self.table_styles.push(data),
            0x0092 => {
                let header = data.get(..2).context("truncated PALETTE")?;
                ensure!(
                    data.len() == 2 + usize::from(word(header)) * 4,
                    "invalid PALETTE length"
                );
                self.palette = data[2..]
                    .chunks_exact(4)
                    .map(|rgb| u32::from_be_bytes([0, rgb[0], rgb[1], rgb[2]]))
                    .collect();
            }
            0x087c => self.extensions.crc.push(data),
            0x087d => self.extensions.xfs.push(data),
            _ => {}
        }
        Ok(())
    }

    pub fn indexed_rgb(&self, index: u32) -> Option<u32> {
        match index {
            0..=7 => Some(PALETTE[index as usize]),
            8..=63 => {
                let index = (index - 8) as usize;
                Some(self.palette.get(index).copied().unwrap_or(PALETTE[index]))
            }
            _ => None,
        }
    }

    pub fn sheet_tab_color(
        &self,
        data: &[u8],
        mut report: impl FnMut(anyhow::Error),
    ) -> Result<Option<String>> {
        ensure!(
            matches!(data.len(), 20 | 40) && word(data) == 0x0862,
            "invalid BIFF SheetExt record"
        );
        let size = u32::from_le_bytes(data[12..16].try_into()?);
        ensure!(
            usize::try_from(size)? == data.len(),
            "inconsistent BIFF SheetExt length"
        );
        let index = data[16] & 0x7f;
        // Excel also opens the legacy system-background index as an uncolored
        // tab when no extended tab color is present.
        if index == 0x7f || (data.len() == 20 && index == 0x41) {
            return Ok(None);
        }
        ensure!(
            (8..=63).contains(&index),
            "invalid BIFF tab color palette index"
        );
        if data.len() == 40 && data[20] & 0x7f == index && data[24..28] != [0; 4] {
            match crate::conditional::color_attributes(&mut &data[24..], self) {
                Ok(attributes) => return Ok(Some(attributes)),
                Err(error) => report(error),
            }
        }
        let rgb = self
            .indexed_rgb(u32::from(index))
            .context("unknown tab color palette index")?;
        Ok(Some(format!(r#"rgb="FF{rgb:06X}""#)))
    }

    pub fn custom_number_format(&self, id: u16) -> Option<&str> {
        self.custom.get(&id).map(String::as_str)
    }

    pub fn default_pivot_style(&self) -> Result<String> {
        let [data] = self.table_styles.as_slice() else {
            anyhow::bail!(
                "UNSUPPORTED: missing or repeated BIFF TableStyles for PivotTable default style"
            );
        };
        ensure!(
            data.len() >= 20 && word(data) == 0x088e,
            "invalid BIFF TableStyles"
        );
        let table_chars = usize::from(word(&data[16..]));
        let pivot_chars = usize::from(word(&data[18..]));
        ensure!(
            table_chars <= 255
                && (1..=255).contains(&pivot_chars)
                && data.len() == 20 + 2 * (table_chars + pivot_chars),
            "missing or invalid default PivotTable style name"
        );
        unicode(&data[20 + 2 * table_chars..], pivot_chars, 1)
    }

    fn color(&self, index: u16) -> Color {
        self.indexed_rgb(u32::from(index))
            .map(Color::RGB)
            .unwrap_or(if index == 65 {
                Color::White
            } else {
                Color::Automatic
            })
    }

    pub fn formats(
        &self,
        used: &BTreeSet<u16>,
        notices: &mut BTreeSet<&'static str>,
        extended: bool,
        omitted: &mut Vec<String>,
    ) -> Result<(BTreeMap<u16, Format>, OOXMLStyles)> {
        let properties = if extended {
            self.extensions.properties(&self.xfs, omitted)
        } else {
            if !self.extensions.xfs.is_empty() {
                notices.insert("高级样式扩展按 BIFF 基础样式输出");
            }
            BTreeMap::new()
        };
        let theme = (!properties.is_empty())
            .then(|| self.theme.embedded_theme().ok())
            .flatten();
        let mut style_xml = OOXMLStyles::new(
            theme,
            (0..=63).filter_map(|index| self.indexed_rgb(index)),
            &properties,
        );
        let formats = used.iter()
            .map(|&index| {
                let xf = match self.xf(index) {
                    Ok(xf) => xf,
                    Err(error) if extended => {
                        omitted.push(format!("XF {index} 无法迁移，使用默认单元格格式：{error}"));
                        return Ok((index, Format::new()));
                    }
                    Err(error) => return Err(error),
                };
                let mut format = match self.indexed_font(word(xf)) {
                    Ok(format) => format,
                    Err(error) if extended => {
                        omitted.push(format!("XF {index} 的字体无法迁移，使用默认字体：{error}"));
                        Format::new()
                    }
                    Err(error) => return Err(error),
                };
                if extended && xf[4] & 1 == 0 {
                    format = format.set_unlocked();
                }
                if extended && xf[4] & 2 != 0 {
                    format = format.set_hidden();
                }
                let num = word(&xf[2..]);
                if let Some(custom) = self.custom.get(&num) {
                    format = format.set_num_format(custom);
                } else if num < 164 {
                    format = format.set_num_format_index(num as u8);
                } else if extended {
                    omitted.push(format!(
                        "XF {index} 缺少自定义数字格式 {num}，以常规格式保留可读取的值"
                    ));
                } else {
                    anyhow::bail!("UNSUPPORTED: missing BIFF numeric format {num}");
                }
                let [horizontal, vertical] = [xf[6] & 7, (xf[6] >> 4) & 7];
                format = format.set_align(
                    [
                        Align::General,
                        Align::Left,
                        Align::Center,
                        Align::Right,
                        Align::Fill,
                        Align::Justify,
                        Align::CenterAcross,
                        Align::Distributed,
                    ][usize::from(horizontal)],
                );
                if let Some(vertical) = [
                    Align::Top,
                    Align::VerticalCenter,
                    Align::Bottom,
                    Align::VerticalJustify,
                    Align::VerticalDistributed,
                ]
                .get(usize::from(vertical))
                {
                    format = format.set_align(*vertical);
                }
                match xf[7] {
                    0..=90 => format = format.set_rotation(i16::from(xf[7])),
                    91..=180 => format = format.set_rotation(90 - i16::from(xf[7])),
                    255 => format = format.set_rotation(270),
                    _ => {
                        notices.insert("个别单元格含未支持的文字旋转设置");
                    }
                }
                if xf[6] & 8 != 0 {
                    format = format.set_text_wrap();
                }
                if xf[8] & 16 != 0 {
                    format = format.set_shrink();
                }
                format = format
                    .set_indent(xf[8] & 15)
                    .set_reading_direction((xf[8] >> 6).min(2));
                if word(&xf[4..]) & 8 != 0 {
                    format = format.set_quote_prefix();
                }
                let border = u32::from_le_bytes(xf[10..14].try_into()?);
                let more = u32::from_le_bytes(xf[14..18].try_into()?);
                let colors = word(&xf[18..]);
                let patterns = [
                    Pattern::None,
                    Pattern::Solid,
                    Pattern::MediumGray,
                    Pattern::DarkGray,
                    Pattern::LightGray,
                    Pattern::DarkHorizontal,
                    Pattern::DarkVertical,
                    Pattern::DarkDown,
                    Pattern::DarkUp,
                    Pattern::DarkGrid,
                    Pattern::DarkTrellis,
                    Pattern::LightHorizontal,
                    Pattern::LightVertical,
                    Pattern::LightDown,
                    Pattern::LightUp,
                    Pattern::LightGrid,
                    Pattern::LightTrellis,
                    Pattern::Gray125,
                    Pattern::Gray0625,
                ];
                let pattern = (more >> 26) as usize;
                if pattern != 0 {
                    if let Some(p) = patterns.get(pattern) {
                        let fore = self.color(colors & 127);
                        format = format.set_pattern(*p).set_foreground_color(fore);
                        format = format.set_background_color(if pattern == 1 {
                            fore
                        } else {
                            self.color((colors >> 7) & 127)
                        });
                    } else {
                        notices.insert("个别单元格含未支持的填充样式");
                    }
                }
                let borders = [
                    Border::None,
                    Border::Thin,
                    Border::Medium,
                    Border::Dashed,
                    Border::Dotted,
                    Border::Thick,
                    Border::Double,
                    Border::Hair,
                    Border::MediumDashed,
                    Border::DashDot,
                    Border::MediumDashDot,
                    Border::DashDotDot,
                    Border::MediumDashDotDot,
                    Border::SlantDashDot,
                ];
                let line = |bits: u32| {
                    borders
                        .get((bits & 15) as usize)
                        .copied()
                        .unwrap_or_default()
                };
                let color = |bits: u32| self.color((bits & 127) as u16);
                if border & 15 != 0 {
                    format = format
                        .set_border_left(line(border))
                        .set_border_left_color(color(border >> 16));
                }
                if (border >> 4) & 15 != 0 {
                    format = format
                        .set_border_right(line(border >> 4))
                        .set_border_right_color(color(border >> 23));
                }
                if (border >> 8) & 15 != 0 {
                    format = format
                        .set_border_top(line(border >> 8))
                        .set_border_top_color(color(more));
                }
                if (border >> 12) & 15 != 0 {
                    format = format
                        .set_border_bottom(line(border >> 12))
                        .set_border_bottom_color(color(more >> 7));
                }
                if border >> 30 != 0 {
                    format = format
                        .set_border_diagonal(line(more >> 21))
                        .set_border_diagonal_color(color(more >> 14))
                        .set_border_diagonal_type(
                            [
                                Diagonal::None,
                                Diagonal::BorderDown,
                                Diagonal::BorderUp,
                                Diagonal::BorderUpDown,
                            ][(border >> 30) as usize],
                        );
                }
                if let Some(props) = properties.get(&index) {
                    for (&kind, &data) in props {
                        let attempt = (|| -> Result<Format> {
                            let formatted = format.clone();
                            match kind {
                                0x0e => {
                                    let scheme = style_ext::font_scheme(data)?;
                                    ensure!(style_xml.has_theme() || scheme == rust_xlsxwriter::FontScheme::None, "无法安全迁移源字体主题");
                                    return Ok(formatted.set_font_scheme(scheme));
                                }
                                0x0f => {
                                    ensure!(data.len() == 2 && word(data) <= 250, "扩展缩进无效");
                                    return Ok(formatted.set_indent(word(data) as u8));
                                }
                                0x06 => {
                                    let marker = style_xml.gradient(data, |i| self.indexed_rgb(i))?;
                                    return Ok(formatted
                                        .set_pattern(Pattern::Solid)
                                        .set_foreground_color(marker)
                                        .set_background_color(marker));
                                }
                                0x04 | 0x05 | 0x07..=0x0b | 0x0d => {}
                                _ => anyhow::bail!("未知扩展样式"),
                            }
                            let used = match kind {
                                4 => (1..patterns.len()).contains(&pattern),
                                5 => (2..patterns.len()).contains(&pattern),
                                7 => (border >> 8) & 15 != 0,
                                8 => (border >> 12) & 15 != 0,
                                9 => border & 15 != 0,
                                10 => (border >> 4) & 15 != 0,
                                11 => border >> 30 != 0,
                                13 => true,
                                _ => unreachable!(),
                            };
                            if !used {
                                return Ok(formatted);
                            }
                            let Some(color) = style_xml.color(data, |i| self.indexed_rgb(i))? else {
                                return Ok(formatted);
                            };
                            Ok(match kind {
                                4 if pattern == 1 => formatted.set_foreground_color(color).set_background_color(color),
                                4 => formatted.set_foreground_color(color),
                                5 => formatted.set_background_color(color),
                                7 => formatted.set_border_top_color(color),
                                8 => formatted.set_border_bottom_color(color),
                                9 => formatted.set_border_left_color(color),
                                10 => formatted.set_border_right_color(color),
                                11 => formatted.set_border_diagonal_color(color),
                                13 => formatted.set_font_color(color),
                                _ => unreachable!(),
                            })
                        })();
                        match attempt {
                            Ok(updated) => format = updated,
                            Err(error) => omitted.push(format!(
                                "XF {index} 的高级样式属性 {kind:#06x} 未迁移，保留基础样式：{error}"
                            )),
                        }
                    }
                }
                Ok((index, format))
            })
            .collect::<Result<_>>()?;
        Ok((formats, style_xml))
    }

    pub fn indexed_font(&self, index: u16) -> Result<Format> {
        let data = self.indexed_font_record(index)?;
        let name = unicode(&data[16..], usize::from(data[14]), data[15])?;
        let mut format = Format::new()
            .set_font_name(name)
            .set_font_size(f64::from(word(data)) / 20.0)
            .set_font_color(self.color(word(&data[4..])))
            .set_font_family(data[11])
            .set_font_charset(data[12]);
        if word(&data[6..]) >= 700 {
            format = format.set_bold();
        }
        if data[2] & 2 != 0 {
            format = format.set_italic();
        }
        if data[2] & 8 != 0 {
            format = format.set_font_strikethrough();
        }
        format = format
            .set_underline(match data[10] {
                1 => FormatUnderline::Single,
                2 => FormatUnderline::Double,
                0x21 => FormatUnderline::SingleAccounting,
                0x22 => FormatUnderline::DoubleAccounting,
                _ => FormatUnderline::None,
            })
            .set_font_script(match word(&data[8..]) {
                1 => FormatScript::Superscript,
                2 => FormatScript::Subscript,
                _ => FormatScript::None,
            });
        Ok(format)
    }

    pub(super) fn phonetic_font_xml(&self, index: u16) -> Result<String> {
        ensure!(index != 4, "注音引用了保留字体索引");
        let data = self.indexed_font_record(index)?;
        let name =
            crate::package::escape_text(&unicode(&data[16..], usize::from(data[14]), data[15])?)?
                .replace('"', "&quot;");
        let size = f64::from(word(data)) / 20.0;
        ensure!(!name.is_empty() && size > 0.0, "注音字体无效");
        let mut xml = format!(r#"<font><sz val="{size}"/><name val="{name}"/>"#);
        for (flag, name) in [
            (word(&data[6..]) >= 700, "b"),
            (data[2] & 2 != 0, "i"),
            (data[2] & 8 != 0, "strike"),
        ] {
            if flag {
                write!(xml, "<{name}/>")?;
            }
        }
        ensure!(
            word(&data[8..]) == 0 && data[10] == 0,
            "注音字体包含未验证的上下标或下划线"
        );
        let color = word(&data[4..]);
        if let Some(rgb) = self.indexed_rgb(u32::from(color)) {
            write!(xml, r#"<color rgb="FF{rgb:06X}"/>"#)?;
        } else {
            ensure!(color == 0x7fff, "注音字体颜色无法确认");
        }
        if data[11] != 0 {
            write!(xml, r#"<family val="{}"/>"#, data[11])?;
        }
        if data[12] != 0 {
            write!(xml, r#"<charset val="{}"/>"#, data[12])?;
        }
        xml.push_str("</font>");
        Ok(xml)
    }

    pub(super) fn cell_font(&self, xf: u16) -> Result<Format> {
        let data = self.xf(xf)?;
        self.indexed_font(word(data))
    }

    fn xf(&self, index: u16) -> Result<&[u8]> {
        self.xfs
            .get(usize::from(index))
            .copied()
            .filter(|record| record.len() == 20)
            .context("cell or dimension references a missing or invalid BIFF XF")
    }

    pub(super) fn indexed_font_record(&self, index: u16) -> Result<&[u8]> {
        self.fonts
            .get(usize::from(if index >= 5 { index - 1 } else { index }))
            .copied()
            .filter(|record| record.len() >= 16)
            .context("missing or invalid BIFF font record")
    }
}
#[cfg(test)]
mod tab_tests {
    use super::*;

    #[test]
    fn tab_color_matches_excel_uncolored_and_palette_indices() -> Result<()> {
        let styles = StyleRecords::default();
        let mut tab = [0u8; 20];
        tab[..2].copy_from_slice(&0x0862u16.to_le_bytes());
        tab[12] = 20;
        for uncolored in [0x7f, 0x41] {
            tab[16] = uncolored;
            assert_eq!(styles.sheet_tab_color(&tab, |_| unreachable!())?, None);
        }
        tab[16] = 0x2e;
        assert_eq!(
            styles.sheet_tab_color(&tab, |_| unreachable!())?.as_deref(),
            Some(r#"rgb="FFCC99FF""#)
        );
        tab[16] = 0x42;
        assert!(styles.sheet_tab_color(&tab, |_| unreachable!()).is_err());
        Ok(())
    }
}
