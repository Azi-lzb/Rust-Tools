//! The source-qualified DXFN and CFEx differential style fields.
use crate::biff_records::{builtin_palette, WorkbookStyles};
use crate::xls_xfext_conversion::differential_tint_attribute;
use anyhow::{bail, ensure, Context, Result};

#[derive(Default)]
struct Colors {
    fill: Option<[u8; 3]>,
    font: Option<[u8; 3]>,
}

enum DxfColor {
    Automatic,
    Rgb([u8; 3]),
    Theme { slot: u32, tint: i16 },
}

struct Font {
    bold: Option<bool>,
    italic: Option<bool>,
    color: Option<DxfColor>,
}

#[derive(Default)]
struct DifferentialStyle {
    font: Option<Font>,
    fill: Option<[u8; 3]>,
}

pub(super) fn word(bytes: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([bytes[offset], bytes[offset + 1]])
}

fn dword(bytes: &[u8], offset: usize) -> u32 {
    u32::from(word(bytes, offset)) | (u32::from(word(bytes, offset + 2)) << 16)
}

const LEGACY_BACKGROUND: u32 = 0xa03b_ffff;
const LEGACY_BACKGROUND_FONT: u32 = 0xa43b_ffff;
const LEGACY_BACKGROUND_BORDER: u32 = 0xb03b_c3ff;

pub(super) fn uses_legacy_background(bytes: &[u8]) -> bool {
    bytes.len() >= 6
        && word(bytes, 4) == 0x8002
        && matches!(
            dword(bytes, 0),
            LEGACY_BACKGROUND | LEGACY_BACKGROUND_FONT | LEGACY_BACKGROUND_BORDER
        )
}

pub(super) fn extended_size(bytes: &[u8]) -> Result<usize> {
    ensure!(bytes.len() >= 6, "short DXFN");
    let (size, control) = match dword(bytes, 0) {
        0 => (6, 0),
        0x203c_ffff => (10, 0),
        0x043f_ffff => (124, 0),
        0x243c_ffff => (128, 0),
        LEGACY_BACKGROUND => (10, 0x8002),
        LEGACY_BACKGROUND_FONT => (128, 0x8002),
        LEGACY_BACKGROUND_BORDER => (18, 0x8002),
        flags => bail!("unmeasured DXFN flags {flags:#010x}"),
    };
    ensure!(
        bytes.len() >= size && word(bytes, 4) == control,
        "unmeasured DXFN header or length"
    );
    Ok(size)
}

fn colors(mut extension: &[u8]) -> Result<Colors> {
    let mut result = Colors::default();
    if extension.is_empty() {
        return Ok(result);
    }
    ensure!(
        extension.len() >= 8 && extension[..6] == [0, 0, 255, 255, 0, 0],
        "unmeasured XFExtNoFRT header"
    );
    let count = word(extension, 6);
    extension = &extension[8..];
    for _ in 0..count {
        let prop = extension
            .get(..20)
            .context("truncated DXFN color property")?;
        ensure!(
            word(prop, 2) == 20
                && word(prop, 4) == 2
                && word(prop, 6) == 0
                && prop[11] == 255
                && prop[12..] == [0; 8],
            "unmeasured DXFN extended color"
        );
        let place = match word(prop, 0) {
            4 => &mut result.fill,
            13 => &mut result.font,
            kind => bail!("unmeasured DXFN extension property {kind:#06x}"),
        };
        ensure!(
            place.replace([prop[8], prop[9], prop[10]]).is_none(),
            "duplicate DXFN extended color"
        );
        extension = &extension[20..];
    }
    ensure!(extension.is_empty(), "trailing DXFN extension bytes");
    Ok(result)
}

fn color_attributes([r, g, b]: [u8; 3]) -> String {
    format!("rgb=\"FF{r:02X}{g:02X}{b:02X}\"")
}

fn palette(index: u16, styles: &WorkbookStyles, legacy_background: bool) -> Result<[u8; 3]> {
    ensure!(
        (8..=63).contains(&index),
        "unmeasured conditional palette index {index}"
    );
    styles
        .palette
        .get(&index)
        .copied()
        .or_else(|| builtin_palette(index))
        .or_else(|| match (legacy_background, index) {
            // MS-XLS Icv default entries, used only in qualified background styles.
            (true, 34) => Some([255, 255, 0]),
            (true, 43) => Some([255, 255, 153]),
            _ => None,
        })
        .with_context(|| format!("conditional palette entry {index} not found"))
}

fn read_font(
    font: &[u8],
    override_color: Option<DxfColor>,
    styles: &WorkbookStyles,
    legacy_background: bool,
) -> Result<Font> {
    ensure!(
        font[0] == 0
            && dword(font, 64) == u32::MAX
            && word(font, 74) == 0xffff
            && font[76] == 0xff
            && dword(font, 84) == 0
            && dword(font, 92) == 1
            && dword(font, 96) == 1,
        "unmeasured differential font fields"
    );
    let bold = match dword(font, 100) {
        0 => match word(font, 72) {
            700 => Some(true),
            400 => Some(false),
            _ => bail!("unmeasured differential font weight"),
        },
        1 => None,
        _ => bail!("invalid differential weight availability"),
    };
    let attributes = dword(font, 68);
    ensure!(attributes & !2 == 0, "unmeasured differential font flags");
    let italic = match dword(font, 88) {
        0x98 if !legacy_background => Some(attributes & 2 != 0),
        0x9a if !legacy_background => None,
        0xffff_ff9c if legacy_background => Some(attributes & 2 != 0),
        0xffff_ff9f | u32::MAX if legacy_background => None,
        _ => bail!("unmeasured differential font applicability"),
    };
    let color = if override_color.is_some() {
        override_color
    } else {
        match dword(font, 80) {
            u32::MAX => None,
            0x7fff => Some(DxfColor::Automatic),
            index @ 8..=63 => Some(DxfColor::Rgb(palette(
                index as u16,
                styles,
                legacy_background,
            )?)),
            _ => bail!("unmeasured differential font palette color"),
        }
    };
    Ok(Font {
        bold,
        italic,
        color,
    })
}

fn parse(bytes: &[u8], extension: &[u8], styles: &WorkbookStyles) -> Result<DifferentialStyle> {
    let size = extended_size(bytes)?;
    ensure!(size == bytes.len(), "trailing DXFN bytes");
    let color = colors(extension)?;
    let flags = dword(bytes, 0);
    let font = if flags & 0x0400_0000 != 0 {
        Some(read_font(
            &bytes[6..124],
            color.font.map(DxfColor::Rgb),
            styles,
            false,
        )?)
    } else {
        ensure!(
            color.font.is_none(),
            "font color extension without source font"
        );
        None
    };
    let fill = if flags & 0x2000_0000 != 0 {
        let pattern = &bytes[size - 4..];
        ensure!(
            word(pattern, 0) >> 10 == 1 && word(pattern, 2) >> 7 == 65,
            "unmeasured differential fill pattern"
        );
        Some(match color.fill {
            Some(rgb) => rgb,
            None => palette(word(pattern, 2) & 127, styles, false)?,
        })
    } else {
        ensure!(
            color.fill.is_none(),
            "fill color extension without source fill"
        );
        None
    };
    Ok(DifferentialStyle { font, fill })
}

pub(super) fn render(
    bytes: &[u8],
    overlay: Option<(&[u8], &[u8])>,
    styles: &WorkbookStyles,
) -> Result<String> {
    if uses_legacy_background(bytes) {
        return render_legacy_background(bytes, overlay, styles);
    }
    let mut style = parse(bytes, &[], styles)?;
    if let Some((dxfn, extension)) = overlay {
        let extended = parse(dxfn, extension, styles)?;
        style.font = match (style.font, extended.font) {
            (Some(base), Some(explicit)) => Some(Font {
                bold: explicit.bold.or(base.bold),
                italic: explicit.italic.or(base.italic),
                color: explicit.color.or(base.color),
            }),
            (base, explicit) => explicit.or(base),
        };
        style.fill = extended.fill.or(style.fill);
    }
    let mut inner = String::new();
    if let Some(font) = style.font {
        append_font(&mut inner, font)?;
    }
    if let Some(fill) = style.fill {
        inner.push_str(&format!(
            "<fill><patternFill patternType=\"solid\"><fgColor {}/></patternFill></fill>",
            color_attributes(fill)
        ));
    }
    Ok(if inner.is_empty() {
        "<dxf/>".into()
    } else {
        format!("<dxf>{inner}</dxf>")
    })
}

impl DxfColor {
    fn attributes(self) -> Result<String> {
        Ok(match self {
            Self::Automatic => "auto=\"1\"".into(),
            Self::Rgb(rgb) => color_attributes(rgb),
            Self::Theme { slot, tint } => {
                format!(r#"theme="{slot}"{}"#, differential_tint_attribute(tint)?)
            }
        })
    }
}

fn append_font(xml: &mut String, font: Font) -> Result<()> {
    xml.push_str("<font>");
    for (name, enabled) in [("b", font.bold), ("i", font.italic)] {
        match enabled {
            Some(true) => xml.push_str(&format!("<{name}/>")),
            Some(false) => xml.push_str(&format!(r#"<{name} val="0"/>"#)),
            None => {}
        }
    }
    if let Some(color) = font.color {
        xml.push_str(&format!("<color {}/>", color.attributes()?));
    }
    xml.push_str("</font>");
    Ok(())
}

fn legacy_theme_colors(extension: &[u8]) -> Result<(Option<DxfColor>, Option<DxfColor>)> {
    if extension.is_empty() {
        return Ok((None, None));
    }
    ensure!(
        extension.len() >= 8
            && extension[..6] == [0, 0, 255, 255, 0, 0]
            && extension.len() == 8 + usize::from(word(extension, 6)) * 20,
        "unmeasured legacy XFExtNoFRT layout"
    );
    let mut fill = None;
    let mut font = None;
    for prop in extension[8..].chunks_exact(20) {
        let slot = dword(prop, 8);
        ensure!(
            word(prop, 2) == 20 && word(prop, 4) == 3 && slot <= 11,
            "unmeasured background DXFN extended color"
        );
        let place = match word(prop, 0) {
            5 => &mut fill,
            13 => &mut font,
            kind => bail!("unmeasured background DXFN extension property {kind:#06x}"),
        };
        let tint = i16::from_le_bytes([prop[6], prop[7]]);
        ensure!(
            place.replace(DxfColor::Theme { slot, tint }).is_none(),
            "duplicate background DXFN extended color"
        );
    }
    Ok((fill, font))
}

fn render_legacy_background(
    base: &[u8],
    overlay: Option<(&[u8], &[u8])>,
    styles: &WorkbookStyles,
) -> Result<String> {
    ensure!(
        extended_size(base)? == base.len(),
        "trailing base DXFN bytes"
    );
    let (bytes, extension) = overlay.unwrap_or((base, &[]));
    let flags = dword(base, 0);
    ensure!(
        uses_legacy_background(bytes)
            && dword(bytes, 0) == flags
            && extended_size(bytes)? == bytes.len(),
        "unmeasured background DXFN override layout"
    );
    let (fill, font_override) = legacy_theme_colors(extension)?;
    let mut xml = String::from("<dxf>");
    if flags == LEGACY_BACKGROUND_FONT {
        let font = read_font(&bytes[6..124], font_override, styles, true)?;
        append_font(&mut xml, font)?;
    } else {
        ensure!(
            font_override.is_none(),
            "extended color without a background DXFN font"
        );
    }

    let pattern = &bytes[bytes.len() - 4..];
    let indices = word(pattern, 2);
    ensure!(
        word(pattern, 0) == 0 && indices & 0xc07f == 64,
        "unmeasured background DXFN fill pattern"
    );
    let fill = match fill {
        Some(theme) => theme,
        None => DxfColor::Rgb(palette((indices >> 7) & 127, styles, true)?),
    };
    xml.push_str(&format!(
        "<fill><patternFill><bgColor {}/></patternFill></fill>",
        fill.attributes()?
    ));

    if flags == LEGACY_BACKGROUND_BORDER {
        append_legacy_border(&mut xml, &bytes[6..14])?;
    }
    xml.push_str("</dxf>");
    Ok(xml)
}

fn append_legacy_border(xml: &mut String, bytes: &[u8]) -> Result<()> {
    let borders = dword(bytes, 0);
    let colors = dword(bytes, 4);
    ensure!(
        borders >> 30 == 0 && colors >> 14 == 0,
        "unmeasured background DXFN diagonal border"
    );
    let indices = [
        (borders >> 16) & 127,
        (borders >> 23) & 127,
        colors & 127,
        (colors >> 7) & 127,
    ];
    xml.push_str(r#"<border outline="0">"#);
    for (i, tag) in ["left", "right", "top", "bottom"].into_iter().enumerate() {
        ensure!(
            matches!(indices[i], 0 | 64),
            "unmeasured background DXFN border color"
        );
        let style = match (borders >> (4 * i)) & 15 {
            0 => "",
            1 => r#" style="thin""#,
            _ => bail!("unmeasured background DXFN border style"),
        };
        xml.push_str(&format!(r#"<{tag}{style}><color rgb="FF000000"/></{tag}>"#));
    }
    xml.push_str("</border>");
    Ok(())
}
