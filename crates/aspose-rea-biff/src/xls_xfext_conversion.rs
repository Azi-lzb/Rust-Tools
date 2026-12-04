//! Public MS-XLS extension layouts and frozen Spire color policies.
use crate::biff_records::{WorkbookStyles, XfProperty};
use crate::{
    direct_child, element_prefix, escape_attr, escape_text, part_text, replace_range, XlsxEditor,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::BTreeMap;
use std::io::{Cursor, Read};

const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

#[path = "xls_default_theme.rs"]
mod default_theme;

/// DYNAMIC: explicit extended indexed colors do not share with equal legacy
/// indexed colors. Automatic/unset colors share one absent-color group.
#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct PaintColor {
    pub attributes: String,
    extended: bool,
}

impl PaintColor {
    pub(crate) fn legacy(index: u8) -> Self {
        Self {
            attributes: format!("indexed=\"{index}\""),
            extended: false,
        }
    }

    pub(crate) fn automatic() -> Self {
        Self {
            attributes: "auto=\"1\"".to_owned(),
            extended: false,
        }
    }

    pub(crate) fn extended(attributes: String) -> Option<Self> {
        (!attributes.is_empty()).then_some(Self {
            attributes,
            extended: true,
        })
    }
}

pub(crate) fn parse(
    xfs: &[&[u8]],
    extensions: &[&[u8]],
    crc: Option<&[u8]>,
) -> Result<BTreeMap<u16, Vec<XfProperty>>> {
    ensure!(
        extensions.is_empty() == crc.is_none(),
        "inconsistent XFCRC/XFExt presence"
    );
    let mut checksum_mismatch = None;
    if let Some(crc) = crc {
        ensure!(
            crc.len() == 20 && crc[..2] == [0x7C, 8],
            "invalid XFCRC header/length"
        );
        ensure!(
            u16::from_le_bytes(crc[14..16].try_into()?) as usize == xfs.len(),
            "XFCRC count mismatch"
        );
        // MS-OSHARED 2.4.3: MSB-first, polynomial 0xAF, initial value zero.
        let mut checksum = 0u32;
        for &byte in xfs.iter().flat_map(|raw| raw.iter()) {
            checksum ^= u32::from(byte) << 24;
            for _ in 0..8 {
                checksum = (checksum << 1) ^ if checksum & 0x80000000 != 0 { 0xAF } else { 0 };
            }
        }
        let recorded = u32::from_le_bytes(crc[16..20].try_into()?);
        if recorded != checksum {
            checksum_mismatch = Some((recorded, checksum));
        }
    }
    let mut result = BTreeMap::new();
    for &raw in extensions {
        ensure!(
            raw.len() >= 20 && raw[..2] == [0x7D, 8],
            "invalid XFExt header/length"
        );
        let index = u16::from_le_bytes(raw[14..16].try_into()?);
        ensure!(
            usize::from(index) < xfs.len(),
            "XFExt references missing XF"
        );
        let count = u16::from_le_bytes(raw[18..20].try_into()?);
        let mut pos = 20;
        let mut properties = Vec::new();
        for _ in 0..count {
            ensure!(pos + 4 <= raw.len(), "truncated ExtProp header");
            let kind = u16::from_le_bytes(raw[pos..pos + 2].try_into()?);
            let size = usize::from(u16::from_le_bytes(raw[pos + 2..pos + 4].try_into()?));
            ensure!(
                size >= 4 && pos + size <= raw.len(),
                "invalid ExtProp length"
            );
            // Actual Office fixtures use cb=5 for FontScheme, versus the
            // specification's two-byte data. Retain the bytes: scheme XML,
            // effective font names and default-XF apply flags are separate.
            properties.push(XfProperty {
                kind,
                data: raw[pos + 4..pos + size].to_vec(),
            });
            pos += size;
        }
        ensure!(pos == raw.len(), "XFExt property count/length mismatch");
        ensure!(
            result.insert(index, properties).is_none(),
            "duplicate XFExt index"
        );
    }
    // DYNAMIC: fixed net48 retains the tested valid extensions when only the
    // recorded checksum differs. Keep all structural guards and expose the
    // mismatch; the separate XLS editing path retains its strict CRC refusal.
    if let Some((recorded, checksum)) = checksum_mismatch {
        eprintln!(
            "xfcrc-observation recorded={recorded:#010x} computed={checksum:#010x} disposition=retain-structurally-valid-extensions"
        );
    }
    Ok(result)
}

fn tint_text(raw: i16) -> String {
    // DYNAMIC: independently distinguished double/float operation order at
    // all 186 int16 inputs where the candidate pipelines differ.
    tint_value_text(f64::from(raw) / 32767.0)
}

fn round_tint(value: f64) -> f64 {
    f64::from(((value * 100000.0 + 0.5).trunc() / 100000.0) as f32)
}

pub(crate) fn differential_tint_attribute(raw: i16) -> Result<String> {
    ensure!(raw != i16::MIN, "invalid differential tint");
    if raw == 0 {
        return Ok(String::new());
    }
    let tint = crate::xls_number_text::g15(round_tint(f64::from(raw) / 32767.0))?;
    Ok(format!(r#" tint="{tint}""#))
}

pub(crate) fn tint_value_text(value: f64) -> String {
    let tint = round_tint(value);
    if tint.abs() < 0.0001 && tint != 0.0 {
        let scientific = format!("{tint:E}");
        let (mantissa, exponent) = scientific.split_once('E').expect("scientific exponent");
        let exponent: i32 = exponent.parse().expect("integer exponent");
        format!("{mantissa}E{exponent:+03}")
    } else {
        tint.to_string()
    }
}

/// None: no override. Some(empty): explicit automatic/unset color.
pub(crate) fn font_color(styles: &WorkbookStyles, xf: usize) -> Result<Option<String>> {
    color(styles, xf, 0x0D, true)
}

/// A non-emitted solid background still participates in fill sharing.
pub(crate) fn color(
    styles: &WorkbookStyles,
    xf: usize,
    property: u16,
    emitted: bool,
) -> Result<Option<String>> {
    let Some(properties) = styles.xf_extensions.get(&(xf as u16)) else {
        return Ok(None);
    };
    let mut colors = properties.iter().filter(|p| p.kind == property);
    let Some(color) = colors.next() else {
        return Ok(None);
    };
    ensure!(
        colors.next().is_none(),
        "duplicate XFExt color property {property:#x}"
    );
    let raw = &color.data;
    ensure!(raw.len() == 16, "invalid FullColorExt length");
    let kind = u16::from_le_bytes(raw[..2].try_into()?);
    let tint = i16::from_le_bytes(raw[2..4].try_into()?);
    let value = u32::from_le_bytes(raw[4..8].try_into()?);
    let mut attributes = match kind {
        0 | 4 => return Ok(Some(String::new())),
        1 => match value {
            0 => "indexed=\"63\"".to_owned(),
            1..=7 => format!("indexed=\"{}\"", value + 8),
            8..=63 => format!("indexed=\"{value}\""),
            64 | 65 | 72 | 81 => return Ok(Some(String::new())),
            _ => bail!("unmapped XFExt color index {value}"),
        },
        2 => format!("rgb=\"FF{:02X}{:02X}{:02X}\"", raw[4], raw[5], raw[6]),
        3 => {
            ensure!(value < 12, "invalid XFExt theme color");
            format!("theme=\"{value}\"")
        }
        _ => bail!("invalid FullColorExt type {kind}"),
    };
    ensure!(
        !emitted || tint != i16::MIN,
        "UNSUPPORTED: Spire XFExt tint -32768 maps outside the OOXML color range; refusing that reference mapping"
    );
    if tint != 0 {
        attributes.push_str(&format!(" tint=\"{}\"", tint_text(tint)));
    }
    Ok(Some(attributes))
}

fn theme_xml(raw: &[u8]) -> Result<Option<String>> {
    ensure!(
        raw.len() >= 16 && raw[..2] == [0x96, 8],
        "invalid Theme header/length"
    );
    let version = u32::from_le_bytes(raw[12..16].try_into()?);
    if raw.len() == 16 && version == 124226 {
        return Ok(None);
    }
    let mut archive =
        zip::ZipArchive::new(Cursor::new(&raw[16..])).context("parse embedded theme ZIP")?;
    let mut types = String::new();
    archive
        .by_name("[Content_Types].xml")?
        .read_to_string(&mut types)?;
    let doc = Document::parse(&types)?;
    let parts: Vec<_> = doc
        .descendants()
        .filter(|n| {
            n.is_element()
                && n.attribute("ContentType")
                    == Some("application/vnd.openxmlformats-officedocument.theme+xml")
        })
        .filter_map(|n| n.attribute("PartName"))
        .collect();
    ensure!(
        parts.len() == 1,
        "embedded theme ZIP must identify one theme part"
    );
    let mut xml = String::new();
    archive
        .by_name(parts[0].trim_start_matches('/'))?
        .read_to_string(&mut xml)?;
    Ok(Some(xml))
}

/// Source/default theme RGB for gradient color comparison. Unknown color
/// transforms/system profiles remain unavailable rather than guessed.
pub(crate) fn theme_color_rgb(styles: &WorkbookStyles, index: usize) -> Result<Option<[u8; 3]>> {
    let names = [
        "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
        "accent6", "hlink", "folHlink",
    ];
    ensure!(index < names.len(), "invalid gradient theme index");
    let source = styles
        .theme
        .as_deref()
        .map(theme_xml)
        .transpose()?
        .flatten();
    let text = source.unwrap_or_else(default_theme::document);
    let doc = Document::parse(&text)?;
    let Some(scheme) = doc
        .descendants()
        .find(|n| n.has_tag_name((DRAWING_NS, "clrScheme")))
    else {
        return Ok(None);
    };
    let Some(color) = scheme
        .children()
        .find(|n| n.has_tag_name((DRAWING_NS, names[index])))
        .and_then(|n| n.children().find(|c| c.is_element()))
    else {
        return Ok(None);
    };
    if color.children().any(|n| n.is_element()) {
        return Ok(None);
    }
    let value = if color.has_tag_name((DRAWING_NS, "srgbClr")) {
        color.attribute("val")
    } else if color.has_tag_name((DRAWING_NS, "sysClr")) {
        match (color.attribute("val"), color.attribute("lastClr")) {
            (Some("window"), Some("FFFFFF")) => Some("FFFFFF"),
            (Some("windowText"), Some("000000")) => Some("000000"),
            _ => None,
        }
    } else {
        None
    };
    let Some(value) = value else { return Ok(None) };
    ensure!(
        value.len() == 6 && value.is_ascii(),
        "invalid gradient theme RGB"
    );
    Ok(Some([
        u8::from_str_radix(&value[0..2], 16)?,
        u8::from_str_radix(&value[2..4], 16)?,
        u8::from_str_radix(&value[4..6], 16)?,
    ]))
}

pub(crate) fn validate(styles: &WorkbookStyles) -> Result<()> {
    for index in 0..styles.xfs.len() {
        font_scheme(styles, index)?;
        font_color(styles, index)?;
    }
    if let Some(raw) = &styles.theme {
        if let Some(xml) = theme_xml(raw)? {
            Document::parse(&xml).context("parse source theme XML")?;
        }
    }
    Ok(())
}

/// DYNAMIC: in the frozen reference environment, major/minor names use ea,
/// then Hans; a missing name retains the base font and emits its scheme.
/// Tested charset changes do not select Latin or another script instead.
pub(crate) fn theme_font_names(styles: &WorkbookStyles) -> Result<[Option<String>; 2]> {
    let Some(raw) = &styles.theme else {
        return Ok([None, None]);
    };
    let Some(xml) = theme_xml(raw)? else {
        return Ok([None, None]);
    };
    let document = Document::parse(&xml)?;
    let mut names = [None, None];
    for (index, kind) in ["majorFont", "minorFont"].into_iter().enumerate() {
        if let Some(font) = document
            .descendants()
            .find(|n| n.has_tag_name((DRAWING_NS, kind)))
        {
            names[index] = font
                .children()
                .find(|n| n.has_tag_name((DRAWING_NS, "ea")))
                .and_then(|n| n.attribute("typeface"))
                .filter(|s| !s.is_empty())
                .or_else(|| {
                    font.children()
                        .find(|n| {
                            n.has_tag_name((DRAWING_NS, "font"))
                                && n.attribute("script") == Some("Hans")
                        })
                        .and_then(|n| n.attribute("typeface"))
                        .filter(|s| !s.is_empty())
                })
                .map(str::to_owned);
        }
    }
    Ok(names)
}

/// Fixed net48 ordinary/default font controls select the scheme's Latin name.
/// Keep this separate from the older rich/SST script-selection evidence.
pub(crate) fn theme_latin_font_names(styles: &WorkbookStyles) -> Result<[Option<String>; 2]> {
    let Some(raw) = &styles.theme else {
        return Ok([None, None]);
    };
    let Some(xml) = theme_xml(raw)? else {
        return Ok([None, None]);
    };
    let document = Document::parse(&xml)?;
    let mut names = [None, None];
    for (index, kind) in ["majorFont", "minorFont"].into_iter().enumerate() {
        names[index] = document
            .descendants()
            .find(|n| n.has_tag_name((DRAWING_NS, kind)))
            .and_then(|n| n.children().find(|c| c.has_tag_name((DRAWING_NS, "latin"))))
            .and_then(|n| n.attribute("typeface"))
            .filter(|name| !name.is_empty())
            .map(str::to_owned);
    }
    Ok(names)
}

/// Default-theme mark and country pair in the fixed conversion controls.
pub(crate) fn default_theme_country(styles: &WorkbookStyles) -> Option<u16> {
    let theme = styles.theme.as_deref()?;
    if theme.len() != 16 || theme[..2] != [0x96, 8] || theme[12..16] != 124226u32.to_le_bytes() {
        return None;
    }
    match styles.country_records.as_slice() {
        [raw] if raw.len() == 4 && raw[..2] == [1, 0] => Some(u16::from_le_bytes([raw[2], raw[3]])),
        _ => None,
    }
}

pub(crate) fn default_theme_font_names(styles: &WorkbookStyles) -> Option<[&'static str; 2]> {
    match default_theme_country(styles)? {
        0 | 86 => Some(["宋体", "宋体"]),
        1 | 44 => Some(["Cambria", "Calibri"]),
        32 | 33 => Some(["等线 Light", "等线"]),
        _ => None,
    }
}

/// COUNTRY's second word selects the script in the fixed net48 controls.
/// Preserve unsupported/ambiguous source facts instead of inferring a locale.
pub(crate) fn cell_theme_font_names(styles: &WorkbookStyles) -> Result<[Option<String>; 2]> {
    if let Some(names) = default_theme_font_names(styles) {
        return Ok(names.map(|name| Some(name.to_owned())));
    }
    let country = match styles.country_records.as_slice() {
        [raw] if raw.len() == 4 => Some(u16::from_le_bytes([raw[2], raw[3]])),
        _ => None,
    };
    match country {
        Some(1) => theme_latin_font_names(styles),
        Some(86) => theme_font_names(styles),
        _ => {
            if styles.theme.is_some() {
                eprintln!(
                    "font-gap field=theme-script current-country={country:?} reason=unqualified-source-country-context"
                );
            }
            // Keep source740 behavior in contexts not covered by these
            // controls, with an explicit gap. This is not locale acceptance.
            theme_latin_font_names(styles)
        }
    }
}

/// Public Name-setter diagnostics and normal conversions initialize these
/// exact typefaces' charsets. Other names are deliberately not guessed.
pub(crate) fn observed_theme_typeface_charset(name: &str) -> Option<u8> {
    match name {
        "宋体" => Some(134),
        "Calibri" | "Cambria" | "Arial" | "Verdana" | "Courier" | "Georgia" | "Aptos Narrow"
        | "Aptos Display" | "等线" | "等线 Light" => Some(0),
        _ => None,
    }
}

/// SPEC: ExtProp 0x0E is FontScheme. DYNAMIC: both observed one-byte and
/// specified two-byte encodings are accepted; callers qualify their effect.
pub(crate) fn font_scheme(styles: &WorkbookStyles, xf: usize) -> Result<Option<u16>> {
    let Some(properties) = styles.xf_extensions.get(&(xf as u16)) else {
        return Ok(None);
    };
    let mut schemes = properties.iter().filter(|p| p.kind == 0x0E);
    let Some(scheme) = schemes.next() else {
        return Ok(None);
    };
    ensure!(schemes.next().is_none(), "duplicate XFExt FontScheme");
    Ok(Some(match scheme.data.as_slice() {
        [value] => u16::from(*value),
        [low, high] => u16::from_le_bytes([*low, *high]),
        _ => bail!("invalid XFExt FontScheme width"),
    }))
}

fn serialize(node: Node<'_, '_>, p: &str, output: &mut String) -> Result<()> {
    ensure!(
        node.tag_name().namespace() == Some(DRAWING_NS),
        "unsupported theme color namespace"
    );
    let name = node.tag_name().name();
    output.push_str(&format!("<{p}{name}"));
    for attr in node.attributes() {
        ensure!(
            attr.namespace().is_none(),
            "unsupported namespaced theme color attribute"
        );
        output.push_str(&format!(
            " {}=\"{}\"",
            attr.name(),
            escape_attr(attr.value())
        ));
    }
    output.push('>');
    if name == "lt1" {
        // DYNAMIC: both tested XML prefixes and RGB/system input variants
        // become this fixed light background in Spire's output theme.
        output.push_str(&format!("<{p}sysClr val=\"window\" lastClr=\"FFFFFF\"/>"));
    } else {
        for child in node.children() {
            if child.is_element() {
                serialize(child, p, output)?;
            } else if child.is_text() {
                output.push_str(&escape_text(child.text().unwrap_or("")));
            }
        }
    }
    output.push_str(&format!("</{p}{name}>"));
    Ok(())
}

// Source Theme bytes and fixed net48 conversions qualify element-only DrawingML
// documents (workbook-theme-mapping-001). This writes the source data, not a
// reference-output template. Comments and mixed/foreign content remain open.
fn source_theme_document(document: &Document<'_>, xml: &str) -> Option<String> {
    let root = document.root_element();
    if !root.has_tag_name((DRAWING_NS, "theme")) {
        return None;
    }
    let mut formatting = Vec::new();
    for node in document.descendants() {
        if node.is_comment() || node.is_pi() {
            return None;
        }
        if node.is_element()
            && (node.tag_name().namespace() != Some(DRAWING_NS)
                || node
                    .attributes()
                    .any(|attribute| attribute.namespace().is_some()))
        {
            return None;
        }
        if let Some(text) = node.text().filter(|_| node.is_text()) {
            if !text
                .bytes()
                .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n'))
            {
                return None;
            }
            if root.range().contains(&node.range().start) {
                formatting.push(node.range());
            }
        }
    }
    formatting.sort_by_key(|range| range.start);
    let range = root.range();
    let mut at = range.start;
    let mut output = String::with_capacity(xml.len());
    output.push_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
    for whitespace in formatting {
        if whitespace.start < at || whitespace.end > range.end {
            return None;
        }
        output.push_str(&xml[at..whitespace.start]);
        at = whitespace.end;
    }
    output.push_str(&xml[at..range.end]);
    Some(output)
}

impl XlsxEditor {
    pub(crate) fn import_biff_theme_colors(&mut self, styles: &WorkbookStyles) -> Result<bool> {
        let Some(raw) = &styles.theme else {
            let theme = default_theme::document();
            Document::parse(&theme).context("validate no-source default theme")?;
            self.set_part_text("xl/theme/theme1.xml", &theme)?;
            // No source colors were imported;retain the existing summary meaning.
            return Ok(false);
        };
        let Some(source_xml) = theme_xml(raw)? else {
            return Ok(false);
        };
        let source = Document::parse(&source_xml)?;
        if let Some(theme) = source_theme_document(&source, &source_xml) {
            self.set_part_text("xl/theme/theme1.xml", &theme)?;
            return Ok(true);
        }
        eprintln!(
            "theme-gap field=complete-document reason=unqualified-xml-content;retain-color-only-path"
        );
        let colors = source
            .descendants()
            .find(|n| n.has_tag_name((DRAWING_NS, "clrScheme")))
            .context("source theme lacks clrScheme")?;
        // Fresh writer's theme is the known output part; do not alter unrelated
        // source files, styles, font schemes, shape-format schemes or objects.
        let part = "xl/theme/theme1.xml";
        let xml = part_text(&self.parts, part)?;
        let document = Document::parse(&xml)?;
        let elements = direct_child(document.root_element(), "themeElements")
            .context("generated theme lacks themeElements")?;
        let old = direct_child(elements, "clrScheme").context("generated theme lacks clrScheme")?;
        let prefix = element_prefix(&xml, old)?;
        let p = if prefix.is_empty() {
            String::new()
        } else {
            format!("{prefix}:")
        };
        let mut replacement = String::new();
        serialize(colors, &p, &mut replacement)?;
        let changed = replace_range(&xml, old.range(), &replacement);
        Document::parse(&changed).context("validate imported theme colors")?;
        self.set_part_text(part, &changed)?;
        Ok(true)
    }
}
