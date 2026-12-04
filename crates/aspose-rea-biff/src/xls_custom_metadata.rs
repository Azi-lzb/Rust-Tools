//! User-defined OLE property sets and their SpreadsheetML package parts.
use super::{decode_ansi, parse_fields, word, xml_control};
use crate::XlsxEditor;
use anyhow::{ensure, Context, Result};
use rust_xlsxwriter::{DocProperties, Workbook};
use std::{collections::BTreeSet, fs::File};

#[path = "xls_custom_xml.rs"]
mod custom_xml;
use custom_xml::CustomXml;

// MS-OLEPS FMTID_UserDefinedProperties in Compound File byte order.
const USER_DEFINED: [u8; 16] = [
    0x05, 0xd5, 0xcd, 0xd5, 0x9c, 0x2e, 0x1b, 0x10, 0x93, 0x97, 0x08, 0x00, 0x2b, 0x2c, 0xf9, 0xae,
];

type UserProperties = Vec<(String, Option<String>)>;

#[derive(Debug, Default)]
pub(super) struct CustomMetadata {
    properties: Vec<(String, String)>,
    xml: CustomXml,
}

impl CustomMetadata {
    pub(super) fn read(compound: &mut cfb::CompoundFile<File>, stream: &[u8]) -> Self {
        let mut source_properties = match user_properties(stream) {
            Ok(values) => Some(values),
            Err(error) => {
                eprintln!("custom-document-properties-unqualified reason={error:#}");
                None
            }
        };
        let xml = match CustomXml::read(compound, source_properties.as_mut()) {
            Ok(xml) => xml,
            Err(error) => {
                eprintln!("custom-xml-unqualified reason={error:#}");
                CustomXml::default()
            }
        };
        let properties = source_properties
            .unwrap_or_default()
            .into_iter()
            .filter_map(|(name, value)| value.map(|value| (name, value)))
            .collect();
        Self { properties, xml }
    }

    pub(super) fn write_properties(&self, out: &mut Workbook) {
        if self.properties.is_empty() {
            return;
        }
        let mut properties = DocProperties::new();
        for (name, value) in &self.properties {
            properties = properties.set_custom_property(name.as_str(), value.as_str());
        }
        out.set_properties(&properties);
    }

    pub(super) fn write_xml(&self, editor: &mut XlsxEditor) -> Result<()> {
        self.xml.apply(editor)
    }
}

fn user_properties(stream: &[u8]) -> Result<UserProperties> {
    let mut values = Vec::new();
    if stream.is_empty() {
        return Ok(values);
    }
    let count = word(stream, 24)?;
    ensure!(
        (1..=2).contains(&count),
        "invalid user-property section table"
    );
    let header = stream
        .get(28..28 + count * 20)
        .context("short section table")?;
    if !header
        .chunks_exact(20)
        .any(|entry| entry[..16] == USER_DEFINED)
    {
        return Ok(values);
    }
    let fields = parse_fields(stream, USER_DEFINED)?;
    let codepage = match fields.get(&1).copied() {
        Some([2, 0, 0, 0, lo, hi, ..]) => u16::from_le_bytes([*lo, *hi]),
        _ => anyhow::bail!("missing user-property code page"),
    };
    ensure!(
        matches!(codepage, 936 | 1200 | 1252),
        "unqualified code page {codepage}"
    );
    let dict = fields.get(&0).context("missing user-property dictionary")?;
    let mut cursor = 4usize;
    let mut names = BTreeSet::new();
    for _ in 0..word(dict, 0)? {
        let id = word(dict, cursor)?;
        let size = word(dict, cursor + 4)?;
        cursor += 8;
        let width = if codepage == 1200 { 2 } else { 1 };
        let end = cursor
            .checked_add(
                size.checked_mul(width)
                    .context("property name length overflow")?,
            )
            .context("property name offset overflow")?;
        let name = terminated_text(
            dict.get(cursor..end).context("truncated property name")?,
            codepage,
        )
        .context("invalid custom property name")?;
        ensure!(
            name.chars().all(|c| !xml_control(c)),
            "non-XML property name"
        );
        cursor = if codepage == 1200 {
            end.checked_add(3)
                .context("property-name alignment overflow")?
                & !3
        } else {
            end
        };
        let raw = fields
            .get(&id)
            .with_context(|| format!("missing property value {id}"))?;
        let kind = word(raw, 0)?;
        // The fixed reference uses this private BLOB for source hyperlink
        // records. Worksheet hyperlink conversion handles those separately.
        if name == "_PID_HLINKS" && kind == 0x41 {
            continue;
        }
        ensure!(names.insert(name.clone()), "duplicate custom property name");
        let value = property_text(raw, kind, codepage);
        if value.is_none() {
            eprintln!("custom-document-property-unqualified id={id} type={kind:#06x}");
        }
        values.push((name, value));
    }
    Ok(values)
}

fn property_text(raw: &[u8], kind: usize, codepage: u16) -> Option<String> {
    let size = word(raw, 4).ok()?;
    let (bytes, encoding) = match kind {
        0x1e => (size, codepage),
        0x1f => (size.checked_mul(2)?, 1200),
        _ => return None,
    };
    let value = terminated_text(raw.get(8..8usize.checked_add(bytes)?)?, encoding)?;
    value
        .chars()
        .all(|c| !xml_control(c) || c == '\r')
        .then_some(value)
}

fn terminated_text(raw: &[u8], codepage: u16) -> Option<String> {
    if raw.is_empty() {
        return Some(String::new());
    }
    if codepage == 1200 {
        if raw.len() % 2 != 0 || !raw.ends_with(&[0, 0]) {
            return None;
        }
        let units: Vec<_> = raw
            .chunks_exact(2)
            .map(|p| u16::from_le_bytes([p[0], p[1]]))
            .take_while(|&unit| unit != 0)
            .collect();
        return String::from_utf16(&units).ok();
    }
    if raw.last() != Some(&0) {
        return None;
    }
    let end = raw.iter().position(|&byte| byte == 0)?;
    decode_ansi(&raw[..end], codepage)
}
