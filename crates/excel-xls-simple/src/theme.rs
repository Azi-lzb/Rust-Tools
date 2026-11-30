use crate::biff::word;
use anyhow::{Context, Result, anyhow, ensure};
use roxmltree::Document;
use std::cell::OnceCell;
use std::io::{Cursor, Read};
use zip::ZipArchive;

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const TYPES: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const SLOTS: [&str; 12] = [
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

#[derive(Default)]
pub struct ThemePalette<'a> {
    records: Vec<(u16, &'a [u8])>,
    continuing: bool,
    xml: OnceCell<Result<String>>,
    colors: OnceCell<Result<[Option<u32>; 12]>>,
}

impl<'a> ThemePalette<'a> {
    pub fn has_record(&self) -> bool {
        !self.records.is_empty()
    }

    pub fn record(&mut self, kind: u16, data: &'a [u8]) {
        self.continuing = kind == 0x0896 || (kind == 0x087f && self.continuing);
        if self.continuing {
            self.records.push((kind, data));
        }
    }

    pub fn rgb(&self, index: u32) -> Result<u32> {
        let colors = self.colors.get_or_init(|| self.read());
        colors
            .as_ref()
            .map_err(|error| anyhow!("{error:#}"))?
            .get(index as usize)
            .copied()
            .flatten()
            .context("unsupported CF12 theme color without an explicit RGB value")
    }

    pub(super) fn source_xml(&self) -> Result<&str> {
        self.xml
            .get_or_init(|| self.read_xml())
            .as_deref()
            .map_err(|error| anyhow!("{error:#}"))
    }

    pub(super) fn embedded_theme(&self) -> Result<(&str, u32)> {
        let xml = self.source_xml()?;
        let version = u32::from_le_bytes(self.records[0].1[12..16].try_into()?);
        Ok((xml, version))
    }

    fn read_xml(&self) -> Result<String> {
        let Some((&(0x0896, first), tail)) = self.records.split_first() else {
            anyhow::bail!("missing embedded source theme");
        };
        ensure!(
            first.len() >= 16 && word(first) == 0x0896,
            "invalid BIFF Theme record"
        );
        // Recent Excel also writes a nonzero theme version with an embedded
        // package. The actual ZIP and its declared theme part determine
        // whether the theme can be used.
        let mut bytes = first[16..].to_vec();
        for &(kind, data) in tail {
            ensure!(
                kind == 0x087f && data.len() >= 12 && word(data) == 0x087f,
                "invalid BIFF Theme continuation or duplicate Theme"
            );
            bytes.extend_from_slice(&data[12..]);
        }
        let mut zip = ZipArchive::new(Cursor::new(bytes)).context("open BIFF Theme ZIP")?;
        let types = xml_part(&mut zip, "[Content_Types].xml")?;
        let types = Document::parse(&types)?;
        let mut parts = types.root_element().children().filter(|node| {
            node.has_tag_name((TYPES, "Override"))
                && node.attribute("ContentType")
                    == Some("application/vnd.openxmlformats-officedocument.theme+xml")
        });
        let name = parts
            .next()
            .and_then(|node| node.attribute("PartName"))
            .and_then(|name| name.strip_prefix('/'))
            .context("BIFF Theme ZIP has no theme part")?;
        ensure!(
            parts.next().is_none(),
            "BIFF Theme ZIP has multiple theme parts"
        );
        xml_part(&mut zip, name)
    }

    fn read(&self) -> Result<[Option<u32>; 12]> {
        let doc = Document::parse(self.source_xml()?)?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((DRAWING, "theme")),
            "invalid drawing theme root"
        );
        let mut schemes = root
            .children()
            .filter(|node| node.has_tag_name((DRAWING, "themeElements")))
            .flat_map(|node| {
                node.children()
                    .filter(|node| node.has_tag_name((DRAWING, "clrScheme")))
            });
        let scheme = schemes.next().context("BIFF Theme has no color scheme")?;
        ensure!(
            schemes.next().is_none(),
            "BIFF Theme has multiple color schemes"
        );
        let mut colors = [None; 12];
        for (position, name) in SLOTS.into_iter().enumerate() {
            let mut slots = scheme
                .children()
                .filter(|node| node.has_tag_name((DRAWING, name)));
            let Some(slot) = slots.next() else { continue };
            ensure!(slots.next().is_none(), "duplicate BIFF theme color {name}");
            let mut values = slot.children().filter(|node| node.is_element());
            let Some(color) = values.next() else { continue };
            if !color.has_tag_name((DRAWING, "srgbClr"))
                || color.children().any(|node| node.is_element())
                || values.next().is_some()
            {
                continue;
            }
            let hex = color
                .attribute("val")
                .filter(|value| value.len() == 6 && value.bytes().all(|b| b.is_ascii_hexdigit()))
                .context("invalid BIFF theme RGB color")?;
            colors[position] = Some(u32::from_str_radix(hex, 16)?);
        }
        Ok(colors)
    }
}

fn xml_part(zip: &mut ZipArchive<Cursor<Vec<u8>>>, name: &str) -> Result<String> {
    const LIMIT: u64 = 1024 * 1024;
    let part = zip.by_name(name)?;
    let mut xml = String::new();
    part.take(LIMIT + 1).read_to_string(&mut xml)?;
    ensure!(
        (xml.len() as u64) <= LIMIT,
        "embedded BIFF Theme part exceeds the XML limit"
    );
    Ok(xml)
}
