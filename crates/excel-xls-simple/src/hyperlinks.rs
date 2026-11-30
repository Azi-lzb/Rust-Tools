use crate::biff::word;
use crate::ooxml_links::{
    absolute_windows_file_uri, encode_uri_segment, is_file_server, relative_directory_prefix,
    workbook_directory,
};
use crate::package::{escape_text, SHEET_NS};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::utility::row_col_to_cell;
use std::collections::BTreeMap;
use std::path::Path;

const HLINK_CLASS: &[u8] = b"\xd0\xc9\xea\x79\xf9\xba\xce\x11\x8c\x82\x00\xaa\x00\x4b\xa9\x0b";
const URL_MONIKER: &[u8] = b"\xe0\xc9\xea\x79\xf9\xba\xce\x11\x8c\x82\x00\xaa\x00\x4b\xa9\x0b";
const URL_MONIKER_SERIAL_GUID: &[u8] =
    b"\x79\x58\x81\xf4\x3b\x1d\x7f\x48\xaf\x2c\x82\x5d\xc4\x85\x27\x63";
const FILE_MONIKER: &[u8] = b"\x03\x03\x00\x00\x00\x00\x00\x00\xc0\x00\x00\x00\x00\x00\x00\x46";
const OFFICE_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

#[derive(Clone, Copy, Eq, Ord, PartialEq, PartialOrd)]
struct Area(u16, u16, u16, u16);

impl Area {
    fn read(bytes: &[u8]) -> Result<Self> {
        ensure!(bytes.len() >= 8, "truncated hyperlink range");
        let range = Self(
            word(bytes),
            word(&bytes[2..]),
            word(&bytes[4..]),
            word(&bytes[6..]),
        );
        ensure!(
            range.0 <= range.1 && range.2 <= range.3 && range.3 < 256,
            "invalid hyperlink range"
        );
        Ok(range)
    }

    fn overlaps(self, other: Self) -> bool {
        self.0 <= other.1 && other.0 <= self.1 && self.2 <= other.3 && other.2 <= self.3
    }

    fn reference(self) -> String {
        let first = row_col_to_cell(u32::from(self.0), self.2);
        if self.0 == self.1 && self.2 == self.3 {
            first
        } else {
            format!("{first}:{}", row_col_to_cell(u32::from(self.1), self.3))
        }
    }
}

struct Link {
    display: Option<String>,
    destination: Destination,
}

enum Destination {
    Internal(String),
    Url(String),
    RelativeFile(String, Option<String>),
}

#[derive(Default)]
pub struct Hyperlinks {
    links: BTreeMap<Area, Link>,
    tips: BTreeMap<Area, String>,
}

impl Hyperlinks {
    pub fn is_empty(&self) -> bool {
        self.links.is_empty() && self.tips.is_empty()
    }

    pub fn read(&mut self, kind: u16, data: &[u8]) -> Result<()> {
        let result = match kind {
            0x01b8 => self.read_link(data),
            0x0800 => self.read_tip(data),
            _ => Ok(()),
        };
        result.context("UNSUPPORTED: BIFF8 hyperlink")
    }

    fn read_link(&mut self, data: &[u8]) -> Result<()> {
        ensure!(data.len() >= 32, "truncated HLink record");
        let area = Area::read(data)?;
        ensure!(
            !self.links.keys().any(|old| old.overlaps(area)),
            "overlapping hyperlink ranges"
        );
        ensure!(
            &data[8..24] == HLINK_CLASS && data[24..28] == [2, 0, 0, 0],
            "unsupported hyperlink class or version"
        );
        let flags = u32::from_le_bytes(data[28..32].try_into()?);
        ensure!(
            flags & !0x11f == 0
                && matches!(flags & 0x14, 0 | 0x14)
                && (flags & 1 != 0 || flags & 0x10b == 8),
            "unsupported hyperlink flags"
        );
        let mut fields = &data[32..];
        let display = (flags & 0x14 != 0)
            .then(|| take_string(&mut fields))
            .transpose()?;
        let absolute = flags & 2 != 0;
        let target = if flags & 0x100 != 0 {
            ensure!(
                absolute,
                "relative saved-string moniker has no qualified mapping"
            );
            Some((take_string(&mut fields)?, true))
        } else if flags & 1 != 0 {
            let (class, remaining) = fields
                .split_at_checked(16)
                .context("truncated hyperlink moniker")?;
            fields = remaining;
            Some(match class {
                URL_MONIKER => {
                    let target = read_url_moniker(&mut fields)?;
                    ensure!(
                        target.contains(':') || !target.contains('%'),
                        "ambiguous percent escape in relative URL moniker"
                    );
                    (target, false)
                }
                FILE_MONIKER => (
                    read_file_moniker(&mut fields, absolute, flags & 8 != 0)?,
                    true,
                ),
                _ => anyhow::bail!("unsupported hyperlink moniker"),
            })
        } else {
            None
        };
        let location = (flags & 8 != 0)
            .then(|| take_string(&mut fields))
            .transpose()?;
        ensure!(fields.is_empty(), "unsupported hyperlink trailing data");
        let destination = if let Some((target, literal_file)) = target {
            if literal_file && absolute {
                let uri = absolute_windows_file_uri(&target)?;
                let uri = uri_target(uri, location.as_deref())?;
                Destination::Url(uri)
            } else if !literal_file && target.contains(':') {
                Destination::Url(uri_target(target, location.as_deref())?)
            } else {
                ensure!(
                    flags & 2 == 0 && !target.is_empty() && !target.starts_with(['/', '\\']),
                    "unsupported absolute or empty hyperlink path"
                );
                ensure!(
                    !target.bytes().any(|byte| byte.is_ascii_control()),
                    "invalid hyperlink path character"
                );
                Destination::RelativeFile(target, location)
            }
        } else {
            let location = location
                .filter(|value| !value.is_empty())
                .context("missing internal hyperlink location")?;
            Destination::Internal(location)
        };
        self.links.insert(
            area,
            Link {
                display,
                destination,
            },
        );
        Ok(())
    }

    fn read_tip(&mut self, data: &[u8]) -> Result<()> {
        ensure!(
            data.len() >= 12 && word(data) == 0x0800,
            "invalid hyperlink tooltip"
        );
        let area = Area::read(&data[2..10])?;
        ensure!(
            !self.tips.contains_key(&area),
            "duplicate hyperlink tooltip"
        );
        self.tips.insert(area, decode_terminated(&data[10..])?);
        Ok(())
    }

    pub fn insert_xml(&self, xml: &mut String) -> Result<()> {
        ensure!(
            self.tips.keys().all(|area| self.links.contains_key(area)),
            "orphan hyperlink tooltip"
        );
        if self.links.is_empty() {
            return Ok(());
        }
        let document = Document::parse(xml)?;
        let root = document.root_element();
        // The worksheet schema places hyperlinks after merges/validation and
        // before print metadata and drawings.
        let following = [
            "printOptions",
            "pageMargins",
            "pageSetup",
            "headerFooter",
            "rowBreaks",
            "colBreaks",
            "customProperties",
            "cellWatches",
            "ignoredErrors",
            "smartTags",
            "drawing",
            "legacyDrawing",
            "legacyDrawingHF",
            "picture",
            "oleObjects",
            "controls",
            "webPublishItems",
            "tableParts",
            "extLst",
        ];
        let offset = if let Some(node) = root.children().find(|node| {
            node.tag_name().namespace() == Some(SHEET_NS)
                && following.contains(&node.tag_name().name())
        }) {
            node.range().start
        } else {
            xml.rfind("</worksheet>")
                .context("missing worksheet closing tag")?
        };
        let mut markup = String::from("<hyperlinks>");
        for (index, (area, link)) in self.links.iter().enumerate() {
            markup.push_str(&format!("<hyperlink ref=\"{}\"", area.reference()));
            match &link.destination {
                Destination::Internal(location) => {
                    markup.push_str(&format!(" location=\"{}\"", attribute(location)?));
                }
                Destination::Url(_) => {
                    markup.push_str(&format!(
                        " xmlns:r=\"{OFFICE_REL}\" r:id=\"{}\"",
                        relationship_id(index)
                    ));
                }
                Destination::RelativeFile(..) => anyhow::bail!("unresolved relative hyperlink"),
            }
            if let Some(display) = &link.display {
                markup.push_str(&format!(" display=\"{}\"", attribute(display)?));
            }
            if let Some(tip) = self.tips.get(area) {
                markup.push_str(&format!(" tooltip=\"{}\"", attribute(tip)?));
            }
            markup.push_str("/>");
        }
        markup.push_str("</hyperlinks>");
        xml.insert_str(offset, &markup);
        Document::parse(xml).context("validate worksheet hyperlinks")?;
        Ok(())
    }

    pub fn relationships(&self) -> Result<Option<String>> {
        let mut xml = String::new();
        for (index, link) in self.links.values().enumerate() {
            if let Destination::Url(target) = &link.destination {
                xml.push_str(&format!(
                    "<Relationship Id=\"{}\" Type=\"{OFFICE_REL}/hyperlink\" Target=\"{}\" TargetMode=\"External\"/>",
                    relationship_id(index), target.replace('&', "&amp;")
                ));
            }
        }
        Ok((!xml.is_empty()).then_some(xml))
    }

    pub fn prepare_for_output(
        &mut self,
        source_path: &Path,
        output_path: &Path,
        mut report: impl FnMut(String),
    ) {
        let mut prefix = None;
        self.links.retain(|area, link| {
            if let Destination::Internal(location) = &link.destination {
                if let Err(error) = attribute(location) {
                    report(format!(
                        "超链接 {} 未迁移：目标位置无法写入：{error:#}",
                        area.reference()
                    ));
                    return false;
                }
            }
            if let Some(display) = &link.display {
                if let Err(error) = attribute(display) {
                    report(format!(
                        "超链接 {} 的显示文字未迁移，已保留目标：{error:#}",
                        area.reference()
                    ));
                    link.display = None;
                }
            }
            let Destination::RelativeFile(path, fragment) = &link.destination else {
                return true;
            };
            let result = (|| -> Result<String> {
                let prefix = prefix.get_or_insert_with(|| {
                    let source = workbook_directory(source_path)?;
                    let output = workbook_directory(output_path)?;
                    relative_directory_prefix(&source, &output)
                });
                let prefix = prefix
                    .as_ref()
                    .map_err(|error| anyhow::anyhow!("{error:#}"))?;
                let encoded = path
                    .split(['/', '\\'])
                    .map(encode_uri_segment)
                    .collect::<Vec<_>>()
                    .join("/");
                let mut target = format!("{prefix}{encoded}");
                if let Some(fragment) = fragment {
                    ensure!(!fragment.is_empty(), "empty hyperlink fragment");
                    target.push('#');
                    target.push_str(&normalize_uri(fragment)?);
                }
                ensure!(
                    target.encode_utf16().count() <= 2080,
                    "relative hyperlink exceeds Excel length limit"
                );
                Ok(target)
            })();
            match result {
                Ok(target) => {
                    link.destination = Destination::Url(target);
                    true
                }
                Err(error) => {
                    report(format!("超链接 {} 未迁移：{error:#}", area.reference()));
                    false
                }
            }
        });
        self.tips.retain(|area, tip| {
            if !self.links.contains_key(area) {
                report(format!(
                    "超链接提示 {} 未迁移：找不到对应超链接",
                    area.reference()
                ));
                return false;
            }
            if let Err(error) = attribute(tip) {
                report(format!("超链接提示 {} 未迁移：{error:#}", area.reference()));
                return false;
            }
            true
        });
    }
}

fn relationship_id(index: usize) -> String {
    format!("rIdRustToolsHyperlink{}", index + 1)
}

pub fn insert_relationships(mut xml: String, fragment: &str) -> Result<String> {
    let end_tag = "</Relationships>";
    if xml.is_empty() {
        xml = format!("<Relationships xmlns=\"{PACKAGE_REL}\">{end_tag}");
    }
    let end = xml
        .trim_end()
        .strip_suffix(end_tag)
        .context("invalid worksheet relationships part")?
        .len();
    xml.insert_str(end, fragment);
    let parsed = Document::parse(&xml)?;
    ensure!(
        parsed
            .root_element()
            .has_tag_name((PACKAGE_REL, "Relationships")),
        "invalid worksheet relationships namespace"
    );
    let mut ids = std::collections::BTreeSet::new();
    for item in parsed
        .root_element()
        .children()
        .filter(|item| item.is_element())
    {
        ensure!(
            ids.insert(
                item.attribute("Id")
                    .context("missing worksheet relationship id")?
            ),
            "duplicate worksheet relationship id"
        );
    }
    Ok(xml)
}

fn take_string(input: &mut &[u8]) -> Result<String> {
    decode_terminated(take_counted(input, 2)?)
}

fn take_counted<'a>(input: &mut &'a [u8], unit: usize) -> Result<&'a [u8]> {
    let (length, rest) = input
        .split_at_checked(4)
        .context("truncated hyperlink string length")?;
    let length = usize::try_from(u32::from_le_bytes(length.try_into()?))?
        .checked_mul(unit)
        .context("hyperlink string length overflow")?;
    let (text, remaining) = rest
        .split_at_checked(length)
        .context("truncated hyperlink string")?;
    *input = remaining;
    Ok(text)
}

fn read_url_moniker(input: &mut &[u8]) -> Result<String> {
    let (length, remaining) = input
        .split_at_checked(4)
        .context("truncated URL moniker length")?;
    let length = usize::try_from(u32::from_le_bytes(length.try_into()?))?;
    let (serialized, remaining) = remaining
        .split_at_checked(length)
        .context("truncated URL moniker data")?;
    *input = remaining;

    let terminator = serialized
        .chunks_exact(2)
        .position(|unit| unit == [0, 0])
        .context("URL moniker has no UTF-16 terminator")?;
    let url_end = (terminator + 1) * 2;
    let target = decode_terminated(&serialized[..url_end])?;
    match &serialized[url_end..] {
        [] => {}
        suffix if suffix.len() == 24 => {
            ensure!(
                &suffix[..16] == URL_MONIKER_SERIAL_GUID && suffix[16..20] == [0, 0, 0, 0],
                "unsupported URL moniker serialization metadata"
            );
            // uriFlags affect URL creation/canonicalization. The converter
            // keeps the serialized URL text as-is, so they do not alter the
            // hyperlink target emitted to OOXML.
        }
        _ => anyhow::bail!("unsupported URL moniker trailing data"),
    }
    Ok(target)
}

fn decode_terminated(bytes: &[u8]) -> Result<String> {
    let bytes = bytes
        .strip_suffix(&[0, 0])
        .context("missing hyperlink string terminator")?;
    ensure!(bytes.len() % 2 == 0, "invalid hyperlink UTF-16 length");
    let text = String::from_utf16(&bytes.chunks_exact(2).map(word).collect::<Vec<_>>())?;
    ensure!(!text.contains('\0'), "embedded hyperlink string terminator");
    Ok(text)
}

#[cfg(test)]
mod tests {
    use super::{read_url_moniker, URL_MONIKER_SERIAL_GUID};

    fn url_moniker(url: &str, with_serial: bool) -> Vec<u8> {
        let mut text = url.encode_utf16().collect::<Vec<_>>();
        text.push(0);
        let mut data = text
            .into_iter()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>();
        if with_serial {
            data.extend_from_slice(URL_MONIKER_SERIAL_GUID);
            data.extend([0; 4]);
            data.extend(0x0300_aba5_u32.to_le_bytes());
        }
        let mut moniker = u32::try_from(data.len()).unwrap().to_le_bytes().to_vec();
        moniker.extend(data);
        moniker
    }

    #[test]
    fn reads_url_moniker_with_optional_serialization_metadata() {
        for with_serial in [false, true] {
            let bytes = url_moniker("https://example.invalid/parity", with_serial);
            let mut remaining = bytes.as_slice();
            assert_eq!(
                read_url_moniker(&mut remaining).unwrap(),
                "https://example.invalid/parity"
            );
            assert!(remaining.is_empty());
        }
    }
}

fn read_file_moniker(fields: &mut &[u8], absolute: bool, has_location: bool) -> Result<String> {
    let (prefix, rest) = fields
        .split_at_checked(2)
        .context("truncated file moniker parent count")?;
    let parents = usize::from(word(prefix));
    *fields = rest;
    let ansi = take_counted(fields, 1)?
        .strip_suffix(&[0])
        .context("unterminated file moniker path")?;
    ensure!(
        ansi.len() < 32767 && !ansi.contains(&0),
        "invalid ANSI file moniker extent"
    );
    let (reserved, rest) = fields
        .split_at_checked(24)
        .context("truncated file moniker identifier")?;
    ensure!(
        word(&reserved[2..]) == 0xdead && reserved[4..].iter().all(|&byte| byte == 0),
        "unsupported file moniker version or reserved fields"
    );
    let server_end = word(reserved);
    *fields = rest;
    let unicode = take_counted(fields, 1)?;
    let path = if unicode.is_empty() {
        ensure!(
            ansi.is_ascii(),
            "ANSI-only file moniker code page is unknown"
        );
        std::str::from_utf8(ansi)?.to_owned()
    } else {
        ensure!(
            unicode.len() >= 6 && word(&unicode[4..]) == 3,
            "invalid Unicode file moniker key"
        );
        let (size, _) = unicode.split_at(4);
        let bytes = &unicode[6..];
        ensure!(
            usize::try_from(u32::from_le_bytes(size.try_into()?))? == bytes.len()
                && bytes.len() % 2 == 0,
            "invalid Unicode file moniker length"
        );
        String::from_utf16(&bytes.chunks_exact(2).map(word).collect::<Vec<_>>())?
    };
    ensure!(
        !path.is_empty() && !path.contains(char::is_control),
        "invalid file moniker path"
    );
    if absolute {
        ensure!(
            parents == 0,
            "absolute file moniker contains a parent prefix"
        );
        if let Some(tail) = path.strip_prefix("\\\\") {
            let server = tail
                .split(['\\', '/'])
                .next()
                .context("missing UNC server")?;
            ensure!(
                usize::from(server_end) == 2 + server.encode_utf16().count(),
                "file moniker UNC server boundary disagrees with the path"
            );
        } else {
            ensure!(
                server_end == u16::MAX,
                "non-UNC file moniker has a server boundary"
            );
            // The Excel-generated drive-letter Unicode fixture has one extra
            // terminal UTF-16 NUL outside cbUnicodePathSize. It cannot be the
            // start of an optional location here.
            if !has_location && !unicode.is_empty() && *fields == [0, 0] {
                *fields = &[];
            }
        }
        return Ok(path);
    }
    ensure!(
        server_end == u16::MAX && !path.starts_with(['/', '\\']) && !path.contains(':'),
        "unsupported relative file moniker path"
    );
    let explicit_parents = path
        .split(['/', '\\'])
        .take_while(|part| *part == "..")
        .count();
    ensure!(
        parents == 0 || explicit_parents == 0 || parents == explicit_parents,
        "conflicting file moniker parent directory counts"
    );
    if explicit_parents > 0 {
        Ok(path)
    } else {
        Ok(format!("{}{path}", "../".repeat(parents)))
    }
}

fn valid_file_uri(rest: &str) -> bool {
    let Some((host, path)) = rest.strip_prefix("//").and_then(|uri| uri.split_once('/')) else {
        return false;
    };
    let path = path.split('#').next().unwrap_or("");
    (host.is_empty() || is_file_server(host))
        && (host.is_empty() || !path.is_empty())
        && !path.starts_with('/')
        && !path.contains('?')
        && path.as_bytes().windows(3).all(|part| {
            ![b"%00", b"%2f", b"%5c"]
                .iter()
                .any(|bad| part.eq_ignore_ascii_case(*bad))
        })
}

fn attribute(text: &str) -> Result<String> {
    Ok(escape_text(text)?
        .replace('"', "&quot;")
        .replace('\t', "&#9;")
        .replace('\n', "&#10;"))
}

fn uri_target(mut url: String, location: Option<&str>) -> Result<String> {
    let (scheme, rest) = url.split_once(':').context("hyperlink URL has no scheme")?;
    let file_uri = scheme.eq_ignore_ascii_case("file");
    ensure!(
        match scheme.to_ascii_lowercase().as_str() {
            "http" | "https" => rest.strip_prefix("//").is_some_and(|rest| {
                rest.split(['/', '?', '#'])
                    .next()
                    .is_some_and(|host| !host.is_empty() && !host.contains(char::is_whitespace))
            }),
            "mailto" => !rest.is_empty(),
            "file" => valid_file_uri(rest),
            _ => false,
        },
        "unsupported hyperlink URL scheme or missing authority"
    );
    if let Some(fragment) = location {
        ensure!(
            !url.contains('#') && !fragment.is_empty(),
            "ambiguous hyperlink fragment"
        );
        url.push('#');
        url.push_str(fragment);
    }
    let url = normalize_uri(&url)?;
    if file_uri {
        ensure!(
            url.encode_utf16().count() <= 2080,
            "absolute hyperlink exceeds Excel length limit"
        );
    }
    Ok(url)
}

pub(super) fn normalize_uri(url: &str) -> Result<String> {
    ensure!(
        !url.contains('\\') && !url.bytes().any(|byte| byte.is_ascii_control()),
        "invalid character in hyperlink URL"
    );
    // OPC relationships store URI references. Preserve existing percent
    // escapes and encode source text bytes that are not part of the URI syntax.
    let mut normalized = String::new();
    let bytes = url.as_bytes();
    for (index, &byte) in bytes.iter().enumerate() {
        match byte {
            b'%' => {
                ensure!(
                    bytes
                        .get(index + 1..index + 3)
                        .is_some_and(|digits| digits.iter().all(u8::is_ascii_hexdigit)),
                    "invalid hyperlink percent escape"
                );
                normalized.push('%');
            }
            b'!'
            | b'#'
            | b'$'
            | b'&'
            | b'\''
            | b'('
            | b')'
            | b'*'
            | b'+'
            | b','
            | b'-'
            | b'.'
            | b'/'
            | b'0'..=b'9'
            | b':'
            | b';'
            | b'='
            | b'?'
            | b'@'
            | b'A'..=b'Z'
            | b'['
            | b']'
            | b'_'
            | b'a'..=b'z'
            | b'~' => normalized.push(char::from(byte)),
            _ => {
                use std::fmt::Write;
                write!(normalized, "%{byte:02X}")?;
            }
        }
    }
    ensure!(
        normalized.len() <= 2080,
        "hyperlink URI exceeds Excel length limit"
    );
    Ok(normalized)
}
