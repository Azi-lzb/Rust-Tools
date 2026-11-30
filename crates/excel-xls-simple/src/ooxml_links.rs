use super::biff_links::{qualified_sheet, ExternalLink, ExternalTarget};
use super::package::{escape_text, SHEET_NS};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::utility::row_col_to_cell;
use std::fmt::Write;
use std::fs;
use std::path::{Component, Path};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const EXTERNAL_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";

#[derive(Default)]
pub struct PackageLinks {
    pub parts: Vec<(String, String)>,
    pub references: String,
    pub relationships: String,
    pub content_types: String,
}

impl PackageLinks {
    pub fn build(links: &[ExternalLink], source: &Path, output: &Path) -> Result<Self> {
        let mut package = Self::default();
        if links.is_empty() {
            return Ok(package);
        }
        for (index, link) in links.iter().enumerate() {
            let number = index + 1;
            let target = match &link.resolved_target {
                Some(target) => target.clone(),
                None => resolved_target(link, source, output, false)?,
            };
            let file = format!("externalLink{number}.xml");
            let part = format!("xl/externalLinks/{file}");
            let id = format!("rIdExternalLink{number}");
            write!(
                package.references,
                "<externalReference xmlns:r=\"{REL}\" r:id=\"{id}\"/>"
            )?;
            write!(package.relationships,
                "<Relationship Id=\"{id}\" Type=\"{REL}/externalLink\" Target=\"externalLinks/{file}\"/>")?;
            write!(
                package.content_types,
                "<Override PartName=\"/{part}\" ContentType=\"{EXTERNAL_CONTENT_TYPE}\"/>"
            )?;
            package.parts.push((part, book_xml(link, number)?));
            let target = target.replace('&', "&amp;");
            let relationships = format!(
                "<Relationships xmlns=\"{PACKAGE_REL}\"><Relationship Id=\"rId1\" Type=\"{REL}/externalLinkPath\" Target=\"{target}\" TargetMode=\"External\"/></Relationships>"
            );
            Document::parse(&relationships)
                .context("validate external workbook link relationship")?;
            package
                .parts
                .push((format!("xl/externalLinks/_rels/{file}.rels"), relationships));
        }
        package.references = format!(
            "<externalReferences>{}</externalReferences>",
            package.references
        );
        Ok(package)
    }

    pub fn workbook_xml(&self, xml: &str) -> Result<String> {
        let input = Document::parse(xml)?;
        let workbook = input.root_element();
        let children = || workbook.children().filter(|node| node.is_element());
        ensure!(
            !children().any(|node| node.has_tag_name((SHEET_NS, "externalReferences"))),
            "unexpected externalReferences in generated workbook"
        );
        let next = children()
            .find(|node| matches!(node.tag_name().name(), "definedNames" | "calcPr"))
            .context("missing insertion point for external references")?;
        let property = children()
            .find(|node| node.has_tag_name((SHEET_NS, "workbookPr")))
            .context("missing workbook properties")?;
        ensure!(
            property.attribute("updateLinks").is_none(),
            "unexpected updateLinks option"
        );
        let mut output = xml.to_owned();
        // Match Excel SaveAs by leaving the OOXML default update policy
        // unspecified. An explicit "never" suppresses the user's Excel link
        // update preference and differs from the COM-produced workbook.
        output.insert_str(next.range().start, &self.references);
        Document::parse(&output).context("validate external reference entries")?;
        Ok(output)
    }
}

#[cfg(test)]
mod workbook_update_policy_tests {
    use super::*;
    use crate::biff_links::ExternalCacheReference;
    use crate::package::Cache;
    use std::collections::BTreeMap;

    #[test]
    fn external_links_keep_excel_default_update_policy() -> Result<()> {
        let package = PackageLinks {
            references: r#"<externalReferences><externalReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdExternalLink1"/></externalReferences>"#.into(),
            ..PackageLinks::default()
        };
        let source = format!(
            r#"<workbook xmlns="{SHEET_NS}"><workbookPr/><sheets><sheet name="Data" sheetId="1" r:id="rId1" xmlns:r="{REL}"/></sheets><calcPr/></workbook>"#
        );

        let output = package.workbook_xml(&source)?;
        let document = Document::parse(&output)?;
        let properties = document
            .root_element()
            .children()
            .find(|node| node.has_tag_name((SHEET_NS, "workbookPr")))
            .context("missing workbook properties after external-link insertion")?;
        assert!(properties.attribute("updateLinks").is_none());
        assert_eq!(
            document
                .root_element()
                .children()
                .filter(|node| node.has_tag_name((SHEET_NS, "externalReferences")))
                .count(),
            1
        );
        Ok(())
    }

    #[test]
    fn external_cache_prunes_only_unreferenced_cells_when_inventory_is_complete() -> Result<()> {
        let mut cached = BTreeMap::new();
        cached.insert((0, 0), Some(Cache::Number("99.5".into())));
        cached.insert((0, 1), Some(Cache::Text("001".into())));
        cached.insert((0, 2), Some(Cache::Boolean(true)));
        cached.insert((0, 3), Some(Cache::Error("#N/A".into())));
        cached.insert((0, 4), None);
        let link = ExternalLink {
            target: ExternalTarget::Web("https://example.invalid/book.xlsx".into()),
            resolved_target: Some("https://example.invalid/book.xlsx".into()),
            sheets: vec!["Data".into()],
            names: Vec::new(),
            cached_sheets: BTreeMap::from([(0, cached)]),
            cache_references_complete: true,
            referenced_cache_ranges: vec![ExternalCacheReference {
                first_sheet: 0,
                last_sheet: 0,
                first: (0, 0),
                last: (0, 1),
            }],
        };
        let xml = book_xml(&link, 1)?;
        let document = Document::parse(&xml)?;
        let cells = document
            .descendants()
            .filter(|node| node.has_tag_name((SHEET_NS, "cell")))
            .filter_map(|node| node.attribute("r"))
            .collect::<Vec<_>>();
        assert_eq!(cells, ["A1", "B1"]);
        Ok(())
    }

    #[test]
    fn external_cache_is_preserved_when_reference_inventory_is_incomplete() -> Result<()> {
        let link = ExternalLink {
            target: ExternalTarget::Web("https://example.invalid/book.xlsx".into()),
            resolved_target: Some("https://example.invalid/book.xlsx".into()),
            sheets: vec!["Data".into()],
            names: Vec::new(),
            cached_sheets: BTreeMap::from([(
                0,
                BTreeMap::from([
                    ((0, 0), Some(Cache::Number("99.5".into()))),
                    ((0, 1), Some(Cache::Text("001".into()))),
                    ((0, 2), Some(Cache::Boolean(true))),
                ]),
            )]),
            cache_references_complete: false,
            referenced_cache_ranges: Vec::new(),
        };
        let xml = book_xml(&link, 1)?;
        let document = Document::parse(&xml)?;
        let cells = document
            .descendants()
            .filter(|node| node.has_tag_name((SHEET_NS, "cell")))
            .filter_map(|node| node.attribute("r"))
            .collect::<Vec<_>>();
        assert_eq!(cells, ["A1", "B1", "C1"]);
        Ok(())
    }
}

pub(super) fn resolved_target(
    link: &ExternalLink,
    source: &Path,
    output: &Path,
    allow_cross_root: bool,
) -> Result<String> {
    let target = match &link.target {
        ExternalTarget::SourceRelative {
            parents,
            components,
        } => relative_workbook_target(
            &workbook_directory(source)?,
            &workbook_directory(output)?,
            output,
            *parents,
            components,
            allow_cross_root,
        )?,
        ExternalTarget::WindowsAbsolute(path) => windows_workbook_uri(path, output)?,
        ExternalTarget::SourceDrive(path) => {
            let drive = source_windows_drive(source)?;
            windows_workbook_uri(&format!("{drive}:\\{path}"), output)?
        }
        ExternalTarget::Web(uri) => uri.clone(),
    };
    ensure!(
        target.encode_utf16().count() <= 218,
        "UNSUPPORTED: external workbook relationship needs Excel's long-path extension"
    );
    Ok(target)
}

fn relative_workbook_target(
    source_dir: &Path,
    output_dir: &Path,
    output: &Path,
    parents: usize,
    components: &[String],
    allow_cross_root: bool,
) -> Result<String> {
    let (basename, directories) = components
        .split_last()
        .context("missing external workbook name")?;
    let mut ancestor = source_dir.to_path_buf();
    for _ in 0..parents {
        ensure!(
            ancestor.pop(),
            "UNSUPPORTED: external link goes above its filesystem root"
        );
    }
    if output
        .file_name()
        .and_then(|name| name.to_str())
        .is_some_and(|name| name.to_uppercase() == basename.to_uppercase())
    {
        let directory = directories
            .iter()
            .fold(ancestor.clone(), |dir, name| dir.join(name));
        ensure!(
            directory != output_dir
                && !directory
                    .canonicalize()
                    .is_ok_and(|path| path == output_dir),
            "UNSUPPORTED: output would become its own external link target"
        );
    }
    let mut uri = match relative_directory_prefix(&ancestor, output_dir) {
        Err(_) if cfg!(windows) && allow_cross_root => {
            // A relative target cannot cross Windows drives or UNC shares.
            // Preserve the resolved source target without opening that file.
            let target = components
                .iter()
                .fold(ancestor, |path, component| path.join(component));
            return absolute_windows_file_uri(&plain_windows_path(&target)?);
        }
        other => other?,
    };
    for directory in directories {
        uri.push_str(&encode_uri_segment(directory));
        uri.push('/');
    }
    uri.push_str(&encode_uri_segment(basename));
    Ok(uri)
}

#[cfg(windows)]
fn source_windows_drive(source: &Path) -> Result<char> {
    use std::path::Prefix;

    // The filename used to open the source defines the drive. Canonicalizing
    // it could return a different volume when the source is under a junction.
    let absolute = std::path::absolute(source)?;
    if let Some(Component::Prefix(prefix)) = absolute.components().next() {
        if let Prefix::Disk(letter) | Prefix::VerbatimDisk(letter) = prefix.kind() {
            return Ok(char::from(letter));
        }
    }
    anyhow::bail!("UNSUPPORTED: source-drive external link requires a Windows drive-letter source")
}

#[cfg(not(windows))]
fn source_windows_drive(_source: &Path) -> Result<char> {
    anyhow::bail!("UNSUPPORTED: source-drive external link requires a Windows drive-letter source")
}

fn windows_workbook_uri(path: &str, output: &Path) -> Result<String> {
    if cfg!(windows) {
        ensure!(
            !is_windows_output(path, output)?,
            "UNSUPPORTED: output would become its own external link target"
        );
    }
    absolute_windows_file_uri(path)
}

fn is_windows_output(path: &str, output: &Path) -> Result<bool> {
    let dirname = workbook_directory(output)?;
    let name = output
        .file_name()
        .context("missing external-link output file name")?;
    let absolute = dirname.join(name);
    let comparable = plain_windows_path(&absolute)?;
    if path.to_uppercase() == comparable.to_uppercase() {
        return Ok(true);
    }
    let linked = Path::new(path);
    if linked
        .file_name()
        .and_then(|name| name.to_str())
        .map(str::to_uppercase)
        != name.to_str().map(str::to_uppercase)
    {
        return Ok(false);
    }
    // The linked parent may not exist. If it does, also check aliases/junctions.
    Ok(workbook_directory(linked).is_ok_and(|linked_dir| linked_dir == dirname))
}

fn plain_windows_path(path: &Path) -> Result<String> {
    let absolute = path.to_str().context("Windows file path is not Unicode")?;
    // canonicalize adds the Windows verbatim prefix, unlike BIFF VirtualPath.
    Ok(if let Some(unc) = absolute.strip_prefix("\\\\?\\UNC\\") {
        format!("\\\\{unc}")
    } else {
        absolute
            .strip_prefix("\\\\?\\")
            .unwrap_or(absolute)
            .to_owned()
    })
}

pub(crate) fn relative_directory_prefix(source_dir: &Path, output_dir: &Path) -> Result<String> {
    let source_path: Vec<_> = source_dir.components().collect();
    let output_path: Vec<_> = output_dir.components().collect();
    let common = source_path
        .iter()
        .zip(&output_path)
        .take_while(|(a, b)| a == b)
        .count();
    ensure!(
        common != 0
            && (source_path.get(1) == output_path.get(1)
                || !matches!(source_path.first(), Some(Component::Prefix(_)))),
        "UNSUPPORTED: cannot rebase external links between filesystem roots"
    );
    let mut prefix = "../".repeat(output_path.len() - common);
    for component in &source_path[common..] {
        let Component::Normal(name) = component else {
            anyhow::bail!("UNSUPPORTED: non-local external workbook base");
        };
        prefix.push_str(&encode_uri_segment(
            name.to_str()
                .context("external workbook directory is not Unicode")?,
        ));
        prefix.push('/');
    }
    Ok(prefix)
}

pub(crate) fn workbook_directory(path: &Path) -> Result<std::path::PathBuf> {
    let dir = path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    fs::canonicalize(dir).with_context(|| format!("resolve workbook directory {}", dir.display()))
}

pub(crate) fn encode_uri_segment(segment: &str) -> String {
    let mut encoded = String::new();
    for ch in segment.chars() {
        // Excel saves Unicode IRI paths and applies an Excel path-length limit
        // to the stored target. UTF-8 percent encoding all non-ASCII bytes
        // can truncate a valid short path on native readback.
        if !ch.is_ascii() || ch.is_ascii_alphanumeric() || matches!(ch, '-' | '_' | '.' | '~') {
            encoded.push(ch);
        } else {
            // Infallible write to String.
            let _ = write!(encoded, "%{:02X}", ch as u8);
        }
    }
    encoded
}

pub(crate) fn absolute_windows_file_uri(path: &str) -> Result<String> {
    ensure!(
        !path.contains(char::is_control),
        "invalid absolute file path character"
    );
    let (authority, drive, tail) = if let Some(path) = path.strip_prefix("\\\\") {
        let (server, tail) = path
            .split_once(['\\', '/'])
            .context("UNC path has no share")?;
        ensure!(
            is_file_server(server) && !tail.is_empty() && !tail.starts_with(['/', '\\']),
            "invalid or unsupported UNC server or share"
        );
        (server, "", tail)
    } else {
        let bytes = path.as_bytes();
        ensure!(
            bytes.first().is_some_and(u8::is_ascii_alphabetic)
                && bytes.get(1) == Some(&b':')
                && matches!(bytes.get(2), Some(b'/' | b'\\')),
            "unsupported absolute Windows file path"
        );
        ("", &path[..2], &path[3..])
    };
    ensure!(
        !tail.contains([':', '*', '?', '<', '>', '"', '|']),
        "invalid character in absolute file path"
    );
    let encoded = tail
        .split(['\\', '/'])
        .map(encode_uri_segment)
        .collect::<Vec<_>>()
        .join("/");
    Ok(if drive.is_empty() {
        format!("file://{authority}/{encoded}")
    } else {
        format!("file:///{drive}/{encoded}")
    })
}

pub(crate) fn is_file_server(server: &str) -> bool {
    !server.is_empty()
        && !matches!(server, "." | "..")
        && server
            .bytes()
            .all(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b'.' | b'-' | b'_'))
}

fn book_xml(link: &ExternalLink, number: usize) -> Result<String> {
    let mut output = format!(
        "<externalLink xmlns=\"{SHEET_NS}\" xmlns:r=\"{REL}\"><externalBook r:id=\"rId1\"><sheetNames>"
    );
    for tab in &link.sheets {
        let escaped = escape_text(tab)?.replace('"', "&quot;");
        write!(output, "<sheetName val=\"{escaped}\"/>")?;
    }
    output.push_str("</sheetNames>");
    if link.names.iter().any(Option::is_some) {
        output.push_str("<definedNames>");
        for name in link.names.iter().flatten() {
            let key = escape_text(&name.name)?.replace('"', "&quot;");
            let sheet = qualified_sheet(number, &link.sheets[name.target]);
            let refers_to =
                escape_text(&format!("{sheet}!{}", name.address))?.replace('"', "&quot;");
            write!(
                output,
                "<definedName name=\"{key}\" refersTo=\"{refers_to}\""
            )?;
            if let Some(scope) = name.scope {
                write!(output, " sheetId=\"{scope}\"")?;
            }
            output.push_str("/>");
        }
        output.push_str("</definedNames>");
    }
    let cached_sheets = link
        .cached_sheets
        .iter()
        .filter_map(|(&tab, values)| {
            let values = values
                .iter()
                .filter(|&(position, _)| {
                    !link.cache_references_complete
                        || link
                            .referenced_cache_ranges
                            .iter()
                            .any(|range| range.contains(tab, *position))
                })
                .collect::<Vec<_>>();
            (!values.is_empty()).then_some((tab, values))
        })
        .collect::<Vec<_>>();
    if !cached_sheets.is_empty() {
        output.push_str("<sheetDataSet>");
        for (tab, values) in &cached_sheets {
            write!(output, "<sheetData sheetId=\"{tab}\">")?;
            let mut current = None;
            for ((row, col), value) in values {
                if current != Some(row) {
                    if current.is_some() {
                        output.push_str("</row>");
                    }
                    write!(output, "<row r=\"{}\">", *row + 1)?;
                    current = Some(row);
                }
                let cell = row_col_to_cell(*row, *col as u16);
                let Some(value) = value else {
                    write!(output, "<cell r=\"{cell}\"/>")?;
                    continue;
                };
                let (kind, raw) = value.render()?;
                let kind = if kind == "n" {
                    String::new()
                } else {
                    format!(" t=\"{kind}\"")
                };
                write!(output, "<cell r=\"{cell}\"{kind}><v>{raw}</v></cell>")?;
            }
            if current.is_some() {
                output.push_str("</row>");
            }
            output.push_str("</sheetData>");
        }
        output.push_str("</sheetDataSet>");
    }
    output.push_str("</externalBook></externalLink>");
    Document::parse(&output).context("validate external workbook cache")?;
    Ok(output)
}

#[cfg(all(test, windows))]
mod tests {
    use super::*;

    #[test]
    fn extended_links_keep_the_resolved_target_across_windows_roots() -> Result<()> {
        let destination = Path::new(r"\\?\F:\Export");
        let output = destination.join("Report.xlsx");
        let components = ["Reference files".to_owned(), "Prices #1.xls".to_owned()];
        for (source, expected) in [
            (
                r"\\?\C:\Reports\2026",
                "file:///C:/Reports/Reference%20files/Prices%20%231.xls",
            ),
            (
                r"\\?\UNC\fileserver\team\Reports",
                "file://fileserver/team/Reference%20files/Prices%20%231.xls",
            ),
        ] {
            assert!(relative_workbook_target(
                Path::new(source),
                destination,
                &output,
                1,
                &components,
                false,
            )
            .is_err());
            assert_eq!(
                relative_workbook_target(
                    Path::new(source),
                    destination,
                    &output,
                    1,
                    &components,
                    true,
                )?,
                expected
            );
        }
        Ok(())
    }
}
