//! Measured BIFF8 document-heading presence and worksheet title projection.
use super::super::{escape_sheet_title, qualified_sheet_name};
use super::{patch_group, EP};
use crate::escape_text;
use anyhow::Result;
use std::collections::BTreeMap;

const HEADING_PAIR: usize = 12;
const DOCUMENT_PARTS: usize = 13;

#[derive(Debug, Default)]
pub(super) enum DocumentHeadings {
    #[default]
    Unqualified,
    Absent,
    Regenerate,
}

impl DocumentHeadings {
    pub(super) fn read(fields: &BTreeMap<usize, &[u8]>) -> Self {
        // Within a readable property directory, either property triggers a
        // fresh sheet inventory even when its stored payload is malformed.
        if fields.contains_key(&HEADING_PAIR) || fields.contains_key(&DOCUMENT_PARTS) {
            Self::Regenerate
        } else {
            Self::Absent
        }
    }

    pub(super) fn apply(&self, app: &str, worksheets: Option<&[&str]>) -> Result<String> {
        let (headings, titles) = match (self, worksheets) {
            (Self::Absent, Some(_)) => (String::new(), String::new()),
            (Self::Regenerate, Some(names))
                if names.iter().all(|name| qualified_sheet_name(name)) =>
            {
                worksheet_vectors(names)
            }
            _ => {
                eprintln!("document-headings-unqualified fields=HeadingPairs,TitlesOfParts reason=source-vector-or-sheet-identity-UNKNOWN");
                return Ok(app.to_owned());
            }
        };
        patch_group(
            app,
            [
                (EP, "HeadingPairs", Some(headings)),
                (EP, "TitlesOfParts", Some(titles)),
            ],
            |node| node.has_tag_name((EP, "Template")) || node.has_tag_name((EP, "Manager")),
        )
    }
}

fn worksheet_vectors(names: &[&str]) -> (String, String) {
    let count = names.len();
    let headings = format!(
        "<HeadingPairs><vt:vector size=\"2\" baseType=\"variant\"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>{count}</vt:i4></vt:variant></vt:vector></HeadingPairs>"
    );
    let mut titles = format!("<TitlesOfParts><vt:vector size=\"{count}\" baseType=\"lpstr\">");
    for name in names {
        titles.push_str("<vt:lpstr>");
        titles.push_str(&escape_text(&escape_sheet_title(name)));
        titles.push_str("</vt:lpstr>");
    }
    titles.push_str("</vt:vector></TitlesOfParts>");
    (headings, titles)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn heading_and_title_presence_are_independent() {
        let heading = [0x0c, 0x10, 0, 0, 0, 0, 0, 0];
        let titles = [0x1f, 0x10, 0, 0, 0, 0, 0, 0];
        assert!(matches!(
            DocumentHeadings::read(&BTreeMap::new()),
            DocumentHeadings::Absent
        ));
        assert!(matches!(
            DocumentHeadings::read(&BTreeMap::from([(HEADING_PAIR, heading.as_slice())])),
            DocumentHeadings::Regenerate
        ));
        assert!(matches!(
            DocumentHeadings::read(&BTreeMap::from([(DOCUMENT_PARTS, titles.as_slice())])),
            DocumentHeadings::Regenerate
        ));
        let scalar = [3, 0, 0, 0, 1, 0, 0, 0];
        let truncated = [0x0c, 0x10, 0, 0, 2, 0, 0, 0];
        for (id, data) in [
            (HEADING_PAIR, &truncated[..]),
            (DOCUMENT_PARTS, &scalar[..]),
        ] {
            assert!(matches!(
                DocumentHeadings::read(&BTreeMap::from([(id, data)])),
                DocumentHeadings::Regenerate
            ));
        }
    }

    #[test]
    fn projection_keeps_worksheet_titles_in_order() -> Result<()> {
        let app = format!("<Properties xmlns=\"{EP}\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><HeadingPairs/><TitlesOfParts/><Template/></Properties>");
        let xml = DocumentHeadings::Regenerate.apply(&app, Some(&["数据 & 值", "O'Brien"]))?;
        let doc = roxmltree::Document::parse(&xml)?;
        let root = doc.root_element();
        let children = root
            .children()
            .map(|n| n.tag_name().name())
            .collect::<Vec<_>>();
        assert_eq!(children, ["HeadingPairs", "TitlesOfParts", "Template"]);
        let texts = root
            .descendants()
            .filter(|n| n.is_text())
            .filter_map(|n| n.text())
            .collect::<Vec<_>>();
        assert_eq!(texts, ["Worksheets", "2", "数据 & 值", "O'Brien"]);
        let app = DocumentHeadings::Absent.apply(&xml, Some(&["数据 & 值", "O'Brien"]))?;
        assert!(!app.contains("HeadingPairs") && !app.contains("TitlesOfParts"));
        Ok(())
    }
}
