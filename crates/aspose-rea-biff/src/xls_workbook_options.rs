//! BIFF8 Window1, BookBool, BookExt, FileSharing, and global CodeName.
use super::{parse_code_name, qualified_code_name};
use crate::{
    element_inner, part_text, replace_node, upsert_root_child, workbook_order, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Debug, Default)]
pub(super) struct WorkbookOptions {
    view: BTreeMap<String, String>,
    properties: BTreeMap<String, String>,
    recommend_read_only: bool,
}

impl WorkbookOptions {
    pub(super) fn read(windows: &[&[u8]], options: &BTreeMap<u16, Vec<&[u8]>>) -> Self {
        let records = |id| options.get(&id).map(Vec::as_slice).unwrap_or_default();
        let view = read_single("Window1", windows, window_attributes).unwrap_or_default();
        let mut properties = BTreeMap::new();
        if let Some(Some(value)) = read_single("BookBool", records(0x00da), update_links) {
            properties.insert("updateLinks".into(), value.into());
        }
        if read_single("BookExt", records(0x0863), privacy) == Some(true) {
            properties.insert("filterPrivacy".into(), "1".into());
        }
        let recommend_read_only =
            read_single("FileSharing", records(0x005b), readonly_recommendation).unwrap_or(false);
        if let Some(name) = read_single("CodeName", records(0x01ba), |raw| {
            let name = parse_code_name(raw)?;
            ensure!(
                qualified_code_name(&name),
                "code name lies outside the qualified text domain"
            );
            Ok(name)
        }) {
            if !name.is_empty() {
                properties.insert("codeName".into(), name);
            }
        }
        Self {
            view,
            properties,
            recommend_read_only,
        }
    }

    pub(super) fn apply(&self, editor: &mut XlsxEditor, first_tab: Option<usize>) -> Result<()> {
        let mut view = self.view.clone();
        if let Some(first) = first_tab.filter(|first| *first != 0) {
            // The source ordinal is zero-based even when the selected tab differs.
            view.insert("firstSheet".into(), first.to_string());
        }
        if view.is_empty() && self.properties.is_empty() && !self.recommend_read_only {
            return Ok(());
        }
        let part = editor.workbook_part.clone();
        let mut xml = part_text(&editor.parts, &part)?;
        let remove = BTreeSet::new();
        if !view.is_empty() {
            let document = roxmltree::Document::parse(&xml)?;
            let mut children = document
                .root_element()
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "bookViews")))
                .flat_map(|node| node.children())
                .filter(|node| node.has_tag_name((MAIN_NS, "workbookView")));
            let node = children
                .next()
                .context("generated workbook has no primary view")?;
            ensure!(
                children.next().is_none(),
                "generated workbook has multiple views"
            );
            xml = replace_node(&xml, node, &element_inner(&xml, node)?, &view, &remove)?;
        }
        if !self.properties.is_empty() {
            xml = upsert_root_child(
                &xml,
                "workbookPr",
                &self.properties,
                &remove,
                "",
                workbook_order(),
            )?;
        }
        if self.recommend_read_only {
            let attrs = BTreeMap::from([("readOnlyRecommended".into(), "1".into())]);
            xml = upsert_root_child(&xml, "fileSharing", &attrs, &remove, "", workbook_order())?;
        }
        editor.set_part_text(&part, &xml)
    }
}

fn read_single<T>(
    name: &str,
    records: &[&[u8]],
    read: impl FnOnce(&[u8]) -> Result<T>,
) -> Option<T> {
    let result = match records {
        [] => return None,
        [record] => read(record),
        _ => Err(anyhow::anyhow!(
            "expected a single globals record, found {}",
            records.len()
        )),
    };
    match result {
        Ok(value) => Some(value),
        Err(error) => {
            eprintln!("workbook-option-unqualified record={name} reason={error:#}");
            None
        }
    }
}

fn window_attributes(raw: &[u8]) -> Result<BTreeMap<String, String>> {
    ensure!(raw.len() == 18, "unexpected Window1 length");
    let mut attributes = BTreeMap::new();
    for (position, name) in ["xWindow", "yWindow", "windowWidth", "windowHeight"]
        .into_iter()
        .enumerate()
    {
        let at = position * 2;
        let value = i16::from_le_bytes([raw[at], raw[at + 1]]);
        if position < 2 || value > 0 {
            attributes.insert(name.into(), value.to_string());
        } else {
            eprintln!("workbook-option-unqualified record=Window1 field={name} reason=nonpositive dimension");
        }
    }
    let flags = word(raw, 8);
    if flags & 4 != 0 {
        attributes.insert("visibility".into(), "veryHidden".into());
    } else if flags & 1 != 0 {
        attributes.insert("visibility".into(), "hidden".into());
    }
    if flags & 2 != 0 {
        attributes.insert("minimized".into(), "1".into());
    }
    for (mask, name) in [
        (8, "showHorizontalScroll"),
        (16, "showVerticalScroll"),
        (32, "showSheetTabs"),
    ] {
        if flags & mask == 0 {
            attributes.insert(name.into(), "0".into());
        }
    }
    if flags & 64 != 0 {
        attributes.insert("autoFilterDateGrouping".into(), "0".into());
    }
    match word(raw, 16) {
        600 => {}
        value @ 0..=1000 => {
            attributes.insert("tabRatio".into(), value.to_string());
        }
        _ => eprintln!(
            "workbook-option-unqualified record=Window1 field=tabRatio reason=out of range"
        ),
    }
    Ok(attributes)
}

fn update_links(raw: &[u8]) -> Result<Option<&'static str>> {
    ensure!(raw.len() == 2, "unexpected BookBool length");
    match (word(raw, 0) >> 5) & 3 {
        0 => Ok(None),
        1 => Ok(Some("never")),
        2 => Ok(Some("always")),
        _ => anyhow::bail!("invalid external link update mode"),
    }
}

fn privacy(raw: &[u8]) -> Result<bool> {
    ensure!(
        (20..=22).contains(&raw.len())
            && word(raw, 0) == 0x0863
            && u32::from_le_bytes(raw[12..16].try_into()?) as usize == raw.len(),
        "unexpected BookExt layout"
    );
    Ok(raw[16] & 4 != 0)
}

fn readonly_recommendation(raw: &[u8]) -> Result<bool> {
    ensure!(
        raw.len() >= 6 && word(raw, 0) <= 1,
        "invalid FileSharing recommendation"
    );
    if word(raw, 2) != 0 || raw[4..].iter().any(|byte| *byte != 0) {
        eprintln!("workbook-option-unqualified record=FileSharing reason=write reservation or user name is outside the qualified domain");
    }
    Ok(word(raw, 0) == 1)
}

fn word(raw: &[u8], position: usize) -> u16 {
    u16::from_le_bytes([raw[position], raw[position + 1]])
}
