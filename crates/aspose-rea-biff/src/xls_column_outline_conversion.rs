//! Ordinary COLINFO outlines. Width and visibility retain their existing paths.
use crate::{element_inner, replace_markup, MAIN_NS};
use anyhow::{ensure, Context, Result};
use std::collections::{BTreeMap, BTreeSet};

const BIFF_COLUMNS: usize = 256;
const LEVEL_MASK: u16 = 0x0700;
const COLLAPSED: u16 = 0x1000;

#[derive(Clone, Copy, PartialEq, Eq)]
struct Outline {
    level: u8,
    collapsed: bool,
}

pub(super) struct ColumnOutlines {
    columns: [Option<Outline>; BIFF_COLUMNS],
    maximum: u8,
}

impl ColumnOutlines {
    pub(super) fn read(sheet: &str, records: &[(usize, u16, u16, u16)]) -> Option<Self> {
        if records
            .iter()
            .all(|record| record.3 & (LEVEL_MASK | COLLAPSED) == 0)
        {
            return None;
        }
        let mut columns = [None; BIFF_COLUMNS];
        for &(offset, first, last, flags) in records {
            let valid = columns.get_mut(usize::from(first)..=usize::from(last));
            let Some(span) =
                valid.filter(|span| !span.is_empty() && span.iter().all(Option::is_none))
            else {
                eprintln!("unimplemented-source-feature feature=column-outline sheet={sheet:?} offset={offset} status=UNKNOWN_SOURCE_CONTEXT: overlapping or nonordinary COLINFO range {first}..={last}");
                return None;
            };
            span.fill(Some(Outline {
                level: ((flags & LEVEL_MASK) >> 8) as u8,
                collapsed: flags & COLLAPSED != 0,
            }));
        }
        let maximum = columns
            .iter()
            .flatten()
            .map(|column| column.level)
            .max()
            .unwrap_or(0);
        for column in &mut columns {
            if column.is_some_and(|value| value.level == 0 && !value.collapsed) {
                *column = None;
            }
        }
        Some(Self { columns, maximum })
    }

    fn at(&self, column: u16) -> Option<Outline> {
        self.columns.get(usize::from(column - 1)).copied().flatten()
    }

    pub(super) fn patch(&self, sheet: &str, xml: &str) -> Result<Option<String>> {
        let document = roxmltree::Document::parse(xml).context("parse column outline worksheet")?;
        let root = document.root_element();
        let mut found = BTreeSet::new();
        let mut edits = Vec::new();
        for col in root
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "cols")))
            .flat_map(|node| node.children())
            .filter(|node| node.has_tag_name((MAIN_NS, "col")))
        {
            let index = |attr| -> Result<u16> {
                Ok(col
                    .attribute(attr)
                    .context("generated column range missing endpoint")?
                    .parse()?)
            };
            let (first, last) = (index("min")?, index("max")?);
            ensure!(
                first > 0 && first <= last && last <= 16_384,
                "invalid generated column range"
            );
            let owned =
                (first..=last.min(BIFF_COLUMNS as u16)).filter(|&column| self.at(column).is_some());
            let mut has_outline = false;
            for column in owned {
                if !found.insert(column) {
                    eprintln!("unimplemented-source-feature feature=column-outline sheet={sheet:?} column={column} status=UNKNOWN_OUTPUT_CONTEXT: overlapping generated column ranges");
                    return Ok(None);
                }
                has_outline = true;
            }
            if !has_outline {
                continue;
            }
            let raw = &xml[col.range()];
            let inner = element_inner(xml, col)?;
            let mut replacement = String::new();
            let mut start = first;
            let mut current = self.at(first);
            for end in first + 1..=last + 1 {
                let next = self.at(end);
                if end <= last && next == current {
                    continue;
                }
                let mut updates = BTreeMap::new();
                let mut removes = BTreeSet::new();
                if start != first || end - 1 != last {
                    updates.insert("min".to_owned(), start.to_string());
                    updates.insert("max".to_owned(), (end - 1).to_string());
                }
                if let Some(value) = current {
                    if value.level == 0 {
                        removes.insert("outlineLevel".to_owned());
                    } else {
                        updates.insert("outlineLevel".to_owned(), value.level.to_string());
                    }
                    if value.collapsed {
                        updates.insert("collapsed".to_owned(), "1".to_owned());
                    } else {
                        removes.insert("collapsed".to_owned());
                    }
                }
                replacement.push_str(&replace_markup(raw, &inner, &updates, &removes)?);
                start = end;
                current = next;
            }
            edits.push((col.range(), replacement));
        }
        let expected = self.columns.iter().flatten().count();
        if found.len() != expected {
            eprintln!("unimplemented-source-feature feature=column-outline sheet={sheet:?} status=UNKNOWN_OUTPUT_CONTEXT: generated columns cover {} of {expected} qualified source columns", found.len());
            return Ok(None);
        }
        if self.maximum != 0 {
            let mut formats = root
                .children()
                .filter(|node| node.has_tag_name((MAIN_NS, "sheetFormatPr")));
            let format = formats
                .next()
                .context("generated outlined sheet has no sheetFormatPr")?;
            ensure!(
                formats.next().is_none(),
                "duplicate generated sheetFormatPr"
            );
            let updates =
                BTreeMap::from([("outlineLevelCol".to_owned(), self.maximum.to_string())]);
            edits.push((
                format.range(),
                replace_markup(
                    &xml[format.range()],
                    &element_inner(xml, format)?,
                    &updates,
                    &BTreeSet::new(),
                )?,
            ));
        }
        edits.sort_unstable_by_key(|(range, _)| range.start);
        let mut updated = String::with_capacity(xml.len());
        let mut cursor = 0;
        for (range, replacement) in edits {
            updated.push_str(&xml[cursor..range.start]);
            updated.push_str(&replacement);
            cursor = range.end;
        }
        updated.push_str(&xml[cursor..]);
        Ok(Some(updated))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn nested_source_levels_split_generated_width_runs_without_changing_other_attributes() {
        let source = ColumnOutlines::read(
            "Data",
            &[(10, 0, 0, 0), (26, 1, 2, 0x0200), (42, 3, 3, 0x1100)],
        )
        .unwrap();
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetFormatPr defaultRowHeight="13.5" outlineLevelRow="1"/><cols><col min="1" max="6" width="13" hidden="1" customWidth="1"/></cols><sheetData/></worksheet>"#
        );
        let output = source.patch("Data", &xml).unwrap().unwrap();
        let doc = roxmltree::Document::parse(&output).unwrap();
        let format = doc
            .descendants()
            .find(|node| node.has_tag_name((MAIN_NS, "sheetFormatPr")))
            .unwrap();
        assert_eq!(format.attribute("outlineLevelCol"), Some("2"));
        assert_eq!(format.attribute("outlineLevelRow"), Some("1"));
        let ranges: Vec<_> = doc
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "col")))
            .map(|node| {
                assert_eq!(node.attribute("width"), Some("13"));
                assert_eq!(node.attribute("hidden"), Some("1"));
                assert_eq!(node.attribute("customWidth"), Some("1"));
                (
                    node.attribute("min"),
                    node.attribute("max"),
                    node.attribute("outlineLevel"),
                    node.attribute("collapsed"),
                )
            })
            .collect();
        assert_eq!(
            ranges,
            [
                (Some("1"), Some("1"), None, None),
                (Some("2"), Some("3"), Some("2"), None),
                (Some("4"), Some("4"), Some("1"), Some("1")),
                (Some("5"), Some("6"), None, None)
            ]
        );
    }
}
