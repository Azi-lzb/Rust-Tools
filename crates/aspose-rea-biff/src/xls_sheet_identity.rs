//! Source document dates, worksheet identities, and ordinary workbook tab state.
//! MS-XLS BoundSheet8/CodeName; policy: sheet-identity-policy-001.json.
use crate::{
    biff_records, element_inner, escape_text, escape_xstring, part_text, quoted_sheet_name,
    replace_node, replace_range, sheet_order, upsert_root_child, CellCoord, XlsxEditor,
};
use anyhow::{ensure, Context, Result};
use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
};

#[path = "xls_document_dates.rs"]
mod document_dates;
#[path = "xls_document_text.rs"]
mod document_text;
#[path = "xls_workbook_options.rs"]
mod workbook_options;
use document_dates::DocumentDates;
use document_text::DocumentText;
use workbook_options::WorkbookOptions;

#[derive(Debug)]
struct SheetIdentity {
    name: String,
    state: Option<&'static str>,
    code_name: Option<String>,
    code_name_qualified: bool,
}

#[derive(Debug)]
pub(crate) struct WorkbookTabs {
    pub(crate) active: usize,
    pub(crate) first: usize,
    pub(crate) selected: Vec<bool>,
}

type BoundSheetRecord = (String, usize, Option<&'static str>, u8);

#[derive(Debug)]
pub(crate) struct SheetIdentities {
    sheets: Vec<SheetIdentity>,
    worksheets_only: bool,
    tabs: Option<WorkbookTabs>,
    options: WorkbookOptions,
    document_dates: DocumentDates,
    document_text: DocumentText,
}

impl SheetIdentities {
    pub(crate) fn write_custom_properties(&self, output: &mut rust_xlsxwriter::Workbook) {
        self.document_text.write_custom_properties(output);
    }

    pub(crate) fn workbook_tabs(&self, output_sheets: &[String]) -> Option<&WorkbookTabs> {
        let tabs = self.tabs.as_ref()?;
        if self
            .sheets
            .iter()
            .map(|sheet| &sheet.name)
            .eq(output_sheets)
        {
            return Some(tabs);
        }
        eprintln!("sheet-navigation-unqualified status=UNKNOWN_OUTPUT_CONTEXT reason=source worksheet order differs from generated order");
        None
    }
}

pub(crate) fn read(path: &Path) -> Result<Option<SheetIdentities>> {
    let mut identities = parse(&biff_records::read_workbook_stream(path)?)?;
    if let Some(identities) = identities.as_mut() {
        identities.document_dates = DocumentDates::read(path);
        identities.document_text = DocumentText::read(path);
    }
    Ok(identities)
}

fn parse(stream: &[u8]) -> Result<Option<SheetIdentities>> {
    let mut records = biff_records::RecordCursor::new(stream);
    let first = records
        .next()
        .transpose()?
        .context("empty identity stream")?;
    ensure!(
        first.id == 0x0809 && first.data.len() >= 4,
        "identity stream requires BOF"
    );
    if first.data[..2] != [0, 6] {
        return Ok(None);
    }
    ensure!(
        first.data[2..4] == [5, 0],
        "identity requires workbook globals"
    );
    let mut stack = vec![(0usize, 5u16)];
    let mut bounds = Vec::new();
    let mut codes: BTreeMap<usize, Vec<(usize, String)>> = BTreeMap::new();
    let mut sheet_bofs = BTreeMap::new();
    let mut workbook_windows = Vec::new();
    let mut workbook_options = BTreeMap::new();
    let mut sheet_windows: BTreeMap<usize, Vec<&[u8]>> = BTreeMap::new();
    let mut at = first.end();
    while at < stream.len() {
        // Compound streams may end with any number of zero padding bytes,
        // including a short tail. Do not interpret padding as fake records.
        let tail = &stream[at..];
        if tail.iter().take(4).all(|byte| *byte == 0) && tail.iter().all(|byte| *byte == 0) {
            break;
        }
        let record = records
            .next()
            .transpose()?
            .context("identity record missing")?;
        at = record.end();
        let raw = record.data;
        match record.id {
            0x0809 => {
                ensure!(
                    raw.len() >= 4 && raw[..2] == [0, 6],
                    "unqualified identity BOF"
                );
                let kind = u16::from_le_bytes([raw[2], raw[3]]);
                if stack.is_empty() {
                    sheet_bofs.insert(record.offset, kind);
                }
                stack.push((record.offset, kind));
            }
            10 => {
                stack.pop().context("identity EOF without BOF")?;
            }
            0x85 => {
                ensure!(
                    stack == [(0, 5)] && raw.len() >= 8,
                    "unqualified BoundSheet8 scope"
                );
                let size = usize::from(raw[6]);
                ensure!(
                    raw[7] <= 1
                        && size >= 1
                        && size <= 31
                        && raw.len() == 8 + size * (1 + usize::from(raw[7])),
                    "invalid BoundSheet8 name"
                );
                let name = biff_records::parse_short_unicode_string(&raw[6..])?;
                let state = match raw[4] & 3 {
                    0 => None,
                    1 => Some("hidden"),
                    2 => Some("veryHidden"),
                    _ => anyhow::bail!("UNKNOWN: invalid sheet visibility at {}", record.offset),
                };
                let position = u32::from_le_bytes(raw[..4].try_into()?) as usize;
                bounds.push((name, position, state, raw[5]));
            }
            0x003d if stack == [(0, 5)] => workbook_windows.push(raw),
            0x005b | 0x00da | 0x0863 | 0x01ba if stack == [(0, 5)] => {
                workbook_options
                    .entry(record.id)
                    .or_insert_with(Vec::new)
                    .push(raw);
            }
            0x023e if stack.len() == 1 && stack[0].1 == 16 => {
                sheet_windows.entry(stack[0].0).or_default().push(raw);
            }
            0x1ba if stack.len() == 1 && stack[0].1 == 16 => {
                let text = parse_code_name(raw)?;
                codes
                    .entry(stack[0].0)
                    .or_default()
                    .push((record.offset, text));
            }
            _ => {}
        }
    }
    ensure!(stack.is_empty(), "unclosed identity BOF");
    let mut entries = Vec::new();
    let mut names = BTreeSet::new();
    let worksheets_only = !bounds.is_empty() && bounds.iter().all(|entry| entry.3 == 0);
    let tabs = if workbook_windows.is_empty() && sheet_windows.is_empty() {
        None
    } else {
        match read_workbook_tabs(&bounds, &workbook_windows, &sheet_windows) {
            Ok(tabs) => Some(tabs),
            Err(error) => {
                eprintln!(
                    "sheet-navigation-unqualified status=UNKNOWN_SOURCE_CONTEXT reason={error:#}"
                );
                None
            }
        }
    };
    for (name, position, state, kind) in bounds {
        ensure!(names.insert(name.clone()), "duplicate source identity name");
        if kind != 0 {
            continue;
        }
        ensure!(
            sheet_bofs.get(&position) == Some(&16),
            "worksheet identity BOF pointer mismatch for {name:?}"
        );
        let observed = codes.remove(&position).unwrap_or_default();
        let qualified = observed.len() <= 1 && observed.iter().all(|(_, s)| qualified_code_name(s));
        if !qualified {
            eprintln!("sheet-identity-unqualified sheet={name:?} field=codeName records={} reason=source-domain-or-duplicate-policy-UNKNOWN", observed.len());
        }
        let code_name = if qualified {
            observed
                .into_iter()
                .next()
                .map(|(_, s)| s)
                .filter(|s| !s.is_empty())
        } else {
            None
        };
        entries.push(SheetIdentity {
            name,
            state,
            code_name,
            code_name_qualified: qualified,
        });
    }
    Ok(Some(SheetIdentities {
        sheets: entries,
        worksheets_only,
        tabs,
        options: WorkbookOptions::read(&workbook_windows, &workbook_options),
        document_dates: DocumentDates::default(),
        document_text: DocumentText::default(),
    }))
}

fn parse_code_name(raw: &[u8]) -> Result<String> {
    ensure!(raw.len() >= 3 && raw[2] <= 1, "unqualified CodeName string");
    let count = usize::from(u16::from_le_bytes([raw[0], raw[1]]));
    ensure!(
        raw.len() == 3 + count * (1 + usize::from(raw[2])),
        "CodeName length mismatch"
    );
    biff_records::parse_xl_unicode_string(raw)
}

fn qualified_code_name(name: &str) -> bool {
    name.encode_utf16().count() <= 31
        && !name
            .chars()
            .any(|c| c < ' ' || matches!(c, '\u{fffe}' | '\u{ffff}'))
}

fn read_workbook_tabs(
    sheets: &[BoundSheetRecord],
    workbook_windows: &[&[u8]],
    sheet_windows: &BTreeMap<usize, Vec<&[u8]>>,
) -> Result<WorkbookTabs> {
    let [window] = workbook_windows else {
        anyhow::bail!("expected a single BIFF8 Window1 record");
    };
    ensure!(window.len() == 18, "invalid BIFF8 Window1 length");
    ensure!(
        sheets.iter().all(|sheet| sheet.3 == 0),
        "workbook has a non-worksheet tab"
    );
    let word = |offset| usize::from(u16::from_le_bytes([window[offset], window[offset + 1]]));
    let (active, first, declared_count) = (word(10), word(12), word(14));
    ensure!(
        active < sheets.len() && first < sheets.len() && active <= 32766 && first <= 32766,
        "workbook tab index outside the qualified range"
    );
    let mut selected = Vec::with_capacity(sheets.len());
    for (name, offset, state, _) in sheets {
        let windows = sheet_windows
            .get(offset)
            .map(Vec::as_slice)
            .unwrap_or_default();
        let [raw] = windows else {
            anyhow::bail!("expected a single Window2 for worksheet {name:?}");
        };
        ensure!(
            raw.len() == 18,
            "invalid Window2 length for worksheet {name:?}"
        );
        let is_selected = u16::from_le_bytes([raw[0], raw[1]]) & 0x0200 != 0;
        ensure!(
            !is_selected || state.is_none(),
            "hidden worksheet {name:?} is selected"
        );
        selected.push(is_selected);
    }
    ensure!(
        selected[active] && selected.iter().filter(|&&value| value).count() == declared_count,
        "Window1 active and selection count disagree with Window2"
    );
    Ok(WorkbookTabs {
        active,
        first,
        selected,
    })
}

impl XlsxEditor {
    pub(crate) fn preserve_workbook_options(
        &mut self,
        identities: &SheetIdentities,
        tabs: Option<&WorkbookTabs>,
    ) -> Result<()> {
        identities.options.apply(self, tabs.map(|tab| tab.first))
    }

    pub(crate) fn preserve_sheet_identities(&mut self, identities: &SheetIdentities) -> Result<()> {
        let xml = part_text(&self.parts, &self.workbook_part)?;
        let doc = roxmltree::Document::parse(&xml)?;
        let sheets = doc
            .root_element()
            .children()
            .find(|n| n.has_tag_name((crate::MAIN_NS, "sheets")))
            .context("workbook sheets missing")?;
        let mut changes = Vec::new();
        for entry in &identities.sheets {
            let sheet = self.sheet(&entry.name)?;
            let matches = sheets
                .children()
                .filter(|n| {
                    n.has_tag_name((crate::MAIN_NS, "sheet"))
                        && n.attribute("sheetId") == Some(sheet.sheet_id.as_str())
                })
                .collect::<Vec<_>>();
            ensure!(
                matches.len() == 1,
                "source identity has no unique output sheet {:?}",
                entry.name
            );
            let node = matches[0];
            let mut attrs = BTreeMap::new();
            let mut removes = BTreeSet::new();
            if qualified_sheet_name(&entry.name) {
                let name = escape_sheet_title(&entry.name).replace('\n', "_x000a_");
                if name != entry.name {
                    attrs.insert("name".into(), name);
                }
            }
            if let Some(state) = entry.state {
                attrs.insert("state".into(), state.into());
            } else {
                removes.insert("state".into());
            }
            let changed = replace_node(&xml, node, &element_inner(&xml, node)?, &attrs, &removes)?;
            let prefix = node.range().start;
            let end = changed.len() - (xml.len() - node.range().end);
            changes.push((node.range(), changed[prefix..end].to_owned()));
            if entry.code_name_qualified {
                let part = sheet.part.clone();
                let sheet_xml = part_text(&self.parts, &part)?;
                let document = roxmltree::Document::parse(&sheet_xml)?;
                let properties = document
                    .root_element()
                    .children()
                    .filter(|n| n.has_tag_name((crate::MAIN_NS, "sheetPr")))
                    .collect::<Vec<_>>();
                ensure!(properties.len() <= 1, "duplicate sheetPr");
                if entry.code_name.is_some() || !properties.is_empty() {
                    let inner = properties
                        .first()
                        .map(|n| element_inner(&sheet_xml, *n))
                        .transpose()?
                        .unwrap_or_default();
                    let mut attrs = BTreeMap::new();
                    let mut removes = BTreeSet::new();
                    if let Some(code) = &entry.code_name {
                        attrs.insert("codeName".into(), code.clone());
                    } else {
                        removes.insert("codeName".into());
                    }
                    let updated = upsert_root_child(
                        &sheet_xml,
                        "sheetPr",
                        &attrs,
                        &removes,
                        &inner,
                        sheet_order(),
                    )?;
                    self.set_part_text(&part, &updated)?;
                }
            }
        }
        let mut updated = xml;
        changes.sort_by_key(|(range, _)| range.start);
        for (range, markup) in changes.into_iter().rev() {
            updated = replace_range(&updated, range, &markup);
        }
        self.set_part_text(&self.workbook_part.clone(), &updated)?;
        identities.document_dates.apply(self)?;
        let worksheet_names = identities.worksheets_only.then(|| {
            identities
                .sheets
                .iter()
                .map(|sheet| sheet.name.as_str())
                .collect::<Vec<_>>()
        });
        identities
            .document_text
            .apply(self, worksheet_names.as_deref())
    }

    pub(crate) fn rewrite_cr_defined_name_refs(&mut self, serialize: bool) -> Result<()> {
        if !self
            .sheets
            .iter()
            .any(|sheet| sheet.name.contains('\r') && qualified_sheet_name(&sheet.name))
        {
            return Ok(());
        }
        let workbook = self.workbook_part.clone();
        let xml = part_text(&self.parts, &workbook)?;
        let doc = roxmltree::Document::parse(&xml)?;
        let scopes: Vec<_> = self
            .sheets
            .iter()
            .filter(|s| s.name.contains('\r') && qualified_sheet_name(&s.name))
            .map(|s| {
                let source = format!("{}!", quoted_sheet_name(&s.name));
                let xml_source = escape_text(&source);
                let retained = xml_source.replace('\r', "&#xD;");
                let prefix = if serialize {
                    source
                } else {
                    xml_source.replace('\r', "_x000D_")
                };
                let encoded = escape_sheet_title(&s.name);
                let mut chars = encoded.chars();
                // A CR escape contains underscores, so it cannot be an A1 name.
                let simple = chars.next().is_some_and(|c| c == '_' || c.is_alphabetic())
                    && chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'));
                let output = if simple {
                    encoded
                } else {
                    quoted_sheet_name(&encoded)
                };
                (prefix, retained, output)
            })
            .collect();
        let mut changes = Vec::new();
        for node in doc
            .root_element()
            .children()
            .filter(|n| n.has_tag_name((crate::MAIN_NS, "definedNames")))
            .flat_map(|n| n.children())
            .filter(|n| n.has_tag_name((crate::MAIN_NS, "definedName")))
        {
            if !node
                .attribute("name")
                .is_some_and(|name| !name.starts_with("_xlnm."))
                || !node.children().all(|child| child.is_text())
            {
                continue;
            }
            let inner = element_inner(&xml, node)?;
            let formula = if serialize {
                node.text().unwrap_or("")
            } else {
                &inner
            };
            let Some((geometry, prefix, retained, output)) =
                scopes.iter().find_map(|(prefix, retained, output)| {
                    formula
                        .strip_prefix(prefix)
                        .map(|geometry| (geometry, prefix, retained, output))
                })
            else {
                continue;
            };
            let mut cells = geometry.split(':');
            let absolute = |cell: &str| {
                cell.starts_with('$')
                    && cell.matches('$').count() == 2
                    && CellCoord::parse(cell).is_ok()
            };
            if !cells.next().is_some_and(absolute)
                || !cells.next().is_none_or(absolute)
                || cells.next().is_some()
            {
                continue;
            }
            let payload = if serialize {
                escape_text(&format!("{output}!{geometry}"))
            } else {
                ensure!(
                    self.sheets
                        .iter()
                        .filter(|sheet| {
                            let scope = format!("{}!", quoted_sheet_name(&sheet.name));
                            escape_text(&scope).replace('\r', "_x000D_") == *prefix
                        })
                        .count()
                        == 1,
                    "ambiguous generated defined-name sheet reference {prefix:?}"
                );
                format!("{retained}{geometry}")
            };
            let changed = replace_node(&xml, node, &payload, &BTreeMap::new(), &BTreeSet::new())?;
            let start = node.range().start;
            let end = changed.len() - (xml.len() - node.range().end);
            changes.push((node.range(), changed[start..end].to_owned()));
        }
        let mut updated = xml;
        for (range, change) in changes.into_iter().rev() {
            updated = replace_range(&updated, range, &change);
        }
        self.set_part_text(&workbook, &updated)
    }
}

fn qualified_sheet_name(name: &str) -> bool {
    name.chars()
        .all(|ch| !document_text::xml_control(ch) || ch == '\r')
}

fn escape_sheet_title(name: &str) -> String {
    // Preserve the literal TAB and LF in the title text. CR is an Xstring
    // escape, with the spelling observed for this field in the reference.
    name.split('\r')
        .map(escape_xstring)
        .collect::<Vec<_>>()
        .join("_x000d_")
}

pub(crate) fn worksheet_reference_scope(name: &str, logical_scope: &str) -> String {
    if !qualified_sheet_name(name) {
        return logical_scope.to_owned();
    }
    if !name.contains(['\r', '\n']) {
        return escape_xstring(logical_scope);
    }

    // In the fixed net48 reference, LF and CR are allowed name characters
    // for the quoting decision. Other punctuation can still require quotes.
    let mut chars = name.chars();
    let valid_start = chars
        .next()
        .is_some_and(|ch| ch.is_alphabetic() || matches!(ch, '_' | '\r' | '\n'));
    let quote = !valid_start
        || chars.any(|ch| !ch.is_alphanumeric() && !matches!(ch, '_' | '.' | '\r' | '\n'));
    let encoded = escape_sheet_title(name);
    if quote {
        format!("'{}'", encoded.replace('\'', "''"))
    } else {
        encoded
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn window1_active_and_first_tabs_are_independent_of_window2_display_bit() {
        let sheets = [
            ("Previous".to_owned(), 100, None, 0),
            ("Current".to_owned(), 200, None, 0),
        ];
        let mut workbook = [0; 18];
        workbook[10..16].copy_from_slice(&[1, 0, 1, 0, 2, 0]);
        let mut previous = [0; 18];
        previous[1] = 0x06;
        let mut current = [0; 18];
        current[1] = 0x02;
        let sheet_windows = BTreeMap::from([
            (100, vec![previous.as_slice()]),
            (200, vec![current.as_slice()]),
        ]);

        let tabs = read_workbook_tabs(&sheets, &[&workbook], &sheet_windows).unwrap();
        assert_eq!(tabs.active, 1);
        assert_eq!(tabs.first, 1);
        assert_eq!(tabs.selected, [true, true]);
    }

    #[test]
    fn source_zero_tail_does_not_hide_nonzero_tail_or_missing_eof() {
        let path = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/inherited-inputs/literal-errors-002/source.xls");
        let stream = biff_records::read_workbook_stream(&path).unwrap();
        // Exact frozen source: final sheet EOF ends at2167; the remaining
        // 1929 zero bytes are compound-stream padding, not a record header.
        assert_eq!(stream.len(), 4096);
        assert_eq!(&stream[2163..2167], &[10, 0, 0, 0]);
        assert!(stream[2167..].iter().all(|b| *b == 0));
        assert!(parse(&stream)
            .unwrap()
            .unwrap()
            .sheets
            .iter()
            .any(|s| s.name == "Errors"));
        assert!(parse(&stream[..2163]).is_err(), "unclosed sheet must fail");
        let mut nonzero = stream;
        *nonzero.last_mut().unwrap() = 1;
        assert!(parse(&nonzero).is_err(), "nonzero residual byte must fail");
    }

    #[test]
    fn actual_source_long_code_name_remains_unqualified_without_losing_state() {
        let path = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/sheet-identity-001/inputs/identity-14.xls");
        let model = read(&path).unwrap().unwrap();
        let target = model.sheets.iter().find(|s| s.name == "Target").unwrap();
        assert!(!target.code_name_qualified);
        assert_eq!(target.state, None);
        let anchor = model.sheets.iter().find(|s| s.name == "Anchor").unwrap();
        assert!(anchor.code_name_qualified);
        assert_eq!(anchor.code_name.as_deref(), Some("Sheet1"));
    }
}
