//! Source-qualified custom and print names; scope is not the referenced sheet.
//! Lbl/reference geometry and output order are separate from formula caches.
use super::{render_reference, sheet_scope, word, Links, Token};
use crate::xls_shared_conversion::future_function_name;
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};

const FILTER_DATABASE: &str = "_xlnm._FilterDatabase";

#[derive(Default)]
pub(crate) struct Names(Vec<Entry>);

struct Entry {
    source_ordinal: usize,
    name: String,
    scope: Option<(usize, String)>,
    hidden: bool,
    formula: String,
    native_formula: Option<String>,
    print: Option<PrintSetting>,
    output: NameOutput,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum NameOutput {
    Native,
    FilterDatabase,
    Omitted,
}

enum PrintSetting {
    Area(u32, u16, u32, u16),
    Titles {
        rows: Option<(u32, u32)>,
        columns: Option<(u16, u16)>,
    },
}

fn print_operand(expr: &[u8], links: &Links, scope: usize) -> Result<(String, [u16; 4])> {
    ensure!(
        expr.len() == 11 && expr[0] == 0x3b,
        "UNKNOWN: builtin print operand is not a qualified absolute Area3d"
    );
    let ixti = usize::from(word(expr, 1));
    let xti = links
        .xtis
        .get(ixti)
        .context("builtin print XTI outside source table")?;
    ensure!(
        links.self_books.get(xti.book).copied() == Some(true)
            && xti.first >= 0
            && xti.first == xti.last
            && usize::try_from(xti.first)? == scope,
        "UNKNOWN: builtin print name references another/foreign/deleted sheet"
    );
    let geometry = [word(expr, 3), word(expr, 5), word(expr, 7), word(expr, 9)];
    ensure!(
        geometry[0] <= geometry[1] && geometry[2] <= geometry[3] && geometry[3] <= 255,
        "UNKNOWN: reversed/relative/non-BIFF8 builtin print geometry"
    );
    let text = sheet_scope(links, ixti).map_err(anyhow::Error::msg)?;
    Ok((text, geometry))
}

fn parse_builtin_label(raw: &[u8], links: &Links, ordinal: usize) -> Result<Entry> {
    let filter_database = raw.get(15) == Some(&13);
    let expected_flags = if filter_database { 0x21 } else { 0x20 };
    ensure!(
        raw.len() >= 16
            && word(raw, 0) == expected_flags
            && raw[2] == 0
            && raw[3] == 1
            && raw[10..14] == [0; 4]
            && raw[14] == 0
            && raw.len() == 16 + usize::from(word(raw, 4)),
        "UNKNOWN: builtin name flags/string/continued/trailing metadata"
    );
    parse_builtin_name(raw[15], word(raw, 8), &raw[16..], links, ordinal)
}

fn parse_builtin_name(
    kind: u8,
    itab: u16,
    expr: &[u8],
    links: &Links,
    ordinal: usize,
) -> Result<Entry> {
    let itab = usize::from(itab);
    let scope = itab
        .checked_sub(1)
        .context("UNKNOWN: workbook-scoped builtin name")?;
    let sheet = links
        .sheets
        .get(scope)
        .context("builtin name scope outside BoundSheet table")?;
    ensure!(
        sheet.sheet_type == 0,
        "UNKNOWN: builtin name scope is not a worksheet"
    );
    let (name, formula, print, native_formula) = match kind {
        6 => {
            let (source_scope, [top, bottom, left, right]) = print_operand(expr, links, scope)?;
            let all_rows = top == 0 && bottom == u16::MAX;
            let all_columns = left == 0 && right == 255;
            ensure!(
                !(all_rows && all_columns),
                "UNKNOWN: print area spanning both complete axes requires separate qualification"
            );
            let (formula, last_row, last_column) = if all_rows {
                let first = crate::CellCoord::column_name(u32::from(left) + 1);
                let last = crate::CellCoord::column_name(u32::from(right) + 1);
                (format!("{source_scope}!${first}:${last}"), 1_048_575, right)
            } else if all_columns {
                (
                    format!(
                        "{source_scope}!${}:${}",
                        u32::from(top) + 1,
                        u32::from(bottom) + 1
                    ),
                    u32::from(bottom),
                    16_383,
                )
            } else {
                let token = Token {
                    start: 0,
                    len: expr.len(),
                    kind: 0x3b,
                    literal: None,
                };
                let formula = render_reference(links, expr, &token).map_err(anyhow::Error::msg)?;
                (formula, u32::from(bottom), right)
            };
            let range = formula
                .strip_prefix(&source_scope)
                .and_then(|rest| rest.strip_prefix('!'))
                .context("builtin print area lost its source scope")?;
            let output =
                crate::xls_sheet_identity::worksheet_reference_scope(&sheet.name, &source_scope);
            (
                "_xlnm.Print_Area",
                format!("{output}!{range}"),
                Some(PrintSetting::Area(
                    u32::from(top),
                    left,
                    last_row,
                    last_column,
                )),
                Some(formula.replace('\r', "_x000D_")),
            )
        }
        7 => {
            let operands: Vec<&[u8]> = if expr.len() == 11 {
                vec![expr]
            } else {
                ensure!(
                    expr.len() == 26 && expr[0] == 0x29 && word(expr, 1) == 23 && expr[25] == 0x10,
                    "UNKNOWN: builtin title expression is not a qualified memory/area union"
                );
                vec![&expr[3..14], &expr[14..25]]
            };
            let mut rows = None;
            let mut columns = None;
            let mut native = Vec::new();
            let mut output = Vec::new();
            for operand in operands {
                let (scope_text, [top, bottom, left, right]) =
                    print_operand(operand, links, scope)?;
                let range = if left == 0 && right == 255 {
                    ensure!(
                        rows.is_none() && columns.is_none(),
                        "UNKNOWN: duplicate/reordered title row operands"
                    );
                    // OBSERVED net48, report58: complete BIFF8 dimensions map
                    // to the complete OOXML row axis, regardless of author intent.
                    let last = if top == 0 && bottom == u16::MAX {
                        1_048_575
                    } else {
                        u32::from(bottom)
                    };
                    rows = Some((u32::from(top), last));
                    format!("${}:${}", u32::from(top) + 1, last + 1)
                } else {
                    ensure!(
                        top == 0 && bottom == u16::MAX && columns.is_none(),
                        "UNKNOWN: non-axis/duplicate title column operands"
                    );
                    columns = Some((left, right));
                    format!(
                        "${}:${}",
                        crate::CellCoord::column_name(u32::from(left) + 1),
                        crate::CellCoord::column_name(u32::from(right) + 1)
                    )
                };
                let final_scope =
                    crate::xls_sheet_identity::worksheet_reference_scope(&sheet.name, &scope_text);
                native.push(format!("{}!{range}", scope_text.replace('\r', "_x000D_")));
                output.push(format!("{final_scope}!{range}"));
            }
            // The pinned writer emits columns before rows. Require that
            // complete generated expression before mapping to observed net48
            // row-first spelling; never split quoted sheet names on commas.
            native.reverse();
            (
                "_xlnm.Print_Titles",
                output.join(","),
                Some(PrintSetting::Titles { rows, columns }),
                Some(native.join(",")),
            )
        }
        13 => {
            let (source_scope, _) = print_operand(expr, links, scope)?;
            let token = Token {
                start: 0,
                len: expr.len(),
                kind: 0x3b,
                literal: None,
            };
            let formula = render_reference(links, expr, &token).map_err(anyhow::Error::msg)?;
            let range = formula
                .strip_prefix(&source_scope)
                .and_then(|rest| rest.strip_prefix('!'))
                .context("filter database name lost its source scope")?;
            let output =
                crate::xls_sheet_identity::worksheet_reference_scope(&sheet.name, &source_scope);
            (FILTER_DATABASE, format!("{output}!{range}"), None, None)
        }
        _ => anyhow::bail!("UNKNOWN: builtin name is outside qualified print and filter names"),
    };
    Ok(Entry {
        source_ordinal: ordinal,
        name: name.to_owned(),
        scope: Some((scope, sheet.name.clone())),
        hidden: kind == 13,
        formula,
        native_formula,
        print,
        output: if kind == 13 {
            NameOutput::FilterDatabase
        } else {
            NameOutput::Native
        },
    })
}

#[cfg(test)]
fn parse_label(raw: &[u8], links: &Links, ordinal: usize) -> Result<Entry> {
    parse_workbook_label(raw, links, ordinal, false)
}

fn parse_workbook_label(
    raw: &[u8],
    links: &Links,
    ordinal: usize,
    wps_selector: bool,
) -> Result<Entry> {
    ensure!(raw.len() >= 15, "truncated custom Lbl header");
    let flags = word(raw, 0);
    if flags & 0x20 != 0 {
        return parse_builtin_label(raw, links, ordinal);
    }
    ensure!(
        raw[2] == 0,
        "UNKNOWN: custom name flags/macro metadata require separate preservation"
    );
    let count = usize::from(raw[3]);
    ensure!(
        count > 0 && raw[14] <= 1,
        "UNKNOWN: custom name string grammar"
    );
    let end = 15 + count * (1 + usize::from(raw[14]));
    let cce = usize::from(word(raw, 4));
    ensure!(
        end + cce == raw.len(),
        "UNKNOWN: truncated/continued/trailing custom Lbl data"
    );
    let bytes = &raw[15..end];
    let name = if raw[14] == 0 {
        bytes.iter().map(|&b| char::from(b)).collect()
    } else {
        let units: Vec<_> = bytes
            .chunks_exact(2)
            .map(|b| u16::from_le_bytes([b[0], b[1]]))
            .collect();
        String::from_utf16(&units).context("invalid custom name UTF-16")?
    };
    ensure!(
        !name.chars().any(char::is_control),
        "UNKNOWN: custom name contains control characters"
    );
    let scope = match usize::from(word(raw, 8)) {
        0 => None,
        index => {
            let sheet = links
                .sheets
                .get(index - 1)
                .context("custom name scope outside BoundSheet table")?;
            ensure!(
                sheet.sheet_type == 0,
                "UNKNOWN: local name scope is not a qualified worksheet"
            );
            Some((index - 1, sheet.name.clone()))
        }
    };
    let expr = &raw[end..];
    if wps_selector && flags == 0 && scope.is_some() && raw[6..8] == [0; 2] && raw[10..14] == [0; 4]
    {
        // These WPS print names are written as local custom Lbl records.
        // Excel SaveAs interprets their qualified axis geometry as print settings.
        match (name.as_str(), expr) {
            ("Print_Area", [0x3b, ..]) if expr.len() == 11 => {
                return parse_builtin_name(6, word(raw, 8), expr, links, ordinal);
            }
            ("Print_Titles", [0x3b, ..]) if expr.len() == 11 => {
                return parse_builtin_name(7, word(raw, 8), expr, links, ordinal);
            }
            ("Print_Titles", [0x3b, .., 0x10]) if expr.len() == 23 && expr[11] == 0x3b => {
                let expr = [&[0x29, 23, 0], expr].concat();
                return parse_builtin_name(7, word(raw, 8), &expr, links, ordinal);
            }
            _ => {}
        }
    }
    // Preserve source slots for BIFF formula and object references. The fixed
    // net48 writer omits these bodyless definitions from its XLSX name table.
    let exported = !(expr.is_empty()
        && scope.is_none()
        && raw[10..14] == [0; 4]
        && matches!(flags, 0 | 0x000c | 0x038c));
    let formula = match (exported, flags, expr) {
        (false, _, _) => String::new(),
        (true, 0x0001 | 0x000b, [0x1c, 0x1d]) => "#NAME?".to_owned(),
        (true, 0x0001 | 0x000b, [0x1c, 0x2a]) => "#N/A".to_owned(),
        // WPS stores IFERROR as a hidden global selector with the User Defined
        // function category. Keep its ordinal and match the .NET name table.
        (true, 0x038b, [0x1c, 0x1d]) if future_function_name(raw).is_some() => "#NAME?".to_owned(),
        (true, 0 | 1, _) => render_custom_reference(expr, links)?,
        _ => {
            anyhow::bail!("UNKNOWN: custom name flags/macro metadata require separate preservation")
        }
    };
    Ok(Entry {
        source_ordinal: ordinal,
        name,
        scope,
        hidden: flags & 1 != 0,
        formula,
        native_formula: None,
        print: None,
        output: if exported {
            NameOutput::Native
        } else {
            NameOutput::Omitted
        },
    })
}

fn render_custom_reference(expr: &[u8], links: &Links) -> Result<String> {
    ensure!(
        expr.first().is_some_and(|b| (0x20..=0x7f).contains(b)),
        "UNKNOWN: custom name operand is not a classified reference token"
    );
    let kind = expr
        .first()
        .map(|b| (b & 31) | 32)
        .context("UNKNOWN: empty custom name formula")?;
    ensure!(
        matches!((kind, expr.len()), (0x3a, 7) | (0x3b, 11)),
        "UNKNOWN: custom name formula is not a single qualified reference"
    );
    let xti = links
        .xtis
        .get(usize::from(word(expr, 1)))
        .context("custom name XTI outside source table")?;
    ensure!(
        links.self_books.get(xti.book).copied() == Some(true)
            && xti.first >= 0
            && xti.first == xti.last,
        "UNKNOWN: foreign/deleted/multi-sheet custom name scope"
    );
    let columns: &[usize] = if kind == 0x3a { &[5] } else { &[7, 9] };
    ensure!(
        columns.iter().all(|&at| word(expr, at) <= 255),
        "UNKNOWN: relative/non-BIFF8 custom name reference"
    );
    if kind == 0x3b {
        ensure!(
            !(word(expr, 3) == 0 && word(expr, 5) == u16::MAX)
                && !(word(expr, 7) == 0 && word(expr, 9) == 255),
            "UNKNOWN: full-dimension custom name canonicalization"
        );
    }
    let token = Token {
        start: 0,
        len: expr.len(),
        kind,
        literal: None,
    };
    render_reference(links, expr, &token)
        .map_err(anyhow::Error::msg)
        .context("render source-qualified custom name reference")
}

impl Names {
    pub(super) fn read(stream: &[u8], links: &Links) -> Result<Self> {
        let mut entries = Vec::new();
        let mut identities = BTreeSet::new();
        let mut filter_sheets = BTreeSet::new();
        let mut labels = Vec::new();
        let mut previous_name = false;
        let mut closed = false;
        for record in crate::biff_records::RecordCursor::new(stream) {
            let record = record?;
            ensure!(
                !(previous_name && record.id == 0x3c),
                "UNKNOWN: continued name collection"
            );
            previous_name = false;
            if record.id == 0x18 {
                ensure!(record.data.len() >= 15, "truncated Lbl header");
                labels.push(record.data);
                previous_name = true;
            }
            if record.id == 10 {
                closed = true;
                break;
            }
        }
        ensure!(closed, "custom-name globals lack EOF");
        let wps_selector = labels
            .iter()
            .any(|raw| word(raw, 0) == 0x038b && future_function_name(raw).is_some());
        for (index, raw) in labels.into_iter().enumerate() {
            let ordinal = index + 1;
            let entry = parse_workbook_label(raw, links, ordinal, wps_selector)
                .with_context(|| format!("source Lbl#{ordinal}"))?;
            ensure!(
                identities.insert((entry.name.to_lowercase(), entry.scope.as_ref().map(|s| s.0))),
                "UNKNOWN: duplicate name identity in the same source scope"
            );
            if entry.output == NameOutput::FilterDatabase {
                let (_, sheet) = entry.scope.as_ref().context("filter name scope missing")?;
                filter_sheets.insert(sheet.clone());
            }
            entries.push(entry);
        }
        // A name can remain after its filter has been removed. The observed
        // net48 output retains the name without creating filter criteria.
        if !filter_sheets.is_empty() {
            for (sheet, records) in crate::biff_records::list_worksheet_root_records(stream)? {
                if filter_sheets.remove(&sheet) {
                    ensure!(
                        records
                            .iter()
                            .all(|(id, _, _)| !matches!(id, 0x009b | 0x009d | 0x009e | 0x087e)),
                        "UNKNOWN: filter database name on {sheet:?} has active filter metadata"
                    );
                }
            }
            ensure!(filter_sheets.is_empty(), "filter name worksheet missing");
        }
        Ok(Self(entries))
    }

    pub(super) fn global_formula_operand(&self, ordinal: u32) -> Option<&str> {
        let index = usize::try_from(ordinal.checked_sub(1)?).ok()?;
        let entry = self.0.get(index)?;
        (entry.scope.is_none() && entry.output == NameOutput::Native && entry.print.is_none())
            .then_some(entry.name.as_str())
    }

    fn exported(&self) -> impl Iterator<Item = &Entry> {
        self.0
            .iter()
            .filter(|entry| entry.output != NameOutput::Omitted)
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.exported().next().is_none()
    }

    pub(crate) fn write(&self, workbook: &mut rust_xlsxwriter::Workbook) -> Result<()> {
        for entry in self
            .exported()
            .filter(|entry| entry.output == NameOutput::Native && entry.print.is_none())
        {
            let writer_name = entry.scope.as_ref().map_or_else(
                || entry.name.clone(),
                |(_, sheet)| format!("'{}'!{}", sheet.replace('\'', "''"), entry.name),
            );
            workbook
                .define_name(writer_name, &entry.formula)
                .with_context(|| {
                    format!("write source Lbl#{} {:?}", entry.source_ordinal, entry.name)
                })?;
        }
        Ok(())
    }

    pub(crate) fn write_print_settings(
        &self,
        sheet: &str,
        worksheet: &mut rust_xlsxwriter::Worksheet,
    ) -> Result<(usize, usize)> {
        let mut areas = 0;
        let mut titles = 0;
        for entry in self
            .0
            .iter()
            .filter(|e| e.scope.as_ref().is_some_and(|(_, name)| name == sheet))
        {
            match &entry.print {
                Some(PrintSetting::Area(top, left, bottom, right)) => {
                    worksheet.set_print_area(*top, *left, *bottom, *right)?;
                    areas += 1;
                }
                Some(PrintSetting::Titles { rows, columns }) => {
                    if let Some((first, last)) = rows {
                        worksheet.set_repeat_rows(*first, *last)?;
                        titles += 1;
                    }
                    if let Some((first, last)) = columns {
                        worksheet.set_repeat_columns(*first, *last)?;
                        titles += 1;
                    }
                }
                None => {}
            }
        }
        Ok((areas, titles))
    }

    pub(crate) fn apply(&self, editor: &mut crate::XlsxEditor) -> Result<()> {
        if self.is_empty() {
            return Ok(());
        }
        let xml = crate::part_text(&editor.parts, &editor.workbook_part)?;
        let doc = Document::parse(&xml)?;
        let tables: Vec<_> = doc
            .root_element()
            .children()
            .filter(|n| n.has_tag_name((crate::MAIN_NS, "definedNames")))
            .collect();
        ensure!(tables.len() <= 1, "generated names have multiple tables");
        let nodes: Vec<_> = tables.iter().flat_map(|table| table.children()).collect();
        ensure!(
            nodes.len()
                == self
                    .exported()
                    .filter(|entry| entry.output == NameOutput::Native)
                    .count()
                && nodes
                    .iter()
                    .all(|n| n.has_tag_name((crate::MAIN_NS, "definedName"))),
            "UNKNOWN: generated name table has extra content"
        );
        let sheets: Vec<_> = doc
            .descendants()
            .filter(|n| n.has_tag_name((crate::MAIN_NS, "sheet")))
            .map(|n| n.attribute("name").unwrap_or(""))
            .collect();
        let mut markup = String::new();
        for entry in self.exported() {
            let local = entry.scope.as_ref().map(|(index, _)| index.to_string());
            if let Some((index, sheet)) = &entry.scope {
                let bound = if entry.print.is_some() {
                    // The generated-package opener already bound source ordinals
                    // to sheet IDs, relationships and concrete worksheet parts.
                    editor.sheets().get(*index).map(|info| info.name.as_str())
                } else {
                    sheets.get(*index).copied()
                };
                ensure!(
                    bound == Some(sheet.as_str()),
                    "name source/output worksheet identity mismatch"
                );
            }
            if entry.output == NameOutput::FilterDatabase {
                // The native writer reserves this name for an active filter.
                // Here the source has a hidden name and no filter object.
                let local = local.as_deref().context("filter name scope missing")?;
                let prefix = crate::element_prefix(&xml, doc.root_element())?;
                let tag = if prefix.is_empty() {
                    "definedName".to_owned()
                } else {
                    format!("{prefix}:definedName")
                };
                let formula = crate::escape_text(&entry.formula);
                markup.push_str(&format!(
                    "<{tag} name=\"{FILTER_DATABASE}\" localSheetId=\"{local}\" hidden=\"1\">{formula}</{tag}>"
                ));
                continue;
            }
            let matches: Vec<_> = nodes
                .iter()
                .filter(|n| {
                    n.attribute("name") == Some(entry.name.as_str())
                        && n.attribute("localSheetId") == local.as_deref()
                })
                .collect();
            ensure!(
                matches.len() == 1,
                "generated name identity absent/ambiguous: {:?}",
                entry.name
            );
            let node = *matches[0];
            ensure!(
                node.children().all(|n| n.is_text())
                    && node.text()
                        == Some(entry.native_formula.as_deref().unwrap_or(&entry.formula)),
                "generated name formula differs from complete source rendering"
            );
            let mut updates = BTreeMap::new();
            let mut removes = BTreeSet::new();
            if entry.hidden {
                updates.insert("hidden".to_owned(), "1".to_owned());
            } else {
                removes.insert("hidden".to_owned());
            }
            let inner = if entry.print.is_some() && node.text() != Some(entry.formula.as_str()) {
                crate::escape_text(&entry.formula)
            } else {
                crate::element_inner(&xml, node)?
            };
            let changed = crate::replace_node(&xml, node, &inner, &updates, &removes)?;
            let start = node.range().start;
            let end = changed.len() - (xml.len() - node.range().end);
            markup.push_str(&changed[start..end]);
        }
        // Source ordinal order is observed in the fixed name matrices. Keep
        // node fields intact; this is output mapping, not diff normalization.
        let updated = crate::upsert_root_child(
            &xml,
            "definedNames",
            &BTreeMap::new(),
            &BTreeSet::new(),
            &markup,
            crate::workbook_order(),
        )?;
        Document::parse(&updated)?;
        editor.set_part_text(&editor.workbook_part.clone(), &updated)
    }
}

#[cfg(test)]
mod tests {
    use super::{parse_label, parse_workbook_label, NameOutput};
    use crate::xls_3d_formula::{BoundSheet, Links, Xti};

    #[test]
    fn preserves_qualified_name_slots_and_whole_axis_print_areas() {
        let links = Links {
            sheets: vec![BoundSheet {
                name: "List of Organisations".into(),
                position: 0,
                sheet_type: 0,
            }],
            self_books: vec![true],
            xtis: vec![Xti {
                book: 0,
                first: 0,
                last: 0,
            }],
            external: Default::default(),
            future_selectors: Default::default(),
        };
        let label = |flags: u16, scope: u16, name: &[u8], expr: &[u8]| {
            let mut raw = vec![0; 15];
            raw[..2].copy_from_slice(&flags.to_le_bytes());
            raw[3] = name.len() as u8;
            raw[4..6].copy_from_slice(&(expr.len() as u16).to_le_bytes());
            raw[8..10].copy_from_slice(&scope.to_le_bytes());
            raw.extend_from_slice(name);
            raw.extend_from_slice(expr);
            raw
        };
        let error =
            parse_label(&label(0x0b, 0, b"_xlfn.SINGLE", &[0x1c, 0x2a]), &links, 1).unwrap();
        assert!(error.output == NameOutput::Native && error.hidden);
        assert_eq!(error.formula, "#N/A");
        let selector = parse_label(&label(0x038b, 0, b"_xlfn.IFERROR", &[0x1c, 0x1d]), &links, 1).unwrap();
        assert!(selector.output == NameOutput::Native && selector.hidden);
        assert_eq!(selector.formula, "#NAME?");
        assert!(parse_label(&label(0x038b, 1, b"_xlfn.IFERROR", &[0x1c, 0x1d]), &links, 1).is_err());
        assert!(parse_label(&label(0x038b, 0, b"_xlfn.UNKNOWN", &[0x1c, 0x1d]), &links, 1).is_err());
        let procedure = parse_label(&label(0x038c, 0, b"Run", &[]), &links, 2).unwrap();
        assert!(procedure.output == NameOutput::Omitted);
        assert_eq!(procedure.source_ordinal, 2);
        assert!(parse_label(&label(0x000c, 0, b"Run", &[0x1c, 0x1d]), &links, 2).is_err());

        let area = [0x3b, 0, 0, 0, 0, 255, 255, 0, 0, 18, 0];
        let print_area = parse_label(&label(0x20, 1, &[6], &area), &links, 3).unwrap();
        assert_eq!(print_area.formula, "'List of Organisations'!$A:$S");
        assert!(matches!(
            print_area.print,
            Some(super::PrintSetting::Area(0, 0, 1_048_575, 18))
        ));
        let area = [0x3b, 0, 0, 0, 0, 241, 0, 0, 0, 3, 0];
        let filter_database = parse_label(&label(0x21, 1, &[13], &area), &links, 4).unwrap();
        assert!(filter_database.output == NameOutput::FilterDatabase && filter_database.hidden);
        assert!(filter_database.print.is_none());
        assert_eq!(filter_database.name, super::FILTER_DATABASE);
        assert_eq!(
            filter_database.formula,
            "'List of Organisations'!$A$1:$D$242"
        );
        let raw = label(0, 1, b"Print_Area", &area);
        assert_eq!(parse_label(&raw, &links, 5).unwrap().name, "Print_Area");
        let area = parse_workbook_label(&raw, &links, 5, true).unwrap();
        assert_eq!(area.name, "_xlnm.Print_Area");
        assert_eq!(area.formula, "'List of Organisations'!$A$1:$D$242");

        let titles = [0x3b, 0, 0, 2, 0, 3, 0, 0, 0, 255, 0, 0x3b, 0, 0, 0, 0, 255, 255, 0, 0, 0, 0, 0x10];
        let raw = label(0, 1, b"Print_Titles", &titles);
        assert!(parse_label(&raw, &links, 6).is_err());
        let titles = parse_workbook_label(&raw, &links, 6, true).unwrap();
        assert_eq!(titles.name, "_xlnm.Print_Titles");
        assert_eq!(titles.formula, "'List of Organisations'!$3:$4,'List of Organisations'!$A:$A");
    }

    #[test]
    fn rejects_unqualified_print_geometry_metadata_and_union_boundaries() {
        let links = Links {
            sheets: vec![BoundSheet {
                name: "Data".into(),
                position: 0,
                sheet_type: 0,
            }],
            self_books: vec![true],
            xtis: vec![Xti {
                book: 0,
                first: 0,
                last: 0,
            }],
            external: Default::default(),
            future_selectors: Default::default(),
        };
        let mut record = vec![0x20, 0, 0, 1, 26, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 7];
        record.extend_from_slice(&[
            0x29, 23, 0, 0x3b, 0, 0, 0, 0, 1, 0, 0, 0, 255, 0, 0x3b, 0, 0, 0, 0, 255, 255, 0, 0, 1,
            0, 0x10,
        ]);
        assert!(parse_label(&record, &links, 1).is_ok());
        for (at, value) in [
            (0, 0x21),
            (8, 0),
            (8, 2),
            (15, 8),
            (17, 22),
            (20, 1),
            (29, 0x40),
            (41, 0x11),
        ] {
            let mut changed = record.clone();
            changed[at] = value;
            assert!(
                parse_label(&changed, &links, 1).is_err(),
                "unqualified byte {at}"
            );
        }
        let mut changed = record.clone();
        changed.push(0);
        assert!(parse_label(&changed, &links, 1).is_err());
        let mut changed = record[..16].to_vec();
        changed[4] = 11;
        changed.extend_from_slice(&[0x3b, 0, 0, 1, 0, 2, 0, 1, 0, 2, 0]);
        assert!(
            parse_label(&changed, &links, 1).is_err(),
            "non-axis title range"
        );
        let mut changed = record.clone();
        changed[30..41].copy_from_slice(&record[19..30]);
        assert!(
            parse_label(&changed, &links, 1).is_err(),
            "duplicate title axis"
        );
    }

    #[test]
    fn refuses_unqualified_name_metadata_and_operand_identity_without_guessing() {
        let links = Links {
            sheets: vec![BoundSheet {
                name: "Data".into(),
                position: 0,
                sheet_type: 0,
            }],
            self_books: vec![true],
            xtis: vec![Xti {
                book: 0,
                first: 0,
                last: 0,
            }],
            external: Default::default(),
            future_selectors: Default::default(),
        };
        let mut record = vec![
            0, 0, 0, 1, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, b'N', 0x3a, 0, 0, 0, 0, 0, 0,
        ];
        assert!(parse_label(&record, &links, 1).is_ok());
        for flag in [2, 4, 8] {
            record[0] = flag;
            assert!(parse_label(&record, &links, 1).is_err());
        }
        record[0] = 0;
        record[22] = 0x40;
        assert!(parse_label(&record, &links, 1).is_err());
        record[22] = 0;
        record[17] = 1;
        assert!(parse_label(&record, &links, 1).is_err());
        record[17] = 0;
        record[16] = 0x1a;
        assert!(parse_label(&record, &links, 1).is_err());
        record[16] = 0x3a;
        record.push(0);
        assert!(parse_label(&record, &links, 1).is_err());
    }
}
