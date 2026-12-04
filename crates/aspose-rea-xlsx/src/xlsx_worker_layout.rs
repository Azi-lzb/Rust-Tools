use crate::{
    apply_xml_edits, cell_range_reference, defined_name_formula, element_inner, escape_text,
    parse_cell_range, part_text, replace_markup, replace_node, replace_range, sheet_order,
    upsert_nested_child, upsert_nested_text_child, upsert_root_child, workbook_order,
    xlsx_differential_styles::qualified_prefix, CellCoord, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use serde::Deserialize;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct PageSettings {
    orientation: Option<Orientation>,
    fit_to_page: Option<bool>,
    fit_to_width: Option<u16>,
    fit_to_height: Option<u16>,
    #[serde(default)]
    clear_scale: bool,
    paper_size: Option<u16>,
    print_area: Option<String>,
    horizontal_centered: Option<bool>,
    vertical_centered: Option<bool>,
    footer: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "snake_case")]
enum Orientation {
    Portrait,
    Landscape,
}

impl XlsxEditor {
    pub(crate) fn replace_worker_header(
        &mut self,
        sheet: &str,
        search: &str,
        replacement: &str,
    ) -> Result<usize> {
        ensure!(!search.is_empty(), "header search text must not be empty");
        let part = self.sheet(sheet)?.part.clone();
        let xml = self.worker_edit_sheet_xml(&part)?;
        let document = Document::parse(&xml)?;
        let mut edits = Vec::new();
        let mut replacements = 0;
        if let Some(block) = unique_child(document.root_element(), "headerFooter")? {
            for variant in ["oddHeader", "evenHeader", "firstHeader"] {
                let Some(node) = unique_child(block, variant)? else {
                    continue;
                };
                let mut children = node.children();
                let Some(text) = children.next() else {
                    continue;
                };
                ensure!(
                    text.is_text() && children.next().is_none(),
                    "unsupported header text markup in {variant}"
                );
                let text_value = text.text().context("missing header text")?;
                let count = text_value.matches(search).count();
                replacements += count;
                if count != 0 {
                    edits.push((
                        text.range(),
                        escape_text(&text_value.replace(search, replacement)),
                    ));
                }
            }
        }
        if replacements != 0 {
            self.set_part_text(&part, &apply_xml_edits(&xml, edits))?;
        }
        Ok(replacements)
    }

    pub(crate) fn set_worker_page_settings(
        &mut self,
        sheet: &str,
        settings: &PageSettings,
    ) -> Result<()> {
        let index = self
            .sheets
            .iter()
            .position(|info| info.name == sheet)
            .with_context(|| format!("worksheet {sheet:?} not found"))?;
        let part = self.sheets[index].part.clone();
        let mut xml = self.worker_edit_sheet_xml(&part)?;
        let no_removes = BTreeSet::new();
        let mut page = attributes([
            ("fitToWidth", settings.fit_to_width),
            ("fitToHeight", settings.fit_to_height),
            ("paperSize", settings.paper_size),
        ]);
        if let Some(orientation) = &settings.orientation {
            page.insert(
                "orientation".to_owned(),
                match orientation {
                    Orientation::Portrait => "portrait",
                    Orientation::Landscape => "landscape",
                }
                .to_owned(),
            );
        }
        let removes = if settings.clear_scale {
            BTreeSet::from(["scale".to_owned()])
        } else {
            BTreeSet::new()
        };
        if !page.is_empty() || !removes.is_empty() {
            xml = upsert_root_child(&xml, "pageSetup", &page, &removes, "", sheet_order())?;
        }
        if let Some(fit) = settings.fit_to_page {
            let flags = attributes([("fitToPage", Some(u8::from(fit)))]);
            xml = upsert_nested_child(
                &xml,
                "sheetPr",
                "pageSetUpPr",
                &flags,
                &no_removes,
                "",
                sheet_order(),
            )?;
        }
        let options = attributes([
            (
                "horizontalCentered",
                settings.horizontal_centered.map(u8::from),
            ),
            ("verticalCentered", settings.vertical_centered.map(u8::from)),
        ]);
        if !options.is_empty() {
            xml = upsert_root_child(
                &xml,
                "printOptions",
                &options,
                &no_removes,
                "",
                sheet_order(),
            )?;
        }
        if let Some(footer) = &settings.footer {
            xml = set_center_footer(&xml, footer)?;
        }
        let has_page_margins = {
            let doc = Document::parse(&xml)?;
            unique_child(doc.root_element(), "pageMargins")?.is_some()
        };
        if !has_page_margins {
            let defaults = attributes([
                ("left", Some("0.75")),
                ("right", Some("0.75")),
                ("top", Some("1")),
                ("bottom", Some("1")),
                ("header", Some("0.5")),
                ("footer", Some("0.5")),
            ]);
            xml = upsert_root_child(
                &xml,
                "pageMargins",
                &defaults,
                &no_removes,
                "",
                sheet_order(),
            )?;
        }
        let area = settings
            .print_area
            .as_deref()
            .map(|range| defined_name_formula(sheet, range, false))
            .transpose()?;
        if let Some(formula) = area {
            self.set_defined_name("_xlnm.Print_Area", index, &formula)?;
        }
        self.set_part_text(&part, &xml)
    }

    pub(crate) fn set_worker_calculation(
        &mut self,
        full_calc_on_load: Option<bool>,
        force_full_calc: Option<bool>,
    ) -> Result<()> {
        let flags = attributes([
            ("fullCalcOnLoad", full_calc_on_load.map(u8::from)),
            ("forceFullCalc", force_full_calc.map(u8::from)),
        ]);
        if !flags.is_empty() {
            let part = self.workbook_part.clone();
            let xml = part_text(&self.parts, &part)?;
            let xml = upsert_root_child(
                &xml,
                "calcPr",
                &flags,
                &BTreeSet::new(),
                "",
                workbook_order(),
            )?;
            self.set_part_text(&part, &xml)?;
        }
        Ok(())
    }

    pub(crate) fn set_worker_filter(&mut self, sheet: &str, range: Option<&str>) -> Result<()> {
        let index = self
            .sheets
            .iter()
            .position(|info| info.name == sheet)
            .with_context(|| format!("worksheet {sheet:?} not found"))?;
        let part = self.sheets[index].part.clone();
        let xml = self.worker_edit_sheet_xml(&part)?;
        let document = Document::parse(&xml)?;
        let filter = unique_child(document.root_element(), "autoFilter")?;
        let updated = match range {
            Some(range) => {
                let (first, last) = parse_cell_range(range)?;
                let inner = filter
                    .map(|node| element_inner(&xml, node))
                    .transpose()?
                    .unwrap_or_default();
                let reference = cell_range_reference(first, last);
                let definition = defined_name_formula(sheet, &reference, false)?;
                let updated = upsert_root_child(
                    &xml,
                    "autoFilter",
                    &BTreeMap::from([("ref".to_owned(), reference)]),
                    &BTreeSet::new(),
                    &inner,
                    sheet_order(),
                )?;
                self.set_defined_name("_xlnm._FilterDatabase", index, &definition)?;
                self.hide_filter_database(index)?;
                updated
            }
            None => {
                self.remove_filter_database(index)?;
                filter.map_or_else(|| xml.clone(), |node| replace_range(&xml, node.range(), ""))
            }
        };
        self.set_part_text(&part, &updated)
    }

    fn hide_filter_database(&mut self, index: usize) -> Result<()> {
        let part = self.workbook_part.clone();
        let xml = part_text(&self.parts, &part)?;
        let doc = Document::parse(&xml)?;
        let key = index.to_string();
        let mut filters = doc.descendants().filter(|node| {
            node.has_tag_name((MAIN_NS, "definedName"))
                && node.attribute("name") == Some("_xlnm._FilterDatabase")
                && node.attribute("localSheetId") == Some(key.as_str())
        });
        let entry = filters.next().context("missing filter database name")?;
        ensure!(filters.next().is_none(), "duplicate filter database name");
        let updated = replace_node(
            &xml,
            entry,
            &element_inner(&xml, entry)?,
            &attributes([("hidden", Some(1))]),
            &BTreeSet::new(),
        )?;
        self.set_part_text(&part, &updated)
    }

    fn remove_filter_database(&mut self, index: usize) -> Result<()> {
        let part = self.workbook_part.clone();
        let xml = part_text(&self.parts, &part)?;
        let doc = Document::parse(&xml)?;
        let key = index.to_string();
        let edits = doc
            .descendants()
            .filter(|node| {
                node.has_tag_name((MAIN_NS, "definedName"))
                    && node.attribute("name") == Some("_xlnm._FilterDatabase")
                    && node.attribute("localSheetId") == Some(key.as_str())
            })
            .map(|node| (node.range(), String::new()))
            .collect::<Vec<_>>();
        if !edits.is_empty() {
            self.set_part_text(&part, &apply_xml_edits(&xml, edits))?;
        }
        Ok(())
    }

    pub(crate) fn set_worker_column_width(
        &mut self,
        sheet: &str,
        column: u32,
        width: f64,
    ) -> Result<()> {
        Self::validate_column_width(column, width)?;
        let part = self.sheet(sheet)?.part.clone();
        let xml = self.worker_edit_sheet_xml(&part)?;
        let doc = Document::parse(&xml)?;
        let Some(cols) = unique_child(doc.root_element(), "cols")? else {
            return self.set_column_width(sheet, column, width);
        };
        let mut previous = 0;
        let mut target = None;
        let mut insert_before = None;
        for node in cols.children().filter(Node::is_element) {
            ensure!(
                node.has_tag_name((MAIN_NS, "col")),
                "unsupported column markup"
            );
            let min = node
                .attribute("min")
                .context("missing column minimum")?
                .parse::<u32>()?;
            let max = node
                .attribute("max")
                .context("missing column maximum")?
                .parse::<u32>()?;
            ensure!(
                min > previous && max >= min && max <= 16_384,
                "invalid column spans"
            );
            previous = max;
            if (min..=max).contains(&column) {
                target = Some((node, min, max));
            } else if min > column && insert_before.is_none() {
                insert_before = Some(node);
            }
        }
        let Some((node, min, max)) = target else {
            if let Some(anchor) = insert_before {
                let prefix = qualified_prefix(&xml, anchor)?;
                let markup = format!(
                    r#"<{prefix}col min="{column}" max="{column}" width="{width}" customWidth="1"/>"#
                );
                let start = anchor.range().start;
                return self.set_part_text(&part, &replace_range(&xml, start..start, &markup));
            }
            return self.set_column_width(sheet, column, width);
        };
        let range = node.range();
        let markup = &xml[range.clone()];
        let inner = element_inner(&xml, node)?;
        let mut spans = Vec::with_capacity(3);
        if min < column {
            spans.push((min, column - 1, None));
        }
        spans.push((column, column, Some(width)));
        if column < max {
            spans.push((column + 1, max, None));
        }
        let mut rendered = String::new();
        for (first, last, width) in spans {
            let mut values = attributes([("min", Some(first)), ("max", Some(last))]);
            if let Some(width) = width {
                values.insert("width".to_owned(), width.to_string());
                values.insert("customWidth".to_owned(), "1".to_owned());
            }
            rendered.push_str(&replace_markup(markup, &inner, &values, &BTreeSet::new())?);
        }
        self.set_part_text(&part, &replace_range(&xml, range, &rendered))
    }

    pub(crate) fn set_worker_row_height(
        &mut self,
        sheet: &str,
        row: u32,
        height: f64,
    ) -> Result<()> {
        let _ = self.worker_edit_sheet_xml(&self.sheet(sheet)?.part)?;
        self.set_row_height(sheet, row, height)
    }

    pub(crate) fn set_worker_freeze(
        &mut self,
        sheet: &str,
        first_unfrozen: Option<&str>,
    ) -> Result<()> {
        let cell = first_unfrozen.map(CellCoord::parse).transpose()?;
        let freeze = cell.filter(|cell| cell.row > 1 || cell.col > 1);
        let part = self.sheet(sheet)?.part.clone();
        let xml = self.worker_edit_sheet_xml(&part)?;
        let doc = Document::parse(&xml)?;
        let root = doc.root_element();
        let views = unique_child(root, "sheetViews")?;
        let view = views.and_then(|node| {
            node.children()
                .find(|view| view.has_tag_name((MAIN_NS, "sheetView")))
        });
        let Some(view) = view else {
            let Some(freeze) = freeze else {
                return Ok(());
            };
            let prefix = qualified_prefix(&xml, root)?;
            let inner = freeze_view(&prefix, freeze);
            let markup =
                format!(r#"<{prefix}sheetView workbookViewId="0">{inner}</{prefix}sheetView>"#);
            let updated = upsert_root_child(
                &xml,
                "sheetViews",
                &BTreeMap::new(),
                &BTreeSet::new(),
                &markup,
                sheet_order(),
            )?;
            return self.set_part_text(&part, &updated);
        };
        if freeze.is_none() && unique_child(view, "pane")?.is_none() {
            return Ok(());
        }
        let prefix = qualified_prefix(&xml, view)?;
        let mut inner = match freeze {
            Some(freeze) => freeze_view(&prefix, freeze),
            None => format!(r#"<{prefix}selection activeCell="A1" sqref="A1"/>"#),
        };
        for child in view.children().filter(Node::is_element) {
            if !matches!(child.tag_name().name(), "pane" | "selection") {
                inner.push_str(&xml[child.range()]);
            }
        }
        let updated = replace_node(&xml, view, &inner, &BTreeMap::new(), &BTreeSet::new())?;
        self.set_part_text(&part, &updated)
    }

    fn worker_edit_sheet_xml(&self, part: &str) -> Result<String> {
        let xml = part_text(&self.parts, part)?;
        let doc = Document::parse(&xml)?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "worksheet")),
            "unsupported worksheet part"
        );
        ensure!(
            unique_child(root, "sheetProtection")?.is_none(),
            "changes to a protected worksheet are unsupported"
        );
        Ok(xml)
    }
}

fn freeze_view(prefix: &str, cell: CellCoord) -> String {
    let (horizontal, vertical) = (cell.col - 1, cell.row - 1);
    let (active, selections): (&str, &[&str]) = match (horizontal != 0, vertical != 0) {
        (true, true) => ("bottomRight", &["topRight", "bottomLeft", "bottomRight"]),
        (true, false) => ("topRight", &["topRight"]),
        _ => ("bottomLeft", &["bottomLeft"]),
    };
    let mut axes = String::new();
    if horizontal != 0 {
        axes.push_str(&format!(r#" xSplit="{horizontal}""#));
    }
    if vertical != 0 {
        axes.push_str(&format!(r#" ySplit="{vertical}""#));
    }
    let reference = cell.reference();
    let mut xml = format!(
        r#"<{prefix}pane{axes} topLeftCell="{reference}" activePane="{active}" state="frozen"/>"#
    );
    for pane in selections {
        xml.push_str(&format!(
            r#"<{prefix}selection pane="{pane}" activeCell="A1" sqref="A1"/>"#
        ));
    }
    xml
}

fn attributes<const N: usize, T: ToString>(
    fields: [(&str, Option<T>); N],
) -> BTreeMap<String, String> {
    fields
        .into_iter()
        .filter_map(|(key, value)| Some((key.to_owned(), value?.to_string())))
        .collect()
}

fn unique_child<'a, 'input>(
    parent: Node<'a, 'input>,
    name: &str,
) -> Result<Option<Node<'a, 'input>>> {
    let mut children = parent
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, name)));
    let result = children.next();
    ensure!(children.next().is_none(), "duplicate {name} element");
    Ok(result)
}

fn set_center_footer(xml: &str, footer: &str) -> Result<String> {
    let doc = Document::parse(xml)?;
    let block = unique_child(doc.root_element(), "headerFooter")?;
    let old = block
        .map(|node| unique_child(node, "oddFooter"))
        .transpose()?
        .flatten();
    let previous = old.and_then(|node| node.text()).unwrap_or_default();
    let parts = footer_sections(previous)?;
    let center_tail = match parts.iter().find(|(section, _)| *section == "&C") {
        Some((_, text)) => footer_format_prefix(text)?,
        None => "",
    };
    let new_center = format!(
        "&C{center_tail}{}",
        footer.strip_prefix("&C").unwrap_or(footer)
    );
    let mut updated = String::new();
    for section in ["&L", "&C", "&R"] {
        if section == "&C" {
            updated.push_str(&new_center);
        } else if let Some((_, text)) = parts.iter().find(|(key, _)| *key == section) {
            updated.push_str(section);
            updated.push_str(text);
        }
    }
    let xml = if block.is_none() {
        upsert_root_child(
            xml,
            "headerFooter",
            &BTreeMap::new(),
            &BTreeSet::new(),
            "",
            sheet_order(),
        )?
    } else {
        xml.to_owned()
    };
    upsert_nested_text_child(&xml, "headerFooter", "oddFooter", &updated)
}

fn footer_sections(value: &str) -> Result<Vec<(&str, &str)>> {
    if value.is_empty() {
        return Ok(Vec::new());
    }
    let mut marks = Vec::new();
    let mut remaining = value;
    while let Some(offset) = remaining.find('&') {
        let token = &remaining[offset..];
        let position = value.len() - token.len();
        if token.starts_with("&\"") {
            let end = token[2..].find('"').context("unclosed footer font")?;
            remaining = &token[3 + end..];
            continue;
        }
        let code = token.as_bytes().get(1).copied();
        if matches!(code, Some(b'L' | b'C' | b'R')) {
            marks.push(position);
        }
        remaining = &token[if code == Some(b'&') { 2 } else { 1 }..];
    }
    ensure!(
        marks.first() == Some(&0),
        "unsupported footer section layout"
    );
    let mut seen = BTreeSet::new();
    let mut sections = Vec::new();
    for (position, &start) in marks.iter().enumerate() {
        let end = marks.get(position + 1).copied().unwrap_or(value.len());
        let key = &value[start..start + 2];
        ensure!(seen.insert(key), "duplicate footer section");
        sections.push((key, &value[start + 2..end]));
    }
    Ok(sections)
}

fn footer_format_prefix(value: &str) -> Result<&str> {
    let mut remaining = value;
    loop {
        if let Some(font) = remaining.strip_prefix("&\"") {
            let end = font.find('"').context("unclosed footer font")?;
            remaining = &font[end + 1..];
        } else if let Some(hex) = remaining.strip_prefix("&K") {
            let color = hex.get(..6).context("invalid footer color")?;
            ensure!(
                color.bytes().all(|byte| byte.is_ascii_hexdigit()),
                "unsupported footer color"
            );
            remaining = &hex[6..];
        } else if let Some(size) = remaining.strip_prefix('&') {
            let digits = size.bytes().take_while(u8::is_ascii_digit).count();
            if digits == 0 {
                break;
            }
            remaining = &size[digits..];
        } else {
            break;
        }
    }
    Ok(&value[..value.len() - remaining.len()])
}
