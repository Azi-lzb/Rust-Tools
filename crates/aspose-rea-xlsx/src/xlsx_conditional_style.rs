use crate::{
    element_inner, normalize_argb, part_text, replace_markup, replace_range, start_tag_end,
    update_start_tag,
    xlsx_differential_styles::{qualified_prefix, Formats},
    FillPatch, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

impl XlsxEditor {
    /// Assigns a solid foreground fill to a classic rule selected by priority.
    /// Other rules sharing its previous differential style retain that style.
    pub fn set_conditional_solid_fill(
        &mut self,
        sheet_name: &str,
        priority: u32,
        patch: &FillPatch,
    ) -> Result<()> {
        ensure!(priority > 0, "conditional rule priority must be positive");
        let argb = normalize_argb(&patch.foreground_argb)?;
        let styles_part = self
            .styles_part
            .clone()
            .context("workbook has no styles part")?;
        let sheet_part = self.sheet(sheet_name)?.part.clone();
        let sheet_xml = part_text(&self.parts, &sheet_part)?;
        let sheet = Document::parse(&sheet_xml).context("parse conditional worksheet")?;
        let mut rules = sheet
            .root_element()
            .children()
            .filter(|group| group.has_tag_name((MAIN_NS, "conditionalFormatting")))
            .flat_map(|group| group.children())
            .filter(|rule| {
                rule.has_tag_name((MAIN_NS, "cfRule"))
                    && rule.attribute("priority").and_then(|p| p.parse().ok()) == Some(priority)
            });
        let rule = rules
            .next()
            .context("conditional rule priority is missing")?;
        ensure!(
            rules.next().is_none(),
            "conditional rule priority is ambiguous"
        );
        ensure!(
            matches!(rule.attribute("type"), Some("cellIs" | "expression")),
            "conditional solid fill requires a classic comparison or expression"
        );
        let current_style: Option<usize> = rule
            .attribute("dxfId")
            .map(str::parse)
            .transpose()
            .context("invalid conditional rule style ID")?;
        let styles = part_text(&self.parts, &styles_part)?;
        let mut formats = Formats::new(&styles)?;
        let replacement = if let Some(id) = current_style {
            let old = formats
                .existing()
                .nth(id)
                .context("conditional rule style ID is out of range")?;
            let prefix = qualified_prefix(&styles, old)?;
            replace_fill(&styles, old, &solid_fill(&prefix, &argb))?
        } else {
            let prefix = formats.entry_prefix(&styles)?;
            format!("<{prefix}dxf>{}</{prefix}dxf>", solid_fill(&prefix, &argb))
        };
        let existing = formats
            .existing()
            .position(|node| styles[node.range()] == replacement);
        let (new_id, changed_styles) = match existing {
            Some(id) => (id, None),
            None => (formats.id(&replacement), Some(formats.finish(&styles)?)),
        };
        if current_style == Some(new_id) {
            return Ok(());
        }
        let at = rule.range().start;
        let end = start_tag_end(&sheet_xml, at)?;
        let update = BTreeMap::from([("dxfId".to_owned(), new_id.to_string())]);
        let new_tag = update_start_tag(&sheet_xml[at..end], &update, &BTreeSet::new())?;
        let updated_sheet = replace_range(&sheet_xml, at..end, &new_tag);
        if let Some(updated_styles) = changed_styles {
            Document::parse(&updated_styles).context("validate conditional style table")?;
            self.set_part_text(&styles_part, &updated_styles)?;
        }
        self.set_part_text(&sheet_part, &updated_sheet)
    }
}

fn solid_fill(prefix: &str, argb: &str) -> String {
    format!("<{prefix}fill><{prefix}patternFill patternType=\"solid\"><{prefix}fgColor rgb=\"{argb}\"/></{prefix}patternFill></{prefix}fill>")
}

fn replace_fill(styles: &str, dxf: Node<'_, '_>, fill: &str) -> Result<String> {
    let raw = &styles[dxf.range()];
    let inner_at = dxf.range().start + start_tag_end(raw, 0)?;
    let mut old_fill = dxf
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "fill")));
    let found = old_fill.next();
    ensure!(
        old_fill.next().is_none(),
        "duplicate differential fill elements"
    );
    let inner = element_inner(styles, dxf)?;
    let range = if let Some(old) = found {
        old.range().start - inner_at..old.range().end - inner_at
    } else {
        let at = dxf
            .children()
            .find(|node| node.is_element() && !matches!(node.tag_name().name(), "font" | "numFmt"))
            .map_or(inner.len(), |node| node.range().start - inner_at);
        at..at
    };
    let updated = replace_range(&inner, range, fill);
    replace_markup(raw, &updated, &BTreeMap::new(), &BTreeSet::new())
}
