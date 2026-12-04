use std::{
    borrow::Cow,
    collections::{BTreeMap, BTreeSet},
    ops::Range,
};

use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};

use super::{
    apply_xml_edits, escape_text, part_text, replace_markup, resolve_part_target, start_tag_end,
    update_start_tag, Part, XlsxEditor, MAIN_NS,
};

const PACKAGE_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const EXTENDED_PROPS_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const PROPERTY_TYPES_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
const CALC_FEATURES_NS: &str =
    "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures";

type RenameMap<'a> = BTreeMap<String, &'a str>;
type LocalNames = BTreeMap<String, BTreeSet<String>>;
type XmlEdits = Vec<(Range<usize>, String)>;

pub(crate) struct XlsxRenameSheet {
    pub(crate) sheet: String,
    pub(crate) new_name: String,
}

impl XlsxEditor {
    pub(crate) fn apply_rename_batch(&mut self, edits: &[XlsxRenameSheet]) -> Result<()> {
        ensure!(!edits.is_empty(), "nonempty worksheet rename plan required");
        let original: Vec<_> = self.sheets.iter().map(|s| s.name.as_str()).collect();
        let final_titles = final_titles(&original, edits)?;
        let renames: RenameMap<'_> = original
            .iter()
            .zip(&final_titles)
            .filter(|(old, new)| old != new)
            .map(|(old, new)| (old.to_lowercase(), *new))
            .collect();
        if renames.is_empty() {
            return Ok(());
        }

        let properties = rename_package_parts(&self.parts)?;
        let workbook = part_text(&self.parts, &self.workbook_part)?;
        let (changed, local_names) =
            rename_workbook(&workbook, &original, &final_titles, &renames)?;
        let mut staged = vec![(self.workbook_part.clone(), changed)];
        for sheet in &self.sheets {
            let xml = part_text(&self.parts, &sheet.part)?;
            let changed = rename_worksheet(&xml, &renames).with_context(|| {
                format!("check rename references on worksheet {:?}", sheet.name)
            })?;
            if changed != xml {
                staged.push((sheet.part.clone(), changed));
            }
        }
        if let Some(part) = properties {
            let xml = part_text(&self.parts, &part)?;
            let changed =
                rename_extended_titles(&xml, &original, &final_titles, &renames, &local_names)?;
            if changed != xml {
                staged.push((part, changed));
            }
        }
        let chain = self.prepare_calculation_chain_removal(&mut staged)?;
        let final_titles: Vec<_> = final_titles.into_iter().map(str::to_owned).collect();
        let targets = staged
            .into_iter()
            .map(|(name, xml)| {
                let index = self
                    .parts
                    .iter()
                    .position(|part| part.name == name)
                    .context("worksheet rename target part is missing")?;
                Ok((index, xml.into_bytes()))
            })
            .collect::<Result<Vec<_>>>()?;
        for (index, bytes) in targets {
            self.parts[index].bytes = bytes;
        }
        if let Some(chain) = chain {
            self.parts.retain(|part| part.name != chain);
        }
        for (sheet, name) in self.sheets.iter_mut().zip(final_titles) {
            sheet.name = name;
        }
        Ok(())
    }
}

fn final_titles<'a>(original: &[&'a str], edits: &'a [XlsxRenameSheet]) -> Result<Vec<&'a str>> {
    let mut titles = original.to_vec();
    let mut occupied = BTreeMap::new();
    for (index, title) in titles.iter().enumerate() {
        ensure!(
            occupied.insert(title.to_lowercase(), index).is_none(),
            "workbook contains case-insensitive duplicate worksheet titles"
        );
    }
    for edit in edits {
        let old = edit.sheet.to_lowercase();
        let current = occupied
            .get(&old)
            .copied()
            .filter(|&index| titles[index] == edit.sheet)
            .with_context(|| format!("worksheet title {:?} does not exist", edit.sheet))?;
        let name = edit.new_name.as_str();
        ensure!(
            !name.trim().is_empty()
                && name.chars().count() <= 31
                && !name.starts_with('\'')
                && !name.ends_with('\'')
                && !name.chars().any(|ch| ch.is_control()
                    || matches!(
                        ch,
                        ':' | '\\' | '/' | '?' | '*' | '[' | ']' | '\u{fffe}' | '\u{ffff}'
                    )),
            "invalid replacement worksheet title {name:?}"
        );
        let next = name.to_lowercase();
        ensure!(
            occupied.get(&next).is_none_or(|&index| index == current),
            "replacement worksheet title {name:?} collides with an existing title"
        );
        occupied.remove(&old);
        occupied.insert(next, current);
        titles[current] = name;
    }
    Ok(titles)
}

fn rename_package_parts(parts: &[Part]) -> Result<Option<String>> {
    let mut properties = None;
    for part in parts {
        ensure!(
            !part
                .name
                .split('/')
                .next()
                .is_some_and(|name| name.eq_ignore_ascii_case("_xmlsignatures")),
            "worksheet rename of a signed package is unsupported"
        );
        if !part.name.ends_with(".rels") {
            continue;
        }
        let xml = std::str::from_utf8(&part.bytes).context("non-UTF-8 package relationships")?;
        let document = Document::parse(xml).context("inspect package relationship types")?;
        let root = document.root_element();
        ensure!(
            root.has_tag_name((PACKAGE_REL_NS, "Relationships")),
            "unexpected package relationship root"
        );
        for relationship in root.children().filter(Node::is_element) {
            ensure!(
                relationship.has_tag_name((PACKAGE_REL_NS, "Relationship")),
                "unexpected package relationship element"
            );
            let kind = relationship
                .attribute("Type")
                .and_then(|value| value.rsplit('/').next())
                .context("package relationship type is missing")?;
            let target = relationship
                .attribute("Target")
                .context("package relationship target is missing")?;
            let target_mode = relationship.attribute("TargetMode");
            ensure!(
                kind == "hyperlink" || matches!(target_mode, None | Some("Internal")),
                "worksheet rename cannot verify a non-hyperlink external part"
            );
            match kind {
                "officeDocument" | "core-properties" | "custom-properties" | "worksheet"
                | "styles" | "sharedStrings" | "theme" | "calcChain" | "comments"
                | "printerSettings" | "thumbnail" => {}
                "extended-properties" if part.name == "_rels/.rels" => {
                    ensure!(properties.is_none(), "multiple extended properties parts");
                    properties = Some(resolve_part_target("", target)?);
                }
                "vmlDrawing" => check_comment_vml(parts, &part.name, target)?,
                "hyperlink" if target_mode == Some("External") && !target.starts_with('#') => {}
                _ => bail!(
                    "worksheet rename cannot verify relationship {kind:?} in {:?}",
                    part.name
                ),
            }
        }
    }
    Ok(properties)
}

fn check_comment_vml(parts: &[Part], rels: &str, target: &str) -> Result<()> {
    const VML_NS: &str = "urn:schemas-microsoft-com:vml";
    const EXCEL_VML_NS: &str = "urn:schemas-microsoft-com:office:excel";
    let (directory, filename) = rels
        .rsplit_once("/_rels/")
        .context("unexpected VML relationship location")?;
    let owner = filename
        .strip_suffix(".rels")
        .context("unexpected VML relationship name")?;
    let vml_path = resolve_part_target(&format!("{directory}/{owner}"), target)?;
    let xml = part_text(parts, &vml_path)?;
    let doc = Document::parse(&xml).context("inspect VML comment shapes")?;
    let mut shapes = 0;
    for node in doc.descendants().filter(|node| node.is_element()) {
        if node.tag_name().namespace() == Some(VML_NS) {
            ensure!(
                matches!(
                    node.tag_name().name(),
                    "shape" | "shapetype" | "stroke" | "path" | "fill" | "shadow" | "textbox"
                ),
                "worksheet rename cannot verify VML objects of type {}",
                node.tag_name().name()
            );
        }
        if node.has_tag_name((EXCEL_VML_NS, "ClientData")) {
            ensure!(
                node.attribute("ObjectType") == Some("Note"),
                "worksheet rename cannot verify non-comment VML objects"
            );
        }
        if node.has_tag_name((VML_NS, "shape")) {
            ensure!(
                node.children()
                    .any(|child| child.has_tag_name((EXCEL_VML_NS, "ClientData"))
                        && child.attribute("ObjectType") == Some("Note")),
                "worksheet rename cannot verify non-comment VML shapes"
            );
            shapes += 1;
        }
        ensure!(
            !node.attributes().any(|attribute| matches!(
                attribute.name().to_ascii_lowercase().as_str(),
                "href" | "onaction"
            )),
            "worksheet rename cannot verify linked VML objects"
        );
    }
    ensure!(
        shapes != 0,
        "worksheet rename cannot verify VML without comment shapes"
    );
    Ok(())
}

fn rename_workbook(
    xml: &str,
    original: &[&str],
    final_titles: &[&str],
    renames: &RenameMap<'_>,
) -> Result<(String, LocalNames)> {
    let doc = Document::parse(xml).context("parse workbook before worksheet rename")?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((MAIN_NS, "workbook")),
        "unexpected workbook root"
    );
    let sheets = root
        .children()
        .find(|n| n.has_tag_name((MAIN_NS, "sheets")))
        .context("workbook sheets are missing")?;
    let mut changes = Vec::new();
    let mut local_names = LocalNames::new();
    let sheet_nodes: Vec<_> = sheets.children().filter(Node::is_element).collect();
    ensure!(
        sheet_nodes.len() == original.len(),
        "inconsistent workbook sheet list"
    );
    for ((sheet, old), new) in sheet_nodes.into_iter().zip(original).zip(final_titles) {
        ensure!(
            sheet.has_tag_name((MAIN_NS, "sheet")) && sheet.attribute("name") == Some(*old),
            "inconsistent worksheet title or order"
        );
        if old != new {
            let start = sheet.range().start;
            let end = start_tag_end(xml, start)?;
            let changed = update_start_tag(
                &xml[start..end],
                &BTreeMap::from([("name".to_owned(), (*new).to_owned())]),
                &BTreeSet::new(),
            )?;
            changes.push((start..end, changed));
        }
    }
    for node in root.children().filter(Node::is_element) {
        match node.tag_name().name() {
            "definedNames" => {
                for name in node.children().filter(Node::is_element) {
                    ensure!(
                        name.has_tag_name((MAIN_NS, "definedName")),
                        "unknown defined name markup"
                    );
                    if let Some(index) = name.attribute("localSheetId") {
                        let sheet = index
                            .parse::<usize>()
                            .ok()
                            .and_then(|i| original.get(i))
                            .context("defined name refers to an invalid local worksheet")?;
                        let label = name
                            .attribute("name")
                            .context("local defined name is missing its name")?
                            .to_lowercase();
                        let labels = local_names.entry(sheet.to_lowercase()).or_default();
                        if let Some(alias) = label.strip_prefix("_xlnm.") {
                            labels.insert(alias.to_owned());
                        }
                        labels.insert(label);
                    }
                    ensure!(
                        !name
                            .attributes()
                            .any(|attr| matches!(attr.name(), "xlm" | "vbProcedure")
                                && matches!(attr.value(), "1" | "true")),
                        "worksheet rename cannot verify macro defined names"
                    );
                    rewrite_formula(xml, name, renames, &mut changes).with_context(|| {
                        format!("check defined name {:?}", name.attribute("name"))
                    })?;
                }
            }
            "workbookProtection" => ensure!(
                !matches!(node.attribute("lockStructure"), Some("1" | "true")),
                "worksheet rename of a structure-protected workbook is unsupported"
            ),
            "externalReferences" | "pivotCaches" | "webPublishObjects" | "AlternateContent" => {
                bail!(
                    "worksheet rename cannot verify workbook {}",
                    node.tag_name().name()
                );
            }
            "extLst" => ensure!(
                node.descendants().filter(Node::is_element).all(|ext| {
                    ext.has_tag_name((MAIN_NS, "extLst"))
                        || ext.has_tag_name((MAIN_NS, "ext"))
                            && ext.attribute("uri")
                                == Some("{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}")
                        || ext.has_tag_name((CALC_FEATURES_NS, "calcFeatures"))
                        || ext.has_tag_name((CALC_FEATURES_NS, "feature"))
                }),
                "worksheet rename cannot verify workbook extensions"
            ),
            _ => {}
        }
    }
    Ok((apply_xml_edits(xml, changes), local_names))
}

fn rename_worksheet(xml: &str, renames: &RenameMap<'_>) -> Result<String> {
    let doc = Document::parse(xml).context("parse worksheet before rename")?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((MAIN_NS, "worksheet")),
        "unsupported worksheet type"
    );
    let mut changes = Vec::new();
    for node in root.descendants().filter(Node::is_element) {
        if node.has_tag_name((MAIN_NS, "f")) {
            ensure!(
                node.parent()
                    .is_some_and(|cell| cell.has_tag_name((MAIN_NS, "c")))
                    && matches!(
                        node.attribute("t"),
                        None | Some("normal" | "array" | "shared")
                    ),
                "worksheet rename cannot verify this formula record"
            );
            rewrite_formula(xml, node, renames, &mut changes).with_context(|| {
                format!(
                    "check cell {}",
                    node.parent()
                        .and_then(|cell| cell.attribute("r"))
                        .unwrap_or("?")
                )
            })?;
        } else if matches!(
            node.tag_name().name(),
            "conditionalFormatting"
                | "dataValidations"
                | "oleObjects"
                | "controls"
                | "extLst"
                | "customSheetViews"
                | "legacyDrawingHF"
                | "tableParts"
                | "AlternateContent"
        ) {
            bail!(
                "worksheet rename cannot verify worksheet {}",
                node.tag_name().name()
            );
        } else if node.has_tag_name((MAIN_NS, "hyperlink")) {
            ensure!(
                node.attribute("location").is_none_or(str::is_empty),
                "worksheet rename cannot verify hyperlink locations"
            );
        }
    }
    Ok(apply_xml_edits(xml, changes))
}

fn rename_extended_titles(
    xml: &str,
    original: &[&str],
    final_titles: &[&str],
    renames: &RenameMap<'_>,
    local_names: &LocalNames,
) -> Result<String> {
    let doc = Document::parse(xml).context("parse workbook extended properties")?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((EXTENDED_PROPS_NS, "Properties")),
        "unexpected extended properties root"
    );
    let Some(parts) = root
        .children()
        .find(|n| n.has_tag_name((EXTENDED_PROPS_NS, "TitlesOfParts")))
    else {
        return Ok(xml.to_owned());
    };
    let vector = parts
        .children()
        .find(|n| n.has_tag_name((PROPERTY_TYPES_NS, "vector")))
        .context("extended properties part title vector is missing")?;
    let titles: Vec<_> = vector.children().filter(Node::is_element).collect();
    let mut found = titles
        .windows(original.len())
        .enumerate()
        .filter(|(_, group)| {
            group.iter().zip(original).all(|(node, title)| {
                matches!(node.tag_name().name(), "lpstr" | "lpwstr")
                    && node.tag_name().namespace() == Some(PROPERTY_TYPES_NS)
                    && node.text() == Some(title)
            })
        });
    let sheet_titles = if let Some((start, _)) = found.next() {
        ensure!(
            found.next().is_none(),
            "ambiguous worksheet titles in extended properties"
        );
        start..start + original.len()
    } else {
        ensure!(
            !titles.iter().any(|node| node
                .text()
                .is_some_and(|text| renames.contains_key(&text.to_lowercase()))),
            "could not locate worksheet titles in extended properties"
        );
        0..0
    };
    let mut changes = Vec::new();
    for (index, node) in titles.into_iter().enumerate() {
        if sheet_titles.contains(&index) {
            let offset = index - sheet_titles.start;
            if original[offset] != final_titles[offset] {
                replace_node_text(xml, node, final_titles[offset], &mut changes)?;
            }
        } else if let Some(value) = node.text() {
            // A title outside the worksheet list is metadata, not a formula.
            // Only rewrite a qualified entry proven by the workbook's local names.
            if let Some((sheet, end)) = read_name(value).ok().flatten() {
                if let Some(label) = value[end..].strip_prefix('!') {
                    let sheet = sheet.to_lowercase();
                    if let Some(new) = renames.get(&sheet).filter(|_| {
                        local_names
                            .get(&sheet)
                            .is_some_and(|names| names.contains(&label.to_lowercase()))
                    }) {
                        let changed = format!("{}!{label}", render_title(new));
                        replace_node_text(xml, node, &changed, &mut changes)?;
                    }
                }
            }
        }
    }
    Ok(apply_xml_edits(xml, changes))
}

fn rewrite_formula(
    xml: &str,
    node: Node<'_, '_>,
    renames: &RenameMap<'_>,
    changes: &mut XmlEdits,
) -> Result<()> {
    ensure!(
        node.children().all(|child| child.is_text()),
        "unexpected formula child markup"
    );
    if let Some(formula) = node.text() {
        let changed = rename_formula(formula, renames)?;
        if changed != formula {
            replace_node_text(xml, node, &changed, changes)?;
        }
    }
    Ok(())
}

fn replace_node_text(
    xml: &str,
    node: Node<'_, '_>,
    text: &str,
    changes: &mut XmlEdits,
) -> Result<()> {
    let range = node.range();
    let inner = escape_text(text).replace('\r', "&#xD;");
    let changed = replace_markup(
        &xml[range.clone()],
        &inner,
        &BTreeMap::new(),
        &BTreeSet::new(),
    )?;
    changes.push((range, changed));
    Ok(())
}

fn rename_formula(formula: &str, renames: &RenameMap<'_>) -> Result<String> {
    let mut output = String::with_capacity(formula.len());
    let mut cursor = 0;
    let mut copied = 0;
    let mut qualified_endpoint = None;
    while cursor < formula.len() {
        let rest = &formula[cursor..];
        let ch = rest.chars().next().context("empty formula token")?;
        match ch {
            '"' => cursor += string_literal_len(rest)?,
            '[' => {
                cursor += bracketed_len(rest)?;
                // An external workbook prefix belongs to the following sheet qualifier.
                if let Some((name, end)) = read_name(&formula[cursor..])? {
                    if formula.as_bytes().get(cursor + end) == Some(&b'!') {
                        ensure!(
                            !name.contains(':'),
                            "unsupported 3-D external sheet reference"
                        );
                        cursor += end + 1;
                    }
                }
            }
            '!' => bail!("worksheet rename cannot verify a formula qualifier"),
            '#' => cursor += error_token_len(rest),
            _ => {
                let Some((name, end)) = read_name(rest)? else {
                    cursor += ch.len_utf8();
                    continue;
                };
                let after = &rest[end..];
                if let Some(next) = after.trim_start().strip_prefix(':') {
                    let next = next.trim_start();
                    if let Some((right_sheet, last)) = read_name(next)? {
                        if next[last..].starts_with('!') {
                            // The second endpoint can repeat the same worksheet qualifier.
                            // A standalone Sheet1:Sheet2! prefix is a different reference.
                            ensure!(
                                qualified_endpoint.as_ref().is_some_and(
                                    |(start, sheet): &(usize, String)| {
                                        sheet == &right_sheet.to_lowercase()
                                            && is_a1_endpoint(&formula[*start..cursor + end])
                                    }
                                ),
                                "unsupported 3-D or mixed-sheet worksheet reference"
                            );
                        }
                    }
                }
                if after.starts_with('!') {
                    if !name.starts_with('[') {
                        ensure!(!name.contains(':'), "unsupported 3-D worksheet reference");
                        if let Some(new) = renames.get(&name.to_lowercase()) {
                            output.push_str(&formula[copied..cursor]);
                            output.push_str(&render_title(new));
                            output.push('!');
                            copied = cursor + end + 1;
                        }
                    }
                    cursor += end + 1;
                    qualified_endpoint = Some((cursor, name.to_lowercase()));
                } else {
                    if after.trim_start().starts_with('(') && ch != '\'' {
                        check_function(&name)?;
                    }
                    cursor += end;
                }
            }
        }
    }
    output.push_str(&formula[copied..]);
    Ok(output)
}

fn is_a1_endpoint(s: &str) -> bool {
    let plain = s.replace('$', "");
    let column = plain.bytes().take_while(u8::is_ascii_alphabetic).count();
    let row = &plain.as_bytes()[column..];
    !plain.is_empty() && column <= 3 && row.len() <= 7 && row.iter().all(u8::is_ascii_digit)
}

fn read_name(text: &str) -> Result<Option<(Cow<'_, str>, usize)>> {
    if let Some(mut tail) = text.strip_prefix('\'') {
        let mut name = String::new();
        while let Some(end) = tail.find('\'') {
            name.push_str(&tail[..end]);
            tail = &tail[end + 1..];
            if let Some(rest) = tail.strip_prefix('\'') {
                name.push('\'');
                tail = rest;
            } else {
                return Ok(Some((Cow::Owned(name), text.len() - tail.len())));
            }
        }
        bail!("unterminated quoted worksheet title");
    }
    let end = text
        .char_indices()
        .find_map(|(index, ch)| (!name_char(ch)).then_some(index))
        .unwrap_or(text.len());
    Ok((end != 0).then(|| (Cow::Borrowed(&text[..end]), end)))
}

fn name_char(ch: char) -> bool {
    ch.is_alphanumeric()
        || matches!(ch, '_' | '.')
        || (!ch.is_ascii() && !ch.is_whitespace() && !ch.is_control())
}

fn render_title(title: &str) -> String {
    if title
        .chars()
        .next()
        .is_some_and(|ch| ch.is_alphabetic() || ch == '_')
        && title
            .chars()
            .all(|ch| ch.is_alphanumeric() || matches!(ch, '_' | '.'))
    {
        title.to_owned()
    } else {
        format!("'{}'", title.replace('\'', "''"))
    }
}

fn string_literal_len(text: &str) -> Result<usize> {
    let mut tail = &text[1..];
    while let Some(end) = tail.find('"') {
        tail = &tail[end + 1..];
        if let Some(rest) = tail.strip_prefix('"') {
            tail = rest;
        } else {
            return Ok(text.len() - tail.len());
        }
    }
    bail!("unterminated Excel string literal")
}

fn bracketed_len(text: &str) -> Result<usize> {
    let mut level = 0;
    let mut chars = text.char_indices();
    while let Some((index, ch)) = chars.next() {
        match ch {
            '\'' => {
                chars.next();
            }
            '[' => level += 1,
            ']' => {
                level -= 1;
                if level == 0 {
                    return Ok(index + 1);
                }
            }
            _ => {}
        }
    }
    bail!("unterminated external or structured formula token")
}

fn error_token_len(text: &str) -> usize {
    [
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#GETTING_DATA",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#UNKNOWN!",
        "#CONNECT!",
        "#BUSY!",
        "#PYTHON!",
    ]
    .iter()
    .find(|error| {
        text.get(..error.len())
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case(error))
    })
    .map_or(1, |error| error.len())
}

fn check_function(name: &str) -> Result<()> {
    let upper = name.to_ascii_uppercase();
    let function = upper
        .trim_start_matches("_XLFN.")
        .trim_start_matches("_XLWS.");
    ensure!(
        !matches!(
            function,
            "INDIRECT"
                | "SHEET"
                | "SHEETS"
                | "CELL"
                | "FORMULATEXT"
                | "HYPERLINK"
                | "EVALUATE"
                | "GET.CELL"
                | "GET.WORKBOOK"
        ),
        "worksheet rename cannot verify sheet-sensitive formula function {name}"
    );
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rename_references_once_without_changing_formula_data() -> Result<()> {
        let renames = BTreeMap::from([
            ("a".to_owned(), "New A's"),
            ("b".to_owned(), "A"),
            ("旧表".to_owned(), "新表"),
        ]);
        let formula =
            r#"b!$A$9+'A'!Scoped+旧表!A1+"a!A1""a!B1"+[Book]A!X1+Table1[[#Headers],[a!A1]]"#;
        assert_eq!(
            rename_formula(formula, &renames)?,
            r#"A!$A$9+'New A''s'!Scoped+新表!A1+"a!A1""a!B1"+[Book]A!X1+Table1[[#Headers],[a!A1]]"#
        );
        assert_eq!(
            rename_formula("'A'!#REF!+SUM(A1:B12)", &renames)?,
            "'New A''s'!#REF!+SUM(A1:B12)"
        );
        assert_eq!(
            rename_formula("SUM('A'!$A$1:A!$A$2)+SUM(A!$A:A!$B)", &renames)?,
            "SUM('New A''s'!$A$1:'New A''s'!$A$2)+SUM('New A''s'!$A:'New A''s'!$B)"
        );
        Ok(())
    }

    #[test]
    fn unsafe_sheet_resolution_is_refused() {
        let renames = BTreeMap::from([("a".to_owned(), "New")]);
        for formula in [
            "SUM(A:B!C1)",
            "SUM('A':'B'!C1)",
            "SUM('A:B'!C1)",
            "IF(1,_xlfn.INDIRECT(\"A!B2\"),0)",
            "CELL(\"filename\",A1)",
        ] {
            assert!(rename_formula(formula, &renames).is_err(), "{formula}");
        }
    }

    #[test]
    fn final_titles_follow_sheet_identity() -> Result<()> {
        let operations = [
            XlsxRenameSheet {
                sheet: "A".into(),
                new_name: "Temp".into(),
            },
            XlsxRenameSheet {
                sheet: "B".into(),
                new_name: "A".into(),
            },
            XlsxRenameSheet {
                sheet: "Temp".into(),
                new_name: "B".into(),
            },
            XlsxRenameSheet {
                sheet: "Data".into(),
                new_name: "DATA".into(),
            },
        ];
        assert_eq!(
            final_titles(&["A", "B", "Data"], &operations)?,
            ["B", "A", "DATA"]
        );
        assert!(final_titles(&["A", "B", "Temp"], &operations).is_err());
        Ok(())
    }
}
