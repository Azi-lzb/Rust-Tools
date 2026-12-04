use std::{
    collections::{BTreeMap, BTreeSet},
    ops::Range,
};

use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};

use super::{
    apply_xml_edits, closing_tag_start, element_prefix, escape_attr, escape_text, formula_refs,
    part_text, relationships_part_path, remove_content_type_override, replace_markup,
    resolve_part_target, start_tag_end, update_start_tag, CompressionMethod, Part, SheetInfo,
    XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};

const REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const SHEET_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const SHEET_CONTENT: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const CONTENTS: &str = "[Content_Types].xml";
const APP_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const VT_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

type XmlEdits = Vec<(Range<usize>, String)>;

#[derive(Clone, Copy)]
enum SheetChange<'a> {
    Create { index: usize, name: &'a str },
    Delete { index: usize, name: &'a str },
}

impl<'a> SheetChange<'a> {
    fn index(self) -> usize {
        match self {
            Self::Create { index, .. } | Self::Delete { index, .. } => index,
        }
    }

    fn name(self) -> &'a str {
        match self {
            Self::Create { name, .. } | Self::Delete { name, .. } => name,
        }
    }

    fn other_index(self, index: usize) -> Option<usize> {
        match self {
            Self::Create { index: at, .. } => Some(index + usize::from(index >= at)),
            Self::Delete { index: at, .. } if index == at => None,
            Self::Delete { index: at, .. } => Some(index - usize::from(index > at)),
        }
    }
}

impl XlsxEditor {
    pub(crate) fn create_worker_sheet(&mut self, name: &str, index: Option<usize>) -> Result<()> {
        let index = index.unwrap_or(self.sheets.len());
        check_sheet_title(name)?;
        ensure!(
            index <= self.sheets.len(),
            "worksheet insertion index is outside the workbook"
        );
        ensure!(
            !self
                .sheets
                .iter()
                .any(|sheet| sheet.name.to_lowercase() == name.to_lowercase()),
            "worksheet {name:?} already exists"
        );
        self.change_worker_sheets(SheetChange::Create { index, name })
    }

    pub(crate) fn delete_worker_sheet(&mut self, name: &str) -> Result<()> {
        let index = self
            .sheets
            .iter()
            .position(|sheet| sheet.name == name)
            .with_context(|| format!("worksheet {name:?} does not exist"))?;
        ensure!(
            self.sheets.len() > 1,
            "cannot delete the workbook's last worksheet"
        );
        self.change_worker_sheets(SheetChange::Delete { index, name })
    }

    fn change_worker_sheets(&mut self, change: SheetChange<'_>) -> Result<()> {
        let workbook = part_text(&self.parts, &self.workbook_part)?;
        let original =
            Document::parse(&workbook).context("parse workbook before sheet list change")?;
        let root = original.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "workbook")),
            "expected a worksheet workbook"
        );
        let list = child(root, MAIN_NS, "sheets").context("workbook sheet list is missing")?;
        let sheet_nodes = list.children().filter(Node::is_element).collect::<Vec<_>>();
        ensure!(
            sheet_nodes.len() == self.sheets.len(),
            "inconsistent worksheet inventory"
        );
        let mut changed = Vec::new();
        let appending =
            matches!(change, SheetChange::Create { index, .. } if index == self.sheets.len());
        let chain = if matches!(change, SheetChange::Delete { .. }) {
            self.prepare_calculation_chain_removal(&mut changed)?
        } else {
            None
        };
        let relation_part = relationships_part_path(&self.workbook_part);
        let relations = staged_xml(&self.parts, &changed, &relation_part)?;
        let relations_doc = Document::parse(&relations).context("parse workbook relationships")?;
        let rel_root = relations_doc.root_element();
        ensure!(
            rel_root.has_tag_name((REL_NS, "Relationships")),
            "unexpected workbook relationship root"
        );
        let mut ids = BTreeSet::new();
        for rel in rel_root.children().filter(Node::is_element) {
            ensure!(
                rel.has_tag_name((REL_NS, "Relationship"))
                    && ids.insert(rel.attribute("Id").context("relationship lacks Id")?),
                "invalid or duplicate workbook relationship"
            );
        }
        for (node, info) in sheet_nodes.iter().copied().zip(&self.sheets) {
            ensure!(
                node.has_tag_name((MAIN_NS, "sheet"))
                    && node.attribute("name") == Some(info.name.as_str())
                    && node.attribute("sheetId") == Some(info.sheet_id.as_str()),
                "inconsistent worksheet identity"
            );
            let relation = node
                .attribute((OFFICE_REL_NS, "id"))
                .context("worksheet lacks relationship id")?;
            let mapped = workbook_relation(rel_root, relation)?;
            ensure!(
                resolve_part_target(
                    &self.workbook_part,
                    mapped
                        .attribute("Target")
                        .context("worksheet target is missing")?
                )? == info.part,
                "inconsistent worksheet part"
            );
        }

        let deleted = match change {
            SheetChange::Create { .. } => None,
            SheetChange::Delete { index, .. } => Some(self.sheets[index].part.as_str()),
        };
        let properties = check_topology_parts(self, &relation_part, deleted, appending)?;
        let mut workbook_edits = Vec::new();
        let removed_names = edit_workbook_metadata(
            &workbook,
            root,
            list,
            &sheet_nodes,
            change,
            appending,
            &mut workbook_edits,
        )?;
        let mut deleted_shared_strings = 0;
        if !appending {
            for sheet in &self.sheets {
                let xml = part_text(&self.parts, &sheet.part)?;
                deleted_shared_strings += check_sheet_cells(
                    &xml,
                    sheet.part.as_str() == deleted.unwrap_or(""),
                    &sheet.name,
                    change,
                )
                .with_context(|| {
                    format!("check worksheet {:?} before sheet list change", sheet.name)
                })?;
            }
        }
        if deleted_shared_strings != 0 {
            self.stage_deleted_string_count(&mut changed, deleted_shared_strings)?;
        }

        let mut new_sheet = None;
        match change {
            SheetChange::Create { index, name } => {
                let sheet_id = self
                    .sheets
                    .iter()
                    .map(|sheet| sheet.sheet_id.parse::<u32>())
                    .collect::<Result<Vec<_>, _>>()?
                    .into_iter()
                    .max()
                    .unwrap_or(0)
                    .checked_add(1)
                    .context("worksheet id space exhausted")?;
                let id = (1..=u32::MAX)
                    .map(|n| format!("rId{n}"))
                    .find(|id| !ids.contains(id.as_str()))
                    .context("worksheet relationship id space exhausted")?;
                let mut part_number = sheet_id;
                let (target, part) = loop {
                    let target = format!("worksheets/sheet{part_number}.xml");
                    let part = resolve_part_target(&self.workbook_part, &target)?;
                    if !self
                        .parts
                        .iter()
                        .any(|p| p.name.eq_ignore_ascii_case(&part))
                    {
                        break (target, part);
                    }
                    part_number = part_number
                        .checked_add(1)
                        .context("worksheet part space exhausted")?;
                };
                let tag = qualify(&workbook, list, "sheet")?;
                let xml = format!(
                    r#"<{tag} name="{}" sheetId="{sheet_id}" xmlns:r="{OFFICE_REL_NS}" r:id="{id}"/>"#,
                    escape_attr(name),
                );
                let at = match sheet_nodes.get(index) {
                    Some(node) => node.range().start,
                    None => end_of_element(&workbook, list)?,
                };
                workbook_edits.push((at..at, xml));

                let tag = qualify(&relations, rel_root, "Relationship")?;
                let rel = format!(r#"<{tag} Id="{id}" Type="{SHEET_REL}" Target="{target}"/>"#);
                let at = end_of_element(&relations, rel_root)?;
                stage_xml(
                    &mut changed,
                    relation_part.clone(),
                    apply_xml_edits(&relations, vec![(at..at, rel)]),
                );
                let new_types = add_sheet_override(&self.parts, &changed, &part)?;
                stage_xml(&mut changed, CONTENTS.to_owned(), new_types);
                new_sheet = Some(SheetInfo {
                    name: name.to_owned(),
                    part,
                    sheet_id: sheet_id.to_string(),
                });
            }
            SheetChange::Delete { index, .. } => {
                let node = sheet_nodes[index];
                let relation = node
                    .attribute((OFFICE_REL_NS, "id"))
                    .context("worksheet lacks relationship id")?;
                let workbook_link = workbook_relation(rel_root, relation)?;
                workbook_edits.push((node.range(), String::new()));
                stage_xml(
                    &mut changed,
                    relation_part.clone(),
                    apply_xml_edits(&relations, vec![(workbook_link.range(), String::new())]),
                );
                remove_content_type_override(
                    &self.parts,
                    &mut changed,
                    &self.sheets[index].part,
                    SHEET_CONTENT,
                )?;
            }
        }
        changed.push((
            self.workbook_part.clone(),
            apply_xml_edits(&workbook, workbook_edits),
        ));
        if let Some(properties) = properties {
            let app = part_text(&self.parts, &properties)?;
            let updated = sheet_app_metadata(&app, &self.sheets, change, &removed_names)?;
            if updated != app {
                changed.push((properties, updated));
            }
        }

        let deleted = deleted.map(str::to_owned);
        let targets = changed
            .into_iter()
            .map(|(name, xml)| {
                let index = self
                    .parts
                    .iter()
                    .position(|part| part.name == name)
                    .with_context(|| format!("sheet edit target {name:?} is missing"))?;
                Ok((index, xml.into_bytes()))
            })
            .collect::<Result<Vec<_>>>()?;
        for (index, bytes) in targets {
            self.parts[index].bytes = bytes;
        }
        if let Some(chain) = chain {
            self.parts.retain(|part| part.name != chain);
        }
        if let Some(part) = deleted {
            self.parts.retain(|item| item.name != part);
            self.dimension_bounds.remove(&part);
            self.sheets.remove(change.index());
        }
        if let Some(sheet) = new_sheet {
            self.parts.push(Part {
                name: sheet.part.clone(),
                bytes: empty_sheet_xml().into_bytes(),
                compression: CompressionMethod::Deflated,
                is_dir: false,
            });
            self.sheets.insert(change.index(), sheet);
        }
        Ok(())
    }

    fn stage_deleted_string_count(
        &self,
        changed: &mut Vec<(String, String)>,
        removed_refs: usize,
    ) -> Result<()> {
        let path = self
            .shared_strings_part
            .as_ref()
            .context("deleted worksheet refers to a missing shared string table")?;
        let xml = staged_xml(&self.parts, changed, path)?;
        let doc =
            Document::parse(&xml).context("parse shared string table before sheet deletion")?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "sst")),
            "unexpected shared string table root"
        );
        if let Some(count) = root.attribute("count") {
            let remaining = count.parse::<usize>()?.checked_sub(removed_refs).context(
                "deleted worksheet has more shared string references than the table count",
            )?;
            let mut edits = Vec::new();
            let attributes = BTreeMap::from([("count".to_owned(), remaining.to_string())]);
            patch_tag(&xml, root, &attributes, &mut edits)?;
            stage_xml(changed, path.clone(), apply_xml_edits(&xml, edits));
        }
        Ok(())
    }
}

fn workbook_relation<'a, 'input>(root: Node<'a, 'input>, id: &str) -> Result<Node<'a, 'input>> {
    let rel = root
        .children()
        .find(|n| n.attribute("Id") == Some(id))
        .context("worksheet relationship is missing")?;
    ensure!(
        rel.attribute("Type") == Some(SHEET_REL)
            && matches!(rel.attribute("TargetMode"), None | Some("Internal")),
        "unsupported non-worksheet sheet relationship"
    );
    Ok(rel)
}

fn check_sheet_title(name: &str) -> Result<()> {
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
        "invalid worksheet title {name:?}"
    );
    Ok(())
}

fn child<'a, 'i>(node: Node<'a, 'i>, ns: &str, name: &str) -> Option<Node<'a, 'i>> {
    node.children().find(|child| child.has_tag_name((ns, name)))
}

fn qualify(xml: &str, parent: Node<'_, '_>, local: &str) -> Result<String> {
    let prefix = element_prefix(xml, parent)?;
    Ok(if prefix.is_empty() {
        local.to_owned()
    } else {
        format!("{prefix}:{local}")
    })
}

fn end_of_element(xml: &str, node: Node<'_, '_>) -> Result<usize> {
    let end = closing_tag_start(xml, node)?;
    ensure!(
        end < node.range().len(),
        "cannot add a child to an empty container"
    );
    Ok(node.range().start + end)
}

fn empty_sheet_xml() -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{MAIN_NS}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr baseColWidth="8" defaultRowHeight="15"/><sheetData/></worksheet>"#
    )
}

fn staged_xml(parts: &[Part], changed: &[(String, String)], name: &str) -> Result<String> {
    match changed.iter().find(|(part, _)| part == name) {
        Some((_, xml)) => Ok(xml.clone()),
        None => part_text(parts, name),
    }
}

fn stage_xml(changed: &mut Vec<(String, String)>, name: String, xml: String) {
    match changed.iter_mut().find(|(part, _)| part == &name) {
        Some((_, old)) => *old = xml,
        None => changed.push((name, xml)),
    }
}

fn add_sheet_override(parts: &[Part], changed: &[(String, String)], part: &str) -> Result<String> {
    let xml = staged_xml(parts, changed, CONTENTS)?;
    let doc = Document::parse(&xml).context("parse package content types")?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((CONTENT_NS, "Types")),
        "unexpected package content type root"
    );
    let path = format!("/{part}");
    ensure!(
        !root
            .children()
            .any(|node| node.attribute("PartName") == Some(path.as_str())),
        "new worksheet part already has a content type"
    );
    let tag = qualify(&xml, root, "Override")?;
    let markup = format!(
        r#"<{tag} PartName="{}" ContentType="{SHEET_CONTENT}"/>"#,
        escape_attr(&path)
    );
    let at = end_of_element(&xml, root)?;
    Ok(apply_xml_edits(&xml, vec![(at..at, markup)]))
}

fn check_topology_parts(
    editor: &XlsxEditor,
    workbook_rels: &str,
    deleted: Option<&str>,
    appending: bool,
) -> Result<Option<String>> {
    let mut properties = None;
    for part in &editor.parts {
        ensure!(
            !part
                .name
                .split('/')
                .next()
                .is_some_and(|name| name.eq_ignore_ascii_case("_xmlsignatures")),
            "sheet list edits of a signed package are unsupported"
        );
        if let Some(deleted) = deleted {
            ensure!(
                !part
                    .name
                    .eq_ignore_ascii_case(&relationships_part_path(deleted)),
                "cannot delete a worksheet which owns package relationships"
            );
        }
        if !part.name.ends_with(".rels") {
            continue;
        }
        let owner = if part.name == "_rels/.rels" {
            String::new()
        } else if let Some((dir, leaf)) = part.name.rsplit_once("/_rels/") {
            format!(
                "{dir}/{}",
                leaf.strip_suffix(".rels")
                    .context("invalid relationship path")?
            )
        } else {
            part.name
                .strip_prefix("_rels/")
                .and_then(|name| name.strip_suffix(".rels"))
                .context("invalid owner relationship path")?
                .to_owned()
        };
        let xml = std::str::from_utf8(&part.bytes).context("non-UTF-8 package relationships")?;
        let doc = Document::parse(xml).context("inspect worksheet topology relationships")?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((REL_NS, "Relationships")),
            "unexpected relationship part root"
        );
        let mut deleted_links = 0;
        for rel in root.children().filter(Node::is_element) {
            let kind = rel
                .attribute("Type")
                .and_then(|ty| ty.rsplit('/').next())
                .context("relationship type is missing")?;
            let target = rel
                .attribute("Target")
                .context("relationship target is missing")?;
            let external = rel.attribute("TargetMode") == Some("External");
            ensure!(
                rel.has_tag_name((REL_NS, "Relationship")),
                "unexpected relationship element"
            );
            match kind {
                "officeDocument" | "core-properties" | "custom-properties" | "worksheet"
                | "theme" | "styles" | "sharedStrings" | "calcChain" | "comments"
                | "sheetMetadata" | "printerSettings" | "thumbnail"
                    if !external => {}
                "vmlDrawing" | "drawing" | "chart" | "table" | "image" | "pivotTable"
                    if !external && appending => {}
                "vmlDrawing" if !external => {
                    let sheet = editor
                        .sheets
                        .iter()
                        .find(|sheet| sheet.part == owner)
                        .context("VML is not owned by an existing worksheet")?;
                    ensure!(
                        Some(owner.as_str()) != deleted,
                        "cannot delete a worksheet that owns VML"
                    );
                    ensure!(
                        !editor.read_worker_comments(&sheet.name)?.is_empty(),
                        "cannot verify retained non-note VML"
                    );
                }
                "extended-properties" if !external && owner.is_empty() => {
                    ensure!(properties.is_none(), "multiple extended properties parts");
                    properties = Some(resolve_part_target(&owner, target)?);
                }
                "hyperlink" if external && !target.starts_with('#') => {}
                _ => bail!(
                    "sheet list change cannot verify relationship {kind:?} in {:?}",
                    part.name
                ),
            }
            if !external
                && deleted.is_some()
                && Some(resolve_part_target(&owner, target)?.as_str()) == deleted
            {
                deleted_links += 1;
                ensure!(
                    part.name == workbook_rels && kind == "worksheet" && deleted_links == 1,
                    "worksheet part has multiple package owners"
                );
            }
        }
    }
    Ok(properties)
}

fn edit_workbook_metadata(
    xml: &str,
    root: Node<'_, '_>,
    list: Node<'_, '_>,
    sheets: &[Node<'_, '_>],
    change: SheetChange<'_>,
    appending: bool,
    edits: &mut XmlEdits,
) -> Result<BTreeSet<String>> {
    let mut removed = BTreeSet::new();
    let fallback = if matches!(change, SheetChange::Delete { .. }) {
        let index = change.index();
        (index + 1..sheets.len())
            .chain((0..index).rev())
            .find(|&i| matches!(sheets[i].attribute("state"), None | Some("visible")))
            .and_then(|i| change.other_index(i))
            .context("cannot delete the workbook's last visible worksheet")?
    } else {
        0
    };
    let mut has_views = false;
    for node in root.children().filter(Node::is_element) {
        match node.tag_name().name() {
            "workbookProtection" => ensure!(
                !matches!(node.attribute("lockStructure"), Some("1" | "true")),
                "sheet list edits of a structure-protected workbook are unsupported"
            ),
            "bookViews" => {
                has_views = true;
                for view in node.children().filter(Node::is_element) {
                    ensure!(view.has_tag_name((MAIN_NS, "workbookView")), "unknown workbook view");
                    let mut updates = BTreeMap::new();
                    for attr in ["activeTab", "firstSheet"] {
                        let old = view.attribute(attr).unwrap_or("0").parse::<usize>()?;
                        ensure!(old < sheets.len(), "workbook view refers to an invalid worksheet");
                        let index = change.other_index(old).unwrap_or(fallback);
                        if index != old {
                            updates.insert(attr.to_owned(), index.to_string());
                        }
                    }
                    patch_tag(xml, view, &updates, edits)?;
                }
            }
            "definedNames" => {
                for n in node.children().filter(Node::is_element) {
                    ensure!(n.has_tag_name((MAIN_NS, "definedName")), "unknown defined name record");
                    let mut owner = None;
                    if let Some(index) = n.attribute("localSheetId") {
                        let prev = index.parse::<usize>()?;
                        ensure!(prev < sheets.len(), "defined name refers to an invalid worksheet");
                        owner = sheets[prev].attribute("name");
                        let Some(index) = change.other_index(prev) else {
                            let label = n.attribute("name").context("local defined name is missing its name")?.to_lowercase();
                            if let Some(alias) = label.strip_prefix("_xlnm.") {
                                removed.insert(alias.to_owned());
                            }
                            removed.insert(label);
                            edits.push((n.range(), String::new()));
                            continue;
                        };
                        if index != prev {
                            patch_tag(xml, n, &BTreeMap::from([("localSheetId".into(), index.to_string())]), edits)?;
                        }
                    }
                    if !appending {
                        if let Some(formula) = n.text() {
                            check_topology_formula(formula, owner, change)
                                .with_context(|| format!("check defined name {:?}", n.attribute("name")))?;
                        }
                    }
                }
            }
            "externalReferences" | "pivotCaches" | "customWorkbookViews" | "AlternateContent" => {
                bail!("sheet list change cannot verify workbook {}", node.tag_name().name());
            }
            "extLst" => ensure!(
                node.descendants().filter(Node::is_element).all(|ext| {
                    ext.has_tag_name((MAIN_NS, "extLst"))
                        || ext.has_tag_name((MAIN_NS, "ext"))
                            && ext.attribute("uri") == Some("{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}")
                        || ext.tag_name().namespace() == Some("http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures")
                            && matches!(ext.tag_name().name(), "calcFeatures" | "feature")
                }),
                "sheet list change cannot verify workbook extensions"
            ),
            _ => {}
        }
    }
    if !has_views {
        let index = change.other_index(0).unwrap_or(fallback);
        if index != 0 {
            let views = qualify(xml, root, "bookViews")?;
            let view = qualify(xml, root, "workbookView")?;
            let at = list.range().start;
            edits.push((
                at..at,
                format!(r#"<{views}><{view} activeTab="{index}" firstSheet="{index}"/></{views}>"#),
            ));
        }
    }
    Ok(removed)
}

fn patch_tag(
    xml: &str,
    node: Node<'_, '_>,
    updates: &BTreeMap<String, String>,
    edits: &mut XmlEdits,
) -> Result<()> {
    if !updates.is_empty() {
        let start = node.range().start;
        let end = start_tag_end(xml, start)?;
        let changed = update_start_tag(&xml[start..end], updates, &BTreeSet::new())?;
        edits.push((start..end, changed));
    }
    Ok(())
}

fn check_sheet_cells(
    xml: &str,
    removed: bool,
    owner: &str,
    change: SheetChange<'_>,
) -> Result<usize> {
    let doc = Document::parse(xml).context("parse worksheet")?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((MAIN_NS, "worksheet")),
        "unsupported worksheet type"
    );
    if removed {
        ensure!(
            root.children().filter(Node::is_element).all(|node| {
                node.tag_name().namespace() == Some(MAIN_NS)
                    && matches!(
                        node.tag_name().name(),
                        "sheetPr"
                            | "dimension"
                            | "sheetViews"
                            | "sheetFormatPr"
                            | "cols"
                            | "sheetData"
                            | "mergeCells"
                            | "printOptions"
                            | "pageMargins"
                            | "pageSetup"
                            | "headerFooter"
                            | "rowBreaks"
                            | "colBreaks"
                    )
            }),
            "only worksheets without objects or protected contents can be deleted"
        );
        return check_removed_sheet_grid(root);
    }
    for node in root.descendants().filter(Node::is_element) {
        let kind = node.tag_name().name();
        ensure!(
            !matches!(kind, "extLst" | "AlternateContent" | "customSheetViews"),
            "sheet list change cannot verify worksheet {kind}"
        );
        if matches!(kind, "f" | "formula" | "formula1" | "formula2") {
            ensure!(
                node.attribute("t") != Some("dataTable"),
                "sheet list change cannot verify data table formulas"
            );
            if let Some(formula) = node.text() {
                check_topology_formula(formula, Some(owner), change)?;
            }
        }
        if kind == "hyperlink" {
            if let Some(location) = node.attribute("location") {
                check_topology_formula(location, Some(owner), change)?;
            }
        }
    }
    Ok(0)
}

fn check_removed_sheet_grid(root: Node<'_, '_>) -> Result<usize> {
    let data = child(root, MAIN_NS, "sheetData").context("worksheet sheetData is missing")?;
    let mut shared_strings = 0;
    for row in data.children().filter(Node::is_element) {
        ensure!(
            row.has_tag_name((MAIN_NS, "row")),
            "unexpected worksheet row markup"
        );
        for cell in row.children().filter(Node::is_element) {
            ensure!(
                cell.has_tag_name((MAIN_NS, "c"))
                    && cell.attribute("cm").is_none()
                    && cell.attribute("vm").is_none(),
                "cannot delete a worksheet with unsupported cell metadata"
            );
            for payload in cell.children().filter(Node::is_element) {
                ensure!(
                    payload.has_tag_name((MAIN_NS, "v"))
                        || payload.has_tag_name((MAIN_NS, "is"))
                        || payload.has_tag_name((MAIN_NS, "f"))
                            && matches!(
                                payload.attribute("t"),
                                None | Some("normal" | "shared" | "array")
                            ),
                    "cannot delete a worksheet with unsupported cell content"
                );
            }
            if cell.attribute("t") == Some("s") {
                child(cell, MAIN_NS, "v")
                    .and_then(|value| value.text())
                    .context("deleted worksheet has a shared string without an index")?
                    .parse::<usize>()?;
                shared_strings += 1;
            }
        }
    }
    Ok(shared_strings)
}

fn check_topology_formula(
    formula: &str,
    owner: Option<&str>,
    change: SheetChange<'_>,
) -> Result<()> {
    let folded: String = formula
        .chars()
        .filter(|ch| !ch.is_whitespace())
        .flat_map(char::to_lowercase)
        .collect();
    ensure!(
        ![
            "sheet(",
            "sheets(",
            "evaluate(",
            "get.workbook(",
            "indirect("
        ]
        .iter()
        .any(|name| folded.contains(name)),
        "sheet list change cannot verify sheet-sensitive formula {formula:?}"
    );
    let lower = formula.to_lowercase();
    let target = change.name().to_lowercase();
    ensure!(
        !lower.contains(&format!("{target}!"))
            && !lower.contains(&format!("'{}'!", target.replace('\'', "''"))),
        "formula is linked to worksheet {:?}",
        change.name()
    );
    ensure!(
        !formula_refs::references_deleted_rows(formula, owner, &[change.name()])?,
        "formula is linked to worksheet {:?}",
        change.name()
    );
    Ok(())
}

fn sheet_app_metadata(
    xml: &str,
    sheets: &[SheetInfo],
    change: SheetChange<'_>,
    removed_names: &BTreeSet<String>,
) -> Result<String> {
    let doc = Document::parse(xml).context("parse workbook extended properties")?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((APP_NS, "Properties")),
        "unexpected extended properties root"
    );
    let Some(parts) = child(root, APP_NS, "TitlesOfParts") else {
        return Ok(xml.to_owned());
    };
    let titles =
        child(parts, VT_NS, "vector").context("extended properties title vector is missing")?;
    let pairs = child(root, APP_NS, "HeadingPairs")
        .and_then(|n| child(n, VT_NS, "vector"))
        .context("extended properties heading pairs are missing")?;
    let items: Vec<_> = titles.children().filter(Node::is_element).collect();
    let headings: Vec<_> = pairs.children().filter(Node::is_element).collect();
    ensure!(
        headings.len() % 2 == 0,
        "malformed extended properties heading pairs"
    );
    let mut positions = Vec::new();
    let mut sheet_group = None;
    let mut start = 0_usize;
    for pair in headings.chunks_exact(2) {
        let count =
            child(pair[1], VT_NS, "i4").context("extended properties heading count is missing")?;
        let length = count
            .text()
            .context("extended properties heading count is empty")?
            .parse::<usize>()?;
        let end = start
            .checked_add(length)
            .filter(|&end| end <= items.len())
            .context("extended properties groups exceed title vector")?;
        if length == sheets.len()
            && items[start..end]
                .iter()
                .zip(sheets)
                .all(|(item, sheet)| item.text() == Some(sheet.name.as_str()))
        {
            ensure!(
                sheet_group.is_none(),
                "ambiguous extended properties worksheet inventory"
            );
            sheet_group = Some(positions.len());
        }
        positions.push((start..end, count));
        start = end;
    }
    ensure!(
        start == items.len(),
        "incomplete extended properties heading counts"
    );
    let group =
        sheet_group.context("could not identify extended properties worksheet inventory")?;
    let mut edits = Vec::new();
    let index = positions[group].0.start + change.index();
    let mut counts = positions
        .iter()
        .map(|(range, _)| range.len())
        .collect::<Vec<_>>();
    let total = match change {
        SheetChange::Create { name, .. } => {
            let tag = qualify(xml, titles, "lpstr")?;
            let at = match items.get(index) {
                Some(node) => node.range().start,
                None => end_of_element(xml, titles)?,
            };
            edits.push((at..at, format!("<{tag}>{}</{tag}>", escape_text(name))));
            counts[group] += 1;
            items.len() + 1
        }
        SheetChange::Delete { name, .. } => {
            edits.push((items[index].range(), String::new()));
            counts[group] -= 1;
            let mut total = items.len() - 1;
            let quoted = format!("'{}'!", name.replace('\'', "''")).to_lowercase();
            let plain = format!("{name}!").to_lowercase();
            for (other, (range, _)) in positions
                .iter()
                .enumerate()
                .filter(|(other, _)| *other != group)
            {
                for node in &items[range.clone()] {
                    let title = node.text().unwrap_or_default().to_lowercase();
                    if title
                        .strip_prefix(&quoted)
                        .or_else(|| title.strip_prefix(&plain))
                        .is_some_and(|name| removed_names.contains(name))
                    {
                        edits.push((node.range(), String::new()));
                        counts[other] -= 1;
                        total -= 1;
                    }
                }
            }
            total
        }
    };
    patch_tag(
        xml,
        titles,
        &BTreeMap::from([("size".into(), total.to_string())]),
        &mut edits,
    )?;
    for ((range, count), updated) in positions.into_iter().zip(counts) {
        if range.len() != updated {
            let span = count.range();
            let markup = replace_markup(
                &xml[span.clone()],
                &updated.to_string(),
                &BTreeMap::new(),
                &BTreeSet::new(),
            )?;
            edits.push((span, markup));
        }
    }
    Ok(apply_xml_edits(xml, edits))
}
