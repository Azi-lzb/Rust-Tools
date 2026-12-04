use crate::{
    element_inner, element_prefix, escape_attr, part_text, relationships_part_path, replace_markup,
    resolve_part_target, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::BTreeMap;

const REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPES_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const RICH_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
const RICH_TYPES_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2";
const METADATA_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
const DATA_REL: &str = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue";
const STRUCTURE_REL: &str =
    "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure";
const TYPES_REL: &str =
    "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes";
const RICH_KIND: &str = "XLRICHVALUE";
const SPILL_KEYS: [&str; 3] = ["colOffset", "errorType", "rwOffset"];

fn children<'a, 'i>(
    node: Node<'a, 'i>,
    ns: &'static str,
    local: &'static str,
) -> impl Iterator<Item = Node<'a, 'i>> {
    node.children()
        .filter(move |child| child.has_tag_name((ns, local)))
}

fn child<'a, 'i>(
    node: Node<'a, 'i>,
    ns: &'static str,
    local: &'static str,
) -> Option<Node<'a, 'i>> {
    children(node, ns, local).next()
}

fn number(node: Node<'_, '_>, name: &str) -> Option<usize> {
    node.attribute(name)?.parse().ok()
}

fn relationship(editor: &XlsxEditor, source: &str, kind: &str) -> Result<Option<String>> {
    let path = relationships_part_path(source);
    if !editor.parts.iter().any(|part| part.name == path) {
        return Ok(None);
    }
    let xml = part_text(&editor.parts, &path)?;
    let doc = Document::parse(&xml)?;
    let mut links = children(doc.root_element(), REL_NS, "Relationship")
        .filter(|node| node.attribute("Type") == Some(kind));
    let Some(link) = links.next() else {
        return Ok(None);
    };
    ensure!(
        links.next().is_none() && matches!(link.attribute("TargetMode"), None | Some("Internal")),
        "unsupported rich metadata relationship {kind}"
    );
    let target = link
        .attribute("Target")
        .context("metadata relationship has no target")?;
    Ok(Some(resolve_part_target(source, target)?))
}

pub(super) fn metadata_path(editor: &XlsxEditor) -> Result<Option<String>> {
    relationship(editor, &editor.workbook_part, METADATA_REL)
}

fn rich_path(editor: &XlsxEditor, metadata: &str, kind: &str) -> Result<Option<String>> {
    let book = relationship(editor, &editor.workbook_part, kind)?;
    let meta = relationship(editor, metadata, kind)?;
    ensure!(
        book.is_none() || meta.is_none() || book == meta,
        "ambiguous rich data part"
    );
    Ok(book.or(meta))
}

fn rich_type(root: Node<'_, '_>) -> Option<usize> {
    let list = child(root, MAIN_NS, "metadataTypes")?;
    children(list, MAIN_NS, "metadataType")
        .position(|entry| entry.attribute("name") == Some(RICH_KIND))
        .map(|i| i + 1)
}

fn rich_future<'a, 'i>(root: Node<'a, 'i>) -> Option<Node<'a, 'i>> {
    children(root, MAIN_NS, "futureMetadata")
        .find(|entry| entry.attribute("name") == Some(RICH_KIND))
}

fn rich_value_reference(block: Node<'_, '_>) -> Option<usize> {
    let mut refs = block
        .descendants()
        .filter(|node| node.has_tag_name((RICH_NS, "rvb")));
    let index = number(refs.next()?, "i")?;
    refs.next().is_none().then_some(index)
}

pub(super) fn spill_indices(editor: &XlsxEditor) -> Result<BTreeMap<usize, (i32, i32)>> {
    let Some(metadata) = metadata_path(editor)? else {
        return Ok(BTreeMap::new());
    };
    let xml = part_text(&editor.parts, &metadata)?;
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    let Some(kind) = rich_type(root) else {
        return Ok(BTreeMap::new());
    };
    let Some(future) = rich_future(root) else {
        return Ok(BTreeMap::new());
    };
    let Some(values) = child(root, MAIN_NS, "valueMetadata") else {
        return Ok(BTreeMap::new());
    };
    let (Some(data_path), Some(structure_path)) = (
        rich_path(editor, &metadata, DATA_REL)?,
        rich_path(editor, &metadata, STRUCTURE_REL)?,
    ) else {
        return Ok(BTreeMap::new());
    };
    let data_xml = part_text(&editor.parts, &data_path)?;
    let structure_xml = part_text(&editor.parts, &structure_path)?;
    let data = Document::parse(&data_xml)?;
    let structure = Document::parse(&structure_xml)?;
    let structures: Vec<_> = children(structure.root_element(), RICH_NS, "s").collect();
    let rich: Vec<_> = children(data.root_element(), RICH_NS, "rv")
        .map(|record| {
            let shape = structures.get(number(record, "s")?)?;
            if shape.attribute("t") != Some("_error") {
                return None;
            }
            let keys = children(*shape, RICH_NS, "k");
            let values = children(record, RICH_NS, "v");
            let mut items = BTreeMap::new();
            for (key, value) in keys.zip(values) {
                if key.attribute("t") == Some("i") {
                    items.insert(key.attribute("n")?, value.text()?.parse::<i32>().ok()?);
                }
            }
            if items.get("errorType") != Some(&8) {
                return None;
            }
            Some((*items.get("colOffset")?, *items.get("rwOffset")?))
        })
        .collect();
    let future: Vec<_> = children(future, MAIN_NS, "bk")
        .map(rich_value_reference)
        .collect();
    Ok(children(values, MAIN_NS, "bk")
        .enumerate()
        .filter_map(|(index, block)| {
            let mut refs = children(block, MAIN_NS, "rc");
            let record = refs.next()?;
            if refs.next().is_some() || number(record, "t") != Some(kind) {
                return None;
            }
            let value = (*future.get(number(record, "v")?)?)?;
            Some((index + 1, (*rich.get(value)?)?))
        })
        .collect())
}

#[derive(Default)]
pub(super) struct PackageEdits {
    pub(super) replace: BTreeMap<String, String>,
    pub(super) add: BTreeMap<String, String>,
    pub(super) remove_chain: Option<String>,
}

impl PackageEdits {
    fn set(&mut self, editor: &XlsxEditor, path: String, xml: String) {
        if editor.parts.iter().any(|part| part.name == path) {
            self.replace.insert(path, xml);
        } else {
            self.add.insert(path, xml);
        }
    }
}

fn prefix(xml: &str, node: Node<'_, '_>) -> Result<String> {
    let mut prefix = element_prefix(xml, node)?;
    if !prefix.is_empty() {
        prefix.push(':');
    }
    Ok(prefix)
}

fn append(xml: &str, node: Node<'_, '_>, text: &str, count: Option<usize>) -> Result<String> {
    let mut contents = element_inner(xml, node)?;
    contents.push_str(text);
    let updates = count.map_or_else(BTreeMap::new, |count| {
        BTreeMap::from([("count".to_owned(), count.to_string())])
    });
    let range = node.range();
    let changed = replace_markup(
        &xml[range.clone()],
        &contents,
        &updates,
        &Default::default(),
    )?;
    let mut updated = xml.to_owned();
    updated.replace_range(range, &changed);
    Ok(updated)
}

fn package_name(editor: &XlsxEditor, name: &str) -> Result<String> {
    let path = resolve_part_target(&editor.workbook_part, name)?;
    ensure!(
        !editor
            .parts
            .iter()
            .any(|part| part.name.eq_ignore_ascii_case(&path)),
        "rich metadata output path is already occupied: {path}"
    );
    Ok(path)
}

pub(super) fn write_spill(editor: &XlsxEditor) -> Result<(usize, PackageEdits)> {
    if let Some((&index, _)) = spill_indices(editor)?
        .iter()
        .find(|(_, offset)| **offset == (0, 0))
    {
        return Ok((index, PackageEdits::default()));
    }

    let mut output = PackageEdits::default();
    let mut links = Vec::new();
    let (metadata, xml) = match metadata_path(editor)? {
        Some(path) => {
            let xml = part_text(&editor.parts, &path)?;
            (path, xml)
        }
        None => {
            let path = package_name(editor, "metadata.xml")?;
            links.push((
                METADATA_REL,
                path.clone(),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
            ));
            (
                path,
                format!(r#"<metadata xmlns="{MAIN_NS}"><metadataTypes count="0"/></metadata>"#),
            )
        }
    };
    let data_path = rich_path(editor, &metadata, DATA_REL)?;
    let shape_path = rich_path(editor, &metadata, STRUCTURE_REL)?;
    let types_path = rich_path(editor, &metadata, TYPES_REL)?;
    ensure!(
        data_path.is_some() == shape_path.is_some(),
        "incomplete rich value parts"
    );
    let (data_path, data_xml, shape_path, shape_xml) = match (data_path, shape_path) {
        (Some(data), Some(shape)) => {
            let data_xml = part_text(&editor.parts, &data)?;
            let shape_xml = part_text(&editor.parts, &shape)?;
            (data, data_xml, shape, shape_xml)
        }
        _ => {
            let data = package_name(editor, "richData/rdrichvalue.xml")?;
            let shape = package_name(editor, "richData/rdrichvaluestructure.xml")?;
            links.push((
                DATA_REL,
                data.clone(),
                "application/vnd.ms-excel.rdrichvalue+xml",
            ));
            links.push((
                STRUCTURE_REL,
                shape.clone(),
                "application/vnd.ms-excel.rdrichvaluestructure+xml",
            ));
            (
                data,
                format!(r#"<rvData xmlns="{RICH_NS}" count="0"/>"#),
                shape,
                format!(r#"<rvStructures xmlns="{RICH_NS}" count="0"/>"#),
            )
        }
    };
    if types_path.is_none() {
        let path = package_name(editor, "richData/rdRichValueTypes.xml")?;
        links.push((
            TYPES_REL,
            path.clone(),
            "application/vnd.ms-excel.rdrichvaluetypes+xml",
        ));
        output.set(
            editor,
            path,
            format!(r#"<rvTypesInfo xmlns="{RICH_TYPES_NS}"/>"#),
        );
    }

    let structures = Document::parse(&shape_xml)?;
    let root = structures.root_element();
    ensure!(
        root.has_tag_name((RICH_NS, "rvStructures")),
        "invalid rich value structures"
    );
    let shape_index = match children(root, RICH_NS, "s").position(|entry| {
        entry.attribute("t") == Some("_error")
            && children(entry, RICH_NS, "k")
                .map(|key| (key.attribute("n"), key.attribute("t")))
                .eq(SPILL_KEYS.into_iter().map(|key| (Some(key), Some("i"))))
    }) {
        Some(index) => index,
        None => {
            let index = children(root, RICH_NS, "s").count();
            let p = prefix(&shape_xml, root)?;
            let mut entry = format!("<{p}s t=\"_error\">");
            for key in SPILL_KEYS {
                entry.push_str(&format!("<{p}k n=\"{key}\" t=\"i\"/>"));
            }
            entry.push_str(&format!("</{p}s>"));
            output.set(
                editor,
                shape_path,
                append(&shape_xml, root, &entry, Some(index + 1))?,
            );
            index
        }
    };
    let data = Document::parse(&data_xml)?;
    let root = data.root_element();
    ensure!(
        root.has_tag_name((RICH_NS, "rvData")),
        "invalid rich value data"
    );
    let record = match children(root, RICH_NS, "rv").position(|entry| {
        number(entry, "s") == Some(shape_index)
            && children(entry, RICH_NS, "v").map(|value| value.text()).eq([
                Some("0"),
                Some("8"),
                Some("0"),
            ])
    }) {
        Some(index) => index,
        None => {
            let index = children(root, RICH_NS, "rv").count();
            let p = prefix(&data_xml, root)?;
            let entry = format!(
                "<{p}rv s=\"{shape_index}\"><{p}v>0</{p}v><{p}v>8</{p}v><{p}v>0</{p}v></{p}rv>"
            );
            output.set(
                editor,
                data_path,
                append(&data_xml, root, &entry, Some(index + 1))?,
            );
            index
        }
    };
    let (index, metadata_xml) = add_spill_metadata(xml, record)?;
    output.set(editor, metadata, metadata_xml);
    attach_new_parts(editor, &mut output, links)?;
    Ok((index, output))
}

fn add_spill_metadata(mut xml: String, record: usize) -> Result<(usize, String)> {
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((MAIN_NS, "metadata")),
        "invalid workbook metadata"
    );
    let kind = match rich_type(root) {
        Some(index) => index,
        None => {
            let list = child(root, MAIN_NS, "metadataTypes").context("metadataTypes missing")?;
            let index = children(list, MAIN_NS, "metadataType").count() + 1;
            let p = prefix(&xml, list)?;
            let entry = format!(
                r#"<{p}metadataType name="{RICH_KIND}" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>"#
            );
            xml = append(&xml, list, &entry, Some(index))?;
            index
        }
    };
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    let future = rich_future(root);
    let p = prefix(&xml, future.unwrap_or(root))?;
    let block = format!(
        r#"<{p}bk><{p}extLst><{p}ext uri="{{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}}"><rvb xmlns="{RICH_NS}" i="{record}"/></{p}ext></{p}extLst></{p}bk>"#
    );
    let entry = if let Some(list) = future {
        let existing = children(list, MAIN_NS, "bk")
            .position(|entry| rich_value_reference(entry) == Some(record));
        match existing {
            Some(index) => index,
            None => {
                let index = children(list, MAIN_NS, "bk").count();
                xml = append(&xml, list, &block, Some(index + 1))?;
                index
            }
        }
    } else {
        let markup = format!(
            "<{p}futureMetadata name=\"{RICH_KIND}\" count=\"1\">{block}</{p}futureMetadata>"
        );
        if let Some(next) = root.children().find(|node| {
            node.is_element()
                && matches!(
                    node.tag_name().name(),
                    "cellMetadata" | "valueMetadata" | "extLst"
                )
        }) {
            let start = next.range().start;
            xml.insert_str(start, &markup);
        } else {
            xml = append(&xml, root, &markup, None)?;
        }
        0
    };
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    let values = child(root, MAIN_NS, "valueMetadata");
    let p = prefix(&xml, values.unwrap_or(root))?;
    let body = format!("<{p}bk><{p}rc t=\"{kind}\" v=\"{entry}\"/></{p}bk>");
    if let Some(values) = values {
        let index = children(values, MAIN_NS, "bk").count() + 1;
        return Ok((index, append(&xml, values, &body, Some(index))?));
    }
    let markup = format!("<{p}valueMetadata count=\"1\">{body}</{p}valueMetadata>");
    if let Some(ext) = child(root, MAIN_NS, "extLst") {
        let start = ext.range().start;
        xml.insert_str(start, &markup);
    } else {
        xml = append(&xml, root, &markup, None)?;
    }
    Ok((1, xml))
}

fn attach_new_parts(
    editor: &XlsxEditor,
    output: &mut PackageEdits,
    links: Vec<(&str, String, &str)>,
) -> Result<()> {
    if links.is_empty() {
        return Ok(());
    }
    let rels_path = relationships_part_path(&editor.workbook_part);
    let rels = part_text(&editor.parts, &rels_path)?;
    let doc = Document::parse(&rels)?;
    let root = doc.root_element();
    let used: std::collections::BTreeSet<_> = children(root, REL_NS, "Relationship")
        .filter_map(|link| link.attribute("Id"))
        .collect();
    let mut available = (1..)
        .map(|index| format!("rId{index}"))
        .filter(|id| !used.contains(id.as_str()));
    let p = prefix(&rels, root)?;
    let directory = editor
        .workbook_part
        .rsplit_once('/')
        .map_or("", |(dir, _)| dir);
    let mut entries = String::new();
    for (kind, path, _) in &links {
        let id = available.next().context("no relationship ID")?;
        let target = path
            .strip_prefix(directory)
            .unwrap_or(path)
            .trim_start_matches('/');
        entries.push_str(&format!(
            r#"<{p}Relationship Id="{id}" Type="{kind}" Target="{}"/>"#,
            escape_attr(target)
        ));
    }
    output.set(editor, rels_path, append(&rels, root, &entries, None)?);

    let types_path = "[Content_Types].xml";
    let types = part_text(&editor.parts, types_path)?;
    let doc = Document::parse(&types)?;
    let root = doc.root_element();
    let p = prefix(&types, root)?;
    let mut entries = String::new();
    for (_, path, kind) in links {
        let path = format!("/{path}");
        let declared = children(root, TYPES_NS, "Override")
            .find(|node| node.attribute("PartName") == Some(path.as_str()));
        if let Some(declared) = declared {
            ensure!(
                declared
                    .attribute("ContentType")
                    .is_some_and(|old| old.eq_ignore_ascii_case(kind)),
                "rich data content type conflicts with existing declaration"
            );
        } else {
            entries.push_str(&format!(
                r#"<{p}Override PartName="{}" ContentType="{kind}"/>"#,
                escape_attr(&path)
            ));
        }
    }
    if !entries.is_empty() {
        output.set(
            editor,
            types_path.to_owned(),
            append(&types, root, &entries, None)?,
        );
    }
    Ok(())
}
