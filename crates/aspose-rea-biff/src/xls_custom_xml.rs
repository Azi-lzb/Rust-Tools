//! Custom XML data stored in the MS-OSHARED MsoDataStore hierarchy.
use super::UserProperties;
use crate::{
    escape_attr, escape_text, insert_child_ordered, part_text, relationships_part_path,
    xls_picture_conversion::append_part, XlsxEditor,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::{
    borrow::Cow,
    collections::{BTreeMap, BTreeSet},
    fmt::Write,
    fs::File,
    io::Read,
    path::Path,
};

const STORE: &str = "/MsoDataStore";
const DATASTORE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";
const OFFICE_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPES: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const CONTENT_TYPE: &str = "http://schemas.microsoft.com/office/2006/metadata/contentType";
const FORMS: &str = "http://schemas.microsoft.com/sharepoint/v3/contenttype/forms";
const PROPERTIES: &str = "http://schemas.microsoft.com/office/2006/metadata/properties";
const ATTRIBUTES: &str =
    "http://schemas.microsoft.com/office/2006/metadata/properties/metaAttributes";
const XSD: &str = "http://www.w3.org/2001/XMLSchema";
const XSI: &str = "http://www.w3.org/2001/XMLSchema-instance";
const GENERATED_PROPERTIES_ID: &str = "{BBB4F38B-0799-4886-B61C-8DBB46B47F73}";

#[derive(Debug)]
struct Item {
    data: Vec<u8>,
    properties: Vec<u8>,
    root: (String, String),
    id: String,
}

#[derive(Debug, Default)]
pub(super) struct CustomXml {
    items: Vec<Item>,
}

impl CustomXml {
    pub(super) fn read(
        compound: &mut cfb::CompoundFile<File>,
        values: Option<&mut UserProperties>,
    ) -> Result<Self> {
        if !compound.is_storage(STORE) {
            return Ok(Self::default());
        }
        let paths: Vec<_> = compound
            .read_storage(STORE)?
            .filter(|entry| entry.is_storage())
            .map(|entry| entry.path().to_owned())
            .collect();
        let mut items = Vec::new();
        let mut ids = BTreeSet::new();
        for path in paths {
            let item = match read_item(compound, &path) {
                Ok(item) => item,
                Err(error) => {
                    eprintln!("custom-xml-item-unqualified reason={error:#}");
                    continue;
                }
            };
            if ids.insert(item.id.to_ascii_uppercase()) {
                items.push(item);
            } else {
                eprintln!("custom-xml-item-unqualified reason=duplicate item ID");
            }
        }
        let has_properties = items
            .iter()
            .any(|i| i.root.0 == PROPERTIES && i.root.1 == "properties");
        let mut schemas = items
            .iter()
            .filter(|i| i.root.0 == CONTENT_TYPE && i.root.1 == "contentTypeSchema");
        if let (Some(schema), Some(values)) = (schemas.next(), values) {
            if !has_properties && schemas.next().is_none() && !ids.contains(GENERATED_PROPERTIES_ID)
            {
                let property_values = values
                    .iter()
                    .map(|(k, v)| (k.as_str(), v.as_deref()))
                    .collect();
                match derived_properties(&schema.data, &property_values) {
                    Ok((item, names)) => {
                        values.retain(|(name, _)| !names.contains(name));
                        items.push(item);
                    }
                    Err(error) => eprintln!("custom-xml-properties-unqualified reason={error:#}"),
                }
            }
        }
        Ok(Self { items })
    }

    pub(super) fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        if self.items.is_empty() {
            return Ok(());
        }
        let rel_path = relationships_part_path(&editor.workbook_part);
        let rels = part_text(&editor.parts, &rel_path)?;
        let doc = Document::parse(&rels)?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((PACKAGE_RELS, "Relationships")),
            "invalid workbook relationships"
        );
        let mut ids: BTreeSet<_> = root
            .children()
            .filter_map(|n| n.attribute("Id"))
            .map(str::to_owned)
            .collect();
        let mut rel_xml = String::new();
        let mut overrides = String::new();
        for (index, item) in self.items.iter().enumerate() {
            let number = index + 1;
            let data = format!("item{number}.xml");
            let props = format!("itemProps{number}.xml");
            append_part(editor, &format!("customXml/{data}"), item.data.clone())?;
            append_part(
                editor,
                &format!("customXml/{props}"),
                item.properties.clone(),
            )?;
            append_part(editor, &format!("customXml/_rels/{data}.rels"), format!(
                r#"<Relationships xmlns="{PACKAGE_RELS}"><Relationship Id="rId1" Type="{OFFICE_RELS}/customXmlProps" Target="{props}"/></Relationships>"#
            ).into_bytes())?;
            let id = (1..)
                .map(|n| format!("rId{n}"))
                .find(|id| ids.insert(id.clone()))
                .context("no relationship ID available")?;
            write!(
                rel_xml,
                r#"<Relationship xmlns="{PACKAGE_RELS}" Id="{id}" Type="{OFFICE_RELS}/customXml" Target="../customXml/{data}"/>"#
            )?;
            write!(
                overrides,
                r#"<Override xmlns="{TYPES}" PartName="/customXml/{props}" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>"#
            )?;
        }
        let rels = insert_child_ordered(&rels, "Relationships", &rel_xml, None, &["Relationship"])?;
        editor.set_part_text(&rel_path, &rels)?;
        let types = part_text(&editor.parts, "[Content_Types].xml")?;
        let types =
            insert_child_ordered(&types, "Types", &overrides, None, &["Default", "Override"])?;
        editor.set_part_text("[Content_Types].xml", &types)
    }
}

fn read_item(compound: &mut cfb::CompoundFile<File>, path: &Path) -> Result<Item> {
    let mut data = Vec::new();
    compound
        .open_stream(path.join("Item"))?
        .read_to_end(&mut data)?;
    let mut properties = Vec::new();
    compound
        .open_stream(path.join("Properties"))?
        .read_to_end(&mut properties)?;
    let content = xml_text(&data)?;
    let doc = Document::parse(&content)?;
    let tag = doc.root_element().tag_name();
    let root = (
        tag.namespace().unwrap_or_default().to_owned(),
        tag.name().to_owned(),
    );
    let property_text = xml_text(&properties)?;
    let prop_doc = Document::parse(&property_text)?;
    let prop_root = prop_doc.root_element();
    ensure!(
        prop_root.has_tag_name((DATASTORE, "datastoreItem")),
        "unqualified Properties root"
    );
    let id = prop_root
        .attribute((DATASTORE, "itemID"))
        .filter(|s| !s.is_empty())
        .context("missing custom XML itemID")?
        .to_owned();
    // MS-OI29500 3.5.2 requires the associated schema on the content-type item.
    // These two legacy profiles can have no schemaRefs in their source Properties.
    if matches!(
        (root.0.as_str(), root.1.as_str()),
        (CONTENT_TYPE, "contentTypeSchema") | (FORMS, "FormTemplates")
    ) && !prop_root.children().any(|n| n.is_element())
    {
        properties = item_properties(&id, [root.0.as_str()]);
    }
    Ok(Item {
        data,
        properties,
        root,
        id,
    })
}

fn xml_text(data: &[u8]) -> Result<Cow<'_, str>> {
    if let Some((little, body)) = data
        .strip_prefix(&[0xff, 0xfe])
        .map(|rest| (true, rest))
        .or_else(|| data.strip_prefix(&[0xfe, 0xff]).map(|rest| (false, rest)))
    {
        ensure!(body.len() % 2 == 0, "truncated UTF-16 custom XML");
        let units: Vec<_> = body
            .chunks_exact(2)
            .map(|b| {
                let word = [b[0], b[1]];
                if little {
                    u16::from_le_bytes(word)
                } else {
                    u16::from_be_bytes(word)
                }
            })
            .collect();
        Ok(Cow::Owned(String::from_utf16(&units)?))
    } else {
        Ok(Cow::Borrowed(
            std::str::from_utf8(data)?.trim_start_matches('\u{feff}'),
        ))
    }
}

fn item_properties<'a>(id: &str, schemas: impl IntoIterator<Item = &'a str>) -> Vec<u8> {
    let mut xml = format!(
        r#"<ds:datastoreItem xmlns:ds="{DATASTORE}" ds:itemID="{}"><ds:schemaRefs>"#,
        escape_attr(id)
    );
    for ns in schemas {
        xml.push_str(&format!(r#"<ds:schemaRef ds:uri="{}"/>"#, escape_attr(ns)));
    }
    xml.push_str("</ds:schemaRefs></ds:datastoreItem>");
    xml.into_bytes()
}

fn derived_properties(
    content: &[u8],
    values: &BTreeMap<&str, Option<&str>>,
) -> Result<(Item, Vec<String>)> {
    let xml = xml_text(content)?;
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    let source_schema = root
        .children()
        .find(|n| {
            n.has_tag_name((XSD, "schema"))
                && n.attribute("targetNamespace") == Some(PROPERTIES)
                && n.attribute((ATTRIBUTES, "root")) == Some("true")
        })
        .context("missing document property root schema")?;
    let declaration = source_schema
        .children()
        .find(|n| n.has_tag_name((XSD, "element")) && n.attribute("name") == Some("properties"))
        .context("missing properties declaration")?;
    let management = declaration
        .descendants()
        .find(|n| {
            n.has_tag_name((XSD, "element")) && n.attribute("name") == Some("documentManagement")
        })
        .context("missing documentManagement declaration")?;
    let fields = management
        .descendants()
        .find(|n| n.has_tag_name((XSD, "all")))
        .context("missing documentManagement field set")?;
    let mut references = BTreeSet::new();
    for field in fields
        .children()
        .filter(|n| n.has_tag_name((XSD, "element")))
    {
        let (prefix, name) = field
            .attribute("ref")
            .and_then(|r| r.split_once(':'))
            .context("unqualified documentManagement field reference")?;
        let uri = field
            .lookup_namespace_uri(Some(prefix))
            .context("unbound field namespace")?;
        ensure!(
            references.insert((uri, name)),
            "duplicate documentManagement field"
        );
    }
    ensure!(!references.is_empty(), "empty documentManagement field set");
    let mut data =
        format!(r#"<p:properties xmlns:p="{PROPERTIES}" xmlns:xsi="{XSI}"><documentManagement>"#);
    let mut namespaces = BTreeSet::from([PROPERTIES.to_owned()]);
    let mut routed = Vec::new();
    // The fixed reference emits declarations in source schema order.
    for schema in root.children().filter(|n| n.has_tag_name((XSD, "schema"))) {
        let Some(uri) = schema.attribute("targetNamespace") else {
            continue;
        };
        for field in schema
            .children()
            .filter(|n| n.has_tag_name((XSD, "element")))
        {
            let Some(name) = field.attribute("name") else {
                continue;
            };
            if !references.remove(&(uri, name)) {
                continue;
            }
            let internal = field
                .attribute((ATTRIBUTES, "internalName"))
                .context("missing internal property name")?;
            let value = values
                .get(internal)
                .map(|value| value.context("unqualified source value for documentManagement"))
                .transpose()?;
            append_property(&mut data, field, uri, name, value)?;
            namespaces.insert(uri.to_owned());
            routed.push(internal.to_owned());
        }
    }
    ensure!(
        references.is_empty(),
        "unbound documentManagement declaration"
    );
    data.push_str("</documentManagement></p:properties>");
    Ok((
        Item {
            data: data.into_bytes(),
            properties: item_properties(
                GENERATED_PROPERTIES_ID,
                namespaces.iter().map(String::as_str),
            ),
            root: (PROPERTIES.to_owned(), "properties".to_owned()),
            id: GENERATED_PROPERTIES_ID.to_owned(),
        },
        routed,
    ))
}

fn append_property(
    out: &mut String,
    field: Node<'_, '_>,
    uri: &str,
    name: &str,
    value: Option<&str>,
) -> Result<()> {
    ensure!(
        name.as_bytes().split_first().is_some_and(|(first, rest)| {
            (first.is_ascii_alphabetic() || *first == b'_')
                && rest
                    .iter()
                    .all(|b| b.is_ascii_alphanumeric() || matches!(*b, b'_' | b'-' | b'.'))
        }),
        "unqualified documentManagement XML name"
    );
    ensure!(
        !uri.is_empty() && field.attribute((ATTRIBUTES, "default")).is_none(),
        "unqualified documentManagement namespace or default value"
    );
    let ns = escape_attr(uri);
    if let Some(text) = value.filter(|value| !value.is_empty()) {
        write!(
            out,
            r#"<{name} xmlns="{ns}">{}</{name}>"#,
            escape_text(text).replace('\r', "&#xD;")
        )?;
    } else {
        ensure!(
            field.attribute("nillable") == Some("true"),
            "missing required documentManagement value"
        );
        write!(out, r#"<{name} xmlns="{ns}" xsi:nil="true"/>"#)?;
    }
    Ok(())
}
