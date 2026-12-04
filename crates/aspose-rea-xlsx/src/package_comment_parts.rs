use crate::{escape_attr, part_text, relationships_part_path, Part, XlsxEditor, OFFICE_REL_NS};
use anyhow::{ensure, Context, Result};
use std::collections::BTreeSet;

const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";

pub(crate) fn append(editor: &mut XlsxEditor, name: &str, bytes: Vec<u8>) -> Result<()> {
    ensure!(
        !editor.parts.iter().any(|p| p.name == name),
        "refusing existing comment part {name}"
    );
    editor.parts.push(Part {
        name: name.to_owned(),
        bytes,
        compression: zip::CompressionMethod::Deflated,
        is_dir: false,
    });
    Ok(())
}

pub(crate) fn relation(
    editor: &mut XlsxEditor,
    owner: &str,
    kind: &str,
    target: &str,
) -> Result<String> {
    let path = relationships_part_path(owner);
    let current = editor
        .parts
        .iter()
        .find(|p| p.name == path)
        .map(|p| String::from_utf8(p.bytes.clone()))
        .transpose()?;
    let mut ids = BTreeSet::new();
    if let Some(xml) = &current {
        let doc = roxmltree::Document::parse(xml)?;
        ensure!(
            doc.root_element().has_tag_name((PACKAGE, "Relationships")),
            "comment relationship root"
        );
        for n in doc.root_element().children().filter(|n| n.is_element()) {
            ensure!(
                n.has_tag_name((PACKAGE, "Relationship")),
                "unknown relationship node"
            );
            ensure!(
                ids.insert(
                    n.attribute("Id")
                        .context("relationship Id missing")?
                        .to_owned()
                ),
                "duplicate relationship Id"
            );
            ensure!(
                n.attribute("Type") != Some(format!("{OFFICE_REL_NS}/{kind}").as_str())
                    || (kind == "ctrlProp" && n.attribute("Target") != Some(target)),
                "refusing existing comment relationship"
            );
        }
    }
    let next = (1usize..)
        .find(|i| !ids.contains(&format!("rId{i}")))
        .context("comment relationship allocation overflow")?;
    let rid = format!("rId{next}");
    let mark=format!("<Relationship xmlns=\"{PACKAGE}\" Id=\"{rid}\" Type=\"{OFFICE_REL_NS}/{kind}\" Target=\"{}\"/>",escape_attr(target));
    if let Some(xml) = current {
        editor.set_part_text(
            &path,
            &crate::insert_child_ordered(&xml, "Relationships", &mark, None, &["Relationship"])?,
        )?;
    } else {
        append(
            editor,
            &path,
            format!("<Relationships xmlns=\"{PACKAGE}\">{mark}</Relationships>").into_bytes(),
        )?;
    }
    Ok(rid)
}

pub(crate) fn content_type(
    editor: &mut XlsxEditor,
    kind: &str,
    key: &str,
    value: &str,
    content: &str,
) -> Result<()> {
    let xml = part_text(&editor.parts, "[Content_Types].xml")?;
    let doc = roxmltree::Document::parse(&xml)?;
    ensure!(
        doc.root_element().has_tag_name((CONTENT, "Types")),
        "comment content types root"
    );
    let matches = doc
        .root_element()
        .children()
        .filter(|n| n.has_tag_name((CONTENT, kind)) && n.attribute(key) == Some(value))
        .collect::<Vec<_>>();
    ensure!(matches.len() <= 1, "duplicate comment content type");
    if let Some(n) = matches.first() {
        ensure!(
            n.attribute("ContentType") == Some(content),
            "conflicting comment content type"
        );
    } else {
        let mark = format!(
            "<{kind} xmlns=\"{CONTENT}\" {key}=\"{}\" ContentType=\"{content}\"/>",
            escape_attr(value)
        );
        let updated =
            crate::insert_child_ordered(&xml, "Types", &mark, None, &["Default", "Override"])?;
        editor.set_part_text("[Content_Types].xml", &updated)?;
    }
    Ok(())
}
