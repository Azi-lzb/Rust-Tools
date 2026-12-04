//! Remap copied style records while leaving the original target indices in place.

use crate::{
    append_style_entry, escape_attr, insert_child_ordered,
    xlsx_differential_styles::qualified_prefix,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const STYLES_ORDER: &[&str] = &[
    "numFmts",
    "fonts",
    "fills",
    "borders",
    "cellStyleXfs",
    "cellXfs",
    "cellStyles",
    "dxfs",
    "tableStyles",
    "colors",
    "extLst",
];
const THEME_COLOR_SLOTS: [&str; 12] = [
    "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];
const ATOMS: [(&str, &str, &str); 3] = [
    ("fontId", "fonts", "font"),
    ("fillId", "fills", "fill"),
    ("borderId", "borders", "border"),
];

/// Append the dependencies of the selected source cell XFs and return their new indices.
/// Existing target style rows and IDs are left in place. The caller validates the theme
/// context with validate_import_worker_style_environment before publishing the package.
pub(crate) fn import_worker_styles(
    source_xml: &str,
    target_xml: &str,
    used: &BTreeSet<usize>,
    static_basic: bool,
) -> Result<(String, BTreeMap<usize, usize>)> {
    let source_doc = Document::parse(source_xml).context("parse source workbook styles")?;
    let source = styles_root(&source_doc)?;
    let target_doc = Document::parse(target_xml).context("parse target workbook styles")?;
    styles_root(&target_doc)?;
    let mut merge = Merge {
        source,
        target: target_xml.to_owned(),
        remapped: BTreeMap::new(),
        formats: BTreeMap::new(),
    };
    let mut cell_styles = BTreeMap::new();
    for &index in used {
        let source_xf = record(source, "cellXfs", "xf", index)?;
        let index_out = if static_basic {
            merge.copy_static_basic_xf(source_xf)?
        } else {
            merge.copy_xf(source_xf, "cellXfs", true)?
        };
        cell_styles.insert(index, index_out);
    }
    Ok((merge.target, cell_styles))
}

struct Merge<'a, 'input> {
    source: Node<'a, 'input>,
    target: String,
    remapped: BTreeMap<(&'static str, usize), usize>,
    formats: BTreeMap<usize, usize>,
}

impl Merge<'_, '_> {
    fn copy_xf(&mut self, source_xf: Node<'_, '_>, table: &str, is_cell: bool) -> Result<usize> {
        let mut attributes = BTreeMap::new();
        let source_num_fmt = style_index(source_xf, "numFmtId")?.unwrap_or(0);
        let target_num_fmt = self.copy_format(source_num_fmt)?;
        attributes.insert("numFmtId", target_num_fmt.to_string());
        for atom in ATOMS {
            let mapped = self.copy_atom(source_xf, atom)?;
            attributes.insert(atom.0, mapped.to_string());
        }
        if let Some(base_index) = style_index(source_xf, "xfId")? {
            ensure!(
                is_cell,
                "nested base styles are unsupported in imported format"
            );
            let key = ("cellStyleXfs", base_index);
            let base = if let Some(index) = self.remapped.get(&key) {
                *index
            } else {
                let base_source = record(self.source, "cellStyleXfs", "xf", base_index)?;
                let index = self.copy_xf(base_source, "cellStyleXfs", false)?;
                self.remapped.insert(key, index);
                index
            };
            attributes.insert("xfId", base.to_string());
        }
        install_record(&mut self.target, table, "xf", source_xf, &attributes)
    }

    fn copy_atom(
        &mut self,
        source_xf: Node<'_, '_>,
        atom: (&str, &'static str, &str),
    ) -> Result<usize> {
        let (attribute, section, tag) = atom;
        let source_index = style_index(source_xf, attribute)?.unwrap_or(0);
        let key = (section, source_index);
        if let Some(&index) = self.remapped.get(&key) {
            return Ok(index);
        }
        let dependency = record(self.source, section, tag, source_index)?;
        let index = install_record(&mut self.target, section, tag, dependency, &BTreeMap::new())?;
        self.remapped.insert(key, index);
        Ok(index)
    }

    fn copy_static_basic_xf(&mut self, source_xf: Node<'_, '_>) -> Result<usize> {
        let format = self.copy_format(style_index(source_xf, "numFmtId")?.unwrap_or(0))?;
        let font = self.copy_atom(source_xf, ATOMS[0])?;
        let fill = self.copy_atom(source_xf, ATOMS[1])?;
        let apply_fields = [
            "applyNumberFormat",
            "applyFont",
            "applyFill",
            "applyAlignment",
        ];
        let mut attributes = BTreeMap::from([
            ("numFmtId", format.to_string()),
            ("fontId", font.to_string()),
            ("fillId", fill.to_string()),
        ]);
        for field in apply_fields {
            if let Some(value) = source_xf.attribute(field) {
                attributes.insert(field, value.to_owned());
            }
        }
        let mut alignment = source_xf
            .children()
            .filter(|node| node.has_tag_name((MAIN, "alignment")));
        let source_alignment = alignment.next();
        ensure!(
            alignment.next().is_none(),
            "duplicate alignment in imported basic style"
        );

        let before = Document::parse(&self.target).context("parse target basic style scaffold")?;
        let target = styles_root(&before)?;
        let default = record(target, "cellXfs", "xf", 0)?;
        let prefix = qualified_prefix(&self.target, default)?;
        let target_children = default.children().filter(Node::is_element);
        let inherited = target_children.filter(|node| !node.has_tag_name((MAIN, "alignment")));
        let mut rendered = String::new();
        render_style_node(
            default,
            &prefix,
            &attributes,
            &apply_fields,
            source_alignment.into_iter().chain(inherited),
            &mut rendered,
        )?;
        install_rendered(&mut self.target, "cellXfs", "xf", &rendered, &prefix)
    }
    fn copy_format(&mut self, index: usize) -> Result<usize> {
        if let Some(&mapped) = self.formats.get(&index) {
            return Ok(mapped);
        }
        let definitions = number_formats(self.source)?;
        let doc = Document::parse(&self.target).context("parse target number formats")?;
        let target = styles_root(&doc)?;
        let existing = number_formats(target)?;
        if index < 164 {
            ensure!(
                !definitions.contains_key(&index) && !existing.contains_key(&index),
                "custom definition for built-in number format {index}"
            );
            return Ok(index);
        }
        let code = *definitions
            .get(&index)
            .with_context(|| format!("source has no custom number format {index}"))?;
        let target_id = if let Some((same_id, _)) = existing
            .iter()
            .find(|(id, existing_code)| **id >= 164 && **existing_code == code)
        {
            *same_id
        } else {
            let mut occupied: BTreeSet<usize> = existing.keys().copied().collect();
            for table in ["cellStyleXfs", "cellXfs"] {
                for xf in records(target, table, "xf")? {
                    if let Some(id) = style_index(xf, "numFmtId")? {
                        occupied.insert(id);
                    }
                }
            }
            let id = (164..=usize::from(u16::MAX))
                .find(|id| !occupied.contains(id))
                .context("no unused custom number format ID")?;
            let table = section(target, "numFmts")?;
            let prefix = qualified_prefix(&self.target, table.unwrap_or(target))?;
            let entry = format!(
                "<{prefix}numFmt numFmtId=\"{id}\" formatCode=\"{}\"/>",
                attribute_value(code)
            );
            let changed = if table.is_some() {
                append_style_entry(&self.target, "numFmts", "numFmt", &entry)?
            } else {
                let container = format!("<{prefix}numFmts count=\"1\">{entry}</{prefix}numFmts>");
                insert_child_ordered(&self.target, "styleSheet", &container, None, STYLES_ORDER)?
            };
            self.target = changed;
            id
        };
        self.formats.insert(index, target_id);
        Ok(target_id)
    }
}

fn styles_root<'a, 'input>(document: &'a Document<'input>) -> Result<Node<'a, 'input>> {
    let root = document.root_element();
    ensure!(
        root.has_tag_name((MAIN, "styleSheet")),
        "unsupported worksheet style namespace"
    );
    Ok(root)
}

fn section<'a, 'input>(root: Node<'a, 'input>, name: &str) -> Result<Option<Node<'a, 'input>>> {
    let mut sections = root
        .children()
        .filter(|node| node.has_tag_name((MAIN, name)));
    let first = sections.next();
    ensure!(sections.next().is_none(), "duplicate style table {name}");
    Ok(first)
}

fn records<'a, 'input>(
    root: Node<'a, 'input>,
    table: &str,
    tag: &str,
) -> Result<Vec<Node<'a, 'input>>> {
    let Some(table_node) = section(root, table)? else {
        return Ok(Vec::new());
    };
    let members: Vec<_> = table_node.children().filter(Node::is_element).collect();
    ensure!(
        members.iter().all(|node| node.has_tag_name((MAIN, tag))),
        "unknown record in style table {table}"
    );
    if let Some(count) = style_index(table_node, "count")? {
        ensure!(count == members.len(), "stale count in style table {table}");
    }
    Ok(members)
}

fn record<'a, 'input>(
    root: Node<'a, 'input>,
    table: &str,
    tag: &str,
    index: usize,
) -> Result<Node<'a, 'input>> {
    records(root, table, tag)?
        .get(index)
        .copied()
        .with_context(|| format!("missing record {index} in style table {table}"))
}

fn style_index(node: Node<'_, '_>, attr: &str) -> Result<Option<usize>> {
    node.attribute(attr)
        .map(|value| {
            value
                .parse()
                .with_context(|| format!("invalid style {attr} {value:?}"))
        })
        .transpose()
}

fn number_formats<'a, 'input>(root: Node<'a, 'input>) -> Result<BTreeMap<usize, &'a str>> {
    let mut formats = BTreeMap::new();
    for item in records(root, "numFmts", "numFmt")? {
        let id = style_index(item, "numFmtId")?.context("custom number format ID missing")?;
        let code = item
            .attribute("formatCode")
            .context("custom number format code missing")?;
        ensure!(
            !code.is_empty() && formats.insert(id, code).is_none(),
            "empty or duplicate number format ID {id}"
        );
        ensure!(
            item.attributes().len() == 2 && !item.children().any(|child| child.is_element()),
            "unsupported custom number format metadata"
        );
    }
    Ok(formats)
}

fn install_record(
    target_xml: &mut String,
    table: &str,
    tag: &str,
    record_to_copy: Node<'_, '_>,
    replacements: &BTreeMap<&str, String>,
) -> Result<usize> {
    let doc = Document::parse(target_xml).context("parse target style table before append")?;
    let root = styles_root(&doc)?;
    let table_node = section(root, table)?.with_context(|| format!("target has no {table}"))?;
    let prefix = qualified_prefix(target_xml, table_node)?;
    let mut copy = String::new();
    render_style_record(record_to_copy, &prefix, replacements, &mut copy)?;
    install_rendered(target_xml, table, tag, &copy, &prefix)
}

fn install_rendered(
    target_xml: &mut String,
    table: &str,
    tag: &str,
    copy: &str,
    prefix: &str,
) -> Result<usize> {
    let doc = Document::parse(target_xml).context("parse target style records before append")?;
    let root = styles_root(&doc)?;
    let target = records(root, table, tag)?;
    for (index, value) in target.iter().enumerate() {
        let mut old = String::new();
        if render_style_record(*value, prefix, &BTreeMap::new(), &mut old).is_ok() && old == copy {
            return Ok(index);
        }
    }
    let index = target.len();
    *target_xml = append_style_entry(target_xml, table, tag, copy)?;
    Ok(index)
}

fn render_style_record(
    node: Node<'_, '_>,
    prefix: &str,
    replacements: &BTreeMap<&str, String>,
    output: &mut String,
) -> Result<()> {
    render_style_node(
        node,
        prefix,
        replacements,
        &[],
        node.children().filter(Node::is_element),
        output,
    )
}

fn render_style_node<'a, 'input: 'a>(
    node: Node<'_, '_>,
    prefix: &str,
    replacements: &BTreeMap<&str, String>,
    excluded_attributes: &[&str],
    children: impl Iterator<Item = Node<'a, 'input>>,
    output: &mut String,
) -> Result<()> {
    let name = node.tag_name().name();
    ensure!(
        node.tag_name().namespace() == Some(MAIN)
            && !matches!(name, "extLst" | "AlternateContent")
            && node.attributes().all(|attr| attr.namespace().is_none()),
        "unsupported markup in imported style field {name}"
    );
    ensure!(
        node.children()
            .all(|child| child.is_element()
                || child.text().is_none_or(|text| text.trim().is_empty())),
        "unexpected text in imported style field {name}"
    );
    output.push('<');
    output.push_str(prefix);
    output.push_str(name);
    let attributes: BTreeMap<_, _> = node
        .attributes()
        .filter(|attr| !excluded_attributes.contains(&attr.name()))
        .map(|attr| (attr.name(), attr.value()))
        .chain(
            replacements
                .iter()
                .map(|(key, value)| (*key, value.as_str())),
        )
        .collect();
    for (key, value) in attributes {
        output.push(' ');
        output.push_str(key);
        output.push_str("=\"");
        output.push_str(&attribute_value(value));
        output.push('"');
    }
    let mut children = children.peekable();
    if children.peek().is_none() {
        output.push_str("/>");
    } else {
        output.push('>');
        for child in children {
            render_style_record(child, prefix, &BTreeMap::new(), output)?;
        }
        output.push_str("</");
        output.push_str(prefix);
        output.push_str(name);
        output.push('>');
    }
    Ok(())
}
fn attribute_value(value: &str) -> String {
    escape_attr(value)
        .replace('\t', "&#x9;")
        .replace('\n', "&#xA;")
        .replace('\r', "&#xD;")
}

/// A style's theme references are interpreted within a workbook. For a normal
/// import, a used palette or font slot must have equivalent meaning in both
/// workbooks. A caller may explicitly request the destination theme instead.
pub(crate) fn validate_import_worker_style_environment(
    source_styles: &str,
    target_styles: &str,
    used: &BTreeSet<usize>,
    source_theme: Option<&str>,
    target_theme: Option<&str>,
    use_target_theme: bool,
) -> Result<()> {
    let source_doc = Document::parse(source_styles).context("parse source style environment")?;
    let source = styles_root(&source_doc)?;
    let target_doc = Document::parse(target_styles).context("parse target style environment")?;
    let target = styles_root(&target_doc)?;
    let mut formats = BTreeSet::new();
    for &index in used {
        let cell = record(source, "cellXfs", "xf", index)?;
        formats.insert(cell.range().start);
        if let Some(base) = style_index(cell, "xfId")? {
            let format = record(source, "cellStyleXfs", "xf", base)?;
            formats.insert(format.range().start);
        }
    }
    let mut color_slots = BTreeSet::new();
    let mut theme_fonts = BTreeSet::new();
    let mut indexed = BTreeSet::new();
    let tree = source
        .descendants()
        .filter(|node| node.has_tag_name((MAIN, "xf")));
    for xf in tree.filter(|node| formats.contains(&node.range().start)) {
        for (attribute, section, tag) in ATOMS {
            let index = style_index(xf, attribute)?.unwrap_or(0);
            let style = record(source, section, tag, index)?;
            for element in style.descendants().filter(Node::is_element) {
                if let Some(index) = style_index(element, "indexed")? {
                    indexed.insert(index);
                }
                if let Some(slot) = style_index(element, "theme")? {
                    ensure!(
                        THEME_COLOR_SLOTS.get(slot).is_some(),
                        "unqualified theme color slot {slot} in import"
                    );
                    color_slots.insert(slot);
                }
                if element.has_tag_name((MAIN, "scheme")) {
                    let table = match element.attribute("val") {
                        Some("none") => continue,
                        Some("minor") => "minorFont",
                        Some("major") => "majorFont",
                        other => {
                            anyhow::bail!("unqualified theme font scheme in import: {other:?}")
                        }
                    };
                    let font = style
                        .children()
                        .find(|child| child.has_tag_name((MAIN, "name")))
                        .and_then(|child| child.attribute("val"))
                        .context("theme font does not specify an explicit family")?;
                    theme_fonts.insert((table, font));
                }
            }
        }
    }
    for i in indexed {
        let source_color = indexed_color(source, i)?;
        let target_color = indexed_color(target, i)?;
        ensure!(
            source_color == target_color,
            "indexed color {i} differs during import"
        );
    }
    if (!color_slots.is_empty() || !theme_fonts.is_empty())
        && (source_theme != target_theme || use_target_theme)
    {
        let src_doc = Document::parse(source_theme.context("missing source style theme")?)?;
        let dst_doc = Document::parse(target_theme.context("missing target style theme")?)?;
        for slot in color_slots {
            let name = THEME_COLOR_SLOTS[slot];
            let from = palette_color(src_doc.root_element(), name)?;
            let to = palette_color(dst_doc.root_element(), name)?;
            ensure!(
                use_target_theme || from == to,
                "theme color slot {slot} ({name}) differs during import"
            );
        }
        for (table, family) in theme_fonts {
            let src = theme_font(src_doc.root_element(), table)?;
            let dst = theme_font(dst_doc.root_element(), table)?;
            ensure!(
                use_target_theme || src == dst,
                "{table} theme families differ during import"
            );
            ensure!(
                use_target_theme || family == src[0],
                "{table} theme family does not match its explicit imported font"
            );
        }
    }
    Ok(())
}
fn indexed_color<'a, 'input>(root: Node<'a, 'input>, index: usize) -> Result<Option<&'a str>> {
    let named = section(root, "colors")?.and_then(|node| {
        node.children()
            .find(|child| child.has_tag_name((MAIN, "indexedColors")))
    });
    let Some(colors) = named else {
        return Ok(None);
    };
    let value = colors
        .children()
        .filter(|child| child.has_tag_name((MAIN, "rgbColor")))
        .nth(index)
        .and_then(|child| child.attribute("rgb"))
        .with_context(|| format!("unknown indexed style color {index}"))?;
    Ok(Some(value))
}

fn palette_color<'a, 'input>(
    root: Node<'a, 'input>,
    name: &str,
) -> Result<(&'a str, BTreeMap<&'a str, &'a str>)> {
    let slot = theme_entry(root, "clrScheme", name)?;
    let mut colors = slot.children().filter(Node::is_element);
    let entry = colors
        .next()
        .with_context(|| format!("missing theme color {name}"))?;
    ensure!(
        colors.next().is_none()
            && entry.tag_name().namespace() == Some(DRAWING)
            && !entry.children().any(|child| child.is_element())
            && entry
                .attributes()
                .all(|attribute| attribute.namespace().is_none()),
        "unsupported theme color {name} representation"
    );
    let valid_rgb =
        |value: &str| value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit());
    let tag = entry.tag_name().name();
    let valid = match tag {
        "srgbClr" => entry.attributes().len() == 1 && entry.attribute("val").is_some_and(valid_rgb),
        "sysClr" => {
            entry.attributes().len() == 2
                && entry.attribute("val").is_some_and(|name| !name.is_empty())
                && entry.attribute("lastClr").is_some_and(valid_rgb)
        }
        _ => false,
    };
    ensure!(valid, "unqualified theme color {name} representation");
    Ok((
        tag,
        entry
            .attributes()
            .map(|attribute| (attribute.name(), attribute.value()))
            .collect(),
    ))
}

fn theme_font<'a, 'input>(root: Node<'a, 'input>, table: &str) -> Result<[&'a str; 3]> {
    let record = theme_entry(root, "fontScheme", table)?;
    let family = |key| {
        record
            .children()
            .find(|node| node.has_tag_name((DRAWING, key)))
            .and_then(|node| node.attribute("typeface"))
            .with_context(|| format!("missing {table} theme font {key}"))
    };
    Ok([family("latin")?, family("ea")?, family("cs")?])
}
fn theme_entry<'a, 'input>(
    root: Node<'a, 'input>,
    table: &str,
    key: &str,
) -> Result<Node<'a, 'input>> {
    ensure!(root.has_tag_name((DRAWING, "theme")), "invalid theme root");
    let base = root
        .children()
        .find(|node| node.has_tag_name((DRAWING, "themeElements")));
    let item = base
        .and_then(|node| {
            node.children()
                .find(|child| child.has_tag_name((DRAWING, table)))
        })
        .and_then(|node| {
            node.children()
                .find(|child| child.has_tag_name((DRAWING, key)))
        });
    item.with_context(|| format!("theme has no {table}/{key}"))
}
