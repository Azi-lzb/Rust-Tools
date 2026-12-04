//! Legacy STYLE/XF relationships, apply flags and protection. Public layouts
//! and frozen Aspose .NET requests are the implementation's evidence; no SDK source.
use crate::biff_records::{BiffWorkbook, NamedStyleSpec, WorkbookStyles, XfSpec};
use crate::escape_attr;
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};

const SLICER_STYLES_URI: &str = "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}";
const SLICER_STYLES_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const TIMELINE_STYLES_URI: &str = "{9260A510-F301-46a8-8635-F512D64BE5F5}";
const TIMELINE_STYLES_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

/// Render the workbook-global Boolean XFProps measured against Aspose .NET.
fn global_dxf_boolean_xml(record: &[u8]) -> Result<String> {
    // 12-byte FrtHeader, DXF flags, XFProps (reserved word and count),
    // followed by five-byte XFProp records for the supported Boolean types.
    ensure!(
        record.len() >= 18 && record[..2] == [0x8d, 0x08] && record[2..16] == [0; 14],
        "unqualified global DXF header or length"
    );
    let count = usize::from(u16::from_le_bytes([record[16], record[17]]));
    ensure!(
        record.len() == 18 + count * 5,
        "global DXF property layout outside the measured Boolean cases"
    );
    let mut values = BTreeMap::new();
    for prop in record[18..].chunks_exact(5) {
        let kind = u16::from_le_bytes([prop[0], prop[1]]);
        ensure!(
            prop[2..4] == [5, 0] && prop[4] <= 1,
            "invalid global DXF Boolean property"
        );
        match kind {
            0x14 | 0x16 | 0x1c | 0x1d | 0x2c => {
                values.insert(kind, prop[4]);
            }
            // The measured output leaves these properties out of the row.
            0x17 | 0x1e..=0x21 | 0x2b => {}
            _ => anyhow::bail!("unqualified global DXF Boolean property {kind:#06x}"),
        }
    }

    let mut row = String::new();
    if values.contains_key(&0x1c) || values.contains_key(&0x1d) {
        row.push_str("<font>");
        for (kind, tag) in [(0x1c, "i"), (0x1d, "strike")] {
            if let Some(&value) = values.get(&kind) {
                let attribute = if value == 0 { r#" val="0""# } else { "" };
                row.push_str(&format!("<{tag}{attribute}/>"));
            }
        }
        row.push_str("</font>");
    }
    if values.contains_key(&0x14) || values.contains_key(&0x16) {
        row.push_str("<alignment");
        for (kind, attribute) in [(0x14, "wrapText"), (0x16, "shrinkToFit")] {
            if let Some(value) = values.get(&kind) {
                row.push_str(&format!(r#" {attribute}="{value}""#));
            }
        }
        row.push_str("/>");
    }
    if values.contains_key(&0x2c) {
        // Both values of hidden, with or without locked, give this projection.
        row.push_str(r#"<protection locked="0" hidden="1"/>"#);
    }
    if row.is_empty() {
        return Ok("<dxf/>".into());
    }
    Ok(format!("<dxf>{row}</dxf>"))
}

fn differential_color(body: &[u8]) -> Result<String> {
    ensure!(body.len() == 8 && body[0] & 1 != 0, "invalid XFPropColor");
    let tint = i16::from_le_bytes([body[2], body[3]]);
    let slot = body[1];
    let color = match body[0] >> 1 {
        0 => r#"auto="1""#.into(),
        1 if slot == 64 => r#"auto="1""#.into(),
        1 if slot <= 63 => format!(r#"indexed="{slot}""#),
        3 if slot <= 11 => format!(r#"theme="{slot}""#),
        kind => anyhow::bail!("unmeasured XFPropColor type {kind} or index {slot}"),
    };
    Ok(format!(
        "{color}{}",
        crate::xls_xfext_conversion::differential_tint_attribute(tint)?
    ))
}

fn global_dxf_background_xml(record: &[u8]) -> Result<String> {
    let count = u16::from_le_bytes(record[16..18].try_into()?);
    let mut data = &record[18..];
    let mut props = BTreeMap::new();
    for _ in 0..count {
        let header = data
            .get(..4)
            .context("truncated global DXF property header")?;
        let kind = u16::from_le_bytes(header[0..2].try_into()?);
        let size = usize::from(u16::from_le_bytes(header[2..4].try_into()?));
        let body = data
            .get(4..size)
            .context("invalid global DXF property size")?;
        match (kind, body) {
            (0x02 | 0x05, [_, _, _, _, _, _, _, _])
            | (0x06..=0x09, [_, _, _, _, _, _, _, _, 0 | 1, 0])
            | (0x19, [0xbc, 2])
            | (0x1c, [0 | 1])
            | (0x20 | 0x21 | 0x25, [0]) => {}
            _ => anyhow::bail!("unmeasured background global DXF property {kind:#06x}"),
        }
        ensure!(
            props.insert(kind, body).is_none(),
            "duplicate background global DXF property"
        );
        data = &data[size..];
    }
    ensure!(data.is_empty(), "trailing global DXF property bytes");
    let background = props.get(&2).context("missing global DXF background")?;
    let mut xml = String::from("<dxf>");
    if props.contains_key(&0x19) || props.contains_key(&0x1c) || props.contains_key(&5) {
        xml.push_str("<font>");
        if props.contains_key(&0x19) {
            xml.push_str("<b/>");
        }
        if let Some(value) = props.get(&0x1c) {
            xml.push_str(if value[0] == 0 {
                r#"<i val="0"/>"#
            } else {
                "<i/>"
            });
        }
        if let Some(body) = props.get(&5) {
            xml.push_str(&format!("<color {}/>", differential_color(body)?));
        }
        xml.push_str("</font>");
    }
    xml.push_str(&format!(
        "<fill><patternFill><bgColor {}/></patternFill></fill>",
        differential_color(background)?
    ));
    if (6..=9).any(|kind| props.contains_key(&kind)) {
        xml.push_str("<border>");
        for (kind, tag) in [(8, "left"), (9, "right"), (6, "top"), (7, "bottom")] {
            if let Some(body) = props.get(&kind) {
                if body[8] == 0 {
                    xml.push_str(&format!("<{tag}/>"));
                } else {
                    xml.push_str(&format!(
                        r#"<{tag} style="thin"><color {}/></{tag}>"#,
                        differential_color(&body[..8])?
                    ));
                }
            }
        }
        xml.push_str("</border>");
    } else {
        xml.push_str("<border/>");
    }
    xml.push_str("</dxf>");
    Ok(xml)
}

fn global_dxf_xml(record: &[u8]) -> Result<String> {
    ensure!(
        record.len() >= 18
            && record[..12] == [0x8d, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]
            && record[14..16] == [0, 0],
        "unqualified global DXF header or length"
    );
    match record[12..14] {
        [0, 0] => global_dxf_boolean_xml(record),
        [3, 0] => global_dxf_background_xml(record),
        _ => anyhow::bail!("unqualified global DXF flags"),
    }
}

pub(crate) fn apply_global_differential_formats(
    xml: String,
    source: &BiffWorkbook,
) -> Result<String> {
    let records = &source.styles.differential_formats;
    if (records.is_empty() && source.has_inline_cf_records)
        || source.has_sheet_dxf_consumer_records
        || table_style_default_names(&source.styles.table_style_records).is_err()
    {
        if !records.is_empty() {
            eprintln!(
                "global-dxf-conversion source={} written=0 fidelity=PARTIAL: mixed DXF index mapping is unqualified",
                records.len()
            );
        }
        return Ok(xml);
    }
    let mut replacement = String::new();
    if !records.is_empty() {
        replacement = format!(r#"<dxfs count="{}">"#, records.len());
        // DXFId is positional. Keep duplicate rows and only replace the
        // placeholder once every record has been mapped.
        for (index, record) in records.iter().enumerate() {
            let fragment = match global_dxf_xml(record) {
                Ok(fragment) => fragment,
                Err(error) => {
                    eprintln!(
                        "global-dxf-conversion source={} written=0 fidelity=PARTIAL: DXF index {index}: {error}",
                        records.len()
                    );
                    return Ok(xml);
                }
            };
            replacement.push_str(&fragment);
        }
        replacement.push_str("</dxfs>");
    }
    let document = Document::parse(&xml).context("parse stylesheet for global DXFs")?;
    let mut tables = document
        .root_element()
        .children()
        .filter(|node| node.has_tag_name((crate::MAIN_NS, "dxfs")));
    if let Some(table) = tables.next() {
        if tables.next().is_none() && &xml[table.range()] == r#"<dxfs count="0"/>"# {
            return Ok(super::replace_range(&xml, table.range(), &replacement));
        }
    }
    if !records.is_empty() {
        eprintln!(
            "global-dxf-conversion source={} written=0 fidelity=PARTIAL: writer DXF placeholder is missing or differs",
            records.len()
        );
    }
    Ok(xml)
}

/// Map the default names from MS-XLS §2.4.322 for the observed built-in-only case.
fn table_style_default_names(records: &[(u16, Vec<u8>)]) -> Result<Option<(String, String)>> {
    let [(0x088E, data)] = records else {
        ensure!(
            records.is_empty(),
            "custom or duplicate table style records"
        );
        return Ok(None);
    };
    ensure!(
        data.len() >= 20 && data[..2] == [0x8e, 0x08],
        "invalid TableStyles header"
    );
    let count = u32::from_le_bytes(data[12..16].try_into()?);
    ensure!(count == 144, "unqualified TableStyles total {count}");
    let table_len = usize::from(u16::from_le_bytes(data[16..18].try_into()?));
    let pivot_len = usize::from(u16::from_le_bytes(data[18..20].try_into()?));
    ensure!(
        (1..=255).contains(&table_len)
            && (1..=255).contains(&pivot_len)
            && data.len() == 20 + 2 * (table_len + pivot_len),
        "unqualified TableStyles name lengths"
    );
    let read_name = |data: &[u8]| -> Result<String> {
        let name = String::from_utf16(
            &data
                .chunks_exact(2)
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect::<Vec<_>>(),
        )?;
        ensure!(
            !name.chars().any(char::is_control),
            "invalid table style name"
        );
        Ok(name)
    };
    let split = 20 + 2 * table_len;
    Ok(Some((
        read_name(&data[20..split])?,
        read_name(&data[split..])?,
    )))
}

pub(crate) fn apply_table_style_defaults(xml: String, styles: &WorkbookStyles) -> Result<String> {
    let names = match table_style_default_names(&styles.table_style_records) {
        Ok(names) => names,
        Err(error) => {
            eprintln!("table-style-conversion fidelity=PARTIAL: {error}");
            return Ok(xml);
        }
    };
    let doc =
        Document::parse(&xml).context("parse generated stylesheet for table style defaults")?;
    let root = doc.root_element();
    let Some(generated) = root
        .children()
        .find(|node| node.has_tag_name((crate::MAIN_NS, "tableStyles")))
    else {
        if names.is_some() {
            eprintln!("table-style-conversion fidelity=PARTIAL: writer tableStyles missing");
        }
        return Ok(xml);
    };
    // This conversion starts with a fresh writer package. Only replace its
    // known placeholder, preserving unfamiliar attributes or child content.
    if generated.attributes().len() != 3
        || generated.attribute("count") != Some("0")
        || generated.attribute("defaultTableStyle") != Some("TableStyleMedium9")
        || generated.attribute("defaultPivotStyle") != Some("PivotStyleLight16")
        || generated.has_children()
    {
        eprintln!(
            "table-style-conversion fidelity=PARTIAL: writer tableStyles differs from the expected placeholder"
        );
        return Ok(xml);
    }
    if let Some((table, pivot)) = names {
        super::replace_node(
            &xml,
            generated,
            "",
            &BTreeMap::from([
                ("defaultTableStyle".into(), table),
                ("defaultPivotStyle".into(), pivot),
            ]),
            &BTreeSet::new(),
        )
    } else {
        Ok(super::replace_range(&xml, generated.range(), ""))
    }
}

const APPLY: [&str; 6] = [
    "applyNumberFormat",
    "applyFont",
    "applyAlignment",
    "applyBorder",
    "applyFill",
    "applyProtection",
];

/// SPEC: IXFCell zero is ignored. DYNAMIC: the reference uses default CellXF
/// 15, including when its direct fields differ from Normal StyleXF zero.
pub(crate) fn cell_index(index: u16) -> u16 {
    if index == 0 {
        15
    } else {
        index
    }
}

fn name(style: &NamedStyleSpec) -> Result<Option<String>> {
    if let Some(name) = &style.name {
        return Ok((!name.is_empty()).then(|| name.clone()));
    }
    let (id, level) = style
        .builtin
        .context("STYLE lacks a name and built-in ID")?;
    Ok(Some(match id {
        0 => "Normal".to_owned(),
        1 | 2 => {
            ensure!(level <= 6, "invalid outline STYLE level");
            format!("{}Level_{level}", if id == 1 { "Row" } else { "Col" })
        }
        3 => "Comma".to_owned(),
        4 => "Currency".to_owned(),
        5 => "Percent".to_owned(),
        6 => "Comma [0]".to_owned(),
        7 => "Currency [0]".to_owned(),
        8 => "Hyperlink".to_owned(),
        9 => "Followed Hyperlink".to_owned(),
        // DYNAMIC: the full u8 axis retains these StyleXFs/cell links but
        // emits no named entry for built-in IDs beyond the legacy nine.
        _ => return Ok(None),
    }))
}

/// SPEC: structural StyleExt/LPWideString/XFProps bounds. DYNAMIC: metadata
/// and XFProps are retained without overriding the frozen legacy/XFExt mapping.
fn validate_extension(raw: &[u8]) -> Result<()> {
    ensure!(
        raw.len() >= 22 && raw[..2] == [0x92, 8],
        "invalid StyleExt header/length"
    );
    let chars = usize::from(u16::from_le_bytes(raw[16..18].try_into()?));
    ensure!(
        chars <= 255 && 22 + chars * 2 <= raw.len(),
        "invalid StyleExt name length"
    );
    let end = 18 + chars * 2;
    let units = raw[18..end]
        .chunks_exact(2)
        .map(|b| u16::from_le_bytes([b[0], b[1]]))
        .collect::<Vec<_>>();
    String::from_utf16(&units).context("invalid StyleExt UTF-16")?;
    let count = u16::from_le_bytes(raw[end + 2..end + 4].try_into()?);
    let mut pos = end + 4;
    for _ in 0..count {
        ensure!(pos + 4 <= raw.len(), "truncated StyleExt XFProp");
        let size = usize::from(u16::from_le_bytes(raw[pos + 2..pos + 4].try_into()?));
        ensure!(
            size >= 4 && pos + size <= raw.len(),
            "invalid StyleExt XFProp size"
        );
        pos += size;
    }
    ensure!(pos == raw.len(), "StyleExt XFProps count/length mismatch");
    Ok(())
}

pub(crate) fn validate(styles: &WorkbookStyles) -> Result<()> {
    for xf in &styles.xfs {
        if !xf.is_style {
            ensure!(
                styles
                    .xfs
                    .get(usize::from(xf.parent))
                    .is_some_and(|p| p.is_style),
                "cell XF references missing/non-style parent {}",
                xf.parent
            );
        }
    }
    for style in &styles.named_styles {
        ensure!(
            styles
                .xfs
                .get(usize::from(style.xf))
                .is_some_and(|p| p.is_style),
            "STYLE references missing/non-style XF {}",
            style.xf
        );
        if let Some(raw) = &style.extension {
            validate_extension(raw)?;
        }
        let Some(name) = name(style)? else {
            continue;
        };
        ensure!(
            (1..=255).contains(&name.encode_utf16().count()),
            "invalid STYLE name length"
        );
        ensure!(
            name.chars().all(|c| matches!(c, '\t' | '\n' | '\r')
                || (c >= '\u{20}' && c != '\u{FFFE}' && c != '\u{FFFF}')),
            "non-XML STYLE name character"
        );
    }
    Ok(())
}

fn referenced_style_xfs(styles: &WorkbookStyles) -> Result<Vec<bool>> {
    ensure!(
        styles.xfs.first().is_some_and(|xf| xf.is_style),
        "BIFF workbook lacks base StyleXF zero"
    );
    let mut referenced = vec![false; styles.xfs.len()];
    referenced[0] = true;
    for style in &styles.named_styles {
        let xf = usize::from(style.xf);
        ensure!(
            styles.xfs.get(xf).is_some_and(|record| record.is_style),
            "STYLE references missing/non-style XF {}",
            style.xf
        );
        referenced[xf] = true;
    }
    for (index, xf) in styles.xfs.iter().enumerate().filter(|(_, xf)| !xf.is_style) {
        let parent = usize::from(xf.parent);
        ensure!(
            styles.xfs.get(parent).is_some_and(|record| record.is_style),
            "cell XF references missing/non-style parent {}",
            xf.parent
        );
        // DYNAMIC: fixed net48 CellXF15 parent-1..5 links write xfId=0; the
        // CellXF parent edge alone does not make that StyleXF reachable in
        // cellStyleXfs. Named STYLE references above retain it independently.
        if !(index == 15 && matches!(xf.parent, 1..=5)) {
            referenced[parent] = true;
        }
    }
    Ok(referenced)
}

/// DYNAMIC: Aspose .NET 26.10.0 emits these style defaults in all 564 fixed
/// A/B outputs in the 282-input corpus. Preserve existing extension records;
/// a conflicting record is an explicit error instead of an overwrite.
pub(crate) fn add_default_extensions(xml: &str) -> Result<String> {
    let document = Document::parse(xml).context("parse generated styleSheet before extensions")?;
    let root = document.root_element();
    ensure!(
        root.tag_name().name() == "styleSheet"
            && root.tag_name().namespace()
                == Some("http://schemas.openxmlformats.org/spreadsheetml/2006/main"),
        "generated style root is not SpreadsheetML styleSheet"
    );
    let prefix = super::element_prefix(xml, root)?;
    let qualified = |name: &str| {
        if prefix.is_empty() {
            name.to_owned()
        } else {
            format!("{prefix}:{name}")
        }
    };
    let required = [
        (
            SLICER_STYLES_URI,
            SLICER_STYLES_NS,
            "slicerStyles",
            "defaultSlicerStyle",
            "SlicerStyleLight1",
            "x14",
        ),
        (
            TIMELINE_STYLES_URI,
            TIMELINE_STYLES_NS,
            "timelineStyles",
            "defaultTimelineStyle",
            "TimeSlicerStyleLight1",
            "x15",
        ),
    ];
    let extension_markup = |(uri, _namespace, element, attribute, value, extension_prefix): (
        &str,
        &str,
        &str,
        &str,
        &str,
        &str,
    )| {
        format!(
            "<{} uri=\"{uri}\" xmlns:{extension_prefix}=\"{_namespace}\"><{extension_prefix}:{element} {attribute}=\"{value}\" /></{}>",
            qualified("ext"),
            qualified("ext")
        )
    };

    let style_order = [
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
    let Some(ext_list) = root
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "extLst")
    else {
        let inner = required
            .iter()
            .map(|record| extension_markup(*record))
            .collect::<String>();
        let markup = format!("<{}>{inner}</{}>", qualified("extLst"), qualified("extLst"));
        return super::insert_child_ordered(xml, "styleSheet", &markup, None, &style_order);
    };

    let mut missing_markup = String::new();
    for (uri, namespace, element, attribute, value, _) in required {
        let matches = ext_list
            .children()
            .filter(|node| {
                node.is_element()
                    && node.tag_name().name() == "ext"
                    && node
                        .attribute("uri")
                        .is_some_and(|candidate| candidate.eq_ignore_ascii_case(uri))
            })
            .collect::<Vec<_>>();
        ensure!(matches.len() <= 1, "duplicate styles extension URI {uri}");
        if let Some(extension) = matches.first().copied() {
            ensure!(
                extension.attribute("uri") == Some(uri),
                "styles extension URI differs in literal casing: expected {uri}"
            );
            let children = extension
                .children()
                .filter(|node| node.is_element())
                .collect::<Vec<_>>();
            ensure!(
                children.len() == 1
                    && children[0].tag_name().namespace() == Some(namespace)
                    && children[0].tag_name().name() == element
                    && children[0].attribute(attribute) == Some(value)
                    && children[0].children().all(|node| !node.is_element()),
                "conflicting styles extension contents for URI {uri}"
            );
        } else {
            let prefix = if element == "slicerStyles" {
                "x14"
            } else {
                "x15"
            };
            missing_markup.push_str(&format!(
                "<{} uri=\"{uri}\" xmlns:{prefix}=\"{namespace}\"><{prefix}:{element} {attribute}=\"{value}\" /></{}>",
                qualified("ext"),
                qualified("ext")
            ));
        }
    }
    if missing_markup.is_empty() {
        return Ok(xml.to_owned());
    }

    let range = ext_list.range();
    let local = &xml[range.clone()];
    let start_end = super::start_tag_end(local, 0)?;
    if local[..start_end].trim_end().ends_with("/>") {
        let name = super::start_tag_name(&local[..start_end])?;
        let opening = local[..start_end]
            .trim_end()
            .strip_suffix("/>")
            .context("malformed empty style extLst")?;
        let replacement = format!("{opening}>{missing_markup}</{name}>");
        return Ok(super::replace_range(xml, range, &replacement));
    }
    let insertion = super::closing_tag_start(xml, ext_list)?;
    let absolute = range.start + insertion;
    Ok(super::replace_range(
        xml,
        absolute..absolute,
        &missing_markup,
    ))
}

fn protection(xf: &XfSpec, p: &str) -> String {
    format!(
        "<{p}protection{}{}/>",
        if xf.hidden { " hidden=\"1\"" } else { "" },
        if xf.locked { "" } else { " locked=\"0\"" }
    )
}

/// DYNAMIC: the fixed net48 source-XF15 role/flag controls use inverted
/// StyleXF bits and direct CellXF bits for the default output cell XF.
/// Alignment activation from the measured CellXF parent context is added
/// by the existing default-alignment mapping, separately from these bits.
pub(crate) fn default_attributes(xf: &XfSpec) -> BTreeMap<String, String> {
    APPLY
        .iter()
        .enumerate()
        .filter(|(bit, _)| (xf.attribute_flags & (1 << bit) != 0) != xf.is_style)
        .map(|(_, key)| ((*key).to_owned(), "1".to_owned()))
        .collect()
}

pub(crate) fn default_protection(xf: &XfSpec, p: &str) -> Option<String> {
    ((xf.attribute_flags & 32 != 0) != xf.is_style).then(|| protection(xf, p))
}

pub(crate) fn cell_attributes(
    styles: &WorkbookStyles,
    index: usize,
    xf: &XfSpec,
    parent_id: usize,
) -> Result<BTreeMap<String, String>> {
    let parent = &styles.xfs[usize::from(xf.parent)];
    let own_indent = crate::xls_alignment_conversion::extended_indent(styles, index)?.is_some();
    let parent_indent =
        crate::xls_alignment_conversion::extended_indent(styles, usize::from(xf.parent))?.is_some();
    let mut attrs = BTreeMap::from([("xfId".to_owned(), parent_id.to_string())]);
    for (bit, key) in APPLY.iter().enumerate() {
        // DYNAMIC: child properties are not replaced by parent values. The
        // reference emits a child alignment even when its fAtrAlc is clear.
        if xf.attribute_flags & (1 << bit) != 0
            || (bit == 2
                && (own_indent
                    || xf.parent == 0
                    || (parent.attribute_flags & 4 != 0 && !parent_indent)))
        {
            attrs.insert((*key).to_owned(), "1".to_owned());
        }
    }
    // DYNAMIC: fixed net48 controls mark resolved major/minor fonts as applied
    // on ordinary CellXFs as well as default 15. Keep the existing name
    // resolution boundary: unresolved schemes retain the legacy flag.
    if let Some(scheme @ (1 | 2)) = crate::xls_xfext_conversion::font_scheme(styles, index)? {
        if crate::xls_xfext_conversion::default_theme_font_names(styles).is_some()
            || crate::xls_xfext_conversion::theme_font_names(styles)?[usize::from(scheme - 1)]
                .is_some()
        {
            attrs.insert("applyFont".to_owned(), "1".to_owned());
        }
    }
    // DYNAMIC: all fixed net48 gradient CellXF controls activate their fill,
    // independently of the source legacy fAtrPat bit.
    if styles
        .xf_extensions
        .get(&(index as u16))
        .is_some_and(|properties| properties.iter().any(|property| property.kind == 6))
    {
        attrs.insert("applyFill".to_owned(), "1".to_owned());
    }
    if xf.quote_prefix {
        attrs.insert("quotePrefix".to_owned(), "1".to_owned());
    }
    Ok(attrs)
}

pub(crate) fn cell_children(
    styles: &WorkbookStyles,
    index: usize,
    xf: &XfSpec,
    p: &str,
) -> Result<String> {
    let mut result = crate::xls_alignment_conversion::xml(styles, index, p)?;
    if xf.attribute_flags & 32 != 0
        || (xf.parent != 0 && styles.xfs[usize::from(xf.parent)].attribute_flags & 32 == 0)
    {
        result.push_str(&protection(xf, p));
    }
    // DYNAMIC: tested pivot-button bits are retained in XfSpec, not emitted.
    Ok(result)
}

pub(crate) struct Mapping {
    pub ids: Vec<usize>,
    pub xfs: String,
    pub names: String,
}

pub(crate) fn tables(
    styles: &WorkbookStyles,
    p: &str,
    fonts: &[usize],
    fills: &[usize],
    borders: &[usize],
    formats: &[u16],
) -> Result<Mapping> {
    validate(styles)?;
    let referenced = referenced_style_xfs(styles)?;
    let mut ids = vec![usize::MAX; styles.xfs.len()];
    let mut body = String::new();
    let mut count = 0;
    for (i, xf) in styles.xfs.iter().enumerate().filter(|(_, x)| x.is_style) {
        let indent = crate::xls_alignment_conversion::extended_indent(styles, i)?.is_some();
        if !referenced[i] {
            continue;
        }
        ids[i] = count;
        count += 1;
        body.push_str(&format!(
            "<{p}xf numFmtId=\"{}\" fontId=\"{}\" fillId=\"{}\" borderId=\"{}\"",
            formats[i], fonts[i], fills[i], borders[i]
        ));
        // The BIFF StyleXF unused byte is not an alignment-presence flag.
        // Aspose's fixed output keeps these apply flags while writing alignment
        // from the StyleXF fields themselves.
        for (bit, key) in APPLY.iter().enumerate() {
            if xf.attribute_flags & (1 << bit) != 0 && !(bit == 2 && indent) {
                body.push_str(&format!(" {key}=\"0\""));
            }
        }
        body.push('>');
        let alignment = &xf.alignment;
        // The fixed net48 corpus retains a Normal StyleXF alignment node
        // even when every alignment attribute has its default value.
        if i == 0
            || alignment.horizontal != 0
            || alignment.vertical != 2
            || alignment.rotation != 0
            || alignment.indent != 0
            || alignment.reading_order != 0
            || alignment.wrap
            || alignment.shrink
            || indent
        {
            body.push_str(&crate::xls_alignment_conversion::xml(styles, i, p)?);
        }
        if xf.attribute_flags & 32 == 0 {
            body.push_str(&protection(xf, p));
        }
        body.push_str(&format!("</{p}xf>"));
    }
    ensure!(count != 0, "BIFF workbook lacks style XFs");
    let xfs = format!("<{p}cellStyleXfs count=\"{count}\">{body}</{p}cellStyleXfs>");
    let mut body = String::new();
    // DYNAMIC: STYLE updates a nonempty name on its referenced StyleXF.
    // Repeated names on different XFs remain distinct; repeated references to
    // one XF keep its last recognized nonempty name. Empty/unknown names do
    // not clear it. Serialization follows source XF order, not STYLE order.
    let mut assigned = BTreeMap::new();
    for style in &styles.named_styles {
        if style.xf != 0 {
            if let Some(name) = name(style)? {
                assigned.insert(style.xf, (name, style.builtin.map(|(id, _)| id)));
            }
        }
    }
    // DYNAMIC: source StyleXF zero is always serialized as the base Normal,
    // including absent, conflicting and repeated STYLE declarations. Other
    // XFs named Normal have no builtinId attribute.
    let mut entries = vec![("Normal".to_owned(), ids[0], Some(0))];
    entries.extend(
        assigned
            .into_iter()
            .map(|(index, (name, builtin_id))| (name, ids[usize::from(index)], builtin_id)),
    );
    for (name, id, builtin_id) in &entries {
        let name = escape_attr(name)
            .replace('\t', " ")
            .replace('\n', "&#xA;")
            .replace('\r', "&#xD;");
        let builtin = builtin_id
            .map(|id| format!(" builtinId=\"{id}\""))
            .unwrap_or_default();
        body.push_str(&format!(
            "<{p}cellStyle name=\"{name}\" xfId=\"{id}\"{builtin}/>"
        ));
    }
    let names = format!(
        "<{p}cellStyles count=\"{}\">{body}</{p}cellStyles>",
        entries.len()
    );
    Ok(Mapping { ids, xfs, names })
}

#[cfg(test)]
mod tests {
    #[test]
    fn global_dxf_preserves_observed_boolean_and_guards_shared_indices() -> anyhow::Result<()> {
        use super::{apply_global_differential_formats, BiffWorkbook};

        let seed = format!(
            r#"<styleSheet xmlns="{}"><dxfs count="0"/></styleSheet>"#,
            crate::MAIN_NS
        );
        let mut source = BiffWorkbook::default();
        let output =
            |source: &BiffWorkbook| apply_global_differential_formats(seed.clone(), source);
        assert!(!output(&source)?.contains("<dxfs"));
        let mut dxf = vec![0; 23];
        dxf[..2].copy_from_slice(&[0x8d, 8]);
        dxf[16..].copy_from_slice(&[1, 0, 0x1c, 0, 5, 0, 1]);
        source.styles.differential_formats.push(dxf);
        assert!(output(&source)?.contains(r#"<dxfs count="1"><dxf><font><i/></font></dxf></dxfs>"#));
        source.styles.differential_formats[0][22] = 0;
        assert!(output(&source)?.contains(r#"<i val="0"/>"#));
        let italic_off = source.styles.differential_formats[0].clone();
        let mut italic_on = italic_off.clone();
        italic_on[22] = 1;
        let on = "<dxf><font><i/></font></dxf>";
        let off = r#"<dxf><font><i val="0"/></font></dxf>"#;
        for (records, first, second) in [
            ([&italic_on, &italic_off], on, off),
            ([&italic_off, &italic_on], off, on),
            ([&italic_on, &italic_on], on, on),
        ] {
            source.styles.differential_formats = records.into_iter().cloned().collect();
            assert!(
                output(&source)?.contains(&format!(r#"<dxfs count="2">{first}{second}</dxfs>"#))
            );
        }
        let global_rows = output(&source)?;
        source.has_inline_cf_records = true;
        assert_eq!(output(&source)?, global_rows);
        source.has_sheet_dxf_consumer_records = true;
        assert_eq!(output(&source)?, seed);
        source.has_sheet_dxf_consumer_records = false;
        source.styles.differential_formats[1][22] = 2;
        assert_eq!(output(&source)?, seed);
        source.styles.differential_formats.clear();
        assert_eq!(output(&source)?, seed);
        Ok(())
    }

    #[test]
    fn global_dxf_boolean_groups_keep_order_and_empty_rows() -> anyhow::Result<()> {
        use super::global_dxf_boolean_xml;

        let render = |properties: &[(u16, u8)]| {
            let mut record = vec![0; 18];
            record[..2].copy_from_slice(&[0x8d, 8]);
            record[16..18].copy_from_slice(&(properties.len() as u16).to_le_bytes());
            for &(kind, value) in properties {
                record.extend_from_slice(&kind.to_le_bytes());
                record.extend_from_slice(&[5, 0, value]);
            }
            global_dxf_boolean_xml(&record)
        };
        assert_eq!(render(&[])?, "<dxf/>");
        assert_eq!(render(&[(0x1e, 1), (0x20, 0), (0x2b, 1)])?, "<dxf/>");
        assert_eq!(
            render(&[
                (0x2c, 0),
                (0x14, 0),
                (0x1d, 1),
                (0x1c, 1),
                (0x16, 1),
                (0x1e, 1)
            ])?,
            r#"<dxf><font><i/><strike/></font><alignment wrapText="0" shrinkToFit="1"/><protection locked="0" hidden="1"/></dxf>"#
        );
        assert_eq!(
            render(&[(0x1d, 1), (0x1d, 0)])?,
            r#"<dxf><font><strike val="0"/></font></dxf>"#
        );
        assert!(render(&[(0x1c, 2)]).is_err());
        assert!(render(&[(0x15, 1)]).is_err());
        Ok(())
    }

    use super::{add_default_extensions, SLICER_STYLES_URI, TIMELINE_STYLES_URI};

    const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    #[test]
    fn adds_fixed_style_extensions_once_at_the_style_sheet_tail() {
        let source =
            format!("<styleSheet xmlns=\"{MAIN_NS}\"><fonts/><cellXfs/><cellStyles/></styleSheet>");
        let actual = add_default_extensions(&source).unwrap();
        let document = roxmltree::Document::parse(&actual).unwrap();
        let root = document.root_element();
        let children = root
            .children()
            .filter(|node| node.is_element())
            .collect::<Vec<_>>();
        assert_eq!(children.last().unwrap().tag_name().name(), "extLst");
        let extensions = children
            .last()
            .unwrap()
            .children()
            .filter(|node| node.is_element())
            .collect::<Vec<_>>();
        assert_eq!(extensions.len(), 2);
        assert_eq!(extensions[0].attribute("uri"), Some(SLICER_STYLES_URI));
        assert_eq!(
            extensions[0]
                .first_element_child()
                .unwrap()
                .attribute("defaultSlicerStyle"),
            Some("SlicerStyleLight1")
        );
        assert_eq!(extensions[1].attribute("uri"), Some(TIMELINE_STYLES_URI));
        assert_eq!(
            extensions[1]
                .first_element_child()
                .unwrap()
                .attribute("defaultTimelineStyle"),
            Some("TimeSlicerStyleLight1")
        );
        assert_eq!(add_default_extensions(&actual).unwrap(), actual);
    }

    #[test]
    fn preserves_other_extensions_and_rejects_conflicting_default_style() {
        let source = format!(
            "<styleSheet xmlns=\"{MAIN_NS}\"><fonts/><cellXfs/><cellStyles/><extLst><ext uri=\"other\"><x:unknown xmlns:x=\"urn:example\"/></ext></extLst></styleSheet>"
        );
        let actual = add_default_extensions(&source).unwrap();
        let document = roxmltree::Document::parse(&actual).unwrap();
        let extension_nodes = document
            .root_element()
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "extLst")
            .unwrap()
            .children()
            .filter(|node| node.is_element())
            .collect::<Vec<_>>();
        assert_eq!(extension_nodes.len(), 3);
        assert_eq!(extension_nodes[0].attribute("uri"), Some("other"));

        let conflicting = format!(
            "<styleSheet xmlns=\"{MAIN_NS}\"><fonts/><cellXfs/><cellStyles/><extLst><ext uri=\"{{EB79DEF2-80B8-43E5-95BD-54CBDDF9020C}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:slicerStyles defaultSlicerStyle=\"SlicerStyleLight1\"/></ext></extLst></styleSheet>"
        );
        assert!(add_default_extensions(&conflicting).is_err());
    }
}
