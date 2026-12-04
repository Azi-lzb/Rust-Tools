//! Legacy FONT conversion and the shared linear cell-style XML mapping pass.
//! FONT, fill, border and alignment modules map source fields and reference
//! groups. Legacy STYLE/XF relations are imported separately; StyleExt remains
//! a distinct evidence and implementation scope.
use super::{
    biff_records::{BiffWorkbook, FontSpec},
    direct_child, element_inner, element_prefix, escape_attr, escape_xstring, part_text,
    replace_markup, replace_node, replace_range, start_tag_end, update_start_tag,
    upsert_root_child, CellCoord, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};

pub(crate) fn font_index(logical: u16) -> Result<usize> {
    ensure!(
        logical != 4 && logical <= 1022,
        "invalid BIFF FontIndex {logical}"
    );
    Ok(usize::from(if logical < 4 { logical } else { logical - 1 }))
}

pub(crate) fn height(font: &FontSpec) -> f64 {
    // DYNAMIC: 0 and legal BIFF heights above Excel's 409pt limit become 10pt.
    if (1.0..=409.0).contains(&font.height_pt) {
        font.height_pt
    } else {
        10.0
    }
}

pub(crate) fn validate(data: &BiffWorkbook) -> Result<()> {
    for (name, cells) in &data.cell_xfes {
        for (&(row, col), &index) in cells {
            let index = crate::xls_style_conversion::cell_index(index);
            ensure!(
                data.styles
                    .xfs
                    .get(usize::from(index))
                    .is_some_and(|xf| !xf.is_style),
                "cell {name}!R{}C{} references missing/non-cell XF {index}",
                row + 1,
                col + 1
            );
        }
    }
    ensure!(
        data.styles.fonts.len() >= 4,
        "BIFF8 workbook lacks its four initial FONT records"
    );
    for xf in &data.styles.xfs {
        ensure!(
            font_index(xf.font)? < data.styles.fonts.len(),
            "XF references missing FONT {}",
            xf.font
        );
    }
    for font in &data.styles.fonts {
        ensure!(
            font.weight == 0 || (100..=1000).contains(&font.weight),
            "invalid FONT weight"
        );
        ensure!(
            font.escapement <= 2 && matches!(font.underline, 0 | 1 | 2 | 0x21 | 0x22),
            "invalid FONT script/underline"
        );
        ensure!(
            font.family <= 5 && !font.name.is_empty(),
            "invalid FONT family/name"
        );
    }
    Ok(())
}

fn color_index(font: &FontSpec) -> Option<u16> {
    match font.color_index {
        0x51 | 0x7FFF => None,
        0 => Some(63),
        value => Some(value),
    }
}

fn weight_class(font: &FontSpec) -> u16 {
    // DYNAMIC: exhaustive family aliases establish these weight buckets.
    if (100..=900).contains(&font.weight) {
        font.weight / 100 * 100
    } else {
        400
    }
}

type FontKey = (String, u64, u16, bool, bool, u8, u16, String);

fn font_key(font: &FontSpec, color: &str) -> FontKey {
    (
        font.name.clone(),
        height(font).to_bits(),
        weight_class(font),
        font.italic,
        font.strike,
        font.underline,
        font.escapement,
        color.to_owned(),
    )
}

fn font_xml(font: &FontSpec, p: &str, family: u8, color: &str, scheme: Option<&str>) -> String {
    let mut result = format!("<{p}font>");
    if font.bold {
        result.push_str(&format!("<{p}b/>"));
    }
    if font.italic {
        result.push_str(&format!("<{p}i/>"));
    }
    let underline = match font.underline {
        1 => Some("single"),
        2 => Some("double"),
        0x21 => Some("singleAccounting"),
        0x22 => Some("doubleAccounting"),
        _ => None,
    };
    if let Some(value) = underline {
        result.push_str(&format!("<{p}u val=\"{value}\"/>"));
    }
    if font.strike {
        result.push_str(&format!("<{p}strike/>"));
    }
    let script = match font.escapement {
        1 => Some("superscript"),
        2 => Some("subscript"),
        _ => None,
    };
    if let Some(value) = script {
        result.push_str(&format!("<{p}vertAlign val=\"{value}\"/>"));
    }
    result.push_str(&format!("<{p}sz val=\"{}\"/>", height(font)));
    // DYNAMIC: 0 maps to palette slot 63, while 0x51 and 0x7FFF omit color.
    if !color.is_empty() {
        result.push_str(&format!("<{p}color {color}/>"));
    }
    result.push_str(&format!(
        "<{p}name val=\"{}\"/><{p}family val=\"{}\"/>",
        escape_attr(&escape_xstring(&font.name)),
        family
    ));
    // DYNAMIC: net48 omits charset 0 and retains nonzero selected FONT values.
    // Table aliases keep their first FONT; rich runs select their own FONT.
    // This field therefore does not alter the table's existing FontKey.
    if font.charset != 0 {
        result.push_str(&format!("<{p}charset val=\"{}\"/>", font.charset));
    }
    // Other raw FONT flags remain in FontSpec and independent byte evidence;
    // their existing serialization is outside this charset slice.
    if let Some(scheme) = scheme {
        result.push_str(&format!("<{p}scheme val=\"{scheme}\"/>"));
    }
    result.push_str(&format!("</{p}font>"));
    result
}

/// DYNAMIC: ordinary rich runs retain their raw FONT family/legacy color.
/// FONT0 follows CellXF15's selected base and font extensions, independently
/// of StyleXF0. Frozen color/scheme/base-font counterfactuals distinguish them.
pub(crate) fn rich_font_xml(
    styles: &crate::biff_records::WorkbookStyles,
    logical: u16,
    p: &str,
) -> Result<String> {
    let mut font = styles
        .fonts
        .get(font_index(logical)?)
        .context("rich run references missing FONT")?;
    let mut color = None;
    let mut scheme = None;
    if logical == 0 {
        color = crate::xls_xfext_conversion::font_color(styles, 15)?;
        scheme = crate::xls_xfext_conversion::font_scheme(styles, 15)?;
        if color.is_some() || scheme.is_some() {
            let default = styles.xfs.get(15).context("missing rich default CellXF")?;
            font = styles
                .fonts
                .get(font_index(default.font)?)
                .context("missing rich default FONT")?;
        }
    }
    let color = color.unwrap_or_else(|| {
        color_index(font)
            .map(|i| format!("indexed=\"{i}\""))
            .unwrap_or_default()
    });
    let mut effective = font.clone();
    let mut serialized_scheme = None;
    if let Some(s @ (1 | 2)) = scheme {
        if let Some(name) =
            &crate::xls_xfext_conversion::theme_font_names(styles)?[usize::from(s - 1)]
        {
            effective.name.clone_from(name);
        } else {
            serialized_scheme = Some(if s == 1 { "major" } else { "minor" });
        }
    }
    let xml = font_xml(&effective, p, font.family, &color, serialized_scheme);
    let open = format!("<{p}font>");
    let close = format!("</{p}font>");
    let body = xml
        .strip_prefix(&open)
        .and_then(|s| s.strip_suffix(&close))
        .context("invalid generated rich FONT")?;
    Ok(format!(
        "<{p}rPr>{}</{p}rPr>",
        body.replace(&format!("<{p}name "), &format!("<{p}rFont "))
    ))
}

#[derive(Debug, Default)]
pub(crate) struct CellStyleMappingSummary {
    pub cells: usize,
    pub fonts: usize,
    pub xfs: usize,
    pub fills: usize,
    pub borders: usize,
    pub extended_font_xfs: usize,
}

fn append_xf_identity_part(identity: &mut Vec<u8>, value: &[u8]) {
    identity.extend_from_slice(&(value.len() as u64).to_le_bytes());
    identity.extend_from_slice(value);
}

fn cell_xf_identity(serialized: &str) -> Result<Vec<u8>> {
    let document = Document::parse(serialized).context("parse generated cell XF identity")?;
    let root = document.root_element();
    ensure!(
        root.tag_name().name() == "xf",
        "generated cell XF identity is not an xf element"
    );

    let mut identity = Vec::new();
    append_xf_identity_part(
        &mut identity,
        root.tag_name().namespace().unwrap_or("").as_bytes(),
    );
    append_xf_identity_part(&mut identity, root.tag_name().name().as_bytes());

    let mut attributes = root
        .attributes()
        .map(|attribute| {
            (
                attribute.namespace().unwrap_or(""),
                attribute.name(),
                attribute.value(),
            )
        })
        .collect::<Vec<_>>();
    attributes.sort_unstable();
    identity.extend_from_slice(&(attributes.len() as u64).to_le_bytes());
    for (namespace, name, value) in attributes {
        append_xf_identity_part(&mut identity, namespace.as_bytes());
        append_xf_identity_part(&mut identity, name.as_bytes());
        append_xf_identity_part(&mut identity, value.as_bytes());
    }

    let children = root.children().collect::<Vec<_>>();
    identity.extend_from_slice(&(children.len() as u64).to_le_bytes());
    for child in children {
        let range = child.range();
        append_xf_identity_part(&mut identity, serialized[range].as_bytes());
    }
    Ok(identity)
}

fn intern_cell_xf(
    xfs: &mut Vec<String>,
    indices: &mut BTreeMap<Vec<u8>, usize>,
    serialized: String,
) -> Result<usize> {
    let identity = cell_xf_identity(&serialized)?;
    if let Some(index) = indices.get(&identity) {
        return Ok(*index);
    }
    let index = xfs.len();
    xfs.push(serialized.clone());
    indices.insert(identity, index);
    Ok(index)
}

impl XlsxEditor {
    /// Map font/fill/border references and inline alignment in linear passes.
    /// Clone the writer XF's remaining properties; no per-cell XML reparsing and
    /// no RGB flattening of palette references.
    pub(crate) fn apply_biff_cell_styles(
        &mut self,
        source: &BiffWorkbook,
        column_xfs: &BTreeSet<u16>,
        row_xfs: &BTreeSet<u16>,
        explicit_default_blanks: &BTreeMap<&str, BTreeSet<(u32, u32)>>,
    ) -> Result<(CellStyleMappingSummary, BTreeMap<u16, usize>)> {
        validate(source)?;
        let styles_part = self
            .styles_part
            .clone()
            .context("converted workbook lacks styles")?;
        let styles = part_text(&self.parts, &styles_part)?;
        let doc = Document::parse(&styles).context("parse converted style tables")?;
        let root = doc.root_element();
        let old_fonts = direct_child(root, "fonts").context("missing converted fonts")?;
        let old_fills = direct_child(root, "fills").context("missing converted fills")?;
        let old_borders = direct_child(root, "borders").context("missing converted borders")?;
        let old_xfs = direct_child(root, "cellXfs").context("missing converted cellXfs")?;
        let base_xfs: Vec<_> = old_xfs
            .children()
            .filter(|n| n.is_element())
            .map(|n| styles[n.range()].to_owned())
            .collect();
        ensure!(!base_xfs.is_empty(), "empty converted cellXfs");
        let raw_prefix = element_prefix(&styles, root)?;
        let p = if raw_prefix.is_empty() {
            String::new()
        } else {
            format!("{raw_prefix}:")
        };
        let (fills, fill_ids) = crate::xls_fill_conversion::tables(&source.styles, &p)?;
        let (borders, border_ids) = crate::xls_border_conversion::tables(&source.styles, &p)?;
        let number_formats = crate::xls_numfmt_conversion::prepare(&source.styles, &p)?;
        // DYNAMIC: record-order aliases retain the first family. Names are
        // case-sensitive; family, charset and omitted flags are not in the key.
        let mut font_ids = vec![0; source.styles.xfs.len()];
        let mut converted_fonts = Vec::new();
        let mut font_dedup = BTreeMap::new();
        let mut references = vec![Vec::new(); source.styles.fonts.len()];
        let theme_names = crate::xls_xfext_conversion::theme_font_names(&source.styles)?;
        let selected_names = crate::xls_xfext_conversion::cell_theme_font_names(&source.styles)?;
        let default = source
            .styles
            .xfs
            .get(15)
            .context("missing default CellXF")?;
        let default_font = &source.styles.fonts[font_index(default.font)?];
        let default_scheme = crate::xls_xfext_conversion::font_scheme(&source.styles, 15)?;
        let default_color = crate::xls_xfext_conversion::font_color(&source.styles, 15)?;
        for (index, xf) in source.styles.xfs.iter().enumerate() {
            references[font_index(xf.font)?].push(index);
        }
        // Normal's style font and the default cell can differ. The fixed
        // net48 controls put CellXF15's default FONT0 variant in slot zero;
        // keep every other variant and update its actual references normally.
        references[0].sort_by_key(|&index| (index != 15, index));
        for (record, font) in source.styles.fonts.iter().enumerate() {
            // DYNAMIC: the oracle retains the legacy FONT alongside extended
            // variants, including fonts only referenced by named styles.
            let variants: Vec<_> = references[record]
                .iter()
                .map(|&i| Some(i))
                .chain((record != 0 || references[record].is_empty()).then_some(None))
                .collect();
            for xf in variants {
                // DYNAMIC: source FONT0 cell references use CellXF15's chosen
                // base FONT and extensions. StyleXFs retain their own base.
                let default_base = record == 0
                    && (default_color.is_some() || default_scheme.is_some())
                    && xf.is_some_and(|i| !source.styles.xfs[i].is_style);
                let font = if default_base { default_font } else { font };
                let legacy = || {
                    color_index(font)
                        .map(|i| format!("indexed=\"{i}\""))
                        .unwrap_or_default()
                };
                let legacy_color = legacy();
                let inherited_color = if default_base {
                    default_color.clone()
                } else {
                    None
                };
                let extended_color = xf
                    .map(|i| crate::xls_xfext_conversion::font_color(&source.styles, i))
                    .transpose()?
                    .flatten()
                    .or(inherited_color);
                let color = extended_color
                    .clone()
                    .unwrap_or_else(|| legacy_color.clone());
                // Two source fonts can acquire identical serialized colors
                // but retain distinct reference groups after extension.
                let own_scheme = xf
                    .map(|i| crate::xls_xfext_conversion::font_scheme(&source.styles, i))
                    .transpose()?
                    .flatten();
                let scheme = own_scheme.filter(|v| matches!(v, 1 | 2)).or(default_base
                    .then_some(default_scheme)
                    .flatten()
                    .filter(|v| matches!(v, 1 | 2)));
                let mut effective = font.clone();
                let mut serialized_scheme = None;
                if let Some(scheme) = scheme {
                    if let Some(name) = &selected_names[usize::from(scheme - 1)] {
                        effective.name.clone_from(name);
                        if let Some(charset) =
                            crate::xls_xfext_conversion::observed_theme_typeface_charset(name)
                        {
                            effective.charset = charset;
                        } else {
                            eprintln!(
                                "font-gap field=theme-typeface-charset name={name:?} reason=unqualified-name-initialization"
                            );
                        }
                        serialized_scheme = Some(if scheme == 1 { "major" } else { "minor" });
                    } else if let Some(name) = &theme_names[usize::from(scheme - 1)] {
                        // Preserve the existing unresolved missing-Latin path.
                        // This branch is not qualified by the new controls.
                        effective.name.clone_from(name);
                    } else {
                        serialized_scheme = Some(if scheme == 1 { "major" } else { "minor" });
                    }
                }
                let key = (
                    font_key(font, &legacy_color),
                    effective.name.clone(),
                    color.clone(),
                    serialized_scheme,
                    extended_color.is_some(),
                );
                let id = if let Some(id) = font_dedup.get(&key) {
                    *id
                } else {
                    let id = converted_fonts.len();
                    // Distinct weight classes can serialize identically. Keep their
                    // reference groups distinct, as observed in the frozen oracle.
                    font_dedup.insert(key, id);
                    converted_fonts.push(font_xml(
                        &effective,
                        &p,
                        font.family,
                        &color,
                        serialized_scheme,
                    ));
                    id
                };
                if let Some(xf) = xf {
                    font_ids[xf] = id;
                }
            }
        }
        // DYNAMIC: conflicting XFExt15 colors distinguish the default cell
        // font from StyleXF0's font. CellXF15 is already validated above.
        let default_font = font_ids[15].to_string();
        let named = crate::xls_style_conversion::tables(
            &source.styles,
            &p,
            &font_ids,
            &fill_ids,
            &border_ids,
            &number_formats.ids,
        )?;
        let default_node = old_xfs
            .children()
            .find(|n| n.is_element())
            .context("missing default XF")?;
        let mut default_inner = element_inner(&styles, default_node)?;
        let mut default_attrs = BTreeMap::from([
            ("fontId".to_owned(), default_font.clone()),
            // DYNAMIC: fixed Aspose net48 border controls put the direct
            // CellXF15 border on cellXfs[0], independently of StyleXF2.
            ("borderId".to_owned(), border_ids[15].to_string()),
            // DYNAMIC: fixed Aspose net48 fill controls map the direct
            // CellXF15 fill to cellXfs[0], independently of StyleXF2.
            ("fillId".to_owned(), fill_ids[15].to_string()),
            // DYNAMIC: conflicting XF0/15/16 markers select XF15's format,
            // including when source XF15 is a StyleXF with no parent.
            ("numFmtId".to_owned(), number_formats.ids[15].to_string()),
        ]);
        default_attrs.extend(crate::xls_style_conversion::default_attributes(default));
        // DYNAMIC: the fixed net48 default-scheme controls and absent BLANK
        // getters activate resolved major/minor fonts on CellXF zero too.
        // Keep the ordinary-cell resolution boundary;other defaults stay open.
        if let Some(scheme @ (1 | 2)) = default_scheme {
            if crate::xls_xfext_conversion::default_theme_font_names(&source.styles).is_some()
                || theme_names[usize::from(scheme - 1)].is_some()
            {
                default_attrs.insert("applyFont".to_owned(), "1".to_owned());
            }
        }
        // DYNAMIC: Aspose maps CellXF15 vertical values 0..=4 onto the
        // default cell XF for tested parent indexes 0/1/2. For parent indexes
        // 3/4/5, only vertical=1 (center) is fixed by A/B fixtures. The
        // horizontal matrix separately fixes values 0..=7 for parent StyleXF0.
        // Other parent-index alignment mapping remains open.
        let default_xf = &source.styles.xfs[15];
        if default_xf.is_style {
            // DYNAMIC: all64 fixed StyleXF15 flag controls retain alignment
            // independently of its applied flag. Do not dereference 0xFFF.
            default_inner = crate::xls_alignment_conversion::xml(&source.styles, 15, &p)?;
            for node in default_node.children().filter(|node| {
                !node.has_tag_name((MAIN_NS, "alignment"))
                    && !node.has_tag_name((MAIN_NS, "protection"))
            }) {
                default_inner.push_str(&styles[node.range()]);
            }
        } else if ((default_xf.parent == 0 || default_xf.parent == 1 || default_xf.parent == 2)
            && default_xf.alignment.vertical <= 4)
            || (matches!(default_xf.parent, 3 | 4 | 5) && default_xf.alignment.vertical == 1)
        {
            // DYNAMIC: fixed A/B outputs put CellXF15's vertical alignment
            // on cellXfs[0], including parent 0/1/2 and BIFF justify/
            // distributed values. Parents 3/4/5 are fixed only for vertical=1,
            // which emits "center". The horizontal 0..=7 mapping is fixed
            // for parent StyleXF0; other parent-index horizontal values remain open.
            let horizontal = default_xf.alignment.horizontal;
            let vertical = default_xf.alignment.vertical;
            let mut alignment_attrs = BTreeMap::new();
            if default_xf.parent == 0 && horizontal != 0 {
                alignment_attrs.insert(
                    "horizontal".to_owned(),
                    match horizontal {
                        1 => "left",
                        2 => "center",
                        3 => "right",
                        4 => "fill",
                        5 => "justify",
                        6 => "centerContinuous",
                        7 => "distributed",
                        _ => unreachable!("BIFF horizontal value is limited to three bits"),
                    }
                    .to_owned(),
                );
            }
            if vertical != 2 {
                alignment_attrs.insert(
                    "vertical".to_owned(),
                    match vertical {
                        0 => "top",
                        1 => "center",
                        3 => "justify",
                        4 => "distributed",
                        _ => unreachable!("vertical value 2 removes the vertical attribute"),
                    }
                    .to_owned(),
                );
            }
            let mut removed = BTreeSet::new();
            if default_xf.parent == 0 && horizontal == 0 {
                removed.insert("horizontal".to_owned());
            }
            if vertical == 2 {
                removed.insert("vertical".to_owned());
            }
            let mut found = false;
            default_inner.clear();
            for node in default_node.children() {
                if node.has_tag_name((MAIN_NS, "alignment")) {
                    found = true;
                    default_inner.push_str(&replace_markup(
                        &styles[node.range()],
                        &element_inner(&styles, node)?,
                        &alignment_attrs,
                        &removed,
                    )?);
                } else {
                    default_inner.push_str(&styles[node.range()]);
                }
            }
            if !found {
                default_inner.push_str(&replace_markup(
                    &format!("<{p}alignment/>"),
                    "",
                    &alignment_attrs,
                    &BTreeSet::new(),
                )?);
            }
            default_attrs.insert("applyAlignment".to_owned(), "1".to_owned());
        }
        if let Some(protection) = crate::xls_style_conversion::default_protection(default_xf, &p) {
            default_inner.push_str(&protection);
        }
        let mut mapped_xfs = vec![replace_markup(
            &base_xfs[0],
            &default_inner,
            &default_attrs,
            &BTreeSet::new(),
        )?];
        let mut mapped_xf_ids = BTreeMap::from([(cell_xf_identity(&mapped_xfs[0])?, 0)]);
        let mut cache: BTreeMap<(u16, usize), usize> = BTreeMap::new();
        let mut summary = CellStyleMappingSummary {
            fonts: source.styles.fonts.len(),
            fills: fills.len(),
            borders: borders.len(),
            extended_font_xfs: source
                .styles
                .xf_extensions
                .values()
                .filter(|ps| ps.iter().any(|p| p.kind == 0x0D))
                .count(),
            ..Default::default()
        };
        let mut map_xf = |xf_index: &u16, base: usize| -> Result<usize> {
            let key = (*xf_index, base);
            if let Some(index) = cache.get(&key) {
                Ok(*index)
            } else {
                let xf = source
                    .styles
                    .xfs
                    .get(usize::from(*xf_index))
                    .context("cell references missing BIFF XF")?;
                let font = font_ids[usize::from(*xf_index)];
                let base_xml = base_xfs
                    .get(base)
                    .context("cell references missing output XF")?;
                let base_doc = Document::parse(base_xml).context("parse generated XF")?;
                let mut inner = crate::xls_style_conversion::cell_children(
                    &source.styles,
                    usize::from(*xf_index),
                    xf,
                    &p,
                )?;
                for node in base_doc.root_element().children().filter(|n| {
                    n.is_element() && !matches!(n.tag_name().name(), "alignment" | "protection")
                }) {
                    inner.push_str(&base_xml[node.range()]);
                }
                let mut attributes = BTreeMap::from([
                    ("fontId".to_owned(), font.to_string()),
                    (
                        "fillId".to_owned(),
                        fill_ids[usize::from(*xf_index)].to_string(),
                    ),
                    (
                        "borderId".to_owned(),
                        border_ids[usize::from(*xf_index)].to_string(),
                    ),
                    (
                        "numFmtId".to_owned(),
                        number_formats.ids[usize::from(*xf_index)].to_string(),
                    ),
                ]);
                // DYNAMIC: for fixed default-CellXF15 parent-1..5
                // boundaries, Aspose .NET writes the Normal StyleXF0
                // link even when the tested parent font is varied.
                // Keep other nonzero parents on their source mapping
                // until they are separately tested.
                let parent_id = if *xf_index == 15 && matches!(xf.parent, 1..=5) {
                    named.ids[0]
                } else {
                    named.ids[usize::from(xf.parent)]
                };
                attributes.extend(crate::xls_style_conversion::cell_attributes(
                    &source.styles,
                    usize::from(*xf_index),
                    xf,
                    parent_id,
                )?);
                let removed = [
                    "applyNumberFormat",
                    "applyFont",
                    "applyFill",
                    "applyBorder",
                    "applyAlignment",
                    "applyProtection",
                    "quotePrefix",
                    "pivotButton",
                ]
                .into_iter()
                .filter(|k| !attributes.contains_key(*k))
                .map(str::to_owned)
                .collect();
                let updated = replace_markup(base_xml, &inner, &attributes, &removed)?;
                let index = intern_cell_xf(&mut mapped_xfs, &mut mapped_xf_ids, updated)?;
                cache.insert(key, index);
                Ok(index)
            }
        };
        for (name, source_map) in &source.cell_xfes {
            let sheet = self.sheet(name)?.clone();
            let xml = part_text(&self.parts, &sheet.part)?;
            let worksheet = Document::parse(&xml).context("parse converted worksheet styles")?;
            let mut edits = Vec::new();
            for cell in worksheet.descendants().filter(|n| {
                n.has_tag_name((MAIN_NS, "c"))
                    && n.parent().is_some_and(|p| p.has_tag_name((MAIN_NS, "row")))
            }) {
                let reference = cell.attribute("r").context("cell has no reference")?;
                let coord = CellCoord::parse(reference)?;
                let base = cell.attribute("s").unwrap_or("0").parse::<usize>()?;
                let position = (coord.row - 1, coord.col - 1);
                let mapped = if explicit_default_blanks
                    .get(name.as_str())
                    .is_some_and(|positions| positions.contains(&position))
                {
                    0
                } else if let Some(xf_index) = source_map.get(&position) {
                    let xf_index = &crate::xls_style_conversion::cell_index(*xf_index);
                    map_xf(xf_index, base)?
                } else {
                    ensure!(
                        base == 0,
                        "generated styled cell {name}!{reference} has no source XF evidence"
                    );
                    0
                };
                let range = cell.range().start..start_tag_end(&xml, cell.range().start)?;
                let tag = if mapped == 0 {
                    update_start_tag(
                        &xml[range.clone()],
                        &BTreeMap::new(),
                        &BTreeSet::from(["s".to_owned()]),
                    )?
                } else {
                    update_start_tag(
                        &xml[range.clone()],
                        &BTreeMap::from([("s".to_owned(), mapped.to_string())]),
                        &BTreeSet::new(),
                    )?
                };
                edits.push((range, tag));
                summary.cells += 1;
            }
            let mut changed = String::with_capacity(xml.len());
            let mut previous = 0;
            for (range, tag) in edits {
                ensure!(range.start >= previous, "overlapping cell edits");
                changed.push_str(&xml[previous..range.start]);
                changed.push_str(&tag);
                previous = range.end;
            }
            changed.push_str(&xml[previous..]);
            self.set_part_text(&sheet.part, &changed)?;
        }
        let mut layout_styles = BTreeMap::new();
        // Keep the cell and column allocation order. Append only styles
        // needed by ROW records that were not already resolved for a column.
        for &source_xf in column_xfs.iter().chain(row_xfs.difference(column_xfs)) {
            let xf = crate::xls_style_conversion::cell_index(source_xf);
            let target_xf = if xf == 15 { 0 } else { map_xf(&xf, 0)? };
            layout_styles.insert(source_xf, target_xf);
        }
        summary.xfs = mapped_xfs.len();
        let font_body = converted_fonts.concat();
        let font_table = super::replace_markup(
            &styles[old_fonts.range()],
            &font_body,
            &BTreeMap::from([("count".to_owned(), converted_fonts.len().to_string())]),
            &BTreeSet::new(),
        )?;
        let xf_table = super::replace_markup(
            &styles[old_xfs.range()],
            &mapped_xfs.concat(),
            &BTreeMap::from([("count".to_owned(), mapped_xfs.len().to_string())]),
            &BTreeSet::new(),
        )?;
        let fill_table = replace_markup(
            &styles[old_fills.range()],
            &fills.concat(),
            &BTreeMap::from([("count".to_owned(), fills.len().to_string())]),
            &BTreeSet::new(),
        )?;
        let border_table = replace_markup(
            &styles[old_borders.range()],
            &borders.concat(),
            &BTreeMap::from([("count".to_owned(), borders.len().to_string())]),
            &BTreeSet::new(),
        )?;
        let mut replacements = vec![
            (old_fonts.range(), font_table),
            (old_fills.range(), fill_table),
            (old_borders.range(), border_table),
            (old_xfs.range(), xf_table),
        ];
        if let Some(old_formats) = direct_child(root, "numFmts") {
            replacements.push((
                old_formats.range(),
                number_formats.table.clone().unwrap_or_default(),
            ));
        }
        let style_xfs =
            direct_child(root, "cellStyleXfs").context("missing generated style XFs")?;
        let cell_styles =
            direct_child(root, "cellStyles").context("missing generated named styles")?;
        replacements.push((style_xfs.range(), named.xfs));
        replacements.push((cell_styles.range(), named.names));
        replacements.sort_by_key(|(r, _)| r.start);
        let mut result = String::with_capacity(styles.len() + font_body.len());
        let mut previous = 0;
        for (range, replacement) in replacements {
            ensure!(range.start >= previous, "overlapping style edits");
            result.push_str(&styles[previous..range.start]);
            result.push_str(&replacement);
            previous = range.end;
        }
        result.push_str(&styles[previous..]);
        if direct_child(root, "numFmts").is_none() {
            if let Some(table) = &number_formats.table {
                let new_doc = Document::parse(&result)?;
                let start = start_tag_end(&result, new_doc.root_element().range().start)?;
                result.insert_str(start, table);
            }
        }
        if !source.styles.palette.is_empty() {
            ensure!(
                source.styles.palette.len() == 56,
                "invalid custom palette size"
            );
            let first = [
                [0, 0, 0],
                [255, 255, 255],
                [255, 0, 0],
                [0, 255, 0],
                [0, 0, 255],
                [255, 255, 0],
                [255, 0, 255],
                [0, 255, 255],
            ];
            let mut colors = format!("<{p}indexedColors>");
            for index in 0..64u16 {
                let rgb = if index < 8 {
                    first[usize::from(index)]
                } else {
                    *source
                        .styles
                        .palette
                        .get(&index)
                        .context("missing custom palette entry")?
                };
                colors.push_str(&format!(
                    "<{p}rgbColor rgb=\"00{:02X}{:02X}{:02X}\"/>",
                    rgb[0], rgb[1], rgb[2]
                ));
            }
            colors.push_str(&format!("</{p}indexedColors>"));
            let color_doc = Document::parse(&result)?;
            if let Some(old) = direct_child(color_doc.root_element(), "colors") {
                // The fresh writer does not generate indexed color overrides.
                // Keep any non-indexed color metadata alongside this table.
                let mut inner = element_inner(&result, old)?;
                if let Some(indexed) = direct_child(old, "indexedColors") {
                    let start = start_tag_end(&result, old.range().start)?;
                    inner = replace_range(
                        &inner,
                        (indexed.range().start - start)..(indexed.range().end - start),
                        &colors,
                    );
                } else {
                    inner = colors + &inner;
                }
                result = replace_node(&result, old, &inner, &BTreeMap::new(), &BTreeSet::new())?;
            } else {
                result = upsert_root_child(
                    &result,
                    "colors",
                    &BTreeMap::new(),
                    &BTreeSet::new(),
                    &colors,
                    &[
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
                    ],
                )?;
            }
        }
        let result =
            crate::xls_style_conversion::apply_table_style_defaults(result, &source.styles)?;
        let result =
            crate::xls_style_conversion::apply_global_differential_formats(result, source)?;
        let result = crate::xls_style_conversion::add_default_extensions(&result)?;
        self.set_part_text(&styles_part, &result)?;
        Ok((summary, layout_styles))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn xml_equivalent_cell_xfs_reuse_the_first_style_index() -> Result<()> {
        let base = "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>".to_owned();
        let distinct = "<xf numFmtId=\"1\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>".to_owned();
        let mut xfs = vec![base.clone()];
        let mut indices = BTreeMap::from([(cell_xf_identity(&base)?, 0)]);

        assert_eq!(intern_cell_xf(&mut xfs, &mut indices, base.clone())?, 0);
        assert_eq!(intern_cell_xf(&mut xfs, &mut indices, distinct.clone())?, 1);
        assert_eq!(intern_cell_xf(&mut xfs, &mut indices, distinct)?, 1);
        assert_eq!(
            xfs,
            [
                base,
                "<xf numFmtId=\"1\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>".to_owned()
            ]
        );
        Ok(())
    }

    #[test]
    fn reordered_cell_xf_attributes_reuse_first_style_without_erasing_semantics() -> Result<()> {
        let first = "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\" applyFont=\"1\"><alignment vertical=\"center\"/></xf>".to_owned();
        let reordered = "<xf applyFont=\"1\" applyAlignment=\"1\" borderId=\"0\" fillId=\"0\" fontId=\"0\" numFmtId=\"0\"><alignment vertical=\"center\"/></xf>".to_owned();
        let changed_flag = "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\"><alignment vertical=\"center\"/></xf>".to_owned();
        let mut xfs = vec![first.clone()];
        let mut indices = BTreeMap::from([(cell_xf_identity(&first)?, 0)]);

        assert_eq!(intern_cell_xf(&mut xfs, &mut indices, reordered)?, 0);
        assert_eq!(xfs, [first]);
        assert_eq!(intern_cell_xf(&mut xfs, &mut indices, changed_flag)?, 1);
        assert_eq!(xfs.len(), 2);
        Ok(())
    }

    #[test]
    fn font_index_obeys_biff_zero_based_prefix_and_reserved_hole() {
        assert_eq!(font_index(0).unwrap(), 0);
        assert_eq!(font_index(1).unwrap(), 1);
        assert_eq!(font_index(3).unwrap(), 3);
        assert!(font_index(4).is_err());
        assert_eq!(font_index(5).unwrap(), 4);
        assert_eq!(font_index(1022).unwrap(), 1021);
        assert!(font_index(1023).is_err());
    }

    #[test]
    fn palette_longrgb_stride_matches_frozen_custom_palette_bytes() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/inherited-inputs/fonts-custom-palette-002/source.xls");
        let data = crate::biff_records::read_workbook(&path).unwrap().unwrap();
        assert_eq!(data.styles.palette.len(), 56);
        assert_eq!(data.styles.palette[&8], [0x12, 0x34, 0x56]);
        assert_eq!(data.styles.palette[&9], [0xff, 0xff, 0xff]);
        assert_eq!(data.styles.palette[&10], [0x9a, 0xbc, 0xde]);
        assert_eq!(data.styles.palette[&13], [0x43, 0x21, 0x76]);
    }
}
