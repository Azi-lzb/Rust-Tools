//! Source-qualified comments/VML conversion. No SDK,cache or evaluation logic.
use crate::{
    escape_attr, escape_text, part_text, relationships_part_path, sheet_order, upsert_root_child,
    xls_comment_source::{Comment, Comments},
    xls_drawing_grid::WorkbookGrid,
    xls_picture_source::Gap,
    CellCoord, Part, XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{ensure, Context, Result};
use std::collections::{BTreeMap, BTreeSet};

const V: &str = "urn:schemas-microsoft-com:vml";
const O: &str = "urn:schemas-microsoft-com:office:office";
const X: &str = "urn:schemas-microsoft-com:office:excel";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct Summary {
    pub source: usize,
    pub written: usize,
    pub gaps: usize,
}

fn rounded(n: u64, d: u64) -> u64 {
    (n * 2 + d) / (d * 2)
}

fn points(px: u64) -> String {
    let q = px * 3;
    let suffix = match q % 4 {
        1 => ".25",
        2 => ".5",
        3 => ".75",
        _ => "",
    };
    format!("{}{suffix}pt", q / 4)
}

// The note text domain is independently qualified,not the SST tab-to-space
// conversion policy. Literal escape prefixes and CR spelling stay distinct.
fn text(value: &str) -> Result<String> {
    let mut result = String::new();
    for (at, ch) in value.char_indices() {
        let tail = &value.as_bytes()[at..];
        if ch == '_'
            && tail.len() >= 7
            && tail[1] == b'x'
            && tail[2..6].iter().all(u8::is_ascii_hexdigit)
            && tail[6] == b'_'
        {
            result.push_str("_x005F_");
        } else if ch == '\r' {
            result.push_str("_x000d_");
        } else {
            ensure!(
                (ch >= ' ' || matches!(ch, '\n' | '\t')) && !matches!(ch, '\u{fffe}' | '\u{ffff}'),
                "comment control character mapping UNKNOWN"
            );
            result.push(ch);
        }
    }
    Ok(escape_text(&result))
}

fn attr(value: &str) -> Result<String> {
    Ok(text(value)?
        .replace('"', "&quot;")
        .replace('\n', "&#xA;")
        .replace('\t', "&#x9;"))
}

fn text_body(
    comment: &Comment,
    styles: &crate::biff_records::WorkbookStyles,
    measured_host_width: bool,
) -> Result<String> {
    if comment.units.is_empty() {
        return Ok("<text/>".to_owned());
    }
    // Fixed note controls resolve FONT0 through CellXF15 while retaining an
    // explicit scheme. Keep this view separate from SST serialization and
    // preserve the original source model and workbook theme part.
    let mut note_styles = styles.clone();
    note_styles.theme = None;
    if comment.runs.iter().any(|run| run.font == 0) {
        if let Some(scheme @ (1 | 2)) = crate::xls_xfext_conversion::font_scheme(styles, 15)? {
            let country = match styles.country_records.as_slice() {
                [raw] if raw.len() == 4 => Some(u16::from_le_bytes([raw[2], raw[3]])),
                _ => None,
            };
            let default = styles.xfs.get(15).context("missing note default CellXF")?;
            if default.font == 0 && matches!(country, Some(1 | 86)) {
                let names = crate::xls_xfext_conversion::cell_theme_font_names(styles)?;
                if let Some(name) = &names[usize::from(scheme - 1)] {
                    if let Some(charset) =
                        crate::xls_xfext_conversion::observed_theme_typeface_charset(name)
                    {
                        let font = note_styles
                            .fonts
                            .get_mut(0)
                            .context("missing note source FONT0")?;
                        font.name.clone_from(name);
                        font.charset = charset;
                    } else {
                        eprintln!("font-gap field=comment-theme-typeface-charset name={name:?} reason=unqualified-name-initialization");
                    }
                } else {
                    eprintln!(
                        "font-gap field=comment-theme-typeface reason=missing-script-typeface"
                    );
                }
            } else {
                eprintln!("font-gap field=comment-theme-typeface current-country={country:?} default-font={} reason=unqualified-note-font-context", default.font);
            }
        }
    }
    let mut xml = String::from("<text>");
    for run in &comment.runs {
        let index = crate::xls_font_conversion::font_index(run.font)?;
        let font = styles
            .fonts
            .get(index)
            .context("comment run FONT missing")?;
        let resolved = &note_styles.fonts[index];
        let measured_calibri = measured_host_width
            && run.font == 0
            && resolved.name == "Calibri"
            && resolved.charset == 0
            && matches!(font.charset, 0 | 1 | 134)
            && matches!(font.family, 0 | 2);
        ensure!(
            ((font.charset == 0 && font.family == 2) || measured_calibri)
                && font.flags & !3 == 0
                && matches!(font.weight, 400 | 700)
                && font.escapement == 0
                && matches!(font.underline, 0 | 1),
            "comment font property domain UNKNOWN"
        );
        let value = String::from_utf16(&comment.units[run.start..run.end])
            .context("comment run splits invalid UTF16")?;
        let preserve = value.chars().next().is_some_and(char::is_whitespace)
            || value.chars().next_back().is_some_and(char::is_whitespace);
        let font = crate::xls_font_conversion::rich_font_xml(&note_styles, run.font, "")?;
        xml.push_str(&format!(
            "<r>{font}<t{}>{}</t></r>",
            if preserve {
                " xml:space=\"preserve\""
            } else {
                ""
            },
            text(&value)?
        ));
    }
    xml.push_str("</text>");
    Ok(xml)
}

struct Geometry {
    anchor: [u64; 8],
    left: u64,
    top: u64,
    width: u64,
    height: u64,
}

fn vertical_anchor(row: u64, offset: u64, row_extent: u64) -> (u64, u64) {
    if row_extent - offset < 256 {
        (row + 1, 0)
    } else {
        (row, rounded(offset, 256))
    }
}

fn geometry(
    c: &Comment,
    grid: &WorkbookGrid,
    effective: Option<&(Vec<u32>, Vec<u32>)>,
) -> Result<Geometry> {
    let mut a = c.anchor;
    ensure!(
        a[1] < 256 && a[5] < 256 && a[1] <= a[5] && a[3] <= a[7],
        "comment anchor order/domain UNKNOWN"
    );
    // Fixed net48 controls saturate raw OfficeArt words on each axis,
    // including sources with the high bit set. Preserve the source anchor.
    a[2] = a[2].min(1024);
    a[4] = a[4].min(256);
    a[6] = a[6].min(1024);
    a[8] = a[8].min(256);
    let grid = grid.sheet(&c.sheet)?;
    let row_pixels = |index: u16| {
        if let Some((_, rows)) = effective {
            let pixels = rows.get(usize::from(index)).copied();
            (pixels, pixels)
        } else {
            let metric = grid.comment_row_metrics(index);
            (
                metric.anchor_local_pixels.value(),
                metric.visible_pixels.value(),
            )
        }
    };
    let (h0, visible0) = row_pixels(a[3]);
    let (h1, visible1) = row_pixels(a[7]);
    let h0 = h0.context("comment first row metric UNKNOWN")?;
    let h1 = h1.context("comment last row metric UNKNOWN")?;
    ensure!(
        h0 > 0 && h1 > 0 && visible0 == Some(h0) && visible1 == Some(h1),
        "comment hidden/nonintegral endpoint row domain UNKNOWN"
    );
    let mut cols = Vec::new();
    for i in 0..=a[5] {
        let width = if let Some((columns, _)) = effective {
            columns.get(usize::from(i)).copied()
        } else {
            grid.comment_column_pixels(i).value()
        };
        cols.push(u64::from(width.context("comment column metric UNKNOWN")?));
    }
    let w0 = cols[usize::from(a[1])];
    let w1 = cols[usize::from(a[5])];
    let collapsed_columns = effective.is_none() && grid.comment_uniform_zero_columns();
    ensure!(
        w0 > 0 && w1 > 0 || collapsed_columns,
        "comment hidden/zero endpoint column UNKNOWN"
    );
    let x0 = cols[..usize::from(a[1])].iter().sum::<u64>() * 1024 + u64::from(a[2]) * w0;
    let x1 = cols[..usize::from(a[5])].iter().sum::<u64>() * 1024 + u64::from(a[6]) * w1;
    let mut prefix0 = 0u64;
    let mut prefix1 = 0u64;
    for i in 0..a[7] {
        let height = u64::from(row_pixels(i).1.context("comment prefix row UNKNOWN")?);
        prefix1 += height;
        if i < a[3] {
            prefix0 += height;
        }
    }
    let top_offset = u64::from(a[4]) * u64::from(h0);
    let bottom_offset = u64::from(a[8]) * u64::from(h1);
    let y0 = prefix0 * 256 + top_offset;
    let y1 = prefix1 * 256 + bottom_offset;
    ensure!(x1 >= x0 && y1 >= y0, "comment negative extent UNKNOWN");
    let (c0, dx0) = if collapsed_columns {
        (0, 0)
    } else if a[2] == 1024 {
        (u64::from(a[1]) + 1, 0)
    } else {
        (u64::from(a[1]), rounded(u64::from(a[2]) * w0, 1024))
    };
    let (c1, dx1) = if collapsed_columns {
        (0, 0)
    } else if a[6] == 1024 {
        (u64::from(a[5]) + 1, 0)
    } else {
        (u64::from(a[5]), rounded(u64::from(a[6]) * w1, 1024))
    };
    let top_extent = u64::from(h0) * 256;
    let (upper_row, upper_offset) = vertical_anchor(u64::from(a[3]), top_offset, top_extent);
    // A snapped upper anchor translates the lower endpoint by the same exact
    // displacement. The absolute style top and height remain unshifted.
    let translation = if upper_row != u64::from(a[3]) {
        top_extent - top_offset
    } else {
        0
    };
    let mut lower_row = u64::from(a[7]);
    let mut lower_offset = bottom_offset + translation;
    let mut lower_extent = u64::from(h1) * 256;
    if lower_offset > lower_extent {
        lower_offset -= lower_extent;
        lower_row += 1;
        let next =
            u16::try_from(lower_row).context("comment translated endpoint beyond XLS grid")?;
        let (height, visible) = row_pixels(next);
        let height = height.context("comment translated row metric UNKNOWN")?;
        ensure!(
            height > 0 && visible == Some(height),
            "comment translated endpoint row domain UNKNOWN"
        );
        lower_extent = u64::from(height) * 256;
    }
    let (lower_row, lower_offset) = vertical_anchor(lower_row, lower_offset, lower_extent);
    Ok(Geometry {
        anchor: [
            c0,
            dx0,
            upper_row,
            upper_offset,
            c1,
            dx1,
            lower_row,
            lower_offset,
        ],
        left: rounded(x0, 1024),
        top: rounded(y0, 256),
        width: rounded(x1 - x0, 1024),
        height: rounded(y1 - y0, 256),
    })
}

fn shape(c: &Comment, g: &Geometry, index: usize) -> Result<String> {
    let anchor = g
        .anchor
        .iter()
        .map(u64::to_string)
        .collect::<Vec<_>>()
        .join(",");
    let placement = if c.anchor[0] == 3 {
        "<x:MoveWithCells/><x:SizeWithCells/>"
    } else {
        ""
    };
    let shadow = if c.shadow {
        "<v:shadow on=\"t\" color=\"#000000\" opacity=\"1\" obscured=\"t\"/>"
    } else {
        ""
    };
    let visibility = if c.visible { "visible" } else { "hidden" };
    let fit = if c.auto_size {
        ";mso-fit-shape-to-text:t"
    } else {
        ""
    };
    let [red, green, blue] = c.fill;
    let color = format!("#{red:02X}{green:02X}{blue:02X}");
    Ok(format!("<v:shape id=\"{}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:{};margin-top:{};width:{};height:{};z-index:{index}; visibility:{visibility};\" o:preferrelative=\"t\" fillcolor=\"{color}\" strokecolor=\"#000000\" strokeweight=\"0.75pt\" o:insetmode=\"auto\"><v:fill color2=\"{color}\"/><v:stroke dashstyle=\"solid\" linestyle=\"single\"/>{shadow}<v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:LTR{fit}\"><div style=\"text-align:{}\"/></v:textbox><x:ClientData ObjectType=\"Note\">{placement}<x:Anchor>{anchor}</x:Anchor><x:TextHAlign>{}</x:TextHAlign><x:TextVAlign>{}</x:TextVAlign><x:Row>{}</x:Row><x:Column>{}</x:Column>{}</x:ClientData></v:shape>",
        attr(&c.name)?,points(g.left),points(g.top),points(g.width),points(g.height),c.horizontal,c.horizontal,c.vertical,c.row,c.column,
        if c.visible {"<x:Visible/>"}else{""}))
}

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

impl Comments {
    pub(crate) fn apply(&self, editor: &mut XlsxEditor) -> Result<Summary> {
        let mut summary = Summary {
            source: self.source_count,
            written: 0,
            gaps: self.gaps.len(),
        };
        let mut gaps = Vec::new();
        for g in &self.gaps {
            eprintln!(
                "comment-gap sheet={:?} offset={} field={:?} reason={:?}",
                g.sheet, g.offset, g.field, g.reason
            );
        }
        if self.source_count == 0 {
            return Ok(summary);
        }
        let grid = WorkbookGrid::parse_comments(&self.stream)?;
        // Host geometry belongs to the source worksheet even if its shape is
        // currently unwritten (e.g. a zero-width endpoint). Plan it separately.
        let mut host_plans = Vec::new();
        let mut unqualified_hosts = BTreeSet::new();
        let mut effective_grids = BTreeMap::new();
        let country = self
            .styles
            .as_ref()
            .and_then(crate::xls_xfext_conversion::default_theme_country);
        for sheet in editor.sheets() {
            if !self.source_sheets.contains(&sheet.name) {
                continue;
            }
            let plan: Result<Option<String>> = (|| {
                let comments = self
                    .comments
                    .iter()
                    .filter(|c| c.sheet == sheet.name)
                    .collect::<Vec<_>>();
                if country == Some(32)
                    && !comments.is_empty()
                    && comments.iter().all(|c| c.separate_note_object)
                {
                    let columns = comments
                        .iter()
                        .map(|c| usize::from(c.anchor[5]))
                        .max()
                        .unwrap()
                        + 1;
                    let rows = comments
                        .iter()
                        .map(|c| usize::from(c.anchor[7]))
                        .max()
                        .unwrap()
                        + 2;
                    let xml = part_text(&editor.parts, &sheet.part)?;
                    let doc = roxmltree::Document::parse(&xml)?;
                    let (columns, rows, _) = crate::xls_form_control_conversion::geometry_grid(
                        &doc, columns, rows, 8, false,
                    )?;
                    effective_grids.insert(sheet.name.clone(), (columns, rows));
                    return Ok(None);
                }
                let Some(width) = grid.sheet(&sheet.name)?.comment_default_width()? else {
                    return Ok(None);
                };
                // Source grid owns the measured effective-font and legacy
                // operation-order policies; serialization retains full precision.
                // Reuse the independently qualified finite 15-digit formatter;
                // this bounded 0..256 domain needs no formula/cache machinery.
                let updates = BTreeMap::from([(
                    "defaultColWidth".to_owned(),
                    crate::xls_number_text::validation_literal(width)?,
                )]);
                let xml = part_text(&editor.parts, &sheet.part)?;
                let doc = roxmltree::Document::parse(&xml)?;
                let nodes = doc
                    .root_element()
                    .children()
                    .filter(|n| n.has_tag_name((MAIN_NS, "sheetFormatPr")))
                    .collect::<Vec<_>>();
                ensure!(nodes.len() <= 1, "duplicate comment host sheetFormatPr");
                let changed = if let Some(node) = nodes.first() {
                    crate::replace_node(
                        &xml,
                        *node,
                        &crate::element_inner(&xml, *node)?,
                        &updates,
                        &BTreeSet::new(),
                    )?
                } else {
                    upsert_root_child(
                        &xml,
                        "sheetFormatPr",
                        &updates,
                        &BTreeSet::new(),
                        "",
                        sheet_order(),
                    )?
                };
                Ok(Some(changed))
            })();
            match plan {
                Ok(Some(xml)) => host_plans.push((sheet.part.clone(), xml)),
                Ok(None) => {}
                Err(e) => {
                    unqualified_hosts.insert(sheet.name.clone());
                    gaps.push(Gap {
                        sheet: sheet.name.clone(),
                        offset: 0,
                        field: "comment host default width",
                        reason: format!("{e:#}"),
                    });
                }
            }
        }
        let mut prepared: BTreeMap<String, Vec<(&Comment, String, Geometry)>> = BTreeMap::new();
        for c in &self.comments {
            let plan: Result<(String, Geometry)> = (|| {
                ensure!(
                    !unqualified_hosts.contains(&c.sheet),
                    "comment host width context UNKNOWN"
                );
                let styles = self
                    .styles
                    .as_ref()
                    .context("comment source style model unavailable")?;
                let effective = effective_grids.get(&c.sheet);
                let measured_host_width = effective.is_none()
                    && grid
                        .sheet(&c.sheet)?
                        .comment_default_width_word()?
                        .is_some();
                let body = text_body(c, styles, measured_host_width)?;
                let geometry = geometry(c, &grid, effective)?;
                text(&c.author)?;
                attr(&c.name)?;
                Ok((body, geometry))
            })();
            match plan {
                Ok((body, g)) => prepared
                    .entry(c.sheet.clone())
                    .or_default()
                    .push((c, body, g)),
                Err(e) => gaps.push(Gap {
                    sheet: c.sheet.clone(),
                    offset: c.offset,
                    field: "comment mapping",
                    reason: format!("{e:#}"),
                }),
            }
        }
        // Every pair is completely planned before edits. Parts,relationships,
        // author identity and worksheet legacyDrawing are never replaced.
        let mut plans = Vec::new();
        let mut number = 0usize;
        for (sheet_index, sheet) in editor.sheets().iter().enumerate() {
            let Some(comments) = prepared.get(&sheet.name) else {
                continue;
            };
            number += 1;
            let comments_number = sheet_index + 1;
            let xml = part_text(&editor.parts, &sheet.part)?;
            let doc = roxmltree::Document::parse(&xml)?;
            ensure!(
                !doc.root_element()
                    .children()
                    .any(|n| n.is_element() && n.tag_name().name() == "legacyDrawing"),
                "refusing existing/foreign legacyDrawing"
            );
            let mut names = BTreeSet::new();
            let mut cells = BTreeSet::new();
            let mut authors = Vec::new();
            for (c, _, _) in comments {
                ensure!(
                    names.insert(&c.name) && cells.insert((c.row, c.column)),
                    "duplicate comment cell/shape name"
                );
                if !authors.contains(&c.author) {
                    authors.push(c.author.clone());
                }
            }
            let mut comments_xml=format!("<comments xmlns=\"{MAIN_NS}\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"xr\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\"><authors>");
            for author in &authors {
                comments_xml.push_str(&format!("<author>{}</author>", text(author)?));
            }
            comments_xml.push_str("</authors><commentList>");
            let mut vml=format!("<xml xmlns:v=\"{V}\" xmlns:o=\"{O}\" xmlns:x=\"{X}\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{number}\"/></o:shapelayout><v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>");
            for (c, body, _) in comments {
                let reference = CellCoord {
                    row: u32::from(c.row) + 1,
                    col: u32::from(c.column) + 1,
                }
                .reference();
                let author = authors
                    .iter()
                    .position(|a| a == &c.author)
                    .context("comment author identity missing")?;
                comments_xml.push_str(&format!(
                    "<comment ref=\"{reference}\" authorId=\"{author}\">{body}</comment>"
                ));
            }
            let mut shapes = comments.iter().collect::<Vec<_>>();
            if effective_grids.contains_key(&sheet.name) {
                shapes.sort_by_key(|(comment, _, _)| comment.officeart_order);
            }
            for (index, (comment, _, geometry)) in shapes.into_iter().enumerate() {
                vml.push_str(&shape(comment, geometry, index)?);
            }
            comments_xml.push_str("</commentList></comments>");
            vml.push_str("</xml>");
            let comments_part = format!("xl/comments{comments_number}.xml");
            let vml_part = format!("xl/drawings/vmlDrawing{number}.vml");
            ensure!(
                !editor
                    .parts
                    .iter()
                    .any(|p| p.name == comments_part || p.name == vml_part),
                "refusing occupied comment parts"
            );
            plans.push((
                sheet.clone(),
                comments_number,
                number,
                comments.len(),
                comments_xml,
                vml,
            ));
        }
        for (part, xml) in host_plans {
            editor.set_part_text(&part, &xml)?;
        }
        for (sheet, comments_number, number, count, comments, vml) in plans {
            let comments_part = format!("xl/comments{comments_number}.xml");
            let vml_part = format!("xl/drawings/vmlDrawing{number}.vml");
            relation(
                editor,
                &sheet.part,
                "comments",
                &format!("../comments{comments_number}.xml"),
            )?;
            let rid = relation(
                editor,
                &sheet.part,
                "vmlDrawing",
                &format!("../drawings/vmlDrawing{number}.vml"),
            )?;
            let xml = part_text(&editor.parts, &sheet.part)?;
            let updated = upsert_root_child(
                &xml,
                "legacyDrawing",
                &BTreeMap::from([
                    ("xmlns:r".to_owned(), OFFICE_REL_NS.to_owned()),
                    ("r:id".to_owned(), rid),
                ]),
                &BTreeSet::new(),
                "",
                sheet_order(),
            )?;
            editor.set_part_text(&sheet.part, &updated)?;
            append(editor, &comments_part, comments.into_bytes())?;
            append(editor, &vml_part, vml.into_bytes())?;
            content_type(
                editor,
                "Override",
                "PartName",
                &format!("/{comments_part}"),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
            )?;
            content_type(
                editor,
                "Default",
                "Extension",
                "vml",
                "application/vnd.openxmlformats-officedocument.vmlDrawing",
            )?;
            summary.written += count;
        }
        for g in &gaps {
            eprintln!(
                "comment-gap sheet={:?} offset={} field={:?} reason={:?}",
                g.sheet, g.offset, g.field, g.reason
            );
        }
        summary.gaps += gaps.len();
        eprintln!(
            "comment-conversion source={} written={} gap-fields={}",
            summary.source, summary.written, summary.gaps
        );
        Ok(summary)
    }
}
