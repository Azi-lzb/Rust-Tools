//! Office 2010 supplemental properties and DrawingML geometry for the
//! measured checkbox profile. The legacy object remains for compatibility.

use std::{
    collections::{BTreeMap, BTreeSet},
    fmt::Write,
};

use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};

use crate::{
    escape_attr, escape_text, insert_child_ordered, part_text, relationships_part_path,
    resolve_part_target, sheet_order, upsert_root_child,
    xls_comment_conversion::{append, content_type, relation},
    xls_picture_conversion::WorksheetDrawing,
    XlsxEditor, MAIN_NS,
};

use super::xls_form_control_vml::ControlGeometry;

const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A14: &str = "http://schemas.microsoft.com/office/drawing/2010/main";
const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

pub(super) struct ModernControl {
    pub name: String,
    pub shape_id: u32,
    pub object_id: u16,
    pub object_offset: usize,
    pub geometry: ControlGeometry,
    pub linked_cell: Option<String>,
    pub size_with_cells: bool,
    pub label: Option<ModernButtonLabel>,
    pub macro_name: Option<String>,
    pub state: u16,
    pub no_three_d: bool,
}

pub(super) struct ModernButtonLabel {
    pub text: String,
    pub font: String,
    pub twips: u16,
    pub color: u16,
    pub theme_minor: bool,
}

fn marker(xml: &mut String, side: &str, prefix: &str, values: &[u32]) -> std::fmt::Result {
    let [col, col_off, row, row_off] = values else {
        return Err(std::fmt::Error);
    };
    write!(
        xml,
        concat!(
            "<{prefix}{side}><xdr:col>{col}</xdr:col><xdr:colOff>{col_off}</xdr:colOff>",
            "<xdr:row>{row}</xdr:row><xdr:rowOff>{row_off}</xdr:rowOff></{prefix}{side}>"
        ),
        prefix = prefix,
        side = side,
        col = col,
        col_off = col_off,
        row = row,
        row_off = row_off
    )
}

impl ModernControl {
    fn drawing(&self, xml: &mut String, local_namespaces: bool) -> std::fmt::Result {
        let g = &self.geometry;
        let name = escape_attr(&self.name);
        let object_id = self.object_id;
        let shape_id = self.shape_id;
        xml.push_str("<mc:AlternateContent");
        if local_namespaces {
            write!(xml, r#" xmlns:mc="{MC}" xmlns:a14="{A14}""#)?;
        }
        xml.push_str("><mc:Choice Requires=\"a14\"><xdr:twoCellAnchor");
        if !self.size_with_cells {
            xml.push_str(" editAs=\"oneCell\"");
        }
        xml.push('>');

        marker(xml, "from", "xdr:", &g.emu_anchor[..4])?;
        marker(xml, "to", "xdr:", &g.emu_anchor[4..])?;
        xml.push_str("<xdr:sp");
        if let Some(macro_name) = &self.macro_name {
            write!(xml, " macro=\"[0]!{}\"", escape_attr(macro_name))?;
        }
        write!(
            xml,
            concat!(
                "><xdr:nvSpPr><xdr:cNvPr id=\"{object_id}\" name=\"{name}\" hidden=\"1\">",
                "<a:extLst><a:ext uri=\"{{63B3BB69-23CF-44E3-9099-C40C66FF867C}}\">",
                "<a14:compatExt spid=\"_x0000_s{shape_id}\"/>",
                "</a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr>"
            ),
            object_id = object_id,
            name = name,
            shape_id = shape_id
        )?;
        let emu = |pixels| u64::from(pixels) * 9525;
        write!(
            xml,
            concat!(
                "<xdr:spPr><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/>",
                "</a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
            ),
            emu(g.left_pixels),
            emu(g.top_pixels),
            emu(g.width_pixels),
            emu(g.height_pixels)
        )?;
        if let Some(label) = &self.label {
            let size = u32::from(label.twips) * 5;
            write!(xml, concat!(
                "<xdr:txBody><a:bodyPr lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" vert=\"horz\" anchor=\"ctr\" anchorCtr=\"1\" upright=\"1\"/>",
                "<a:p><a:pPr/><a:r><a:rPr lang=\"en-US\" sz=\"{}\" b=\"0\" i=\"0\" u=\"none\" baseline=\"0\">"
            ), size)?;
            if label.theme_minor {
                xml.push_str(concat!(
                    "<a:solidFill><a:schemeClr val=\"tx1\"><a:tint val=\"0\"/></a:schemeClr></a:solidFill>",
                    "<a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/>"
                ));
            } else {
                let rgb = if label.color == 32 {
                    "000080"
                } else {
                    "000000"
                };
                let face = escape_attr(&label.font);
                write!(
                    xml,
                    concat!(
                        "<a:solidFill><a:srgbClr val=\"{}\"/></a:solidFill>",
                        "<a:latin typeface=\"{}\"/><a:ea typeface=\"{}\"/><a:cs typeface=\"{}\"/>"
                    ),
                    rgb, face, face, face
                )?;
            }
            write!(
                xml,
                "</a:rPr><a:t xml:space=\"preserve\">{}</a:t></a:r></a:p></xdr:txBody>",
                escape_text(&label.text)
            )?;
        }
        xml.push_str(
            "</xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Choice></mc:AlternateContent>",
        );
        Ok(())
    }

    fn worksheet_control(&self, xml: &mut String, id: &str) -> std::fmt::Result {
        let g = &self.geometry;
        write!(
            xml,
            concat!(
                "<mc:AlternateContent><mc:Choice Requires=\"x14\">",
                "<control shapeId=\"{}\" r:id=\"{}\" name=\"{}\">",
                "<controlPr defaultSize=\"0\" autoLine=\"0\" autoPict=\"0\""
            ),
            self.shape_id,
            escape_attr(id),
            escape_attr(&self.name)
        )?;
        if let Some(cell) = &self.linked_cell {
            write!(xml, " linkedCell=\"{}\"", escape_attr(cell))?;
        } else {
            xml.push_str(" print=\"0\"");
        }
        if let Some(macro_name) = &self.macro_name {
            write!(xml, " macro=\"[0]!{}\"", escape_attr(macro_name))?;
        }
        xml.push_str("><anchor moveWithCells=\"1\"");
        if self.size_with_cells {
            xml.push_str(" sizeWithCells=\"1\"");
        }
        xml.push('>');
        marker(xml, "from", "", &g.emu_anchor[..4])?;
        marker(xml, "to", "", &g.emu_anchor[4..])?;
        xml.push_str("</anchor></controlPr></control></mc:Choice></mc:AlternateContent>");
        Ok(())
    }

    fn properties(&self) -> String {
        let Some(cell) = &self.linked_cell else {
            return format!(
                "<formControlPr xmlns=\"{X14}\" objectType=\"Button\" lockText=\"1\"/>"
            );
        };
        let state = match self.state {
            1 => " checked=\"Checked\"",
            2 => " checked=\"Mixed\"",
            _ => "",
        };
        let no_three_d = if self.no_three_d {
            " noThreeD=\"1\""
        } else {
            ""
        };
        format!(
            "<formControlPr xmlns=\"{X14}\" objectType=\"CheckBox\" lockText=\"1\"{state}{no_three_d} fmlaLink=\"{}\"/>",
            escape_attr(cell),
        )
    }
}

pub(super) fn mix(
    editor: &XlsxEditor,
    part: &str,
    worksheet: &Document<'_>,
    drawing: &WorksheetDrawing,
    controls: &[ModernControl],
) -> Result<String> {
    let mut declarations = worksheet
        .root_element()
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "drawing")));
    let rid = declarations
        .next()
        .and_then(|node| node.attribute((REL, "id")))
        .context("generated worksheet drawing relationship missing")?;
    ensure!(
        declarations.next().is_none(),
        "duplicate worksheet drawing declarations"
    );
    let links = part_text(&editor.parts, &relationships_part_path(part))?;
    let links = Document::parse(&links)?;
    let mut matched = links
        .root_element()
        .children()
        .filter(|n| n.attribute("Id") == Some(rid));
    let link = matched
        .next()
        .context("generated worksheet drawing relationship unbound")?;
    ensure!(
        matched.next().is_none()
            && link.attribute("Type")
                == Some(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
                )
            && link.attribute("TargetMode").is_none()
            && resolve_part_target(
                part,
                link.attribute("Target").context("missing drawing target")?
            )? == drawing.part,
        "worksheet drawing identity differs from generated media drawing"
    );
    let xml = part_text(&editor.parts, &drawing.part)?;
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((XDR, "wsDr")),
        "unexpected generated drawing root"
    );
    let anchors = root.children().filter(Node::is_element).collect::<Vec<_>>();
    ensure!(
        anchors.len() == drawing.anchors.len()
            && anchors.iter().zip(&drawing.anchors).all(|(node, source)| {
                node.has_tag_name((XDR, "twoCellAnchor")) && node.range() == source.markup_range
            }),
        "drawing anchors changed after media generation"
    );
    let mut object_ids = drawing
        .anchors
        .iter()
        .map(|a| a.object_id)
        .collect::<BTreeSet<_>>();
    let mut frames = Vec::with_capacity(controls.len());
    for control in controls {
        ensure!(
            object_ids.insert(control.object_id),
            "conflicting drawing Obj identifier"
        );
        let mut fragment = String::new();
        control.drawing(&mut fragment, true)?;
        frames.push((control.object_offset, fragment));
    }
    let merged = drawing.merge_anchors(&xml, &frames)?;
    Document::parse(&merged).context("invalid combined media and control drawing")?;
    Ok(merged)
}

pub(super) fn apply(
    editor: &mut XlsxEditor,
    part: &str,
    sheet_index: usize,
    xml: &str,
    controls: &[ModernControl],
    mixed: Option<(&str, String)>,
) -> Result<String> {
    let mut drawing = format!(
        "<xdr:wsDr xmlns:xdr=\"{XDR}\" xmlns:a=\"{DRAWING_NS}\" xmlns:mc=\"{MC}\" xmlns:a14=\"{A14}\">"
    );
    let mut host = format!(
        "<mc:AlternateContent xmlns:mc=\"{MC}\" xmlns:x14=\"{X14}\" xmlns:xdr=\"{XDR}\" xmlns:r=\"{REL}\"><mc:Choice Requires=\"x14\"><controls>"
    );
    for control in controls {
        if mixed.is_none() {
            control.drawing(&mut drawing, false)?;
        }
        let file = format!("formControl{sheet_index}-{}.xml", control.shape_id);
        let id = relation(editor, part, "ctrlProp", &format!("../ctrlProps/{file}"))?;
        let path = format!("xl/ctrlProps/{file}");
        append(editor, &path, control.properties().into_bytes())?;
        content_type(
            editor,
            "Override",
            "PartName",
            &format!("/{path}"),
            "application/vnd.ms-excel.controlproperties+xml",
        )?;
        control.worksheet_control(&mut host, &id)?;
    }
    drawing.push_str("</xdr:wsDr>");
    host.push_str("</controls></mc:Choice></mc:AlternateContent>");

    let xml = if let Some((drawing_part, merged)) = mixed {
        editor.set_part_text(drawing_part, &merged)?;
        xml.to_owned()
    } else {
        let filename = format!("formControls{sheet_index}.xml");
        let id = relation(editor, part, "drawing", &format!("../drawings/{filename}"))?;
        let path = format!("xl/drawings/{filename}");
        append(editor, &path, drawing.into_bytes())?;
        content_type(
            editor,
            "Override",
            "PartName",
            &format!("/{path}"),
            "application/vnd.openxmlformats-officedocument.drawing+xml",
        )?;
        let attrs = BTreeMap::from([
            ("xmlns:r".to_owned(), REL.to_owned()),
            ("r:id".to_owned(), id),
        ]);
        upsert_root_child(
            xml,
            "drawing",
            &attrs,
            &Default::default(),
            "",
            sheet_order(),
        )?
    };
    insert_child_ordered(
        &xml,
        "worksheet",
        &host,
        None,
        &[
            "legacyDrawing",
            "legacyDrawingHF",
            "picture",
            "oleObjects",
            "AlternateContent",
            "webPublishItems",
            "tableParts",
            "extLst",
        ],
    )
}
