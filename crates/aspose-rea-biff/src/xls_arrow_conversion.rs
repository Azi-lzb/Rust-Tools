//! Native BIFF8 right arrows with one source-bound text run.
use super::{marker_xml, shapexml, word, Color, ShapeFrame, A, XDR};
use crate::{
    biff_records::{builtin_palette, WorkbookStyles},
    escape_text, escape_xstring,
    xls_font_conversion::font_index,
    xls_form_control_conversion::xls_form_control_caption::Caption,
    xls_picture_conversion::{attribute, DrawingGeometry},
    xls_picture_source::{one, properties, text, Node},
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Document;

pub(super) fn measure(
    shape: &Node<'_>,
    obj: &[u8],
    caption: &Caption,
    offset: usize,
    styles: &WorkbookStyles,
    geometry: impl FnOnce([u16; 9]) -> Result<DrawingGeometry>,
) -> Result<ShapeFrame> {
    ensure!(
        obj.len() == 26
            && word(obj, 4) == 0x1e
            && word(obj, 6) != 0
            && word(obj, 8) == 0x6011
            && obj[22..] == [0; 4],
        "unqualified arrow Obj fields"
    );
    // FtCmo reserved words do not participate in this source binding.
    ensure!(
        shape
            .children
            .iter()
            .map(|child| child.kind)
            .eq([0xf00a, 0xf00b, 0xf122, 0xf010, 0xf011, 0xf00d]),
        "unqualified arrow child records"
    );
    let fsp = one(shape, 0xf00a)?;
    ensure!(
        fsp.version == 2
            && fsp.instance == 13
            && fsp.payload.len() == 8
            && fsp.payload[4..] == [0, 10, 0, 0],
        "unqualified arrow shape flags"
    );
    check_alternate_shape(one(shape, 0xf122)?)?;
    let anchor = one(shape, 0xf010)?;
    ensure!(
        anchor.version == 0 && anchor.instance == 0 && anchor.payload.len() == 18,
        "unqualified arrow anchor"
    );
    let coords = std::array::from_fn(|i| word(anchor.payload, i * 2));
    ensure!(
        coords[0] == 0 && coords[1] < 256 && coords[5] < 256,
        "unqualified arrow placement"
    );
    let geometry = geometry(coords)?;
    let mut fill = None;
    let mut line = None;
    let mut stroke = None;
    let mut name = None;
    let fields = properties(one(shape, 0xf00b)?)?;
    ensure!(fields.len() == 13, "unqualified arrow property count");
    for p in fields {
        match (p.id, p.bid, p.complex, p.value) {
            (0x181, false, None, color) => fill = Some(Color::legacy(color)?),
            (0x1c0, false, None, color) => {
                let mut color = Color::legacy(color)?;
                color.alpha = None;
                line = Some(color);
            }
            (0x1cb, false, None, width @ 1..=20_116_800) => stroke = Some(width),
            (0x380, true, Some(_), _) => name = Some(text(&p)?),
            (0x80, false, None, _) => {} // OfficeArt text identifier bound through ClientTextbox.
            (0x7f, false, None, 0x40000)
            | (0x87, false, None, 1)
            | (0x8b, false, None, 2)
            | (0xbf, false, None, 0x1f001c)
            | (0x147, false, None, 0x3f63)
            | (0x1bf, false, None, 0x100010)
            | (0x1ff, false, None, 0x80008)
            | (0x3bf, false, None, 0x20000) => {}
            _ => bail!("unqualified arrow OfficeArt property {:#06x}", p.id),
        }
    }
    let font = styles
        .fonts
        .get(font_index(caption.font)?)
        .context("unbound arrow text font")?;
    let size = (font.height_pt * 100.0).round();
    ensure!(
        (100.0..=400000.0).contains(&size)
            && !font.name.is_empty()
            && !font.italic
            && !font.strike
            && font.underline == 0
            && font.escapement == 0,
        "unqualified arrow font"
    );
    ensure!(
        !caption.text.trim().is_empty()
            && caption.text.trim() == caption.text
            && !caption.text.contains(['\r', '\n']),
        "unqualified arrow text layout"
    );
    let [r, g, b] = styles
        .palette
        .get(&font.color_index)
        .copied()
        .or_else(|| builtin_palette(font.color_index))
        .context("unqualified arrow font color")?;
    let from = marker_xml("from", geometry.from);
    let to = marker_xml("to", geometry.to);
    let [x, y, cx, cy] = geometry.transform;
    let id = word(obj, 6);
    let name = attribute(
        &name
            .filter(|name| !name.is_empty())
            .context("missing source arrow name")?,
    );
    let face = attribute(&font.name);
    let size = size as u32;
    let bold = u8::from(font.bold);
    let stroke = stroke.context("missing source arrow line width")?;
    let label = escape_text(&escape_xstring(&caption.text));
    let fill = fill.context("missing source arrow fill")?.xml();
    let line = line.context("missing source arrow line color")?.xml();
    let markup = format!(
        concat!(
            "<xdr:twoCellAnchor>{from}{to}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/>",
            "<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/>",
            "<a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rightArrow\"/>",
            "<a:solidFill>{fill}</a:solidFill><a:ln w=\"{stroke}\"><a:solidFill>{line}</a:solidFill></a:ln></xdr:spPr>",
            "<xdr:txBody><a:bodyPr lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" vert=\"horz\" anchor=\"ctr\" anchorCtr=\"1\"/>",
            "<a:p><a:pPr/><a:r><a:rPr lang=\"en-US\" sz=\"{size}\" b=\"{bold}\" i=\"0\" u=\"none\" baseline=\"0\">",
            "<a:solidFill><a:srgbClr val=\"{r:02X}{g:02X}{b:02X}\"/></a:solidFill>",
            "<a:latin typeface=\"{face}\"/><a:ea typeface=\"{face}\"/><a:cs typeface=\"{face}\"/>",
            "</a:rPr><a:t>{label}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>"
        ),
        from=from, to=to, id=id, name=name, x=x, y=y, cx=cx, cy=cy, fill=fill,
        stroke=stroke, line=line, size=size, bold=bold, r=r, g=g, b=b, face=face, label=label
    );
    Ok(ShapeFrame { offset, id, markup })
}

fn check_alternate_shape(node: &Node<'_>) -> Result<()> {
    let fields = properties(node)?;
    let [line, blob] = fields.as_slice() else {
        bail!("unqualified alternate arrow property count");
    };
    ensure!(
        line.id == 0x1ff
            && !line.bid
            && line.complex.is_none()
            && line.value == 0x400000
            && blob.id == 0x3a9,
        "unqualified alternate arrow properties"
    );
    let raw = blob.complex.context("missing alternate arrow data")?;
    ensure!(
        raw.len() <= 1024 * 1024,
        "alternate arrow data exceeds size bound"
    );
    let xml = shapexml(raw)?;
    let doc = Document::parse(&xml)?;
    let mut shapes = doc.descendants().filter(|n| n.has_tag_name((XDR, "sp")));
    let shape = shapes.next().context("missing alternate arrow shape")?;
    ensure!(
        shapes.next().is_none()
            && shape.attribute("macro").is_none_or(str::is_empty)
            && shape.attribute("textlink").is_none_or(str::is_empty)
            && shape
                .descendants()
                .any(|n| n.has_tag_name((A, "prstGeom"))
                    && n.attribute("prst") == Some("rightArrow")),
        "unqualified alternate arrow shape"
    );
    Ok(())
}
