//! Qualified root worksheet rectangles from BIFF8 OfficeArt and metroBlob.
use crate::biff_records::WorkbookStyles;
use crate::xls_drawing_grid::WorkbookGrid;
use crate::xls_picture_conversion::{attribute, legacy_geometry, DrawingGeometry};
use crate::xls_picture_source::{
    collect_stream, nodes, object, one, properties, root_drawing_order, root_picture_context, text,
    visit, DrawingStream, Node,
};
use crate::xls_upper_column_conversion::ImportedColumns;
use crate::{escape_text, escape_xstring};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node as XmlNode};
use std::collections::BTreeMap;
use std::io::{Cursor, Read};

#[path = "xls_arrow_conversion.rs"]
mod arrow;

const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const SHAPE_XML: &str = "http://schemas.microsoft.com/office/2006/relationships/shapeXml";
const A16: &str = "http://schemas.microsoft.com/office/drawing/2014/main";
const CREATION_EXT: &str = "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}";
const EMU_PER_PIXEL: u64 = 9525;

type Record = (u16, usize, usize);

pub(crate) struct ShapeFrame {
    pub(crate) offset: usize,
    pub(crate) id: u16,
    pub(crate) markup: String,
}

struct Color {
    rgb: bool,
    value: String,
    shade: Option<u32>,
    alpha: Option<u32>,
}

impl Color {
    fn parse(node: XmlNode<'_, '_>) -> Result<Self> {
        let rgb = node.has_tag_name((A, "srgbClr"));
        let value = node
            .attribute("val")
            .context("drawing color value missing")?;
        ensure!(
            (rgb && value.len() == 6 && value.bytes().all(|ch| ch.is_ascii_hexdigit()))
                || (node.has_tag_name((A, "schemeClr"))
                    && matches!(
                        value,
                        "accent1"
                            | "accent2"
                            | "accent3"
                            | "accent4"
                            | "accent5"
                            | "accent6"
                            | "tx1"
                            | "tx2"
                            | "bg1"
                            | "bg2"
                    )),
            "unqualified rectangle color"
        );
        ensure!(node.attributes().len() == 1, "unqualified color attributes");
        let mut shade = None;
        let mut alpha = None;
        for modifier in node.children().filter(XmlNode::is_element) {
            let value = modifier
                .attribute("val")
                .context("color modifier missing value")?
                .parse()?;
            ensure!(
                value <= 100000
                    && modifier.attributes().len() == 1
                    && modifier.children().all(|node| !node.is_element()),
                "unqualified color modifier"
            );
            match modifier.tag_name().name() {
                "shade"
                    if modifier.has_tag_name((A, "shade"))
                        && shade.is_none()
                        && alpha.is_none() =>
                {
                    shade = Some(value)
                }
                "alpha" if modifier.has_tag_name((A, "alpha")) && alpha.is_none() => {
                    alpha = Some(value)
                }
                _ => anyhow::bail!("unqualified rectangle color modifier"),
            }
        }
        Ok(Self {
            rgb,
            value: value.to_owned(),
            shade,
            alpha,
        })
    }

    fn legacy(value: u32) -> Result<Self> {
        ensure!(value <= 0x00ff_ffff, "unqualified legacy rectangle color");
        Ok(Self {
            rgb: true,
            value: value.to_le_bytes()[..3]
                .iter()
                .map(|byte| format!("{byte:02X}"))
                .collect(),
            shade: None,
            alpha: Some(100000),
        })
    }

    fn xml(&self) -> String {
        let tag = if self.rgb { "srgbClr" } else { "schemeClr" };
        let mut modifiers = String::new();
        if let Some(shade) = self.shade {
            modifiers.push_str(&format!("<a:shade val=\"{shade}\"/>"));
        }
        if let Some(alpha) = self.alpha {
            modifiers.push_str(&format!("<a:alpha val=\"{alpha}\"/>"));
        }
        format!("<a:{tag} val=\"{}\">{modifiers}</a:{tag}>", self.value)
    }
}

fn child<'a, 'i>(node: XmlNode<'a, 'i>, ns: &str, name: &str) -> Result<XmlNode<'a, 'i>> {
    let mut nodes = node
        .children()
        .filter(|child| child.has_tag_name((ns, name)));
    let result = nodes
        .next()
        .with_context(|| format!("rectangle {name} missing"))?;
    ensure!(nodes.next().is_none(), "duplicate rectangle {name}");
    Ok(result)
}

fn single<'a, 'i>(node: XmlNode<'a, 'i>) -> Result<XmlNode<'a, 'i>> {
    let mut elements = node.children().filter(XmlNode::is_element);
    let result = elements
        .next()
        .context("rectangle node has no child element")?;
    ensure!(
        elements.next().is_none(),
        "unqualified rectangle child elements"
    );
    Ok(result)
}

fn element_count(node: XmlNode<'_, '_>) -> usize {
    node.children().filter(XmlNode::is_element).count()
}

fn read_part<R: Read + std::io::Seek>(zip: &mut zip::ZipArchive<R>, name: &str) -> Result<String> {
    let part = zip.by_name(name)?;
    ensure!(part.size() <= 1024 * 1024, "oversized rectangle OPC part");
    let mut text = String::new();
    part.take(1024 * 1024 + 1).read_to_string(&mut text)?;
    ensure!(
        text.len() <= 1024 * 1024,
        "oversized inflated rectangle OPC part"
    );
    Ok(text)
}

fn shapexml(blob: &[u8]) -> Result<String> {
    let mut zip = zip::ZipArchive::new(Cursor::new(blob))?;
    ensure!(zip.len() == 4, "unqualified rectangle OPC layout");
    let links = read_part(&mut zip, "_rels/.rels")?;
    let doc = Document::parse(&links)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((REL, "Relationships")),
        "invalid rectangle OPC relationships"
    );
    let mut targets = root.children().filter(|node| {
        node.has_tag_name((REL, "Relationship")) && node.attribute("Type") == Some(SHAPE_XML)
    });
    let target = targets
        .next()
        .context("rectangle shapeXml relationship missing")?;
    ensure!(
        targets.next().is_none() && target.attribute("TargetMode").is_none(),
        "unqualified rectangle shapeXml relationship"
    );
    let name = target
        .attribute("Target")
        .context("missing rectangle shapeXml target")?;
    ensure!(
        name == "drs/shapexml.xml",
        "unqualified rectangle shapeXml target"
    );
    read_part(&mut zip, name)
}

fn marker(node: XmlNode<'_, '_>) -> Result<[u64; 4]> {
    ensure!(
        element_count(node) == 4 && node.attributes().len() == 0,
        "unqualified rectangle marker"
    );
    let mut pos = [0; 4];
    for (value, name) in pos.iter_mut().zip(["col", "colOff", "row", "rowOff"]) {
        *value = child(node, XDR, name)?
            .text()
            .context("rectangle marker value missing")?
            .parse()?;
    }
    ensure!(
        pos[0] < 256 && pos[2] <= 65535 && pos[1] <= 1_000_000_000 && pos[3] <= 1_000_000_000,
        "rectangle marker beyond supported BIFF8 bounds"
    );
    Ok(pos)
}

fn metro_geometry(
    from: [u64; 4],
    to: [u64; 4],
    grid: &WorkbookGrid,
    sheet: &str,
) -> Result<DrawingGeometry> {
    let grid = grid.sheet(sheet)?;
    let point = |[col, x, row, y]: [u64; 4]| -> Result<(u64, u64)> {
        let column = |i| {
            grid.column(i)
                .pixels
                .value()
                .context("rectangle column metric UNKNOWN")
        };
        let height = |i| {
            grid.row_pixels(i)
                .value()
                .context("rectangle row metric UNKNOWN")
        };
        let mut px = 0;
        let mut py = 0;
        for i in 0..col as u16 {
            px += u64::from(column(i)?) * EMU_PER_PIXEL;
        }
        for i in 0..row as u16 {
            py += u64::from(height(i)?) * EMU_PER_PIXEL;
        }
        // The target retains the marker's offset even when the corresponding
        // grid band is hidden, while the physical transform omits that offset.
        Ok((
            px + if column(col as u16)? == 0 { 0 } else { x },
            py + if height(row as u16)? == 0 { 0 } else { y },
        ))
    };
    let (x, y) = point(from)?;
    let (right, bottom) = point(to)?;
    ensure!(right >= x && bottom >= y, "reversed rectangle transform");
    Ok(DrawingGeometry {
        from,
        to,
        transform: [x, y, right - x, bottom - y],
    })
}

struct Rectangle {
    geometry: DrawingGeometry,
    edit_as: &'static str,
    fill: Color,
    line: Color,
    line_width: Option<u32>,
    style: Option<Vec<(String, Color)>>,
    run: Option<(String, Color)>,
    creation_id: Option<String>,
}

fn edit_as(value: Option<&str>) -> Result<&'static str> {
    match value {
        None => Ok(""),
        Some("oneCell") => Ok(" editAs=\"oneCell\""),
        Some("absolute") => Ok(" editAs=\"absolute\""),
        _ => anyhow::bail!("unqualified rectangle anchor placement"),
    }
}

fn metro_rectangle(blob: &[u8], grid: &WorkbookGrid, sheet: &str) -> Result<Rectangle> {
    let xml = shapexml(blob)?;
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((XDR, "anchor")),
        "unqualified embedded rectangle root"
    );
    let anchor = single(root)?;
    ensure!(
        anchor.has_tag_name((XDR, "twoCellAnchor")) && element_count(anchor) == 4,
        "unqualified embedded rectangle anchor"
    );
    let from = marker(child(anchor, XDR, "from")?)?;
    let to = marker(child(anchor, XDR, "to")?)?;
    let shape = child(anchor, XDR, "sp")?;
    ensure!(
        element_count(shape) == 4
            && anchor.attributes().len() <= 1
            && anchor.attributes().all(|item| item.name() == "editAs"),
        "unqualified embedded rectangle shape"
    );
    let p = child(shape, XDR, "spPr")?;
    let preset = child(p, A, "prstGeom")?;
    let xfrm = child(p, A, "xfrm")?;
    ensure!(
        preset.attribute("prst") == Some("rect")
            && element_count(preset) == 0
            && xfrm.attributes().len() == 0
            && element_count(p) == 4,
        "unqualified embedded rectangle geometry"
    );
    let line = child(p, A, "ln")?;
    ensure!(
        line.attributes().len() == 0 && element_count(line) == 1,
        "unqualified embedded rectangle line"
    );
    let style_node = child(shape, XDR, "style")?;
    ensure!(
        element_count(style_node) == 4,
        "unqualified rectangle style"
    );
    let style = ["lnRef", "fillRef", "effectRef", "fontRef"]
        .into_iter()
        .map(|key| {
            let item = child(style_node, A, key)?;
            let index = item
                .attribute("idx")
                .context("rectangle style index missing")?;
            ensure!(
                item.attributes().len() == 1
                    && (index.parse::<u32>().is_ok()
                        || (key == "fontRef" && matches!(index, "major" | "minor" | "none"))),
                "unqualified rectangle style index"
            );
            Ok((index.to_owned(), Color::parse(single(item)?)?))
        })
        .collect::<Result<Vec<_>>>()?;
    let body = child(shape, XDR, "txBody")?;
    ensure!(
        element_count(body) == 2
            && child(body, A, "bodyPr")?.attributes().len() == 0
            && element_count(child(body, A, "bodyPr")?) == 0,
        "unqualified rectangle text body"
    );
    let paragraph = child(body, A, "p")?;
    let run = child(paragraph, A, "r")?;
    let rpr = child(run, A, "rPr")?;
    let value = child(run, A, "t")?;
    ensure!(
        element_count(paragraph) == 1
            && element_count(run) == 2
            && value.attributes().len() == 0
            && element_count(value) == 0
            && rpr.attributes().len() == 3
            && rpr.attribute("lang") == Some("en-US")
            && rpr.attribute("u") == Some("none")
            && rpr.attribute("baseline") == Some("0")
            && element_count(rpr) == 1,
        "unqualified rectangle text run"
    );
    let nv = child(child(shape, XDR, "nvSpPr")?, XDR, "cNvPr")?;
    let ext = single(child(nv, A, "extLst")?)?;
    ensure!(
        ext.has_tag_name((A, "ext")) && ext.attribute("uri") == Some(CREATION_EXT),
        "unqualified rectangle creation extension"
    );
    let guid = single(ext)?;
    let id = guid
        .attribute("id")
        .context("missing rectangle creation ID")?;
    ensure!(
        guid.has_tag_name((A16, "creationId"))
            && id.len() == 38
            && id.starts_with('{')
            && id.ends_with('}')
            && id[1..37].split('-').map(str::len).eq([8, 4, 4, 4, 12])
            && id[1..37]
                .bytes()
                .all(|byte| byte.is_ascii_hexdigit() || byte == b'-'),
        "unqualified rectangle source creation ID"
    );
    Ok(Rectangle {
        geometry: metro_geometry(from, to, grid, sheet)?,
        edit_as: edit_as(anchor.attribute("editAs"))?,
        fill: Color::parse(single(child(p, A, "solidFill")?)?)?,
        line: Color::parse(single(child(line, A, "solidFill")?)?)?,
        line_width: None,
        style: Some(style),
        run: Some((
            value.text().unwrap_or("").to_owned(),
            Color::parse(single(child(rpr, A, "solidFill")?)?)?,
        )),
        creation_id: Some(id.to_owned()),
    })
}

fn word(data: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([data[at], data[at + 1]])
}

fn measurement(
    shape: &Node<'_>,
    obj: &[u8],
    data: &[u8],
    offset: usize,
    grid: &WorkbookGrid,
    sheet: &str,
    ordinal: Option<usize>,
) -> Result<ShapeFrame> {
    let fsp = one(shape, 0xf00a)?;
    ensure!(
        fsp.instance == 1
            && fsp.version == 2
            && fsp.payload.len() == 8
            && fsp.payload[4..] == [0, 10, 0, 0]
            && word(obj, 8) == 0x6011,
        "unqualified root rectangle FSP/Obj flags"
    );
    ensure!(
        shape.children.iter().all(|node| matches!(
            node.kind,
            0xf00a | 0xf00b | 0xf010 | 0xf011 | 0xf00d | 0xf122
        )),
        "unqualified root rectangle child record"
    );
    let props = properties(one(shape, 0xf00b)?)?;
    let name = props
        .iter()
        .find(|item| item.id == 0x380)
        .map(text)
        .transpose()?
        .filter(|value| !value.is_empty());
    let name = match name {
        Some(name) => name,
        None => format!(
            "Rectangle {}",
            ordinal.context("rectangle default drawing ordinal UNKNOWN")?
        ),
    };
    let colors: BTreeMap<_, _> = props.iter().map(|item| (item.id, item.value)).collect();
    for (key, value) in [
        (0xbf, 0x80008),
        (0x180, 0),
        (0x182, 0x10000),
        (0x1bf, 0x100010),
        (0x1c1, 0x10000),
        (0x1ff, 0x80008),
    ] {
        ensure!(
            colors.get(&key) == Some(&value),
            "unqualified legacy rectangle property {key:#x}"
        );
    }
    ensure!(
        props.iter().all(|item| {
            item.id == 0x380
                || (matches!(
                    item.id,
                    0xbf | 0x180 | 0x181 | 0x182 | 0x1bf | 0x1c0 | 0x1c1 | 0x1ff
                ) && item.complex.is_none()
                    && !item.bid)
        }),
        "unqualified rectangle primary properties"
    );
    let result = if let Some(table) = shape.children.iter().find(|child| child.kind == 0xf122) {
        let table = properties(table)?;
        let [prop] = table.as_slice() else {
            anyhow::bail!("unqualified rectangle tertiary properties")
        };
        ensure!(prop.id == 0x3a9, "unqualified rectangle alternate property");
        metro_rectangle(
            prop.complex.context("empty rectangle metroBlob")?,
            grid,
            sheet,
        )?
    } else {
        ensure!(
            shape.children.len() == 4
                && data
                    .get(offset + 4 + obj.len()..offset + 6 + obj.len())
                    .is_none_or(|next| next != [0xb6, 1]),
            "unqualified legacy rectangle text"
        );
        let anchor = one(shape, 0xf010)?;
        ensure!(
            anchor.payload.len() == 18 && anchor.version == 0 && anchor.instance == 0,
            "invalid rectangle legacy anchor"
        );
        let a = std::array::from_fn(|i| word(anchor.payload, i * 2));
        ensure!(
            a[1] < 256 && a[5] < 256 && a[2] < 1024 && a[6] < 1024 && a[4] < 256 && a[8] < 256,
            "unqualified legacy rectangle anchor fractions"
        );
        Rectangle {
            geometry: legacy_geometry(sheet, a, grid)?,
            edit_as: match a[0] {
                0 => edit_as(None)?,
                2 => edit_as(Some("oneCell"))?,
                3 => edit_as(Some("absolute"))?,
                _ => anyhow::bail!("unqualified legacy rectangle placement"),
            },
            fill: Color::legacy(*colors.get(&0x181).context("rectangle fill missing")?)?,
            line: Color::legacy(*colors.get(&0x1c0).context("rectangle border missing")?)?,
            line_width: Some(9525),
            style: None,
            run: None,
            creation_id: None,
        }
    };
    let id = word(obj, 6);
    ensure!(id != 0, "invalid rectangle Obj ID");
    Ok(ShapeFrame {
        id,
        offset,
        markup: result.markup(id, &name),
    })
}

impl Rectangle {
    fn markup(&self, id: u16, name: &str) -> String {
        let from = marker_xml("from", self.geometry.from);
        let to = marker_xml("to", self.geometry.to);
        let [x, y, cx, cy] = self.geometry.transform;
        let name = attribute(name);
        let extension = self.creation_id.as_ref().map_or_else(String::new, |id| format!(
            "<a:extLst><a:ext uri=\"{CREATION_EXT}\"><a16:creationId xmlns:a16=\"{A16}\" id=\"{id}\"/></a:ext></a:extLst>"));
        let mut style = String::new();
        if let Some(fields) = &self.style {
            style.push_str("<xdr:style>");
            for (key, (idx, color)) in ["lnRef", "fillRef", "effectRef", "fontRef"]
                .into_iter()
                .zip(fields)
            {
                style.push_str(&format!("<a:{key} idx=\"{idx}\">{}</a:{key}>", color.xml()));
            }
            style.push_str("</xdr:style>");
        }
        let text = self.run.as_ref().map_or_else(
            || "<a:bodyPr lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" upright=\"1\"/><a:p/>".to_owned(),
            |(text, color)| format!("<a:bodyPr/><a:p><a:pPr/><a:r><a:rPr lang=\"en-US\" u=\"none\" baseline=\"0\"><a:solidFill>{}</a:solidFill></a:rPr><a:t>{}</a:t></a:r></a:p>",
                color.xml(), escape_text(&escape_xstring(text))),
        );
        let line_width = self
            .line_width
            .map_or_else(String::new, |w| format!(" w=\"{w}\""));
        format!(concat!(
            "<xdr:twoCellAnchor{edit_as}>{from}{to}<xdr:sp>",
            "<xdr:nvSpPr><xdr:cNvPr id=\"{id}\" name=\"{name}\">{extension}</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr>",
            "<xdr:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm>",
            "<a:prstGeom prst=\"rect\"/><a:solidFill>{fill}</a:solidFill>",
            "<a:ln{line_width}><a:solidFill>{line}</a:solidFill></a:ln></xdr:spPr>{style}",
            "<xdr:txBody>{text}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>"),
            edit_as=self.edit_as, from=from, to=to, id=id, name=name, extension=extension,
            x=x, y=y, cx=cx, cy=cy, fill=self.fill.xml(), line_width=line_width, line=self.line.xml(), style=style, text=text)
    }
}

fn marker_xml(tag: &str, [col, x, row, y]: [u64; 4]) -> String {
    format!(
        "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>{x}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{y}</xdr:rowOff></xdr:{tag}>"
    )
}

fn worksheet(
    raw: &[u8],
    records: &[Record],
    drawing: &DrawingStream,
    grid: &WorkbookGrid,
    sheet: &str,
    imported: &ImportedColumns,
    styles: Option<&WorkbookStyles>,
) -> Result<Vec<ShapeFrame>> {
    let root = nodes(&drawing.bytes, 0, 0)?;
    let order = root_drawing_order(&root, raw, records, drawing);
    let mut shapes = Vec::new();
    visit(&root, 0xf004, &mut shapes);
    let mut result = Vec::new();
    for shape in shapes {
        let Ok(client) = one(shape, 0xf011) else {
            continue;
        };
        if one(shape, 0xf00a).is_ok_and(|fsp| fsp.instance == 13) {
            let frame = (|| {
                ensure!(root_picture_context(&root, shape.at, &[]), "nested arrow");
                let (offset, obj) =
                    crate::xls_picture_source::bind_client_object(raw, records, drawing, client)?;
                let caption = crate::xls_form_control_conversion::xls_form_control_caption::read(
                    raw, records, drawing, shape,
                )?;
                arrow::measure(
                    shape,
                    obj,
                    &caption,
                    offset,
                    styles.context("arrow font table unavailable")?,
                    |anchor| {
                        crate::xls_picture_conversion::geometry_from_imported_columns(
                            sheet, anchor, grid, imported,
                        )
                    },
                )
            })();
            match frame {
                Ok(frame) => result.push(frame),
                Err(error) => eprintln!(
                    "drawing-source-gap sheet={sheet:?} shape_offset={} reason={error:#}",
                    shape.at
                ),
            }
            continue;
        }
        let Ok((offset, obj)) = object(raw, records, drawing, client) else {
            continue;
        };
        if word(obj, 4) != 2 {
            continue;
        }
        if !root_picture_context(&root, shape.at, &[]) {
            eprintln!("rectangle-open sheet={sheet:?} offset={offset} reason=nested rectangle");
            continue;
        }
        let ordinal = order
            .as_ref()
            .and_then(|offsets| offsets.binary_search(&shape.at).ok())
            .map(|index| index + 1);
        match measurement(shape, obj, raw, offset, grid, sheet, ordinal) {
            Ok(frame) => result.push(frame),
            Err(error) => {
                eprintln!("rectangle-open sheet={sheet:?} offset={offset} reason={error:#}")
            }
        }
    }
    Ok(result)
}

pub(crate) fn read_frames(
    raw: &[u8],
    groups: &[(String, Vec<Record>)],
    imported: &ImportedColumns,
    styles: Option<&WorkbookStyles>,
) -> BTreeMap<String, Vec<ShapeFrame>> {
    let mut result = BTreeMap::new();
    let mut grid = None;
    for (sheet, records) in groups.iter().skip(1) {
        let count = records
            .iter()
            .filter(|&&(kind, at, size)| {
                kind == 0x005d
                    && size >= 22
                    && word(raw, at + 4) == 0x15
                    && matches!(word(raw, at + 8), 2 | 0x1e)
            })
            .count();
        if count == 0 {
            continue;
        }
        let drawing = collect_stream(raw, records, 0x00ec);
        let frames = grid
            .get_or_insert_with(|| WorkbookGrid::parse(raw))
            .as_ref()
            .map_err(|error| anyhow::anyhow!("{error:#}"))
            .and_then(|grid| worksheet(raw, records, &drawing, grid, sheet, imported, styles));
        match frames {
            Ok(frames) => {
                if frames.len() != count {
                    eprintln!("drawing-source-gap sheet={sheet:?} source={count} qualified={} unmatched Obj or shape", frames.len());
                }
                if !frames.is_empty() {
                    result.insert(sheet.clone(), frames);
                }
            }
            Err(error) => {
                eprintln!("drawing-source-gap sheet={sheet:?} source={count} reason={error:#}")
            }
        }
    }
    result
}
