use crate::biff::word;
use crate::office_art::ArtRecord;
use crate::package::escape_text;
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::fmt::Write;
use std::io::{Cursor, Read};
use zip::ZipArchive;

const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const A16: &str = "http://schemas.microsoft.com/office/drawing/2014/main";

/// A single ungrouped preset from a down-saved Excel drawing. The output is
/// built from validated fields, without importing relationships or markup.
pub(super) struct MetroShape {
    movement: &'static str,
    markers: [[u64; 4]; 2],
    pub transform: [u64; 4],
    pub line_width: u32,
    text: String,
}

pub(super) fn read(
    record: &ArtRecord<'_>,
    object_id: u16,
    geometry: &str,
    name: &str,
    legacy_text: &str,
) -> Result<MetroShape> {
    let data = record.payload;
    ensure!(
        record.version == 3 && record.instance == 1 && data.len() >= 6 && word(data) == 0xc3a9,
        "UNSUPPORTED: OfficeArt tertiary properties other than a single metroBlob"
    );
    ensure!(
        usize::try_from(u32::from_le_bytes(data[2..6].try_into()?))? == data.len() - 6,
        "invalid OfficeArt metroBlob size"
    );
    let mut archive = ZipArchive::new(Cursor::new(&data[6..])).context("open shape metroBlob")?;
    let relationships = read_xml(&mut archive, "_rels/.rels")?;
    let relationships = Document::parse(&relationships)?;
    const REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    let root = relationships.root_element();
    ensure!(
        root.has_tag_name((REL_NS, "Relationships")),
        "invalid metroBlob relationships"
    );
    let mut saw_shape = false;
    for relation in root.children().filter(Node::is_element) {
        ensure!(
            relation.has_tag_name((REL_NS, "Relationship"))
                && relation.attribute("TargetMode").is_none(),
            "invalid or external metroBlob relationship"
        );
        match (relation.attribute("Type"), relation.attribute("Target")) {
            (
                Some("http://schemas.microsoft.com/office/2006/relationships/shapeXml"),
                Some("drs/shapexml.xml"),
            ) if !saw_shape => saw_shape = true,
            (
                Some("http://schemas.microsoft.com/office/2006/relationships/downRev"),
                Some("drs/downrev.xml"),
            ) => (),
            _ => anyhow::bail!("UNSUPPORTED: metroBlob relationship"),
        }
    }
    ensure!(saw_shape, "metroBlob has no authoritative shape part");
    let xml = read_xml(&mut archive, "drs/shapexml.xml")?;
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((XDR, "anchor")) && root.attributes().len() == 0,
        "invalid metroBlob root"
    );
    let [anchor] = children(root, [(XDR, "twoCellAnchor")])?;
    ensure!(
        anchor
            .attributes()
            .all(|attr| attr.namespace().is_none() && attr.name() == "editAs"),
        "UNSUPPORTED: metroBlob anchor attributes"
    );
    let movement = match anchor.attribute("editAs") {
        None | Some("twoCell") => "twoCell",
        Some("oneCell") => "oneCell",
        Some("absolute") => "absolute",
        _ => anyhow::bail!("invalid metroBlob anchor movement"),
    };
    let [from, to, shape, client] = children(
        anchor,
        [(XDR, "from"), (XDR, "to"), (XDR, "sp"), (XDR, "clientData")],
    )?;
    empty_without_attributes(client)?;
    ensure!(
        shape.attributes().len() == 0,
        "UNSUPPORTED: metroBlob shape attributes or macro"
    );
    let [nonvisual, properties, style, body] = children(
        shape,
        [
            (XDR, "nvSpPr"),
            (XDR, "spPr"),
            (XDR, "style"),
            (XDR, "txBody"),
        ],
    )?;
    let [identity, specifics] = children(nonvisual, [(XDR, "cNvPr"), (XDR, "cNvSpPr")])?;
    empty_without_attributes(specifics)?;
    ensure!(
        identity
            .attribute("id")
            .and_then(|id| id.parse::<u16>().ok())
            == Some(object_id)
            && identity.attribute("name") == Some(name)
            && identity.attributes().len() == 2,
        "UNSUPPORTED: metroBlob and BIFF shape identities disagree"
    );
    let [extensions] = children(identity, [(A, "extLst")])?;
    let [creation] = children(extensions, [(A, "ext")])?;
    let [creation_id] = children(creation, [(A16, "creationId")])?;
    ensure!(
        creation.attribute("uri") == Some("{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}")
            && creation_id.attribute("id").is_some()
            && creation_id.children().all(|child| !child.is_element()),
        "UNSUPPORTED: metroBlob shape extensions"
    );
    ensure!(
        properties.attributes().len() == 0,
        "UNSUPPORTED: metroBlob shape properties"
    );
    let [matrix, preset, fill, line] = children(
        properties,
        [(A, "xfrm"), (A, "prstGeom"), (A, "solidFill"), (A, "ln")],
    )?;
    ensure!(
        preset.attribute("prst") == Some(geometry)
            && preset.attributes().len() == 1
            && preset.children().all(|node| !node.is_element()),
        "metroBlob preset does not match OfficeArt geometry"
    );
    ensure!(
        matrix.attributes().len() == 0 && line.attributes().len() == 0,
        "UNSUPPORTED: metroBlob rotation or explicit line styling"
    );
    let [offset, extent] = children(matrix, [(A, "off"), (A, "ext")])?;
    let [x, y] = pair(offset, ["x", "y"])?;
    let [cx, cy] = pair(extent, ["cx", "cy"])?;
    ensure!(cx > 0 || cy > 0, "metroBlob has no shape extent");
    let [line_fill] = children(line, [(A, "solidFill")])?;
    scheme(fill, "accent1", false)?;
    scheme(line_fill, "accent1", true)?;
    let [line_style, fill_style, effect_style, font_style] = children(
        style,
        [
            (A, "lnRef"),
            (A, "fillRef"),
            (A, "effectRef"),
            (A, "fontRef"),
        ],
    )?;
    for (entry, idx, color, shade) in [
        (line_style, "2", "accent1", true),
        (fill_style, "1", "accent1", false),
        (effect_style, "0", "accent1", false),
        (font_style, "minor", "tx1", false),
    ] {
        ensure!(
            entry.attribute("idx") == Some(idx) && entry.attributes().len() == 1,
            "UNSUPPORTED: metroBlob theme style index"
        );
        scheme(entry, color, shade)?;
    }
    let [body_properties, paragraph] = children(body, [(A, "bodyPr"), (A, "p")])?;
    empty_without_attributes(body_properties)?;
    let [run] = children(paragraph, [(A, "r")])?;
    let [run_properties, text] = children(run, [(A, "rPr"), (A, "t")])?;
    ensure!(
        run_properties.attribute("lang") == Some("en-US")
            && run_properties.attribute("u") == Some("none")
            && run_properties.attribute("baseline") == Some("0")
            && run_properties.attributes().len() == 3,
        "UNSUPPORTED: metroBlob text formatting"
    );
    let [text_fill] = children(run_properties, [(A, "solidFill")])?;
    scheme(text_fill, "tx1", false)?;
    ensure!(
        text.attributes().len() == 0 && text.children().all(|node| node.is_text()),
        "UNSUPPORTED: metroBlob non-plain text"
    );
    ensure!(
        text.text().unwrap_or("") == legacy_text,
        "metroBlob and BIFF TxO text disagree"
    );
    ensure!(
        [nonvisual, style, body, paragraph, run]
            .iter()
            .all(|node| node.attributes().len() == 0),
        "UNSUPPORTED: extra metroBlob attributes"
    );
    let markers = [marker(from)?, marker(to)?];
    let [[c0, dx0, r0, dy0], [c1, dx1, r1, dy1]] = markers;
    let ordered = |start, end, extent| {
        if extent == 0 {
            start == end
        } else {
            start < end
        }
    };
    ensure!(
        ordered((c0, dx0), (c1, dx1), cx) && ordered((r0, dy0), (r1, dy1), cy),
        "invalid metroBlob anchor order or extent"
    );
    Ok(MetroShape {
        movement,
        markers,
        transform: [x, y, cx, cy],
        // Width from the Office 2013+ built-in style's second line entry.
        line_width: 12700,
        text: escape_text(legacy_text)?,
    })
}

impl MetroShape {
    pub(super) fn write_anchor(&self, xml: &mut String) -> Result<()> {
        write!(
            xml,
            "<xdr:twoCellAnchor xmlns:xdr=\"{XDR}\" xmlns:a=\"{A}\" editAs=\"{}\">",
            self.movement
        )?;
        for (tag, [col, dx, row, dy]) in ["from", "to"].into_iter().zip(self.markers) {
            write!(xml, "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>{dx}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{dy}</xdr:rowOff></xdr:{tag}>")?;
        }
        Ok(())
    }

    pub(super) fn write_text(&self, xml: &mut String) -> Result<()> {
        write!(xml, "<xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr lang=\"en-US\" u=\"none\" baseline=\"0\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill><a:latin typeface=\"Calibri\"/></a:rPr><a:t>{}</a:t></a:r></a:p></xdr:txBody>", self.text)?;
        Ok(())
    }
}

fn children<'a, 'input, const N: usize>(
    parent: Node<'a, 'input>,
    expected: [(&str, &str); N],
) -> Result<[Node<'a, 'input>; N]> {
    let mut nodes = parent.children().filter(Node::is_element);
    let mut output = [parent; N];
    for (slot, (ns, tag)) in output.iter_mut().zip(expected) {
        *slot = nodes
            .next()
            .filter(|node| node.has_tag_name((ns, tag)))
            .with_context(|| format!("unexpected or missing metroBlob element {tag}"))?;
    }
    ensure!(
        nodes.next().is_none(),
        "UNSUPPORTED: extra metroBlob elements"
    );
    Ok(output)
}

fn empty_without_attributes(node: Node<'_, '_>) -> Result<()> {
    ensure!(
        node.attributes().len() == 0 && node.children().all(|child| !child.is_element()),
        "UNSUPPORTED: non-empty metroBlob option"
    );
    Ok(())
}

fn scheme(node: Node<'_, '_>, color: &str, shade: bool) -> Result<()> {
    let [node] = children(node, [(A, "schemeClr")])?;
    ensure!(
        node.attribute("val") == Some(color) && node.attributes().len() == 1,
        "UNSUPPORTED: metroBlob theme color"
    );
    if shade {
        let [item] = children(node, [(A, "shade")])?;
        ensure!(
            item.attribute("val") == Some("50000")
                && item.attributes().len() == 1
                && item.children().all(|child| !child.is_element()),
            "UNSUPPORTED: metroBlob shade"
        );
    } else {
        ensure!(
            node.children().all(|child| !child.is_element()),
            "UNSUPPORTED: metroBlob color transforms"
        );
    }
    Ok(())
}

fn pair(node: Node<'_, '_>, [first, second]: [&str; 2]) -> Result<[u64; 2]> {
    ensure!(
        node.attributes().len() == 2 && node.children().all(|child| !child.is_element()),
        "invalid metroBlob transform"
    );
    let parse = |key| -> Result<u64> {
        let value = node
            .attribute(key)
            .context("missing metroBlob transform coordinate")?
            .parse()?;
        ensure!(
            value <= i32::MAX as u64,
            "metroBlob transform coordinate out of range"
        );
        Ok(value)
    };
    Ok([parse(first)?, parse(second)?])
}

fn marker(node: Node<'_, '_>) -> Result<[u64; 4]> {
    let tags = ["col", "colOff", "row", "rowOff"];
    let mut marker = [0; 4];
    for (slot, item) in marker
        .iter_mut()
        .zip(children(node, tags.map(|name| (XDR, name)))?)
    {
        ensure!(
            item.attributes().len() == 0 && item.children().all(|child| child.is_text()),
            "invalid metroBlob marker"
        );
        *slot = item
            .text()
            .context("missing metroBlob marker value")?
            .parse()?;
    }
    ensure!(
        marker[0] < 256
            && marker[2] < 65536
            && marker[1] <= i32::MAX as u64
            && marker[3] <= i32::MAX as u64,
        "metroBlob marker out of range"
    );
    Ok(marker)
}

fn read_xml(archive: &mut ZipArchive<Cursor<&[u8]>>, name: &str) -> Result<String> {
    const LIMIT: u64 = 256 * 1024;
    let mut xml = String::new();
    archive
        .by_name(name)?
        .take(LIMIT + 1)
        .read_to_string(&mut xml)?;
    ensure!(
        xml.len() as u64 <= LIMIT,
        "metroBlob XML exceeds size limit"
    );
    Ok(xml)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write as _;
    use zip::{write::SimpleFileOptions, ZipWriter};

    #[test]
    fn metro_rectangle_requires_local_shape_and_matching_legacy_text() -> Result<()> {
        let text = "标签 & 结果";
        let accent = r#"<a:schemeClr val="accent1"/>"#;
        let shade = r#"<a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr>"#;
        let tx1 = r#"<a:schemeClr val="tx1"/>"#;
        let xml = format!(
            r#"<xdr:anchor xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:a16="{A16}">
        <xdr:twoCellAnchor editAs="oneCell">
        <xdr:from><xdr:col>2</xdr:col><xdr:colOff>100</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>10</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>4</xdr:col><xdr:colOff>300</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>80</xdr:rowOff></xdr:to>
        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="7" name="Shape"><a:extLst><a:ext uri="{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}"><a16:creationId id="{{2E19C70A-AF24-488F-9C88-02E7A587B21D}}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr>
        <xdr:spPr><a:xfrm><a:off x="1000" y="2000"/><a:ext cx="3000" cy="4000"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill>{accent}</a:solidFill><a:ln><a:solidFill>{shade}</a:solidFill></a:ln></xdr:spPr>
        <xdr:style><a:lnRef idx="2">{shade}</a:lnRef><a:fillRef idx="1">{accent}</a:fillRef><a:effectRef idx="0">{accent}</a:effectRef><a:fontRef idx="minor">{tx1}</a:fontRef></xdr:style>
        <xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US" u="none" baseline="0"><a:solidFill>{tx1}</a:solidFill></a:rPr><a:t>{}</a:t></a:r></a:p></xdr:txBody>
        </xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:anchor>"#,
            escape_text(text)?
        );
        for external in [false, true] {
            let relationship = if external {
                r#" TargetMode="External""#
            } else {
                ""
            };
            let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
            zip.start_file("_rels/.rels", SimpleFileOptions::default())?;
            write!(
                zip,
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/shapeXml" Target="drs/shapexml.xml"{relationship}/></Relationships>"#
            )?;
            zip.start_file("drs/shapexml.xml", SimpleFileOptions::default())?;
            zip.write_all(xml.as_bytes())?;
            let zip = zip.finish()?.into_inner();
            let mut record = Vec::new();
            record.extend_from_slice(&0x13u16.to_le_bytes());
            record.extend_from_slice(&0xf122u16.to_le_bytes());
            record.extend_from_slice(&u32::try_from(zip.len() + 6)?.to_le_bytes());
            record.extend_from_slice(&0xc3a9u16.to_le_bytes());
            record.extend_from_slice(&u32::try_from(zip.len())?.to_le_bytes());
            record.extend_from_slice(&zip);
            let nodes = crate::office_art::parse_records(&record, 0, 0)?;
            if external {
                assert!(read(&nodes[0], 7, "rect", "Shape", text).is_err());
                continue;
            }
            let shape = read(&nodes[0], 7, "rect", "Shape", text)?;
            assert_eq!(shape.transform, [1000, 2000, 3000, 4000]);
            assert_eq!(shape.markers, [[2, 100, 3, 10], [4, 300, 5, 80]]);
            assert!(read(&nodes[0], 7, "rect", "Shape", "different").is_err());
            assert!(read(&nodes[0], 8, "rect", "Shape", text).is_err());
        }
        Ok(())
    }
}
