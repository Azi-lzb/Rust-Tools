//! Checked, bounded BIFF8 OfficeArt reader. No SDK or reference-file lookups.
//! All offsets are in the original Workbook stream, except explicitly logical
//! OfficeArt offsets. ClientData/Obj binding follows the actual fragment end.
use crate::biff_records::{list_worksheet_root_records, read_workbook_stream, WorkbookStyles};
use crate::xls_upper_column_conversion::ImportedColumns;
use anyhow::{ensure, Context, Result};
use std::{collections::BTreeSet, path::Path};

type Record = (u16, usize, usize);

#[derive(Debug)]
pub(crate) struct Gap {
    pub sheet: String,
    pub offset: usize,
    pub field: &'static str,
    pub reason: String,
}

#[derive(Debug)]
pub(crate) struct Picture {
    pub sheet: String,
    pub offset: usize,
    pub object_id: u16,
    pub object_flags: u16,
    pub shape_flags: u32,
    pub name: String,
    pub description: Option<String>,
    pub pib: usize,
    pub anchor: [u16; 9],
    pub rotation: u32,
    pub embedded_object: bool,
}

pub(crate) enum Media {
    Png(Vec<u8>),
    Jpeg(Vec<u8>),
}

impl Media {
    pub(crate) fn storage(&self) -> (&'static str, &'static str, &[u8]) {
        match self {
            Self::Png(body) => ("png", "image/png", body),
            Self::Jpeg(body) => ("jpeg", "image/jpeg", body),
        }
    }
}

pub(crate) struct Pictures {
    pub stream: Vec<u8>,
    pub media: Vec<Option<Media>>,
    pub pictures: Vec<Picture>,
    pub gaps: Vec<Gap>,
    pub source_count: usize,
    pub shapes:
        std::collections::BTreeMap<String, Vec<crate::xls_rectangle_conversion::ShapeFrame>>,
}

pub(crate) struct Fragment {
    pub(crate) start: usize,
    pub(crate) end: usize,
    pub(crate) next_record: usize,
}

pub(crate) struct DrawingStream {
    pub(crate) bytes: Vec<u8>,
    pub(crate) fragments: Vec<Fragment>,
}

#[derive(Debug)]
pub(crate) struct Node<'a> {
    pub(crate) at: usize,
    pub(crate) kind: u16,
    pub(crate) version: u16,
    pub(crate) instance: u16,
    pub(crate) payload: &'a [u8],
    pub(crate) children: Vec<Node<'a>>,
}

fn word(data: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([data[at], data[at + 1]])
}

fn dword(data: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(data[at..at + 4].try_into().unwrap())
}

pub(crate) fn nodes(raw: &[u8], base: usize, depth: usize) -> Result<Vec<Node<'_>>> {
    ensure!(depth <= 32, "OfficeArt nesting exceeds bounded depth32");
    let mut result = Vec::new();
    let mut at = 0usize;
    while at < raw.len() {
        ensure!(raw.len() - at >= 8, "truncated OfficeArt header");
        let bits = word(raw, at);
        let size = usize::try_from(dword(raw, at + 4))?;
        let end = at
            .checked_add(8)
            .and_then(|n| n.checked_add(size))
            .context("OfficeArt length overflow")?;
        ensure!(end <= raw.len(), "OfficeArt exceeds containing stream");
        let payload = &raw[at + 8..end];
        let version = bits & 15;
        let children = if version == 15 {
            nodes(payload, base + at + 8, depth + 1)?
        } else {
            Vec::new()
        };
        result.push(Node {
            at: base + at,
            kind: word(raw, at + 2),
            version,
            instance: bits >> 4,
            payload,
            children,
        });
        at = end;
    }
    Ok(result)
}

pub(crate) fn collect_stream(raw: &[u8], records: &[Record], wanted: u16) -> DrawingStream {
    let mut result = DrawingStream {
        bytes: Vec::new(),
        fragments: Vec::new(),
    };
    let mut continuing = false;
    for &(kind, offset, len) in records {
        if kind == wanted || (kind == 0x003c && continuing) {
            let start = result.bytes.len();
            result
                .bytes
                .extend_from_slice(&raw[offset + 4..offset + 4 + len]);
            result.fragments.push(Fragment {
                start,
                end: result.bytes.len(),
                next_record: offset + 4 + len,
            });
            continuing = true;
        } else {
            continuing = false;
        }
    }
    result
}

pub(crate) fn collect_split_sheet_drawing(
    stream: &[u8],
    records: &[Record],
) -> Result<DrawingStream> {
    let mut drawing = DrawingStream {
        bytes: Vec::new(),
        fragments: Vec::new(),
    };
    for &(kind, offset, len) in records {
        let end = offset + 4 + len;
        let payload = &stream[offset + 4..end];
        let split_officeart = kind == 0x003c
            && payload.len() >= 8
            && matches!(word(payload, 2), 0xf004 | 0xf00d | 0xf005);
        if kind != 0x00ec && !split_officeart {
            continue;
        }
        if drawing.fragments.is_empty() {
            ensure!(
                kind == 0x00ec && len >= 8 && word(payload, 2) == 0xf002,
                "split worksheet OfficeArt root is not a DrawingContainer"
            );
        }
        let start = drawing.bytes.len();
        drawing.bytes.extend_from_slice(payload);
        drawing.fragments.push(Fragment {
            start,
            end: drawing.bytes.len(),
            next_record: end,
        });
    }

    ensure!(
        drawing.bytes.len() >= 8,
        "missing split worksheet OfficeArt drawing"
    );
    ensure!(
        u64::from(dword(&drawing.bytes, 4)) + 8 == drawing.bytes.len() as u64,
        "split worksheet OfficeArt fragment lengths do not match the DrawingContainer"
    );
    Ok(drawing)
}

pub(crate) fn visit<'a>(items: &'a [Node<'a>], kind: u16, result: &mut Vec<&'a Node<'a>>) {
    for node in items {
        if node.kind == kind {
            result.push(node);
        }
        visit(&node.children, kind, result);
    }
}

pub(crate) fn one<'a>(node: &'a Node<'a>, kind: u16) -> Result<&'a Node<'a>> {
    let mut matches = node.children.iter().filter(|n| n.kind == kind);
    let value = matches.next().context("required OfficeArt child missing")?;
    ensure!(
        matches.next().is_none(),
        "duplicate OfficeArt child {kind:#x}"
    );
    Ok(value)
}

pub(crate) fn root_picture_context(nodes: &[Node<'_>], target: usize, parents: &[u16]) -> bool {
    for node in nodes {
        if node.at == target {
            return parents == [0xf002, 0xf003];
        }
        let mut path = parents.to_vec();
        path.push(node.kind);
        if root_picture_context(&node.children, target, &path) {
            if node.kind == 0xf003 {
                let Some(group) = node.children.first() else {
                    return false;
                };
                let (Ok(spgr), Ok(fsp)) = (one(group, 0xf009), one(group, 0xf00a)) else {
                    return false;
                };
                return group.kind == 0xf004
                    && group.children.len() == 2
                    && spgr.payload == [0; 16]
                    && fsp.payload.len() == 8
                    && fsp.instance == 0
                    && dword(fsp.payload, 4) == 5;
            }
            return true;
        }
    }
    false
}

fn png(raw: &[u8]) -> Result<Vec<u8>> {
    ensure!(raw.starts_with(b"\x89PNG\r\n\x1a\n"), "BLIP is not PNG");
    let mut at = 8usize;
    let mut first = true;
    let mut ended = false;
    while at < raw.len() {
        ensure!(raw.len() - at >= 12, "truncated PNG chunk");
        let size = usize::try_from(u32::from_be_bytes(raw[at..at + 4].try_into()?))?;
        let end = at
            .checked_add(12)
            .and_then(|n| n.checked_add(size))
            .context("PNG chunk overflow")?;
        ensure!(end <= raw.len(), "PNG chunk exceeds BLIP");
        let kind = &raw[at + 4..at + 8];
        let mut crc = !0u32;
        for &byte in &raw[at + 4..end - 4] {
            crc ^= u32::from(byte);
            for _ in 0..8 {
                crc = (crc >> 1) ^ (0xedb88320 & 0u32.wrapping_sub(crc & 1));
            }
        }
        ensure!(
            !crc == u32::from_be_bytes(raw[end - 4..end].try_into()?),
            "PNG CRC mismatch"
        );
        if first {
            ensure!(
                kind == b"IHDR" && size == 13,
                "PNG first chunk is not IHDR13"
            );
            ensure!(
                raw[at + 8..at + 12] != [0; 4] && raw[at + 12..at + 16] != [0; 4],
                "zero PNG dimensions"
            );
            first = false;
        }
        at = end;
        if kind == b"IEND" {
            ensure!(size == 0 && at == raw.len(), "PNG IEND/trailing bytes");
            ended = true;
            break;
        }
    }
    ensure!(ended, "PNG missing IEND");
    // Chunk/CRC identity validation only, not pixel decoding or rendering.
    Ok(raw.to_vec())
}

fn store(node: &Node<'_>) -> Result<Media> {
    let raw = node.payload;
    ensure!(
        node.version == 2 && raw.len() >= 36,
        "unqualified FBSE header"
    );
    let start = 36 + usize::from(raw[33]);
    ensure!(
        raw[33].is_multiple_of(2) && start <= raw.len(),
        "FBSE name extent"
    );
    ensure!(
        usize::try_from(dword(raw, 20))? == raw.len() - start,
        "FBSE embedded BLIP extent/delayed store"
    );
    let embedded = nodes(&raw[start..], 0, 0)?;
    ensure!(embedded.len() == 1, "multiple/missing embedded BLIPs");
    let blip = &embedded[0];
    ensure!(blip.version == 0, "unqualified embedded BLIP version");
    match (node.instance, raw[0], raw[1], blip.kind, blip.instance) {
        (6, 6, 6, 0xf01e, instance @ (0x6e0 | 0x6e1)) => {
            let skip = if instance == 0x6e0 { 17 } else { 33 };
            let image = blip.payload.get(skip..).context("truncated PNG UID/tag")?;
            Ok(Media::Png(png(image)?))
        }
        (5, 5, 5, 0xf01d, 0x46a) => {
            let image = blip.payload.get(17..).context("truncated JPEG UID/tag")?;
            ensure!(
                image.starts_with(&[0xff, 0xd8]) && image.ends_with(&[0xff, 0xd9]),
                "missing JPEG image boundary markers"
            );
            // Check dimensions with the existing image metadata parser.
            // The source bytes go to the package without decoding or re-encoding.
            rust_xlsxwriter::Image::new_from_buffer(image)
                .context("invalid JPEG image metadata")?;
            Ok(Media::Jpeg(image.to_vec()))
        }
        _ => anyhow::bail!("unqualified embedded BLIP type or UID instance"),
    }
}

#[derive(Debug)]
pub(crate) struct Property<'a> {
    pub(crate) id: u16,
    pub(crate) bid: bool,
    pub(crate) value: u32,
    pub(crate) complex: Option<&'a [u8]>,
}

pub(crate) fn properties<'a>(node: &Node<'a>) -> Result<Vec<Property<'a>>> {
    ensure!(node.version == 3, "unqualified FOPT version");
    let count = usize::from(node.instance);
    let raw = node.payload;
    let mut at = count * 6;
    ensure!(at <= raw.len(), "truncated FOPT entries");
    let mut result = Vec::new();
    let mut ids = BTreeSet::new();
    for i in 0..count {
        let opid = word(raw, 6 * i);
        let value = dword(raw, 6 * i + 2);
        let id = opid & 0x3fff;
        ensure!(ids.insert(id), "duplicate FOPT property {id:#x}");
        let complex = if opid & 0x8000 != 0 {
            let end = at
                .checked_add(usize::try_from(value)?)
                .context("FOPT complex overflow")?;
            ensure!(end <= raw.len(), "FOPT complex property exceeds payload");
            let data = &raw[at..end];
            at = end;
            Some(data)
        } else {
            None
        };
        result.push(Property {
            id,
            bid: opid & 0x4000 != 0,
            value,
            complex,
        });
    }
    ensure!(at == raw.len(), "FOPT trailing bytes");
    Ok(result)
}

pub(crate) fn text(prop: &Property<'_>) -> Result<String> {
    let raw = prop
        .complex
        .context("source picture text must be complex UTF16")?;
    ensure!(
        prop.bid && raw.len() >= 2 && raw.len().is_multiple_of(2) && raw.ends_with(&[0, 0]),
        "source picture UTF16 extent/terminator"
    );
    let units: Vec<_> = raw[..raw.len() - 2]
        .chunks_exact(2)
        .map(|b| word(b, 0))
        .collect();
    String::from_utf16(&units).context("invalid picture UTF16")
}

pub(crate) fn bind_client_object<'a>(
    raw: &'a [u8],
    records: &[Record],
    stream: &DrawingStream,
    client: &Node<'_>,
) -> Result<(usize, &'a [u8])> {
    ensure!(
        client.version == 0 && client.instance == 0 && client.payload.is_empty(),
        "unqualified ClientData"
    );
    let end = client.at + 8;
    let fragment = stream
        .fragments
        .iter()
        .find(|f| f.start < end && f.end == end)
        .context("ClientData is not the last structure in a source drawing fragment")?;
    let &(_, at, len) = records
        .iter()
        .find(|&&(id, at, _)| id == 0x005d && at == fragment.next_record)
        .context("ClientData is not immediately followed by a root Obj")?;
    let obj = &raw[at + 4..at + 4 + len];
    ensure!(
        obj.len() >= 22 && word(obj, 0) == 0x15 && word(obj, 2) == 18,
        "unqualified Obj FtCmo header"
    );
    Ok((at, obj))
}

pub(crate) fn client_object<'a>(
    raw: &'a [u8],
    records: &[Record],
    stream: &DrawingStream,
    client: &Node<'_>,
) -> Result<(usize, &'a [u8])> {
    let (at, obj) = bind_client_object(raw, records, stream, client)?;
    ensure!(obj[10..22] == [0; 12], "unqualified FtCmo reserved fields");
    Ok((at, obj))
}

pub(crate) fn object<'a>(
    raw: &'a [u8],
    records: &[Record],
    stream: &DrawingStream,
    client: &Node<'_>,
) -> Result<(usize, &'a [u8])> {
    let (at, obj) = client_object(raw, records, stream, client)?;
    let fields = &obj[22..];
    let embedded_picture = word(obj, 4) == 8
        && matches!(
            fields,
            [7, 0, 2, 0, 0xff, 0xff, 8, 0, 2, 0, 0 | 1, 0, 0, 0, 0, 0]
        );
    ensure!(
        fields == [0; 4] || embedded_picture,
        "unqualified Obj Ft list/trailing bytes/PictFmla"
    );
    Ok((at, obj))
}

pub(crate) const ANCHOR_FRACTION_LIMITS: [(usize, u16); 4] =
    [(2, 1024), (4, 256), (6, 1024), (8, 256)];

fn picture(
    node: &Node<'_>,
    raw: &[u8],
    records: &[Record],
    stream: &DrawingStream,
    sheet: &str,
    drawing_ordinal: impl FnOnce() -> Option<usize>,
) -> Result<Picture> {
    ensure!(
        node.children
            .iter()
            .all(|n| matches!(n.kind, 0xf00a | 0xf00b | 0xf010 | 0xf011)),
        "unqualified picture child/effect/text/inheritance"
    );
    let fsp = one(node, 0xf00a)?;
    ensure!(
        fsp.version == 2 && matches!(fsp.instance, 1 | 75) && fsp.payload.len() == 8,
        "unqualified picture FSP"
    );
    let shape_flags = dword(fsp.payload, 4);
    ensure!(
        matches!(shape_flags, 0xa00 | 0xa40 | 0xa80),
        "unqualified picture FSP flags"
    );
    let (offset, obj) = object(raw, records, stream, one(node, 0xf011)?)?;
    ensure!(
        word(obj, 4) == 8,
        "picture property shape Obj is not Picture"
    );
    let embedded_picture = obj.len() != 26;
    let mut name = None;
    let mut description = None;
    let mut pib = None;
    let mut rotation = 0;
    for prop in properties(one(node, 0xf00b)?)? {
        match (prop.id, prop.bid, prop.complex) {
            (0x104, true, None) => pib = Some(usize::try_from(prop.value)?),
            (0x105, true, Some(_)) if embedded_picture => {
                // The source BLIP name is metadata for the embedded bytes.
                // The FOPT description below supplies the separate alternate text.
                text(&prop)?;
            }
            (0x07f, false, None) if embedded_picture && prop.value == 0x01fb_0080 => {}
            (0x13f, false, None) if embedded_picture && prop.value == 0x0006_0000 => {}
            (0x33f, false, None) if embedded_picture && prop.value == 0x0018_0010 => {}
            (0x3bf, false, None) if embedded_picture && prop.value == 0x0002_0000 => {}
            (0x380, true, Some(_)) => name = Some(text(&prop)?),
            (0x381, true, Some(_)) => description = Some(text(&prop)?),
            (0x1bf, false, None) if prop.value == 0x100000 => {}
            (0x1ff, false, None) if prop.value == 0x180000 => {}
            (4, false, None) if prop.value == 90 * 65536 => rotation = 90 * 60000,
            _ => anyhow::bail!(
                "unqualified source picture property {:#x},value {:#x}",
                prop.id,
                prop.value
            ),
        }
    }
    let a = one(node, 0xf010)?;
    ensure!(
        a.version == 0 && a.instance == 0 && a.payload.len() == 18,
        "unqualified ClientAnchorSheet"
    );
    let anchor: [u16; 9] = std::array::from_fn(|i| word(a.payload, 2 * i));
    ensure!(
        matches!(anchor[0], 0 | 2 | 3) && anchor[1] < 256 && anchor[5] < 256,
        "unqualified anchor flags/columns"
    );
    ensure!(
        anchor[0] == 0
            || ANCHOR_FRACTION_LIMITS
                .iter()
                .all(|&(index, _)| (anchor[index] as i16) >= 0),
        "negative anchor fractions remain UNKNOWN"
    );
    Ok(Picture {
        sheet: sheet.to_owned(),
        offset,
        object_id: word(obj, 6),
        object_flags: word(obj, 8),
        shape_flags,
        name: match name {
            Some(name) => name,
            None => format!(
                "Picture {}",
                drawing_ordinal()
                    .context("missing explicit picture name/default naming UNKNOWN")?
            ),
        },
        description,
        pib: pib.context("missing picture pib")?,
        anchor,
        rotation,
        embedded_object: embedded_picture,
    })
}

pub(crate) fn root_drawing_order(
    root: &[Node<'_>],
    raw: &[u8],
    records: &[Record],
    drawing: &DrawingStream,
) -> Option<Vec<usize>> {
    let [container] = root else { return None };
    if container.kind != 0xf002 {
        return None;
    }
    let group = one(container, 0xf003).ok()?;
    let (_, shapes) = group.children.split_first()?;
    let mut objects = records.iter().filter(|record| record.0 == 0x005d);
    let mut ids = std::collections::BTreeSet::new();
    let mut offsets = Vec::with_capacity(shapes.len());
    for shape in shapes {
        if shape.kind != 0xf004 {
            return None;
        }
        let (at, obj) = object(raw, records, drawing, one(shape, 0xf011).ok()?).ok()?;
        if !matches!(word(obj, 4), 2 | 5 | 8)
            || objects.next()?.1 != at
            || word(obj, 6) == 0
            || !ids.insert(word(obj, 6))
        {
            return None;
        }
        offsets.push(shape.at);
    }
    objects.next().is_none().then_some(offsets)
}

impl Pictures {
    pub(crate) fn read(
        path: &Path,
        imported: &ImportedColumns,
        styles: Option<&WorkbookStyles>,
    ) -> Result<Self> {
        let stream = read_workbook_stream(path)?;
        let groups = list_worksheet_root_records(&stream)?;
        let shapes =
            crate::xls_rectangle_conversion::read_frames(&stream, &groups, imported, styles);
        let mut result = Self {
            stream,
            media: Vec::new(),
            pictures: Vec::new(),
            gaps: Vec::new(),
            source_count: 0,
            shapes,
        };
        let globals = groups.first().context("picture reader globals missing")?;
        let global = collect_stream(&result.stream, &globals.1, 0x00eb);
        match nodes(&global.bytes, 0, 0) {
            Ok(root) => {
                let mut stores = Vec::new();
                visit(&root, 0xf007, &mut stores);
                for node in stores {
                    let image = store(node);
                    if let Err(error) = &image {
                        result.gaps.push(Gap {
                            sheet: String::new(),
                            offset: node.at,
                            field: "BStore",
                            reason: format!("store{}: {error:#}", result.media.len() + 1),
                        });
                    }
                    result.media.push(image.ok());
                }
            }
            Err(error) => result.gaps.push(Gap {
                sheet: String::new(),
                offset: 0,
                field: "global OfficeArt",
                reason: format!("{error:#}"),
            }),
        }
        for (sheet, records) in groups.iter().skip(1) {
            let count = records
                .iter()
                .filter(|&&(id, at, len)| {
                    id == 0x005d
                        && len >= 22
                        && word(&result.stream, at + 4) == 0x15
                        && word(&result.stream, at + 8) == 8
                })
                .count();
            result.source_count += count;
            let drawing = collect_stream(&result.stream, records, 0x00ec);
            let mut parsed_count = 0;
            let mut add = |value: Result<Picture>, offset| match value {
                Ok(picture) => {
                    parsed_count += 1;
                    result.pictures.push(picture);
                }
                Err(error) => result.gaps.push(Gap {
                    sheet: sheet.clone(),
                    offset,
                    field: "picture source",
                    reason: format!("{error:#}"),
                }),
            };
            match nodes(&drawing.bytes, 0, 0) {
                Ok(root) => {
                    let mut order = None;
                    let mut shapes = Vec::new();
                    visit(&root, 0xf004, &mut shapes);
                    for node in shapes {
                        let property_picture =
                            node.children.iter().filter(|n| n.kind == 0xf00b).any(|n| {
                                properties(n).is_ok_and(|p| p.iter().any(|p| p.id == 0x104))
                            });
                        let typed_picture = node
                            .children
                            .iter()
                            .any(|n| n.kind == 0xf00a && n.instance == 75);
                        if property_picture || typed_picture {
                            let value = if root_picture_context(&root, node.at, &[]) {
                                let ordinal = || {
                                    order
                                        .get_or_insert_with(|| {
                                            root_drawing_order(
                                                &root,
                                                &result.stream,
                                                records,
                                                &drawing,
                                            )
                                        })
                                        .as_ref()
                                        .and_then(|offsets| offsets.binary_search(&node.at).ok())
                                        .map(|index| index + 1)
                                };
                                picture(node, &result.stream, records, &drawing, sheet, ordinal)
                            } else {
                                Err(anyhow::anyhow!(
                                    "nested/transformed group or root context UNKNOWN"
                                ))
                            };
                            add(value, node.at);
                        }
                    }
                }
                Err(error) => add(Err(error), 0),
            }
            if parsed_count != count {
                result.gaps.push(Gap { sheet: sheet.clone(), offset: 0, field: "source picture coverage", reason: format!("Obj picture count={count};qualified source models={parsed_count};unread/unqualified objects remain open") });
            }
        }
        Ok(result)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn malformed_office_art_and_fopt_extents_are_rejected() {
        for n in 1..8 {
            assert!(nodes(&[0; 8][..n], 0, 0).is_err());
        }
        assert!(nodes(&[0, 0, 30, 240, 255, 255, 255, 255], 0, 0).is_err());
        assert!(nodes(&[], 0, 33).is_err());
        let raw = [0x80, 0xc3, 12, 0, 0, 0];
        let n = Node {
            at: 0,
            kind: 0xf00b,
            version: 3,
            instance: 1,
            payload: &raw,
            children: Vec::new(),
        };
        assert!(properties(&n).is_err());
        assert!(png(b"not a PNG").is_err());
    }
}
