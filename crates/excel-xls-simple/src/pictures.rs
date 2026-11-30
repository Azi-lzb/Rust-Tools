use crate::biff::word;
use crate::charts::ChartDrawingIdentity;
use crate::layout::Layout;
use crate::metro_shape::MetroShape;
use crate::office_art::{parse_records, ArtRecord, DrawingStream};
use crate::package::{escape_text, SHEET_NS};
use crate::style::StyleRecords;
use anyhow::{bail, ensure, Context, Result};
use flate2::read::ZlibDecoder;
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;
use std::io::{Read, Seek};
use zip::ZipArchive;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DRAWING_ID: &str = "rIdRustToolsPictures";
const MAX_METAFILE_BYTES: usize = 512 * 1024 * 1024;

pub type MediaStore = Vec<Result<Media>>;

pub struct Media {
    bytes: Vec<u8>,
    extension: &'static str,
    mime: &'static str,
}

pub fn read_store(records: &[(u16, &[u8])]) -> Result<MediaStore> {
    let stream = DrawingStream::collect(records, 0x00eb);
    let roots = stream.nodes()?;
    let mut candidates = roots
        .iter()
        .filter(|node| node.kind == 0xf000)
        .flat_map(|node| node.children.iter().filter(|node| node.kind == 0xf001));
    let store = candidates.next().context("missing OfficeArt image store")?;
    ensure!(
        candidates.next().is_none() && usize::from(store.instance) == store.children.len(),
        "ambiguous or incomplete OfficeArt image store"
    );
    Ok(store.children.iter().map(read_media).collect())
}

fn read_media(record: &ArtRecord<'_>) -> Result<Media> {
    let raw = record.payload;
    ensure!(
        record.kind == 0xf007 && record.version == 2 && raw.len() >= 36,
        "unsupported OfficeArt image store entry"
    );
    ensure!(
        u16::from(raw[0]) == record.instance || u16::from(raw[1]) == record.instance,
        "OfficeArt image store media type mismatch"
    );
    let name_len = usize::from(raw[33]);
    let container = raw
        .get(36 + name_len..)
        .context("invalid OfficeArt image store name length")?;
    ensure!(
        name_len % 2 == 0
            && u32::from_le_bytes(raw[20..24].try_into()?) as usize == container.len(),
        "unsupported delayed or truncated OfficeArt image media"
    );
    let embedded = parse_records(container, 0, 0)?;
    let [blip] = embedded.as_slice() else {
        bail!("expected one embedded OfficeArt image")
    };
    ensure!(blip.version == 0, "unsupported OfficeArt image version");
    let (skip, extension, mime, metafile) = match (record.instance, blip.kind, blip.instance) {
        (6, 0xf01e, 0x6e0) => (17, "png", "image/png", false),
        (6, 0xf01e, 0x6e1) => (33, "png", "image/png", false),
        (5, 0xf01d | 0xf02a, 0x46a | 0x6e2) => (17, "jpeg", "image/jpeg", false),
        (5, 0xf01d | 0xf02a, 0x46b | 0x6e3) => (33, "jpeg", "image/jpeg", false),
        (2, 0xf01a, 0x3d4) => (16, "emf", "image/x-emf", true),
        (2, 0xf01a, 0x3d5) => (32, "emf", "image/x-emf", true),
        (3, 0xf01b, 0x216) => (16, "wmf", "image/x-wmf", true),
        (3, 0xf01b, 0x217) => (32, "wmf", "image/x-wmf", true),
        (0x11, 0xf029, 0x6e4) => (17, "tiff", "image/tiff", false),
        (0x11, 0xf029, 0x6e5) => (33, "tiff", "image/tiff", false),
        _ => bail!("unsupported OfficeArt image format or UID layout"),
    };
    let encoded = blip
        .payload
        .get(skip..)
        .context("truncated OfficeArt image UID or tag")?;
    let bytes = if metafile {
        decode_officeart_metafile(encoded)?
    } else {
        encoded.to_vec()
    };
    let bytes = if extension == "wmf" {
        ensure_placeable_wmf_header(&bytes)?
    } else {
        bytes
    };
    match extension {
        "png" => ensure!(
            bytes.len() >= 45
                && bytes.starts_with(b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR")
                && bytes.ends_with(b"\0\0\0\0IEND\xaeB\x60\x82")
                && bytes[16..20] != [0; 4]
                && bytes[20..24] != [0; 4],
            "invalid embedded OfficeArt PNG header or trailer"
        ),
        "jpeg" => check_jpeg_header(&bytes)?,
        "emf" => check_emf_header(&bytes)?,
        "wmf" => check_wmf_header(&bytes)?,
        "tiff" => check_tiff_header(&bytes)?,
        _ => bail!("unsupported OfficeArt output image format"),
    }
    Ok(Media {
        bytes: bytes.to_vec(),
        extension,
        mime,
    })
}

fn decode_officeart_metafile(payload: &[u8]) -> Result<Vec<u8>> {
    let header = payload
        .get(..34)
        .context("truncated OfficeArt metafile header")?;
    let uncompressed_size = usize::try_from(u32::from_le_bytes(header[..4].try_into()?))?;
    let compressed_size = usize::try_from(u32::from_le_bytes(header[28..32].try_into()?))?;
    let data = payload
        .get(34..)
        .context("missing OfficeArt metafile data")?;
    ensure!(
        uncompressed_size <= MAX_METAFILE_BYTES,
        "UNSUPPORTED: OfficeArt metafile exceeds 512 MiB"
    );
    ensure!(
        compressed_size == data.len(),
        "OfficeArt metafile compressed length does not match its header"
    );
    ensure!(header[33] == 0xfe, "unsupported OfficeArt metafile filter");
    let bytes = match header[32] {
        0 => {
            let mut decoder = ZlibDecoder::new(data).take(uncompressed_size as u64 + 1);
            let mut decoded = Vec::with_capacity(uncompressed_size);
            decoder.read_to_end(&mut decoded)?;
            ensure!(
                decoded.len() == uncompressed_size,
                "OfficeArt metafile uncompressed length does not match its header"
            );
            decoded
        }
        0xfe => {
            ensure!(
                data.len() == uncompressed_size,
                "OfficeArt metafile uncompressed length does not match its header"
            );
            data.to_vec()
        }
        compression => bail!("unsupported OfficeArt metafile compression {compression:#04x}"),
    };
    Ok(bytes)
}

fn check_emf_header(bytes: &[u8]) -> Result<()> {
    ensure!(
        bytes.len() >= 88
            && u32::from_le_bytes(bytes[..4].try_into()?) == 1
            && (88..=bytes.len()).contains(&usize::try_from(u32::from_le_bytes(
                bytes[4..8].try_into()?,
            ))?)
            && bytes[40..44] == [0x20, b'E', b'M', b'F']
            && usize::try_from(u32::from_le_bytes(bytes[48..52].try_into()?))? == bytes.len(),
        "invalid embedded OfficeArt EMF header"
    );
    Ok(())
}

fn check_tiff_header(bytes: &[u8]) -> Result<()> {
    ensure!(
        bytes.len() >= 10 && (bytes.starts_with(b"II*\0") || bytes.starts_with(b"MM\0*")),
        "invalid embedded OfficeArt TIFF header"
    );
    let ifd_offset = match bytes[..2] {
        [b'I', b'I'] => u32::from_le_bytes(bytes[4..8].try_into()?),
        [b'M', b'M'] => u32::from_be_bytes(bytes[4..8].try_into()?),
        _ => unreachable!(),
    } as usize;
    ensure!(
        ifd_offset >= 8 && ifd_offset + 2 <= bytes.len(),
        "invalid embedded OfficeArt TIFF directory offset"
    );
    Ok(())
}

fn check_wmf_header(bytes: &[u8]) -> Result<()> {
    const PLACEABLE_WMF_KEY: [u8; 4] = [0xd7, 0xcd, 0xc6, 0x9a];
    const PLACEABLE_HEADER_SIZE: usize = 22;
    const METAHEADER_SIZE: usize = 18;
    const EOF_RECORD_SIZE: usize = 6;

    let metafile_offset = if bytes.starts_with(&PLACEABLE_WMF_KEY) {
        PLACEABLE_HEADER_SIZE
    } else {
        0
    };
    let metafile = bytes
        .get(metafile_offset..)
        .context("truncated placeable WMF header")?;
    let header = metafile
        .get(..METAHEADER_SIZE)
        .context("truncated WMF metafile header")?;
    let total_words = usize::try_from(u32::from_le_bytes(header[6..10].try_into()?))?;
    ensure!(
        u16::from_le_bytes(header[..2].try_into()?) == 1
            && u16::from_le_bytes(header[2..4].try_into()?) == 9
            && matches!(
                u16::from_le_bytes(header[4..6].try_into()?),
                0x0100 | 0x0300
            )
            && total_words.checked_mul(2) == Some(metafile.len())
            && metafile.len() >= METAHEADER_SIZE + EOF_RECORD_SIZE,
        "invalid embedded OfficeArt WMF header"
    );
    let eof = &metafile[metafile.len() - EOF_RECORD_SIZE..];
    ensure!(
        u32::from_le_bytes(eof[..4].try_into()?) == 3
            && u16::from_le_bytes(eof[4..6].try_into()?) == 0,
        "invalid embedded OfficeArt WMF end record"
    );
    Ok(())
}

fn ensure_placeable_wmf_header(bytes: &[u8]) -> Result<Vec<u8>> {
    const PLACEABLE_WMF_KEY: [u8; 4] = [0xd7, 0xcd, 0xc6, 0x9a];
    const PLACEABLE_HEADER_SIZE: usize = 22;

    check_wmf_header(bytes)?;
    if bytes.starts_with(&PLACEABLE_WMF_KEY) {
        return Ok(bytes.to_vec());
    }

    let total_size = bytes
        .len()
        .checked_add(PLACEABLE_HEADER_SIZE)
        .context("WMF placeable header size overflow")?;
    ensure!(
        total_size <= MAX_METAFILE_BYTES,
        "UNSUPPORTED: placeable WMF exceeds 512 MiB"
    );

    let mut placeable = Vec::with_capacity(total_size);
    placeable.extend_from_slice(&PLACEABLE_WMF_KEY);
    placeable.extend_from_slice(&0_u16.to_le_bytes()); // reserved handle
    for coordinate in [0_i16, 0, 0, 0] {
        placeable.extend_from_slice(&coordinate.to_le_bytes());
    }
    placeable.extend_from_slice(&96_u16.to_le_bytes()); // 96 logical units per inch
    placeable.extend_from_slice(&0_u32.to_le_bytes()); // reserved
    let checksum = placeable.chunks_exact(2).fold(0_u16, |checksum, word| {
        checksum ^ u16::from_le_bytes([word[0], word[1]])
    });
    placeable.extend_from_slice(&checksum.to_le_bytes());
    placeable.extend_from_slice(bytes);
    check_wmf_header(&placeable)?;
    Ok(placeable)
}

fn check_jpeg_header(bytes: &[u8]) -> Result<()> {
    let mut segments = bytes
        .strip_prefix(&[0xff, 0xd8])
        .and_then(|data| data.strip_suffix(&[0xff, 0xd9]))
        .context("invalid embedded OfficeArt JPEG signature or trailer")?;
    let mut dimensions_seen = false;
    while let Some(data) = segments.strip_prefix(&[0xff]) {
        let marker = data
            .iter()
            .position(|byte| *byte != 0xff)
            .context("missing JPEG segment marker")?;
        let data = &data[marker..];
        let size = data.get(1..3).context("missing JPEG segment size")?;
        let size = usize::from(u16::from_be_bytes(size.try_into()?));
        ensure!(size >= 2, "invalid JPEG segment size");
        let (segment, tail) = data[1..]
            .split_at_checked(size)
            .context("truncated JPEG segment")?;
        match data[0] {
            0xc0 | 0xc1 | 0xc2 => {
                ensure!(
                    segment.len() >= 8 && segment[3..5] != [0; 2] && segment[5..7] != [0; 2],
                    "invalid JPEG frame dimensions"
                );
                dimensions_seen = true;
            }
            0xda => {
                ensure!(
                    dimensions_seen && !tail.is_empty(),
                    "JPEG has no complete frame and scan"
                );
                return Ok(());
            }
            _ => (),
        }
        segments = tail;
    }
    bail!("JPEG has no supported frame and scan")
}

#[derive(Default)]
pub struct Pictures(Vec<(usize, DrawingObject)>);

enum DrawingObject {
    Picture(Picture),
    Shape(PassiveShape),
}

struct PassiveShape {
    anchor: [u16; 9],
    geometry: &'static str,
    name: String,
    description: Option<String>,
    fill: Option<String>,
    line: Option<String>,
    line_width: u32,
    line_dash: Option<&'static str>,
    line_ends: [LineEnd; 2],
    locked: bool,
    printable: bool,
    rotation: i32,
    flips: u32,
    metro: Option<MetroShape>,
    text_box: Option<TextBox>,
}

#[derive(Default)]
struct LineEnd {
    decoration: Option<&'static str>,
    width: Option<&'static str>,
    length: Option<&'static str>,
}

struct TextBox {
    runs: Vec<(String, u16)>,
    fonts: BTreeMap<u16, String>,
    horizontal: &'static str,
    vertical: &'static str,
    orientation: &'static str,
    locked: bool,
    fit_shape: bool,
    margins: [Option<u32>; 4],
    text_link: Option<String>,
}

struct Picture {
    object_id: u16,
    media: usize,
    anchor: [u16; 9],
    name: String,
    description: Option<String>,
    macro_name: Option<String>,
    rotation: i32,
    flips: u32,
    crop: [i32; 4],
    no_line: bool,
    grayscale: bool,
    omitted_display_flags: u32,
    locked: bool,
    printable: bool,
}

impl Pictures {
    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub fn has_images(&self) -> bool {
        self.0
            .iter()
            .any(|(_, item)| matches!(item, DrawingObject::Picture(_)))
    }

    pub fn has_shapes(&self) -> bool {
        self.0
            .iter()
            .any(|(_, item)| matches!(item, DrawingObject::Shape(_)))
    }

    pub fn omitted_picture_display_flags(&self) -> impl Iterator<Item = (usize, u32)> + '_ {
        self.0.iter().filter_map(|(record_index, item)| match item {
            DrawingObject::Picture(picture) if picture.omitted_display_flags != 0 => {
                Some((*record_index, picture.omitted_display_flags))
            }
            _ => None,
        })
    }

    pub fn has_metro_shapes(&self) -> bool {
        self.0
            .iter()
            .any(|(_, item)| matches!(item, DrawingObject::Shape(shape) if shape.metro.is_some()))
    }

    #[cfg(test)]
    fn read(
        records: &[(u16, &[u8])],
        names: &crate::biff_names::Names,
        sheet: usize,
        styles: &StyleRecords<'_>,
        resolve_sheet: impl Fn(u16) -> Result<String>,
    ) -> Result<Self> {
        Self::read_with_report(records, names, sheet, styles, resolve_sheet, None)
    }

    pub fn read_with_report(
        records: &[(u16, &[u8])],
        names: &crate::biff_names::Names,
        sheet: usize,
        styles: &StyleRecords<'_>,
        resolve_sheet: impl Fn(u16) -> Result<String>,
        mut report: Option<&mut dyn FnMut(usize, anyhow::Error)>,
    ) -> Result<Self> {
        let mut records_to_match = records
            .iter()
            .enumerate()
            .filter(|(_, (kind, data))| {
                *kind == 0x005d && matches!(data.get(4..6), Some([1 | 2 | 3 | 6 | 8, 0]))
            })
            .map(|(index, _)| index)
            .collect::<BTreeSet<_>>();
        if records_to_match.is_empty() {
            return Ok(Self::default());
        }
        let drawing = DrawingStream::collect(records, 0x00ec);
        let roots = drawing.nodes()?;
        let mut pictures = Vec::new();
        for (ordinal, shape) in roots
            .iter()
            .filter(|node| node.kind == 0xf002)
            .flat_map(|node| node.children.iter().filter(|node| node.kind == 0xf003))
            .flat_map(|node| node.children.iter().filter(|node| node.kind == 0xf004))
            .filter(|node| node.children.iter().any(|child| child.kind == 0xf011))
            .enumerate()
        {
            let obj_index = match shape
                .single(0xf011)
                .and_then(|marker| drawing.following_record(marker))
            {
                Ok(index) => index,
                Err(error) => match report.as_deref_mut() {
                    Some(report) => {
                        report(ordinal + 1, error);
                        continue;
                    }
                    None => return Err(error),
                },
            };
            if !records_to_match.remove(&obj_index) {
                continue;
            }
            let obj = records[obj_index].1;
            let result = (|| -> Result<DrawingObject> {
                if obj[4] == 8 {
                    let macro_name = crate::vba::picture_macro(obj)?
                        .map(|operand| names.picture_macro_name(operand, sheet).map(str::to_owned))
                        .transpose()?;
                    Ok(DrawingObject::Picture(Picture::read(
                        shape,
                        obj,
                        ordinal + 1,
                        macro_name,
                    )?))
                } else {
                    let metro = shape.children.iter().any(|child| child.kind == 0xf122);
                    let (text, text_box) = if metro || obj[4] == 6 {
                        let txo = drawing.following_record(shape.single(0xf00d)?)?;
                        let text_records =
                            records.get(txo..).context("missing shape text record")?;
                        if metro {
                            ensure!(
                                !styles.theme.has_record(),
                                "UNSUPPORTED: metroBlob shape using a source Theme record"
                            );
                            let (text, _, rich) = crate::notes::read_text(text_records)?;
                            ensure!(!rich, "UNSUPPORTED: metroBlob shape rich text");
                            (Some(text), None)
                        } else {
                            (
                                None,
                                Some(TextBox::read(text_records, styles, &resolve_sheet)?),
                            )
                        }
                    } else {
                        (None, None)
                    };
                    Ok(DrawingObject::Shape(PassiveShape::read(
                        shape,
                        obj,
                        ordinal + 1,
                        text.as_deref(),
                        text_box,
                    )?))
                }
            })();
            match result {
                Ok(object) => pictures.push((obj_index, object)),
                Err(error) => match report.as_deref_mut() {
                    Some(report) => report(ordinal + 1, error),
                    None => return Err(error),
                },
            }
        }
        if let Some(report) = report {
            for record in records_to_match {
                report(
                    0,
                    anyhow::anyhow!("BIFF 记录 {record} 的绘图对象不支持分组或未找到匹配项"),
                );
            }
        } else {
            ensure!(
                records_to_match.is_empty(),
                "UNSUPPORTED: unmatched or grouped OfficeArt picture or shape"
            );
        }
        Ok(Self(pictures))
    }

    pub fn retain_available_media(
        &mut self,
        media: &MediaStore,
        mut report: impl FnMut(usize, String),
    ) {
        self.0.retain(|(record, object)| {
            let DrawingObject::Picture(picture) = object else {
                return true;
            };
            let reason = match media.get(picture.media) {
                Some(Ok(_)) => return true,
                Some(Err(error)) => format!("{error:#}"),
                None => "缺少对应的 OfficeArt 图像".to_owned(),
            };
            report(*record, reason);
            false
        });
    }
}

impl Picture {
    fn read(
        shape: &ArtRecord<'_>,
        object: &[u8],
        ordinal: usize,
        macro_name: Option<String>,
    ) -> Result<Self> {
        ensure!(
            shape
                .children
                .iter()
                .all(|item| matches!(item.kind, 0xf00a | 0xf00b | 0xf010 | 0xf011)),
            "unsupported embellishments on OfficeArt picture"
        );
        let shape_info = shape.single(0xf00a)?;
        ensure!(
            shape_info.version == 2
                && matches!(shape_info.instance, 1 | 75)
                && shape_info.payload.len() == 8,
            "unsupported OfficeArt picture shape"
        );
        let flags = u32::from_le_bytes(shape_info.payload[4..].try_into()?);
        let flips = flags & 0xc0;
        ensure!(
            flags & !0xc0 == 0x0a00,
            "unsupported OfficeArt picture configuration"
        );
        let anchor = read_anchor(shape, false)?;
        let props = shape.single(0xf00b)?;
        ensure!(
            props.version == 3,
            "unsupported OfficeArt picture property version"
        );
        let (index, mut complex) = props
            .payload
            .split_at_checked(usize::from(props.instance) * 6)
            .context("truncated picture property table")?;
        let (mut media, mut name, mut description, mut rotation) = (None, None, None, 0);
        let mut crop = [0; 4];
        let mut no_line = false;
        let mut grayscale = false;
        let mut omitted_display_flags = 0;
        let mut seen = BTreeSet::new();
        for property in index.chunks_exact(6) {
            let key = word(property);
            let id = key & 0x3fff;
            ensure!(seen.insert(id), "duplicate OfficeArt picture property");
            let value = u32::from_le_bytes(property[2..].try_into()?);
            match key {
                0x4104 => {
                    media = Some(
                        usize::try_from(value)?
                            .checked_sub(1)
                            .context("invalid zero image store index")?,
                    )
                }
                0xc380 | 0xc381 => {
                    let label = read_drawing_text(&mut complex, value)?;
                    if key == 0xc380 {
                        name = Some(label);
                    } else {
                        description = Some(label);
                    }
                }
                4 => rotation = rotation_angle(value as i32)?,
                0x0100..=0x0103 => {
                    let fraction = value as i32;
                    ensure!(
                        (-65_536..=65_536).contains(&fraction),
                        "UNSUPPORTED: OfficeArt picture crop exceeds the image extent"
                    );
                    crop[usize::from(key - 0x0100)] =
                        (f64::from(fraction) * (100_000.0 / 65_536.0)).round() as i32;
                }
                0x013f => {
                    // Only a set use bit makes the corresponding flag effective.
                    let enabled = (value >> 16) & value & 0x7f;
                    omitted_display_flags = enabled & !0x04;
                    // If both effects are active, their order is unknown. Keep
                    // the original image rather than guessing the visual effect.
                    grayscale = enabled & 0x06 == 0x04;
                    if enabled & 0x06 == 0x06 {
                        omitted_display_flags |= 0x04;
                    }
                }
                // Excel writes the Protection Boolean Properties block with
                // all lock bits explicitly false for ordinary pictures. The
                // omitted OOXML lock is equivalent; non-default protection
                // settings remain unsupported rather than being discarded.
                0x007f if value == 0x01fb0000 => (),
                // Excel writes this default shape-boolean metadata for the
                // sample picture. Excel COM reports neither horizontal nor
                // vertical flip for it, so it does not alter the visual
                // transform represented by the DrawingML shape.
                0x033f if value == 0x00180010 => (),
                // This sample's other active shape-boolean bit is reserved
                // as unused by MS-ODRAW and therefore has no defined effect.
                0x033f if value == 0x00020000 => (),
                // Group Shape Boolean Properties explicitly set hidden=false;
                // the visible picture remains visible in Excel COM.
                0x03bf if value == 0x00020000 => (),
                0x1bf if value == 0x100000 => (),
                0x1ff if value == 0x00080000 => no_line = true,
                0x1ff if value == 0x180000 => (),
                _ => bail!(
                    "unsupported OfficeArt picture property {id:#06x} value={value:#010x} key={key:#06x}"
                ),
            }
        }
        ensure!(
            complex.is_empty(),
            "unaccounted OfficeArt picture property data"
        );
        let [top, bottom, left, right] = crop;
        ensure!(
            crop.iter().all(|&side| side < 100_000)
                && top + bottom < 100_000
                && left + right < 100_000,
            "OfficeArt picture crop removes the visible image"
        );
        let object_flags = word(object.get(8..10).context("missing picture FtCmo flags")?);
        Ok(Self {
            object_id: word(
                object
                    .get(6..8)
                    .context("missing picture FtCmo object id")?,
            ),
            media: media.context("OfficeArt picture has no image store index")?,
            anchor,
            name: name.unwrap_or_else(|| format!("Picture {ordinal}")),
            description,
            macro_name,
            rotation,
            flips,
            crop,
            no_line,
            grayscale,
            omitted_display_flags,
            locked: object_flags & 1 != 0,
            printable: object_flags & 0x0010 != 0,
        })
    }
}

fn rotation_angle(fixed: i32) -> Result<i32> {
    let degrees = f64::from(fixed) / 65536.0;
    ensure!(
        (-360.0..=360.0).contains(&degrees),
        "invalid OfficeArt rotation"
    );
    Ok((degrees * 60000.0).round() as i32)
}

fn read_drawing_text(complex: &mut &[u8], length: u32) -> Result<String> {
    let (text, remaining) = complex
        .split_at_checked(usize::try_from(length)?)
        .context("truncated OfficeArt drawing metadata")?;
    *complex = remaining;
    let text = text
        .strip_suffix(&[0, 0])
        .context("unterminated OfficeArt drawing metadata")?;
    ensure!(
        text.len() % 2 == 0,
        "misaligned UTF-16 OfficeArt drawing metadata"
    );
    Ok(String::from_utf16(
        &text.chunks_exact(2).map(word).collect::<Vec<_>>(),
    )?)
}

fn read_anchor(shape: &ArtRecord<'_>, allow_zero_extent: bool) -> Result<[u16; 9]> {
    let coords = shape.single(0xf010)?;
    ensure!(
        coords.version == 0 && coords.instance == 0 && coords.payload.len() == 18,
        "invalid OfficeArt cell anchor"
    );
    let anchor: [u16; 9] = std::array::from_fn(|index| word(&coords.payload[2 * index..]));
    let ordered = |start, end| start < end || allow_zero_extent && start == end;
    ensure!(
        matches!(anchor[0], 0 | 2 | 3)
            && anchor[1] < 256
            && anchor[5] < 256
            && anchor[2] <= 1024
            && anchor[6] <= 1024
            && anchor[4] <= 256
            && anchor[8] <= 256
            && ordered((anchor[1], anchor[2]), (anchor[5], anchor[6]))
            && ordered((anchor[3], anchor[4]), (anchor[7], anchor[8])),
        "unsupported or reversed OfficeArt cell anchor"
    );
    Ok(anchor)
}

impl PassiveShape {
    fn read(
        shape: &ArtRecord<'_>,
        object: &[u8],
        ordinal: usize,
        metro_text: Option<&str>,
        mut text_box: Option<TextBox>,
    ) -> Result<Self> {
        ensure!(
            object.len() == 26 && object[22..] == [0; 4],
            "UNSUPPORTED: OfficeArt shape has additional object records"
        );
        let flags = word(&object[8..]);
        ensure!(
            flags & 0x0186 == 0,
            "UNSUPPORTED: OfficeArt shape with reserved, default-size, disabled or auxiliary object flags"
        );
        ensure!(
            shape.children.len()
                == 4 + usize::from(metro_text.is_some()) * 2 + usize::from(text_box.is_some()),
            "UNSUPPORTED: OfficeArt shape has text or additional drawing records"
        );
        let info = shape.single(0xf00a)?;
        ensure!(
            info.version == 2 && info.payload.len() == 8,
            "invalid OfficeArt shape record"
        );
        let shape_flags = u32::from_le_bytes(info.payload[4..].try_into()?);
        ensure!(
            shape_flags & !0xc0 == 0x0a00,
            "UNSUPPORTED: OfficeArt shape flags"
        );
        let flips = shape_flags & 0xc0;
        let (geometry, default_name) = match (object[4], info.instance) {
            (1, 20) => ("line", "Line"),
            (2, 1) => ("rect", "Rectangle"),
            (3, 3) => ("ellipse", "Oval"),
            (6, 202) if text_box.is_some() => ("rect", "TextBox"),
            _ => bail!("UNSUPPORTED: OfficeArt shape geometry"),
        };
        let straight = geometry == "line";
        let props = shape.single(0xf00b)?;
        ensure!(
            props.version == 3,
            "unsupported OfficeArt shape property version"
        );
        let (index, mut complex) = props
            .payload
            .split_at_checked(usize::from(props.instance) * 6)
            .context("truncated OfficeArt shape properties")?;
        let mut fill = None;
        let mut line = None;
        let mut no_fill = false;
        let mut no_line = false;
        let mut rotation = 0;
        let mut line_width = None;
        let mut line_dash = None;
        let mut line_ends = [LineEnd::default(), LineEnd::default()];
        let mut name = None;
        let mut description = None;
        let mut seen = BTreeSet::new();
        for property in index.chunks_exact(6) {
            let key = word(property);
            ensure!(
                seen.insert(key & 0x3fff),
                "duplicate OfficeArt shape property"
            );
            let value = u32::from_le_bytes(property[2..].try_into()?);
            let color = || -> Result<String> {
                ensure!(
                    property[5] == 0,
                    "UNSUPPORTED: indirect OfficeArt shape color"
                );
                Ok(format!(
                    "{:02X}{:02X}{:02X}",
                    property[2], property[3], property[4]
                ))
            };
            match key {
                4 => rotation = rotation_angle(value as i32)?,
                0x0180 if value == 0 => (), // Solid fill.
                0x00bf if value == 0x0008_0008 => {
                    if let Some(text_box) = &mut text_box {
                        text_box.fit_shape = true;
                    }
                }
                0x0081..=0x0084 if text_box.is_some() && value <= 20_116_800 => {
                    if let Some(text_box) = &mut text_box {
                        text_box.margins[usize::from(key - 0x0081)] = Some(value);
                    }
                }
                0x0182 | 0x01c1 if value == 0x0001_0000 => (), // Fully opaque.
                0x01bf if value == 0x0010_0010 => (),          // Explicitly filled.
                0x01bf if value == 0x0010_0000 => no_fill = true,
                0x01ff if value == 0x0008_0008 => (), // Explicitly lined.
                0x01ff if value == 0x0008_0000 => no_line = true,
                0x0181 => fill = Some(color()?),
                0x01c0 => line = Some(color()?),
                0x01cb if (1..=20_116_800).contains(&value) => {
                    line_width = Some(value);
                }
                0x01ce if straight => {
                    let options = [
                        "solid",
                        "sysDash",
                        "sysDot",
                        "sysDashDot",
                        "sysDashDotDot",
                        "dot",
                        "dash",
                        "lgDash",
                        "dashDot",
                        "lgDashDot",
                        "lgDashDotDot",
                    ];
                    line_dash = Some(
                        *options
                            .get(usize::try_from(value)?)
                            .context("invalid OfficeArt line dash style")?,
                    );
                }
                0x01d0..=0x01d5 if straight => {
                    let end = match key {
                        0x01d0 | 0x01d2 | 0x01d3 => &mut line_ends[0],
                        _ => &mut line_ends[1],
                    };
                    end.read(key, value)?;
                }
                0xc380 => name = Some(read_drawing_text(&mut complex, value)?),
                0xc381 => description = Some(read_drawing_text(&mut complex, value)?),
                id => bail!("UNSUPPORTED: OfficeArt shape property {id:#06x}"),
            }
        }
        ensure!(
            complex.is_empty(),
            "unaccounted OfficeArt shape property data"
        );
        let fill = if no_fill || straight {
            None
        } else {
            Some(fill.context("UNSUPPORTED: OfficeArt shape has no explicit solid fill")?)
        };
        let line = if no_line {
            None
        } else {
            Some(line.context("UNSUPPORTED: OfficeArt shape has no explicit line color")?)
        };
        let metro = if let Some(text) = metro_text {
            ensure!(
                fill.as_deref() == Some("4472C4") && line.is_some() && line_width.is_none()
                    && rotation == 0 && flips == 0,
                "UNSUPPORTED: metroBlob shape legacy style or transform disagrees with its supported DrawingML"
            );
            let name = name
                .as_deref()
                .filter(|name| !name.is_empty())
                .context("missing metroBlob shape source name")?;
            Some(crate::metro_shape::read(
                shape.single(0xf122)?,
                word(&object[6..]),
                geometry,
                name,
                text,
            )?)
        } else {
            None
        };
        Ok(Self {
            anchor: read_anchor(shape, metro.is_some() || straight)?,
            geometry,
            name: name
                .filter(|name| !name.is_empty())
                .unwrap_or_else(|| format!("{default_name} {ordinal}")),
            description,
            fill,
            line,
            // MS-ODRAW lineWidth defaults to 0.75 points (9525 EMU).
            line_width: line_width.unwrap_or(9525),
            line_dash,
            line_ends,
            locked: flags & 1 != 0,
            printable: flags & 0x10 != 0,
            rotation,
            flips,
            metro,
            text_box,
        })
    }

    fn write(&self, xml: &mut String, index: u32, layout: &Layout) -> Result<()> {
        let bounds = if let Some(metro) = &self.metro {
            metro.write_anchor(xml)?;
            metro.transform
        } else {
            write_anchor(xml, self.anchor, layout, self.geometry == "line", false)?
        };
        xml.push_str("<xdr:sp");
        if let Some(text_box) = &self.text_box {
            write!(xml, " fLocksText=\"{}\"", u8::from(text_box.locked))?;
            if let Some(link) = &text_box.text_link {
                write!(xml, " textlink=\"{}\"", xml_attribute(link)?)?;
            }
        }
        write!(
            xml,
            "><xdr:nvSpPr><xdr:cNvPr id=\"{index}\" name=\"{}\"",
            xml_attribute(&self.name)?
        )?;
        if let Some(description) = &self.description {
            write!(xml, " descr=\"{}\"", xml_attribute(description)?)?;
        }
        xml.push_str("/>");
        if self.text_box.is_some() {
            xml.push_str("<xdr:cNvSpPr txBox=\"1\"/>");
        } else {
            xml.push_str("<xdr:cNvSpPr/>");
        }
        xml.push_str("</xdr:nvSpPr><xdr:spPr>");
        let transform = shape_transform(bounds, self.rotation)?;
        write_transform(xml, transform, self.rotation, self.flips)?;
        write!(
            xml,
            "<a:prstGeom prst=\"{}\"><a:avLst/></a:prstGeom>",
            self.geometry
        )?;
        if let Some(fill) = &self.fill {
            write!(
                xml,
                "<a:solidFill><a:srgbClr val=\"{fill}\"/></a:solidFill>"
            )?;
        } else {
            xml.push_str("<a:noFill/>");
        }
        if let Some(metro) = &self.metro {
            let fill = self
                .fill
                .as_deref()
                .context("missing validated metroBlob fill")?;
            write!(xml, "<a:ln w=\"{}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:srgbClr val=\"{fill}\"><a:shade val=\"50000\"/></a:srgbClr></a:solidFill><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln></xdr:spPr>", metro.line_width)?;
            metro.write_text(xml)?;
        } else {
            if let Some(line) = &self.line {
                write!(
                    xml,
                    "<a:ln w=\"{}\"><a:solidFill><a:srgbClr val=\"{line}\"/></a:solidFill>",
                    self.line_width
                )?;
                if let Some(dash) = self.line_dash {
                    write!(xml, "<a:prstDash val=\"{dash}\"/>")?;
                }
                for (element, end) in ["headEnd", "tailEnd"].into_iter().zip(&self.line_ends) {
                    end.write(xml, element)?;
                }
                xml.push_str("</a:ln>");
            } else {
                xml.push_str("<a:ln><a:noFill/></a:ln>");
            }
            xml.push_str("</xdr:spPr>");
            if let Some(text_box) = &self.text_box {
                text_box.write_text(xml)?;
            }
        }
        write!(xml, "</xdr:sp><xdr:clientData fLocksWithSheet=\"{}\" fPrintsWithSheet=\"{}\"/></xdr:twoCellAnchor>", u8::from(self.locked), u8::from(self.printable))?;
        Ok(())
    }
}

impl LineEnd {
    fn read(&mut self, key: u16, value: u32) -> Result<()> {
        let index = usize::try_from(value)?;
        match key {
            0x01d0 | 0x01d1 => {
                self.decoration = Some(
                    *["none", "triangle", "stealth", "diamond", "oval", "arrow"]
                        .get(index)
                        .context("unsupported OfficeArt arrowhead")?,
                );
            }
            0x01d2 | 0x01d3 | 0x01d4 | 0x01d5 => {
                let size = *["sm", "med", "lg"]
                    .get(index)
                    .context("invalid OfficeArt arrowhead size")?;
                if matches!(key, 0x01d2 | 0x01d4) {
                    self.width = Some(size);
                } else {
                    self.length = Some(size);
                }
            }
            _ => bail!("invalid OfficeArt arrowhead property"),
        }
        Ok(())
    }

    fn write(&self, xml: &mut String, element: &str) -> Result<()> {
        if self.decoration.is_some() || self.width.is_some() || self.length.is_some() {
            write!(
                xml,
                "<a:{element} type=\"{}\" w=\"{}\" len=\"{}\"/>",
                self.decoration.unwrap_or("none"),
                self.width.unwrap_or("med"),
                self.length.unwrap_or("med")
            )?;
        }
        Ok(())
    }
}

impl TextBox {
    fn read(
        records: &[(u16, &[u8])],
        styles: &StyleRecords<'_>,
        resolve_sheet: &impl Fn(u16) -> Result<String>,
    ) -> Result<Self> {
        let (runs, tokens) =
            crate::notes::read_text_runs(records).context("read BIFF textbox text")?;
        let header = records[0].1;
        let flags = word(header);
        ensure!(
            flags & !0x027e == 0,
            "UNSUPPORTED: special BIFF textbox text flags"
        );
        let orientation = match word(&header[2..]) {
            0 => "horz",
            1 => "wordArtVert",
            2 => "vert270",
            3 => "vert",
            _ => bail!("UNSUPPORTED: BIFF textbox orientation"),
        };
        let horizontal = match (flags >> 1) & 7 {
            1 => "l",
            2 => "ctr",
            3 => "r",
            4 => "just",
            7 => "dist",
            _ => bail!("UNSUPPORTED: BIFF textbox horizontal alignment"),
        };
        let vertical = match (flags >> 4) & 7 {
            1 => "t",
            2 => "ctr",
            3 => "b",
            4 => "just",
            7 => "dist",
            _ => bail!("UNSUPPORTED: BIFF textbox vertical alignment"),
        };
        let mut fonts = BTreeMap::new();
        for &(_, font) in &runs {
            if let std::collections::btree_map::Entry::Vacant(entry) = fonts.entry(font) {
                entry.insert(Self::font_xml(styles, font)?);
            }
        }
        Ok(Self {
            runs,
            fonts,
            horizontal,
            vertical,
            orientation,
            fit_shape: false,
            locked: flags & 0x0200 != 0,
            margins: [None; 4],
            text_link: (!tokens.is_empty())
                .then(|| textbox_reference(tokens, resolve_sheet))
                .transpose()?,
        })
    }

    fn font_xml(styles: &StyleRecords<'_>, index: u16) -> Result<String> {
        let font = styles.indexed_font_record(index)?;
        let face = crate::biff::unicode(&font[16..], usize::from(font[14]), font[15])?;
        let size = u32::from(word(font)) * 5;
        let style = word(&font[2..]);
        ensure!(
            !face.is_empty()
                && (100..=400_000).contains(&size)
                && style & !0x000b == 0
                && word(&font[8..]) == 0,
            "UNSUPPORTED: BIFF textbox font properties"
        );
        let color = match word(&font[4..]) {
            64 | 0x7fff => 0,
            65 => 0xffffff,
            index => styles
                .indexed_rgb(u32::from(index))
                .context("unsupported BIFF textbox font color")?,
        };
        let underline = match font[10] {
            0 => "none",
            1 => "sng",
            2 => "dbl",
            _ => bail!("UNSUPPORTED: BIFF textbox underline"),
        };
        let strike = if style & 8 == 0 {
            "noStrike"
        } else {
            "sngStrike"
        };
        Ok(format!(
            "<a:rPr sz=\"{size}\" b=\"{}\" i=\"{}\" u=\"{underline}\" strike=\"{strike}\"><a:solidFill><a:srgbClr val=\"{color:06X}\"/></a:solidFill><a:latin typeface=\"{}\"/><a:ea typeface=\"{}\"/><a:cs typeface=\"{}\"/></a:rPr>",
            u8::from(word(&font[6..]) >= 700), u8::from(style & 2 != 0),
            xml_attribute(&face)?, xml_attribute(&face)?, xml_attribute(&face)?
        ))
    }

    fn write_text(&self, xml: &mut String) -> Result<()> {
        write!(
            xml,
            "<xdr:txBody><a:bodyPr anchor=\"{}\" vert=\"{}\"",
            self.vertical, self.orientation
        )?;
        for (key, value) in ["lIns", "tIns", "rIns", "bIns"]
            .into_iter()
            .zip(self.margins)
        {
            if let Some(value) = value {
                write!(xml, " {key}=\"{value}\"")?;
            }
        }
        let fit = if self.fit_shape {
            "<a:spAutoFit/>"
        } else {
            "<a:noAutofit/>"
        };
        write!(
            xml,
            ">{fit}</a:bodyPr><a:lstStyle/><a:p><a:pPr algn=\"{}\"/>",
            self.horizontal
        )?;
        let mut after_cr = false;
        for (text, font_index) in &self.runs {
            let font = &self.fonts[font_index];
            if text.is_empty() {
                write!(xml, "<a:r>{font}<a:t/></a:r>")?;
            }
            for fragment in text.split_inclusive(['\r', '\n']) {
                if after_cr && fragment == "\n" {
                    after_cr = false;
                    continue;
                }
                after_cr = fragment.ends_with('\r');
                if let Some(line) = fragment.strip_suffix(['\r', '\n']) {
                    if !line.is_empty() {
                        write!(xml, "<a:r>{font}<a:t>{}</a:t></a:r>", escape_text(line)?)?;
                    }
                    write!(xml, "<a:br>{font}</a:br>")?;
                } else {
                    write!(
                        xml,
                        "<a:r>{font}<a:t>{}</a:t></a:r>",
                        escape_text(fragment)?
                    )?;
                }
            }
        }
        xml.push_str("</a:p></xdr:txBody>");
        Ok(())
    }
}

fn textbox_reference(
    tokens: &[u8],
    resolve_sheet: &impl Fn(u16) -> Result<String>,
) -> Result<String> {
    use rust_xlsxwriter::utility::{quote_sheet_name, row_col_to_cell_absolute};
    let cell = |row: u16, col: u16| -> Result<String> {
        ensure!(
            col < 256,
            "UNSUPPORTED: relative or invalid BIFF textbox reference"
        );
        Ok(row_col_to_cell_absolute(u32::from(row), col))
    };
    let (&token, operand) = tokens
        .split_first()
        .context("empty BIFF textbox reference")?;
    let (cell_count, sheet) = match (token, operand.len()) {
        (0x24 | 0x44 | 0x64, 4) => (1, None),
        (0x25 | 0x45 | 0x65, 8) => (2, None),
        (0x3a | 0x5a | 0x7a, 6) => (1, Some(resolve_sheet(word(operand))?)),
        (0x3b | 0x5b | 0x7b, 10) => (2, Some(resolve_sheet(word(operand))?)),
        _ => bail!("UNSUPPORTED: BIFF textbox link must be an absolute local cell or area"),
    };
    let mut reference = String::new();
    let coords = if sheet.is_some() {
        &operand[2..]
    } else {
        operand
    };
    if let Some(sheet) = sheet {
        write!(reference, "{}!", quote_sheet_name(&sheet))?;
    }
    if cell_count == 1 {
        reference.push_str(&cell(word(coords), word(&coords[2..]))?);
    } else {
        let [top, bottom, left, right] = [0, 2, 4, 6].map(|at| word(&coords[at..]));
        ensure!(top <= bottom && left <= right, "reversed BIFF textbox area");
        write!(reference, "{}:{}", cell(top, left)?, cell(bottom, right)?)?;
    }
    Ok(reference)
}

#[derive(Default)]
pub struct PicturePackage<'a> {
    pub xml_parts: BTreeMap<String, String>,
    pub replaced_parts: BTreeMap<String, String>,
    pub media_parts: BTreeMap<String, &'a [u8]>,
    pub content_types: String,
}

pub struct ExistingDrawing {
    name: String,
    xml: String,
    relationships: String,
    chart_order: BTreeMap<usize, ChartDrawingIdentity>,
}

impl ExistingDrawing {
    pub fn read(
        archive: &mut ZipArchive<impl Read + Seek>,
        index: usize,
        first_chart: usize,
        drawing_order: Vec<ChartDrawingIdentity>,
    ) -> Result<Self> {
        let mut sheet = String::new();
        archive
            .by_name(&format!("xl/worksheets/sheet{index}.xml"))?
            .read_to_string(&mut sheet)?;
        let sheet = Document::parse(&sheet)?;
        let mut drawings = sheet
            .root_element()
            .children()
            .filter(|node| node.has_tag_name((SHEET_NS, "drawing")));
        let id = drawings
            .next()
            .and_then(|node| node.attribute((REL, "id")))
            .context("chart worksheet has no drawing relationship")?;
        ensure!(
            drawings.next().is_none(),
            "chart worksheet has multiple drawing records"
        );
        let mut relationships = String::new();
        archive
            .by_name(&format!("xl/worksheets/_rels/sheet{index}.xml.rels"))?
            .read_to_string(&mut relationships)?;
        let relationships = Document::parse(&relationships)?;
        let mut matches = relationships.root_element().children().filter(|node| {
            node.has_tag_name((PACKAGE_REL, "Relationship")) && node.attribute("Id") == Some(id)
        });
        let relation = matches
            .next()
            .context("missing chart drawing relationship")?;
        ensure!(
            matches.next().is_none()
                && relation
                    .attribute("Type")
                    .and_then(|kind| kind.strip_suffix("/drawing"))
                    == Some(REL)
                && relation.attribute("TargetMode").is_none(),
            "invalid chart drawing relationship"
        );
        let name = relation
            .attribute("Target")
            .and_then(|target| target.strip_prefix("../drawings/"))
            .filter(|name| {
                name.strip_prefix("drawing")
                    .and_then(|name| name.strip_suffix(".xml"))
                    .is_some_and(|id| !id.is_empty() && id.bytes().all(|ch| ch.is_ascii_digit()))
            })
            .context("unexpected chart drawing part name")?
            .to_owned();
        let mut xml = String::new();
        archive
            .by_name(&format!("xl/drawings/{name}"))?
            .read_to_string(&mut xml)?;
        let mut relationships = String::new();
        archive
            .by_name(&format!("xl/drawings/_rels/{name}.rels"))?
            .read_to_string(&mut relationships)?;
        Ok(Self {
            name,
            xml,
            relationships,
            chart_order: (first_chart..).zip(drawing_order).collect(),
        })
    }

    fn last_object_id(&self) -> Result<usize> {
        let input = Document::parse(&self.xml)?;
        let root = input.root_element();
        ensure!(
            root.has_tag_name((XDR, "wsDr")),
            "invalid chart drawing root"
        );
        let mut used = BTreeSet::new();
        for node in root
            .descendants()
            .filter(|node| node.has_tag_name((XDR, "cNvPr")))
        {
            let id = node
                .attribute("id")
                .context("missing drawing object id")?
                .parse::<u32>()?;
            ensure!(used.insert(id), "duplicate drawing object id");
        }
        let id = used
            .last()
            .copied()
            .context("missing chart drawing object")?;
        Ok(usize::try_from(id)?)
    }

    fn merge(&self, mut objects: BTreeMap<usize, String>, layout: &Layout) -> Result<String> {
        let rels = Document::parse(&self.relationships)?;
        ensure!(
            rels.root_element()
                .has_tag_name((PACKAGE_REL, "Relationships")),
            "invalid drawing relationships"
        );
        let mut chart_ids = BTreeMap::new();
        let mut numbers = BTreeSet::new();
        for relation in rels
            .root_element()
            .children()
            .filter(|node| node.is_element())
        {
            ensure!(
                relation.has_tag_name((PACKAGE_REL, "Relationship"))
                    && relation
                        .attribute("Type")
                        .and_then(|value| value.strip_suffix("/chart"))
                        == Some(REL)
                    && relation.attribute("TargetMode").is_none(),
                "unexpected generated chart relationship"
            );
            let id = relation
                .attribute("Id")
                .context("missing chart relationship id")?;
            let number = relation
                .attribute("Target")
                .and_then(|target| target.strip_prefix("../charts/chart"))
                .and_then(|target| target.strip_suffix(".xml"))
                .context("unexpected generated chart part name")?
                .parse::<usize>()?;
            let source_order = self
                .chart_order
                .get(&number)
                .cloned()
                .context("chart relationship points outside its worksheet")?;
            ensure!(
                chart_ids.insert(id, source_order).is_none() && numbers.insert(number),
                "duplicate generated chart relationship"
            );
        }
        ensure!(
            numbers.len() == self.chart_order.len(),
            "missing generated chart relationship"
        );

        let input = Document::parse(&self.xml)?;
        let root = input.root_element();
        ensure!(
            root.has_tag_name((XDR, "wsDr")),
            "invalid chart drawing root"
        );
        let mut content = None::<std::ops::Range<usize>>;
        for anchor in root.children().filter(|node| node.is_element()) {
            ensure!(
                anchor.has_tag_name((XDR, "twoCellAnchor"))
                    || anchor.has_tag_name((XDR, "oneCellAnchor"))
                    || anchor.has_tag_name((XDR, "absoluteAnchor")),
                "unexpected generated chart drawing anchor"
            );
            let mut charts = anchor
                .descendants()
                .filter(|node| node.has_tag_name((CHART, "chart")));
            let id = charts
                .next()
                .and_then(|chart| chart.attribute((REL, "id")))
                .context("missing chart anchor relationship id")?;
            ensure!(
                charts.next().is_none(),
                "multiple charts in one drawing anchor"
            );
            let chart_identity = chart_ids
                .remove(id)
                .context("missing or repeated chart anchor relationship")?;
            let range = anchor.range();
            let anchor_xml = &self.xml[range.clone()];
            let anchor_xml = if let Some(object_id) = chart_identity.object_id {
                patch_chart_identity(
                    anchor_xml,
                    object_id,
                    chart_identity
                        .object_name
                        .as_deref()
                        .or(chart_identity.default_name.as_deref()),
                    chart_identity.anchor,
                    layout,
                )?
            } else {
                anchor_xml.to_owned()
            };
            ensure!(
                objects
                    .insert(chart_identity.source_order, anchor_xml)
                    .is_none(),
                "duplicate source drawing order"
            );
            if let Some(span) = &mut content {
                span.end = range.end;
            } else {
                content = Some(range);
            }
        }
        ensure!(chart_ids.is_empty(), "missing generated chart anchor");
        let mut xml = self.xml.clone();
        xml.replace_range(
            content.context("missing chart drawing content")?,
            &objects.into_values().collect::<String>(),
        );
        Document::parse(&xml).context("validate ordered chart and worksheet drawing")?;
        Ok(xml)
    }
}

fn patch_chart_identity(
    anchor: &str,
    object_id: u16,
    default_name: Option<&str>,
    source_anchor: [u16; 9],
    layout: &Layout,
) -> Result<String> {
    let prefix = format!(r#"<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{DRAWING}" xmlns:c="{CHART}">"#);
    let wrapped = format!("{prefix}{anchor}</xdr:wsDr>");
    let document = Document::parse(&wrapped)?;
    let root = document.root_element();
    let identity = document
        .descendants()
        .find(|node| node.has_tag_name((XDR, "cNvPr")))
        .context("generated chart anchor has no nonvisual identity")?;
    ensure!(
        identity.attributes().count() == 2
            && identity.attribute("id").is_some()
            && identity.attribute("name").is_some()
            && identity.children().all(|node| !node.is_element()),
        "unexpected generated chart identity structure"
    );
    let range = identity.range();
    let anchor_range = range.start - prefix.len()..range.end - prefix.len();
    ensure!(
        anchor[anchor_range.clone()].starts_with("<xdr:cNvPr")
            && anchor[anchor_range].ends_with("/>"),
        "unexpected generated chart identity element"
    );
    let drawing_id = 1024_u32
        .checked_add(u32::from(object_id))
        .context("BIFF chart object ID overflow")?;
    let name = default_name.unwrap_or_else(|| identity.attribute("name").unwrap());
    let name = escape_text(name)?.replace('"', "&quot;");
    let identity_replacement = format!(r#"<xdr:cNvPr id="{drawing_id}" name="{name}"/>"#);
    let (from_replacement, to_replacement) = normalized_anchor_fragments(layout, source_anchor)?;
    let drawing_anchor = root
        .children()
        .find(|node| node.is_element())
        .context("missing generated chart anchor")?;
    let from = drawing_anchor
        .children()
        .find(|node| node.has_tag_name((XDR, "from")))
        .context("missing generated chart from-anchor")?;
    let to = drawing_anchor
        .children()
        .find(|node| node.has_tag_name((XDR, "to")))
        .context("missing generated chart to-anchor")?;
    let mut replacements = vec![
        (range, identity_replacement),
        (from.range(), from_replacement),
        (to.range(), to_replacement),
    ]
    .into_iter()
    .map(|(range, replacement)| {
        let range = range.start - prefix.len()..range.end - prefix.len();
        (range, replacement)
    })
    .collect::<Vec<_>>();
    replacements.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
    let mut output = anchor.to_owned();
    for (range, replacement) in replacements {
        output.replace_range(range, &replacement);
    }
    Document::parse(&format!("{prefix}{output}</xdr:wsDr>"))
        .context("validate chart drawing object identity")?;
    Ok(output)
}

fn normalized_anchor_fragments(layout: &Layout, anchor: [u16; 9]) -> Result<(String, String)> {
    let mut xml = String::new();
    write_anchor(&mut xml, anchor, layout, false, true)?;
    xml.push_str("</xdr:twoCellAnchor>");
    let document = Document::parse(&xml)?;
    let root = document.root_element();
    let from = root
        .children()
        .find(|node| node.has_tag_name((XDR, "from")))
        .context("missing normalized drawing from-anchor")?;
    let to = root
        .children()
        .find(|node| node.has_tag_name((XDR, "to")))
        .context("missing normalized drawing to-anchor")?;
    Ok((xml[from.range()].to_owned(), xml[to.range()].to_owned()))
}

impl<'a> PicturePackage<'a> {
    pub fn add_sheet(
        &mut self,
        index: usize,
        layout: &Layout,
        media: &'a MediaStore,
        existing: Option<ExistingDrawing>,
    ) -> Result<Option<String>> {
        if layout.pictures.is_empty() && existing.is_none() {
            return Ok(None);
        }
        let id_base = existing
            .as_ref()
            .map(ExistingDrawing::last_object_id)
            .transpose()?
            .unwrap_or(0);
        let mut objects = BTreeMap::new();
        let mut rels = String::new();
        let mut used = BTreeSet::new();
        let mut picture_ids = BTreeSet::new();
        for (ordinal, (source_order, object)) in layout.pictures.0.iter().enumerate() {
            let id = id_base
                .checked_add(ordinal + 1)
                .context("drawing object id overflow")?;
            let id = u32::try_from(id)?;
            let std::collections::btree_map::Entry::Vacant(entry) = objects.entry(*source_order)
            else {
                bail!("duplicate BIFF drawing object order");
            };
            let markup = entry.insert(String::new());
            let picture = match object {
                DrawingObject::Shape(shape) => {
                    shape.write(markup, id, layout)?;
                    continue;
                }
                DrawingObject::Picture(picture) => picture,
            };
            let picture_id = picture.drawing_id()?;
            ensure!(
                usize::try_from(picture_id)? > id_base && picture_ids.insert(picture_id),
                "BIFF picture object ID conflicts with another drawing object"
            );
            let entry = media
                .get(picture.media)
                .context("picture references a missing OfficeArt image")?
                .as_ref()
                .map_err(|error| {
                    anyhow::anyhow!("UNSUPPORTED: referenced OfficeArt image: {error:#}")
                })?;
            let media_file = format!("rustToolsImage{}.{}", picture.media + 1, entry.extension);
            let media_path = format!("xl/media/{media_file}");
            if self
                .media_parts
                .insert(media_path.clone(), &entry.bytes)
                .is_none()
            {
                write!(
                    self.content_types,
                    "<Override PartName=\"/{media_path}\" ContentType=\"{}\"/>",
                    entry.mime
                )?;
            }
            if used.insert(picture.media) {
                write!(rels, "<Relationship Id=\"rIdImage{}\" Type=\"{REL}/image\" Target=\"../media/{media_file}\"/>", picture.media + 1)?;
            }
            picture.write(markup, picture_id, layout)?;
        }
        if let Some(existing) = existing {
            let xml = existing.merge(objects, layout)?;
            let name = &existing.name;
            ensure!(
                self.replaced_parts
                    .insert(format!("xl/drawings/{name}"), xml)
                    .is_none(),
                "multiple worksheets share a chart drawing"
            );
            if !rels.is_empty() {
                let relationships =
                    crate::hyperlinks::insert_relationships(existing.relationships, &rels)?;
                self.replaced_parts
                    .insert(format!("xl/drawings/_rels/{name}.rels"), relationships);
            }
            return Ok(None);
        }
        let drawing_file = format!("rustToolsPicture{index}.xml");
        let markup = objects.into_values().collect::<String>();
        let markup = format!("<xdr:wsDr xmlns:xdr=\"{XDR}\">{markup}</xdr:wsDr>");
        Document::parse(&markup).context("validate picture drawing XML")?;
        write!(self.content_types, "<Override PartName=\"/xl/drawings/{drawing_file}\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>")?;
        self.xml_parts
            .insert(format!("xl/drawings/{drawing_file}"), markup);
        if !rels.is_empty() {
            let rels = crate::hyperlinks::insert_relationships(String::new(), &rels)?;
            self.xml_parts
                .insert(format!("xl/drawings/_rels/{drawing_file}.rels"), rels);
        }
        Ok(Some(format!("<Relationship Id=\"{DRAWING_ID}\" Type=\"{REL}/drawing\" Target=\"../drawings/{drawing_file}\"/>")))
    }
}

impl Picture {
    fn drawing_id(&self) -> Result<u32> {
        // Excel's XLSX SaveAs maps BIFF drawing object IDs into the 1025+
        // non-visual drawing ID range. Keeping this identity also makes
        // Excel preserve its locale-generated Shape.Name instead of assigning
        // a different default name when it opens the converted file.
        1024_u32
            .checked_add(u32::from(self.object_id))
            .context("picture drawing object id overflow")
    }

    fn write(&self, xml: &mut String, drawing_id: u32, layout: &Layout) -> Result<()> {
        let bounds = write_anchor(xml, self.anchor, layout, false, true)?;
        xml.push_str("<xdr:pic");
        if let Some(name) = &self.macro_name {
            write!(xml, r#" macro="{}""#, xml_attribute(name)?)?;
        }
        write!(
            xml,
            "><xdr:nvPicPr><xdr:cNvPr id=\"{drawing_id}\" name=\"{}\"",
            xml_attribute(&self.name)?
        )?;
        if let Some(description) = &self.description {
            write!(xml, " descr=\"{}\"", xml_attribute(description)?)?;
        }
        write!(
            xml,
            "/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"rIdImage{}\"",
            self.media + 1
        )?;
        xml.push_str(if self.grayscale {
            "><a:grayscl/></a:blip>"
        } else {
            "/>"
        });
        if self.crop != [0; 4] {
            let [top, bottom, left, right] = self.crop;
            write!(
                xml,
                "<a:srcRect l=\"{left}\" t=\"{top}\" r=\"{right}\" b=\"{bottom}\"/>"
            )?;
        }
        xml.push_str("<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>");
        write_transform(xml, shape_transform(bounds, 0)?, self.rotation, self.flips)?;
        xml.push_str("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>");
        if self.no_line {
            xml.push_str("<a:ln><a:noFill/></a:ln>");
        }
        write!(xml, "</xdr:spPr></xdr:pic><xdr:clientData fLocksWithSheet=\"{}\" fPrintsWithSheet=\"{}\"/></xdr:twoCellAnchor>",
            u8::from(self.locked), u8::from(self.printable))?;
        Ok(())
    }
}

fn shape_transform(bounds: [u64; 4], rotation: i32) -> Result<[i64; 4]> {
    let [x, y, width, height] = bounds;
    let (x, y, width, height) = (
        i64::try_from(x)?,
        i64::try_from(y)?,
        i64::try_from(width)?,
        i64::try_from(height)?,
    );
    let angle = rotation.rem_euclid(21_600_000);
    // OfficeArt and worksheet anchors retain the anchor rectangle. Near a
    // quarter turn the DrawingML transform uses swapped unrotated dimensions
    // around the same center.
    if (2_700_000..8_100_000).contains(&angle) || (13_500_000..18_900_000).contains(&angle) {
        let delta = (width - height) / 2;
        return Ok([x + delta, y - delta, height, width]);
    }
    Ok([x, y, width, height])
}

fn write_transform(
    xml: &mut String,
    [x, y, width, height]: [i64; 4],
    rotation: i32,
    flips: u32,
) -> Result<()> {
    xml.push_str("<a:xfrm");
    if rotation != 0 {
        write!(xml, " rot=\"{rotation}\"")?;
    }
    if flips & 0x40 != 0 {
        xml.push_str(" flipH=\"1\"");
    }
    if flips & 0x80 != 0 {
        xml.push_str(" flipV=\"1\"");
    }
    write!(
        xml,
        "><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm>"
    )?;
    Ok(())
}

fn write_anchor(
    xml: &mut String,
    anchor: [u16; 9],
    layout: &Layout,
    line: bool,
    snap_to_excel_pixels: bool,
) -> Result<[u64; 4]> {
    let [movement, mut c0, dx0, mut r0, dy0, mut c1, dx1, mut r1, dy1] = anchor;
    let movement = match movement {
        0 => "twoCell",
        2 => "oneCell",
        _ => "absolute",
    };
    let point = |col, dx, row, dy| {
        let partial_x =
            (u64::from(layout.picture_column_pixels(col)) * u64::from(dx) * 9525 + 512) / 1024;
        // One twip is 635 EMU.
        let partial_y =
            (u64::from(layout.picture_row_twips(row)) * u64::from(dy) * 635 + 128) / 256;
        (partial_x, partial_y)
    };
    let from = point(c0, dx0, r0, dy0);
    let to = point(c1, dx1, r1, dy1);
    let absolute = |col, row, (dx, dy)| {
        (
            layout.picture_col_offset(col) + dx,
            layout.picture_row_offset(row) + dy,
        )
    };
    let (mut x0, mut y0) = absolute(c0, r0, from);
    let (mut x1, mut y1) = absolute(c1, r1, to);
    let (mut from, mut to) = (from, to);
    if snap_to_excel_pixels {
        // BIFF stores fractional cell anchors; Excel 16.0 COM SaveAs writes
        // picture geometry on a 96-DPI pixel grid. Normalize absolute edges,
        // then map each coordinate back to its containing cell. This also
        // carries a rounded edge across a cell boundary when needed.
        let snap = |coordinate: u64| -> Result<u64> {
            Ok(coordinate
                .checked_add(9525 / 2)
                .context("OfficeArt drawing coordinate overflow")?
                / 9525
                * 9525)
        };
        let snapped = (snap(x0)?, snap(y0)?, snap(x1)?, snap(y1)?);
        let snapped_from = (
            locate_picture_column(layout, c0, snapped.0),
            locate_picture_row(layout, r0, snapped.1),
        );
        let snapped_to = (
            locate_picture_column(layout, c1, snapped.2),
            locate_picture_row(layout, r1, snapped.3),
        );
        if let (
            Some((from_col, from_x)),
            Some((from_row, from_y)),
            Some((to_col, to_x)),
            Some((to_row, to_y)),
        ) = (snapped_from.0, snapped_from.1, snapped_to.0, snapped_to.1)
        {
            if snapped.2 <= snapped.0 || snapped.3 <= snapped.1 {
                // Preserve subpixel source geometry for an object smaller than
                // one rendered pixel rather than collapsing its extent.
            } else {
                (x0, y0, x1, y1) = snapped;
                (c0, r0, from) = (from_col, from_row, (from_x, from_y));
                (c1, r1, to) = (to_col, to_row, (to_x, to_y));
            }
        }
    }
    ensure!(
        (x1 > x0 && y1 > y0) || (line && x1 >= x0 && y1 >= y0 && (x1 != x0 || y1 != y0)),
        "OfficeArt drawing object with no visible extent"
    );
    write!(xml, "<xdr:twoCellAnchor xmlns:xdr=\"{XDR}\" xmlns:a=\"{DRAWING}\" xmlns:r=\"{REL}\" editAs=\"{movement}\">")?;
    for (tag, col, row, (dx, dy)) in [("from", c0, r0, from), ("to", c1, r1, to)] {
        write!(xml, "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>{dx}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{dy}</xdr:rowOff></xdr:{tag}>")?;
    }
    Ok([x0, y0, x1 - x0, y1 - y0])
}

fn locate_picture_column(layout: &Layout, preferred: u16, coordinate: u64) -> Option<(u16, u64)> {
    let mut column = preferred;
    loop {
        let start = layout.picture_col_offset(column);
        let end = layout.picture_col_offset(column.checked_add(1)?);
        if start <= coordinate && coordinate < end {
            return Some((column, coordinate - start));
        }
        if coordinate == end {
            if column == 255 {
                return Some((column, end - start));
            }
            column += 1;
        } else if coordinate < start {
            column = column.checked_sub(1)?;
        } else if column < 255 {
            column += 1;
        } else {
            return None;
        }
    }
}

fn locate_picture_row(layout: &Layout, preferred: u16, coordinate: u64) -> Option<(u16, u64)> {
    let mut row = preferred;
    loop {
        let start = layout.picture_row_offset(row);
        let next_row = row.checked_add(1)?;
        let end = layout.picture_row_offset(next_row);
        if start <= coordinate && coordinate < end {
            return Some((row, coordinate - start));
        }
        if coordinate == end {
            if end > start {
                return Some((row, end - start));
            }
            row = next_row;
        } else if coordinate < start {
            row = row.checked_sub(1)?;
        } else if row < u16::MAX {
            row += 1;
        } else {
            return None;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::biff_names::Names;
    use rust_xlsxwriter::{Chart, ChartType, Workbook};
    use std::io::{Cursor, Read};

    fn synthetic_emf() -> Vec<u8> {
        let mut emf = vec![0; 88];
        emf[..4].copy_from_slice(&1_u32.to_le_bytes());
        emf[4..8].copy_from_slice(&88_u32.to_le_bytes());
        emf[40..44].copy_from_slice(&[0x20, b'E', b'M', b'F']);
        emf[44..48].copy_from_slice(&0x0001_0000_u32.to_le_bytes());
        emf[48..52].copy_from_slice(&88_u32.to_le_bytes());
        emf[52..56].copy_from_slice(&1_u32.to_le_bytes());
        emf
    }

    fn synthetic_wmf() -> Vec<u8> {
        let mut wmf = Vec::new();
        wmf.extend_from_slice(&1_u16.to_le_bytes());
        wmf.extend_from_slice(&9_u16.to_le_bytes());
        wmf.extend_from_slice(&0x0300_u16.to_le_bytes());
        wmf.extend_from_slice(&12_u32.to_le_bytes());
        wmf.extend_from_slice(&0_u16.to_le_bytes());
        wmf.extend_from_slice(&3_u32.to_le_bytes());
        wmf.extend_from_slice(&0_u16.to_le_bytes());
        wmf.extend_from_slice(&3_u32.to_le_bytes());
        wmf.extend_from_slice(&0_u16.to_le_bytes());
        wmf
    }

    fn placeable_wmf(wmf: &[u8]) -> Vec<u8> {
        let mut placeable = Vec::with_capacity(22 + wmf.len());
        placeable.extend_from_slice(&[0xd7, 0xcd, 0xc6, 0x9a]);
        placeable.extend_from_slice(&0_u16.to_le_bytes());
        for coordinate in [0_i16, 0, 160, 110] {
            placeable.extend_from_slice(&coordinate.to_le_bytes());
        }
        placeable.extend_from_slice(&96_u16.to_le_bytes());
        placeable.extend_from_slice(&0_u32.to_le_bytes());
        let checksum = placeable
            .chunks_exact(2)
            .take(10)
            .fold(0_u16, |checksum, word| {
                checksum ^ u16::from_le_bytes([word[0], word[1]])
            });
        placeable.extend_from_slice(&checksum.to_le_bytes());
        placeable.extend_from_slice(wmf);
        placeable
    }

    fn excel_placeable_wmf(wmf: &[u8]) -> Vec<u8> {
        let mut placeable = Vec::with_capacity(22 + wmf.len());
        placeable.extend_from_slice(&[0xd7, 0xcd, 0xc6, 0x9a]);
        placeable.extend_from_slice(&0_u16.to_le_bytes());
        for coordinate in [0_i16, 0, 0, 0] {
            placeable.extend_from_slice(&coordinate.to_le_bytes());
        }
        placeable.extend_from_slice(&96_u16.to_le_bytes());
        placeable.extend_from_slice(&0_u32.to_le_bytes());
        let checksum = placeable.chunks_exact(2).fold(0_u16, |checksum, word| {
            checksum ^ u16::from_le_bytes([word[0], word[1]])
        });
        placeable.extend_from_slice(&checksum.to_le_bytes());
        placeable.extend_from_slice(wmf);
        placeable
    }

    fn officeart_metafile(emf: &[u8]) -> Result<Vec<u8>> {
        use flate2::write::ZlibEncoder;
        use flate2::Compression;
        use std::io::Write;

        let mut encoder = ZlibEncoder::new(Vec::new(), Compression::default());
        encoder.write_all(emf)?;
        let compressed = encoder.finish()?;
        let mut header = vec![0; 34];
        header[..4].copy_from_slice(&u32::try_from(emf.len())?.to_le_bytes());
        header[28..32].copy_from_slice(&u32::try_from(compressed.len())?.to_le_bytes());
        header[32] = 0;
        header[33] = 0xfe;
        header.extend_from_slice(&compressed);
        Ok(header)
    }

    fn synthetic_officeart_media(
        record_instance: u16,
        media_type: u8,
        blip_kind: u16,
        blip_instance: u16,
        uid_length: usize,
        payload: &[u8],
    ) -> Result<Media> {
        let mut blip_payload = vec![0x5a; uid_length];
        blip_payload.extend_from_slice(payload);
        let blip = art(blip_kind, blip_instance << 4, &blip_payload);

        let mut bse_payload = vec![0; 36];
        bse_payload[0] = media_type;
        bse_payload[1] = media_type;
        bse_payload[20..24].copy_from_slice(&u32::try_from(blip.len())?.to_le_bytes());
        bse_payload.extend_from_slice(&blip);
        let bse = art(0xf007, (record_instance << 4) | 2, &bse_payload);
        let records = parse_records(&bse, 0, 0)?;
        let [record] = records.as_slice() else {
            bail!("expected one synthetic OfficeArt image store entry");
        };
        read_media(record)
    }

    #[test]
    fn officeart_emf_media_is_decompressed_and_preserved() -> Result<()> {
        let source = synthetic_emf();
        let encoded = officeart_metafile(&source)?;
        let media = synthetic_officeart_media(2, 2, 0xf01a, 0x3d4, 16, &encoded)?;
        assert_eq!(media.extension, "emf");
        assert_eq!(media.mime, "image/x-emf");
        assert_eq!(media.bytes, source);
        Ok(())
    }

    #[test]
    fn officeart_wmf_media_is_decompressed_and_preserved() -> Result<()> {
        let source = synthetic_wmf();
        let encoded = officeart_metafile(&source)?;
        let expected = excel_placeable_wmf(&source);
        for (instance, uid_length) in [(0x216, 16), (0x217, 32)] {
            let media = synthetic_officeart_media(3, 3, 0xf01b, instance, uid_length, &encoded)?;
            assert_eq!(media.extension, "wmf");
            assert_eq!(media.mime, "image/x-wmf");
            assert_eq!(media.bytes, expected);
        }
        check_wmf_header(&placeable_wmf(&source))?;
        Ok(())
    }

    #[test]
    fn placeable_wmf_is_not_wrapped_twice() -> Result<()> {
        let source = placeable_wmf(&synthetic_wmf());
        assert_eq!(ensure_placeable_wmf_header(&source)?, source);
        Ok(())
    }

    #[test]
    fn officeart_wmf_media_rejects_invalid_headers() -> Result<()> {
        let mut source = synthetic_wmf();
        source[6..10].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(check_wmf_header(&source).is_err());

        source = synthetic_wmf();
        let last_byte = source.len() - 1;
        source[last_byte] = 1;
        assert!(check_wmf_header(&source).is_err());
        Ok(())
    }

    #[test]
    fn officeart_tiff_media_is_preserved() -> Result<()> {
        let source = b"II*\0\x08\0\0\0\0\0";
        let media = synthetic_officeart_media(0x11, 0x11, 0xf029, 0x6e4, 17, source)?;
        assert_eq!(media.extension, "tiff");
        assert_eq!(media.mime, "image/tiff");
        assert_eq!(media.bytes, source);
        Ok(())
    }

    #[test]
    fn officeart_emf_media_rejects_bad_payload_lengths() -> Result<()> {
        let source = synthetic_emf();
        let mut encoded = officeart_metafile(&source)?;
        encoded[28..32].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(decode_officeart_metafile(&encoded).is_err());

        encoded = officeart_metafile(&source)?;
        encoded[0..4].copy_from_slice(&1_u32.to_le_bytes());
        assert!(decode_officeart_metafile(&encoded).is_err());
        Ok(())
    }

    fn art(kind: u16, flags: u16, body: &[u8]) -> Vec<u8> {
        [
            flags.to_le_bytes().as_slice(),
            kind.to_le_bytes().as_slice(),
            (body.len() as u32).to_le_bytes().as_slice(),
            body,
        ]
        .concat()
    }

    #[test]
    fn picture_anchor_rounds_to_excel_pixel_geometry() -> Result<()> {
        let mut layout = Layout::default();
        let mut notices = BTreeSet::new();
        layout.read(0x0055, &9_u16.to_le_bytes(), &mut notices, true)?;
        layout.read(0x0225, &[0, 0, 0x1d, 0x01], &mut notices, true)?;

        // BIFF8 stores picture anchors as cell fractions. Excel 16.0 exposes
        // and saves this source geometry on the 96-DPI pixel grid.
        let anchor = [0, 0, 341, 1, 243, 2, 114, 7, 0];
        let mut xml = String::new();
        let bounds = write_anchor(&mut xml, anchor, &layout, false, true)?;

        assert!(xml.contains("<xdr:from><xdr:col>0</xdr:col><xdr:colOff>228600</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>171450</xdr:rowOff></xdr:from>"));
        assert!(xml.contains("<xdr:to><xdr:col>2</xdr:col><xdr:colOff>76200</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"));
        assert_eq!(bounds, [228600, 352425, 1_219_200, 914_400]);

        let boundary_anchor = [0, 0, 1020, 1, 243, 1, 200, 2, 100];
        let mut boundary_xml = String::new();
        let boundary_bounds =
            write_anchor(&mut boundary_xml, boundary_anchor, &layout, false, true)?;
        assert!(boundary_xml.contains("<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>171450</xdr:rowOff></xdr:from>"));
        assert!(boundary_xml.contains("<xdr:to><xdr:col>1</xdr:col><xdr:colOff>133350</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>66675</xdr:rowOff></xdr:to>"));
        assert_eq!(boundary_bounds, [685800, 352425, 133350, 76200]);
        Ok(())
    }

    #[test]
    fn drawing_interleaves_native_charts_and_imported_shapes_by_source_order() -> Result<()> {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.write_number(0, 0, 1)?;
        let mut chart = Chart::new(ChartType::Column);
        chart.add_series().set_values(("Sheet1", 0, 0, 0, 0));
        chart.title().set_name("Source front chart");
        sheet.insert_chart(12, 1, &chart)?;
        chart.title().set_name("Source back chart");
        sheet.insert_chart(5, 1, &chart)?;
        let mut output = ZipArchive::new(Cursor::new(workbook.save_to_buffer()?))?;
        // Source order: chart at row 12, shape, chart at row 5. The
        // writer assigns part numbers by position, so chart1 is the latter.
        let existing = ExistingDrawing::read(
            &mut output,
            1,
            1,
            vec![
                ChartDrawingIdentity {
                    source_order: 17,
                    object_id: None,
                    object_name: None,
                    default_name: None,
                    anchor: [0, 0, 0, 0, 0, 1, 0, 1, 0],
                },
                ChartDrawingIdentity {
                    source_order: 4,
                    object_id: None,
                    object_name: None,
                    default_name: None,
                    anchor: [0, 0, 0, 0, 0, 1, 0, 1, 0],
                },
            ],
        )?;
        let mut chart_part = String::new();
        output
            .by_name("xl/charts/chart1.xml")?
            .read_to_string(&mut chart_part)?;
        assert!(chart_part.contains("Source back chart"));

        let drawing = |name: &str| -> DrawingObject {
            DrawingObject::Shape(PassiveShape {
                anchor: [0, 0, 0, 0, 0, 1, 0, 1, 0],
                geometry: "rect",
                name: name.to_owned(),
                description: None,
                fill: Some("FF0000".to_owned()),
                line: Some("000000".to_owned()),
                line_width: 9525,
                line_dash: None,
                line_ends: Default::default(),
                printable: true,
                locked: false,
                rotation: 0,
                flips: 0,
                metro: None,
                text_box: None,
            })
        };
        let mut layout = Layout::default();
        layout.pictures = Pictures(vec![
            (0, drawing("Before chart")),
            (10, drawing("Between charts")),
        ]);
        let media = Vec::new();
        let mut package = PicturePackage::default();
        assert!(package
            .add_sheet(1, &layout, &media, Some(existing))?
            .is_none());
        assert!(!package
            .replaced_parts
            .contains_key("xl/drawings/_rels/drawing1.xml.rels"));
        let xml = Document::parse(&package.replaced_parts["xl/drawings/drawing1.xml"])?;
        let sequence = xml
            .root_element()
            .children()
            .filter(|node| node.is_element())
            .map(|anchor| {
                if let Some(chart) = anchor
                    .descendants()
                    .find(|node| node.has_tag_name((CHART, "chart")))
                {
                    return chart.attribute((REL, "id")).unwrap();
                }
                anchor
                    .descendants()
                    .find(|node| node.has_tag_name((XDR, "cNvPr")))
                    .unwrap()
                    .attribute("name")
                    .unwrap()
            })
            .collect::<Vec<_>>();
        assert_eq!(sequence, ["Before chart", "rId2", "Between charts", "rId1"]);
        Ok(())
    }

    #[test]
    fn generated_chart_anchor_uses_biff_object_id_and_default_name() -> Result<()> {
        let anchor = r#"<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr></xdr:graphicFrame></xdr:twoCellAnchor>"#;
        let output = patch_chart_identity(
            anchor,
            3,
            Some("图表 3"),
            [0, 0, 0, 0, 0, 1, 0, 1, 0],
            &Layout::default(),
        )?;
        assert!(output.contains(r#"<xdr:cNvPr id="1027" name="图表 3"/>"#));
        assert!(output.contains("<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>"));
        Ok(())
    }

    #[test]
    fn passive_shape_uses_drawing_part_without_an_image_store() -> Result<()> {
        fn drawing(instance: u16, fill_flags: u8) -> Vec<u8> {
            let mut properties = Vec::new();
            let mut metadata = Vec::new();
            let mut count = 0;
            let mut property = |id: u16, value: u32| {
                properties.extend_from_slice(&id.to_le_bytes());
                properties.extend_from_slice(&value.to_le_bytes());
                count += 1;
            };
            property(0x0181, u32::from_le_bytes([0x12, 0x34, 0x56, fill_flags]));
            property(0x01c0, 0x0077_8899);
            if instance == 1 {
                // The flags seen in Excel's legacy OfficeArt representation.
                for (id, value) in [
                    (0xbf, 0x80008),
                    (0x180, 0),
                    (0x182, 0x10000),
                    (0x1bf, 0x100010),
                    (0x1c1, 0x10000),
                    (0x1ff, 0x80008),
                ] {
                    property(id, value);
                }
            } else {
                property(0x01cb, 12700);
            }
            for (key, value) in [(0xc380, "边框\"A&"), (0xc381, "说明\n第二行")] {
                let text = value
                    .encode_utf16()
                    .chain([0])
                    .flat_map(u16::to_le_bytes)
                    .collect::<Vec<_>>();
                property(key, text.len() as u32);
                metadata.extend(text);
            }
            properties.extend(metadata);
            let anchor = [2u16, 0, 512, 1, 0, 2, 0, 4, 128]
                .into_iter()
                .flat_map(u16::to_le_bytes)
                .collect::<Vec<_>>();
            let shape = art(
                0xf004,
                15,
                &[
                    art(0xf00a, (instance << 4) | 2, &[1, 4, 0, 0, 0, 10, 0, 0]),
                    art(0xf00b, (count << 4) | 3, &properties),
                    art(0xf010, 0, &anchor),
                    art(0xf011, 0, &[]),
                ]
                .concat(),
            );
            art(0xf002, 15, &art(0xf003, 15, &shape))
        }
        for (object_type, instance, geometry) in [(2, 1, "rect"), (3, 3, "ellipse")] {
            let mut obj = [0; 26];
            obj[..6].copy_from_slice(&[0x15, 0, 0x12, 0, object_type, 0]);
            obj[8] = 0x10;
            crate::vba::check_sheet_object(&obj)?;
            let bytes = drawing(instance, 0);
            let records = [(0x00ec, bytes.as_slice()), (0x005d, obj.as_slice())];
            let mut layout = Layout::default();
            layout.pictures = Pictures::read(
                &records,
                &Names::default(),
                0,
                &StyleRecords::default(),
                |_| bail!("unexpected linked drawing"),
            )?;
            assert!(layout.pictures.has_shapes());
            assert!(!layout.pictures.has_images());
            let media = Vec::new();
            let mut package = PicturePackage::default();
            assert!(package.add_sheet(1, &layout, &media, None)?.is_some());
            assert!(package.media_parts.is_empty());
            assert_eq!(package.xml_parts.len(), 1);
            let raw = &package.xml_parts["xl/drawings/rustToolsPicture1.xml"];
            let xml = Document::parse(raw)?;
            assert_eq!(
                xml.root_element()
                    .first_element_child()
                    .unwrap()
                    .attribute("editAs"),
                Some("oneCell")
            );
            assert!(raw.contains(&format!("prst=\"{geometry}\"")));
            let properties = xml
                .descendants()
                .find(|node| node.has_tag_name((XDR, "cNvPr")))
                .context("missing shape metadata")?;
            assert_eq!(properties.attribute("name"), Some("边框\"A&"));
            assert_eq!(properties.attribute("descr"), Some("说明\n第二行"));
            let width = if instance == 1 { 9525 } else { 12700 };
            assert!(raw.contains(&format!("w=\"{width}\"")));
            for attribute in ["val=\"123456\"", "val=\"998877\"", "fPrintsWithSheet=\"1\""] {
                assert!(raw.contains(attribute));
            }
            let invalid = drawing(instance, 8);
            let records = [(0x00ec, invalid.as_slice()), (0x005d, obj.as_slice())];
            assert!(Pictures::read(
                &records,
                &Names::default(),
                0,
                &StyleRecords::default(),
                |_| bail!("unexpected linked drawing")
            )
            .is_err());
        }
        Ok(())
    }

    #[test]
    fn straight_lines_keep_anchors_and_arrowhead_styles() -> Result<()> {
        let input = |end_col: u16, end_row: u16, arrowhead: u32, flags: u16| {
            let props = [
                (0x01c0u16, 0x0056_3412u32),
                (0x01cb, 12_700),
                (0x01ce, 3),
                (0x01d0, 4),
                (0x01d1, arrowhead),
                (0x01d4, 2),
                (0x01d5, 0),
            ]
            .into_iter()
            .flat_map(|(id, value)| id.to_le_bytes().into_iter().chain(value.to_le_bytes()))
            .collect::<Vec<_>>();
            let anchor = [0u16, 0, 0, 0, 0, end_col, 0, end_row, 0]
                .into_iter()
                .flat_map(u16::to_le_bytes)
                .collect::<Vec<_>>();
            let info = [1u32, 0x0a00 | u32::from(flags)]
                .into_iter()
                .flat_map(u32::to_le_bytes)
                .collect::<Vec<_>>();
            let shape = art(
                0xf004,
                15,
                &[
                    art(0xf00a, (20 << 4) | 2, &info),
                    art(0xf00b, (7 << 4) | 3, &props),
                    art(0xf010, 0, &anchor),
                    art(0xf011, 0, &[]),
                ]
                .concat(),
            );
            art(0xf002, 15, &art(0xf003, 15, &shape))
        };
        let mut obj = [0; 26];
        obj[..10].copy_from_slice(&[0x15, 0, 0x12, 0, 1, 0, 1, 0, 0x10, 0]);
        let read = |drawing: &[u8]| {
            Pictures::read(
                &[(0x00ec, drawing), (0x005d, &obj)],
                &Names::default(),
                0,
                &StyleRecords::default(),
                |_| bail!("unexpected line text link"),
            )
        };
        for (col, row) in [(3, 0), (0, 2), (3, 2)] {
            let drawings = read(&input(col, row, 1, 0x40))?;
            let [(_, DrawingObject::Shape(shape))] = drawings.0.as_slice() else {
                bail!("expected a straight line");
            };
            let mut raw = String::new();
            shape.write(&mut raw, 1, &Layout::default())?;
            for marker in [
                r#"prst="line""#,
                r#"flipH="1""#,
                r#"w="12700""#,
                r#"<a:srgbClr val="123456"/>"#,
                r#"<a:prstDash val="sysDashDot"/>"#,
                r#"<a:headEnd type="oval" w="med" len="med"/>"#,
                r#"<a:tailEnd type="triangle" w="lg" len="sm"/>"#,
            ] {
                assert!(raw.contains(marker), "missing {marker}");
            }
            let doc = Document::parse(&raw)?;
            let ext = doc
                .descendants()
                .find(|node| node.has_tag_name((DRAWING, "ext")))
                .unwrap();
            assert_eq!(ext.attribute("cx") == Some("0"), col == 0);
            assert_eq!(ext.attribute("cy") == Some("0"), row == 0);
        }
        assert!(read(&input(2, 1, 6, 0)).is_err());
        assert!(read(&input(2, 1, 1, 0x100)).is_err());
        let zero = read(&input(0, 0, 1, 0))?;
        let [(_, DrawingObject::Shape(zero))] = zero.0.as_slice() else {
            bail!("expected a zero extent line before geometry validation");
        };
        assert!(zero
            .write(&mut String::new(), 1, &Layout::default())
            .is_err());
        Ok(())
    }

    #[test]
    fn legacy_textbox_keeps_text_and_its_explicit_style() -> Result<()> {
        let shape = art(
            0xf004,
            15,
            &[
                art(0xf00a, (202 << 4) | 2, &[1, 4, 0, 0, 0, 10, 0, 0]),
                art(
                    0xf00b,
                    (4 << 4) | 3,
                    &[
                        0x81, 0, 0x10, 0x27, 0, 0, // 10,000 EMU left inset.
                        0xbf, 0, 8, 0, 8, 0, // Fit shape to text.
                        0x81, 1, 0x12, 0x34, 0x56, 0, 0xc0, 1, 0x99, 0x88, 0x77, 0,
                    ],
                ),
                art(
                    0xf010,
                    0,
                    &[0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 2, 0, 0, 0],
                ),
                art(0xf011, 0, &[]),
                art(0xf00d, 0, &[]),
            ]
            .concat(),
        );
        let drawing = art(0xf002, 15, &art(0xf003, 15, &shape));
        let mut object = [0; 26];
        object[..10].copy_from_slice(&[0x15, 0, 0x12, 0, 6, 0, 1, 0, 0x10, 0]);
        let text = "正文 &🙂\r\n第二行";
        let length = u16::try_from(text.encode_utf16().count())?;
        let mut txo = [0; 18];
        txo[..2].copy_from_slice(&0x0224u16.to_le_bytes());
        txo[10..12].copy_from_slice(&length.to_le_bytes());
        txo[12] = 16;
        let mut text_data = vec![1];
        text_data.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
        let mut runs = [0; 16];
        runs[8..10].copy_from_slice(&length.to_le_bytes());
        let raw_font = b"\xf0\0\x02\0\x02\0\xbc\x02\0\0\x01\x02\0\0\x05\0Arial";
        let second_font = b"\xdc\0\0\0\x04\0\x90\x01\0\0\0\x02\0\0\x06\0Tahoma";
        let mut styles = StyleRecords::default();
        styles.read(0x0031, raw_font, &mut BTreeSet::new())?;
        styles.read(0x0031, second_font, &mut BTreeSet::new())?;
        let read_drawing = |drawing: &[u8], txo: &[u8], runs: &[u8]| {
            let (drawing_start, text_marker) = drawing.split_at(drawing.len() - 8);
            Pictures::read(
                &[
                    (0x00ec, drawing_start),
                    (0x005d, &object),
                    (0x00ec, text_marker),
                    (0x01b6, txo),
                    (0x003c, &text_data),
                    (0x003c, runs),
                ],
                &Names::default(),
                0,
                &styles,
                |index| {
                    ensure!(index == 5, "test sheet reference is external or invalid");
                    Ok("Data & Sales".to_owned())
                },
            )
        };
        let read = |txo: &[u8], runs: &[u8]| read_drawing(&drawing, txo, runs);
        let mut layout = Layout::default();
        layout.pictures = read(&txo[..], &runs[..])?;
        let mut package = PicturePackage::default();
        let media = Vec::new();
        assert!(package.add_sheet(1, &layout, &media, None)?.is_some());
        let raw = &package.xml_parts["xl/drawings/rustToolsPicture1.xml"];
        let xml = Document::parse(raw)?;
        let find = |local| {
            xml.descendants()
                .find(|node| node.tag_name().name() == local)
                .unwrap()
        };
        assert_eq!(find("cNvSpPr").attribute("txBox"), Some("1"));
        assert_eq!(find("sp").attribute("fLocksText"), Some("1"));
        assert_eq!(find("bodyPr").attribute("anchor"), Some("ctr"));
        assert_eq!(find("bodyPr").attribute("lIns"), Some("10000"));
        assert_eq!(find("pPr").attribute("algn"), Some("ctr"));
        assert_eq!(find("latin").attribute("typeface"), Some("Arial"));
        assert_eq!(find("rPr").attribute("sz"), Some("1200"));
        assert_eq!(find("rPr").attribute("b"), Some("1"));
        assert_eq!(find("rPr").attribute("i"), Some("1"));
        assert_eq!(find("rPr").attribute("u"), Some("sng"));
        assert!(raw.contains("val=\"FF0000\""));
        assert!(raw.contains("<a:spAutoFit/>"));
        assert_eq!(
            xml.descendants()
                .filter(|node| node.tag_name().name() == "t")
                .filter_map(|node| node.text())
                .collect::<Vec<_>>(),
            ["正文 &🙂", "第二行"]
        );
        assert_eq!(find("bodyPr").attribute("vert"), Some("horz"));
        for (flag, orientation) in [(1, "wordArtVert"), (2, "vert270"), (3, "vert")] {
            let mut rotated = txo;
            rotated[2] = flag;
            let pictures = read(&rotated, &runs)?;
            let [(_, DrawingObject::Shape(shape))] = pictures.0.as_slice() else {
                bail!("expected one converted textbox");
            };
            let mut xml = String::new();
            shape.write(&mut xml, 1, &layout)?;
            assert!(xml.contains(&format!("vert=\"{orientation}\"")));
        }
        let mut rotated = txo;
        rotated[2] = 4;
        assert!(read(&rotated, &runs).is_err());
        let mut unpainted = drawing.clone();
        for (before, after) in [
            ([0x81, 1, 0x12, 0x34, 0x56, 0], [0xbf, 1, 0, 0, 0x10, 0]),
            ([0xc0, 1, 0x99, 0x88, 0x77, 0], [0xff, 1, 0, 0, 8, 0]),
        ] {
            let at = unpainted
                .windows(6)
                .position(|record| record == before)
                .context("missing test drawing property")?;
            unpainted[at..at + 6].copy_from_slice(&after);
        }
        let pictures = read_drawing(&unpainted, &txo, &runs)?;
        let [(_, DrawingObject::Shape(shape))] = pictures.0.as_slice() else {
            bail!("expected one transparent textbox");
        };
        let mut xml = String::new();
        shape.write(&mut xml, 1, &layout)?;
        assert!(xml.contains("<a:noFill/><a:ln><a:noFill/></a:ln></xdr:spPr>"));
        let mut transformed = drawing.clone();
        let rotation = transformed
            .windows(6)
            .position(|property| property == [0xbf, 0, 8, 0, 8, 0])
            .context("missing test rotation property slot")?;
        transformed[rotation..rotation + 2].copy_from_slice(&4u16.to_le_bytes());
        transformed[rotation + 2..rotation + 6].copy_from_slice(&(90i32 << 16).to_le_bytes());
        let info = transformed
            .windows(8)
            .position(|body| body == [1, 4, 0, 0, 0, 10, 0, 0])
            .context("missing test shape transform flags")?;
        transformed[info + 4] = 0xc0;
        let mut oriented = txo;
        oriented[2] = 2;
        let pictures = read_drawing(&transformed, &oriented, &runs)?;
        let [(_, DrawingObject::Shape(shape))] = pictures.0.as_slice() else {
            bail!("expected one rotated textbox");
        };
        let mut xml = String::new();
        shape.write(&mut xml, 1, &layout)?;
        let original_bounds =
            write_anchor(&mut String::new(), shape.anchor, &layout, false, false)?;
        let [_, _, width, height] = original_bounds;
        assert_ne!(width, height);
        assert!(xml.contains(r#"<a:xfrm rot="5400000" flipH="1" flipV="1">"#));
        assert!(xml.contains(&format!(r#"<a:ext cx="{height}" cy="{width}"/>"#)));
        assert!(xml.contains(r#"vert="vert270""#));
        assert!(xml.contains("<xdr:to><xdr:col>1</xdr:col>"));
        assert_eq!(
            shape_transform([12, 4, 30, 10], -5_400_000)?,
            [22, -6, 10, 30]
        );
        assert_eq!(
            shape_transform([12, 4, 30, 10], 2_699_999)?,
            [12, 4, 30, 10]
        );
        assert_eq!(
            shape_transform([12, 4, 30, 10], 2_700_000)?,
            [22, -6, 10, 30]
        );
        assert_eq!(
            shape_transform([12, 4, 30, 10], 8_100_000)?,
            [12, 4, 30, 10]
        );
        transformed[rotation + 2..rotation + 6].copy_from_slice(&(361i32 << 16).to_le_bytes());
        assert!(read_drawing(&transformed, &oriented, &runs).is_err());
        let link_header = |tokens: &[u8]| {
            let mut linked = txo.to_vec();
            let size = u16::try_from(tokens.len()).unwrap();
            let padded = (6 + size).next_multiple_of(2);
            linked[16..18].copy_from_slice(&padded.to_le_bytes());
            linked.extend(size.to_le_bytes());
            linked.extend([0; 4]);
            linked.extend(tokens);
            linked.resize(18 + usize::from(padded), 0);
            linked
        };
        for (tokens, target) in [
            (&[0x24, 9, 0, 26, 0][..], "$AA$10"),
            (&[0x5a, 5, 0, 99, 0, 26, 0][..], "'Data & Sales'!$AA$100"),
            (
                &[0x3b, 5, 0, 99, 0, 103, 0, 26, 0, 27, 0][..],
                "'Data & Sales'!$AA$100:$AB$104",
            ),
        ] {
            let drawing = read(&link_header(tokens), &runs)?;
            let [(_, DrawingObject::Shape(shape))] = drawing.0.as_slice() else {
                bail!("expected one linked textbox");
            };
            let mut xml = String::new();
            shape.write(&mut xml, 1, &layout)?;
            let tree = Document::parse(&xml)?;
            let sp = tree
                .descendants()
                .find(|node| node.has_tag_name((XDR, "sp")))
                .unwrap();
            assert_eq!(sp.attribute("textlink"), Some(target));
            assert!(xml.contains("正文 &amp;🙂"));
        }
        for unsupported in [
            &[0x3a, 6, 0, 99, 0, 26, 0][..],     // External or missing sheet.
            &[0x24, 0, 0, 0, 0x40][..],          // Relative column.
            &[0x25, 2, 0, 0, 0, 0, 0, 0, 0][..], // Reversed area.
            &[0x23, 1, 0, 0, 0][..],             // Defined name.
        ] {
            assert!(read(&link_header(unsupported), &runs).is_err());
        }
        let mut linked = link_header(&[0x24, 9, 0, 26, 0]);
        linked.pop();
        assert!(read(&linked, &runs).is_err());
        let mut rich_txo = txo;
        rich_txo[12] = 24;
        let mut rich = [0; 24];
        let split = u16::try_from("正文 &🙂\r".encode_utf16().count())?;
        rich[8..10].copy_from_slice(&split.to_le_bytes());
        rich[10] = 1;
        rich[16..18].copy_from_slice(&length.to_le_bytes());
        let mut rich_layout = Layout::default();
        rich_layout.pictures = read(&rich_txo, &rich)?;
        let mut rich_package = PicturePackage::default();
        assert!(rich_package
            .add_sheet(1, &rich_layout, &media, None)?
            .is_some());
        let raw = &rich_package.xml_parts["xl/drawings/rustToolsPicture1.xml"];
        let doc = Document::parse(raw)?;
        assert_eq!(
            doc.descendants()
                .filter(|node| node.tag_name().name() == "br")
                .count(),
            1
        );
        let run_text_and_face = doc
            .descendants()
            .filter(|node| node.tag_name().name() == "r")
            .map(|run| {
                let text = run
                    .children()
                    .find(|node| node.tag_name().name() == "t")
                    .and_then(|node| node.text());
                let face = run
                    .descendants()
                    .find(|node| node.tag_name().name() == "latin")
                    .and_then(|node| node.attribute("typeface"));
                (text, face)
            })
            .collect::<Vec<_>>();
        assert_eq!(
            run_text_and_face,
            [
                (Some("正文 &🙂"), Some("Arial")),
                (Some("第二行"), Some("Tahoma"))
            ]
        );
        rich[10] = 2; // Missing font.
        assert!(read(&rich_txo, &rich).is_err());
        rich[10] = 1;
        rich[8..10].copy_from_slice(&(split - 2).to_le_bytes()); // Inside the emoji surrogate pair.
        assert!(read(&rich_txo, &rich).is_err());
        Ok(())
    }

    #[test]
    fn embedded_image_keeps_crop_offsets_and_sheet_flags() -> Result<()> {
        let drawing = |crop: [i32; 4], display: Option<u32>| {
            let mut props = vec![4, 0x41, 1, 0, 0, 0]; // Embedded media index 1.
            for (id, offset) in (0x0100u16..=0x0103).zip(crop) {
                props.extend(id.to_le_bytes());
                props.extend(offset.to_le_bytes());
            }
            if let Some(display) = display {
                props.extend(0x013fu16.to_le_bytes());
                props.extend(display.to_le_bytes());
            }
            let shape = art(
                0xf004,
                15,
                &[
                    art(0xf00a, (75 << 4) | 2, &[1, 4, 0, 0, 0, 10, 0, 0]),
                    art(
                        0xf00b,
                        ((5 + u16::from(display.is_some())) << 4) | 3,
                        &props,
                    ),
                    art(
                        0xf010,
                        0,
                        &[0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0],
                    ),
                    art(0xf011, 0, &[]),
                ]
                .concat(),
            );
            art(0xf002, 15, &art(0xf003, 15, &shape))
        };
        let read = |bytes: &[u8], flags: u8| {
            let mut obj = vec![0; 22];
            obj[..9].copy_from_slice(&[0x15, 0, 0x12, 0, 8, 0, 1, 0, flags]);
            obj.extend_from_slice(&[
                7, 0, 2, 0, 0, 0, // FtCf: embedded picture.
                8, 0, 2, 0, 0, 0, // FtPioGrbit: default picture flags.
                0, 0, 0, 0, // Reserved trailer.
            ]);
            Pictures::read(
                &[(0x00ec, bytes), (0x005d, &obj)],
                &Names::default(),
                0,
                &StyleRecords::default(),
                |_| bail!("unexpected picture text link"),
            )
        };
        for (crop, flags, display, grayscale, omitted_flags) in [
            ([8192, -16384, 16384, 32768], 1, Some(0x0004_0004), true, 0),
            ([0; 4], 0x10, None, false, 0),
            ([0; 4], 0x10, Some(0x0004_0000), false, 0),
            ([0; 4], 0x10, Some(0x0000_0006), false, 0),
            ([0; 4], 0x10, Some(0x0002_0002), false, 2),
            ([0; 4], 0x10, Some(0x0006_0006), false, 6),
        ] {
            let images = read(&drawing(crop, display), flags)?;
            let [(_, DrawingObject::Picture(pic))] = images.0.as_slice() else {
                bail!("expected an embedded picture");
            };
            assert_eq!(pic.media, 0);
            assert_eq!(pic.omitted_display_flags, omitted_flags);
            let mut raw = String::new();
            pic.write(&mut raw, 1, &Layout::default())?;
            let parsed = Document::parse(&raw)?;
            let blip = parsed
                .descendants()
                .find(|node| node.has_tag_name((DRAWING, "blip")))
                .context("missing picture image reference")?;
            assert_eq!(
                blip.children()
                    .any(|node| node.has_tag_name((DRAWING, "grayscl"))),
                grayscale
            );
            let client = parsed
                .descendants()
                .find(|node| node.has_tag_name((XDR, "clientData")))
                .unwrap();
            assert_eq!(
                client.attribute("fLocksWithSheet"),
                Some(if flags & 1 != 0 { "1" } else { "0" })
            );
            assert_eq!(
                client.attribute("fPrintsWithSheet"),
                Some(if flags & 0x10 != 0 { "1" } else { "0" })
            );
            let src = parsed
                .descendants()
                .find(|node| node.has_tag_name((DRAWING, "srcRect")));
            if crop == [0; 4] {
                assert!(src.is_none());
            } else {
                let src = src.context("missing picture crop")?;
                for (key, expected) in [
                    ("l", "25000"),
                    ("t", "12500"),
                    ("r", "50000"),
                    ("b", "-25000"),
                ] {
                    assert_eq!(src.attribute(key), Some(expected));
                }
            }
        }
        assert!(read(&drawing([32768, 32768, 0, 0], None), 0).is_err());
        assert!(read(&drawing([0, 65536, -16384, 0], None), 0).is_err());
        assert!(read(&drawing([-65537, 0, 0, 0], None), 0).is_err());

        let valid = drawing([0; 4], None);
        let bad_crop = drawing([32768, 32768, 0, 0], None);
        let mut bad_media = valid.clone();
        let media_index = bad_media
            .windows(6)
            .position(|part| part == [4, 0x41, 1, 0, 0, 0])
            .unwrap();
        bad_media[media_index + 2] = 2;
        let mut obj = vec![0; 22];
        obj[..8].copy_from_slice(&[0x15, 0, 0x12, 0, 8, 0, 1, 0]);
        obj.extend_from_slice(&[
            7, 0, 2, 0, 0, 0, // FtCf: embedded picture.
            8, 0, 2, 0, 0, 0, // FtPioGrbit: default picture flags.
            0, 0, 0, 0, // Reserved trailer.
        ]);
        let records = [
            (0x00ec, valid.as_slice()),
            (0x005d, obj.as_slice()),
            (0x00ec, bad_crop.as_slice()),
            (0x005d, obj.as_slice()),
            (0x00ec, bad_media.as_slice()),
            (0x005d, obj.as_slice()),
        ];
        let mut skipped = Vec::new();
        let mut pictures = Pictures::read_with_report(
            &records,
            &Names::default(),
            0,
            &StyleRecords::default(),
            |_| bail!("unexpected picture text link"),
            Some(&mut |ordinal, error| skipped.push((ordinal, error.to_string()))),
        )?;
        assert_eq!(skipped.len(), 1);
        assert_eq!(skipped[0].0, 2);
        assert!(skipped[0].1.contains("crop removes"));
        assert_eq!(pictures.0.len(), 2);
        let media = vec![
            Ok(Media {
                bytes: Vec::new(),
                extension: "png",
                mime: "image/png",
            }),
            Err(anyhow::anyhow!("fixture image decoding error")),
        ];
        let mut missing_media = Vec::new();
        pictures
            .retain_available_media(&media, |record, error| missing_media.push((record, error)));
        assert_eq!(
            missing_media,
            [(5, "fixture image decoding error".to_owned())]
        );
        assert_eq!(pictures.0.len(), 1);
        assert_eq!(pictures.0[0].0, 1);
        Ok(())
    }

    #[test]
    fn picture_binding_uses_only_local_workbook_vba_name() -> Result<()> {
        let shape = art(
            0xf004,
            15,
            &[
                art(0xf00a, (75 << 4) | 2, &[1, 4, 0, 0, 0, 10, 0, 0]),
                art(
                    0xf00b,
                    (4 << 4) | 3,
                    &[
                        4, 0x41, 1, 0, 0, 0, 0x7f, 0, 0, 0, 0xfb, 1, 0xff, 1, 0, 0, 8, 0, 0x3f, 3,
                        0x10, 0, 0x18, 0,
                    ],
                ),
                art(
                    0xf010,
                    0,
                    &[0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0],
                ),
                art(0xf011, 0, &[]),
            ]
            .concat(),
        );
        let drawing = art(0xf002, 15, &art(0xf003, 15, &shape));
        let mut obj = vec![0; 22];
        obj[..6].copy_from_slice(&[0x15, 0, 0x12, 0, 8, 0]);
        obj[6..8].copy_from_slice(&2_u16.to_le_bytes());
        // BIFF8 picture objects carry FtCf and FtPioGrbit before an optional
        // FtMacro record and the required reserved trailer.
        obj.extend_from_slice(&[7, 0, 2, 0, 0, 0, 8, 0, 2, 0, 0, 0]);
        obj.extend_from_slice(&[
            4, 0, 12, 0, 5, 0, 0, 0, 0, 0, 0x23, 1, 0, 0, 0, 0, 0, 0, 0, 0,
        ]);
        crate::vba::check_sheet_object(&obj)?;
        let mut defined_name = vec![0; 15];
        defined_name[0] = 0x0c;
        defined_name[3] = 3;
        defined_name.extend_from_slice(b"Run");
        let names = Names::read(
            &[&defined_name],
            &["Data"],
            &[],
            &[],
            Some(&Default::default()),
        )?;
        let records = [(0x00ec, drawing.as_slice()), (0x005d, obj.as_slice())];
        let pictures = Pictures::read(&records, &names, 0, &StyleRecords::default(), |_| {
            bail!("unexpected linked drawing")
        })?;
        let [(_, DrawingObject::Picture(picture))] = pictures.0.as_slice() else {
            bail!("expected one imported picture");
        };
        assert_eq!(picture.object_id, 2);
        assert_eq!(picture.drawing_id()?, 1026);
        let mut xml = String::new();
        picture.write(&mut xml, picture.drawing_id()?, &Layout::default())?;
        assert!(xml.contains(r#"<xdr:cNvPr id="1026""#));
        assert!(xml.contains("<a:ln><a:noFill/></a:ln>"));
        assert!(!xml.contains(r#"flipH="1""#));
        let doc = Document::parse(&xml)?;
        assert_eq!(
            doc.descendants()
                .find(|node| node.has_tag_name((XDR, "pic")))
                .and_then(|node| node.attribute("macro")),
            Some("Run")
        );
        assert!(Pictures::read(
            &records,
            &Names::default(),
            0,
            &StyleRecords::default(),
            |_| bail!("unexpected linked drawing")
        )
        .is_err());
        let mut invalid = obj.clone();
        invalid[44] = 0x39; // PtgNameX selects an external target.
        let records = [(0x00ec, drawing.as_slice()), (0x005d, invalid.as_slice())];
        assert!(
            Pictures::read(&records, &names, 0, &StyleRecords::default(), |_| bail!(
                "unexpected linked drawing"
            ))
            .is_err()
        );
        Ok(())
    }
}

fn xml_attribute(text: &str) -> Result<String> {
    Ok(escape_text(text)?
        .replace('"', "&quot;")
        .replace('\t', "&#9;")
        .replace('\n', "&#10;"))
}

pub fn insert_sheet_drawing(xml: &mut String) -> Result<()> {
    let parsed = Document::parse(xml)?;
    let root = parsed.root_element();
    ensure!(
        !root
            .children()
            .any(|node| node.has_tag_name((SHEET_NS, "drawing"))),
        "cannot replace existing worksheet drawing"
    );
    let following = [
        "legacyDrawing",
        "legacyDrawingHF",
        "picture",
        "oleObjects",
        "controls",
        "webPublishItems",
        "tableParts",
        "extLst",
    ];
    let offset = if let Some(node) = root.children().find(|node| {
        node.tag_name().namespace() == Some(SHEET_NS) && following.contains(&node.tag_name().name())
    }) {
        node.range().start
    } else {
        xml.rfind("</worksheet>")
            .context("missing closing worksheet tag")?
    };
    xml.insert_str(
        offset,
        &format!("<drawing xmlns:r=\"{REL}\" r:id=\"{DRAWING_ID}\"/>"),
    );
    Document::parse(xml).context("validate inserted worksheet drawing")?;
    Ok(())
}
