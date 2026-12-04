//! NOTE/Obj/OfficeArt/TxO/FONT import from original BIFF8 bytes.
//! Public format frames and reports92--94 define the measured source domain.
use crate::{
    biff_records::{
        list_worksheet_root_records, read_workbook_stream, BiffWorkbook, WorkbookStyles,
    },
    xls_picture_source::{self as art, Gap, Node},
};
use anyhow::{ensure, Context, Result};
use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
};

#[derive(Debug)]
pub(crate) struct Run {
    pub start: usize,
    pub end: usize,
    pub font: u16,
}

#[derive(Debug)]
pub(crate) struct Comment {
    pub sheet: String,
    pub offset: usize,
    pub row: u16,
    pub column: u16,
    pub author: String,
    pub units: Vec<u16>,
    pub runs: Vec<Run>,
    pub name: String,
    pub visible: bool,
    pub auto_size: bool,
    pub shadow: bool,
    pub horizontal: &'static str,
    pub vertical: &'static str,
    pub anchor: [u16; 9],
    pub officeart_order: usize,
    pub separate_note_object: bool,
    pub fill: [u8; 3],
}

pub(crate) struct Comments {
    pub stream: Vec<u8>,
    pub comments: Vec<Comment>,
    pub styles: Option<WorkbookStyles>,
    pub gaps: Vec<Gap>,
    pub source_count: usize,
    pub source_sheets: BTreeSet<String>,
}

fn word(raw: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([raw[at], raw[at + 1]])
}

fn dword(raw: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(raw[at..at + 4].try_into().unwrap())
}

fn unicode(raw: &[u8], wide: u8) -> Result<Vec<u16>> {
    ensure!(
        wide <= 1 && (wide == 0 || raw.len().is_multiple_of(2)),
        "comment Unicode extent/encoding"
    );
    Ok(if wide == 0 {
        raw.iter().map(|&v| u16::from(v)).collect()
    } else {
        raw.chunks_exact(2).map(|b| word(b, 0)).collect()
    })
}

fn comment_object(obj: &[u8]) -> Result<bool> {
    ensure!(word(obj, 4) == 25, "Obj is not a note");
    match obj.len() {
        26 if obj[22..] == [0; 4] => {
            ensure!(word(obj, 8) == 0x6011, "comment Cmo flags UNKNOWN");
            Ok(false)
        }
        52 if obj[22..26] == [0x0d, 0, 0x16, 0] && obj[48..] == [0; 4] => {
            ensure!(word(obj, 8) == 0x4011, "comment Cmo flags UNKNOWN");
            ensure!(word(obj, 42) == 0, "shared note object UNKNOWN");
            Ok(true)
        }
        _ => anyhow::bail!("comment Obj subrecord profile UNKNOWN"),
    }
}

fn note_shape_style(properties: &[art::Property<'_>]) -> Result<(bool, bool, bool, [u8; 3])> {
    ensure!(
        properties.iter().all(|p| !p.bid && p.complex.is_none()),
        "note writing properties require a simple FOPT"
    );
    let values: BTreeMap<_, _> = properties.iter().map(|p| (p.id, p.value)).collect();
    let get = |id| values.get(&id).copied();
    ensure!(
        values.len() == properties.len()
            && get(0x80).is_some()
            && get(0x8b) == Some(2)
            && get(0x158) == Some(0)
            && get(0x1bf) == Some(0x100010)
            && get(0x201) == Some(0),
        "note common shape properties UNKNOWN"
    );
    let auto_size = match get(0xbf) {
        Some(0xa0008) => false,
        Some(0xa000a) => true,
        _ => anyhow::bail!("note auto-size property UNKNOWN"),
    };
    let shadow = match get(0x23f) {
        Some(0x30001) => false,
        Some(0x30003) => true,
        _ => anyhow::bail!("note shadow property UNKNOWN"),
    };
    let visible = match get(0x3bf) {
        Some(0x20000) => true,
        Some(0x20002) => false,
        _ => anyhow::bail!("note visibility property UNKNOWN"),
    };
    let color = get(0x181).context("note fill color missing")?;
    ensure!(
        get(0x183) == Some(color),
        "differing note fill colors UNKNOWN"
    );
    let fill = if values.len() == 11 && get(0x85) == Some(1) {
        match color {
            0x08000050 => [0xff, 0xff, 0xe1],
            0..=0xffffff => {
                let [red, green, blue, _] = color.to_le_bytes();
                [red, green, blue]
            }
            _ => anyhow::bail!("note indexed fill color UNKNOWN"),
        }
    } else if values.len() == 13
        && color == 0xe1ffff
        && [0x185, 0x1c3, 0x203]
            .into_iter()
            .all(|id| get(id) == Some(0x100000f4))
    {
        [0xff, 0xff, 0xe1]
    } else {
        anyhow::bail!("note fill property context UNKNOWN")
    };
    Ok((visible, auto_size, shadow, fill))
}

fn source_comment(
    sheet: &str,
    at: usize,
    note: &[u8],
    shape: &Node<'_>,
    raw: &[u8],
    records: &[(u16, usize, usize)],
    drawing: &art::DrawingStream,
) -> Result<Comment> {
    ensure!(note.len() >= 12, "short NoteSh");
    let count = usize::from(word(note, 8));
    let wide = note[10];
    ensure!(
        count <= 54 && wide <= 1 && note.len() == 12 + count * (1 + usize::from(wide)),
        "NoteSh author extent"
    );
    let author = String::from_utf16(&unicode(&note[11..note.len() - 1], wide)?)
        .context("NoteSh author UTF16")?;
    let flags = word(note, 4);
    ensure!(
        matches!(flags, 0 | 2) && word(note, 2) < 256,
        "NoteSh flags/column UNKNOWN"
    );
    ensure!(
        shape
            .children
            .iter()
            .all(|n| matches!(n.kind, 0xf00a | 0xf00b | 0xf010 | 0xf011 | 0xf00d)),
        "comment child/inheritance UNKNOWN"
    );
    let fsp = art::one(shape, 0xf00a)?;
    ensure!(
        fsp.version == 2
            && fsp.instance == 202
            && fsp.payload.len() == 8
            && dword(fsp.payload, 4) == 0xa00,
        "comment FSP profile UNKNOWN"
    );
    let (_, obj) = art::client_object(raw, records, drawing, art::one(shape, 0xf011)?)?;
    ensure!(
        word(obj, 4) == 25 && word(obj, 6) == word(note, 6),
        "NOTE/Obj identity mismatch"
    );
    let separate_note_object = comment_object(obj)?;
    let mut name = None;
    let mut auto_size = false;
    let mut shadow = false;
    let mut visible = flags & 2 != 0;
    let mut fill = [0xff, 0xff, 0xe1];
    let properties = art::properties(art::one(shape, 0xf00b)?)?;
    if separate_note_object {
        (visible, auto_size, shadow, fill) = note_shape_style(&properties)?;
    } else {
        let ids = properties.iter().map(|p| p.id).collect::<BTreeSet<_>>();
        // Only the complete measured property profile qualifies these defaults.
        // Absence is not evidence of the same fill/protection/text behavior.
        ensure!(
            ids.len() == properties.len()
                && [
                    0x80, 0x8b, 0xbf, 0x158, 0x180, 0x181, 0x182, 0x1bf, 0x1c1, 0x1cb, 0x1ff,
                    0x201, 0x3bf
                ]
                .into_iter()
                .all(|id| ids.contains(&id)),
            "comment missing/duplicate property context UNKNOWN"
        );
        for prop in properties {
            if prop.id == 0x380 && prop.bid && prop.complex.is_some() {
                name = Some(art::text(&prop)?);
                continue;
            }
            ensure!(
                !prop.bid && prop.complex.is_none(),
                "comment complex property UNKNOWN"
            );
            let qualified = match prop.id {
                0x80 => prop.value == 0x1cf0f04,
                0x8b => prop.value == 2,
                0xbf => {
                    auto_size = prop.value == 0xa000a;
                    matches!(prop.value, 0x80008 | 0xa000a)
                }
                0x158 | 0x180 | 0x201 => prop.value == 0,
                0x181 => prop.value == 0xe1ffff,
                0x182 | 0x1c1 => prop.value == 0x10000,
                0x1bf => prop.value == 0x100010,
                0x1c0 => prop.value == 0x8000040,
                0x1cb => prop.value == 9525,
                0x1ff => prop.value == 0x80008,
                0x23f => {
                    shadow = prop.value == 0x30003;
                    shadow
                }
                0x3bf => matches!(prop.value, 0x20000 | 0x20002),
                _ => false,
            };
            ensure!(
                qualified,
                "comment property {:#x} value {:#x} UNKNOWN",
                prop.id,
                prop.value
            );
        }
    }
    let name = match name {
        Some(name) => name,
        None => {
            let spid = dword(fsp.payload, 0);
            ensure!(
                (separate_note_object || (1..=3).contains(&(spid >> 10))) && spid & 1023 != 0,
                "default comment name cluster UNKNOWN"
            );
            format!("Comment {}", spid & 1023)
        }
    };
    let anchor = art::one(shape, 0xf010)?;
    ensure!(
        anchor.version == 0 && anchor.instance == 0 && anchor.payload.len() == 18,
        "comment anchor extent/version"
    );
    let anchor = std::array::from_fn(|i| word(anchor.payload, 2 * i));
    ensure!(
        matches!(anchor[0], 0 | 3),
        "comment placement policy UNKNOWN"
    );
    let marker = art::one(shape, 0xf00d)?;
    ensure!(
        marker.version == 0 && marker.instance == 0 && marker.payload.is_empty(),
        "ClientTextbox marker extent"
    );
    let fragment = drawing
        .fragments
        .iter()
        .find(|f| f.start < marker.at + 8 && f.end == marker.at + 8)
        .context("ClientTextbox is not final structure in source fragment")?;
    let txo_index = records
        .iter()
        .position(|&(id, at, _)| id == 0x1b6 && at == fragment.next_record)
        .context("ClientTextbox not immediately followed by root TxO")?;
    let (_, txo_at, txo_len) = records[txo_index];
    let txo = &raw[txo_at + 4..txo_at + 4 + txo_len];
    ensure!(
        txo.len() == 18 && txo[4..10] == [0; 6] && txo[16..] == [0; 2],
        "TxO header/formula UNKNOWN"
    );
    let f = word(txo, 0);
    let h = (f >> 1) & 7;
    let v = (f >> 4) & 7;
    ensure!(
        f == 0x200 + h * 2 + v * 16
            && matches!(h, 1 | 2)
            && matches!(v, 1 | 2)
            && word(txo, 2) <= 3,
        "TxO alignment/rotation profile UNKNOWN"
    );
    // Fixed normal conversion drops the three observed text orientations.
    // Raw source rotation is checked,not used to invent an XLSX rotation.
    let length = usize::from(word(txo, 10));
    let run_bytes = usize::from(word(txo, 12));
    ensure!(
        run_bytes.is_multiple_of(8)
            && if length == 0 {
                run_bytes == 0
            } else {
                run_bytes >= 16
            },
        "TxO run extent"
    );
    let mut units = Vec::with_capacity(length);
    let mut cursor = txo_index + 1;
    while units.len() < length {
        let &(id, at, len) = records.get(cursor).context("TxO text CONTINUE missing")?;
        ensure!(id == 0x3c && len >= 1, "TxO text CONTINUE type/extent");
        let data = &raw[at + 4..at + 4 + len];
        let part = unicode(&data[1..], data[0])?;
        ensure!(
            !part.is_empty() && units.len() + part.len() <= length,
            "TxO text exceeds cchText"
        );
        units.extend(part);
        cursor += 1;
    }
    String::from_utf16(&units).context("comment text invalid UTF16")?;
    let mut formatting = Vec::with_capacity(run_bytes);
    while formatting.len() < run_bytes {
        let &(id, at, len) = records
            .get(cursor)
            .context("TxO formatting CONTINUE missing")?;
        ensure!(
            id == 0x3c && len > 0 && formatting.len() + len <= run_bytes,
            "TxO formatting CONTINUE extent"
        );
        formatting.extend_from_slice(&raw[at + 4..at + 4 + len]);
        cursor += 1;
    }
    let mut runs: Vec<Run> = Vec::new();
    if run_bytes != 0 {
        for bytes in formatting[..run_bytes - 8].chunks_exact(8) {
            let start = usize::from(word(bytes, 0));
            ensure!(
                start < length && (separate_note_object || bytes[4..] == [0; 4]),
                "TxORun start/reserved profile"
            );
            if let Some(last) = runs.last_mut() {
                ensure!(last.start < start, "TxORun ordering");
                last.end = start;
            }
            runs.push(Run {
                start,
                end: length,
                font: word(bytes, 2),
            });
        }
        ensure!(
            runs.first().is_some_and(|r| r.start == 0)
                && usize::from(word(&formatting, run_bytes - 8)) == length,
            "TxORun first/last terminator"
        );
    }
    Ok(Comment {
        sheet: sheet.to_owned(),
        offset: at,
        row: word(note, 0),
        column: word(note, 2),
        author,
        units,
        runs,
        name,
        visible,
        auto_size,
        shadow,
        horizontal: if h == 2 { "Center" } else { "Left" },
        vertical: if v == 2 { "Center" } else { "Top" },
        anchor,
        officeart_order: shape.at,
        separate_note_object,
        fill,
    })
}

impl Comments {
    pub(crate) fn read(path: &Path, workbook: Option<&BiffWorkbook>) -> Result<Self> {
        let stream = read_workbook_stream(path)?;
        let groups = list_worksheet_root_records(&stream)?;
        let mut result = Self {
            stream,
            comments: Vec::new(),
            styles: workbook.map(|w| w.styles.clone()),
            gaps: Vec::new(),
            source_count: 0,
            source_sheets: BTreeSet::new(),
        };
        for (sheet, records) in groups.iter().skip(1) {
            let notes = records.iter().filter(|r| r.0 == 0x1c).collect::<Vec<_>>();
            result.source_count += notes.len();
            if notes.is_empty() {
                continue;
            }
            result.source_sheets.insert(sheet.clone());
            let mut drawing = art::collect_stream(&result.stream, records, 0xec);
            if art::nodes(&drawing.bytes, 0, 0).is_err() {
                if let Ok(split) = art::collect_split_sheet_drawing(&result.stream, records) {
                    drawing = split;
                }
            }
            let root = match art::nodes(&drawing.bytes, 0, 0) {
                Ok(root) => root,
                Err(e) => {
                    result.gaps.push(Gap {
                        sheet: sheet.clone(),
                        offset: 0,
                        field: "comment OfficeArt",
                        reason: format!("{e:#}"),
                    });
                    continue;
                }
            };
            let mut nodes = Vec::new();
            art::visit(&root, 0xf004, &mut nodes);
            let mut by_id: BTreeMap<u16, Vec<&Node<'_>>> = BTreeMap::new();
            for node in nodes {
                if !node
                    .children
                    .iter()
                    .any(|n| n.kind == 0xf00a && n.instance == 202)
                {
                    continue;
                }
                if let Ok(client) = art::one(node, 0xf011) {
                    if let Ok((_, obj)) =
                        art::client_object(&result.stream, records, &drawing, client)
                    {
                        if word(obj, 4) == 25 {
                            by_id.entry(word(obj, 6)).or_default().push(node);
                        }
                    }
                }
            }
            let mut identities = BTreeSet::new();
            for &&(_, at, len) in &notes {
                let note = &result.stream[at + 4..at + 4 + len];
                let parsed = (|| {
                    ensure!(note.len() >= 8, "short NOTE identity");
                    let id = word(note, 6);
                    ensure!(identities.insert(id), "duplicate NOTE object id");
                    let shapes = by_id
                        .get(&id)
                        .context("NOTE has no bound comment shape/Obj")?;
                    ensure!(shapes.len() == 1, "duplicate source comment shape identity");
                    ensure!(
                        art::root_picture_context(&root, shapes[0].at, &[]),
                        "nested/group comment transform UNKNOWN"
                    );
                    source_comment(
                        sheet,
                        at,
                        note,
                        shapes[0],
                        &result.stream,
                        records,
                        &drawing,
                    )
                })();
                match parsed {
                    Ok(c) => result.comments.push(c),
                    Err(e) => result.gaps.push(Gap {
                        sheet: sheet.clone(),
                        offset: at,
                        field: "comment source",
                        reason: format!("{e:#}"),
                    }),
                }
            }
            for id in by_id.keys().filter(|id| !identities.contains(id)) {
                result.gaps.push(Gap {
                    sheet: sheet.clone(),
                    offset: 0,
                    field: "orphan comment shape",
                    reason: format!("Obj{id} has no NOTE"),
                });
            }
        }
        Ok(result)
    }
}

#[cfg(test)]
mod qualification_tests {
    use super::*;
    use std::{
        fs,
        io::{Seek, SeekFrom, Write},
        time::{SystemTime, UNIX_EPOCH},
    };

    #[test]
    fn unqualified_object_flags_remain_an_explicit_source_gap() {
        let source = std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/comment-reference-001/inputs/plain-default.xls");
        let original = fs::read(&source).unwrap();
        let mut stream = read_workbook_stream(&source).unwrap();
        let records = list_worksheet_root_records(&stream).unwrap();
        let at = records
            .iter()
            .flat_map(|(_, r)| r)
            .find(|&&(kind, at, len)| kind == 0x5d && len == 26 && word(&stream, at + 8) == 25)
            .unwrap()
            .1;
        assert_eq!(word(&stream, at + 12), 0x6011);
        stream[at + 12] ^= 1;
        let folder = std::env::temp_dir().join(format!(
            "comment-flags-{}-{}",
            std::process::id(),
            SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        fs::create_dir(&folder).unwrap();
        let input = folder.join("input.xls");
        fs::copy(&source, &input).unwrap();
        {
            let mut container = cfb::open_rw(&input).unwrap();
            let mut workbook = container.open_stream("/Workbook").unwrap();
            workbook.seek(SeekFrom::Start(0)).unwrap();
            workbook.write_all(&stream).unwrap();
        }
        assert_eq!(read_workbook_stream(&input).unwrap(), stream);
        assert_eq!(fs::read(source).unwrap(), original);
        let result = Comments::read(&input, None).unwrap();
        assert_eq!(result.source_count, 1);
        assert!(
            result.comments.is_empty(),
            "unqualified protection/printing flags must not acquire measured defaults"
        );
        assert!(
            result.gaps.iter().any(|g| g.reason.contains("Cmo flags")),
            "explicit source flag gap required"
        );
    }
}
