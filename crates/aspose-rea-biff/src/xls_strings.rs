//! BIFF8 shared-string reconstruction; layout anchored in comparison/xls-edit-sst.
use crate::biff_records::{list_sheet_records, read_workbook_stream};
use anyhow::{ensure, Context, Result};
use std::{
    collections::{BTreeMap, BTreeSet},
    fs::OpenOptions,
    io::{Seek, SeekFrom, Write},
    path::Path,
};
#[derive(Clone, Debug, PartialEq, Eq, PartialOrd, Ord)]
struct Text {
    units: Vec<u16>,
    rich: Option<Vec<u8>>,
    ext: Option<Vec<u8>>,
}
#[derive(Clone, Debug)]
pub struct StringEdit {
    pub sheet: String,
    pub row: u16,
    pub col: u16,
    pub value: String,
}
struct Segments<'a> {
    parts: Vec<&'a [u8]>,
    i: usize,
    p: usize,
}
impl Segments<'_> {
    fn byte(&mut self) -> Result<u8> {
        while self.i < self.parts.len() && self.p == self.parts[self.i].len() {
            self.i += 1;
            self.p = 0;
        }
        ensure!(self.i < self.parts.len(), "truncated SST");
        let b = self.parts[self.i][self.p];
        self.p += 1;
        Ok(b)
    }
    fn read(&mut self, n: usize) -> Result<Vec<u8>> {
        let remaining = self
            .parts
            .iter()
            .skip(self.i)
            .map(|p| p.len())
            .sum::<usize>()
            .saturating_sub(self.p);
        ensure!(n <= remaining, "truncated SST metadata");
        (0..n).map(|_| self.byte()).collect()
    }
    fn word(&mut self) -> Result<u16> {
        Ok(u16::from_le_bytes(self.read(2)?.try_into().unwrap()))
    }
    fn dword(&mut self) -> Result<u32> {
        Ok(u32::from_le_bytes(self.read(4)?.try_into().unwrap()))
    }
    fn text(&mut self) -> Result<Text> {
        let count = self.word()? as usize;
        let flags = self.byte()?;
        ensure!(flags & !0x0d == 0, "unsupported SST flags");
        let runs = if flags & 8 != 0 {
            Some(self.word()? as usize)
        } else {
            None
        };
        let ext = if flags & 4 != 0 {
            Some(self.dword()? as usize)
        } else {
            None
        };
        let mut wide = flags & 1 != 0;
        let mut units = Vec::with_capacity(count);
        for _ in 0..count {
            if self.i < self.parts.len() && self.p == self.parts[self.i].len() {
                self.i += 1;
                self.p = 0;
                let option = self.byte()?;
                ensure!(option <= 1, "invalid SST character continuation");
                wide = option == 1;
            }
            ensure!(
                self.i < self.parts.len()
                    && self.parts[self.i].len() - self.p >= if wide { 2 } else { 1 },
                "split UTF-16 unit"
            );
            let lo = self.byte()?;
            let hi = if wide { self.byte()? } else { 0 };
            units.push(u16::from_le_bytes([lo, hi]));
        }
        Ok(Text {
            units,
            rich: runs.map(|n| self.read(n * 4)).transpose()?,
            ext: ext.map(|n| self.read(n)).transpose()?,
        })
    }
}
/// BIFF8 source string identity, including rich/phonetic metadata. Conversion
/// retains UTF-16 units rather than deriving run offsets from Unicode scalars.
#[derive(Clone, Debug, Default)]
pub struct SharedStringRecord {
    pub units: Vec<u16>,
    pub runs: Option<Vec<(u16, u16)>>,
    pub extension: Option<Vec<u8>>,
}

#[derive(Clone, Debug, Default)]
pub struct SharedStringTable {
    pub total: u32,
    pub strings: Vec<SharedStringRecord>,
}

pub(crate) fn read_for_conversion(stream: &[u8]) -> Result<SharedStringTable> {
    let mut parts = Vec::new();
    let mut found = false;
    let mut complete = false;
    for record in crate::biff_records::RecordCursor::new(stream) {
        let record = record?;
        if record.id == 0xFC {
            ensure!(!found, "duplicate SST");
            found = true;
            parts.push(record.data);
        } else if found && !complete && record.id == 0x3C {
            parts.push(record.data);
        } else if found {
            complete = true;
        }
        if record.id == 0x0A {
            break;
        }
    }
    if !found {
        return Ok(SharedStringTable::default());
    }
    let mut reader = Segments { parts, i: 0, p: 0 };
    let total = reader.dword()?;
    let unique = reader.dword()? as usize;
    ensure!(unique <= stream.len() / 3, "implausible SST count");
    let mut strings = Vec::with_capacity(unique);
    for _ in 0..unique {
        let text = reader.text()?;
        let runs = text.rich.map(|raw| {
            raw.chunks_exact(4)
                .map(|r| {
                    (
                        u16::from_le_bytes([r[0], r[1]]),
                        u16::from_le_bytes([r[2], r[3]]),
                    )
                })
                .collect()
        });
        strings.push(SharedStringRecord {
            units: text.units,
            runs,
            extension: text.ext,
        });
    }
    ensure!(
        reader.i + 1 == reader.parts.len() && reader.p == reader.parts[reader.i].len(),
        "unconsumed SST data"
    );
    Ok(SharedStringTable { total, strings })
}

/// Read a FORMULA cache's XLUnicodeString and its contiguous CONTINUE records.
pub(crate) fn read_formula_cache_string(parts: Vec<&[u8]>) -> Result<String> {
    let first = parts.first().context("missing formula STRING record")?;
    ensure!(
        first.len() >= 3 && first[2] <= 1,
        "invalid formula STRING header"
    );
    ensure!(
        u16::from_le_bytes([first[0], first[1]]) <= 32_767,
        "formula STRING exceeds its UTF-16 length limit"
    );
    ensure!(
        parts.iter().skip(1).all(|part| !part.is_empty()),
        "empty formula STRING continuation"
    );
    let mut reader = Segments { parts, i: 0, p: 0 };
    let text = reader.text().context("read segmented formula STRING")?;
    ensure!(
        reader.i + 1 == reader.parts.len() && reader.p == reader.parts[reader.i].len(),
        "unconsumed formula STRING data"
    );
    String::from_utf16(&text.units).context("invalid UTF-16 in formula STRING")
}

const LIMIT: usize = 8224;
pub(crate) fn record(id: u16, p: &[u8]) -> Result<Vec<u8>> {
    ensure!(p.len() <= LIMIT, "oversized BIFF record");
    let mut out = id.to_le_bytes().to_vec();
    out.extend_from_slice(&(p.len() as u16).to_le_bytes());
    out.extend_from_slice(p);
    Ok(out)
}
fn encode(strings: &[Text], total: u32, start: usize) -> Result<(Vec<u8>, Vec<(u32, u16)>)> {
    let mut parts = vec![Vec::new()];
    parts[0].extend_from_slice(&total.to_le_bytes());
    parts[0].extend_from_slice(&(strings.len() as u32).to_le_bytes());
    let mut headers = Vec::new();
    for text in strings {
        ensure!(
            text.units.len() <= 32767,
            "string exceeds Excel UTF-16 limit"
        );
        let wide = text.units.iter().any(|u| *u > 255);
        let mut header = (text.units.len() as u16).to_le_bytes().to_vec();
        header.push(
            u8::from(wide)
                | if text.rich.is_some() { 8 } else { 0 }
                | if text.ext.is_some() { 4 } else { 0 },
        );
        if let Some(r) = &text.rich {
            ensure!(
                r.len() % 4 == 0 && r.len() / 4 <= u16::MAX as usize,
                "invalid rich runs"
            );
            header.extend_from_slice(&((r.len() / 4) as u16).to_le_bytes());
        }
        if let Some(e) = &text.ext {
            header.extend_from_slice(&(e.len() as u32).to_le_bytes());
        }
        if parts.last().unwrap().len()
            + header.len()
            + if text.units.is_empty() {
                0
            } else if wide {
                2
            } else {
                1
            }
            > LIMIT
        {
            parts.push(Vec::new());
        }
        let record_start = start
            + parts[..parts.len() - 1]
                .iter()
                .map(|p| p.len() + 4)
                .sum::<usize>();
        let relative = parts.last().unwrap().len() + 4;
        headers.push((
            u32::try_from(record_start + relative)?,
            u16::try_from(relative)?,
        ));
        parts.last_mut().unwrap().extend(header);
        for &unit in &text.units {
            let size = if wide { 2 } else { 1 };
            if parts.last().unwrap().len() + size > LIMIT {
                parts.push(vec![u8::from(wide)]);
            }
            let p = parts.last_mut().unwrap();
            p.push(unit as u8);
            if wide {
                p.push((unit >> 8) as u8);
            }
        }
        for bytes in [&text.rich, &text.ext].into_iter().flatten() {
            for &byte in bytes {
                if parts.last().unwrap().len() == LIMIT {
                    parts.push(Vec::new());
                }
                parts.last_mut().unwrap().push(byte);
            }
        }
    }
    let mut out = Vec::new();
    for (i, p) in parts.iter().enumerate() {
        out.extend(record(if i == 0 { 0xfc } else { 0x3c }, p)?);
    }
    Ok((out, headers))
}
pub(crate) struct Replacement {
    pub(crate) start: usize,
    pub(crate) end: usize,
    pub(crate) data: Vec<u8>,
}
pub(crate) fn relocate(point: usize, changes: &[Replacement]) -> Result<usize> {
    let mut delta = 0i64;
    for c in changes {
        if point >= c.end {
            delta += c.data.len() as i64 - (c.end - c.start) as i64;
        } else {
            ensure!(
                point <= c.start,
                "absolute pointer into rebuilt SST metadata"
            );
        }
    }
    let p = point as i64 + delta;
    ensure!(p >= 0, "negative relocated position");
    Ok(p as usize)
}
/// Rebuilds the string table for cell-local edits. Unchanged rich/extension
/// metadata remains tied to source FONT identities; all LABELSSTs are rebound.
pub fn patch_strings(input: &Path, output: &Path, edits: &[StringEdit]) -> Result<()> {
    ensure!(!edits.is_empty(), "no string edits");
    let before = read_workbook_stream(input)?;
    ensure!(
        before.get(..8) == Some(&[9, 8, 16, 0, 0, 6, 5, 0]),
        "only BIFF8 supported"
    );
    let listing = list_sheet_records(&before)?;
    let gs = &listing[0].1;
    ensure!(
        !gs.iter().any(|(id, _, _)| *id == 0x2f),
        "encrypted workbooks unsupported"
    );
    for &(id, o, n) in gs {
        if id == 0x85 {
            ensure!(
                n >= 8 && before[o + 9] == 0,
                "only worksheet substreams supported"
            );
        }
    }
    let ssts: Vec<_> = gs.iter().enumerate().filter(|(_, r)| r.0 == 0xfc).collect();
    ensure!(ssts.len() == 1, "expected one SST");
    let (index, &&(_, offset, size)) = (ssts[0].0, &ssts[0].1);
    let mut end = index + 1;
    let mut parts = vec![&before[offset + 4..offset + 4 + size]];
    while end < gs.len() && gs[end].0 == 0x3c {
        let (_, o, n) = gs[end];
        parts.push(&before[o + 4..o + 4 + n]);
        end += 1;
    }
    let (_, last_o, last_n) = gs[end - 1];
    let old_end = last_o + 4 + last_n;
    let mut reader = Segments { parts, i: 0, p: 0 };
    let total = reader.dword()?;
    let unique = reader.dword()? as usize;
    ensure!(unique <= before.len() / 3, "implausible SST count");
    let mut old = Vec::new();
    for _ in 0..unique {
        old.push(reader.text()?);
    }
    ensure!(
        reader.i + 1 == reader.parts.len() && reader.p == reader.parts[reader.i].len(),
        "unconsumed SST data"
    );
    let mut requested = BTreeMap::new();
    for e in edits {
        ensure!(
            e.col < 256 && e.value.encode_utf16().count() <= 32767,
            "invalid cell/string range"
        );
        ensure!(
            requested
                .insert((e.sheet.clone(), e.row, e.col), e.value.clone())
                .is_none(),
            "duplicate string edit"
        );
    }
    let mut found = BTreeSet::new();
    let mut strings = Vec::new();
    let mut identities = BTreeMap::new();
    let mut labels = Vec::new();
    for (sheet, rs) in listing.iter().skip(1) {
        for &(id, o, n) in rs {
            if id != 0xfd {
                continue;
            }
            ensure!(n == 10, "invalid LABELSST length");
            let p = o + 4;
            let row = u16::from_le_bytes(before[p..p + 2].try_into()?);
            let col = u16::from_le_bytes(before[p + 2..p + 4].try_into()?);
            let isst = u32::from_le_bytes(before[p + 6..p + 10].try_into()?) as usize;
            let mut text = old.get(isst).context("LABELSST outside SST")?.clone();
            let key = (sheet.clone(), row, col);
            if let Some(value) = requested.get(&key) {
                ensure!(found.insert(key), "duplicate target LABELSST");
                text = Text {
                    units: value.encode_utf16().collect(),
                    rich: None,
                    ext: None,
                };
            }
            let next = strings.len() as u32;
            let new_index = *identities.entry(text.clone()).or_insert_with(|| {
                strings.push(text);
                next
            });
            labels.push((p + 6, new_index));
        }
    }
    ensure!(labels.len() as u32 == total, "SST reference count mismatch");
    ensure!(
        found.len() == requested.len(),
        "requested cell has no LABELSST"
    );
    let (new_sst, headers) = encode(&strings, total, offset)?;
    let exts: Vec<_> = gs.iter().filter(|(id, _, _)| *id == 0xff).collect();
    ensure!(exts.len() <= 1, "duplicate ExtSST");
    let mut changes = vec![Replacement {
        start: offset,
        end: old_end,
        data: new_sst,
    }];
    if let Some(&&(_, o, n)) = exts.first() {
        let dsst = (strings.len() / 128 + 1).max(8);
        let mut p = (dsst as u16).to_le_bytes().to_vec();
        for &(absolute, relative) in headers.iter().step_by(dsst) {
            p.extend_from_slice(&absolute.to_le_bytes());
            p.extend_from_slice(&relative.to_le_bytes());
            p.extend_from_slice(&[0, 0]);
        }
        changes.push(Replacement {
            start: o,
            end: o + 4 + n,
            data: record(0xff, &p)?,
        });
    }
    changes.sort_by_key(|c| c.start);
    ensure!(
        changes.windows(2).all(|w| w[0].end <= w[1].start),
        "overlapping table replacements"
    );
    let mut patched = before.clone();
    for (p, isst) in labels {
        patched[p..p + 4].copy_from_slice(&isst.to_le_bytes());
    }
    let all: BTreeMap<usize, u16> = listing
        .iter()
        .flat_map(|(_, rs)| rs.iter().map(|&(id, o, _)| (o, id)))
        .collect();
    for &(id, o, _) in gs {
        if id == 0x85 {
            let p = o + 4;
            let old = u32::from_le_bytes(before[p..p + 4].try_into()?) as usize;
            ensure!(
                all.get(&old) == Some(&0x809),
                "BOUNDSHEET does not point to BOF"
            );
            patched[p..p + 4]
                .copy_from_slice(&u32::try_from(relocate(old, &changes)?)?.to_le_bytes());
        }
    }
    for (_, rs) in listing.iter().skip(1) {
        for &(id, o, n) in rs {
            if id != 0x20b {
                continue;
            }
            ensure!(n >= 16 && (n - 16) % 4 == 0, "invalid INDEX");
            for field in (12..n).step_by(4) {
                let p = o + 4 + field;
                let old = u32::from_le_bytes(before[p..p + 4].try_into()?) as usize;
                if old == 0 {
                    continue;
                }
                ensure!(
                    all.get(&old) == Some(&if field == 12 { 0x55 } else { 0xd7 }),
                    "INDEX pointer has unexpected target"
                );
                patched[p..p + 4]
                    .copy_from_slice(&u32::try_from(relocate(old, &changes)?)?.to_le_bytes());
            }
        }
    }
    let mut rebuilt = Vec::new();
    let mut cursor = 0;
    for c in &changes {
        rebuilt.extend_from_slice(&patched[cursor..c.start]);
        rebuilt.extend_from_slice(&c.data);
        cursor = c.end;
    }
    rebuilt.extend_from_slice(&patched[cursor..]);
    write_resized(input, output, &rebuilt)
}

pub(crate) fn write_resized(input: &Path, output: &Path, rebuilt: &[u8]) -> Result<()> {
    // Retain the existing CFB directory entry; set_len updates its allocation/size.
    // All writes are to a newly created copy, never the source or an existing path.
    let mut src = std::fs::File::open(input)?;
    let mut dest = OpenOptions::new()
        .read(true)
        .write(true)
        .create_new(true)
        .open(output)?;
    std::io::copy(&mut src, &mut dest)?;
    dest.seek(SeekFrom::Start(0))?;
    let mut cfb = cfb::CompoundFile::open(dest)?;
    let name = if cfb.exists("Workbook") {
        "Workbook"
    } else {
        "Book"
    };
    {
        let mut stream = cfb.open_stream(name)?;
        stream.set_len(rebuilt.len() as u64)?;
        stream.seek(SeekFrom::Start(0))?;
        stream.write_all(&rebuilt)?;
        stream.flush()?;
    }
    cfb.flush()?;
    ensure!(
        read_workbook_stream(output)? == rebuilt,
        "rebuilt stream verification failed"
    );
    Ok(())
}
