//! Independent BIFF8 value-field patcher. Layout evidence: comparison/xls-edit-values.
use crate::biff_records::{list_sheet_records, read_workbook_stream};
use anyhow::{bail, ensure, Context, Result};
use std::{
    fs::OpenOptions,
    io::{Read, Seek, SeekFrom, Write},
    path::Path,
};

#[derive(Debug, Clone, Copy)]
pub enum ValuePatch {
    Number(f64),
    Boolean(bool),
    Error(u8),
}

/// Patches one existing cell in a newly created copy. Never overwrites a path.
/// NUMBER/RK/BOOLERR only; formulas and MULRK deliberately require separate evidence.
pub fn patch_value(
    input: &Path,
    output: &Path,
    sheet: &str,
    row: u16,
    col: u16,
    value: ValuePatch,
) -> Result<()> {
    ensure!(
        input.canonicalize()?
            != output
                .canonicalize()
                .unwrap_or_else(|_| output.to_path_buf()),
        "source and destination must differ"
    );
    let before = read_workbook_stream(input)?;
    ensure!(
        before.get(..8) == Some(&[9, 8, 16, 0, 0, 6, 5, 0]),
        "only BIFF8 workbook globals supported"
    );
    let listing = list_sheet_records(&before)?;
    ensure!(
        !listing[0].1.iter().any(|(id, _, _)| *id == 0x002f),
        "encrypted workbooks unsupported"
    );
    let records = &listing
        .iter()
        .skip(1)
        .find(|(name, _)| name == sheet)
        .context("worksheet not found")?
        .1;
    let mut after = before.clone();
    let mut found = false;
    for &(id, offset, len) in records {
        if !matches!(id, 0x0203 | 0x027e | 0x0205) {
            continue;
        }
        ensure!(len >= 6, "truncated cell record");
        let p = offset + 4;
        if u16::from_le_bytes(before[p..p + 2].try_into()?) != row
            || u16::from_le_bytes(before[p + 2..p + 4].try_into()?) != col
        {
            continue;
        }
        ensure!(!found, "duplicate cell record");
        found = true;
        match (id, value) {
            (0x0203, ValuePatch::Number(n)) => {
                ensure!(len == 14 && n.is_finite(), "invalid NUMBER value/length");
                after[p + 6..p + 14].copy_from_slice(&n.to_le_bytes());
            }
            (0x027e, ValuePatch::Number(n)) => {
                ensure!(len == 10, "invalid RK length");
                after[p + 6..p + 10].copy_from_slice(&encode_rk(n)?.to_le_bytes());
            }
            (0x0205, ValuePatch::Boolean(b)) => {
                ensure!(len == 8, "invalid BOOLERR length");
                after[p + 6] = u8::from(b);
                after[p + 7] = 0;
            }
            (0x0205, ValuePatch::Error(e)) => {
                ensure!(
                    len == 8 && matches!(e, 0 | 7 | 15 | 23 | 29 | 36 | 42),
                    "invalid BIFF8 error"
                );
                after[p + 6] = e;
                after[p + 7] = 1;
            }
            _ => bail!("value type does not match existing record"),
        }
    }
    ensure!(found, "supported standalone cell record not found");
    write_same_length_copy(input, output, &before, &after)
}

fn write_same_length_copy(input: &Path, output: &Path, before: &[u8], after: &[u8]) -> Result<()> {
    ensure!(
        before.len() == after.len(),
        "same-length writer cannot resize a stream"
    );
    // Copy the entire CFB first; overwrite only the existing stream's changed bytes.
    // No stream recreation or directory entry replacement in this same-length path.
    let mut source = std::fs::File::open(input)?;
    let mut dest = OpenOptions::new()
        .read(true)
        .write(true)
        .create_new(true)
        .open(output)?;
    std::io::copy(&mut source, &mut dest)?;
    dest.seek(SeekFrom::Start(0))?;
    let mut compound = cfb::CompoundFile::open(dest)?;
    let name = if compound.exists("Workbook") {
        "Workbook"
    } else {
        "Book"
    };
    {
        let mut stream = compound.open_stream(name)?;
        for (index, (&old, &new)) in before.iter().zip(after).enumerate() {
            if old != new {
                stream.seek(SeekFrom::Start(index as u64))?;
                stream.write_all(&[new])?;
            }
        }
        stream.flush()?;
        stream.seek(SeekFrom::Start(0))?;
        let mut check = Vec::new();
        stream.read_to_end(&mut check)?;
        ensure!(
            check.as_slice() == after,
            "CFB stream write verification failed"
        );
    }
    compound.flush()?;
    Ok(())
}

fn encode_rk(n: f64) -> Result<u32> {
    ensure!(n.is_finite(), "nonfinite RK value");
    for (scaled, flag) in [(n, 0u32), (n * 100.0, 1)] {
        if scaled.fract() == 0.0 && (-536870912.0..=536870911.0).contains(&scaled) {
            let bits = ((scaled as i32 as u32) << 2) | 2 | flag;
            let decoded = f64::from((bits as i32) >> 2) / if flag == 1 { 100.0 } else { 1.0 };
            if decoded == n {
                return Ok(bits);
            }
        }
        let bits = scaled.to_bits();
        if bits & ((1u64 << 34) - 1) == 0 {
            let encoded = ((bits >> 32) as u32 & !3) | flag;
            if f64::from_bits(u64::from(encoded & !3) << 32) / if flag == 1 { 100.0 } else { 1.0 }
                == n
            {
                return Ok(encoded);
            }
        }
    }
    bail!("value cannot be represented losslessly by RK without record growth")
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn rk_roundtrip_boundaries() {
        for n in [-536870912.0, 536870911.0, -123.0, 1.25, 42.0, 0.0] {
            let bits = encode_rk(n).unwrap();
            let v = if bits & 2 != 0 {
                f64::from((bits as i32) >> 2)
            } else {
                f64::from_bits(u64::from(bits & !3) << 32)
            };
            assert_eq!(v / if bits & 1 != 0 { 100.0 } else { 1.0 }, n);
        }
        assert!(encode_rk(f64::NAN).is_err());
        assert!(encode_rk(1.23456789012345).is_err());
    }
}

/// Empirically verified fields only; units for all margins are inches.
/// This operation preserves scale/fit mode, DPI, copies and all unrelated flags.
#[derive(Debug, Clone, Copy)]
pub enum PrintField {
    PaperSize(u16),
    Scale(u16),
    FirstPage(u16),
    FitWidth(u16),
    FitHeight(u16),
    Portrait(bool),
    OverThenDown(bool),
    HeaderMargin(f64),
    FooterMargin(f64),
    LeftMargin(f64),
    RightMargin(f64),
    TopMargin(f64),
    BottomMargin(f64),
    CenterHorizontally(bool),
    CenterVertically(bool),
}

/// Edits existing SETUP/MARGIN/HCENTER/VCENTER records in a new CFB copy.
/// Missing records, stub SETUP, duplicate records and unsupported inputs fail before output creation.
pub fn patch_print(input: &Path, output: &Path, sheet: &str, edits: &[PrintField]) -> Result<()> {
    ensure!(!edits.is_empty(), "at least one print edit is required");
    let before = read_workbook_stream(input)?;
    ensure!(
        before.get(..8) == Some(&[9, 8, 16, 0, 0, 6, 5, 0]),
        "only BIFF8 workbook globals supported"
    );
    let listing = list_sheet_records(&before)?;
    ensure!(
        !listing[0].1.iter().any(|(id, _, _)| *id == 0x002f),
        "encrypted workbooks unsupported"
    );
    let records = &listing
        .iter()
        .skip(1)
        .find(|(name, _)| name == sheet)
        .context("worksheet not found")?
        .1;
    let mut after = before.clone();
    for edit in edits {
        let (id, expected_len, field_offset, bytes, bit_mask) = print_field_bytes(*edit)?;
        let matches: Vec<_> = records.iter().filter(|(rid, _, _)| *rid == id).collect();
        ensure!(
            matches.len() == 1,
            "expected one record {id:#06x}, found {}",
            matches.len()
        );
        let &(_, offset, len) = matches[0];
        ensure!(
            len == expected_len,
            "unexpected length for record {id:#06x}"
        );
        let p = offset + 4;
        if id == 0xa1 {
            ensure!(
                before[p..p + 2] != [0, 0],
                "uninitialized SETUP requires separate evidence"
            );
        }
        if let Some(mask) = bit_mask {
            let old = u16::from_le_bytes(after[p + field_offset..p + field_offset + 2].try_into()?);
            let value = u16::from_le_bytes(bytes.as_slice().try_into()?);
            after[p + field_offset..p + field_offset + 2]
                .copy_from_slice(&((old & !mask) | (value & mask)).to_le_bytes());
        } else {
            after[p + field_offset..p + field_offset + bytes.len()].copy_from_slice(&bytes);
        }
    }
    write_same_length_copy(input, output, &before, &after)
}

type PrintBytes = (u16, usize, usize, Vec<u8>, Option<u16>);
fn print_field_bytes(edit: PrintField) -> Result<PrintBytes> {
    use PrintField::*;
    let word = |offset, value: u16| (0xa1, 34, offset, value.to_le_bytes().to_vec(), None);
    let margin = |id, offset, value: f64| -> Result<PrintBytes> {
        ensure!(
            value.is_finite() && value >= 0.0,
            "margin must be finite and nonnegative"
        );
        Ok((
            id,
            if id == 0xa1 { 34 } else { 8 },
            offset,
            value.to_le_bytes().to_vec(),
            None,
        ))
    };
    Ok(match edit {
        PaperSize(v) => {
            ensure!(v > 0, "paper size must be nonzero");
            word(0, v)
        }
        Scale(v) => {
            ensure!((10..=400).contains(&v), "scale must be 10..400");
            word(2, v)
        }
        FirstPage(v) => {
            ensure!((1..=32767).contains(&v), "first page must be 1..32767");
            word(4, v)
        }
        FitWidth(v) => {
            ensure!(v <= 32767, "fit width must be <=32767");
            word(6, v)
        }
        FitHeight(v) => {
            ensure!(v <= 32767, "fit height must be <=32767");
            word(8, v)
        }
        Portrait(v) => (
            0xa1,
            34,
            10,
            (if v { 2u16 } else { 0 }).to_le_bytes().to_vec(),
            Some(2),
        ),
        OverThenDown(v) => (0xa1, 34, 10, u16::from(v).to_le_bytes().to_vec(), Some(1)),
        HeaderMargin(v) => return margin(0xa1, 16, v),
        FooterMargin(v) => return margin(0xa1, 24, v),
        LeftMargin(v) => return margin(0x26, 0, v),
        RightMargin(v) => return margin(0x27, 0, v),
        TopMargin(v) => return margin(0x28, 0, v),
        BottomMargin(v) => return margin(0x29, 0, v),
        CenterHorizontally(v) => (0x83, 2, 0, u16::from(v).to_le_bytes().to_vec(), None),
        CenterVertically(v) => (0x84, 2, 0, u16::from(v).to_le_bytes().to_vec(), None),
    })
}

/// Dimension fields in raw BIFF units, without guessed COM/pixel conversions.
#[derive(Debug, Clone, Copy)]
pub enum DimensionEdit {
    ColumnWidth {
        first: u16,
        last: u16,
        raw_width: u16,
    },
    RowHeight {
        row: u16,
        raw_height: u16,
    },
}

/// Edits whole existing COLINFO ranges and existing ROW records in a new copy.
/// ROW custom-height bit 6 at payload offset 12 is set, as observed when Excel
/// explicitly sizes a formerly default row. Hidden/outline/style flags are preserved.
/// Partial COLINFO-range edits require record splitting and are refused here.
pub fn patch_dimensions(
    input: &Path,
    output: &Path,
    sheet: &str,
    edits: &[DimensionEdit],
) -> Result<()> {
    ensure!(!edits.is_empty(), "at least one dimension edit is required");
    let before = read_workbook_stream(input)?;
    ensure!(
        before.get(..8) == Some(&[9, 8, 16, 0, 0, 6, 5, 0]),
        "only BIFF8 workbook globals supported"
    );
    let listing = list_sheet_records(&before)?;
    ensure!(
        !listing[0].1.iter().any(|(id, _, _)| *id == 0x2f),
        "encrypted workbooks unsupported"
    );
    let records = &listing
        .iter()
        .skip(1)
        .find(|(name, _)| name == sheet)
        .context("worksheet not found")?
        .1;
    let mut after = before.clone();
    for edit in edits {
        match *edit {
            DimensionEdit::ColumnWidth {
                first,
                last,
                raw_width,
            } => {
                ensure!(first <= last && last < 256, "invalid BIFF8 column range");
                let mut found = None;
                for &(id, off, len) in records {
                    if id != 0x7d {
                        continue;
                    }
                    ensure!(len == 12, "unexpected COLINFO length");
                    let p = off + 4;
                    let start = u16::from_le_bytes(before[p..p + 2].try_into()?);
                    let end = u16::from_le_bytes(before[p + 2..p + 4].try_into()?);
                    if start <= last && end >= first {
                        ensure!(
                            start == first && end == last,
                            "partial COLINFO range requires record splitting (unsupported)"
                        );
                        ensure!(found.is_none(), "overlapping/duplicate COLINFO ranges");
                        found = Some(p);
                    }
                }
                let p = found.context("COLINFO range not found")?;
                after[p + 4..p + 6].copy_from_slice(&raw_width.to_le_bytes());
            }
            DimensionEdit::RowHeight { row, raw_height } => {
                ensure!(
                    (1..=0x7fff).contains(&raw_height),
                    "raw row height must be 1..32767"
                );
                let mut found = None;
                for &(id, off, len) in records {
                    if id != 0x208 {
                        continue;
                    }
                    ensure!(len == 16, "unexpected ROW length");
                    let p = off + 4;
                    if u16::from_le_bytes(before[p..p + 2].try_into()?) == row {
                        ensure!(found.is_none(), "duplicate ROW records");
                        ensure!(
                            before[p + 7] & 0x80 == 0,
                            "high-bit row height needs separate evidence"
                        );
                        found = Some(p);
                    }
                }
                let p = found.context("ROW record not found")?;
                after[p + 6..p + 8].copy_from_slice(&raw_height.to_le_bytes());
                after[p + 12] |= 0x40;
            }
        }
    }
    write_same_length_copy(input, output, &before, &after)
}

/// Guarded, record-scoped edits of fixed style fields. Indexes are zero-based
/// record ordinals, not FontIndex values (which skip 4). Shared uses are edited
/// together; this API does not clone styles or change cell XF references.
#[derive(Debug, Clone)]
pub enum StyleEdit {
    Font {
        record_index: usize,
        expected: [u8; 14],
        replacement: [u8; 14],
    },
    Xf {
        record_index: usize,
        expected: [u8; 20],
        replacement: [u8; 20],
    },
}

/// FONT's variable name tail is preserved; XF parent/style/prefix bits are
/// preserved. Existing XFCRC is validated and recomputed, retaining XFExt data.
/// Targets with XFExt overrides are refused until their properties are modeled.
/// Raw templates are not a full style object model or a conformance validator.
pub fn patch_styles(input: &Path, output: &Path, edits: &[StyleEdit]) -> Result<()> {
    use std::collections::BTreeSet;
    ensure!(!edits.is_empty(), "at least one style edit is required");
    let before = read_workbook_stream(input)?;
    ensure!(
        before.get(..8) == Some(&[9, 8, 16, 0, 0, 6, 5, 0]),
        "only BIFF8 workbook globals supported"
    );
    let listing = list_sheet_records(&before)?;
    let globals = &listing[0].1;
    ensure!(
        !globals.iter().any(|(id, _, _)| *id == 0x2f),
        "encrypted workbooks unsupported"
    );
    let fonts: Vec<_> = globals.iter().filter(|(id, _, _)| *id == 0x31).collect();
    let xfs: Vec<_> = globals.iter().filter(|(id, _, _)| *id == 0xe0).collect();
    ensure!(
        xfs.iter().all(|(_, _, n)| *n == 20),
        "only 20-byte BIFF8 XF payloads supported"
    );
    let mut ext_indices = BTreeSet::new();
    let mut format_ids = BTreeSet::new();
    for &(id, off, len) in globals {
        let p = off + 4;
        if id == 0x87d {
            ensure!(len >= 20, "truncated XFExt");
            let index = u16::from_le_bytes(before[p + 14..p + 16].try_into()?) as usize;
            ensure!(index < xfs.len(), "XFExt references missing XF");
            ext_indices.insert(index);
        } else if id == 0x41e {
            ensure!(len >= 2, "truncated FORMAT");
            format_ids.insert(u16::from_le_bytes(before[p..p + 2].try_into()?));
        }
    }
    let crcs: Vec<_> = globals.iter().filter(|(id, _, _)| *id == 0x87c).collect();
    ensure!(
        crcs.len() <= 1 && (ext_indices.is_empty() == crcs.is_empty()),
        "inconsistent XFCRC/XFExt presence"
    );
    if let Some(&&(_, off, len)) = crcs.first() {
        let p = off + 4;
        ensure!(
            len == 20
                && u16::from_le_bytes(before[p + 14..p + 16].try_into()?) as usize == xfs.len(),
            "XFCRC count/length mismatch"
        );
        let stored = u32::from_le_bytes(before[p + 16..p + 20].try_into()?);
        ensure!(
            stored == xf_checksum(&before, &xfs),
            "source XFCRC mismatch; refusing to discard extension semantics"
        );
    }
    let mut after = before.clone();
    let mut seen = BTreeSet::new();
    for edit in edits {
        let (id, index, expected, replacement) = match edit {
            StyleEdit::Font {
                record_index,
                expected,
                replacement,
            } => (
                0x31,
                *record_index,
                expected.as_slice(),
                replacement.as_slice(),
            ),
            StyleEdit::Xf {
                record_index,
                expected,
                replacement,
            } => (
                0xe0,
                *record_index,
                expected.as_slice(),
                replacement.as_slice(),
            ),
        };
        ensure!(seen.insert((id, index)), "duplicate style record edit");
        let &&(_, off, len) = if id == 0x31 {
            fonts.get(index)
        } else {
            xfs.get(index)
        }
        .context("style record ordinal out of range")?;
        let p = off + 4;
        ensure!(
            len >= expected.len() && before[p..p + expected.len()] == *expected,
            "style preimage mismatch"
        );
        if id == 0x31 {
            ensure!(len >= 16, "truncated FONT name tail");
            crate::biff_records::parse_font(&before[p..p + len])?;
            let height = u16::from_le_bytes(replacement[..2].try_into()?);
            let weight = u16::from_le_bytes(replacement[6..8].try_into()?);
            ensure!(
                height == 0 || (20..=8191).contains(&height),
                "invalid FONT height"
            );
            ensure!(matches!(weight, 400 | 700), "unsupported FONT weight");
            ensure!(
                u16::from_le_bytes(replacement[8..10].try_into()?) <= 2,
                "invalid FONT script"
            );
            ensure!(
                matches!(replacement[10], 0 | 1 | 2 | 0x21 | 0x22) && replacement[11] <= 5,
                "invalid FONT underline/family"
            );
            ensure!(
                replacement[13] == expected[13] && replacement[3] == expected[3],
                "FONT unused/reserved bytes must be preserved"
            );
            let font_id = if index < 4 { index } else { index + 1 };
            ensure!(font_id <= 1022, "FONT index outside BIFF8 range");
            for &xf_index in &ext_indices {
                let q = xfs[xf_index].1 + 4;
                ensure!(usize::from(u16::from_le_bytes(before[q..q+2].try_into()?))!=font_id, "FONT is referenced by an XFExt target; extension properties require separate support");
            }
        } else {
            ensure!(
                !ext_indices.contains(&index),
                "target XF has XFExt overrides (unsupported)"
            );
            let font_id = u16::from_le_bytes(replacement[..2].try_into()?);
            ensure!(
                font_id != 4 && font_id <= 1022,
                "invalid/reserved FontIndex"
            );
            let font_ordinal = usize::from(if font_id < 4 { font_id } else { font_id - 1 });
            ensure!(font_ordinal < fonts.len(), "XF references missing FONT");
            let format = u16::from_le_bytes(replacement[2..4].try_into()?);
            ensure!(
                matches!(format,0..=4|9..=22|37..=40|45..=49) || format_ids.contains(&format),
                "XF references unsupported/missing number format"
            );
            let old = u16::from_le_bytes(expected[4..6].try_into()?);
            let new = u16::from_le_bytes(replacement[4..6].try_into()?);
            ensure!(
                old & !3 == new & !3,
                "XF inheritance/type/prefix changes require separate support"
            );
            ensure!(
                (replacement[6] >> 4) & 7 <= 4 && (replacement[7] <= 180 || replacement[7] == 255),
                "invalid XF alignment/rotation"
            );
        }
        after[p..p + replacement.len()].copy_from_slice(replacement);
    }
    if let Some(&&(_, off, _)) = crcs.first() {
        let crc = xf_checksum(&after, &xfs);
        after[off + 20..off + 24].copy_from_slice(&crc.to_le_bytes());
    }
    write_same_length_copy(input, output, &before, &after)
}

// MS-OSHARED 2.4.3: non-reflected polynomial 0xAF, initial zero.
// Cross-checked against all XF payloads of three Excel-authored workbooks.
fn xf_checksum(stream: &[u8], records: &[&(u16, usize, usize)]) -> u32 {
    let mut crc = 0u32;
    for &&(_, off, len) in records {
        for &byte in &stream[off + 4..off + 4 + len] {
            crc ^= u32::from(byte) << 24;
            for _ in 0..8 {
                crc = (crc << 1) ^ if crc & 0x80000000 != 0 { 0xaf } else { 0 };
            }
        }
    }
    crc
}
