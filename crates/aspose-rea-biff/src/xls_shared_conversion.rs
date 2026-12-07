//! Independent shared-formula binding and RefN/AreaN expansion.
//!
//! The temporary in-memory CFB is a formula-text reader adapter, never a
//! deliverable XLS or writeback path. Source bytes are not modified. Normal
//! expression grammar is decoded by the pinned public Calamine Reader API.
use crate::{
    biff_records, direct_child, element_prefix, escape_text, escape_xstring, find_cell, part_text,
    CellCoord, XlsxEditor,
};
use anyhow::{bail, ensure, Context, Result};
use calamine::{Reader, Xls};
use roxmltree::Document;
use std::{
    collections::{BTreeMap, BTreeSet},
    io::{Cursor, Seek, SeekFrom, Write},
    path::Path,
};

type Position = (u16, u16);
#[derive(Debug)]
pub(crate) struct Group {
    sheet: String,
    anchor: Position,
    area: [u16; 4],
    tokens: Vec<u8>,
    members: BTreeSet<Position>,
}
#[derive(Default)]
pub(crate) struct SharedFormulas {
    groups: Vec<Group>,
    pub formulas: BTreeMap<String, BTreeMap<(u32, u32), String>>,
}
fn word(raw: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([raw[at], raw[at + 1]])
}
fn located(row: u16, col: u16, cell: Position) -> Result<(u16, u16)> {
    let offset = ((col << 2) as i16) >> 2;
    ensure!(
        (-255..=255).contains(&offset) && (col & 0x4000 != 0 || offset >= 0),
        "invalid ColRelNegU offset/index"
    );
    let r = if col & 0x8000 != 0 {
        cell.0.wrapping_add(row)
    } else {
        row
    };
    let c = if col & 0x4000 != 0 {
        let sum = i32::from(cell.1) + i32::from(offset);
        // DYNAMIC: the 54-case fixed-reference grid uses the XLSX boundary
        // for negative underflow, but the BIFF8 boundary for positive wrap.
        // This is reference policy, separately reported from MS-XLS geometry.
        if sum < 0 {
            (sum + 16384) as u16
        } else {
            (sum as u16) & 255
        }
    } else {
        col & 255
    };
    Ok((r, (col & 0xc000) | c))
}
fn expand(tokens: &[u8], cell: Position) -> Result<Vec<u8>> {
    let mut result = tokens.to_vec();
    let mut p = 0;
    while p < tokens.len() {
        let t = tokens[p];
        let kind = if (0x20..=0x7f).contains(&t) {
            (t & 31) | 0x20
        } else {
            t
        };
        let n = match kind {
            0x03..=0x0e | 0x12..=0x16 => 1,
            0x17 => {
                ensure!(p + 3 <= tokens.len(), "truncated shared PtgStr");
                3 + usize::from(tokens[p + 1]) * (1 + usize::from(tokens[p + 2] & 1))
            }
            0x19 => {
                ensure!(p + 4 <= tokens.len(), "truncated shared PtgAttr");
                if tokens[p + 1] & 4 != 0 {
                    4 + 2 * (usize::from(word(tokens, p + 2)) + 1)
                } else {
                    4
                }
            }
            0x1c | 0x1d => 2,
            0x1e | 0x21 => 3,
            0x1f | 0x25 | 0x2d => 9,
            0x22 => 4,
            0x23 | 0x24 | 0x2c => 5,
            _ => bail!("unqualified shared-formula token {t:#x}"),
        };
        ensure!(
            p + n <= tokens.len(),
            "truncated shared formula token {t:#x}"
        );
        if kind == 0x2c {
            let (r, c) = located(word(tokens, p + 1), word(tokens, p + 3), cell)?;
            result[p] = t - 8;
            result[p + 1..p + 3].copy_from_slice(&r.to_le_bytes());
            result[p + 3..p + 5].copy_from_slice(&c.to_le_bytes());
        } else if kind == 0x2d {
            for (rpos, cpos) in [(p + 1, p + 5), (p + 3, p + 7)] {
                let (r, c) = located(word(tokens, rpos), word(tokens, cpos), cell)?;
                result[rpos..rpos + 2].copy_from_slice(&r.to_le_bytes());
                result[cpos..cpos + 2].copy_from_slice(&c.to_le_bytes());
            }
            result[p] = t - 8;
        } else if kind == 0x24 {
            ensure!(
                word(tokens, p + 3) & 0xc000 == 0 && word(tokens, p + 3) < 256,
                "relative PtgRef in shared formula must use RefN"
            );
        } else if kind == 0x25 {
            ensure!(
                [p + 5, p + 7].iter().all(|at| word(tokens, *at) < 256),
                "relative PtgArea in shared formula must use AreaN"
            );
        }
        p += n;
    }
    Ok(result)
}
fn record(out: &mut Vec<u8>, id: u16, raw: &[u8]) -> Result<()> {
    ensure!(raw.len() <= 8224, "expanded formula record too long");
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&u16::try_from(raw.len())?.to_le_bytes());
    out.extend_from_slice(raw);
    Ok(())
}
fn reference(row: u16, col: u16) -> String {
    format!(
        "{}{}{}{}",
        if col & 0x4000 == 0 { "$" } else { "" },
        CellCoord::column_name(u32::from(col & 0x3fff) + 1),
        if col & 0x8000 == 0 { "$" } else { "" },
        u32::from(row) + 1
    )
}
fn reader_symbols(
    tokens: &[u8],
    first_index: usize,
    prefix: &str,
    names: &mut Vec<(String, String)>,
) -> Result<Vec<u8>> {
    let mut p = 0;
    let mut out = Vec::new();
    // expand() already validates the entire token sequence. Symbol operands
    // avoid the pinned reader's u16 row+1 overflow at row 65535. The source
    // geometry and $ flags are rendered independently above, not by Calamine.
    while p < tokens.len() {
        let t = tokens[p];
        let kind = if t >= 0x20 { (t & 31) | 0x20 } else { t };
        let n = match kind {
            0x03..=0x0e | 0x12..=0x16 => 1,
            0x17 => 3 + usize::from(tokens[p + 1]) * (1 + usize::from(tokens[p + 2] & 1)),
            0x19 => {
                if tokens[p + 1] & 4 != 0 {
                    4 + 2 * (usize::from(word(tokens, p + 2)) + 1)
                } else {
                    4
                }
            }
            0x1c | 0x1d => 2,
            0x1e | 0x21 => 3,
            0x1f | 0x25 => 9,
            0x22 => 4,
            0x23 | 0x24 => 5,
            _ => bail!("unqualified reader symbol token"),
        };
        if matches!(kind, 0x24 | 0x25) {
            let value = if kind == 0x24 {
                reference(word(tokens, p + 1), word(tokens, p + 3))
            } else {
                format!(
                    "{}:{}",
                    reference(word(tokens, p + 1), word(tokens, p + 5)),
                    reference(word(tokens, p + 3), word(tokens, p + 7))
                )
            };
            let name = format!("{prefix}{}", names.len());
            let index = u32::try_from(first_index + names.len() + 1)?;
            names.push((name, value));
            out.push((t & 0x60) | 3);
            out.extend_from_slice(&index.to_le_bytes());
            // Keep each Area's nine bytes and all existing Attr jump offsets.
            // AttrSemi is non-displaying; it affects only this reader adapter.
            if kind == 0x25 {
                out.extend_from_slice(&[0x19, 1, 0, 0]);
            }
        } else if matches!(kind, 0x0c | 0x0d) {
            // MS-XLS PtgGe=0x0C and PtgGt=0x0D. The pinned public reader
            // renders those two opcodes in reverse. Adapt only the opcode
            // in this private reader stream, never source/cache bytes or
            // rendered text. Token sizes, Attr jumps and literals stay intact.
            out.push(if kind == 0x0c { 0x0d } else { 0x0c });
        } else if crate::xls_3d_formula::is_display_return(&tokens[p..p + n]) {
            // Keep Attr jump offsets intact. AttrSemi is non-displaying,
            // and this token is used only in the private reader copy.
            out.extend_from_slice(&[0x19, 1, 0, 0]);
        } else {
            out.extend_from_slice(&tokens[p..p + n]);
        }
        p += n;
    }
    Ok(out)
}
fn resolve_symbols(text: &str, names: &BTreeMap<String, String>) -> String {
    let mut out = String::new();
    let mut token = String::new();
    let mut quoted = false;
    for ch in text.chars() {
        if !quoted && (ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\')) {
            token.push(ch);
            continue;
        }
        if !token.is_empty() {
            out.push_str(names.get(&token).unwrap_or(&token));
            token.clear();
        }
        out.push(ch);
        if ch == '"' {
            quoted = !quoted;
        }
    }
    if !token.is_empty() {
        out.push_str(names.get(&token).unwrap_or(&token));
    }
    out
}
impl SharedFormulas {
    pub fn counts(&self) -> (usize, usize) {
        (
            self.groups.len(),
            self.groups.iter().map(|g| g.members.len()).sum(),
        )
    }
    pub fn prepare(input: &Path, arrays: &crate::xls_array_conversion::Arrays) -> Result<Self> {
        let original = biff_records::read_workbook_stream(input)?;
        let listing = biff_records::list_sheet_records(&original)?;
        let mut groups = Vec::new();
        for (sheet, rs) in listing.iter().skip(1) {
            ensure!(
                !rs.iter().any(|r| r.0 == 0x236),
                "data-table formula conversion remains pending; refusing silent formula loss"
            );
            for (i, &(id, off, len)) in rs.iter().enumerate() {
                if id != 0x4bc {
                    continue;
                }
                let raw = &original[off + 4..off + 4 + len];
                ensure!(len >= 11, "truncated ShrFmla");
                let (prior, at, size) =
                    *rs.get(i.wrapping_sub(1)).context("ShrFmla has no anchor")?;
                ensure!(
                    prior == 6 && size >= 27,
                    "ShrFmla must follow anchor FORMULA"
                );
                let f = &original[at + 4..at + 4 + size];
                let anchor = (word(f, 0), word(f, 2));
                ensure!(
                    word(f, 14) & 8 != 0
                        && word(f, 20) == 5
                        && f[22] == 1
                        && (word(f, 23), word(f, 25)) == anchor,
                    "invalid shared anchor PtgExp/flags"
                );
                let area = [
                    word(raw, 0),
                    word(raw, 2),
                    u16::from(raw[4]),
                    u16::from(raw[5]),
                ];
                ensure!(
                    area[0] <= area[1]
                        && area[2] <= area[3]
                        && (area[0]..=area[1]).contains(&anchor.0)
                        && (area[2]..=area[3]).contains(&anchor.1),
                    "shared anchor/range invalid"
                );
                let n = usize::from(word(raw, 8));
                ensure!(
                    n > 0 && len == 10 + n,
                    "shared rgce/ancillary data length invalid"
                );
                ensure!(
                    !groups
                        .iter()
                        .any(|g: &Group| g.sheet == *sheet && g.anchor == anchor),
                    "duplicate shared anchor"
                );
                let mut members = BTreeSet::new();
                for &(rid, o, size) in rs {
                    if rid != 6 {
                        continue;
                    }
                    let f = &original[o + 4..o + 4 + size];
                    ensure!(size >= 22, "truncated FORMULA");
                    if word(f, 14) & 8 == 0 {
                        continue;
                    }
                    ensure!(
                        size == 27 && word(f, 20) == 5 && f[22] == 1,
                        "shared FORMULA must contain one PtgExp"
                    );
                    if (word(f, 23), word(f, 25)) != anchor {
                        continue;
                    }
                    let cell = (word(f, 0), word(f, 2));
                    ensure!(
                        (area[0]..=area[1]).contains(&cell.0)
                            && (area[2]..=area[3]).contains(&cell.1),
                        "shared member outside range"
                    );
                    ensure!(members.insert(cell), "duplicate shared formula cell");
                }
                // Some BIFF8 producers leave cUse at zero even when FORMULA
                // records explicitly bind to this anchor. Use those records
                // for membership, with the range and uniqueness checks above.
                ensure!(
                    raw[7] == 0 || members.len() == usize::from(raw[7]),
                    "shared cUse mismatch"
                );
                expand(&raw[10..], anchor)?;
                groups.push(Group {
                    sheet: sheet.clone(),
                    anchor,
                    area,
                    tokens: raw[10..].to_vec(),
                    members,
                });
            }
            for &(id, off, len) in rs {
                if id == 6 {
                    ensure!(len >= 22, "truncated FORMULA");
                    let f = &original[off + 4..off + 4 + len];
                    if word(f, 14) & 8 != 0 {
                        let cell = (word(f, 0), word(f, 2));
                        ensure!(
                            groups
                                .iter()
                                .filter(|g| g.sheet == *sheet && g.members.contains(&cell))
                                .count()
                                == 1,
                            "unbound/ambiguous shared FORMULA"
                        );
                    } else {
                        ensure!(
                            len < 23
                                || !matches!(f[22], 1 | 2)
                                || (f[22] == 1
                                    && arrays.contains(
                                        sheet,
                                        u32::from(word(f, 0)),
                                        u32::from(word(f, 2))
                                    )),
                            "unresolved array/data-table formula binding; refusing silent formula loss"
                        );
                    }
                }
            }
        }
        if groups.is_empty() {
            return Ok(Self::default());
        }
        // This scratch stream is consumed solely by the public formula reader.
        // Optional INDEX/DBCELL are omitted; original value/cache/style reads
        // still come from the unmodified source reader in xls_conversion.
        let mut virtual_sheets = Vec::new();
        let first_index = listing[0].1.iter().filter(|r| r.0 == 0x18).count();
        let mut prefix = "__RTSharedRef_".to_owned();
        loop {
            let wide = prefix
                .encode_utf16()
                .flat_map(u16::to_le_bytes)
                .collect::<Vec<_>>();
            if !original
                .windows(prefix.len())
                .any(|w| w == prefix.as_bytes())
                && !original.windows(wide.len()).any(|w| w == wide)
            {
                break;
            }
            prefix.push('_');
        }
        let mut symbols = Vec::new();
        for (sheet, rs) in listing.iter().skip(1) {
            let mut bytes = Vec::new();
            for &(id, off, len) in rs {
                if matches!(id, 0x4bc | 0x20b | 0xd7) {
                    continue;
                }
                let mut raw = original[off + 4..off + 4 + len].to_vec();
                if id == 6 && raw.len() >= 22 && word(&raw, 14) & 8 != 0 {
                    let cell = (word(&raw, 0), word(&raw, 2));
                    let g = groups
                        .iter()
                        .find(|g| g.sheet == *sheet && g.members.contains(&cell))
                        .context("missing shared group")?;
                    let tokens = if cell == g.anchor {
                        reader_symbols(
                            &expand(&g.tokens, cell)?,
                            first_index,
                            &prefix,
                            &mut symbols,
                        )?
                    } else {
                        vec![0x1e, 0, 0]
                    };
                    let flags = word(&raw, 14) & !8;
                    raw.truncate(22);
                    raw[14..16].copy_from_slice(&flags.to_le_bytes());
                    raw[20..22].copy_from_slice(&u16::try_from(tokens.len())?.to_le_bytes());
                    raw.extend_from_slice(&tokens);
                }
                record(&mut bytes, id, &raw)?;
            }
            virtual_sheets.push(bytes);
        }
        let mut bytes = Vec::new();
        let mut sheet_index = 0;
        let mut extra_names = Vec::new();
        for (name, _) in &symbols {
            let mut raw = vec![0; 14];
            raw[3] = u8::try_from(name.len())?;
            raw[4..6].copy_from_slice(&3u16.to_le_bytes());
            raw.push(0);
            raw.extend_from_slice(name.as_bytes());
            raw.extend_from_slice(&[0x1e, 0, 0]);
            record(&mut extra_names, 0x18, &raw)?;
        }
        let global_size: usize =
            listing[0].1.iter().map(|r| r.2 + 4).sum::<usize>() + extra_names.len();
        let mut start = global_size;
        let old_to_new: BTreeMap<_, _> = listing
            .iter()
            .skip(1)
            .zip(&virtual_sheets)
            .map(|((_, rs), data)| {
                let pair = (rs[0].1, start);
                start += data.len();
                pair
            })
            .collect();
        for &(id, off, len) in &listing[0].1 {
            if id == 0x0a {
                bytes.extend_from_slice(&extra_names);
            }
            let mut raw = original[off + 4..off + 4 + len].to_vec();
            if id == 0x85 {
                ensure!(len >= 4, "truncated BOUNDSHEET");
                let old = u32::from_le_bytes(raw[..4].try_into()?) as usize;
                raw[..4].copy_from_slice(
                    &u32::try_from(*old_to_new.get(&old).context("unbound BOUNDSHEET")?)?
                        .to_le_bytes(),
                );
                sheet_index += 1;
            }
            record(&mut bytes, id, &raw)?;
        }
        ensure!(
            sheet_index == virtual_sheets.len(),
            "sheet mapping mismatch"
        );
        for data in virtual_sheets {
            bytes.extend_from_slice(&data)
        }
        let mut container = cfb::CompoundFile::open(Cursor::new(std::fs::read(input)?))?;
        let name = if container.exists("Workbook") {
            "Workbook"
        } else {
            "Book"
        };
        {
            let mut stream = container.open_stream(name)?;
            stream.set_len(bytes.len() as u64)?;
            stream.seek(SeekFrom::Start(0))?;
            stream.write_all(&bytes)?;
        }
        let mut cursor = container.into_inner();
        cursor.set_position(0);
        let mut reader = Xls::new(cursor)?;
        let mut formulas = BTreeMap::new();
        let symbols: BTreeMap<_, _> = symbols.into_iter().collect();
        for sheet in groups.iter().map(|g| &g.sheet).collect::<BTreeSet<_>>() {
            let decoded = reader.worksheet_formula(sheet)?;
            for group in groups.iter().filter(|g| g.sheet == *sheet) {
                for &(row, col) in &group.members {
                    let text = decoded
                        .get_value((u32::from(row), u32::from(col)))
                        .context("shared formula text absent")?;
                    ensure!(
                        !text.is_empty() && !text.contains("{Ptg"),
                        "shared formula cannot be decoded faithfully"
                    );
                    formulas
                        .entry(group.sheet.clone())
                        .or_insert_with(BTreeMap::new)
                        .insert(
                            (u32::from(row), u32::from(col)),
                            resolve_symbols(text, &symbols),
                        );
                }
            }
        }
        Ok(Self { groups, formulas })
    }
    pub fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        let mut sheets: BTreeMap<&str, Vec<&Group>> = BTreeMap::new();
        for g in &self.groups {
            sheets.entry(&g.sheet).or_default().push(g)
        }
        for (sheet, mut groups) in sheets {
            groups.sort_by_key(|g| g.anchor);
            let part = editor.sheet(sheet)?.part.clone();
            let xml = part_text(&editor.parts, &part)?;
            let doc = Document::parse(&xml)?;
            let mut edits = Vec::new();
            for (si, g) in groups.iter().enumerate() {
                for &(row, col) in &g.members {
                    let coord = CellCoord {
                        row: u32::from(row) + 1,
                        col: u32::from(col) + 1,
                    };
                    let c = find_cell(&doc, coord).context("shared output cell missing")?;
                    let f = direct_child(c, "f").context("shared output formula missing")?;
                    let p = element_prefix(&xml, f)?;
                    let p = if p.is_empty() { p } else { format!("{p}:") };
                    let anchor = g.anchor == (row, col);
                    let markup = if anchor {
                        let first = format!(
                            "{}{}",
                            CellCoord::column_name(u32::from(g.area[2]) + 1),
                            u32::from(g.area[0]) + 1
                        );
                        let last = format!(
                            "{}{}",
                            CellCoord::column_name(u32::from(g.area[3]) + 1),
                            u32::from(g.area[1]) + 1
                        );
                        let area = if first == last {
                            first
                        } else {
                            format!("{first}:{last}")
                        };
                        let text = &self.formulas[sheet][&(u32::from(row), u32::from(col))];
                        format!(
                            "<{p}f t=\"shared\" si=\"{si}\" ref=\"{area}\">{}</{p}f>",
                            escape_text(&escape_xstring(text))
                        )
                    } else {
                        format!("<{p}f t=\"shared\" si=\"{si}\"/>")
                    };
                    edits.push((f.range(), markup));
                }
            }
            edits.sort_by_key(|e| e.0.start);
            ensure!(
                edits.windows(2).all(|w| w[0].0.end <= w[1].0.start),
                "overlapping shared output edits"
            );
            let mut revised = xml;
            for (range, markup) in edits.into_iter().rev() {
                revised.replace_range(range, &markup);
            }
            editor.set_part_text(&part, &revised)?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::{expand, reader_symbols};

    #[test]
    fn comparison_reader_adapter_keeps_literal_payload_and_source_unchanged() {
        // Two PtgStr operands carry 0C/0D bytes in both UTF-16 and compressed
        // payloads. Only the final comparison is an opcode to adapt.
        for (source_opcode, reader_opcode) in [(0x0c, 0x0d), (0x0d, 0x0c)] {
            let source = [
                0x17,
                2,
                1,
                0x0c,
                1,
                0x0d,
                1,
                0x17,
                2,
                0,
                0x0c,
                0x0d,
                source_opcode,
            ];
            let original = source;
            let expanded = expand(&source, (0, 0)).unwrap();
            let mut names = Vec::new();
            let adapted = reader_symbols(&expanded, 0, "__test_", &mut names).unwrap();
            assert_eq!(source, original);
            assert_eq!(expanded, source);
            assert!(names.is_empty());
            assert_eq!(adapted.len(), source.len());
            assert_eq!(&adapted[..12], &source[..12]);
            assert_eq!(adapted[12], reader_opcode);
        }
    }
}
