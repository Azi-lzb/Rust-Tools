//! Guarded scalar FORMULA rgce/cache replacement, with row-block relocation.
use crate::{
    biff_records::{list_sheet_records, read_workbook_stream},
    xls_strings::{record, relocate, write_resized, Replacement},
};
use anyhow::{ensure, Context, Result};
use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
};
#[derive(Clone, Debug)]
pub struct FormulaEdit {
    pub sheet: String,
    pub row: u16,
    pub col: u16,
    pub expected_rgce: Vec<u8>,
    pub rgce: Vec<u8>,
    pub cached: f64,
}
/// Explicit typed cache; boolean/error bytes are grounded in the special-cache COM fixture.
#[derive(Clone, Debug, PartialEq)]
pub enum FormulaCache {
    Number(f64),
    Boolean(bool),
    Error(u8),
    Text(String),
}
#[derive(Clone, Debug)]
pub struct TypedFormulaEdit {
    pub sheet: String,
    pub row: u16,
    pub col: u16,
    pub expected_rgce: Vec<u8>,
    pub rgce: Vec<u8>,
    pub cached: FormulaCache,
}
impl FormulaCache {
    fn bytes(&self) -> [u8; 8] {
        match self {
            Self::Number(n) => n.to_le_bytes(),
            Self::Boolean(v) => [1, 0, u8::from(*v), 0, 0, 0, 255, 255],
            Self::Error(e) => [2, 0, *e, 0, 0, 0, 255, 255],
            Self::Text(text) => [if text.is_empty() { 3 } else { 0 }, 0, 0, 0, 0, 0, 255, 255],
        }
    }
}
fn decode_text(bytes: &[u8], units: usize, wide: u8) -> Result<String> {
    ensure!(
        wide <= 1 && bytes.len() == units * (usize::from(wide) + 1),
        "unsupported/truncated Unicode string encoding"
    );
    if wide == 0 {
        Ok(bytes.iter().map(|b| char::from(*b)).collect())
    } else {
        let units: Vec<u16> = bytes
            .chunks_exact(2)
            .map(|b| u16::from_le_bytes([b[0], b[1]]))
            .collect();
        String::from_utf16(&units).context("invalid UTF-16 literal")
    }
}
fn cache_string(text: &str) -> Result<Vec<u8>> {
    let units: Vec<u16> = text.encode_utf16().collect();
    ensure!(
        !units.is_empty() && units.len() <= 255,
        "only observed short STRING caches supported"
    );
    let wide = units.iter().any(|u| *u > 255);
    let mut bytes = u16::try_from(units.len())?.to_le_bytes().to_vec();
    bytes.push(u8::from(wide));
    for unit in units {
        if wide {
            bytes.extend_from_slice(&unit.to_le_bytes());
        } else {
            bytes.push(u8::try_from(unit)?);
        }
    }
    record(0x207, &bytes)
}
fn replacement_cache(tokens: &[u8], cells: &BTreeMap<(u16, u16), f64>) -> Result<FormulaCache> {
    if tokens.first() == Some(&0x17) {
        ensure!(tokens.len() >= 3, "truncated PtgStr");
        return Ok(FormulaCache::Text(decode_text(
            &tokens[3..],
            usize::from(tokens[1]),
            tokens[2],
        )?));
    }
    Ok(match tokens {
        [0x1d, v @ 0..=1] => FormulaCache::Boolean(*v != 0),
        [0x1c, e @ (7 | 42)] => FormulaCache::Error(*e),
        // Excel serialized the observed literal #REF! as PtgRefErrV, not PtgErr.
        [0x4a, 0, 0, 0, 0] => FormulaCache::Error(23),
        _ => FormulaCache::Number(scalar(tokens, cells)?),
    })
}
/// Literal inputs only: referenced formula caches, blanks and nonnumeric cells
/// are deliberately absent, so no stale/dependent formula result is consumed.
fn numeric_literals(
    stream: &[u8],
    records: &[(u16, usize, usize)],
) -> Result<BTreeMap<(u16, u16), f64>> {
    fn rk(bits: u32) -> f64 {
        let n = if bits & 2 != 0 {
            f64::from((bits as i32) >> 2)
        } else {
            f64::from_bits(u64::from(bits & !3) << 32)
        };
        n / if bits & 1 != 0 { 100.0 } else { 1.0 }
    }
    let mut cells = BTreeMap::new();
    for &(id, off, len) in records {
        if !matches!(id, 0x203 | 0x27e | 0xbd) {
            continue;
        }
        let p = &stream[off + 4..off + 4 + len];
        ensure!(len >= 4, "truncated numeric literal");
        let row = u16::from_le_bytes(p[..2].try_into()?);
        let first = u16::from_le_bytes(p[2..4].try_into()?);
        let values = match id {
            0x203 => {
                ensure!(len == 14, "invalid NUMBER");
                vec![f64::from_le_bytes(p[6..14].try_into()?)]
            }
            0x27e => {
                ensure!(len == 10, "invalid RK");
                vec![rk(u32::from_le_bytes(p[6..10].try_into()?))]
            }
            _ => {
                ensure!(len >= 18, "invalid MULRK");
                let last = u16::from_le_bytes(p[len - 2..].try_into()?);
                ensure!(first < last && last < 256, "invalid MULRK columns");
                let count = usize::from(last - first + 1);
                ensure!(len == 6 + 6 * count, "invalid MULRK length");
                (0..count)
                    .map(|i| {
                        rk(u32::from_le_bytes(
                            p[6 + 6 * i..10 + 6 * i].try_into().unwrap(),
                        ))
                    })
                    .collect()
            }
        };
        for (i, value) in values.into_iter().enumerate() {
            let col = first
                .checked_add(u16::try_from(i)?)
                .context("literal column overflow")?;
            ensure!(
                col < 256 && value.is_finite(),
                "invalid/nonfinite numeric literal"
            );
            ensure!(
                cells.insert((row, col), value).is_none(),
                "duplicate numeric literal"
            );
        }
    }
    Ok(cells)
}
#[derive(Clone, Copy)]
enum Operand {
    Number(f64),
    Area(u16, u16, u16, u16),
}
impl Operand {
    fn number(self) -> Result<f64> {
        match self {
            Self::Number(n) => Ok(n),
            _ => anyhow::bail!("area requires SUM; implicit intersection unsupported"),
        }
    }
}
fn literal(
    cells: &BTreeMap<(u16, u16), f64>,
    row: u16,
    col: u16,
    budget: &mut usize,
) -> Result<f64> {
    *budget = budget
        .checked_sub(1)
        .context("numeric reference budget exceeded")?;
    cells.get(&(row,col)).copied().context("reference must target an existing numeric literal; formula/blank/text/boolean references unsupported")
}
fn sum(
    values: &mut Vec<Operand>,
    count: usize,
    cells: &BTreeMap<(u16, u16), f64>,
    budget: &mut usize,
) -> Result<()> {
    ensure!((1..=30).contains(&count), "invalid SUM argument count");
    ensure!(values.len() >= count, "SUM argument stack underflow");
    let mut total = 0.0;
    for value in values.drain(values.len() - count..) {
        match value {
            Operand::Number(n) => total += n,
            Operand::Area(r1, r2, c1, c2) => {
                for row in r1..=r2 {
                    for col in c1..=c2 {
                        total += literal(cells, row, col, budget)?;
                        ensure!(total.is_finite(), "nonfinite SUM intermediate");
                    }
                }
            }
        }
        ensure!(total.is_finite(), "nonfinite SUM intermediate");
    }
    values.push(Operand::Number(total));
    Ok(())
}
/// Same-sheet numeric literals, arithmetic and observed SUM forms. Not a
/// dependency engine: referenced FORMULA records are rejected rather than read.
fn scalar(tokens: &[u8], cells: &BTreeMap<(u16, u16), f64>) -> Result<f64> {
    let mut values = Vec::<Operand>::new();
    let mut p = 0;
    let mut budget = 1_000_000usize;
    while p < tokens.len() {
        let token = tokens[p];
        p += 1;
        match token {
            0x1e=>{ensure!(p+2<=tokens.len(),"truncated PtgInt");values.push(Operand::Number(f64::from(u16::from_le_bytes(tokens[p..p+2].try_into()?))));p+=2;},
            0x1f=>{ensure!(p+8<=tokens.len(),"truncated PtgNum");values.push(Operand::Number(f64::from_le_bytes(tokens[p..p+8].try_into()?)));p+=8;},
            3..=6=>{
                let b=values.pop().context("RPN stack underflow")?.number()?;
                let a=values.pop().context("RPN stack underflow")?.number()?;
                values.push(Operand::Number(match token {3=>a+b,4=>a-b,5=>a*b,_=>a/b}));
            },
            0x12..=0x15=>{
                let n=values.pop().context("RPN stack underflow")?.number()?;
                values.push(Operand::Number(match token {0x13=>-n,0x14=>n/100.0,_=>n}));
            },
            0x44=>{
                ensure!(p+4<=tokens.len(),"truncated PtgRef");
                let row=u16::from_le_bytes(tokens[p..p+2].try_into()?);
                let col=u16::from_le_bytes(tokens[p+2..p+4].try_into()?) & 0x3fff;
                ensure!(col<256,"invalid reference column");p+=4;
                values.push(Operand::Number(literal(cells,row,col,&mut budget)?));
            },
            0x25=>{
                ensure!(p+8<=tokens.len(),"truncated PtgArea");
                let r1=u16::from_le_bytes(tokens[p..p+2].try_into()?);
                let r2=u16::from_le_bytes(tokens[p+2..p+4].try_into()?);
                let c1=u16::from_le_bytes(tokens[p+4..p+6].try_into()?) & 0x3fff;
                let c2=u16::from_le_bytes(tokens[p+6..p+8].try_into()?) & 0x3fff;
                ensure!(r1<=r2 && c1<=c2 && c2<256,"invalid reference area");p+=8;
                values.push(Operand::Area(r1,r2,c1,c2));
            },
            0x19=>{
                ensure!(p+3<=tokens.len() && tokens[p]==0x10,"unsupported/truncated PtgAttr; only SUM observed");p+=3;
                sum(&mut values,1,cells,&mut budget)?;
            },
            0x42=>{
                ensure!(p+3<=tokens.len(),"truncated PtgFuncVar");
                let count=usize::from(tokens[p]);let function=u16::from_le_bytes(tokens[p+1..p+3].try_into()?);p+=3;
                ensure!(function==4,"unsupported function; only SUM verified");
                sum(&mut values,count,cells,&mut budget)?;
            },
            _=>anyhow::bail!("unsupported replacement Ptg {token:#x}; other references/functions/array ancillary data need separate evidence"),
        }
        ensure!(
            values.last().is_some_and(|v| match v {
                Operand::Number(n) => n.is_finite(),
                Operand::Area(..) => true,
            }),
            "nonfinite scalar intermediate"
        );
    }
    ensure!(values.len() == 1, "invalid scalar result stack");
    let value = values[0].number()?;
    ensure!(value.is_finite(), "nonfinite scalar result");
    Ok(value)
}
/// Backwards-compatible numeric API, using the same guarded typed implementation.
pub fn patch_formulas(input: &Path, output: &Path, edits: &[FormulaEdit]) -> Result<()> {
    let typed: Vec<_> = edits
        .iter()
        .map(|e| TypedFormulaEdit {
            sheet: e.sheet.clone(),
            row: e.row,
            col: e.col,
            expected_rgce: e.expected_rgce.clone(),
            rgce: e.rgce.clone(),
            cached: FormulaCache::Number(e.cached),
        })
        .collect();
    patch_typed_formulas(input, output, &typed)
}
/// Replaces existing unshared scalar FORMULA records, managing a short STRING
/// cache record when required. Long/continued STRING caches, rgcb and shared/array
/// formulas are refused. Literal typed caches and numeric arithmetic only;
/// Same-sheet numeric literal references and SUM are verified; this is not a dependency evaluator.
pub fn patch_typed_formulas(input: &Path, output: &Path, edits: &[TypedFormulaEdit]) -> Result<()> {
    ensure!(!edits.is_empty(), "no formula edits");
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
    for &(id, off, len) in gs {
        if id == 0x85 {
            ensure!(
                len >= 8 && before[off + 9] == 0,
                "only worksheet substreams supported"
            );
        }
    }
    let all: BTreeMap<usize, (u16, usize)> = listing
        .iter()
        .flat_map(|(_, rs)| rs.iter().map(|&(id, o, n)| (o, (id, n))))
        .collect();
    let mut seen = BTreeSet::new();
    let mut changes = Vec::new();
    let mut inputs = BTreeMap::new();
    for e in edits {
        ensure!(
            seen.insert((e.sheet.clone(), e.row, e.col)),
            "duplicate formula target"
        );
        ensure!(e.col < 256, "invalid BIFF8 column");
        let rs = &listing
            .iter()
            .skip(1)
            .find(|(name, _)| name == &e.sheet)
            .context("worksheet not found")?
            .1;
        if !inputs.contains_key(&e.sheet) {
            inputs.insert(e.sheet.clone(), numeric_literals(&before, rs)?);
        }
        let result = replacement_cache(&e.rgce, &inputs[&e.sheet])?;
        let matches_cache = match (&e.cached, &result) {
            (FormulaCache::Number(value), FormulaCache::Number(expected)) => {
                value.is_finite() && (value - expected).abs() <= expected.abs().max(1.0) * 1e-12
            }
            (actual, expected) => actual == expected,
        };
        ensure!(matches_cache, "cache does not match scalar rgce");
        let matches: Vec<_> = rs
            .iter()
            .filter(|&&(id, o, n)| {
                id == 6
                    && n >= 6
                    && before[o + 4..o + 6] == e.row.to_le_bytes()
                    && before[o + 6..o + 8] == e.col.to_le_bytes()
            })
            .collect();
        ensure!(matches.len() == 1, "expected one FORMULA target");
        let &(_, off, len) = matches[0];
        let p = off + 4;
        ensure!(len >= 22, "truncated FORMULA");
        let old = &before[p..p + len];
        let cce = u16::from_le_bytes(old[20..22].try_into()?) as usize;
        ensure!(
            cce > 0 && len == 22 + cce && old[22..] == e.expected_rgce,
            "FORMULA rgce preimage/ancillary data mismatch"
        );
        ensure!(
            u16::from_le_bytes(old[14..16].try_into()?) & 8 == 0 && !matches!(old[22], 1 | 2),
            "shared/array/table formula unsupported"
        );
        if old[12..14] == [255, 255] {
            ensure!(
                matches!((old[6], old[8]), (0 | 3, _) | (1, 0 | 1) | (2, 7 | 23 | 42)),
                "unknown source formula cache unsupported"
            );
        }
        let index = rs
            .iter()
            .position(|(_, o, _)| *o == off)
            .context("formula index")?;
        let next = rs.get(index + 1);
        let mut end = off + 4 + len;
        if old[12..14] == [255, 255] && old[6] == 0 {
            let &(id, string_off, string_len) = next.context("missing STRING cache record")?;
            ensure!(
                id == 0x207 && string_off == end && string_len >= 3,
                "missing/truncated STRING cache record"
            );
            let value = &before[string_off + 4..string_off + 4 + string_len];
            let units = usize::from(u16::from_le_bytes(value[..2].try_into()?));
            ensure!(
                units > 0 && units <= 255,
                "only observed short source STRING caches supported"
            );
            decode_text(&value[3..], units, value[2])?;
            ensure!(
                rs.get(index + 2).map(|r| r.0) != Some(0x3c),
                "source STRING CONTINUE unsupported"
            );
            end = string_off + 4 + string_len;
        } else {
            ensure!(
                next.map(|r| r.0) != Some(0x207),
                "unexpected STRING after non-string cache"
            );
        }
        let mut data = old[..22].to_vec();
        data[6..14].copy_from_slice(&e.cached.bytes());
        data[16..20].fill(0);
        data[20..22].copy_from_slice(&u16::try_from(e.rgce.len())?.to_le_bytes());
        data.extend_from_slice(&e.rgce);
        let mut encoded = record(6, &data)?;
        if let FormulaCache::Text(text) = &e.cached {
            if !text.is_empty() {
                encoded.extend(cache_string(text)?);
            }
        }
        changes.push(Replacement {
            start: off,
            end,
            data: encoded,
        });
    }
    changes.sort_by_key(|c| c.start);
    ensure!(
        changes.windows(2).all(|w| w[0].end <= w[1].start),
        "overlapping formula edits"
    );
    let mut patched = before.clone();
    for &(id, off, _) in gs {
        if id == 0x85 {
            let p = off + 4;
            let old = u32::from_le_bytes(before[p..p + 4].try_into()?) as usize;
            ensure!(
                all.get(&old).map(|x| x.0) == Some(0x809),
                "BOUNDSHEET target is not BOF"
            );
            patched[p..p + 4]
                .copy_from_slice(&u32::try_from(relocate(old, &changes)?)?.to_le_bytes());
        }
    }
    for (_, rs) in listing.iter().skip(1) {
        for &(id, off, len) in rs {
            let p = off + 4;
            if id == 0x20b {
                ensure!(len >= 16 && (len - 16) % 4 == 0, "invalid INDEX");
                for field in (12..len).step_by(4) {
                    let old =
                        u32::from_le_bytes(before[p + field..p + field + 4].try_into()?) as usize;
                    if old == 0 {
                        continue;
                    }
                    ensure!(
                        all.get(&old).map(|x| x.0) == Some(if field == 12 { 0x55 } else { 0xd7 }),
                        "invalid INDEX target"
                    );
                    patched[p + field..p + field + 4]
                        .copy_from_slice(&u32::try_from(relocate(old, &changes)?)?.to_le_bytes());
                }
            } else if id == 0xd7 {
                ensure!(len >= 4 && (len - 4) % 2 == 0, "invalid DBCell");
                let backward = u32::from_le_bytes(before[p..p + 4].try_into()?) as usize;
                if backward == 0 {
                    continue;
                }
                let row = off.checked_sub(backward).context("DBCell row underflow")?;
                let &(row_id, row_len) = all.get(&row).context("DBCell first row missing")?;
                ensure!(row_id == 0x208, "DBCell first row is not ROW");
                let new_off = relocate(off, &changes)?;
                let new_row = relocate(row, &changes)?;
                patched[p..p + 4].copy_from_slice(
                    &u32::try_from(
                        new_off
                            .checked_sub(new_row)
                            .context("negative row distance")?,
                    )?
                    .to_le_bytes(),
                );
                let mut previous = row + 4 + row_len;
                let mut new_previous = relocate(row, &changes)? + 4 + row_len;
                for field in (4..len).step_by(2) {
                    let cell = previous
                        + usize::from(u16::from_le_bytes(
                            before[p + field..p + field + 2].try_into()?,
                        ));
                    let &(cell_id, _) = all.get(&cell).context("DBCell cell target missing")?;
                    ensure!(
                        matches!(
                            cell_id,
                            6 | 0x203 | 0x27e | 0xfd | 0xbd | 0x205 | 0x201 | 0xbe
                        ),
                        "DBCell target is not CELL"
                    );
                    let new_cell = relocate(cell, &changes)?;
                    let distance = new_cell
                        .checked_sub(new_previous)
                        .context("negative cell distance")?;
                    patched[p + field..p + field + 2]
                        .copy_from_slice(&u16::try_from(distance)?.to_le_bytes());
                    previous = cell;
                    new_previous = new_cell;
                }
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
