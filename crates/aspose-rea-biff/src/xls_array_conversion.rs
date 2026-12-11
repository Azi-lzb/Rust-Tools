//! Legacy ARRAY/PtgExp bindings, independently decoded from MS-XLS bytes.
//!
//! Preserve the typed values already stored with BIFF8 array formulas.
//! Binding and cache preservation do not evaluate a formula.
use crate::{
    biff_records, element_prefix, escape_text, escape_xstring, find_cell,
    formula_cache_value_markup, part_text, xls_number_text::g17,
    xls_strings::read_formula_cache_string, CellCoord, CellValue, XlsxEditor,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Document;
use std::{
    collections::{BTreeMap, BTreeSet},
    fmt::Write,
    path::Path,
};

type Position = (u16, u16);
type Records = Vec<(u16, usize, usize)>;
#[derive(Debug)]
struct Group {
    sheet: String,
    area: [u16; 4],
    members: BTreeMap<Position, CellValue>,
    text: String,
}
#[derive(Default)]
pub(crate) struct Arrays {
    groups: Vec<Group>,
}

fn word(raw: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([raw[at], raw[at + 1]])
}
struct Bytes<'a> {
    raw: &'a [u8],
    at: usize,
}
impl<'a> Bytes<'a> {
    fn take(&mut self, n: usize) -> Result<&'a [u8]> {
        let end = self
            .at
            .checked_add(n)
            .context("array operand length overflow")?;
        let result = self
            .raw
            .get(self.at..end)
            .context("truncated array operand")?;
        self.at = end;
        Ok(result)
    }
    fn byte(&mut self) -> Result<u8> {
        Ok(self.take(1)?[0])
    }
    fn word(&mut self) -> Result<u16> {
        Ok(word(self.take(2)?, 0))
    }
    fn string(&mut self, n: usize) -> Result<String> {
        let flags = self.byte()?;
        ensure!(flags <= 1, "UNKNOWN: array string flags {flags:#x}");
        let bytes = self.take(n * (1 + usize::from(flags)))?;
        if flags == 0 {
            Ok(bytes.iter().map(|b| char::from(*b)).collect())
        } else {
            Ok(String::from_utf16(
                &bytes
                    .chunks_exact(2)
                    .map(|s| word(s, 0))
                    .collect::<Vec<_>>(),
            )?)
        }
    }
}
fn reference(row: u16, col: u16) -> Result<String> {
    ensure!(col & 0x3fff < 256, "invalid BIFF8 array reference column");
    Ok(format!(
        "{}{}{}{}",
        if col & 0x4000 == 0 { "$" } else { "" },
        CellCoord::column_name(u32::from(col & 0x3fff) + 1),
        if col & 0x8000 == 0 { "$" } else { "" },
        u32::from(row) + 1
    ))
}
fn area(raw: &[u8]) -> Result<String> {
    Ok(format!(
        "{}:{}",
        reference(word(raw, 0), word(raw, 4))?,
        reference(word(raw, 2), word(raw, 6))?
    ))
}
fn number(raw: &[u8]) -> Result<String> {
    let n = f64::from_le_bytes(raw.try_into()?);
    ensure!(n.is_finite(), "UNKNOWN: nonfinite array constant");
    Ok(n.to_string())
}
fn error(code: u8) -> Result<&'static str> {
    Ok(match code {
        0 => "#NULL!",
        7 => "#DIV/0!",
        15 => "#VALUE!",
        23 => "#REF!",
        29 => "#NAME?",
        36 => "#NUM!",
        42 => "#N/A",
        _ => bail!("UNKNOWN: array error code {code:#x}"),
    })
}
fn constant(extra: &mut Bytes<'_>) -> Result<String> {
    let columns = usize::from(extra.byte()?) + 1;
    let rows = usize::from(extra.word()?) + 1;
    let mut result = String::from("{");
    for r in 0..rows {
        if r > 0 {
            result.push(';');
        }
        for c in 0..columns {
            if c > 0 {
                result.push(',');
            }
            let value = match extra.byte()? {
                1 => number(extra.take(8)?)?,
                2 => {
                    let n = usize::from(extra.word()?);
                    format!("\"{}\"", extra.string(n)?.replace('"', "\"\""))
                }
                4 => {
                    let raw = extra.take(8)?;
                    ensure!(raw[0] <= 1, "invalid array Boolean");
                    if raw[0] == 0 { "FALSE" } else { "TRUE" }.into()
                }
                16 => error(extra.take(8)?[0])?.into(),
                kind => bail!("UNKNOWN: unqualified SerAr kind {kind:#x}"),
            };
            result.push_str(&value);
        }
    }
    result.push('}');
    Ok(result)
}
struct Links {
    sheets: Vec<String>,
    books: Vec<bool>,
    xtis: Vec<(usize, i16, i16)>,
    names: Vec<Option<String>>,
    filter_selectors: BTreeSet<u32>,
}
impl Links {
    fn read(stream: &[u8], globals: &Records, sheets: Vec<String>) -> Result<Self> {
        let mut out = Self {
            sheets,
            books: Vec::new(),
            xtis: Vec::new(),
            names: Vec::new(),
            filter_selectors: BTreeSet::new(),
        };
        for &(id, off, n) in globals {
            let raw = &stream[off + 4..off + 4 + n];
            match id {
                0x1ae => {
                    ensure!(n >= 4, "truncated SupBook");
                    out.books.push(n == 4 && word(raw, 2) == 0x401);
                }
                0x17 => {
                    ensure!(
                        n >= 2 && n == 2 + usize::from(word(raw, 0)) * 6,
                        "UNKNOWN: split/truncated ExternSheet"
                    );
                    for r in raw[2..].chunks_exact(6) {
                        out.xtis.push((
                            usize::from(word(r, 0)),
                            word(r, 2) as i16,
                            word(r, 4) as i16,
                        ));
                    }
                }
                0x18 => {
                    ensure!(n >= 15, "truncated Lbl");
                    if word(raw, 0) == 0x000b
                        && raw[14] == 0
                        && crate::xls_shared_conversion::future_function_name(raw).as_deref()
                            == Some("_xlfn._xlws.FILTER")
                    {
                        out.filter_selectors
                            .insert(u32::try_from(out.names.len())? + 1);
                    }
                    let name = if word(raw, 0) & 0x20 != 0 {
                        None
                    } else {
                        Some(
                            Bytes {
                                raw: &raw[14..],
                                at: 0,
                            }
                            .string(usize::from(raw[3]))?,
                        )
                    };
                    out.names.push(name);
                }
                _ => {}
            }
        }
        Ok(out)
    }
    fn prefix(&self, index: u16) -> Result<String> {
        let &(book, first, last) = self
            .xtis
            .get(usize::from(index))
            .context("UNKNOWN: unbound array XTI")?;
        ensure!(
            self.books.get(book) == Some(&true) && first >= 0 && last == first,
            "UNKNOWN: external/multi-sheet array reference"
        );
        let name = self
            .sheets
            .get(first as usize)
            .context("array XTI sheet outside workbook")?;
        // DYNAMIC: this slice qualifies a quoted Unicode/space sheet operand.
        // Other name spellings remain explicit rather than guessed canonicalization.
        ensure!(
            name.chars().any(|c| !c.is_ascii_alphanumeric() && c != '_'),
            "UNKNOWN: array sheet-name quoting policy"
        );
        Ok(format!("'{}'!", name.replace('\'', "''")))
    }
}
struct Expr {
    text: String,
    precedence: u8,
}
fn operand(text: String) -> Expr {
    Expr {
        text,
        precedence: 255,
    }
}
fn expression(rgce: &[u8], rgcb: &[u8], links: &Links) -> Result<String> {
    // FILTER uses a global PtgName selector and a terminal User call with
    // three arguments. Evaluate the argument RPN without the selector so it
    // cannot be consumed by arithmetic or confused with a plain named range.
    let filter = rgce.len() >= 9
        && matches!(rgce[0], 0x23 | 0x43 | 0x63)
        && links
            .filter_selectors
            .contains(&u32::from_le_bytes(rgce[1..5].try_into()?))
        && matches!(rgce[rgce.len() - 4], 0x22 | 0x42 | 0x62)
        && rgce.ends_with(&[4, 0xff, 0]);
    let body = if filter {
        &rgce[5..rgce.len() - 4]
    } else {
        rgce
    };
    let mut code = Bytes { raw: body, at: 0 };
    let mut extra = Bytes { raw: rgcb, at: 0 };
    let mut stack: Vec<Expr> = Vec::new();
    while code.at < body.len() {
        let token = code.byte()?;
        let kind = if (0x20..=0x7f).contains(&token) {
            (token & 31) | 0x20
        } else {
            token
        };
        let value = match kind {
            0x03..=0x11 => {
                let right = stack.pop().context("array binary RHS absent")?;
                let left = stack.pop().context("array binary LHS absent")?;
                let (op, p) = match kind {
                    3 => ("+", 30),
                    4 => ("-", 30),
                    5 => ("*", 40),
                    6 => ("/", 40),
                    7 => ("^", 50),
                    8 => ("&", 20),
                    9 => ("<", 10),
                    10 => ("<=", 10),
                    11 => ("=", 10),
                    12 => (">=", 10),
                    13 => (">", 10),
                    14 => ("<>", 10),
                    15 => (" ", 70),
                    16 => (",", 60),
                    17 => (":", 80),
                    _ => unreachable!(),
                };
                let wrap = |e: Expr, right: bool| {
                    if e.precedence < p || (right && e.precedence == p) {
                        format!("({})", e.text)
                    } else {
                        e.text
                    }
                };
                stack.push(Expr {
                    text: format!("{}{}{}", wrap(left, false), op, wrap(right, true)),
                    precedence: p,
                });
                None
            }
            0x12..=0x15 => {
                let e = stack.pop().context("array unary operand absent")?;
                let text = match kind {
                    0x12 => format!("+{}", e.text),
                    0x13 => format!("-{}", e.text),
                    0x14 => format!("{}%", e.text),
                    _ => format!("({})", e.text),
                };
                stack.push(operand(text));
                None
            }
            0x16 => Some(String::new()),
            0x17 => {
                let n = usize::from(code.byte()?);
                Some(format!("\"{}\"", code.string(n)?.replace('"', "\"\"")))
            }
            0x19 => {
                let attr = code.byte()?;
                let n = code.word()?;
                match attr {
                    0x01 | 0x02 | 0x08 => {}
                    0x04 => {
                        code.take(2 * (usize::from(n) + 1))?;
                    }
                    0x10 => {
                        let e = stack.pop().context("array SUM operand absent")?;
                        stack.push(operand(format!("SUM({})", e.text)));
                    }
                    _ => bail!("UNKNOWN: unqualified array attribute {attr:#x}"),
                };
                None
            }
            0x1c => Some(error(code.byte()?)?.into()),
            0x1d => {
                let b = code.byte()?;
                ensure!(b <= 1, "invalid PtgBool");
                Some(if b == 0 { "FALSE" } else { "TRUE" }.into())
            }
            0x1e => Some(code.word()?.to_string()),
            0x1f => Some(number(code.take(8)?)?),
            0x20 => {
                code.take(7)?;
                Some(constant(&mut extra)?)
            }
            0x21 | 0x22 => {
                let argc = if kind == 0x22 {
                    Some(usize::from(code.byte()?))
                } else {
                    None
                };
                let id = code.word()?;
                let (name, n) = match (id, argc) {
                    (1, Some(3)) => ("IF", 3),
                    (4, Some(n)) => ("SUM", n),
                    (4, None) => ("SUM", 1),
                    _ => bail!("UNKNOWN: unqualified array function {id:#x}/{argc:?}"),
                };
                ensure!(stack.len() >= n, "array function stack underflow");
                let args = stack
                    .split_off(stack.len() - n)
                    .into_iter()
                    .map(|e| e.text)
                    .collect::<Vec<_>>();
                Some(format!("{name}({})", args.join(",")))
            }
            0x23 => {
                let index = u32::from_le_bytes(code.take(4)?.try_into()?);
                ensure!(
                    !links.filter_selectors.contains(&index),
                    "UNKNOWN: FILTER selector outside a qualified array call"
                );
                let index =
                    usize::try_from(index.checked_sub(1).context("invalid PtgName index")?)?;
                Some(
                    links
                        .names
                        .get(index)
                        .and_then(|n| n.as_ref())
                        .context("UNKNOWN: array name missing/builtin")?
                        .clone(),
                )
            }
            0x24 => {
                let r = code.word()?;
                let c = code.word()?;
                Some(reference(r, c)?)
            }
            0x25 => Some(area(code.take(8)?)?),
            0x3a => {
                let prefix = links.prefix(code.word()?)?;
                let r = code.word()?;
                let c = code.word()?;
                Some(format!("{prefix}{}", reference(r, c)?))
            }
            0x3b => {
                let prefix = links.prefix(code.word()?)?;
                Some(format!("{prefix}{}", area(code.take(8)?)?))
            }
            _ => bail!("UNKNOWN: unqualified ARRAY token {token:#x}"),
        };
        if let Some(text) = value {
            stack.push(operand(text));
        }
    }
    ensure!(
        extra.at == rgcb.len(),
        "UNKNOWN: unconsumed ARRAY ancillary data"
    );
    if filter {
        ensure!(
            stack.len() == 3,
            "UNKNOWN: unqualified ARRAY FILTER argument stack"
        );
        let arguments = stack.into_iter().map(|arg| arg.text).collect::<Vec<_>>();
        return Ok(format!("_xlfn._xlws.FILTER({})", arguments.join(",")));
    }
    ensure!(stack.len() == 1, "array expression stack is not singular");
    Ok(stack.pop().context("array expression absent")?.text)
}
fn read_member_cache(
    raw: &[u8],
    following: &[(u16, usize, usize)],
    stream: &[u8],
) -> Result<CellValue> {
    let kind = (raw[12..14] == [255, 255]).then_some(raw[6]);
    ensure!(
        following.first().is_some_and(|r| r.0 == 0x0207) == (kind == Some(0)),
        "UNKNOWN: ARRAY member FORMULA and STRING do not agree"
    );
    match kind {
        None => Ok(CellValue::Number(g17(f64::from_le_bytes(
            raw[6..14].try_into()?,
        ))?)),
        Some(0) => {
            let (_, at, size) = following[0];
            let mut parts = vec![&stream[at + 4..at + 4 + size]];
            parts.extend(
                following[1..]
                    .iter()
                    .take_while(|r| r.0 == 0x003c)
                    .map(|&(_, at, size)| &stream[at + 4..at + 4 + size]),
            );
            Ok(CellValue::Text(read_formula_cache_string(parts)?))
        }
        Some(1) => {
            ensure!(raw[8] <= 1, "invalid Boolean ARRAY member cache");
            Ok(CellValue::Boolean(raw[8] == 1))
        }
        Some(2) => Ok(CellValue::Error(error(raw[8])?.to_owned())),
        Some(3) => Ok(CellValue::Blank),
        Some(kind) => bail!("UNKNOWN: ARRAY member cache discriminator {kind:#x}"),
    }
}

impl Arrays {
    pub fn prepare(input: &Path) -> Result<Self> {
        let stream = biff_records::read_workbook_stream(input)?;
        let listing = biff_records::list_sheet_records(&stream)?;
        if !listing
            .iter()
            .skip(1)
            .any(|(_, rs)| rs.iter().any(|r| r.0 == 0x221))
        {
            return Ok(Self::default());
        }
        let links = Links::read(
            &stream,
            &listing[0].1,
            listing.iter().skip(1).map(|s| s.0.clone()).collect(),
        )?;
        let mut groups = Vec::new();
        for (sheet, rs) in listing.iter().skip(1) {
            for (i, &(id, off, n)) in rs.iter().enumerate() {
                if id != 0x221 {
                    continue;
                }
                let raw = &stream[off + 4..off + 4 + n];
                ensure!(n >= 14, "truncated ARRAY");
                let range = [
                    word(raw, 0),
                    word(raw, 2),
                    u16::from(raw[4]),
                    u16::from(raw[5]),
                ];
                ensure!(
                    range[0] <= range[1] && range[2] <= range[3],
                    "invalid ARRAY range"
                );
                ensure!(
                    word(raw, 6) & 1 == 0,
                    "UNKNOWN: ARRAY fAlwaysCalc output policy"
                );
                let anchor = (range[0], range[2]);
                let &(prior, at, size) =
                    rs.get(i.wrapping_sub(1)).context("ARRAY leader absent")?;
                ensure!(
                    prior == 6 && size == 27,
                    "ARRAY must immediately follow PtgExp FORMULA"
                );
                ensure!(
                    (word(&stream, at + 4), word(&stream, at + 6)) == anchor,
                    "ARRAY leader is not range top-left"
                );
                let cce = usize::from(word(raw, 12));
                ensure!(cce > 0 && 14 + cce <= n, "invalid ARRAY token length");
                let text = expression(&raw[14..14 + cce], &raw[14 + cce..], &links)
                    .with_context(|| format!("decode ARRAY on {sheet} at {off}"))?;
                let mut members = BTreeMap::new();
                for (index, &(rid, at, size)) in rs.iter().enumerate() {
                    if rid != 6 {
                        continue;
                    }
                    ensure!(size >= 22, "truncated array member FORMULA");
                    let f = &stream[at + 4..at + 4 + size];
                    let cell = (word(f, 0), word(f, 2));
                    let inside = (range[0]..=range[1]).contains(&cell.0)
                        && (range[2]..=range[3]).contains(&cell.1);
                    let bound = size == 27
                        && word(f, 20) == 5
                        && f[22] == 1
                        && (word(f, 23), word(f, 25)) == anchor;
                    ensure!(!inside || bound, "non-array FORMULA overlaps ARRAY range");
                    if !bound {
                        continue;
                    }
                    ensure!(
                        size == 27 && word(f, 14) & 8 == 0,
                        "invalid ARRAY member length/shared flag"
                    );
                    // MS-XLS Formula: bits 0/2/5 carry calculation, alignment
                    // and error-check semantics. All 55 qualified members have
                    // only reserved bit1 set. Never silently drop defined flags.
                    ensure!(
                        word(f, 14) & 0x25 == 0,
                        "UNKNOWN: ARRAY member calculation/alignment/error-check flags"
                    );
                    ensure!(
                        (range[0]..=range[1]).contains(&cell.0)
                            && (range[2]..=range[3]).contains(&cell.1),
                        "ARRAY member outside range"
                    );
                    // At the top-left, ARRAY intervenes between FORMULA
                    // and its associated STRING (MS-XLS FORMULA production).
                    let next = index + 1 + usize::from(cell == anchor);
                    let cache = read_member_cache(f, &rs[next..], &stream)
                        .with_context(|| format!("read ARRAY member cache on {sheet} at {at}"))?;
                    ensure!(
                        members.insert(cell, cache).is_none(),
                        "duplicate ARRAY member"
                    );
                }
                let expected = (usize::from(range[1]) - usize::from(range[0]) + 1)
                    * (usize::from(range[3]) - usize::from(range[2]) + 1);
                ensure!(
                    members.len() == expected,
                    "incomplete ARRAY member coverage"
                );
                ensure!(
                    !groups.iter().any(|g: &Group| g.sheet == *sheet
                        && g.members.keys().any(|pos| members.contains_key(pos))),
                    "overlapping ARRAY bindings"
                );
                groups.push(Group {
                    sheet: sheet.clone(),
                    area: range,
                    members,
                    text,
                });
            }
        }
        Ok(Self { groups })
    }
    pub fn contains(&self, sheet: &str, row: u32, col: u32) -> bool {
        let (Ok(row), Ok(col)) = (u16::try_from(row), u16::try_from(col)) else {
            return false;
        };
        self.groups
            .iter()
            .any(|g| g.sheet == sheet && g.members.contains_key(&(row, col)))
    }
    pub fn counts(&self) -> (usize, usize) {
        (
            self.groups.len(),
            self.groups.iter().map(|g| g.members.len()).sum(),
        )
    }
    pub fn positions(&self, sheet: &str) -> impl Iterator<Item = (u32, u32)> + '_ {
        let sheet = sheet.to_owned();
        self.groups
            .iter()
            .filter(move |g| g.sheet == sheet)
            .flat_map(|g| g.members.keys().map(|&(r, c)| (u32::from(r), u32::from(c))))
    }
    pub fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        for sheet in self
            .groups
            .iter()
            .map(|g| &g.sheet)
            .collect::<BTreeSet<_>>()
        {
            let part = editor.sheet(sheet)?.part.clone();
            let xml = part_text(&editor.parts, &part)?;
            let doc = Document::parse(&xml)?;
            let mut edits = Vec::new();
            for g in self.groups.iter().filter(|g| g.sheet == *sheet) {
                let name = |r: u16, c: u16| {
                    format!(
                        "{}{}",
                        CellCoord::column_name(u32::from(c) + 1),
                        u32::from(r) + 1
                    )
                };
                let first = name(g.area[0], g.area[2]);
                let last = name(g.area[1], g.area[3]);
                let reference = if first == last {
                    first
                } else {
                    format!("{first}:{last}")
                };
                for (&(row, col), cache) in &g.members {
                    let coord = CellCoord {
                        row: u32::from(row) + 1,
                        col: u32::from(col) + 1,
                    };
                    let cell = find_cell(&doc, coord).context("ARRAY output cell absent")?;
                    ensure!(
                        cell.children().all(|n| !n.is_element()) && cell.attribute("t").is_none(),
                        "ARRAY placeholder has unexpected payload"
                    );
                    let p = element_prefix(&xml, cell)?;
                    let p = if p.is_empty() { p } else { format!("{p}:") };
                    let mut attrs = cell
                        .attributes()
                        .map(|a| format!(" {}=\"{}\"", a.name(), crate::escape_attr(a.value())))
                        .collect::<String>();
                    let mut content = if (row, col) == (g.area[0], g.area[2]) {
                        format!(
                            "<{p}f t=\"array\" ref=\"{reference}\">{}</{p}f>",
                            escape_text(&escape_xstring(&g.text))
                        )
                    } else {
                        String::new()
                    };
                    let (kind, value) = match cache {
                        CellValue::Blank => (None, None),
                        CellValue::Number(number) => (None, Some(number.as_str())),
                        CellValue::Boolean(value) => {
                            (Some("b"), Some(if *value { "1" } else { "0" }))
                        }
                        CellValue::Error(token) => (Some("e"), Some(token.as_str())),
                        CellValue::Text(text) => (Some("str"), Some(text.as_str())),
                    };
                    if let Some(kind) = kind {
                        write!(&mut attrs, " t=\"{kind}\"")?;
                    }
                    if let Some(value) = value {
                        content.push_str(&formula_cache_value_markup(&p, value, kind));
                    }
                    edits.push((cell.range(), format!("<{p}c{attrs}>{content}</{p}c>")));
                }
            }
            edits.sort_by_key(|e| e.0.start);
            ensure!(
                edits.windows(2).all(|w| w[0].0.end <= w[1].0.start),
                "overlapping ARRAY XML edits"
            );
            let mut result = xml;
            for (range, markup) in edits.into_iter().rev() {
                result.replace_range(range, &markup);
            }
            editor.set_part_text(&part, &result)?;
        }
        Ok(())
    }
}
