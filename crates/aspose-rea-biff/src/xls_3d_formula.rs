//! Ordinary BIFF8 self-workbook 3D formula text adapter.
//!
//! Reference geometry/link resolution is decoded from public MS-XLS records,
//! independently of Calamine's 3D renderer. Qualified 7/11-byte reference tokens
//! are replaced, in an in-memory CFB, with equal-length private PtgStr tokens.
//! Original values/caches, record sizes, jumps, INDEX/DBCELL and links remain
//! byte-identical. This is a reader adapter, never an XLS output/writeback.
//!
//! The measured policy is Aspose.Cells .NET 26.10.0 net48. Shared/revision
//! formula binding and unclassified external operands remain open.
use anyhow::{bail, ensure, Context, Result};
#[path = "xls_external_links.rs"]
mod external_links;
use external_links::ExternalBooks;
#[path = "xls_defined_names.rs"]
mod defined_names;
use std::{
    collections::{BTreeMap, BTreeSet},
    fs,
    io::{Cursor, Read, Seek, SeekFrom, Write},
    ops::Range,
    path::Path,
};

type CellKey = (String, u32, u32);

#[derive(Debug)]
pub(crate) struct UnqualifiedFormula {
    pub sheet: String,
    pub row: u32,
    pub col: u32,
    pub reason: String,
}

pub(crate) struct Ordinary3d {
    pub reader_bytes: Vec<u8>,
    pub workbook_before: Vec<u8>,
    pub workbook_after: Vec<u8>,
    pub patched_cells: usize,
    pub patched_tokens: usize,
    pub unqualified_formulas: usize,
    pub shared_formulas_skipped: usize,
    pub independently_rendered_cells: usize,
    pub literal_overrides: usize,
    pub is_biff8: bool,
    pub unqualified: Vec<UnqualifiedFormula>,
    cells: BTreeMap<CellKey, CellPlan>,
    literal_cells: BTreeMap<CellKey, String>,
    ordinary_cells: BTreeMap<CellKey, String>,
    scalar_xlookup_cells: BTreeSet<CellKey>,
    external_links: ExternalBooks,
}

struct CellPlan {
    symbols: BTreeMap<String, String>,
    independent_text: Option<String>,
}
struct BoundSheet {
    name: String,
    position: usize,
    sheet_type: u8,
}
struct Xti {
    book: usize,
    first: i16,
    last: i16,
}
pub(crate) struct Links {
    sheets: Vec<BoundSheet>,
    self_books: Vec<bool>,
    xtis: Vec<Xti>,
    external: ExternalBooks,
    future_selectors: BTreeMap<u32, String>,
}
pub(crate) struct ScanFailure {
    tokens: Vec<Token>,
    pub(crate) reason: String,
}
pub(crate) struct Token {
    pub(crate) start: usize,
    pub(crate) len: usize,
    pub(crate) kind: u8,
    pub(crate) literal: Option<String>,
}
struct Formula {
    sheet: String,
    row: u32,
    col: u32,
    rgce: Range<usize>,
    tokens: Vec<Token>,
    unqualified: Option<String>,
    shared: bool,
}
struct Patch {
    range: Range<usize>,
    bytes: Vec<u8>,
}

fn word(data: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([data[at], data[at + 1]])
}

fn record(data: &[u8], at: usize, end: usize) -> Result<(u16, Range<usize>, usize)> {
    ensure!(at <= end && end <= data.len(), "invalid BIFF record bounds");
    ensure!(end - at >= 4, "truncated BIFF record header");
    let id = word(data, at);
    let size = usize::from(word(data, at + 2));
    let payload = at + 4;
    let next = payload
        .checked_add(size)
        .context("BIFF record size overflow")?;
    ensure!(next <= end, "BIFF record exceeds substream boundary");
    Ok((id, payload..next, next))
}

pub(crate) fn globals(data: &[u8]) -> Result<Links> {
    let mut sheets = Vec::new();
    let mut self_books = Vec::new();
    let mut xtis = Vec::new();
    let mut future_selectors = BTreeMap::new();
    let mut label_ordinal = 0;
    let mut at = 0;
    loop {
        let (id, range, next) = record(data, at, data.len())?;
        let raw = &data[range];
        match id {
            0x0085 => {
                ensure!(raw.len() >= 8, "truncated BoundSheet8");
                let position = u32::from_le_bytes(raw[..4].try_into()?) as usize;
                ensure!(
                    position < data.len(),
                    "BoundSheet8 position outside Workbook"
                );
                let name = crate::biff_records::parse_short_unicode_string(&raw[6..])?;
                sheets.push(BoundSheet {
                    name,
                    position,
                    sheet_type: raw[5],
                });
            }
            0x01ae => {
                ensure!(raw.len() >= 4, "truncated SupBook");
                // The self-reference marker is not a sheet count or XTI index.
                self_books.push(word(raw, 2) == 0x0401 && raw.len() == 4);
            }
            0x0018 => {
                label_ordinal += 1;
                if let Some(name) = crate::xls_shared_conversion::future_function_name(raw) {
                    future_selectors.insert(label_ordinal, name);
                }
            }
            0x0017 => {
                ensure!(raw.len() >= 2, "truncated ExternSheet");
                let count = usize::from(word(raw, 0));
                ensure!(
                    raw.len() == 2 + 6 * count,
                    "continued/malformed ExternSheet requires separate qualification"
                );
                for item in raw[2..].chunks_exact(6) {
                    xtis.push(Xti {
                        book: usize::from(word(item, 0)),
                        first: i16::from_le_bytes([item[2], item[3]]),
                        last: i16::from_le_bytes([item[4], item[5]]),
                    });
                }
            }
            0x000a => break,
            _ => {}
        }
        at = next;
    }
    ensure!(
        !sheets.is_empty(),
        "BIFF8 workbook has no BoundSheet8 records"
    );
    let positions: BTreeSet<_> = sheets.iter().map(|s| s.position).collect();
    ensure!(
        positions.len() == sheets.len(),
        "duplicate BoundSheet8 positions"
    );
    Ok(Links {
        sheets,
        self_books,
        xtis,
        external: ExternalBooks::read(data)?,
        future_selectors,
    })
}

fn ordinary_future_name(name: &str, args: usize) -> Option<&'static str> {
    Some(match name {
        "_xlfn.IFERROR" if args == 2 => "IFERROR",
        "_xlfn.IFNA" if args == 2 => "_xlfn.IFNA",
        "_xlfn.SUMIFS" if (3..=253).contains(&args) && args % 2 == 1 => "SUMIFS",
        "_xlfn.COUNTIFS" if (2..=254).contains(&args) && args % 2 == 0 => "COUNTIFS",
        "_xlfn.AGGREGATE" if args == 3 => "_xlfn.AGGREGATE",
        "_xlfn.TEXTJOIN" if args == 3 => "_xlfn.TEXTJOIN",
        "_xlfn.XLOOKUP" if args == 4 => "_xlfn.XLOOKUP",
        _ => return None,
    })
}

// An ordinary future function has a workbook-name selector in the first
// operand slot and a final User call. Arguments are composed without the
// selector on the stack, so no operator can consume it as a value.
fn ordinary_future_call<'a>(
    raw: &[u8],
    tokens: &[Token],
    links: &'a Links,
) -> Option<(&'a str, usize)> {
    let first = tokens.first()?;
    let last = tokens.last()?;
    if first.kind != 0x23 || last.kind != 0x22 || word(raw, last.start + 2) != 0x00ff {
        return None;
    }
    let index = u32::from_le_bytes(raw.get(first.start + 1..first.start + 5)?.try_into().ok()?);
    let name = links.future_selectors.get(&index)?;
    Some((name, usize::from(raw[last.start + 1])))
}

pub(crate) fn is_standalone_future_formula(payload: &[u8], links: &Links) -> bool {
    if payload.len() < 22 || usize::from(word(payload, 20)) != payload.len() - 22 {
        return false;
    }
    let raw = &payload[22..];
    let Ok(tokens) = scan_tokens(raw) else {
        return false;
    };
    ordinary_future_call(raw, &tokens, links).is_some_and(|(name, count)| {
        count.checked_sub(1).and_then(|args| ordinary_future_name(name, args)).is_some()
    })
}

fn qualified_criteria_operand(links: &Links, raw: &[u8], token: &Token) -> bool {
    if token.kind != 0x23 {
        return false;
    }
    let ordinal = u32::from_le_bytes(raw[token.start + 1..token.start + 5].try_into().unwrap());
    matches!(links.future_selectors.get(&ordinal).map(String::as_str), Some("_xlfn.SUMIFS" | "_xlfn.COUNTIFS"))
}

/// Read source-qualified ordinary BIFF8 criteria functions without reading a
/// converted workbook. Coordinates are zero-based. This also handles a nested
/// call inside another recognized future function, such as IFERROR.
pub fn read_qualified_criteria_formulas(path: &Path) -> Result<BTreeMap<String, BTreeMap<(u32, u32), String>>> {
    let workbook = crate::biff_records::read_workbook_stream(path)?;
    let mut result = BTreeMap::<String, BTreeMap<(u32, u32), String>>::new();
    if workbook.get(4..6) != Some(&0x0600u16.to_le_bytes()) {
        return Ok(result);
    }
    let labels = ["_xlfn.SUMIFS", "_xlfn.COUNTIFS"];
    if !labels.iter().any(|label| {
        let bytes = label.as_bytes();
        let utf16: Vec<_> = label.encode_utf16().flat_map(u16::to_le_bytes).collect();
        workbook.windows(bytes.len()).any(|value| value == bytes)
            || workbook.windows(utf16.len()).any(|value| value == utf16)
    }) {
        return Ok(result);
    }
    let links = globals(&workbook)?;
    for formula in formulas(&workbook, &links, &mut BTreeSet::new())? {
        let raw = &workbook[formula.rgce.clone()];
        if formula.unqualified.is_some() || !formula.tokens.iter().any(|token| qualified_criteria_operand(&links, raw, token)) {
            continue;
        }
        let Some((source_name, count)) = ordinary_future_call(raw, &formula.tokens, &links) else {
            continue;
        };
        let args = count.checked_sub(1).context("User call is missing its selector")?;
        let name = ordinary_future_name(source_name, args).with_context(|| {
            format!("unsupported {source_name} arguments at {}!R{}C{}", formula.sheet, formula.row + 1, formula.col + 1)
        })?;
        let text = compose_ordinary_future_formula(&workbook, &links, &formula, raw, name, args)?;
        result.entry(formula.sheet).or_default().insert((formula.row, formula.col), text);
    }
    Ok(result)
}

impl Links {
    pub(crate) fn valid_control_macro_book(&self, index: usize) -> bool {
        self.xtis.get(index).is_some_and(|xti| {
            xti.first == -2
                && xti.last == -2
                && self.self_books.get(xti.book).copied() == Some(true)
        })
    }

    pub(crate) fn local_worksheet_for_chart(&self, index: usize) -> Result<&str> {
        let xti = self.xtis.get(index).context("chart XTI is unbound")?;
        ensure!(
            self.self_books.get(xti.book) == Some(&true) && xti.first >= 0 && xti.first == xti.last,
            "chart XTI is not a single internal worksheet"
        );
        let sheet = self
            .sheets
            .get(xti.first as usize)
            .context("chart XTI outside source sheets")?;
        ensure!(
            sheet.sheet_type == 0,
            "chart XTI does not target a worksheet"
        );
        Ok(&sheet.name)
    }
}

/// A display-only carriage return before a base expression. The pinned
/// net48 conversion omits this token in qualified ordinary/shared formulas.
pub(crate) fn is_display_return(token: &[u8]) -> bool {
    matches!(token, [0x19, 0x40, 0x01, _])
}

pub(crate) fn scan_tokens(raw: &[u8]) -> std::result::Result<Vec<Token>, ScanFailure> {
    let mut out = Vec::new();
    macro_rules! reject {
        ($reason:expr) => {
            return Err(ScanFailure {
                tokens: out,
                reason: $reason.to_owned(),
            })
        };
    }
    let mut at = 0;
    while at < raw.len() {
        let ptg = raw[at];
        let kind = if (0x20..=0x7f).contains(&ptg) {
            (ptg & 31) | 32
        } else {
            ptg
        };
        let len = match kind {
            0x03..=0x16 => 1,
            0x17 => {
                if at + 3 > raw.len() {
                    reject!("truncated PtgStr header");
                }
                if raw[at + 2] & !1 != 0 {
                    reject!("unqualified PtgStr flags");
                }
                3 + usize::from(raw[at + 1]) * (1 + usize::from(raw[at + 2] & 1))
            }
            0x19 => {
                if at + 4 > raw.len() {
                    reject!("truncated PtgAttr header");
                }
                4 + if raw[at + 1] & 4 != 0 {
                    2 * (usize::from(word(raw, at + 2)) + 1)
                } else {
                    0
                }
            }
            0x1c | 0x1d => 2,
            0x1e | 0x21 | 0x29 => 3,
            0x22 => 4,
            0x01 | 0x02 | 0x23 | 0x24 | 0x2a | 0x2c => 5,
            0x26 | 0x27 | 0x28 | 0x39 | 0x3a | 0x3c => 7,
            0x20 => 8,
            0x1f | 0x25 | 0x2b | 0x2d => 9,
            0x3b | 0x3d => 11,
            _ => reject!(&format!("unqualified token {ptg:#04x} at rgce offset {at}")),
        };
        if at + len > raw.len() {
            reject!(&format!("truncated token {ptg:#04x}"));
        }
        let literal = if kind == 0x17 {
            let value = &raw[at + 3..at + len];
            Some(if raw[at + 2] & 1 != 0 {
                let units: Vec<_> = value
                    .chunks_exact(2)
                    .map(|b| u16::from_le_bytes([b[0], b[1]]))
                    .collect();
                match String::from_utf16(&units) {
                    Ok(text) => text,
                    Err(_) => reject!("unpaired UTF-16 in PtgStr"),
                }
            } else {
                value.iter().map(|&b| char::from(b)).collect()
            })
        } else {
            None
        };
        if kind == 0x29 {
            let body_end = at + 3 + usize::from(word(raw, at + 1));
            if body_end > raw.len() {
                reject!("PtgMemFunc body exceeds rgce");
            }
        }
        out.push(Token {
            start: at,
            len,
            kind,
            literal,
        });
        at += len;
    }
    // MemFunc's recorded body length must land at a token boundary, not inside
    // an operand. The equal-length adapter preserves this original geometry.
    let boundaries: BTreeSet<_> = out
        .iter()
        .map(|t| t.start)
        .chain(std::iter::once(raw.len()))
        .collect();
    if out.iter().any(|t| {
        t.kind == 0x29 && !boundaries.contains(&(t.start + 3 + usize::from(word(raw, t.start + 1))))
    }) {
        reject!("PtgMemFunc body ends inside a token");
    }
    Ok(out)
}

fn formulas(data: &[u8], links: &Links, literals: &mut BTreeSet<String>) -> Result<Vec<Formula>> {
    let mut order: Vec<_> = links.sheets.iter().collect();
    order.sort_by_key(|s| s.position);
    let mut out = Vec::new();
    let mut seen = BTreeSet::new();
    for (index, sheet) in order.iter().enumerate() {
        let end = order.get(index + 1).map_or(data.len(), |s| s.position);
        let mut at = sheet.position;
        let mut depth = 0usize;
        loop {
            let (id, range, next) = record(data, at, end)?;
            let raw = &data[range.clone()];
            if at == sheet.position {
                ensure!(id == 0x0809, "sheet does not begin with BOF");
            }
            if id == 0x0809 {
                depth += 1;
            }
            if id == 0x0006 {
                ensure!(raw.len() >= 22, "truncated FORMULA payload");
                let row = u32::from(word(raw, 0));
                let col = u32::from(word(raw, 2));
                ensure!(col < 256, "FORMULA column exceeds BIFF8 limits");
                ensure!(
                    seen.insert((sheet.name.clone(), row, col)),
                    "duplicate FORMULA cell"
                );
                let cce = usize::from(word(raw, 20));
                ensure!(cce <= raw.len() - 22, "FORMULA cce exceeds record");
                let rgce = range.start + 22..range.start + 22 + cce;
                let scanned = scan_tokens(&data[rgce.clone()]);
                let (tokens, mut unqualified) = match scanned {
                    Ok(tokens) => {
                        for t in &tokens {
                            if let Some(text) = &t.literal {
                                literals.insert(text.clone());
                            }
                        }
                        (tokens, None)
                    }
                    Err(failure) => (failure.tokens, Some(failure.reason)),
                };
                let shared = word(raw, 14) & 8 != 0 && !is_standalone_future_formula(raw, links);
                if shared || tokens.iter().any(|t| matches!(t.kind, 0x01 | 0x02)) {
                    unqualified = Some(
                        "shared/array/data-table binding is not an ordinary 3D formula".into(),
                    );
                } else if raw.len() != 22 + cce {
                    unqualified =
                        Some("FORMULA ancillary RgbExtra requires separate qualification".into());
                } else if tokens.iter().any(|t| {
                    matches!(t.kind, 0x20 | 0x2c | 0x2d | 0x3c | 0x3d)
                        || (t.kind == 0x39 && links.external.is_empty())
                }) {
                    unqualified = Some(
                        "array/RefN/AreaN/NameX/deleted-3D token is not qualified in this slice"
                            .into(),
                    );
                }
                out.push(Formula {
                    sheet: sheet.name.clone(),
                    row,
                    col,
                    rgce,
                    tokens,
                    unqualified,
                    shared,
                });
            }
            if id == 0x000a {
                depth = depth.checked_sub(1).context("unmatched sheet EOF")?;
                if depth == 0 {
                    break;
                }
            }
            at = next;
            ensure!(at < end, "sheet has no closing EOF");
        }
    }
    Ok(out)
}

fn cell_name(row: u16, col: u16) -> std::result::Result<String, String> {
    let column = col & 0x3fff;
    if column > 255 {
        return Err("RgceLoc column exceeds BIFF8 limit".into());
    }
    Ok(format!(
        "{}{}{}{}",
        if col & 0x4000 == 0 { "$" } else { "" },
        crate::CellCoord::column_name(u32::from(column) + 1),
        if col & 0x8000 == 0 { "$" } else { "" },
        u32::from(row) + 1
    ))
}

fn looks_like_a1(name: &str) -> bool {
    let bytes = name.as_bytes();
    let split = bytes
        .iter()
        .position(|b| !b.is_ascii_alphabetic())
        .unwrap_or(bytes.len());
    if split == 0 || split == bytes.len() || split > 3 {
        return false;
    }
    let (letters, digits) = bytes.split_at(split);
    if !digits.iter().all(u8::is_ascii_digit) || digits[0] == b'0' {
        return false;
    }
    let column = letters.iter().fold(0u32, |n, b| {
        n * 26 + u32::from(b.to_ascii_uppercase() - b'A' + 1)
    });
    let row = name[split..].parse::<u32>().unwrap_or(u32::MAX);
    column <= 16384 && row <= 1_048_576
}
pub(crate) fn needs_quote(name: &str) -> bool {
    let mut chars = name.chars();
    let valid_start = chars.next().is_some_and(|c| c.is_alphabetic() || c == '_');
    !valid_start
        || !chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        || looks_like_a1(name)
        || matches!(name.to_ascii_uppercase().as_str(), "R" | "C")
}
fn sheet_scope(links: &Links, ixti: usize) -> std::result::Result<String, String> {
    sheet_scope_with_external_interval(links, ixti, false)
}

fn sheet_scope_with_external_interval(
    links: &Links,
    ixti: usize,
    allow_external_interval: bool,
) -> std::result::Result<String, String> {
    let xti = links
        .xtis
        .get(ixti)
        .ok_or_else(|| format!("unbound XTI {ixti}"))?;
    if !links.self_books.get(xti.book).copied().unwrap_or(false) {
        let book = links
            .external
            .get(xti.book)
            .ok_or("unqualified external supporting link")?;
        if xti.first < 0
            || xti.last < xti.first
            || (!allow_external_interval && xti.first != xti.last)
        {
            return Err(
                "external multi-sheet/deleted scope requires separate qualification".into(),
            );
        }
        let name = book
            .sheets
            .get(xti.first as usize)
            .ok_or("external XTI sheet outside source table")?;
        if xti.first != xti.last {
            let last = book
                .sheets
                .get(xti.last as usize)
                .ok_or("external XTI last sheet outside source table")?;
            // net48 emits a single book ordinal and quotes the whole foreign interval.
            let scope = format!("[{}]{name}:{last}", book.ordinal);
            return Ok(format!("'{}'", scope.replace('\'', "''")));
        }
        let scope = format!("[{}]{name}", book.ordinal);
        return Ok(if needs_quote(name) {
            format!("'{}'", scope.replace('\'', "''"))
        } else {
            scope
        });
    }
    if xti.first < 0 || xti.last < xti.first {
        return Err("negative/reversed XTI sheet scope is not qualified".into());
    }
    let first = links
        .sheets
        .get(xti.first as usize)
        .ok_or("XTI first sheet out of bounds")?;
    let last = links
        .sheets
        .get(xti.last as usize)
        .ok_or("XTI last sheet out of bounds")?;
    if links.sheets[xti.first as usize..=xti.last as usize]
        .iter()
        .any(|s| !matches!(s.sheet_type, 0 | 1))
    {
        return Err("XTI scope contains an unqualified sheet type".into());
    }
    let joined = if xti.first == xti.last {
        first.name.clone()
    } else {
        format!("{}:{}", first.name, last.name)
    };
    Ok(if needs_quote(&first.name) || needs_quote(&last.name) {
        format!("'{}'", joined.replace('\'', "''"))
    } else {
        joined
    })
}
fn render_reference(
    links: &Links,
    raw: &[u8],
    token: &Token,
) -> std::result::Result<String, String> {
    render_reference_with_scope(links, raw, token, sheet_scope)
}

fn worksheet_formula_scope(links: &Links, ixti: usize) -> std::result::Result<String, String> {
    let original = sheet_scope_with_external_interval(links, ixti, true)?;
    let xti = &links.xtis[ixti];
    if links.self_books.get(xti.book).copied() != Some(true) {
        return Ok(crate::escape_xstring(&original));
    }
    // sheet_scope has already validated the source interval and its bounds.
    let sheets = &links.sheets[xti.first as usize..=xti.last as usize];
    let first = &sheets[0].name;
    let last = &sheets[sheets.len() - 1].name;
    if sheets.iter().any(|sheet| sheet.sheet_type != 0)
        || !(first.contains(['\r', '\n']) || last.contains(['\r', '\n']))
    {
        return Ok(crate::escape_xstring(&original));
    }

    // The fixed net48 writer treats both line breaks as name characters
    // when quoting formula endpoints. A range quotes both endpoints together.
    let quote = |name: &str| {
        if !name.contains(['\r', '\n']) {
            return needs_quote(name);
        }
        let mut chars = name.chars();
        let valid_start = chars
            .next()
            .is_some_and(|ch| ch.is_alphabetic() || matches!(ch, '_' | '\r' | '\n'));
        !valid_start
            || chars.any(|ch| !ch.is_alphanumeric() && !matches!(ch, '_' | '.' | '\r' | '\n'))
    };
    let encode = |name: &str| {
        name.split('\r')
            .map(crate::escape_xstring)
            .collect::<Vec<_>>()
            .join("_x000d_")
    };
    let encoded = if sheets.len() == 1 {
        encode(first)
    } else {
        format!("{}:{}", encode(first), encode(last))
    };
    Ok(if quote(first) || quote(last) {
        format!("'{}'", encoded.replace('\'', "''"))
    } else {
        encoded
    })
}

fn render_reference_with_scope(
    links: &Links,
    raw: &[u8],
    token: &Token,
    render_scope: impl FnOnce(&Links, usize) -> std::result::Result<String, String>,
) -> std::result::Result<String, String> {
    let p = token.start;
    if token.kind == 0x39 {
        let xti = links
            .xtis
            .get(usize::from(word(raw, p + 1)))
            .ok_or("unbound PtgNameX XTI")?;
        let book = links
            .external
            .get(xti.book)
            .ok_or("UNKNOWN: PtgNameX outside an external supporting book")?;
        let index = u32::from_le_bytes([raw[p + 3], raw[p + 4], raw[p + 5], raw[p + 6]]);
        return book
            .name_operand(xti.first, xti.last, index)
            .map_err(|error| error.to_string());
    }
    let scope = render_scope(links, usize::from(word(raw, p + 1)))?;
    let geometry = if token.kind == 0x3a {
        cell_name(word(raw, p + 3), word(raw, p + 5))?
    } else {
        let r0 = word(raw, p + 3);
        let r1 = word(raw, p + 5);
        let c0 = word(raw, p + 7);
        let c1 = word(raw, p + 9);
        if r0 > r1 || (c0 & 0x3fff) > (c1 & 0x3fff) {
            return Err("reversed RgceArea coordinates".into());
        }
        let first = cell_name(r0, c0)?;
        let last = cell_name(r1, c1)?;
        if r0 == 0 && r1 == u16::MAX && (c0 & 0x3fff) == 0 && (c1 & 0x3fff) == 255 {
            if links
                .xtis
                .get(usize::from(word(raw, p + 1)))
                .is_some_and(|x| links.external.get(x.book).is_some())
            {
                return Err("external full-sheet canonicalization is not qualified".into());
            }
            if c0 & 0xc000 != 0 || c1 & 0xc000 != 0 {
                return Err(
                    "relative full-sheet Area3d canonicalization is not yet qualified".into(),
                );
            }
            // DYNAMIC, .NET three-d-001 only: the absolute complete BIFF8
            // worksheet is serialized as the complete OOXML row range.
            "$1:$1048576".to_owned()
        } else {
            format!("{first}:{last}")
        }
    };
    Ok(format!("{scope}!{geometry}"))
}

struct ReferenceExpr {
    text: String,
    precedence: u8,
}

struct FutureExpression<'a> {
    name: &'static str,
    arguments: usize,
    selectors: &'a BTreeMap<u32, String>,
}

const FUTURE_SELECTOR: u8 = 254;

fn pop_reference_value(stack: &mut Vec<ReferenceExpr>, error: &str) -> std::result::Result<ReferenceExpr, String> {
    let value = stack.pop().ok_or(error)?;
    if value.precedence == FUTURE_SELECTOR {
        return Err("future function selector used outside a qualified User call".into());
    }
    Ok(value)
}
pub(crate) fn reference_expression(
    raw: &[u8],
    tokens: &[Token],
    rendered: &BTreeMap<usize, String>,
) -> std::result::Result<String, String> {
    compose_reference_expression(raw, tokens, rendered, true, None, str::to_owned, None)
}

fn compose_workbook_formula<'a>(
    raw: &[u8],
    tokens: &[Token],
    rendered: &BTreeMap<usize, String>,
    encode_literal: impl Fn(&str) -> String + Copy,
    resolve_names: impl FnOnce() -> Option<&'a defined_names::Names>,
) -> std::result::Result<String, String> {
    compose_reference_expression(raw, tokens, rendered, false, None, encode_literal, None).or_else(
        |original_error| {
            let names = resolve_names().ok_or(original_error)?;
            compose_reference_expression(
                raw,
                tokens,
                rendered,
                false,
                Some(names),
                encode_literal,
                None,
            )
        },
    )
}

fn compose_reference_expression(
    raw: &[u8],
    tokens: &[Token],
    rendered: &BTreeMap<usize, String>,
    worksheet_rule: bool,
    names: Option<&defined_names::Names>,
    encode_literal: impl Fn(&str) -> String,
    future: Option<FutureExpression<'_>>,
) -> std::result::Result<String, String> {
    let mut stack: Vec<ReferenceExpr> = Vec::new();
    for t in tokens {
        match t.kind {
            0x39..=0x3b => stack.push(ReferenceExpr {
                text: rendered
                    .get(&t.start)
                    .ok_or("unbound reference operand")?
                    .clone(),
                precedence: 255,
            }),
            0x29 => {} // PtgMemFunc is a non-displaying reference annotation.
            0x1e => stack.push(ReferenceExpr {
                text: word(raw, t.start + 1).to_string(),
                precedence: 255,
            }),
            // WPS can leave a literal deleted-reference error inside an
            // IFERROR operand. Keep the error in the formula so Excel can
            // evaluate the original fallback argument after conversion.
            0x1c if future.is_some() && raw[t.start + 1] == 0x17 => stack.push(ReferenceExpr {
                text: "#REF!".to_owned(),
                precedence: 255,
            }),
            0x1d => {
                let text = match raw[t.start + 1] {
                    0 => "FALSE",
                    1 => "TRUE",
                    _ => return Err("invalid PtgBool value".into()),
                };
                stack.push(ReferenceExpr {
                    text: text.to_owned(),
                    precedence: 255,
                });
            }
            0x17 => {
                let literal = t.literal.as_ref().ok_or("missing source PtgStr value")?;
                stack.push(ReferenceExpr {
                    text: format!("\"{}\"", encode_literal(literal).replace('"', "\"\"")),
                    precedence: 255,
                });
            }
            0x1f if names.is_some() || future.is_some() => {
                let data = raw[t.start + 1..t.start + 9].try_into().unwrap();
                let value = f64::from_le_bytes(data);
                let text = crate::xls_number_text::g15(value).map_err(|e| e.to_string())?;
                stack.push(ReferenceExpr {
                    text,
                    precedence: 255,
                });
            }
            0x23 if names.is_some() || future.is_some() => {
                let data = raw[t.start + 1..t.start + 5].try_into().unwrap();
                let ordinal = u32::from_le_bytes(data);
                if let Some(selector) = future.as_ref().and_then(|scope| scope.selectors.get(&ordinal)) {
                    stack.push(ReferenceExpr { text: selector.clone(), precedence: FUTURE_SELECTOR });
                    continue;
                }
                let text = names
                    .and_then(|n| n.global_formula_operand(ordinal))
                    .ok_or("PtgName does not reference a qualified global name")?;
                stack.push(ReferenceExpr {
                    text: text.to_owned(),
                    precedence: 255,
                });
            }
            0x24 => stack.push(ReferenceExpr {
                text: cell_name(word(raw, t.start + 1), word(raw, t.start + 3))?,
                precedence: 255,
            }),
            0x25 if names.is_some() || future.is_some() => {
                let r0 = word(raw, t.start + 1);
                let r1 = word(raw, t.start + 3);
                let c0 = word(raw, t.start + 5);
                let c1 = word(raw, t.start + 7);
                if r1 == u16::MAX || r0 > r1 || (c0 & 0x3fff) > (c1 & 0x3fff) {
                    return Err("unqualified ordinary RgceArea geometry".into());
                }
                let first = cell_name(r0, c0)?;
                let last = cell_name(r1, c1)?;
                stack.push(ReferenceExpr {
                    text: format!("{first}:{last}"),
                    precedence: 255,
                });
            }
            // Preserve the source RPN grouping; even addition is not freely
            // reassociated because the original numeric rounding may differ.
            // This serializes text only, never operands or cached answers.
            kind if matches!(kind, 0x03..=0x06) || (kind == 0x08 && names.is_some()) => {
                let right = pop_reference_value(&mut stack, "arithmetic stack underflow")?;
                let left = pop_reference_value(&mut stack, "arithmetic stack underflow")?;
                let (operator, precedence) = match t.kind {
                    0x03 => ("+", 3),
                    0x04 => ("-", 3),
                    0x05 => ("*", 4),
                    0x08 => ("&", 2),
                    _ => ("/", 4),
                };
                let lhs = if left.precedence < precedence {
                    format!("({})", left.text)
                } else {
                    left.text
                };
                let rhs = if right.precedence <= precedence {
                    format!("({})", right.text)
                } else {
                    right.text
                };
                stack.push(ReferenceExpr {
                    text: format!("{lhs}{operator}{rhs}"),
                    precedence,
                });
            }
            0x12 | 0x13 => {
                let expression = pop_reference_value(&mut stack, "unary arithmetic stack underflow")?;
                // Normal net48 serializes prefix-on-percentage as -A1%,
                // without inventing a group around the postfix percentage.
                // The eight unary-percent controls qualify that spelling;
                // explicit PtgParen nodes are already atomic and retained.
                let operand = if expression.precedence < 6 {
                    format!("({})", expression.text)
                } else {
                    expression.text
                };
                stack.push(ReferenceExpr {
                    text: format!("{}{operand}", if t.kind == 0x12 { "+" } else { "-" }),
                    precedence: 7,
                });
            }
            0x14 => {
                let expression = pop_reference_value(&mut stack, "percentage stack underflow")?;
                let operand = if expression.precedence < 6 {
                    format!("({})", expression.text)
                } else {
                    expression.text
                };
                stack.push(ReferenceExpr {
                    text: format!("{operand}%"),
                    precedence: 6,
                });
            }
            // SPEC: MS-XLS 2.5.198.25 and PtgGt/Ge. In particular 0x0C is
            // >= and 0x0D is >. Compose original RPN operands independently;
            // never repair an already-rendered comparison string.
            0x09..=0x0e => {
                let right = pop_reference_value(&mut stack, "comparison stack underflow")?;
                let left = pop_reference_value(&mut stack, "comparison stack underflow")?;
                let operator = match t.kind {
                    0x09 => "<",
                    0x0a => "<=",
                    0x0b => "=",
                    0x0c => ">=",
                    0x0d => ">",
                    _ => "<>",
                };
                let lhs = if left.precedence < 1 {
                    format!("({})", left.text)
                } else {
                    left.text
                };
                let rhs = if right.precedence <= 1 {
                    format!("({})", right.text)
                } else {
                    right.text
                };
                stack.push(ReferenceExpr {
                    text: format!("{lhs}{operator}{rhs}"),
                    precedence: 1,
                });
            }
            kind if kind == 0x22
                || (kind == 0x21
                    && (names.is_some()
                        || (worksheet_rule
                            && matches!(word(raw, t.start + 1), 0x0026 | 0x0081)))) =>
            {
                let (argc, function_id) = if kind == 0x21 {
                    (1, word(raw, t.start + 1))
                } else {
                    (usize::from(raw[t.start + 1]), word(raw, t.start + 2))
                };
                if function_id == 0x00ff && future.is_some() {
                    if argc == 0 || stack.len() < argc {
                        return Err("invalid future function argument stack".into());
                    }
                    let arguments = stack.split_off(stack.len() - argc);
                    let selector = &arguments[0];
                    let name = ordinary_future_name(&selector.text, argc - 1)
                        .filter(|_| selector.precedence == FUTURE_SELECTOR)
                        .ok_or("inner User call has no qualified future function signature")?;
                    if arguments[1..].iter().any(|arg| arg.precedence == FUTURE_SELECTOR) {
                        return Err("future function selector used as an argument".into());
                    }
                    let args = arguments[1..].iter().map(|arg| arg.text.as_str()).collect::<Vec<_>>();
                    stack.push(ReferenceExpr { text: format!("{name}({})", args.join(",")), precedence: 255 });
                    continue;
                }
                // SPEC: Ftab identifies IF=1, SUM=4, CHOOSE=0x64. This is a
                // deliberately bounded expression-text codec, not an evaluator
                // or an assertion of support for all BIFF built-in functions.
                let (name, minimum, maximum) = match (kind, function_id) {
                    (0x22, 0x0001) => ("IF", 1, 3),
                    (0x22, 0x0004) => ("SUM", 1, 30),
                    (0x22, 0x0024) if worksheet_rule || names.is_some() => ("AND", 1, 30),
                    (0x22, 0x0064) => ("CHOOSE", 2, 30),
                    (0x22, 0x0000) if names.is_some() => ("COUNT", 1, 30),
                    (0x22, 0x0025) if names.is_some() => ("OR", 1, 30),
                    (0x22, 0x004e) if names.is_some() => ("OFFSET", 3, 5),
                    (0x22, 0x0040) if future.is_some() => ("MATCH", 2, 3),
                    (0x21, 0x0018) => ("ABS", 1, 1),
                    (0x21, 0x0019) => ("INT", 1, 1),
                    (0x21, 0x0026) => ("NOT", 1, 1),
                    (0x21, 0x0080) => ("ISNUMBER", 1, 1),
                    (0x21, 0x0081) if worksheet_rule => ("ISBLANK", 1, 1),
                    _ => {
                        return Err(format!(
                            "3D expression Ftab {function_id:#06x} is not qualified"
                        ));
                    }
                };
                if argc < minimum || argc > maximum || stack.len() < argc {
                    return Err(format!("invalid {name} argument count/stack"));
                }
                let arguments = stack.split_off(stack.len() - argc);
                if arguments.iter().any(|arg| arg.precedence == FUTURE_SELECTOR) {
                    return Err("future function selector used as an argument".into());
                }
                let text = arguments
                    .into_iter()
                    .map(|arg| arg.text)
                    .collect::<Vec<_>>()
                    .join(",");
                stack.push(ReferenceExpr {
                    text: format!("{name}({text})"),
                    precedence: 255,
                });
            }
            0x0f..=0x11 => {
                let right = pop_reference_value(&mut stack, "reference expression stack underflow")?;
                let left = pop_reference_value(&mut stack, "reference expression stack underflow")?;
                let (operator, precedence) = match t.kind {
                    0x0f => (" ", 9),
                    0x10 => (",", 8),
                    _ => (":", 10),
                };
                let wrap = |e: ReferenceExpr| {
                    if e.precedence < precedence {
                        format!("({})", e.text)
                    } else {
                        e.text
                    }
                };
                stack.push(ReferenceExpr {
                    text: format!("{}{}{}", wrap(left), operator, wrap(right)),
                    precedence,
                });
            }
            0x15 => {
                let expression = pop_reference_value(&mut stack, "PtgParen stack underflow")?;
                stack.push(ReferenceExpr {
                    text: format!("({})", expression.text),
                    precedence: 255,
                });
            }
            0x19 if raw[t.start + 1] == 0x10 => {
                let expression = pop_reference_value(&mut stack, "PtgAttrSum stack underflow")?;
                stack.push(ReferenceExpr {
                    text: format!("SUM({})", expression.text),
                    precedence: 255,
                });
            }
            // These attributes encode control-flow optimization/volatility,
            // not additional display operands. Original jump bytes are intact.
            0x19 if matches!(raw[t.start + 1], 0x01 | 0x02 | 0x04 | 0x08) => {}
            0x19 if names.is_some() && raw[t.start + 1] == 0x40 && raw[t.start + 2] <= 6 => {}
            _ => {
                return Err(format!(
                    "bounded 3D expression token {:#04x} is not qualified",
                    t.kind
                ));
            }
        }
    }
    if let Some(FutureExpression { name, arguments, .. }) = future {
        if stack.len() != arguments || stack.iter().any(|arg| arg.precedence == FUTURE_SELECTOR) {
            return Err(format!("invalid {name} argument stack"));
        }
        let arguments = stack.into_iter().map(|arg| arg.text).collect::<Vec<_>>();
        return Ok(format!("{name}({})", arguments.join(",")));
    }
    if stack.len() != 1 {
        return Err("reference expression final stack is not singular".into());
    }
    Ok(stack.pop().unwrap().text)
}

fn source_candidates(source: &[u8], width: usize) -> BTreeSet<String> {
    let valid = |b: u8| b.is_ascii_uppercase() || (width == 8 && b == b'_');
    let mut candidates = BTreeSet::new();
    for bytes in source.windows(width) {
        if bytes.iter().all(|&b| valid(b)) {
            candidates.insert(bytes.iter().map(|&b| char::from(b)).collect());
        }
    }
    // Search both byte alignments: BIFF UTF-16 strings need not start at an
    // even Workbook-stream offset. This also covers literals after a token
    // whose class is not yet understood by this adapter.
    for bytes in source.windows(width * 2) {
        if bytes.chunks_exact(2).all(|b| b[1] == 0 && valid(b[0])) {
            candidates.insert(bytes.chunks_exact(2).map(|b| char::from(b[0])).collect());
        }
    }
    candidates
}

fn compose_ordinary_future_formula(
    workbook: &[u8], links: &Links, formula: &Formula,
    raw: &[u8], name: &'static str, args: usize,
) -> Result<String> {
    let arguments = &formula.tokens[1..formula.tokens.len() - 1];
    let mut rendered = BTreeMap::new();
    for token in arguments.iter().filter(|t| matches!(t.kind, 0x3a | 0x3b)) {
        let p = token.start;
        let ixti = usize::from(word(raw, p + 1));
        let whole_columns = token.kind == 0x3b
            && word(raw, p + 3) == 0
            && word(raw, p + 5) == u16::MAX
            && links.xtis.get(ixti).is_some_and(|xti| {
                xti.first == xti.last && links.self_books.get(xti.book) == Some(&true)
            });
        let reference = if whole_columns {
            let scope = worksheet_formula_scope(links, ixti).map_err(anyhow::Error::msg)?;
            let column = |flags: u16| -> Result<String> {
                let address = cell_name(0, flags & !0x8000).map_err(anyhow::Error::msg)?;
                Ok(address.trim_end_matches("$1").to_owned())
            };
            format!("{scope}!{}:{}", column(word(raw, p + 7))?, column(word(raw, p + 9))?)
        } else {
            render_reference_with_scope(links, raw, token, worksheet_formula_scope)
                .map_err(anyhow::Error::msg)?
        };
        rendered.insert(p, reference);
    }
    let names = arguments.iter().any(|token| token.kind == 0x23).then(|| {
        defined_names::Names::read(workbook, links)
    }).transpose()?;
    compose_reference_expression(
        raw, arguments, &rendered, false, names.as_ref(), str::to_owned,
        Some(FutureExpression { name, arguments: args, selectors: &links.future_selectors }),
    )
    .map_err(anyhow::Error::msg)
    .with_context(|| format!("compose source-qualified {name} at {}!R{}C{}", formula.sheet, formula.row + 1, formula.col + 1))
}

fn next_symbol(
    width: usize,
    counter: &mut u64,
    forbidden: &BTreeSet<String>,
    literals: &BTreeSet<String>,
    used: &mut BTreeSet<String>,
) -> Result<String> {
    let alphabet: &[u8] = if width == 4 {
        b"ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    } else {
        b"_ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    };
    let limit = u64::try_from(alphabet.len())?.pow(u32::try_from(width)?);
    while *counter < limit {
        let mut n = *counter;
        *counter += 1;
        let mut bytes = vec![alphabet[0]; width];
        for byte in bytes.iter_mut().rev() {
            *byte = alphabet[(n % alphabet.len() as u64) as usize];
            n /= alphabet.len() as u64;
        }
        let candidate = String::from_utf8(bytes)?;
        // Pass-one literal and raw encoded-source indices exclude original
        // literals globally, not just strings in this particular formula cell.
        if literals.contains(&candidate)
            || used.contains(&candidate)
            || forbidden.contains(&candidate)
        {
            continue;
        }
        used.insert(candidate.clone());
        return Ok(candidate);
    }
    bail!("private PtgStr placeholder namespace exhausted")
}

impl Ordinary3d {
    pub fn prepare(input: &Path) -> Result<Self> {
        let file = fs::read(input)
            .with_context(|| format!("read 3D adapter input {}", input.display()))?;
        let mut container = match cfb::CompoundFile::open(Cursor::new(file.clone())) {
            Ok(container) => container,
            Err(_) => return Ok(Self::unmodified(file, Vec::new())),
        };
        let stream_name = if container.exists("Workbook") {
            "Workbook"
        } else if container.exists("Book") {
            "Book"
        } else {
            return Ok(Self::unmodified(file, Vec::new()));
        };
        let mut before = Vec::new();
        container
            .open_stream(stream_name)?
            .read_to_end(&mut before)?;
        if before.len() < 8
            || word(&before, 0) != 0x0809
            || word(&before, 2) < 4
            || word(&before, 4) != 0x0600
        {
            return Ok(Self::unmodified(file, before));
        }
        let mut links = globals(&before)?;
        let mut literals = BTreeSet::new();
        let source_formulas = formulas(&before, &links, &mut literals)?;
        let mut out = Self::unmodified(file, before);
        let names = std::cell::OnceCell::new();
        let mut used_external_books = BTreeSet::new();
        out.is_biff8 = true;
        let mut patches = Vec::new();
        let mut used = BTreeSet::new();
        let mut ref_index = 0;
        let mut area_index = 0;
        let forbidden_refs = source_candidates(&out.workbook_before, 4);
        let forbidden_areas = source_candidates(&out.workbook_before, 8);
        for f in source_formulas {
            if f.shared {
                out.shared_formulas_skipped += 1;
            }
            let raw = &out.workbook_before[f.rgce.clone()];
            if f.unqualified.is_none() {
                if let Some((source_name, count)) = ordinary_future_call(raw, &f.tokens, &links) {
                    let args = count.checked_sub(1).context("User call is missing its selector")?;
                    let name = ordinary_future_name(source_name, args)
                        .with_context(|| format!("UNKNOWN: unresolved BIFF8 future-function selector {source_name} with {args} arguments at {}!R{}C{}", f.sheet, f.row + 1, f.col + 1))?;
                    let text = compose_ordinary_future_formula(&out.workbook_before, &links, &f, raw, name, args)?;
                    let key = (f.sheet, f.row, f.col);
                    if name == "_xlfn.XLOOKUP" {
                        out.scalar_xlookup_cells.insert(key.clone());
                    }
                    out.ordinary_cells.insert(key, text);
                    continue;
                }
            }
            let unpatched_reader_overflow = f.tokens.iter().any(|t| {
                matches!(t.kind, 0x24 | 0x3a)
                    && word(raw, t.start + if t.kind == 0x3a { 3 } else { 1 }) == u16::MAX
            });
            if let Some(reason) = f.unqualified {
                ensure!(
                    links.external.is_empty(),
                    "UNKNOWN: external-book workbook has unqualified formula scope at {}!R{}C{}: {}",
                    f.sheet,
                    f.row + 1,
                    f.col + 1,
                    reason
                );
                ensure!(
                    !reason.starts_with("truncated"),
                    "malformed ordinary formula {}!R{}C{}: {}",
                    f.sheet,
                    f.row + 1,
                    f.col + 1,
                    reason
                );
                ensure!(
                    !unpatched_reader_overflow,
                    "unqualified ordinary formula has reader-overflow row geometry at {}!R{}C{}: {}",
                    f.sheet,
                    f.row + 1,
                    f.col + 1,
                    reason
                );
                out.unqualified.push(UnqualifiedFormula {
                    sheet: f.sheet,
                    row: f.row,
                    col: f.col,
                    reason,
                });
                continue;
            }
            ensure!(
                !f.tokens
                    .iter()
                    .any(|t| t.kind == 0x24 && word(raw, t.start + 1) == u16::MAX),
                "ordinary 2D row65535 reader-overflow geometry requires its own qualified adapter"
            );
            // Calamine 0.37's BIFF8 PtgRef and PtgArea paths read the
            // two ColRelU flag bits in reverse order. Adapt the reader copy
            // only; source rendering, shared definitions and caches retain
            // their original bytes. Equal flag pairs need no change.
            for token in &f.tokens {
                let endpoints: &[usize] = match token.kind {
                    0x24 => &[4],
                    0x25 => &[6, 8],
                    0x19 if is_display_return(&raw[token.start..token.start + token.len]) => {
                        let at = f.rgce.start + token.start;
                        patches.push(Patch {
                            range: at..at + 4,
                            bytes: vec![0x19, 1, 0, 0],
                        });
                        continue;
                    }
                    _ => continue,
                };
                for &offset in endpoints {
                    let endpoint = token.start + offset;
                    let high = raw[endpoint];
                    if matches!(high, 0x40 | 0x80) {
                        let at = f.rgce.start + endpoint;
                        patches.push(Patch {
                            range: at..at + 1,
                            bytes: vec![high ^ 0xc0],
                        });
                    }
                }
            }
            // Independent scalar-literal codec, not placeholder restoration.
            // A complete ordinary rgce consisting solely of PtgStr retains
            // exactly its source characters; Excel doubles embedded quotes.
            // No reader byte, source cache or shared binding is changed.
            if f.tokens.len() == 1 && f.tokens[0].kind == 0x17 {
                let literal = f.tokens[0]
                    .literal
                    .as_ref()
                    .context("missing decoded scalar PtgStr")?;
                let text = format!("\"{}\"", literal.replace('"', "\"\""));
                ensure!(
                    out.literal_cells
                        .insert((f.sheet, f.row, f.col), text)
                        .is_none(),
                    "duplicate scalar-literal formula override"
                );
                continue;
            }
            let references: Vec<_> = f
                .tokens
                .iter()
                .filter(|t| matches!(t.kind, 0x39..=0x3b))
                .collect();
            if references.iter().any(|token| token.kind == 0x39) {
                ensure!(
                    out.workbook_before[f.rgce.start - 16..f.rgce.start - 8]
                        == [3, 0, 0, 0, 0, 0, 0xff, 0xff],
                    "UNKNOWN: external name consumer with a populated or noncanonical formula cache"
                );
            }
            let external_operands: BTreeSet<_> = references
                .iter()
                .filter_map(|t| {
                    links
                        .xtis
                        .get(usize::from(word(raw, t.start + 1)))
                        .filter(|x| links.external.get(x.book).is_some())
                        .map(|x| x.book)
                })
                .collect();
            if references.is_empty() {
                // Ordinary 2D expressions use the same source-token codec as
                // qualified 3D expressions. In particular, the reader swaps
                // Gt/Ge and the mixed-reference flags; repairing its rendered
                // string would also corrupt literals and cannot recover intent.
                // Compose the entire expression or retain an explicit gap;
                // source reader bytes and every FormulaValue remain untouched.
                let needs_source_text = f.tokens.iter().any(|t| {
                    matches!(t.kind, 0x03..=0x06 | 0x09..=0x0e | 0x12..=0x14)
                        || (t.kind == 0x24
                            && matches!(word(raw, t.start + 3) & 0xc000, 0x4000 | 0x8000))
                });
                if needs_source_text {
                    let qualified_names = || {
                        if links.external.is_empty() {
                            names
                                .get_or_init(|| {
                                    defined_names::Names::read(&out.workbook_before, &links).ok()
                                })
                                .as_ref()
                        } else {
                            None
                        }
                    };
                    match compose_workbook_formula(
                        raw,
                        &f.tokens,
                        &BTreeMap::new(),
                        str::to_owned,
                        qualified_names,
                    ) {
                        Ok(text) => {
                            ensure!(
                                out.ordinary_cells
                                    .insert((f.sheet, f.row, f.col), text)
                                    .is_none(),
                                "duplicate ordinary source-text override"
                            );
                        }
                        Err(reason) => out.unqualified.push(UnqualifiedFormula {
                            sheet: f.sheet,
                            row: f.row,
                            col: f.col,
                            reason: format!(
                                "ordinary expression composition not qualified: {reason}"
                            ),
                        }),
                    }
                }
                continue;
            }
            if f.tokens
                .iter()
                .any(|t| t.literal.as_ref().is_some_and(|s| s.contains('"')))
            {
                ensure!(
                    external_operands.is_empty(),
                    "UNKNOWN: quoted literal with external operands requires separate qualification"
                );
                ensure!(
                    !unpatched_reader_overflow,
                    "quoted-literal 3D expression cannot safely enter the reader before its own text-rendering qualification"
                );
                out.unqualified.push(UnqualifiedFormula {
                    sheet: f.sheet, row: f.row, col: f.col,
                    reason: "embedded double quotes in source PtgStr require independent literal serialization; no partial 3D fix applied".to_owned(),
                });
                continue;
            }
            // Qualify the entire expression before allocating or writing any
            // replacement. An external/unknown operand never gets a partial fix.
            let mut rendered = BTreeMap::new();
            let mut reason = None;
            for t in &references {
                match render_reference_with_scope(&links, raw, t, worksheet_formula_scope) {
                    Ok(text) => {
                        rendered.insert(t.start, text);
                    }
                    Err(error) => {
                        reason = Some(error);
                        break;
                    }
                }
            }
            let requires_independent_composition = !external_operands.is_empty()
                || f.tokens.iter().any(|token| {
                    token.kind == 0x29
                        || (0x09..=0x0e).contains(&token.kind)
                        || (token.kind == 0x22
                            && matches!(word(raw, token.start + 2), 0x0001 | 0x0064))
                });
            let independent_text = if reason.is_none() && requires_independent_composition {
                let qualified_names = || {
                    if links.external.is_empty() {
                        names
                            .get_or_init(|| {
                                defined_names::Names::read(&out.workbook_before, &links).ok()
                            })
                            .as_ref()
                    } else {
                        None
                    }
                };
                match compose_workbook_formula(
                    raw,
                    &f.tokens,
                    &rendered,
                    crate::escape_xstring,
                    qualified_names,
                ) {
                    Ok(text) => Some(text),
                    Err(error) => {
                        reason = Some(error);
                        None
                    }
                }
            } else {
                None
            };
            if let Some(reason) = reason {
                ensure!(
                    links.external.is_empty(),
                    "UNKNOWN: external-book formula composition failed at {}!R{}C{}: {}",
                    f.sheet,
                    f.row + 1,
                    f.col + 1,
                    reason
                );
                ensure!(
                    !unpatched_reader_overflow,
                    "unqualified 3D formula cannot safely enter the reader at {}!R{}C{}: {}",
                    f.sheet,
                    f.row + 1,
                    f.col + 1,
                    reason
                );
                out.unqualified.push(UnqualifiedFormula {
                    sheet: f.sheet,
                    row: f.row,
                    col: f.col,
                    reason,
                });
                continue;
            }
            let mut symbols = BTreeMap::new();
            used_external_books.extend(external_operands);
            for t in references {
                if let Some(xti) = links.xtis.get(usize::from(word(raw, t.start + 1))) {
                    links
                        .external
                        .note_name_sheet_use(xti.book, xti.first, xti.last, t.kind)?;
                }
                let width = t.len - 3;
                ensure!(matches!(width, 4 | 8), "unexpected 3D token width");
                let index = if width == 4 {
                    &mut ref_index
                } else {
                    &mut area_index
                };
                let forbidden = if width == 4 {
                    &forbidden_refs
                } else {
                    &forbidden_areas
                };
                let symbol = next_symbol(width, index, forbidden, &literals, &mut used)?;
                let text = rendered
                    .remove(&t.start)
                    .context("missing independently decoded 3D reference")?;
                let mut bytes = vec![0x17, u8::try_from(width)?, 0];
                bytes.extend_from_slice(symbol.as_bytes());
                ensure!(
                    bytes.len() == t.len,
                    "3D symbol substitution changed token length"
                );
                patches.push(Patch {
                    range: f.rgce.start + t.start..f.rgce.start + t.start + t.len,
                    bytes,
                });
                symbols.insert(symbol, text);
                out.patched_tokens += 1;
            }
            if independent_text.is_some() {
                out.independently_rendered_cells += 1;
            }
            ensure!(
                out.cells
                    .insert(
                        (f.sheet, f.row, f.col),
                        CellPlan {
                            symbols,
                            independent_text
                        }
                    )
                    .is_none(),
                "duplicate adapter cell plan"
            );
        }
        out.patched_cells = out.cells.len();
        ensure!(
            used_external_books == links.external.source_indices(),
            "UNKNOWN: unused/unqualified external-book graph"
        );
        out.external_links = links.external;
        out.literal_overrides = out.literal_cells.len();
        out.unqualified_formulas = out.unqualified.len();
        patches.sort_by_key(|p| p.range.start);
        let mut previous = 0;
        for patch in &patches {
            ensure!(
                patch.range.start >= previous && patch.range.end <= out.workbook_before.len(),
                "overlapping/out-of-range 3D patches"
            );
            ensure!(
                patch.bytes.len() == patch.range.len(),
                "non-equal-length 3D patch"
            );
            out.workbook_after[patch.range.clone()].copy_from_slice(&patch.bytes);
            previous = patch.range.end;
        }
        // Audit every byte outside the exact operand, column-flag and display-token spans.
        // FormulaValue, record headers, cce, jumps and styles remain unchanged.
        previous = 0;
        for patch in &patches {
            ensure!(
                out.workbook_before[previous..patch.range.start]
                    == out.workbook_after[previous..patch.range.start],
                "3D adapter changed non-operand bytes"
            );
            previous = patch.range.end;
        }
        ensure!(
            out.workbook_before[previous..] == out.workbook_after[previous..],
            "3D adapter changed trailing non-operand bytes"
        );
        ensure!(
            out.workbook_before.len() == out.workbook_after.len(),
            "3D adapter changed Workbook length"
        );
        if !patches.is_empty() {
            let original_container_len = out.reader_bytes.len();
            {
                let mut stream = container.open_stream(stream_name)?;
                stream.seek(SeekFrom::Start(0))?;
                stream.write_all(&out.workbook_after)?;
                stream.flush()?;
            }
            out.reader_bytes = container.into_inner().into_inner();
            ensure!(
                out.reader_bytes.len() == original_container_len,
                "3D adapter resized the CFB container"
            );
            // Verify the CFB writer did not resize or reinterpret the stream.
            let mut verify = cfb::CompoundFile::open(Cursor::new(out.reader_bytes.as_slice()))?;
            let mut observed = Vec::new();
            verify
                .open_stream(stream_name)?
                .read_to_end(&mut observed)?;
            ensure!(
                observed == out.workbook_after,
                "in-memory CFB 3D stream verification failed"
            );
        }
        out.audit()?;
        Ok(out)
    }

    pub(crate) fn defined_names(&self) -> Result<Option<defined_names::Names>> {
        if !self.is_biff8 {
            return Ok(None);
        }
        let links = globals(&self.workbook_before)?;
        defined_names::Names::read(&self.workbook_before, &links).map(Some)
    }

    fn unmodified(reader_bytes: Vec<u8>, workbook_before: Vec<u8>) -> Self {
        Self {
            reader_bytes,
            workbook_after: workbook_before.clone(),
            workbook_before,
            patched_cells: 0,
            patched_tokens: 0,
            unqualified_formulas: 0,
            shared_formulas_skipped: 0,
            independently_rendered_cells: 0,
            literal_overrides: 0,
            is_biff8: false,
            unqualified: Vec::new(),
            cells: BTreeMap::new(),
            literal_cells: BTreeMap::new(),
            ordinary_cells: BTreeMap::new(),
            scalar_xlookup_cells: BTreeSet::new(),
            external_links: ExternalBooks::default(),
        }
    }
    fn audit(&self) -> Result<()> {
        ensure!(
            self.ordinary_cells.keys().all(|key| {
                !self.cells.contains_key(key) && !self.literal_cells.contains_key(key)
            }),
            "ordinary source-text overrides must not overlap other text adapters"
        );
        ensure!(
            self.is_biff8 || self.ordinary_cells.is_empty(),
            "non-BIFF8 ordinary source-text override"
        );
        ensure!(
            self.literal_overrides == self.literal_cells.len(),
            "scalar-literal override audit mismatch"
        );
        ensure!(
            self.literal_cells
                .keys()
                .all(|key| !self.cells.contains_key(key)),
            "scalar-literal codec must not share a cell with placeholder restoration"
        );
        ensure!(
            self.patched_cells == self.cells.len(),
            "3D cell audit mismatch"
        );
        ensure!(
            self.patched_tokens == self.cells.values().map(|p| p.symbols.len()).sum::<usize>(),
            "3D token audit mismatch"
        );
        ensure!(
            self.unqualified_formulas == self.unqualified.len(),
            "3D qualification audit mismatch"
        );
        ensure!(
            self.shared_formulas_skipped <= self.unqualified_formulas,
            "3D shared skip audit mismatch"
        );
        ensure!(
            self.independently_rendered_cells
                == self
                    .cells
                    .values()
                    .filter(|p| p.independent_text.is_some())
                    .count(),
            "3D independent render audit mismatch"
        );
        ensure!(
            self.is_biff8 || self.patched_cells == 0,
            "non-BIFF8 adapter mutation"
        );
        for item in &self.unqualified {
            ensure!(
                !item.sheet.is_empty()
                    && item.row < 65536
                    && item.col < 256
                    && !item.reason.is_empty(),
                "invalid 3D unqualified-cell audit"
            );
        }
        Ok(())
    }

    pub fn resolve_for_xlsx(&self, sheet: &str, row: u32, col: u32, text: &str) -> Result<String> {
        if let Some(ordinary) = self.ordinary_cells.get(&(sheet.to_owned(), row, col)) {
            return Ok(crate::escape_xstring(ordinary));
        }
        if let Some(literal) = self.literal_cells.get(&(sheet.to_owned(), row, col)) {
            return Ok(crate::escape_xstring(literal));
        }
        let Some(plan) = self.cells.get(&(sheet.to_owned(), row, col)) else {
            return Ok(crate::escape_xstring(text));
        };
        if let Some(independent) = &plan.independent_text {
            return Ok(independent.clone());
        }
        ensure!(
            !text.is_empty() && !text.starts_with("Unrecognised formula"),
            "public reader could not compose a qualified 3D expression"
        );
        let mut result = String::new();
        // Symbols consist only of source-disjoint ASCII letters and digits.
        // Escape reader text first, then insert already encoded operands.
        let encoded = crate::escape_xstring(text);
        let mut chars = encoded.chars().peekable();
        let mut restored = BTreeMap::<&str, usize>::new();
        while let Some(ch) = chars.next() {
            if ch != '"' {
                result.push(ch);
                continue;
            }
            let mut original = String::from("\"");
            let mut literal = String::new();
            let mut closed = false;
            while let Some(next) = chars.next() {
                original.push(next);
                if next == '"' {
                    if chars.peek() == Some(&'"') {
                        chars.next();
                        original.push('"');
                        literal.push('"');
                    } else {
                        closed = true;
                        break;
                    }
                } else {
                    literal.push(next);
                }
            }
            ensure!(closed, "unterminated public-reader formula string");
            if let Some(reference) = plan.symbols.get(&literal) {
                result.push_str(reference);
                *restored
                    .entry(plan.symbols.get_key_value(&literal).unwrap().0.as_str())
                    .or_default() += 1;
            } else {
                result.push_str(&original);
            }
        }
        for symbol in plan.symbols.keys() {
            ensure!(
                restored.get(symbol.as_str()) == Some(&1),
                "3D placeholder missing or duplicated in public-reader expression"
            );
        }
        Ok(result)
    }

    pub(crate) fn is_scalar_xlookup(&self, sheet: &str, row: u32, col: u32) -> bool {
        self.scalar_xlookup_cells
            .contains(&(sheet.to_owned(), row, col))
    }

    pub fn apply_external_graph(&self, editor: &mut crate::XlsxEditor) -> Result<()> {
        self.external_links.apply(editor)
    }
}
