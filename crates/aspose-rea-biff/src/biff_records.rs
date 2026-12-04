//! Minimal BIFF8 workbook-stream reader for conversion-fidelity fields.
//!
//! Calamine supplies values, formula text, merges, and defined names; this
//! module reads the record-level layout fields Calamine's public API does not
//! expose: page setup (SETUP, WSBOOL, HEADER, FOOTER, margin records) and
//! column widths (COLINFO). Record layouts follow the published MS-XLS record
//! descriptions and are cross-checked against real workbook fixtures; the
//! `biff-dump` CLI subcommand prints the parsed values for such checks.

use anyhow::{ensure, Context, Result};
use std::collections::BTreeMap;
use std::io::Read;
use std::path::Path;

#[path = "xls_protection_conversion.rs"]
mod protection;
#[path = "xls_worksheet_records.rs"]
mod worksheet_records;
pub use worksheet_records::{EmbeddedChartRange, WorksheetRootCursor};

const RECORD_EOF: u16 = 0x000A;
const RECORD_HEADER: u16 = 0x0014;
const RECORD_FOOTER: u16 = 0x0015;
/// Margin record ids as written by Excel (f64 inches). Verified against
/// Excel COM-generated workbooks with asymmetric margins: 0x0026 carried the
/// requested left margin and 0x0027 the right one; see
/// `comparison/biff8-print-com/`.
const RECORD_LEFT_MARGIN: u16 = 0x0026;
const RECORD_RIGHT_MARGIN: u16 = 0x0027;
const RECORD_TOP_MARGIN: u16 = 0x0028;
const RECORD_BOTTOM_MARGIN: u16 = 0x0029;
const RECORD_PRINT_ROW_COL: u16 = 0x002A;
const RECORD_PRINT_GRID: u16 = 0x002B;
const RECORD_CONTINUE: u16 = 0x003C;
const RECORD_PLS: u16 = 0x004D;
const RECORD_HEADER_FOOTER: u16 = 0x089C;
/// HCENTER/VCENTER print-centering flag records (u16 payload, 1 = on).
const RECORD_HCENTER: u16 = 0x0083;
const RECORD_VCENTER: u16 = 0x0084;
const RECORD_COLINFO: u16 = 0x007D;
const RECORD_WSBOOL: u16 = 0x0081;
/// Style records (globals): FONT, PALETTE, XF, FORMAT.
const RECORD_FONT: u16 = 0x0031;
const RECORD_PALETTE: u16 = 0x0092;
const RECORD_XF: u16 = 0x00E0;
const RECORD_FORMAT: u16 = 0x041E;
/// Cell records carrying a leading (row, col, ixfe) triple.
const RECORD_FORMULA: u16 = 0x0006;
const RECORD_MULRK: u16 = 0x00BD;
const RECORD_MULBLANK: u16 = 0x00BE;
const RECORD_NUMBER: u16 = 0x0203;
const RECORD_BLANK: u16 = 0x0201;
const RECORD_BOOLERR: u16 = 0x0205;
const RECORD_LABELSST: u16 = 0x00FD;
const RECORD_RK: u16 = 0x027E;
const RECORD_BOUNDSHEET: u16 = 0x0085;
/// Workbook-global Date1904, observed as a two-byte 0/1 Boolean.
const RECORD_DATE_1904: u16 = 0x0022;
/// SETUP record id, exposed for the `biff-dump` hex probe.
pub const SETUP_ID: u16 = 0x00A1;
const RECORD_DEFAULT_ROW_HEIGHT: u16 = 0x0225;
const RECORD_BOF: u16 = 0x0809;

/// BIFF8 workbook-globals BOF substream type.
const BOF_TYPE_GLOBALS: u16 = 0x0005;
/// BIFF8 worksheet BOF substream type.
const BOF_TYPE_WORKSHEET: u16 = 0x0010;
/// BIFF8 BOF version field.
const BOF_VERSION_BIFF8: u16 = 0x0600;

/// SETUP grbit bit 1 (`fPortrait`): 1 = portrait, 0 = landscape. Verified
/// against Excel COM-generated workbooks (portrait custom file `grbit=0x0082`,
/// landscape custom file `grbit=0x0000`).
const SETUP_GRBIT_PORTRAIT: u16 = 0x0002;
/// SETUP grbit bit 0 (`fLeftToRight`): 1 = over, then down.
const SETUP_GRBIT_OVER_THEN_DOWN: u16 = 0x0001;
/// SETUP fNoPls declares the printer-specific fields undefined.
const SETUP_GRBIT_NO_PRINTER_SETTINGS: u16 = 0x0004;
/// FONT bit 0 is undefined; italic is bit 1. Weight is stored separately.
const FONT_GRBIT_ITALIC: u16 = 0x0002;
/// FONT color index for "automatic" (no explicit color).
pub const FONT_COLOR_AUTO: u16 = 0x7FFF;
/// WSBOOL fit word bit 8 (`fFitToPage`): fit printing to page counts. Excel
/// writes a 2-byte WSBOOL holding only the fit word (`0x04c1` scale mode,
/// `0x05c1` fit mode on COM-generated files); 16-byte payloads put this word
/// second.
const WSBOOL2_FIT_TO_PAGE: u16 = 0x0100;
/// SETUP stub marker: Excel stores `paperSize=0` and uninitialized scale,
/// xdpi, ydpi, and copies fields when a sheet's PageSetup was never edited.
const SETUP_PAPER_SIZE_DEFAULT: u16 = 0;
/// COLINFO flag bit 0 (`fHidden`).
const COLINFO_FLAG_HIDDEN: u16 = 0x0001;

#[derive(Debug, Clone, PartialEq)]
pub struct PageSetupRecord {
    pub paper_size: u16,
    pub scale: u16,
    pub page_start: u16,
    pub fit_to_width: u16,
    pub fit_to_height: u16,
    pub over_then_down: bool,
    pub portrait: bool,
    pub header_margin_in: f64,
    pub footer_margin_in: f64,
    pub copies: u16,
    pub(crate) horizontal_dpi: u16,
    pub(crate) vertical_dpi: u16,
    pub(crate) flags: u16,
}

impl PageSetupRecord {
    /// True for the never-customized SETUP stub Excel writes with
    /// `paperSize=0` and uninitialized tail fields; such sheets carry no
    /// explicit page setup to convert.
    pub fn is_stub(&self) -> bool {
        setup_is_stub(self.paper_size)
    }

    pub(crate) fn printer_settings_undefined(&self) -> bool {
        self.flags & SETUP_GRBIT_NO_PRINTER_SETTINGS != 0
    }
}

#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct SheetMarginsIn {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
}

#[derive(Debug, Clone, PartialEq)]
pub struct ColumnInfo {
    pub first: u16,
    pub last: u16,
    pub width_chars_256: u16,
    pub hidden: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct ManualPageBreak {
    pub(crate) index: u16,
    pub(crate) start: u16,
    pub(crate) end: u16,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ExtendedPrintHeaderFooter {
    pub(crate) different_odd_even: bool,
    pub(crate) different_first: bool,
    pub(crate) scale_with_doc: bool,
    pub(crate) align_with_margins: bool,
    pub(crate) even_header: String,
    pub(crate) even_footer: String,
    pub(crate) first_header: String,
    pub(crate) first_footer: String,
}

#[derive(Debug, Clone, Default, PartialEq)]
pub struct SheetPrintLayout {
    pub setup: Option<PageSetupRecord>,
    pub(crate) printer_settings: Option<Vec<u8>>,
    pub fit_to_page: Option<bool>,
    pub(crate) row_breaks: Option<Vec<ManualPageBreak>>,
    pub(crate) column_breaks: Option<Vec<ManualPageBreak>>,
    pub margins: Option<SheetMarginsIn>,
    pub header: Option<String>,
    pub footer: Option<String>,
    pub(crate) print_headings: bool,
    pub(crate) print_gridlines: bool,
    pub(crate) extended_header_footer: Option<ExtendedPrintHeaderFooter>,
    pub center_horizontally: Option<bool>,
    pub center_vertically: Option<bool>,
    pub columns: Vec<ColumnInfo>,
    pub default_row_height_pt: Option<f64>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct SheetLayoutEntry {
    pub name: String,
    pub hidden: bool,
    pub is_worksheet: bool,
    pub print: SheetPrintLayout,
}

#[derive(Debug, Clone, Default)]
pub struct BiffWorkbookLayout {
    pub sheets: Vec<SheetLayoutEntry>,
    pub date_1904: bool,
}

impl BiffWorkbookLayout {
    pub fn find(&self, name: &str) -> Option<&SheetLayoutEntry> {
        self.sheets.iter().find(|sheet| sheet.name == name)
    }
}

#[derive(Debug)]
pub struct Record<'a> {
    pub id: u16,
    /// Byte offset of the record header inside the workbook stream.
    pub offset: usize,
    pub data: &'a [u8],
}

impl Record<'_> {
    pub fn end(&self) -> usize {
        self.offset + 4 + self.data.len()
    }
}

/// True when the SETUP payload is the "never customized" stub Excel writes:
/// `paperSize=0` with uninitialized scale/xdpi/ydpi/copies fields (the scale
/// junk differs between writer sessions, e.g. 270 vs 285).
fn setup_is_stub(paper_size: u16) -> bool {
    paper_size == SETUP_PAPER_SIZE_DEFAULT
}

/// BIFF `XLUnicodeString`: u16 character count, one flags byte, then Latin-1
/// or UTF-16LE characters. HEADER/FOOTER use this form; BOUNDSHEET names use
/// the short (1-byte length) variant parsed by [`parse_short_unicode_string`].
pub fn parse_xl_unicode_string(data: &[u8]) -> Result<String> {
    ensure!(
        data.len() >= 3,
        "XLUnicodeString needs at least a u16 length and flags byte"
    );
    let chars = read_u16(data, 0) as usize;
    let high_byte = data[2] & 0x01 != 0;
    let payload = &data[3..];
    if high_byte {
        ensure!(
            payload.len() >= chars * 2,
            "UTF-16 string payload shorter than declared length"
        );
        let units = payload[..chars * 2]
            .chunks_exact(2)
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect::<Vec<_>>();
        String::from_utf16(&units).context("UTF-16 string payload")
    } else {
        ensure!(
            payload.len() >= chars,
            "Latin-1 string payload shorter than declared length"
        );
        Ok(payload[..chars].iter().map(|byte| *byte as char).collect())
    }
}

pub struct RecordCursor<'a> {
    data: &'a [u8],
    pos: usize,
}

impl<'a> RecordCursor<'a> {
    pub fn new(data: &'a [u8]) -> Self {
        Self { data, pos: 0 }
    }
}

impl<'a> Iterator for RecordCursor<'a> {
    type Item = Result<Record<'a>>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.pos == self.data.len() {
            return None;
        }
        if self.pos + 4 > self.data.len() {
            return Some(Err(anyhow::anyhow!(
                "truncated record header at offset {}",
                self.pos
            )));
        }
        let bytes = &self.data[self.pos..];
        let id = u16::from_le_bytes([bytes[0], bytes[1]]);
        let size = u16::from_le_bytes([bytes[2], bytes[3]]) as usize;
        if self.pos + 4 + size > self.data.len() {
            return Some(Err(anyhow::anyhow!(
                "record {id:#06x} at offset {} declares {size} bytes beyond stream end",
                self.pos
            )));
        }
        let record = Record {
            id,
            offset: self.pos,
            data: &bytes[4..4 + size],
        };
        self.pos = record.end();
        Some(Ok(record))
    }
}

fn read_u16(data: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([data[at], data[at + 1]])
}

fn read_u32(data: &[u8], at: usize) -> u32 {
    u32::from_le_bytes([data[at], data[at + 1], data[at + 2], data[at + 3]])
}

fn read_f64(data: &[u8], at: usize) -> f64 {
    f64::from_le_bytes(data[at..at + 8].try_into().expect("f64 slice"))
}

/// BIFF short string (`XLUnicodeString` with 1-byte length): one length byte,
/// one flags byte (`fHighByte` in bit 0), then Latin-1 or UTF-16LE characters.
pub fn parse_short_unicode_string(data: &[u8]) -> Result<String> {
    ensure!(
        data.len() >= 2,
        "short string needs at least a length and flags byte"
    );
    let chars = data[0] as usize;
    let high_byte = data[1] & 0x01 != 0;
    let payload = &data[2..];
    if high_byte {
        ensure!(
            payload.len() >= chars * 2,
            "UTF-16 string payload shorter than declared length"
        );
        let units = payload[..chars * 2].to_vec();
        let units = units
            .chunks_exact(2)
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect::<Vec<_>>();
        String::from_utf16(&units).context("UTF-16 string payload")
    } else {
        ensure!(
            payload.len() >= chars,
            "Latin-1 string payload shorter than declared length"
        );
        Ok(payload[..chars].iter().map(|byte| *byte as char).collect())
    }
}

/// Reads the `Workbook`/`Book` CFB stream bytes of a `.xls` file.
pub fn read_workbook_stream(path: &Path) -> Result<Vec<u8>> {
    let mut container =
        cfb::open(path).with_context(|| format!("open compound file {}", path.display()))?;
    let stream_name = ["Workbook", "Book"]
        .into_iter()
        .find(|name| container.exists(name))
        .with_context(|| {
            format!(
                "compound file {} contains neither a Workbook nor a Book stream",
                path.display()
            )
        })?;
    let mut bytes = Vec::new();
    container
        .open_stream(stream_name)
        .with_context(|| format!("open {stream_name} stream"))?
        .read_to_end(&mut bytes)
        .with_context(|| format!("read {stream_name} stream"))?;
    ensure!(
        bytes.len() > 4,
        "{} stream is too short to hold records",
        stream_name
    );
    Ok(bytes)
}

/// Reads the workbook layout when the stream is BIFF8; `Ok(None)` for older
/// BIFF streams whose layout records this reader does not support. Corrupt
/// BIFF8 streams still fail loudly.
pub fn read_layout_if_biff8(path: &Path) -> Result<Option<BiffWorkbookLayout>> {
    let stream = read_workbook_stream(path)?;
    match stream_biff_version(&stream)? {
        BOF_VERSION_BIFF8 => parse_layout(&stream).map(Some),
        _ => Ok(None),
    }
}

/// Returns the BOF version word of the workbook stream.
fn stream_biff_version(stream: &[u8]) -> Result<u16> {
    let mut cursor = RecordCursor::new(stream);
    let first = cursor
        .next()
        .transpose()?
        .context("workbook stream is empty")?;
    ensure!(
        first.id == RECORD_BOF && first.data.len() >= 4,
        "workbook stream does not start with a BOF record"
    );
    Ok(read_u16(first.data, 0))
}

/// Checks the stream's leading BOF and returns its (version, substream type).
fn stream_bof(stream: &[u8]) -> Result<(u16, u16)> {
    let mut cursor = RecordCursor::new(stream);
    let first = cursor
        .next()
        .transpose()?
        .context("workbook stream is empty")?;
    ensure!(
        first.id == RECORD_BOF && first.data.len() >= 4,
        "workbook stream does not start with a BOF record"
    );
    Ok((read_u16(first.data, 0), read_u16(first.data, 2)))
}

/// Splits a workbook stream into the globals records and per-sheet
/// (start, end, grbit, name) ranges, ordered by substream position.
pub(crate) fn stream_sheet_ranges(
    stream: &[u8],
) -> Result<(Vec<(u16, usize, usize)>, Vec<(u32, u32, u16, String)>)> {
    let cursor = RecordCursor::new(stream);
    let mut sheet_headers: Vec<(u32, u16, String)> = Vec::new();
    let mut globals_records: Vec<(u16, usize, usize)> = Vec::new();
    let mut globals_closed = false;
    for record in cursor {
        let record = record?;
        if !globals_closed {
            globals_records.push((record.id, record.offset, record.data.len()));
            if record.id == RECORD_BOUNDSHEET {
                sheet_headers.push(parse_boundsheet(record.data)?);
            } else if record.id == RECORD_EOF {
                globals_closed = true;
            }
        } else {
            break;
        }
    }
    ensure!(
        !sheet_headers.is_empty(),
        "workbook stream has no BOUNDSHEET records"
    );

    let mut sorted = sheet_headers;
    sorted.sort_by_key(|entry| entry.0);
    let mut ranges: Vec<(u32, u32, u16, String)> = Vec::new();
    for (index, (position, grbit, name)) in sorted.iter().enumerate() {
        let end = sorted
            .get(index + 1)
            .map(|(next_position, _, _)| *next_position)
            .unwrap_or(stream.len() as u32);
        ranges.push((*position, end, *grbit, name.clone()));
    }
    Ok((globals_records, ranges))
}

/// Parses the layout fields of every worksheet in a BIFF8 workbook stream.
pub fn parse_layout(stream: &[u8]) -> Result<BiffWorkbookLayout> {
    let (version, bof_type) = stream_bof(stream)?;
    ensure!(
        version == BOF_VERSION_BIFF8,
        "only BIFF8 streams are supported for layout extraction, found version {version:#06x}"
    );
    ensure!(
        bof_type == BOF_TYPE_GLOBALS,
        "stream does not start with workbook-globals substream, found type {bof_type:#06x}"
    );

    let (globals, sheet_ranges) = stream_sheet_ranges(stream)?;
    let mut layout = BiffWorkbookLayout::default();
    let mut date_mode_seen = false;
    for (id, offset, size) in globals {
        if id == RECORD_DATE_1904 {
            ensure!(!date_mode_seen, "duplicate Date1904 record");
            ensure!(size == 2, "Date1904 payload must be two bytes");
            let flag = read_u16(stream, offset + 4);
            ensure!(flag <= 1, "invalid Date1904 Boolean {flag}");
            layout.date_1904 = flag == 1;
            date_mode_seen = true;
        }
    }
    for (start, end, grbit, name) in sheet_ranges {
        ensure!(
            start < end && (end as usize) <= stream.len(),
            "worksheet substream {name:?} has invalid bounds {start}..{end}"
        );
        let print = parse_sheet_layout(&stream[start as usize..end as usize])
            .with_context(|| format!("worksheet {name:?} substream at {start}..{end}"))?;
        layout.sheets.push(SheetLayoutEntry {
            name,
            hidden: grbit & 0x0003 != 0,
            is_worksheet: (grbit >> 2) & 0x0F == 0,
            print,
        });
    }
    Ok(layout)
}

/// Parses one BOUNDSHEET record payload: stream position, flags, sheet name.
fn parse_boundsheet(data: &[u8]) -> Result<(u32, u16, String)> {
    ensure!(
        data.len() >= 8,
        "BOUNDSHEET record payload too short ({} bytes)",
        data.len()
    );
    let position = read_u32(data, 0);
    let grbit = read_u16(data, 4);
    let name = parse_short_unicode_string(&data[6..])?;
    Ok((position, grbit, name))
}

/// Parses the layout records of one worksheet substream.
fn parse_sheet_layout(records: &[u8]) -> Result<SheetPrintLayout> {
    let mut layout = SheetPrintLayout::default();
    let mut left: Option<f64> = None;
    let mut right: Option<f64> = None;
    let mut top: Option<f64> = None;
    let mut bottom: Option<f64> = None;
    let mut sheet_bof_seen = false;
    let mut printer = None;
    let mut setup = None;
    let mut duplicate_printer = false;
    let mut duplicate_setup = false;

    for record in WorksheetRootCursor::new(records) {
        let record = record.context("worksheet substream records")?;
        match record.id {
            RECORD_BOF => {
                ensure!(
                    !sheet_bof_seen,
                    "worksheet substream contains more than one BOF record"
                );
                sheet_bof_seen = true;
                if record.data.len() >= 4 {
                    let bof_type = read_u16(record.data, 2);
                    ensure!(
                        bof_type == BOF_TYPE_WORKSHEET,
                        "substream BOF type {bof_type:#06x} is not a worksheet"
                    );
                }
            }
            SETUP_ID => {
                duplicate_setup |= setup.replace((record.offset, record.data.len())).is_some();
                layout.setup = Some(parse_setup(record.data)?);
            }
            RECORD_PLS => duplicate_printer |= printer.replace(record).is_some(),
            0x001b | 0x001a => {
                let row_breaks = record.id == 0x001b;
                let target = if row_breaks {
                    &mut layout.row_breaks
                } else {
                    &mut layout.column_breaks
                };
                ensure!(
                    target.is_none(),
                    "duplicate manual page-break record at {}",
                    record.offset
                );
                *target = Some(
                    parse_manual_page_breaks(record.data, row_breaks)
                        .with_context(|| format!("manual page breaks at {}", record.offset))?,
                );
            }
            RECORD_WSBOOL => layout.fit_to_page = Some(parse_wsbool(record.data)),
            RECORD_PRINT_ROW_COL | RECORD_PRINT_GRID => {
                ensure!(record.data.len() == 2, "invalid BIFF print flag length");
                // MS-XLS PrintGrid gives meaning to bit 0 only. PrintRowCol
                // carries a Boolean whose defined values are 0 and 1.
                let enabled = read_u16(record.data, 0) & 1 != 0;
                if record.id == RECORD_PRINT_ROW_COL {
                    layout.print_headings = enabled;
                } else {
                    layout.print_gridlines = enabled;
                }
            }
            RECORD_HEADER_FOOTER => match parse_extended_header_footer(record.data) {
                Ok(header_footer) if layout.extended_header_footer.is_none() => {
                    layout.extended_header_footer = Some(header_footer);
                }
                Ok(_) => eprintln!(
                    "print-header-footer-open offset={} duplicate record",
                    record.offset
                ),
                Err(error) => eprintln!(
                    "print-header-footer-open offset={} {error:#}",
                    record.offset
                ),
            },
            RECORD_HEADER => {
                // Excel writes HEADER/FOOTER with a zero-size payload for an
                // empty string; an absent record and an empty record are
                // equivalent, so map both to None.
                layout.header = if record.data.is_empty() {
                    None
                } else {
                    Some(parse_xl_unicode_string(record.data).with_context(|| {
                        format!(
                            "HEADER record at offset {} has payload {} bytes",
                            record.offset,
                            record.data.len()
                        )
                    })?)
                }
            }
            RECORD_FOOTER => {
                layout.footer = if record.data.is_empty() {
                    None
                } else {
                    Some(parse_xl_unicode_string(record.data).with_context(|| {
                        format!(
                            "FOOTER record at offset {} has payload {} bytes",
                            record.offset,
                            record.data.len()
                        )
                    })?)
                }
            }
            RECORD_LEFT_MARGIN => left = Some(margin(record.data, "left")?),
            RECORD_RIGHT_MARGIN => right = Some(margin(record.data, "right")?),
            RECORD_TOP_MARGIN => top = Some(margin(record.data, "top")?),
            RECORD_BOTTOM_MARGIN => bottom = Some(margin(record.data, "bottom")?),
            RECORD_HCENTER => {
                layout.center_horizontally =
                    Some(record.data.len() >= 2 && read_u16(record.data, 0) != 0);
            }
            RECORD_VCENTER => {
                layout.center_vertically =
                    Some(record.data.len() >= 2 && read_u16(record.data, 0) != 0);
            }
            RECORD_COLINFO => layout.columns.push(parse_colinfo(record.data)?),
            RECORD_DEFAULT_ROW_HEIGHT => {
                // Excel writes [flags u16][miyRw u16]: the default height in
                // twips sits at offset 2 (285 = 14.25pt on COM-generated
                // files). Fall back to offset 0 for 2-byte variants.
                if record.data.len() >= 4 {
                    layout.default_row_height_pt = Some(f64::from(read_u16(record.data, 2)) / 20.0);
                } else if record.data.len() >= 2 {
                    layout.default_row_height_pt = Some(f64::from(read_u16(record.data, 0)) / 20.0);
                }
            }
            RECORD_EOF => break,
            _ => {}
        }
    }

    if let Some(record) = printer {
        let result = if duplicate_printer || duplicate_setup {
            Err(anyhow::anyhow!("multiple worksheet Pls or Setup records"))
        } else {
            parse_printer_settings(records, &record, setup)
        };
        match result {
            Ok(bytes) => layout.printer_settings = Some(bytes),
            Err(error) => eprintln!("printer-settings-open offset={} {error:#}", record.offset),
        }
    }

    if let (Some(left), Some(right), Some(top), Some(bottom)) = (left, right, top, bottom) {
        layout.margins = Some(SheetMarginsIn {
            left,
            right,
            top,
            bottom,
        });
    } else if (left, right, top, bottom) == (None, None, None, None)
        && !duplicate_setup
        && setup.is_some_and(|(_, size)| size == 34)
        && layout
            .setup
            .as_ref()
            .is_some_and(PageSetupRecord::printer_settings_undefined)
    {
        // The fixed net48 reference uses these outer defaults for a BIFF8
        // sheet with no outer margin records and undefined printer settings.
        layout.margins = Some(SheetMarginsIn {
            left: 0.75,
            right: 0.75,
            top: 1.0,
            bottom: 1.0,
        });
    }
    Ok(layout)
}

/// Read the worksheet's MS-XLS Pls payload and its contiguous Continue records.
fn parse_printer_settings(
    sheet: &[u8],
    record: &Record<'_>,
    setup: Option<(usize, usize)>,
) -> Result<Vec<u8>> {
    const DEVMODE_W_SIZE: usize = 220;
    const MAX_SIZE: usize = DEVMODE_W_SIZE + u16::MAX as usize;

    let (setup_offset, setup_size) = setup.context("Pls without worksheet Setup")?;
    ensure!(
        record.end() <= setup_offset && setup_size == 34,
        "Pls without a following BIFF8 Setup"
    );
    // The fixed reference omits Pls when its required zero prefix is nonzero.
    let data = record
        .data
        .strip_prefix(&[0, 0])
        .context("missing zero Pls prefix")?;
    let mut bytes = data.to_vec();
    for continuation in RecordCursor::new(&sheet[record.end()..setup_offset]) {
        let continuation = continuation?;
        if continuation.id != RECORD_CONTINUE {
            break;
        }
        ensure!(
            bytes.len() + continuation.data.len() <= MAX_SIZE,
            "Pls DEVMODEW larger than its size fields allow"
        );
        bytes.extend_from_slice(continuation.data);
    }
    ensure!(bytes.len() >= DEVMODE_W_SIZE, "Pls DEVMODEW too short");
    let public_size = usize::from(read_u16(&bytes, 68));
    let private_size = usize::from(read_u16(&bytes, 70));
    ensure!(
        public_size == DEVMODE_W_SIZE && bytes.len() == public_size + private_size,
        "Pls does not match the qualified DEVMODEW sizes"
    );
    Ok(bytes)
}

/// Default worksheet scope of the MS-XLS HeaderFooter future record.
fn parse_extended_header_footer(record: &[u8]) -> Result<ExtendedPrintHeaderFooter> {
    ensure!(record.len() >= 38, "short HeaderFooter record");
    ensure!(
        read_u16(record, 0) == RECORD_HEADER_FOOTER,
        "invalid HeaderFooter future-record type"
    );
    ensure!(
        record[12..28].iter().all(|byte| *byte == 0),
        "custom sheet-view HeaderFooter is unqualified"
    );
    let flags = read_u16(record, 28);
    let counts = [30, 32, 34, 36].map(|offset| usize::from(read_u16(record, offset)));
    let different_odd_even = flags & 1 != 0;
    let different_first = flags & 2 != 0;
    ensure!(
        (different_odd_even || counts[..2] == [0, 0]) && (different_first || counts[2..] == [0, 0]),
        "HeaderFooter text belongs to a disabled page scope"
    );
    let mut strings = &record[38..];
    let mut read_text = |count| -> Result<String> {
        if count == 0 {
            return Ok(String::new());
        }
        ensure!(count <= 255, "HeaderFooter text exceeds 255 UTF-16 units");
        ensure!(
            strings.len() >= 3 && usize::from(read_u16(strings, 0)) == count,
            "HeaderFooter text disagrees with its declared length"
        );
        let width = if strings[2] & 1 == 0 { 1 } else { 2 };
        let length = 3 + count * width;
        let data = strings.get(..length).context("short HeaderFooter text")?;
        strings = &strings[length..];
        parse_xl_unicode_string(data)
    };
    let result = ExtendedPrintHeaderFooter {
        different_odd_even,
        different_first,
        scale_with_doc: flags & 4 != 0,
        align_with_margins: flags & 8 != 0,
        even_header: read_text(counts[0])?,
        even_footer: read_text(counts[1])?,
        first_header: read_text(counts[2])?,
        first_footer: read_text(counts[3])?,
    };
    ensure!(strings.is_empty(), "extra bytes in HeaderFooter text");
    Ok(result)
}

/// MS-XLS HorizontalPageBreaks and VerticalPageBreaks are arrays
/// of six-byte entries, sorted by position and span start.
fn parse_manual_page_breaks(data: &[u8], rows: bool) -> Result<Vec<ManualPageBreak>> {
    ensure!(data.len() >= 2, "missing manual page-break count");
    let count = usize::from(read_u16(data, 0));
    let limit = if rows { 1026 } else { 255 };
    ensure!(
        count <= limit && data.len() == 2 + 6 * count,
        "invalid manual page-break count or size"
    );
    let mut breaks: Vec<ManualPageBreak> = Vec::with_capacity(count);
    for entry in data[2..].chunks_exact(6) {
        let page_break = ManualPageBreak {
            index: read_u16(entry, 0),
            start: read_u16(entry, 2),
            end: read_u16(entry, 4),
        };
        ensure!(
            page_break.start <= page_break.end
                && if rows {
                    page_break.end <= 255
                } else {
                    page_break.index <= 255
                },
            "invalid manual page-break coordinate or span"
        );
        ensure!(
            breaks
                .last()
                .is_none_or(|previous| previous.index < page_break.index
                    || previous.index == page_break.index && previous.end < page_break.start),
            "unsorted or overlapping manual page breaks"
        );
        breaks.push(page_break);
    }
    Ok(breaks)
}

/// Parses a BIFF8 SETUP record.
///
/// Excel writes 34 bytes: ten u16 fields, two f64 margins, and copies. Some
/// writers pad the record, so any payload of at least 34 bytes is accepted;
/// the documented field offsets are unchanged either way.
fn parse_setup(data: &[u8]) -> Result<PageSetupRecord> {
    ensure!(
        data.len() >= 34,
        "SETUP record payload too short ({} bytes)",
        data.len()
    );
    let grbit = read_u16(data, 10);
    Ok(PageSetupRecord {
        paper_size: read_u16(data, 0),
        scale: read_u16(data, 2),
        page_start: read_u16(data, 4),
        fit_to_width: read_u16(data, 6),
        fit_to_height: read_u16(data, 8),
        over_then_down: grbit & SETUP_GRBIT_OVER_THEN_DOWN != 0,
        portrait: grbit & SETUP_GRBIT_PORTRAIT != 0,
        header_margin_in: read_f64(data, 16),
        footer_margin_in: read_f64(data, 24),
        copies: read_u16(data, 32),
        horizontal_dpi: read_u16(data, 12),
        vertical_dpi: read_u16(data, 14),
        flags: grbit,
    })
}

/// Reads the `fFitToPage` flag from a WSBOOL record payload. Excel writes a
/// 2-byte payload containing only the fit word; 16-byte payloads put that
/// word second.
fn parse_wsbool(data: &[u8]) -> bool {
    if data.len() >= 4 {
        read_u16(data, 2) & WSBOOL2_FIT_TO_PAGE != 0
    } else if data.len() == 2 {
        read_u16(data, 0) & WSBOOL2_FIT_TO_PAGE != 0
    } else {
        false
    }
}

fn margin(data: &[u8], name: &str) -> Result<f64> {
    ensure!(
        data.len() >= 8,
        "{name} margin record payload too short ({} bytes)",
        data.len()
    );
    let value = read_f64(data, 0);
    ensure!(
        value.is_finite() && value >= 0.0,
        "{name} margin is not a finite nonnegative number: {value}"
    );
    Ok(value)
}

/// Parses a COLINFO record payload: first/last column, width, XF, flags.
fn parse_colinfo(data: &[u8]) -> Result<ColumnInfo> {
    ensure!(
        data.len() >= 10,
        "COLINFO record payload too short ({} bytes)",
        data.len()
    );
    let flags = read_u16(data, 8);
    Ok(ColumnInfo {
        first: read_u16(data, 0),
        last: read_u16(data, 2),
        width_chars_256: read_u16(data, 4),
        hidden: flags & COLINFO_FLAG_HIDDEN != 0,
    })
}

/// FONT fields, retaining raw weight/flags alongside conversion convenience
/// fields. `bold` follows the frozen Spire 16.7.0 700..=900 mapping, not bit 0.
#[derive(Debug, Clone, PartialEq)]
pub struct FontSpec {
    pub height_pt: f64,
    pub bold: bool,
    pub italic: bool,
    pub color_index: u16,
    pub name: String,
    pub flags: u16,
    pub weight: u16,
    pub strike: bool,
    pub escapement: u16,
    pub underline: u8,
    pub family: u8,
    pub charset: u8,
}

/// Raw alignment fields from the four-byte prefix of MS-XLS CellXF.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AlignmentSpec {
    pub horizontal: u8,
    pub vertical: u8,
    pub rotation: u8,
    pub indent: u8,
    pub reading_order: u8,
    pub wrap: bool,
    pub shrink: bool,
    pub justify_last: bool,
    /// Raw fAtrAlc: controls future parent-style updates in MS-XLS.
    pub f_atr_alc: bool,
}

/// Direct fields from one BIFF8 XF, retaining source alignment flags.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct XfSpec {
    pub font: u16,
    pub num_format: u16,
    pub is_style: bool,
    pub parent: u16,
    pub locked: bool,
    pub hidden: bool,
    pub quote_prefix: bool,
    pub pivot_button: bool,
    /// CellXF fAtr bits; the same raw StyleXF byte is unused in MS-XLS.
    pub attribute_flags: u8,
    pub f_atr_num: bool,
    pub fill_pattern: u8,
    pub fill_foreground: u8,
    pub fill_background: u8,
    /// Left, right, top, bottom, diagonal (MS-XLS CellXF).
    pub border_styles: [u8; 5],
    pub border_colors: [u8; 5],
    pub diagonal_flags: u8,
    pub alignment: AlignmentSpec,
}

/// Global style tables collected from the workbook-globals substream.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XfProperty {
    pub kind: u16,
    /// Exact ExtProp data, including ignored/reserved bytes.
    pub data: Vec<u8>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NamedStyleSpec {
    pub xf: u16,
    pub name: Option<String>,
    pub builtin: Option<(u8, u8)>,
    /// Complete StyleExt bytes. Structural validation and the frozen conversion
    /// policy are separate from the original STYLE/XF representation.
    pub extension: Option<Vec<u8>>,
}

/// Global style tables collected from the workbook-globals substream.
#[derive(Debug, Clone, Default)]
pub struct WorkbookStyles {
    pub fonts: Vec<FontSpec>,
    /// Format strings from FORMAT records, keyed by BIFF format index.
    pub formats: BTreeMap<u16, String>,
    /// Source FORMAT order and duplicates, retained independently of lookup.
    pub format_records: Vec<(u16, String)>,
    pub xfs: Vec<XfSpec>,
    pub named_styles: Vec<NamedStyleSpec>,
    /// PALETTE overrides: palette index → RGB.
    pub palette: BTreeMap<u16, [u8; 3]>,
    pub xf_extensions: BTreeMap<u16, Vec<XfProperty>>,
    /// Complete Theme payload (FRT header, version, embedded theme package).
    pub theme: Option<Vec<u8>>,
    /// Raw COUNTRY payloads, including duplicates/malformed extents. Script
    /// selection separately qualifies one four-byte current-country record.
    pub country_records: Vec<Vec<u8>>,
    /// TableStyles and any user-defined table-style records from BIFF8 globals.
    pub(crate) table_style_records: Vec<(u16, Vec<u8>)>,
    /// Unmodified workbook-global DXF payloads, in source index order.
    pub(crate) differential_formats: Vec<Vec<u8>>,
}

/// One worksheet's cell→XF-index mapping for the styled cell records.
pub type CellXfMap = BTreeMap<(u32, u32), u16>;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EmbeddedChartSource {
    pub sheet: String,
    /// Absolute workbook-stream byte offsets; original source is retained.
    pub range: EmbeddedChartRange,
}

/// Combined workbook content: layout, style tables, and per-sheet cell styles.
#[derive(Debug, Clone, Default)]
pub struct BiffWorkbook {
    pub layout: BiffWorkbookLayout,
    pub styles: WorkbookStyles,
    /// Per sheet name (BOUNDSHEET order): (row, col) → XF index.
    pub cell_xfes: Vec<(String, CellXfMap)>,
    pub shared_strings: crate::xls_strings::SharedStringTable,
    pub cell_shared_string_refs: Vec<(String, BTreeMap<(u32, u32), u32>)>,
    pub embedded_charts: Vec<EmbeddedChartSource>,
    pub(crate) protection: protection::Protection,
    /// Conditional rules carry inline differential formats, including CF12 and CFEx.
    pub(crate) has_inline_cf_records: bool,
    /// Worksheet records for potential table or PivotTable DXF consumers.
    pub(crate) has_sheet_dxf_consumer_records: bool,
}

/// Reads layout, style tables, and cell style mappings from a `.xls` file;
/// `Ok(None)` for non-BIFF8 streams, loud errors for corrupt BIFF8 content.
pub fn read_workbook(path: &Path) -> Result<Option<BiffWorkbook>> {
    let stream = read_workbook_stream(path)?;
    let (version, bof_type) = stream_bof(&stream)?;
    if version != BOF_VERSION_BIFF8 || bof_type != BOF_TYPE_GLOBALS {
        return Ok(None);
    }
    let layout = parse_layout(&stream)?;
    let styles = parse_globals_styles(&stream)?;
    let (global_records, sheet_ranges) = stream_sheet_ranges(&stream)?;
    let mut protection = protection::Protection::read_globals(&stream, &global_records)?;
    let shared_strings = crate::xls_strings::read_for_conversion(&stream)?;
    let mut cell_xfes = Vec::new();
    let mut cell_shared_string_refs = Vec::new();
    let mut embedded_charts = Vec::new();
    let mut has_inline_cf_records = false;
    let mut has_sheet_dxf_consumer_records = false;
    for (start, end, _, name) in sheet_ranges {
        ensure!(
            start < end && (end as usize) <= stream.len(),
            "worksheet substream {name:?} has invalid bounds {start}..{end}"
        );
        let map = parse_sheet_cell_xfes(&stream[start as usize..end as usize])
            .with_context(|| format!("worksheet {name:?} cell style records"))?;
        let mut refs = BTreeMap::new();
        let mut sheet_protection = protection::SheetState::default();
        let mut records = WorksheetRootCursor::new(&stream[start as usize..end as usize]);
        for record in records.by_ref() {
            let record = record?;
            if record.id == RECORD_EOF {
                break;
            }
            sheet_protection.observe(&record, start as usize, &name)?;
            // CondFmt/CF and CondFmt12/CF12/CFEx.
            has_inline_cf_records |= matches!(record.id, 0x01B0 | 0x01B1 | 0x0879..=0x087B);
            // SxView and Feature11/List12/Feature12.
            has_sheet_dxf_consumer_records |=
                matches!(record.id, 0x00B0 | 0x0872 | 0x0877 | 0x0878);
            if record.id == RECORD_LABELSST {
                ensure!(record.data.len() == 10, "invalid LABELSST length");
                let row = u32::from(read_u16(record.data, 0));
                let col = u32::from(read_u16(record.data, 2));
                let index = u32::from_le_bytes(record.data[6..10].try_into()?);
                ensure!(
                    col < 256 && (index as usize) < shared_strings.strings.len(),
                    "LABELSST outside SST/cell bounds"
                );
                ensure!(
                    refs.insert((row, col), index).is_none(),
                    "duplicate LABELSST cell"
                );
            }
        }
        protection.insert_sheet(&name, sheet_protection);
        for chart in records.embedded_charts() {
            embedded_charts.push(EmbeddedChartSource {
                sheet: name.clone(),
                range: EmbeddedChartRange {
                    bof_offset: chart.bof_offset + start as usize,
                    eof_offset: chart.eof_offset + start as usize,
                    end: chart.end + start as usize,
                    record_count: chart.record_count,
                },
            });
        }
        cell_shared_string_refs.push((name.clone(), refs));
        cell_xfes.push((name, map));
    }
    Ok(Some(BiffWorkbook {
        layout,
        styles,
        cell_xfes,
        shared_strings,
        cell_shared_string_refs,
        embedded_charts,
        protection,
        has_inline_cf_records,
        has_sheet_dxf_consumer_records,
    }))
}

/// Walks the globals substream collecting FONT/FORMAT/XF/PALETTE tables.
pub fn parse_globals_styles(stream: &[u8]) -> Result<WorkbookStyles> {
    let (version, bof_type) = stream_bof(stream)?;
    ensure!(
        version == BOF_VERSION_BIFF8,
        "only BIFF8 streams are supported for style extraction, found version {version:#06x}"
    );
    ensure!(
        bof_type == BOF_TYPE_GLOBALS,
        "stream does not start with workbook-globals substream, found type {bof_type:#06x}"
    );
    let mut styles = WorkbookStyles::default();
    let mut raw_xfs = Vec::new();
    let mut raw_extensions = Vec::new();
    let mut crc = None;
    for record in RecordCursor::new(stream) {
        let record = record?;
        match record.id {
            RECORD_FONT => styles.fonts.push(parse_font(record.data)?),
            RECORD_FORMAT => {
                let (index, text) = parse_format_record(record.data)?;
                styles.formats.insert(index, text.clone());
                styles.format_records.push((index, text));
            }
            RECORD_XF => {
                styles.xfs.push(parse_xf(record.data)?);
                raw_xfs.push(record.data);
            }
            0x0293 => styles.named_styles.push(parse_named_style(record.data)?),
            0x0892 => {
                if let Some(style) = styles.named_styles.last_mut() {
                    ensure!(
                        style.extension.replace(record.data.to_vec()).is_none(),
                        "duplicate StyleExt"
                    );
                }
            }
            RECORD_PALETTE => parse_palette(record.data, &mut styles.palette)?,
            0x087C => {
                ensure!(crc.replace(record.data).is_none(), "duplicate XFCRC");
            }
            0x087D => raw_extensions.push(record.data),
            0x0896 => {
                ensure!(
                    styles.theme.replace(record.data.to_vec()).is_none(),
                    "duplicate Theme"
                );
            }
            0x008C => styles.country_records.push(record.data.to_vec()),
            0x088D => styles.differential_formats.push(record.data.to_vec()),
            0x088E..=0x0890 => styles
                .table_style_records
                .push((record.id, record.data.to_vec())),
            RECORD_EOF => break,
            _ => {}
        }
    }
    styles.xf_extensions = crate::xls_xfext_conversion::parse(&raw_xfs, &raw_extensions, crc)?;
    Ok(styles)
}

/// Walks one worksheet substream collecting (row, col) → XF index for the
/// styled cell records (RK, NUMBER, LABELSST, FORMULA, BLANK, BOOLERR,
/// MULRK, MULBLANK). Cell records lead with row, col, ixfe.
pub fn parse_sheet_cell_xfes(records: &[u8]) -> Result<CellXfMap> {
    let mut map = CellXfMap::new();
    for record in WorksheetRootCursor::new(records) {
        let record = record.context("cell style records")?;
        match record.id {
            RECORD_FORMULA | RECORD_NUMBER | RECORD_LABELSST | RECORD_BLANK | RECORD_BOOLERR
            | RECORD_RK => {
                if record.data.len() >= 6 {
                    map.insert(
                        (
                            u32::from(read_u16(record.data, 0)),
                            u32::from(read_u16(record.data, 2)),
                        ),
                        read_u16(record.data, 4),
                    );
                }
            }
            RECORD_MULRK => {
                // row, colFirst, (ixfe, RK) pairs, colLast.
                if record.data.len() >= 6 {
                    let row = u32::from(read_u16(record.data, 0));
                    let mut col = u32::from(read_u16(record.data, 2));
                    let mut pos = 4;
                    while pos + 6 <= record.data.len() - 2 {
                        map.insert((row, col), read_u16(record.data, pos));
                        col += 1;
                        pos += 6;
                    }
                }
            }
            RECORD_MULBLANK => {
                // row, colFirst, ixfe repeats, colLast.
                if record.data.len() >= 6 {
                    let row = u32::from(read_u16(record.data, 0));
                    let mut col = u32::from(read_u16(record.data, 2));
                    let mut pos = 4;
                    while pos + 2 <= record.data.len() - 2 {
                        map.insert((row, col), read_u16(record.data, pos));
                        col += 1;
                        pos += 2;
                    }
                }
            }
            RECORD_EOF => break,
            _ => {}
        }
    }
    Ok(map)
}

/// Parses a FONT record payload.
pub fn parse_font(data: &[u8]) -> Result<FontSpec> {
    ensure!(
        data.len() >= 16,
        "FONT record payload too short ({} bytes)",
        data.len()
    );
    let grbit = read_u16(data, 2);
    let weight = read_u16(data, 6);
    Ok(FontSpec {
        height_pt: f64::from(read_u16(data, 0)) / 20.0,
        bold: (700..=900).contains(&weight),
        italic: grbit & FONT_GRBIT_ITALIC != 0,
        color_index: read_u16(data, 4),
        name: parse_short_unicode_string(&data[14..])?,
        flags: grbit,
        weight,
        strike: grbit & 0x0008 != 0,
        escapement: read_u16(data, 8),
        underline: data[10],
        family: data[11],
        charset: data[12],
    })
}

/// Parses a FORMAT record payload: format index + XLUnicodeString.
pub fn parse_format_record(data: &[u8]) -> Result<(u16, String)> {
    ensure!(
        data.len() >= 5,
        "FORMAT record payload too short ({} bytes)",
        data.len()
    );
    let index = read_u16(data, 0);
    let text = parse_xl_unicode_string(&data[2..])?;
    Ok((index, text))
}

/// Parses BIFF8 XF indexes, legacy pattern fills and five border fields.
pub fn parse_xf(data: &[u8]) -> Result<XfSpec> {
    ensure!(
        data.len() == 20,
        "BIFF8 XF record must be 20 bytes (got {})",
        data.len()
    );
    let border_a = read_u32(data, 10);
    let border_b = read_u32(data, 14);
    Ok(XfSpec {
        font: read_u16(data, 0),
        num_format: read_u16(data, 2),
        is_style: read_u16(data, 4) & 4 != 0,
        parent: read_u16(data, 4) >> 4,
        locked: read_u16(data, 4) & 1 != 0,
        hidden: read_u16(data, 4) & 2 != 0,
        quote_prefix: read_u16(data, 4) & 8 != 0,
        pivot_button: read_u16(data, 18) & 0x4000 != 0,
        attribute_flags: data[9] >> 2,
        f_atr_num: data[9] & 4 != 0,
        fill_pattern: (read_u32(data, 14) >> 26) as u8,
        fill_foreground: (read_u16(data, 18) & 0x7F) as u8,
        fill_background: ((read_u16(data, 18) >> 7) & 0x7F) as u8,
        border_styles: [
            (border_a & 15) as u8,
            ((border_a >> 4) & 15) as u8,
            ((border_a >> 8) & 15) as u8,
            ((border_a >> 12) & 15) as u8,
            ((border_b >> 21) & 15) as u8,
        ],
        border_colors: [
            ((border_a >> 16) & 127) as u8,
            ((border_a >> 23) & 127) as u8,
            (border_b & 127) as u8,
            ((border_b >> 7) & 127) as u8,
            ((border_b >> 14) & 127) as u8,
        ],
        diagonal_flags: (border_a >> 30) as u8,
        alignment: AlignmentSpec {
            horizontal: data[6] & 7,
            vertical: (data[6] >> 4) & 7,
            rotation: data[7],
            indent: data[8] & 15,
            reading_order: data[8] >> 6,
            wrap: data[6] & 8 != 0,
            shrink: data[8] & 16 != 0,
            justify_last: data[6] & 128 != 0,
            f_atr_alc: data[9] & 16 != 0,
        },
    })
}

/// STYLE (0x0293), independently parsed from its public BIFF8 layout.
pub fn parse_named_style(data: &[u8]) -> Result<NamedStyleSpec> {
    ensure!(data.len() >= 4, "STYLE record payload too short");
    let flags = read_u16(data, 0);
    let builtin = flags & 0x8000 != 0;
    let name = if builtin {
        None
    } else {
        Some(parse_xl_unicode_string(&data[2..])?)
    };
    if builtin {
        ensure!(data.len() == 4, "invalid built-in STYLE length");
    }
    Ok(NamedStyleSpec {
        xf: flags & 0xFFF,
        name,
        builtin: builtin.then(|| (data[2], data[3])),
        extension: None,
    })
}

/// Parses PALETTE: count u16 followed by four-byte LongRGB entries for
/// palette indexes starting at 8.
fn parse_palette(data: &[u8], palette: &mut BTreeMap<u16, [u8; 3]>) -> Result<()> {
    ensure!(
        data.len() >= 2,
        "PALETTE record payload too short ({} bytes)",
        data.len()
    );
    let count = read_u16(data, 0) as usize;
    ensure!(
        count == 56 && data.len() == 2 + count * 4,
        "PALETTE record declares {count} colors beyond payload"
    );
    for i in 0..count {
        palette.insert(
            8 + i as u16,
            [data[2 + i * 4], data[2 + i * 4 + 1], data[2 + i * 4 + 2]],
        );
    }
    Ok(())
}

/// BIFF built-in number format strings for indexes not written as FORMAT
/// records (the conversion-relevant subset, per the published MS-XLS table;
/// built-in 14 is locale-dependent and emitted in the canonical form).
pub fn builtin_num_format(index: u16) -> Option<&'static str> {
    Some(match index {
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yyyy h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

/// Standard BIFF palette entries the converter maps to RGB (published
/// MS-XLS standard palette; index 10 red verified against COM output).
/// Unknown indexes return None and leave the font color unset.
pub fn builtin_palette(index: u16) -> Option<[u8; 3]> {
    Some(match index {
        8 => [0, 0, 0],
        9 => [255, 255, 255],
        10 => [255, 0, 0],
        11 => [0, 255, 0],
        12 => [0, 0, 255],
        13 => [255, 255, 0],
        14 => [255, 0, 255],
        15 => [0, 255, 255],
        16 => [128, 0, 0],
        17 => [0, 128, 0],
        18 => [0, 0, 128],
        19 => [128, 128, 0],
        20 => [128, 0, 128],
        21 => [0, 128, 128],
        22 => [192, 192, 192],
        23 => [128, 128, 128],
        _ => return None,
    })
}

/// Semantic listing for qualified worksheet-root consumers. Unlike the full
/// diagnostic API below, embedded chart records never acquire parent ownership.
/// Offsets remain absolute, globals retain the diagnostic API's BOF convention.
pub fn list_worksheet_root_records(
    stream: &[u8],
) -> Result<Vec<(String, Vec<(u16, usize, usize)>)>> {
    let (mut globals, ranges) = stream_sheet_ranges(stream)?;
    ensure!(
        globals.first().is_some_and(|r| r.0 == RECORD_BOF),
        "globals BOF missing"
    );
    globals.remove(0);
    let mut result = vec![("<globals>".to_owned(), globals)];
    for (start, end, _, name) in ranges {
        ensure!(
            start < end && end as usize <= stream.len(),
            "invalid worksheet range for {name:?}"
        );
        let mut records = Vec::new();
        for record in WorksheetRootCursor::new(&stream[start as usize..end as usize]) {
            let record = record.with_context(|| format!("worksheet root records for {name:?}"))?;
            records.push((record.id, start as usize + record.offset, record.data.len()));
        }
        result.push((name, records));
    }
    Ok(result)
}

/// Diagnostic listing: per worksheet substream, every record as
/// (id, stream offset, payload size). Used by the `biff-dump --records` probe.
pub fn list_sheet_records(stream: &[u8]) -> Result<Vec<(String, Vec<(u16, usize, usize)>)>> {
    let mut cursor = RecordCursor::new(stream);
    let first = cursor
        .next()
        .transpose()?
        .context("workbook stream is empty")?;
    ensure!(
        first.id == RECORD_BOF && first.data.len() >= 4,
        "workbook stream does not start with a BOF record"
    );

    let mut sheet_headers: Vec<(u32, String)> = Vec::new();
    let mut globals_records: Vec<(u16, usize, usize)> = Vec::new();
    let mut globals_closed = false;
    for record in cursor {
        let record = record?;
        if !globals_closed {
            globals_records.push((record.id, record.offset, record.data.len()));
            if record.id == RECORD_BOUNDSHEET {
                let (position, _, name) = parse_boundsheet(record.data)?;
                sheet_headers.push((position, name));
            } else if record.id == RECORD_EOF {
                globals_closed = true;
            }
        } else {
            break;
        }
    }
    ensure!(!sheet_headers.is_empty(), "no BOUNDSHEET records");
    sheet_headers.sort_by_key(|(position, _)| *position);

    let mut listing = Vec::new();
    listing.push(("<globals>".to_owned(), globals_records));
    for (index, (position, name)) in sheet_headers.iter().enumerate() {
        let end = sheet_headers
            .get(index + 1)
            .map(|(next, _)| *next as usize)
            .unwrap_or(stream.len());
        let mut records = Vec::new();
        let mut depth = 0usize;
        for record in RecordCursor::new(&stream[(*position as usize)..end]) {
            let record = record.context("worksheet substream records")?;
            if records.is_empty() {
                ensure!(record.id == RECORD_BOF, "worksheet does not start with BOF");
            }
            if record.id == RECORD_BOF {
                depth += 1;
            }
            records.push((
                record.id,
                record.offset + *position as usize,
                record.data.len(),
            ));
            if record.id == RECORD_EOF {
                depth = depth.checked_sub(1).context("unmatched worksheet EOF")?;
                if depth == 0 {
                    break;
                }
            }
        }
        ensure!(
            depth == 0 && !records.is_empty(),
            "worksheet has no closing EOF"
        );
        listing.push((name.clone(), records));
    }
    Ok(listing)
}

/// Locates a record id inside a workbook stream and returns its payload offset
/// (absolute stream offset of the record data) and size, for byte-surgery tests.
pub fn find_record(
    stream: &[u8],
    wanted: u16,
    occurrence: usize,
) -> Result<Option<(usize, usize)>> {
    ensure!(
        wanted != RECORD_EOF,
        "EOF records terminate the walk; search a bounded range instead"
    );
    let mut seen = 0usize;
    let mut cursor = RecordCursor::new(stream);
    while let Some(record) = cursor.next().transpose()? {
        if record.id == wanted {
            if seen == occurrence {
                return Ok(Some((record.offset + 4, record.data.len())));
            }
            seen += 1;
        }
    }
    Ok(None)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn push_record(buffer: &mut Vec<u8>, id: u16, payload: &[u8]) {
        buffer.extend_from_slice(&id.to_le_bytes());
        buffer.extend_from_slice(&(payload.len() as u16).to_le_bytes());
        buffer.extend_from_slice(payload);
    }

    #[test]
    fn print_flags_and_page_specific_header_footer_follow_biff_field_boundaries() {
        let mut records = Vec::new();
        push_record(&mut records, RECORD_BOF, &bof_payload(BOF_TYPE_WORKSHEET));
        push_record(&mut records, RECORD_PRINT_ROW_COL, &[1, 0]);
        push_record(&mut records, RECORD_PRINT_GRID, &[0, 1]);
        let mut extension = vec![0; 38];
        extension[..2].copy_from_slice(&RECORD_HEADER_FOOTER.to_le_bytes());
        extension[28] = 0b0111;
        extension[32] = 3;
        extension[34] = 3;
        extension.extend(xl_string("&LP"));
        extension.extend([3, 0, 1, b'&', 0, b'R', 0, 0x4c, 0x98]);
        push_record(&mut records, RECORD_HEADER_FOOTER, &extension);
        push_record(&mut records, RECORD_EOF, &[]);

        let print = parse_sheet_layout(&records).unwrap();
        assert!(print.print_headings);
        assert!(!print.print_gridlines);
        let extended = print.extended_header_footer.unwrap();
        assert!(extended.different_odd_even);
        assert!(extended.different_first);
        assert!(extended.scale_with_doc);
        assert!(!extended.align_with_margins);
        assert!(extended.even_header.is_empty());
        assert_eq!(extended.even_footer, "&LP");
        assert_eq!(extended.first_header, "&R題");
        assert!(extended.first_footer.is_empty());
    }

    fn bof_payload(bof_type: u16) -> Vec<u8> {
        let mut payload = Vec::new();
        payload.extend_from_slice(&BOF_VERSION_BIFF8.to_le_bytes());
        payload.extend_from_slice(&bof_type.to_le_bytes());
        payload.extend_from_slice(&0x1c01_u16.to_le_bytes());
        payload.extend_from_slice(&0x2bc5_u16.to_le_bytes());
        payload.extend_from_slice(&0x0009_4c4c_u32.to_le_bytes());
        payload.extend_from_slice(&0x0600_u32.to_le_bytes());
        payload
    }

    fn setup_payload(portrait: bool, scale: u16, fit_width: u16, fit_height: u16) -> Vec<u8> {
        // Mirrors the 34-byte SETUP Excel writes (see MODULE_INVENTORY and
        // comparison/biff8-print-com evidence).
        let mut payload = vec![0u8; 34];
        payload[0..2].copy_from_slice(&9u16.to_le_bytes());
        payload[2..4].copy_from_slice(&scale.to_le_bytes());
        payload[6..8].copy_from_slice(&fit_width.to_le_bytes());
        payload[8..10].copy_from_slice(&fit_height.to_le_bytes());
        let grbit = if portrait { SETUP_GRBIT_PORTRAIT } else { 0 };
        payload[10..12].copy_from_slice(&grbit.to_le_bytes());
        payload[16..24].copy_from_slice(&0.3_f64.to_le_bytes());
        payload[24..32].copy_from_slice(&0.3_f64.to_le_bytes());
        payload[32..34].copy_from_slice(&1u16.to_le_bytes());
        payload
    }

    fn wsbool_payload(fit_to_page: bool) -> Vec<u8> {
        // Excel writes a 2-byte WSBOOL with the fit bit inside the fit word
        // (observed 0x04c1 vs 0x05c1 on COM-generated files).
        let word: u16 = if fit_to_page { 0x05c1 } else { 0x04c1 };
        word.to_le_bytes().to_vec()
    }

    fn short_string(text: &str) -> Vec<u8> {
        let mut payload = vec![text.len() as u8, 0];
        payload.extend_from_slice(text.as_bytes());
        payload
    }

    fn xl_string(text: &str) -> Vec<u8> {
        // HEADER/FOOTER use XLUnicodeString with a u16 character count.
        let mut payload = (text.len() as u16).to_le_bytes().to_vec();
        payload.push(0);
        payload.extend_from_slice(text.as_bytes());
        payload
    }

    fn default_row_height_payload(twips: u16) -> Vec<u8> {
        let mut payload = 0u16.to_le_bytes().to_vec();
        payload.extend_from_slice(&twips.to_le_bytes());
        payload
    }

    fn boundsheet_payload(position: u32, name: &str) -> Vec<u8> {
        let mut payload = Vec::new();
        payload.extend_from_slice(&position.to_le_bytes());
        payload.extend_from_slice(&0u16.to_le_bytes());
        payload.extend_from_slice(&short_string(name));
        payload
    }

    fn margin_payload(value: f64) -> Vec<u8> {
        value.to_le_bytes().to_vec()
    }

    #[test]
    fn record_cursor_walks_fixed_size_records() {
        let mut stream = Vec::new();
        push_record(&mut stream, RECORD_BOF, &bof_payload(BOF_TYPE_GLOBALS));
        push_record(&mut stream, RECORD_EOF, &[]);
        let records: Vec<Record<'_>> = RecordCursor::new(&stream)
            .map(|record| record.expect("record"))
            .collect();
        assert_eq!(records.len(), 2);
        assert_eq!(records[0].id, RECORD_BOF);
        assert_eq!(records[0].offset, 0);
        assert_eq!(records[0].end(), 4 + records[0].data.len());
        assert_eq!(records[1].id, RECORD_EOF);
    }

    #[test]
    fn date1904_reads_observed_booleans_and_rejects_invalid_or_duplicate_records() {
        let source = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/inherited-inputs/date-epochs-001/epoch-1904.xls");
        let mut stream = read_workbook_stream(&source).unwrap();
        let (records, _) = stream_sheet_ranges(&stream).unwrap();
        let offset = records.iter().find(|r| r.0 == RECORD_DATE_1904).unwrap().1 + 4;
        assert!(parse_layout(&stream).unwrap().date_1904);
        stream[offset..offset + 2].copy_from_slice(&0u16.to_le_bytes());
        assert!(!parse_layout(&stream).unwrap().date_1904);
        stream[offset..offset + 2].copy_from_slice(&2u16.to_le_bytes());
        assert!(parse_layout(&stream)
            .unwrap_err()
            .to_string()
            .contains("invalid Date1904"));
        stream[offset..offset + 2].copy_from_slice(&1u16.to_le_bytes());
        let eof = records.iter().find(|r| r.0 == RECORD_EOF).unwrap().1;
        let mut duplicate = Vec::new();
        push_record(&mut duplicate, RECORD_DATE_1904, &1u16.to_le_bytes());
        stream.splice(eof..eof, duplicate);
        assert!(parse_layout(&stream)
            .unwrap_err()
            .to_string()
            .contains("duplicate Date1904"));
    }

    #[test]
    fn record_cursor_rejects_truncated_records() {
        let mut stream = Vec::new();
        push_record(&mut stream, RECORD_BOF, &bof_payload(BOF_TYPE_GLOBALS));
        stream.truncate(stream.len() - 2);
        let result: Result<Vec<_>, _> = RecordCursor::new(&stream).collect();
        assert!(result.is_err());
    }

    #[test]
    fn diagnostic_listing_stops_at_eof_before_unaligned_cfb_padding() {
        let source = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/inherited-inputs/literal-errors-002/source.xls");
        let stream = read_workbook_stream(&source).unwrap();
        let listing = list_sheet_records(&stream).unwrap();
        let records = &listing[1].1;
        let (id, offset, size) = records.last().unwrap();
        assert_eq!(*id, RECORD_EOF);
        assert!(*offset + 4 + size < stream.len());
        assert_eq!(
            records
                .iter()
                .filter(|(id, _, _)| *id == RECORD_BOOLERR)
                .count(),
            16
        );
        // Before this fix, trailing storage padding was misread as records.
        let mut truncated = stream[..*offset].to_vec();
        assert!(list_sheet_records(&truncated).is_err());
        truncated.extend_from_slice(&[0x0a, 0x00, 0x00, 0x00]);
        assert!(list_sheet_records(&truncated).is_ok());
    }

    #[test]
    fn short_string_reads_latin1_and_utf16() {
        assert_eq!(
            parse_short_unicode_string(&short_string("S1")).expect("latin1"),
            "S1"
        );
        let mut payload = vec![3u8, 0x01];
        payload.extend_from_slice(&[0x53u8, 0, 0x32, 0, 0x33, 0]);
        assert_eq!(parse_short_unicode_string(&payload).expect("utf16"), "S23");
        assert!(parse_short_unicode_string(&[5, 0, b'a']).is_err());
    }

    #[test]
    fn setup_record_reads_fields() {
        let payload = setup_payload(false, 77, 2, 0);
        let setup = parse_setup(&payload).expect("setup");
        assert_eq!(setup.paper_size, 9);
        assert_eq!(setup.scale, 77);
        assert_eq!(setup.fit_to_width, 2);
        assert_eq!(setup.fit_to_height, 0);
        assert!(!setup.portrait);
        assert!((setup.header_margin_in - 0.3).abs() < 1e-12);
        assert_eq!(setup.copies, 1);
        assert!(!setup_is_stub(setup.paper_size));
        assert!(parse_setup(&vec![0u8; 10]).is_err());
        // Excel stubs never-touched PageSetup with paperSize=0 and junk tail.
        let mut stub = setup_payload(true, 285, 1, 1);
        stub[0..2].copy_from_slice(&0u16.to_le_bytes());
        let stub_setup = parse_setup(&stub).expect("stub setup");
        assert!(setup_is_stub(stub_setup.paper_size));
    }

    #[test]
    fn xl_unicode_string_reads_u16_length() {
        assert_eq!(
            parse_xl_unicode_string(&xl_string("&CH&N")).expect("latin1"),
            "&CH&N"
        );
        let mut payload = 2u16.to_le_bytes().to_vec();
        payload.push(0x01);
        payload.extend_from_slice(&[0x70u8, 0x65, 0x6e, 0x63]);
        assert_eq!(parse_xl_unicode_string(&payload).expect("utf16"), "数据");
        assert!(parse_xl_unicode_string(&[5, 0]).is_err());
    }

    #[test]
    fn wsbool_and_colinfo_read_flags() {
        assert!(parse_wsbool(&wsbool_payload(true)));
        assert!(!parse_wsbool(&wsbool_payload(false)));
        let mut colinfo = Vec::new();
        colinfo.extend_from_slice(&1u16.to_le_bytes());
        colinfo.extend_from_slice(&3u16.to_le_bytes());
        colinfo.extend_from_slice(&5120u16.to_le_bytes());
        colinfo.extend_from_slice(&0u16.to_le_bytes());
        colinfo.extend_from_slice(&COLINFO_FLAG_HIDDEN.to_le_bytes());
        colinfo.extend_from_slice(&0u16.to_le_bytes());
        let column = parse_colinfo(&colinfo).expect("colinfo");
        assert_eq!(column.first, 1);
        assert_eq!(column.last, 3);
        assert_eq!(column.width_chars_256, 5120);
        assert!(column.hidden);
    }

    #[test]
    fn boundsheet_reads_position_flags_and_name() {
        let payload = boundsheet_payload(400, "S1");
        let (position, grbit, name) = parse_boundsheet(&payload).expect("boundsheet");
        assert_eq!(position, 400);
        assert_eq!(grbit, 0);
        assert_eq!(name, "S1");

        // BIFF stores non-Latin-1 sheet names as UTF-16LE with fHighByte set.
        let mut utf16 = Vec::new();
        utf16.extend_from_slice(&400u32.to_le_bytes());
        utf16.extend_from_slice(&0u16.to_le_bytes());
        let mut name_bytes = vec![2u8, 0x01];
        name_bytes.extend_from_slice(&[0x70u8, 0x65, 0x6e, 0x63]); // 数据
        utf16.extend_from_slice(&name_bytes);
        let (_, _, utf16_name) = parse_boundsheet(&utf16).expect("boundsheet utf16");
        assert_eq!(utf16_name, "数据");
    }

    #[test]
    fn layout_maps_substreams_and_sheet_layouts() {
        let mut sheet_one = Vec::new();
        push_record(&mut sheet_one, RECORD_BOF, &bof_payload(BOF_TYPE_WORKSHEET));
        push_record(&mut sheet_one, SETUP_ID, &setup_payload(true, 100, 1, 1));
        push_record(&mut sheet_one, RECORD_WSBOOL, &wsbool_payload(true));
        push_record(&mut sheet_one, RECORD_HEADER, &xl_string("&Cfirst"));
        push_record(
            &mut sheet_one,
            RECORD_DEFAULT_ROW_HEIGHT,
            &default_row_height_payload(300),
        );
        push_record(&mut sheet_one, RECORD_LEFT_MARGIN, &margin_payload(0.7));
        push_record(&mut sheet_one, RECORD_RIGHT_MARGIN, &margin_payload(0.7));
        push_record(&mut sheet_one, RECORD_TOP_MARGIN, &margin_payload(0.75));
        push_record(&mut sheet_one, RECORD_BOTTOM_MARGIN, &margin_payload(0.75));
        push_record(&mut sheet_one, RECORD_EOF, &[]);

        let mut sheet_two = Vec::new();
        push_record(&mut sheet_two, RECORD_BOF, &bof_payload(BOF_TYPE_WORKSHEET));
        push_record(&mut sheet_two, SETUP_ID, &setup_payload(false, 85, 1, 1));
        let mut colinfo = Vec::new();
        colinfo.extend_from_slice(&0u16.to_le_bytes());
        colinfo.extend_from_slice(&2u16.to_le_bytes());
        colinfo.extend_from_slice(&2560u16.to_le_bytes());
        colinfo.extend_from_slice(&0u16.to_le_bytes());
        colinfo.extend_from_slice(&0u16.to_le_bytes());
        colinfo.extend_from_slice(&0u16.to_le_bytes());
        push_record(&mut sheet_two, RECORD_COLINFO, &colinfo);
        push_record(&mut sheet_two, RECORD_EOF, &[]);

        let mut stream = Vec::new();
        push_record(&mut stream, RECORD_BOF, &bof_payload(BOF_TYPE_GLOBALS));
        let first_position = stream.len() as u32 + 4 + 8 + 4 + 4 + 8 + 8; // BOF + 2 BOUNDSHEETs + 2 EOFs
        let second_position = first_position + sheet_one.len() as u32;
        push_record(
            &mut stream,
            RECORD_BOUNDSHEET,
            &boundsheet_payload(first_position, "S1"),
        );
        push_record(
            &mut stream,
            RECORD_BOUNDSHEET,
            &boundsheet_payload(second_position, "S2"),
        );
        push_record(&mut stream, RECORD_EOF, &[]);
        // Pad to the declared substream positions.
        while (stream.len() as u32) < first_position {
            stream.push(0);
        }
        let pad_start = stream.len();
        stream.extend_from_slice(&sheet_one);
        while (stream.len() as u32) < second_position {
            stream.push(0);
        }
        let pad_two = stream.len() - pad_start - sheet_one.len();
        assert_eq!(pad_two, 0, "sheet one must end exactly at second position");
        stream.extend_from_slice(&sheet_two);

        let layout = parse_layout(&stream).expect("layout");
        assert_eq!(layout.sheets.len(), 2);
        let one = layout.find("S1").expect("S1");
        assert!(one.is_worksheet);
        let setup = one.print.setup.as_ref().expect("setup");
        assert!(setup.portrait);
        assert_eq!(setup.scale, 100);
        assert_eq!(one.print.fit_to_page, Some(true));
        assert_eq!(one.print.header.as_deref(), Some("&Cfirst"));
        assert_eq!(one.print.default_row_height_pt, Some(15.0));
        let margins = one.print.margins.expect("margins");
        assert!((margins.top - 0.75).abs() < 1e-12);

        let two = layout.find("S2").expect("S2");
        assert!(!two.print.setup.as_ref().expect("setup two").portrait);
        assert_eq!(two.print.columns.len(), 1);
        assert_eq!(two.print.columns[0].width_chars_256, 2560);
    }

    #[test]
    fn layout_rejects_non_biff8_streams() {
        let mut stream = Vec::new();
        let mut payload = Vec::new();
        payload.extend_from_slice(&0x0500_u16.to_le_bytes());
        payload.extend_from_slice(&BOF_TYPE_GLOBALS.to_le_bytes());
        payload.extend_from_slice(&[0u8; 12]);
        push_record(&mut stream, RECORD_BOF, &payload);
        let error = parse_layout(&stream).expect_err("BIFF5 rejected");
        assert!(error.to_string().contains("BIFF8"));
    }

    #[test]
    fn find_record_locates_occurrences() {
        let mut stream = Vec::new();
        push_record(&mut stream, SETUP_ID, &setup_payload(true, 100, 1, 1));
        push_record(&mut stream, SETUP_ID, &setup_payload(true, 200, 1, 1));
        let (offset, size) = find_record(&stream, SETUP_ID, 1)
            .expect("search")
            .expect("second SETUP");
        assert_eq!(size, 34);
        assert_eq!(stream[offset + 2..offset + 4], 200u16.to_le_bytes());
        assert_eq!(find_record(&stream, SETUP_ID, 2).expect("search"), None);
    }
}
