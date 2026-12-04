//! Sparse BIFF8 source grids for drawing coordinates, qualified in report78.
//!
//! Source bytes, public format units and fixed net48 getter/holdout evidence
//! define this bounded policy. No SDK calls, font rasterization, reference-grid
//! lookup, formula calculation or changes to the conversion writer occur here.
use crate::biff_records::{list_worksheet_root_records, read_workbook_stream, WorkbookStyles};
use anyhow::{ensure, Context, Result};
use std::{collections::BTreeMap, path::Path};

pub const POLICY: &str = "report82-row-002-report78-column-001";
const DEFAULT_COLUMN_PIXELS: u32 = 64;

/// A measured/qualified field is separate from an unqualified source domain.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum GridValue {
    Qualified {
        value: u32,
        source_offset: Option<usize>,
    },
    Unknown {
        reason: &'static str,
    },
}

impl GridValue {
    pub fn value(&self) -> Option<u32> {
        match self {
            Self::Qualified { value, .. } => Some(*value),
            Self::Unknown { .. } => None,
        }
    }
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ColumnGrid {
    pub pixels: GridValue,
    /// Public displayed characters times100, not the raw BIFF width or XLSX width.
    pub displayed_hundredths: GridValue,
}

/// Report82 distinguishes visibility from the source height used by anchors.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct RowMetrics {
    pub visible_pixels: GridValue,
    pub anchor_local_pixels: GridValue,
    pub transform_local_pixels: GridValue,
}

/// A nonzero stored ROW on an otherwise zero-height chart grid.
#[derive(Clone, Debug)]
pub(crate) struct SparseChartRow {
    pub index: u16,
    pub metrics: RowMetrics,
    pub retains_linked_count: bool,
}

#[derive(Debug)]
pub(crate) struct SparseChartGrid {
    pub overrides: Vec<SparseChartRow>,
    pub default: RowMetrics,
    pub default_retains_linked_count: bool,
    pub last_stored_row: u16,
}

pub(crate) fn positive_chart_default_height_qualified(twips: u16) -> bool {
    (14..=359).contains(&twips)
}

/// Report 298 qualifies these positive recovery heights on the hidden Calibri default.
pub(crate) fn hidden_default_recovery_height_qualified(flags: u16, twips: u16) -> bool {
    matches!(flags, 2 | 3) && matches!(twips, 225 | 300 | 360)
}

fn row_metrics(twips: u16, hidden: bool, offset: Option<usize>) -> RowMetrics {
    RowMetrics {
        visible_pixels: qualified(
            if hidden {
                0
            } else {
                (u32::from(twips) + 1) / 15
            },
            offset,
        ),
        anchor_local_pixels: qualified(u32::from(twips) / 15, offset),
        transform_local_pixels: qualified(if hidden { 0 } else { u32::from(twips) / 15 }, offset),
    }
}

/// Observed net48 stored-ROW loading policy. DEFAULTROWHEIGHT is different.
/// Source validity and out-of-range SDK tolerance are separately audited.
pub(crate) fn stored_row_twips(raw: u16) -> u16 {
    (raw & 0x7fff).min(8190)
}

#[derive(Clone, Copy, Debug)]
struct Row {
    offset: usize,
    height: u16,
    flags: u32,
    comment_default_equivalent: bool,
}

#[derive(Clone, Copy, Debug)]
struct Column {
    offset: usize,
    first: u16,
    last: u16,
    width: u16,
    xf: u16,
    flags: u16,
    reserved: u16,
}

impl Column {
    fn is_default_tail(&self) -> bool {
        self.last == 256
    }

    fn has_qualified_width(&self) -> bool {
        self.xf == 15 && self.flags & !7 == 0 && self.reserved == 0
    }
}

#[derive(Clone, Copy)]
enum ResolvedColumn {
    Absent,
    Qualified { width: u16, flags: u16 },
    Unknown,
}

pub(crate) struct ImportedColumn {
    pub first: u16,
    pub last: u16,
    characters: u32,
    pub pixels: u32,
    pub flags: u16,
}

#[derive(Debug)]
enum DefaultWidthRecord {
    Standard(Option<u16>),
    Legacy(Option<u16>),
}

pub(crate) struct DefaultColumnMetrics {
    pub pixels: u32,
    pub output_width: Option<f64>,
}

#[derive(Clone, Copy, Debug)]
pub(crate) struct MixedPictureColumns {
    first: u16,
    last: u16,
    explicit_pixels: u32,
    default_pixels: u32,
}

impl MixedPictureColumns {
    pub(crate) fn pixels(self, index: u16) -> u32 {
        if (self.first..=self.last).contains(&index) {
            self.explicit_pixels
        } else {
            self.default_pixels
        }
    }
}

#[derive(Debug)]
pub struct SheetGrid {
    font_qualified: bool,
    calibri11_qualified: bool,
    comment_font_qualified: bool,
    comment_standard_width_qualified: bool,
    comment_width_profile: Option<CommentWidthProfile>,
    implicit_picture_grid: Option<(u32, u32)>,
    mixed_picture_columns: Option<MixedPictureColumns>,
    rows: BTreeMap<u16, Vec<Row>>,
    columns: Vec<Column>,
    default_heights: Vec<Vec<u8>>,
    default_widths: Vec<DefaultWidthRecord>,
}

#[derive(Debug)]
pub struct WorkbookGrid {
    sheets: BTreeMap<String, SheetGrid>,
}

fn word(data: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([data[at], data[at + 1]])
}

fn unknown(reason: &'static str) -> GridValue {
    GridValue::Unknown { reason }
}

fn qualified(value: u32, offset: Option<usize>) -> GridValue {
    GridValue::Qualified {
        value,
        source_offset: offset,
    }
}

fn picture_normal_font(styles: &WorkbookStyles) -> Option<&crate::biff_records::FontSpec> {
    if !matches!(styles.country_records.as_slice(), [raw] if raw == &[1, 0, 1, 0])
        || styles.theme.is_some()
    {
        return None;
    }
    let mut normals = styles
        .named_styles
        .iter()
        .filter(|style| style.builtin == Some((0, 255)));
    if !normals.next().is_some_and(|style| style.xf == 0) || normals.next().is_some() {
        return None;
    }
    let normal = styles.xfs.first()?;
    let default = styles.xfs.get(15)?;
    if !normal.is_style
        || default.is_style
        || default.parent != 0
        || normal.font != 0
        || default.font != 0
        || [0, 15].into_iter().any(|index| {
            styles
                .xf_extensions
                .get(&index)
                .is_some_and(|properties| properties.iter().any(|property| property.kind != 0x0D))
        })
    {
        return None;
    }
    let font = styles.fonts.first()?;
    if font.escapement != 0 || font.underline != 0 || font.family != 2 {
        return None;
    }
    Some(font)
}

// Fixed net48 default pitch and maximum digit width in the mixed-column layouts.
fn measured_mixed_picture_pitch(font: &crate::biff_records::FontSpec) -> Option<(u32, u32)> {
    match (
        font.name.as_str(),
        font.height_pt,
        font.flags,
        font.weight,
        font.charset,
    ) {
        ("Arial", 11.0, 0, 400, 0) => Some((72, 8)),
        ("Arial", 10.0, 0, 700, 0) | ("Arial", 10.0, 0, 400, 128) => Some((64, 7)),
        _ => None,
    }
}

// Fixed net48 implicit picture grid measurements for explicit Normal styles.
fn measured_implicit_picture_pitch(
    font: &crate::biff_records::FontSpec,
) -> Option<(u32, &'static [u16])> {
    if font.charset != 0 {
        return None;
    }
    let measured: Option<(u32, &'static [u16])> =
        match (font.name.as_str(), font.height_pt, font.flags, font.weight) {
            ("Arial", 10.0, 1, 700) | ("Arial", 10.0, 2, 400) => Some((64, &[255])),
            ("Arial", 20.0, 0, 400) => Some((128, &[510])),
            ("Calibri", 11.0, 0, 400) => Some((64, &[300])),
            ("Calibri", 20.0, 0, 400) => Some((120, &[525])),
            ("Cambria", 11.0, 0, 400) => Some((72, &[285, 300])),
            ("Cambria", 20.0, 0, 400) => Some((128, &[525])),
            ("Courier New", 10.0, 0, 400) => Some((72, &[270])),
            ("Times New Roman", 10.0, 0, 400) => Some((56, &[255])),
            _ => None,
        };
    if measured.is_some() {
        return measured;
    }
    #[cfg(windows)]
    {
        // The reference retains the source font name and row heights. This
        // separately measured pitch applies only to an unavailable family.
        let fallback: (u32, &'static [u16]) = match (font.height_pt, font.flags, font.weight) {
            (10.0, 0, 400) | (10.0, 1, 700) => (64, &[255]),
            (11.0, 0, 400) => (72, &[300]),
            (20.0, 0, 400) => (128, &[510, 525]),
            _ => return None,
        };
        windows_font_inventory::family_is_absent(&font.name).then_some(fallback)
    }
    #[cfg(not(windows))]
    None
}

#[cfg(windows)]
mod windows_font_inventory {
    use std::ffi::c_void;
    use std::ptr;

    const DEFAULT_CHARSET: u8 = 1;
    const FACE_NAME_CAPACITY: usize = 32;
    type DeviceContext = *mut c_void;

    #[repr(C)]
    struct LogFont {
        dimensions_and_weight: [i32; 5],
        italic_underline_strikeout: [u8; 3],
        charset: u8,
        precision_quality_pitch: [u8; 4],
        face_name: [u16; FACE_NAME_CAPACITY],
    }

    struct FamilyQuery<'a> {
        name: &'a [u8],
        arial_present: bool,
        requested_present: bool,
    }

    #[link(name = "gdi32")]
    extern "system" {
        fn CreateCompatibleDC(device: DeviceContext) -> DeviceContext;
        fn DeleteDC(device: DeviceContext) -> i32;
        fn EnumFontFamiliesExW(
            device: DeviceContext,
            font: *mut LogFont,
            callback: unsafe extern "system" fn(*const LogFont, *const c_void, u32, isize) -> i32,
            parameter: isize,
            flags: u32,
        ) -> i32;
    }

    fn same_ascii_name(family: &[u16], name: &[u8]) -> bool {
        family.len() == name.len()
            && family
                .iter()
                .zip(name)
                .all(|(&wide, byte)| wide <= 0x7f && (wide as u8).eq_ignore_ascii_case(byte))
    }

    unsafe extern "system" fn observe_font(
        font: *const LogFont,
        _metrics: *const c_void,
        _font_type: u32,
        parameter: isize,
    ) -> i32 {
        // GDI passes the LOGFONTW prefix and the caller's state pointer on
        // each synchronous call. Both pointers remain valid for this callback.
        let (font, query) = unsafe { (&*font, &mut *(parameter as *mut FamilyQuery<'_>)) };
        let end = font
            .face_name
            .iter()
            .position(|&character| character == 0)
            .unwrap_or(FACE_NAME_CAPACITY);
        let family = &font.face_name[..end];
        query.arial_present |= same_ascii_name(family, b"Arial");
        query.requested_present |= same_ascii_name(family, query.name);
        1
    }

    pub(super) fn family_is_absent(name: &str) -> bool {
        if name.is_empty()
            || name.len() >= FACE_NAME_CAPACITY
            || !name
                .bytes()
                .all(|character| character.is_ascii_alphanumeric() || b" -_".contains(&character))
        {
            return false;
        }
        let mut font = LogFont {
            dimensions_and_weight: [0; 5],
            italic_underline_strikeout: [0; 3],
            charset: DEFAULT_CHARSET,
            precision_quality_pitch: [0; 4],
            face_name: [0; FACE_NAME_CAPACITY],
        };
        let mut query = FamilyQuery {
            name: name.as_bytes(),
            arial_present: false,
            requested_present: false,
        };
        // A null input obtains a display-compatible DC owned by this call.
        let device = unsafe { CreateCompatibleDC(ptr::null_mut()) };
        if device.is_null() {
            return false;
        }
        // All callback data remains alive until enumeration returns. The DC
        // is destroyed before using the result, including on failure.
        let completed = unsafe {
            let state = (&mut query as *mut FamilyQuery<'_>) as isize;
            let result = EnumFontFamiliesExW(device, &mut font, observe_font, state, 0);
            let released = DeleteDC(device);
            result == 1 && released != 0
        };
        completed && query.arial_present && !query.requested_present
    }
}

// Fixed source context and independent grid/anchor controls in reports112--114.
// This finite profile is not a rasterizer or a general font metric catalogue.
fn measured_comment_digit_width(styles: &WorkbookStyles) -> Result<Option<u32>> {
    if !matches!(styles.country_records.as_slice(), [raw] if raw.len() == 4 && word(raw, 2) == 1) {
        return Ok(None);
    }
    let Some(scheme @ (1 | 2)) = crate::xls_xfext_conversion::font_scheme(styles, 15)? else {
        return Ok(None);
    };
    let names = crate::xls_xfext_conversion::cell_theme_font_names(styles)?;
    Ok(match names[usize::from(scheme - 1)].as_deref() {
        Some("Verdana") => Some(10),
        Some("Courier" | "Cambria") => Some(8),
        _ => None,
    })
}

#[derive(Clone, Copy, Debug)]
enum CommentWidthProfile {
    LegacyCalibri,
    Direct(u32),
    Compensated(u32),
}

// Measured STANDARDWIDTH-only note carriers share an effective Normal and
// CellXF15 font. Reuse the same source theme selection as the style writer.
fn measured_comment_width_profile(styles: &WorkbookStyles) -> Result<Option<CommentWidthProfile>> {
    let [country] = styles.country_records.as_slice() else {
        return Ok(None);
    };
    if country.len() != 4 || !matches!(word(country, 2), 1 | 86) {
        return Ok(None);
    }
    let office_country = word(country, 0);
    let current_country = word(country, 2);
    let mut normals = styles
        .named_styles
        .iter()
        .filter(|s| s.builtin == Some((0, 255)));
    if !normals.next().is_some_and(|s| s.xf == 0) || normals.next().is_some() {
        return Ok(None);
    }
    let Some(normal) = styles.xfs.first() else {
        return Ok(None);
    };
    let Some(default) = styles.xfs.get(15) else {
        return Ok(None);
    };
    if !normal.is_style
        || default.is_style
        || default.parent != 0
        || normal.font != 0
        || default.font != 0
    {
        return Ok(None);
    }
    let Some(font) = styles.fonts.first() else {
        return Ok(None);
    };
    if font.flags != 0
        || font.weight != 400
        || font.escapement != 0
        || font.underline != 0
        || !matches!(font.charset, 0 | 1 | 134)
        || !matches!(font.family, 0 | 2)
    {
        return Ok(None);
    }
    let scheme = crate::xls_xfext_conversion::font_scheme(styles, 15)?.unwrap_or(0);
    if crate::xls_xfext_conversion::font_scheme(styles, 0)?.unwrap_or(0) != scheme {
        return Ok(None);
    }
    let selected_names;
    let name = match scheme {
        0 => font.name.as_str(),
        1 | 2 => {
            selected_names = crate::xls_xfext_conversion::cell_theme_font_names(styles)?;
            let Some(name) = selected_names[usize::from(scheme - 1)].as_deref() else {
                return Ok(None);
            };
            name
        }
        _ => return Ok(None),
    };
    let regular_calibri_source = font.name == "Calibri" && font.charset == 0 && font.family == 2;
    Ok(match (current_country, name, font.height_pt, scheme) {
        (1, "Calibri", 10.0 | 11.0, 2) => Some(CommentWidthProfile::LegacyCalibri),
        (1, "Calibri", 12.0, 2) => Some(CommentWidthProfile::Direct(8)),
        (1, "Verdana", 11.0, 0 | 2) => Some(CommentWidthProfile::Direct(10)),
        (1, "Georgia", 11.0, 1) if regular_calibri_source && office_country == 1 => {
            Some(CommentWidthProfile::Compensated(9))
        }
        (86, "宋体", 11.0, 2) if regular_calibri_source && matches!(office_country, 1 | 86) => {
            Some(CommentWidthProfile::Direct(8))
        }
        _ => None,
    })
}

fn measured_comment_column_pixels(raw: u16, digit_width: u32) -> u32 {
    let raw = u32::from(raw);
    let padding = 5 * 256 / digit_width;
    let threshold = 256 + padding;
    if raw < threshold {
        round_positive(raw * (digit_width + 5), threshold)
    } else {
        round_positive((raw - padding) * digit_width, 256) + 5
    }
}

impl WorkbookGrid {
    pub fn read(path: &Path) -> Result<Self> {
        Self::parse(&read_workbook_stream(path)?)
    }

    /// Parse source BIFF bytes without materializing a rectangular cell grid.
    pub fn parse(stream: &[u8]) -> Result<Self> {
        let mut groups = list_worksheet_root_records(stream)?.into_iter();
        let (_, globals) = groups.next().context("workbook globals missing")?;
        let mut fonts = Vec::new();
        let mut xfs = Vec::new();
        let mut normals = Vec::new();
        for (id, offset, len) in globals {
            let data = &stream[offset + 4..offset + 4 + len];
            match id {
                0x0031 => fonts.push(data),
                0x00e0 => xfs.push(data),
                0x0293 if data.len() == 4 && data[2..] == [0, 255] => normals.push(data),
                _ => {}
            }
        }
        // Exact source FONT0/Normal/XF0/XF15 domain observed in report78.
        // These bytes qualify Arial10 regular charset0, not every Arial font.
        let arial10: &[u8] = &[
            200, 0, 0, 0, 8, 0, 144, 1, 0, 0, 0, 2, 0, 0, 5, 1, 65, 0, 114, 0, 105, 0, 97, 0, 108,
            0,
        ];
        let font_qualified = fonts.first().copied() == Some(arial10)
            && [0, 15].into_iter().all(|i| {
                xfs.get(i)
                    .is_some_and(|data| data.len() == 20 && word(data, 0) == 0)
            })
            && normals == [b"\x00\x80\x00\xff".as_slice()];
        // Separate comment evidence in reports92--94. This does not extend
        // the picture grid's font/default-width qualification.
        let calibri11: &[u8] = &[
            220, 0, 0, 0, 8, 0, 144, 1, 0, 0, 0, 2, 0, 0, 7, 1, 67, 0, 97, 0, 108, 0, 105, 0, 98,
            0, 114, 0, 105, 0,
        ];
        let comment_standard_width_qualified = fonts.first().copied() == Some(calibri11)
            && [0, 15].into_iter().all(|i| {
                xfs.get(i)
                    .is_some_and(|data| data.len() == 20 && word(data, 0) == 0)
            })
            && normals == [b"\x00\x80\x00\xff".as_slice()];
        let comment_font_qualified = font_qualified || comment_standard_width_qualified;
        let mut sheets = BTreeMap::new();
        for (name, records) in groups {
            let mut sheet = SheetGrid {
                font_qualified,
                calibri11_qualified: comment_standard_width_qualified,
                comment_font_qualified,
                comment_standard_width_qualified,
                comment_width_profile: None,
                implicit_picture_grid: None,
                mixed_picture_columns: None,
                rows: BTreeMap::new(),
                columns: Vec::new(),
                default_heights: Vec::new(),
                default_widths: Vec::new(),
            };
            for (id, offset, len) in records {
                let data = &stream[offset + 4..offset + 4 + len];
                match id {
                    0x007d => {
                        ensure!(len == 12, "invalid BIFF8 grid COLINFO length");
                        let first = word(data, 0);
                        let last = word(data, 2);
                        ensure!(first <= last && last <= 256, "invalid grid COLINFO range");
                        sheet.columns.push(Column {
                            offset,
                            first,
                            last,
                            width: word(data, 4),
                            xf: word(data, 6),
                            flags: word(data, 8),
                            reserved: word(data, 10),
                        });
                    }
                    0x0208 => {
                        ensure!(len == 16, "invalid BIFF8 grid ROW length");
                        sheet.rows.entry(word(data, 0)).or_default().push(Row {
                            offset,
                            height: word(data, 6),
                            flags: u32::from_le_bytes([data[12], data[13], data[14], data[15]]),
                            comment_default_equivalent: data[6..]
                                == [0x2c, 1, 0, 0, 0, 0, 0, 1, 0x0f, 0],
                        });
                    }
                    0x0225 => sheet.default_heights.push(data.to_vec()),
                    0x0055 => sheet.default_widths.push(DefaultWidthRecord::Legacy(
                        (len == 2).then(|| word(data, 0)),
                    )),
                    0x0099 => sheet.default_widths.push(DefaultWidthRecord::Standard(
                        (len == 2).then(|| word(data, 0)),
                    )),
                    _ => {}
                }
            }
            ensure!(
                sheets.insert(name, sheet).is_none(),
                "duplicate grid sheet name"
            );
        }
        Ok(Self { sheets })
    }

    pub(crate) fn parse_pictures(stream: &[u8]) -> Result<Self> {
        let mut grid = Self::parse(stream)?;
        if !grid.sheets.values().any(|sheet| {
            sheet.has_implicit_picture_width() || sheet.mixed_picture_source_column().is_some()
        }) {
            return Ok(grid);
        }
        let Ok(styles) = crate::biff_records::parse_globals_styles(stream) else {
            return Ok(grid);
        };
        let Some(font) = picture_normal_font(&styles) else {
            return Ok(grid);
        };
        let uniform = grid
            .sheets
            .values()
            .any(SheetGrid::has_implicit_picture_width)
            .then(|| measured_implicit_picture_pitch(font))
            .flatten();
        let mixed = measured_mixed_picture_pitch(font);
        for sheet in grid.sheets.values_mut() {
            if sheet.has_implicit_picture_width() {
                if let Some((width, twips)) = uniform.and_then(|(width, row_heights)| {
                    row_heights
                        .iter()
                        .copied()
                        .find(|&height| sheet.uniform_implicit_picture_rows(height))
                        .map(|twips| (width, twips))
                }) {
                    sheet.implicit_picture_grid = Some((width, u32::from(twips) / 15));
                }
            } else if let (Some((default_pixels, digit_width)), Some(column)) =
                (mixed, sheet.mixed_picture_source_column())
            {
                let (explicit_pixels, _) =
                    crate::xls_upper_column_conversion::legacy_explicit_width(
                        column.width,
                        digit_width,
                    );
                sheet.mixed_picture_columns = Some(MixedPictureColumns {
                    first: column.first,
                    last: column.last,
                    explicit_pixels,
                    default_pixels,
                });
            }
        }
        Ok(grid)
    }

    pub(crate) fn parse_comments(stream: &[u8]) -> Result<Self> {
        let mut grid = Self::parse(stream)?;
        if !grid.sheets.values().any(SheetGrid::uniform_comment_carrier) {
            return Ok(grid);
        }
        let styles = match crate::biff_records::parse_globals_styles(stream) {
            Ok(styles) => styles,
            Err(error) => {
                eprintln!("comment-grid-gap field=effective-font-context reason={error:#}");
                return Ok(grid);
            }
        };
        let digit_width = match measured_comment_digit_width(&styles) {
            Ok(value) => value,
            Err(error) => {
                eprintln!("comment-grid-gap field=effective-font-context reason={error:#}");
                None
            }
        };
        let width_profile = match measured_comment_width_profile(&styles) {
            Ok(value) => value,
            Err(error) => {
                eprintln!("comment-grid-gap field=standard-width-font-context reason={error:#}");
                None
            }
        };
        for sheet in grid.sheets.values_mut() {
            if !sheet.uniform_comment_carrier() {
                continue;
            }
            if sheet.comment_standard_width_qualified {
                sheet.comment_width_profile = digit_width.map(CommentWidthProfile::Direct);
            }
            if let Some(profile) = width_profile {
                sheet.comment_font_qualified = true;
                sheet.comment_standard_width_qualified = true;
                sheet.comment_width_profile = Some(profile);
            }
        }
        Ok(grid)
    }

    pub fn sheet(&self, name: &str) -> Result<&SheetGrid> {
        self.sheets
            .get(name)
            .with_context(|| format!("source grid worksheet {name:?} not found"))
    }
}

impl SheetGrid {
    fn has_implicit_picture_width(&self) -> bool {
        !self.font_qualified && self.columns.is_empty() && self.default_widths.is_empty()
    }

    pub(crate) fn picture_implicit_uniform_grid(&self) -> Option<(u32, u32)> {
        self.implicit_picture_grid
    }

    fn mixed_picture_source_column(&self) -> Option<Column> {
        let [column] = self.columns.as_slice() else {
            return None;
        };
        (!self.font_qualified
            && self.default_widths.is_empty()
            && matches!(self.default_heights.as_slice(), [record] if record.as_slice() == [0, 0, 255, 0])
            && column.last < 256
            && (1..65024).contains(&column.width)
            && column.flags == 2
            && column.has_qualified_width()
            && self.rows.values().all(|rows|
                matches!(rows.as_slice(), [row] if row.flags & 0x20 == 0 && (2..=8190).contains(&row.height))))
        .then_some(*column)
    }

    pub(crate) fn picture_mixed_columns(&self) -> Option<MixedPictureColumns> {
        self.mixed_picture_columns
    }

    pub(crate) fn mixed_picture_rows(&self, index: u16) -> RowMetrics {
        self.row_metrics_in_domain(index, self.mixed_picture_columns.is_some())
    }

    fn uniform_implicit_picture_rows(&self, twips: u16) -> bool {
        matches!(self.default_heights.as_slice(), [raw]
            if raw.len() == 4 && word(raw, 0) == 0 && word(raw, 2) == twips)
            && self.rows.values().all(|rows| {
                matches!(rows.as_slice(), [row] if row.height == twips && row.flags == 0x000f0100)
            })
    }

    pub(crate) fn picture_signed_uniform_grid(&self) -> Option<(u32, u32)> {
        self.picture_implicit_uniform_grid().or_else(|| {
            // The regular Arial 10 control normally uses the legacy grid path.
            (self.font_qualified
                && self.columns.is_empty()
                && self.default_widths.is_empty()
                && self.uniform_implicit_picture_rows(255))
            .then_some((DEFAULT_COLUMN_PIXELS, 17))
        })
    }

    fn uniform_comment_carrier(&self) -> bool {
        self.columns.is_empty()
            && matches!(
                self.default_widths.as_slice(),
                [DefaultWidthRecord::Standard(Some(_))]
            )
            && matches!(self.default_heights.as_slice(), [raw] if raw.as_slice() == [0, 0, 0x2c, 1])
            && self
                .rows
                .values()
                .all(|rows| matches!(rows.as_slice(), [row] if row.comment_default_equivalent))
    }

    pub fn qualified_font(&self) -> bool {
        self.font_qualified
    }

    pub fn stored_row_count(&self) -> usize {
        self.rows.values().map(Vec::len).sum()
    }

    pub fn stored_column_range_count(&self) -> usize {
        self.columns.len()
    }

    /// Import ranges in the qualified Normal font and default-XF profile.
    /// Merging requires equal displayed characters and source flags. Hidden
    /// best-fit state can distinguish ranges even without an XML attribute.
    pub(crate) fn imported_columns(&self) -> Option<Vec<ImportedColumn>> {
        if self.columns.is_empty() {
            return None;
        }
        self.default_column_metrics()?;
        let mut ranges: Vec<ImportedColumn> = Vec::new();
        for (index, column) in self.resolved_conversion_columns().into_iter().enumerate() {
            let (width, flags) = match column {
                ResolvedColumn::Absent => continue,
                ResolvedColumn::Qualified { width, flags } => (width, flags),
                ResolvedColumn::Unknown => return None,
            };
            let index = index as u16;
            let (characters, pixels) = column_units(width);
            if let Some(previous) = ranges.last_mut() {
                if previous.last + 1 == index
                    && previous.characters == characters
                    && previous.flags == flags
                {
                    previous.last = index;
                    continue;
                }
            }
            ranges.push(ImportedColumn {
                first: index,
                last: index,
                characters,
                pixels,
                flags,
            });
        }
        Some(ranges)
    }

    /// Report275 fixes physical-order width and flag selection for charts and
    /// worksheet column import on the qualified implicit default grid.
    fn resolved_conversion_columns(&self) -> [ResolvedColumn; 256] {
        use ResolvedColumn::{Absent, Qualified, Unknown};
        let mut result = [Absent; 256];
        let overlaps_qualified = self.default_widths.is_empty();
        for column in self.columns.iter().filter(|c| !c.is_default_tail()) {
            let qualified = column.has_qualified_width();
            for effective in &mut result[usize::from(column.first)..=usize::from(column.last)] {
                let flags = match *effective {
                    _ if !qualified => {
                        *effective = Unknown;
                        continue;
                    }
                    Absent => column.flags,
                    Qualified { flags, .. } if overlaps_qualified => column.flags | (flags & 1),
                    Qualified { .. } | Unknown => {
                        *effective = Unknown;
                        continue;
                    }
                };
                *effective = Qualified {
                    width: column.width,
                    flags,
                };
            }
        }
        let mut tails = [Absent; 256];
        for column in self.columns.iter().filter(|c| c.is_default_tail()) {
            // Col256U permits 256:256. Its default format applies beyond
            // the BIFF8 grid, so this slice is empty for that input.
            for effective in &mut tails[usize::from(column.first)..] {
                *effective = match *effective {
                    Absent if column.has_qualified_width() => Qualified {
                        width: column.width,
                        flags: column.flags,
                    },
                    _ => Unknown,
                };
            }
        }
        for (explicit, tail) in result.iter_mut().zip(tails) {
            if matches!(*explicit, Absent) {
                *explicit = tail;
            }
        }
        result
    }

    /// Report84 import metrics retain the stored width even when hidden.
    /// The public visible getter below deliberately keeps its zero result.
    pub(crate) fn upper_import_pixels(&self, index: u16) -> GridValue {
        if !self.font_qualified || index >= 256 {
            return unknown("upper COLINFO font/default-XF profile is not qualified");
        }
        let matching = self
            .columns
            .iter()
            .filter(|c| !c.is_default_tail() && c.first <= index && index <= c.last)
            .collect::<Vec<_>>();
        let [column] = matching.as_slice() else {
            return unknown("upper COLINFO must be explicit and nonoverlapping");
        };
        if column.width < 65024
            || column.xf != 15
            || !matches!(column.flags, 2 | 3)
            || column.reserved != 0
        {
            return unknown("upper COLINFO width/style/flags/reserved domain is not qualified");
        }
        qualified(column_units(column.width).1, Some(column.offset))
    }

    pub fn row_pixels(&self, index: u16) -> GridValue {
        self.row_metrics(index).visible_pixels
    }

    pub fn row_metrics(&self, index: u16) -> RowMetrics {
        self.row_metrics_in_domain(index, self.font_qualified)
    }

    pub(crate) fn comment_row_metrics(&self, index: u16) -> RowMetrics {
        self.row_metrics_in_domain(index, self.comment_font_qualified)
    }

    /// Exact Calibri11/Normal/XF source profile qualified by the retained
    /// STANDARDWIDTH operation-order controls. Picture-grid policy is unchanged.
    pub(crate) fn comment_default_width_word(&self) -> Result<Option<u16>> {
        match self.default_widths.as_slice() {
            [] => Ok(None),
            [DefaultWidthRecord::Standard(width)] => {
                ensure!(
                    self.comment_standard_width_qualified && width.is_some(),
                    "comment STANDARDWIDTH font/context/extent UNKNOWN"
                );
                Ok(*width)
            }
            _ => anyhow::bail!("comment legacy/duplicate default-width UNKNOWN"),
        }
    }

    pub(crate) fn comment_default_width(&self) -> Result<Option<f64>> {
        let Some(raw) = self.comment_default_width_word()? else {
            return Ok(None);
        };
        let digit_width = match self.comment_width_profile {
            Some(CommentWidthProfile::Direct(_)) => return Ok(Some(f64::from(raw) / 256.0)),
            Some(CommentWidthProfile::Compensated(digit_width)) => digit_width,
            Some(CommentWidthProfile::LegacyCalibri) | None => 7,
        };
        Ok(Some(
            compensated_default_pixels(raw, digit_width) / f64::from(digit_width),
        ))
    }

    pub(crate) fn comment_uniform_zero_columns(&self) -> bool {
        self.comment_standard_width_qualified
            && self.uniform_comment_carrier()
            && self.comment_column_pixels(0).value() == Some(0)
    }

    fn row_metrics_in_domain(&self, index: u16, default_font_qualified: bool) -> RowMetrics {
        let unavailable = |reason| RowMetrics {
            visible_pixels: unknown(reason),
            anchor_local_pixels: unknown(reason),
            transform_local_pixels: unknown(reason),
        };
        if let Some(rows) = self.rows.get(&index) {
            if rows.len() != 1 {
                return unavailable("duplicate ROW precedence is not qualified");
            }
            let row = rows[0];
            return row_metrics(
                stored_row_twips(row.height),
                row.flags & 0x20 != 0,
                Some(row.offset),
            );
        }
        if !default_font_qualified || self.default_heights.len() != 1 {
            return unavailable("absent ROW with unqualified font/default-height/flags");
        }
        let data = &self.default_heights[0];
        if data.len() != 4 || word(data, 0) & !15 != 0 {
            return unavailable("absent ROW with unqualified default-height extent/flags");
        }
        // Default words deliberately are not masked/capped like stored ROW.
        row_metrics(word(data, 2), word(data, 0) & 2 != 0, None)
    }

    pub(crate) fn comment_column_pixels(&self, index: u16) -> GridValue {
        if !self.comment_font_qualified || index >= 256 {
            return unknown("comment font/default-XF/column domain UNKNOWN");
        }
        if let Some(
            CommentWidthProfile::Direct(digit_width)
            | CommentWidthProfile::Compensated(digit_width),
        ) = self.comment_width_profile
        {
            // Qualification above guarantees one two-byte STANDARDWIDTH and
            // no COLINFO, so every column uses the same exact source ratio.
            if let [DefaultWidthRecord::Standard(Some(raw))] = self.default_widths.as_slice() {
                return qualified(measured_comment_column_pixels(*raw, digit_width), None);
            }
            return unknown("comment STANDARDWIDTH extent UNKNOWN");
        }
        let columns = self.columns_at(index).collect::<Vec<_>>();
        if columns.len() > 1 {
            return unknown("comment overlapping COLINFO UNKNOWN");
        }
        if let Some(column) = columns.first() {
            return qualified(
                if column.flags & 1 != 0 {
                    0
                } else {
                    column_units(column.width).1
                },
                Some(column.offset),
            );
        }
        match self.default_widths.as_slice() {
            [] => qualified(64, None),
            [DefaultWidthRecord::Standard(Some(raw))] => qualified(column_units(*raw).1, None),
            [DefaultWidthRecord::Standard(None)] => unknown("comment STANDARDWIDTH extent UNKNOWN"),
            _ => unknown("comment legacy/duplicate default-width UNKNOWN"),
        }
    }

    fn columns_at(&self, index: u16) -> impl Iterator<Item = &Column> {
        let contains = move |c: &Column| c.first <= index && index <= c.last;
        let use_tail = !self
            .columns
            .iter()
            .any(|c| !c.is_default_tail() && contains(c));
        self.columns
            .iter()
            .filter(move |c| c.is_default_tail() == use_tail && contains(c))
    }

    fn column_record(&self, index: u16) -> Result<Option<&Column>, &'static str> {
        if index >= 256 {
            return Err("column outside BIFF8 range");
        }
        if !self.font_qualified {
            return Err("font or Normal/default-XF identity is not qualified");
        }
        let mut matches = self.columns_at(index);
        let first = matches.next();
        if matches.next().is_some() {
            return Err("overlapping COLINFO precedence is not qualified");
        }
        Ok(first)
    }

    /// Report279 qualifies a single explicit Calibri 11 default with no COLINFO.
    pub(crate) fn calibri_standard_width(&self) -> Option<u16> {
        match self.default_widths.as_slice() {
            [DefaultWidthRecord::Standard(Some(word))]
                if self.calibri11_qualified && self.columns.is_empty() =>
            {
                Some(*word)
            }
            _ => None,
        }
    }

    /// Fixed chart+PNG fixture: Calibri 11, one explicit STANDARDWIDTH=2412,
    /// no COLINFO, and visible uniform 300-twip rows. Its image anchors use
    /// the same verified local and absolute pitches.
    pub(crate) fn picture_uniform_calibri_grid(&self) -> Option<(u32, u32)> {
        if self.calibri_standard_width()? != 2412
            || !matches!(self.default_heights.as_slice(), [row] if row == &[0, 0, 44, 1])
        {
            return None;
        }
        let rows = self.chart_uniform_rows()?;
        let height = rows.visible_pixels.value()?;
        (rows.anchor_local_pixels.value() == Some(height)
            && rows.transform_local_pixels.value() == Some(height))
        .then_some((self.default_column_metrics()?.pixels, height))
    }

    /// A literal zero row grid on the measured Arial 10 implicit columns.
    /// A positive stored row needs the separate sparse grid policy.
    pub(crate) fn arial_uniform_zero_chart_rows(&self) -> bool {
        self.font_qualified
            && self.default_widths.is_empty()
            && self.columns.is_empty()
            && matches!(self.default_heights.as_slice(), [default] if default.as_slice() == [1, 0, 0, 0])
            && self
                .rows
                .values()
                .all(|rows| matches!(rows.as_slice(), [row] if row.height == 0))
    }

    /// A zero raw axis suppresses empty linked counts on qualified grids.
    /// Rounded zeros on a positive-height grid keep them.
    pub(crate) fn chart_empty_linked_cache_has_count(&self) -> bool {
        match self.calibri_standard_width() {
            Some(width) => {
                width != 0
                    && !matches!(self.default_heights.as_slice(), [row] if row.len() == 4 && word(row, 2) == 0)
            }
            None => !self.arial_uniform_zero_chart_rows(),
        }
    }

    /// Report296 qualifies count presence by raw row height on the data sheet.
    /// This profile is independent of the host's pixel rounding and anchoring.
    pub(crate) fn cross_sheet_chart_empty_cache_count(
        &self,
        first: u16,
        last: u16,
    ) -> Option<bool> {
        let [default] = self.default_heights.as_slice() else {
            return None;
        };
        if self.calibri_standard_width()? != 2412 || default.len() != 4 {
            return None;
        }
        let flags = word(default, 0);
        let height = word(default, 2);
        let default_visible = if flags == 0 && height == 300 {
            true
        } else if hidden_default_recovery_height_qualified(flags, height) {
            false
        } else {
            return None;
        };
        let mut stored = 0;
        let mut visible = false;
        for (_, rows) in self.rows.range(first..=last) {
            let [row] = rows.as_slice() else {
                return None;
            };
            if !matches!(row.height, 0 | 2 | 300) || row.flags & 0x9f != 0 {
                return None;
            }
            stored += 1;
            visible |= row.height > 0 && row.flags & 0x20 == 0;
        }
        let slots = usize::from(last - first) + 1;
        Some(visible || default_visible && stored < slots)
    }

    /// Visible uniform grid used by qualified chart anchors.
    pub(crate) fn chart_uniform_rows(&self) -> Option<RowMetrics> {
        let [default] = self.default_heights.as_slice() else {
            return None;
        };
        if default.len() != 4 {
            return None;
        }
        let flags = word(default, 0);
        let height = word(default, 2);
        if self.arial_uniform_zero_chart_rows() {
            return Some(row_metrics(0, false, None));
        }
        if height == 0 && flags <= 3 && self.calibri_standard_width().is_some() {
            // On a zero grid, both hidden and visible stored zero rows
            // contribute zero pitch. Height overrides still require a mixed grid.
            return self
                .rows
                .values()
                .flatten()
                .all(|r| r.height == 0)
                .then(|| row_metrics(0, false, None));
        }
        if flags != 0 {
            return None;
        }
        if self.font_qualified {
            if height != 255 {
                return None;
            }
        } else if self.calibri_standard_width().is_none() || height > 8190 {
            return None;
        }
        if self
            .rows
            .values()
            .flatten()
            .any(|r| r.height != height || r.flags & 0x60 != 0)
        {
            return None;
        }
        Some(row_metrics(height, false, None))
    }

    /// Sparse chart geometry also applies to the measured Arial 10 grid with
    /// a 255-twip default. Its literal zero-height controls remain separate.
    pub(crate) fn chart_sparse_rows(&self) -> Option<SparseChartGrid> {
        let [default] = self.default_heights.as_slice() else {
            return None;
        };
        if default.len() != 4 || word(default, 0) != 0 {
            return None;
        }
        let default_height = word(default, 2);
        let arial = self.font_qualified && default_height == 255;
        if !arial
            && (self.calibri_standard_width()? != 2412
                || default_height != 0 && !positive_chart_default_height_qualified(default_height))
        {
            return None;
        }
        let height_limit = if arial { 8190 } else { 359 };
        let mut overrides = Vec::new();
        for (&index, rows) in &self.rows {
            let [row] = rows.as_slice() else {
                return None;
            };
            let hidden = row.flags & 0x20 != 0;
            // In the Arial controls, a stored manual row can equal the
            // default height and still require the stored-row geometry path.
            let manual_arial_row = arial && row.flags & 0x40 != 0;
            if row.height == default_height && (default_height == 0 || !hidden) && !manual_arial_row
            {
                continue;
            }
            let supported_height =
                (2..=height_limit).contains(&row.height) || !arial && row.height == 0;
            if !supported_height || row.flags & 0x9f != 0 {
                return None;
            }
            overrides.push(SparseChartRow {
                index,
                metrics: row_metrics(row.height, hidden, Some(row.offset)),
                retains_linked_count: row.height != 0 && !hidden,
            });
        }
        let (&last_stored_row, _) = self.rows.last_key_value()?;
        (!overrides.is_empty()).then_some(SparseChartGrid {
            overrides,
            default: row_metrics(default_height, false, None),
            default_retains_linked_count: default_height != 0,
            last_stored_row,
        })
    }

    /// Report273 separates layout pixels from the optional target attribute.
    pub(crate) fn default_column_metrics(&self) -> Option<DefaultColumnMetrics> {
        use DefaultWidthRecord::{Legacy, Standard};
        let modern = |word| {
            let width = compensated_default_pixels(word, 7);
            DefaultColumnMetrics {
                pixels: width.round() as u32,
                output_width: Some(width / 7.0),
            }
        };
        if !self.font_qualified {
            return self.calibri_standard_width().map(modern);
        }
        let legacy = |word, explicit: bool| {
            let pixels = u32::from(word) * 8;
            DefaultColumnMetrics {
                pixels,
                output_width: explicit.then(|| f64::from(pixels) / 7.0),
            }
        };
        Some(match self.default_widths.as_slice() {
            [] => DefaultColumnMetrics {
                pixels: DEFAULT_COLUMN_PIXELS,
                output_width: None,
            },
            [Legacy(Some(word))] if *word <= 255 => legacy(*word, false),
            [Standard(Some(word))] => modern(*word),
            [Legacy(Some(earlier)), Standard(Some(word))] if *earlier <= 255 => modern(*word),
            [Standard(Some(word)), Legacy(Some(8))] => modern(*word),
            [Standard(Some(_)), Legacy(Some(word))] if *word <= 255 => legacy(*word, true),
            _ => return None,
        })
    }

    /// Visible pitch and local marker width when a chart keeps hidden offsets.
    pub(crate) fn chart_column_widths(&self, default_pixels: u32) -> [Option<(u32, u32)>; 256] {
        self.resolved_conversion_columns().map(|column| {
            let (width, flags) = match column {
                ResolvedColumn::Absent => return Some((default_pixels, default_pixels)),
                ResolvedColumn::Qualified { width, flags } => (width, flags),
                ResolvedColumn::Unknown => return None,
            };
            let (characters, pixels) = column_units(width);
            if flags & 1 == 0 {
                return Some((pixels, pixels));
            }
            let marker = if characters == 0 {
                default_pixels
            } else {
                pixels
            };
            Some((0, marker))
        })
    }

    pub fn column(&self, index: u16) -> ColumnGrid {
        let unavailable = |reason| ColumnGrid {
            pixels: unknown(reason),
            displayed_hundredths: unknown(reason),
        };
        let first = match self.column_record(index) {
            Ok(record) => record,
            Err(reason) => return unavailable(reason),
        };
        if let Some(column) = first {
            let (chars, pixels) = if column.flags & 1 != 0 {
                (0, 0)
            } else {
                column_units(column.width)
            };
            return ColumnGrid {
                pixels: qualified(pixels, Some(column.offset)),
                displayed_hundredths: qualified(chars, Some(column.offset)),
            };
        }
        if !self.default_widths.is_empty() {
            return unavailable("explicit default-width records are not qualified");
        }
        ColumnGrid {
            pixels: qualified(DEFAULT_COLUMN_PIXELS, None),
            displayed_hundredths: unknown("default displayed character width not qualified"),
        }
    }
}

pub(crate) fn compensated_default_pixels(raw: u16, digit_width: u32) -> f64 {
    let padding = 1280 / digit_width;
    let threshold = 256 + padding;
    let raw = u32::from(raw);
    if raw < threshold {
        f64::from(raw) / f64::from(threshold) * f64::from(digit_width + 5)
    } else {
        f64::from(raw - padding) / 256.0 * f64::from(digit_width) + 5.0
    }
}

fn round_positive(numerator: u32, denominator: u32) -> u32 {
    (2 * numerator + denominator) / (2 * denominator)
}

fn column_units(raw: u16) -> (u32, u32) {
    // Integer rational form of the independently fixed002 black-box hypothesis.
    // No raw BIFF width is mistaken for displayed API characters or XLSX width.
    let raw = u32::from(raw);
    let padding = 5 * 256 / 7;
    let chars100 = if raw < 256 + padding {
        round_positive(raw * 100, 256 + padding)
    } else {
        round_positive((raw - padding) * 100, 256)
    };
    let pixels = if chars100 <= 100 {
        round_positive(chars100 * 12, 100)
    } else {
        round_positive(chars100 * 7, 100) + 5
    };
    (chars100, pixels)
}

/// Fixed report81/84 serialized width spelling: pixels/7, fifteen digits.
pub(crate) fn serialized_column_width(pixels: u32) -> String {
    if pixels == 0 {
        return "0".to_owned();
    }
    let whole = pixels / 7;
    let digits = if whole == 0 { 0 } else { whole.ilog10() + 1 };
    let places = 15 - digits;
    let scale = 10u64.pow(places);
    let numerator = u64::from(pixels) * scale;
    let rounded = (2 * numerator + 7) / 14;
    let integer = rounded / scale;
    let fraction = format!("{:0width$}", rounded % scale, width = places as usize);
    let fraction = fraction.trim_end_matches('0');
    if fraction.is_empty() {
        integer.to_string()
    } else {
        format!("{integer}.{fraction}")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn default_column_tail_respects_explicit_columns_and_biff_grid_bounds() {
        let mut grid = SheetGrid {
            font_qualified: true,
            calibri11_qualified: false,
            comment_font_qualified: true,
            comment_standard_width_qualified: false,
            comment_width_profile: None,
            implicit_picture_grid: None,
            mixed_picture_columns: None,
            rows: BTreeMap::new(),
            columns: vec![
                Column {
                    offset: 100,
                    first: 0,
                    last: 19,
                    width: 1974,
                    xf: 15,
                    flags: 2,
                    reserved: 0,
                },
                Column {
                    offset: 116,
                    first: 19,
                    last: 256,
                    width: 2925,
                    xf: 15,
                    flags: 0,
                    reserved: 0,
                },
            ],
            default_heights: Vec::new(),
            default_widths: Vec::new(),
        };
        assert_eq!(grid.column_record(19).unwrap().unwrap().offset, 100);
        assert_eq!(grid.column_record(255).unwrap().unwrap().offset, 116);
        assert!(grid.column_record(256).is_err());
        let resolved = grid.resolved_conversion_columns();
        assert!(matches!(
            resolved[19],
            ResolvedColumn::Qualified { width: 1974, .. }
        ));
        assert!(matches!(
            resolved[255],
            ResolvedColumn::Qualified { width: 2925, .. }
        ));
        grid.columns[1].first = 256;
        assert!(grid.column_record(255).unwrap().is_none());
        assert!(matches!(
            grid.resolved_conversion_columns()[255],
            ResolvedColumn::Absent
        ));
    }

    #[test]
    fn ambiguity_stays_unknown_and_absent_rows_do_not_expand_storage() {
        let mut grid = SheetGrid {
            font_qualified: true,
            calibri11_qualified: false,
            comment_font_qualified: true,
            comment_standard_width_qualified: false,
            comment_width_profile: None,
            implicit_picture_grid: None,
            mixed_picture_columns: None,
            rows: BTreeMap::new(),
            columns: Vec::new(),
            default_heights: vec![vec![0, 0, 255, 0]],
            default_widths: Vec::new(),
        };
        assert_eq!(grid.row_pixels(u16::MAX).value(), Some(17));
        assert_eq!(grid.stored_row_count(), 0);
        let row = Row {
            offset: 100,
            height: 300,
            flags: 0,
            comment_default_equivalent: false,
        };
        grid.rows.insert(2, vec![row, row]);
        assert!(matches!(grid.row_pixels(2), GridValue::Unknown { .. }));
        let column = Column {
            offset: 120,
            first: 2,
            last: 4,
            width: 4058,
            xf: 15,
            flags: 2,
            reserved: 0,
        };
        grid.columns = vec![column, column];
        assert!(matches!(grid.column(3).pixels, GridValue::Unknown { .. }));
        assert!(matches!(grid.column(256).pixels, GridValue::Unknown { .. }));
        grid.default_widths
            .push(DefaultWidthRecord::Legacy(Some(8)));
        assert!(matches!(grid.column(0).pixels, GridValue::Unknown { .. }));
        grid.default_heights.push(vec![0, 0, 255, 0]);
        assert!(matches!(grid.row_pixels(1000), GridValue::Unknown { .. }));
        assert_eq!(grid.stored_row_count(), 2);
        assert_eq!(grid.stored_column_range_count(), 2);
    }
}
