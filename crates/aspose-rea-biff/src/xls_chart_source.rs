//! Bounded source fields for embedded BIFF8 column charts.
use crate::biff_records::{
    builtin_palette, parse_xl_unicode_string, read_workbook_stream, stream_sheet_ranges, FontSpec,
    RecordCursor, WorkbookStyles, WorksheetRootCursor,
};
use crate::xls_3d_formula::{globals, Links};
use crate::xls_chart_layout::ChartLayout;
use crate::xls_chart_style::ChartStyle;
use crate::xls_drawing_grid::{RowMetrics, SheetGrid, SparseChartGrid, WorkbookGrid};
use crate::xls_picture_source::{
    collect_stream, nodes, object, one, properties, text, visit, DrawingStream, Node,
};
use anyhow::{ensure, Context, Result};
use calamine::{Data, Range};
use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
    sync::Arc,
};

#[derive(Debug)]
pub struct SeriesRange {
    pub sheet: String,
    pub xti: u16,
    pub first_row: u16,
    pub last_row: u16,
    pub first_col: u16,
    pub last_col: u16,
    pub source_offset: usize,
}

#[derive(Debug)]
pub(crate) enum SeriesName {
    None,
    Literal(String),
    Linked { cell: SeriesRange, cached: String },
}

#[derive(Debug)]
pub enum ChartPoint {
    Number(f64),
    BoolErr { value: u8, is_error: bool },
    Text(String),
    Blank,
}

pub type PointCache = BTreeMap<u16, ChartPoint>;

#[derive(Debug)]
pub enum SeriesData {
    Reference {
        range: SeriesRange,
        cached: PointCache,
        sparse_cross_sheet_count: Option<bool>,
    },
    Literal(PointCache),
}

impl SeriesData {
    pub fn range(&self) -> Option<&SeriesRange> {
        match self {
            Self::Reference { range, .. } => Some(range),
            Self::Literal(_) => None,
        }
    }

    pub fn points(&self) -> &PointCache {
        match self {
            Self::Reference { cached, .. } | Self::Literal(cached) => cached,
        }
    }
}

#[derive(Debug)]
pub struct ColumnSeries {
    pub categories: Option<SeriesData>,
    pub values: SeriesData,
    pub(crate) name: SeriesName,
    pub(crate) string_categories: bool,
    pub group: usize,
}

enum DataReference {
    Range(SeriesRange),
    Literal,
}

impl DataReference {
    fn attach(self, cached: PointCache) -> SeriesData {
        match self {
            Self::Range(range) => SeriesData::Reference {
                range,
                cached,
                sparse_cross_sheet_count: None,
            },
            Self::Literal => SeriesData::Literal(cached),
        }
    }
}

#[derive(Default)]
struct SeriesRecords {
    name_link: Option<SeriesRange>,
    name_text: Option<String>,
    categories: Option<DataReference>,
    values: Option<DataReference>,
    group: Option<u16>,
}

impl SeriesRecords {
    fn finish(self, categories: PointCache, values: PointCache) -> Result<ColumnSeries> {
        let group = usize::from(self.group.context("series lacks a chart-group binding")?);
        let name = match (self.name_link, self.name_text) {
            (Some(cell), Some(cached)) => SeriesName::Linked { cell, cached },
            (Some(_), None) => anyhow::bail!("linked chart series name lacks its BIFF text cache"),
            (None, Some(text)) => SeriesName::Literal(text),
            (None, None) => SeriesName::None,
        };
        ensure!(
            self.categories.is_some() || categories.is_empty(),
            "chart point cache has no matching category source"
        );
        Ok(ColumnSeries {
            categories: self.categories.map(|item| item.attach(categories)),
            values: self
                .values
                .context("chart has no qualified values source")?
                .attach(values),
            name,
            string_categories: false,
            group,
        })
    }
}

fn chart_point(id: u16, data: &[u8]) -> Result<ChartPoint> {
    match id {
        0x0203 if data.len() == 14 => {
            let n = f64::from_le_bytes(data[6..].try_into()?);
            ensure!(n.is_finite(), "nonfinite BIFF chart cache value");
            Ok(ChartPoint::Number(n))
        }
        0x0204
            if data.len() >= 9
                && data[8] <= 1
                && data.len() == 9 + usize::from(word(data, 6)) * (usize::from(data[8]) + 1) =>
        {
            Ok(ChartPoint::Text(parse_xl_unicode_string(&data[6..])?))
        }
        0x0205 if data.len() == 8 && data[7] <= 1 => Ok(ChartPoint::BoolErr {
            value: data[6],
            is_error: data[7] == 1,
        }),
        0x0201 if data.len() == 6 => Ok(ChartPoint::Blank),
        _ => anyhow::bail!("unqualified BIFF chart point record {id:#06x}"),
    }
}

#[derive(Debug, Clone, Copy)]
pub(crate) enum ChartGroupKind {
    Column { gap_width: u16, overlap: i16 },
    Line { grouping: &'static str },
    Pie { angle: u16, hole_size: Option<u16> },
}

#[derive(Debug)]
pub(crate) struct ChartGroup {
    pub axis: usize,
    pub draw_order: usize,
    pub varied: bool,
    pub kind: ChartGroupKind,
}

#[derive(Debug, Clone, Copy)]
pub(crate) enum BlankPlotMode {
    Gap,
    Zero,
    Span,
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct PlotDisplay {
    pub visible_only: bool,
    pub blanks: Option<BlankPlotMode>,
}

impl PlotDisplay {
    fn read(data: &[u8]) -> Option<Self> {
        let [flags, _, blank, _] = *data else {
            return None;
        };
        let blanks = match blank {
            0 => Some(BlankPlotMode::Gap),
            1 => Some(BlankPlotMode::Zero),
            2 => Some(BlankPlotMode::Span),
            _ => None,
        };
        Some(Self {
            visible_only: flags & 2 != 0,
            blanks,
        })
    }
}

#[derive(Debug)]
pub(crate) enum ChartTitle {
    Unspecified,
    Deleted,
    Empty,
    Automatic,
    Literal(String),
    Linked(SeriesRange),
    Unresolved,
}

#[derive(Debug)]
pub(crate) struct ChartTitleFont {
    pub font: FontSpec,
    pub color: Option<[u8; 3]>,
}

#[derive(Debug)]
pub(crate) struct ChartAxisTitle {
    pub(crate) text: String,
    pub(crate) font: Option<ChartTitleFont>,
    pub(crate) rotation: i32,
    pub(crate) stacked: bool,
}

#[derive(Default)]
struct TitleRecords<'a> {
    flags: Option<u8>,
    color_index: Option<u16>,
    font_index: Option<u16>,
    rotation: Option<u16>,
    text: Option<&'a [u8]>,
    reference: Option<(usize, &'a [u8])>,
}

impl TitleRecords<'_> {
    fn font(&self, styles: &WorkbookStyles) -> Option<ChartTitleFont> {
        let index = crate::xls_font_conversion::font_index(self.font_index?).ok()?;
        self.font_at(styles, index)
    }

    fn font_at(&self, styles: &WorkbookStyles, index: usize) -> Option<ChartTitleFont> {
        let font = styles.fonts.get(index)?;
        if font.name.is_empty()
            || !(1.0..=409.0).contains(&font.height_pt)
            || !matches!(font.weight, 400 | 700)
            || font.strike
            || font.escapement != 0
            || !matches!(font.underline, 0 | 2)
        {
            return None;
        }
        let index = self.color_index?;
        let color = if self.flags? & 1 != 0 || index == 0x4d {
            None
        } else {
            Some(
                styles
                    .palette
                    .get(&index)
                    .copied()
                    .or_else(|| builtin_palette(index))?,
            )
        };
        Some(ChartTitleFont {
            font: font.clone(),
            color,
        })
    }

    fn axis_title(&self, links: &Links, styles: Option<&WorkbookStyles>) -> Option<ChartAxisTitle> {
        let ChartTitle::Literal(text) = self.resolve(links) else {
            return None;
        };
        let rotation = i32::from(self.rotation?);
        let (rotation, stacked) = match rotation {
            0..=90 => (-rotation * 60_000, false),
            91..=180 => ((rotation - 90) * 60_000, false),
            255 => (0, true),
            _ => return None,
        };
        let font = styles.and_then(|styles| {
            // FontX uses a one-based workbook-global slot. Chart-local and
            // implicit fonts do not have a workbook Font record here.
            let index = usize::from(self.font_index?.checked_sub(1)?);
            self.font_at(styles, index)
        });
        Some(ChartAxisTitle {
            text,
            font,
            rotation,
            stacked,
        })
    }

    fn resolve(&self, links: &Links) -> ChartTitle {
        let Some(flags) = self.flags else {
            return ChartTitle::Unresolved;
        };
        if flags & 0x40 != 0 {
            return ChartTitle::Deleted;
        }
        match self.reference {
            Some((offset, data @ [0, 2, ..])) => {
                return linked_chart_cell(data, links, offset, LinkedChartText::Title)
                    .map_or(ChartTitle::Unresolved, ChartTitle::Linked);
            }
            Some((_, [0, 0 | 1, 0, 0, 0, 0, 0, 0])) => {}
            _ => return ChartTitle::Unresolved,
        }
        if let Some(text) = self.text {
            match text
                .get(2..)
                .and_then(|data| crate::biff_records::parse_short_unicode_string(data).ok())
            {
                Some(value) if !value.is_empty() => return ChartTitle::Literal(value),
                Some(_) => {}
                None => return ChartTitle::Unresolved,
            }
        }
        if flags & 0x10 != 0 {
            ChartTitle::Automatic
        } else {
            ChartTitle::Empty
        }
    }
}

#[derive(Clone, Copy, Debug)]
pub(crate) struct ChartColumn {
    pub origin: u32,
    pub visible_width: u32,
    pub retained_marker_width: u32,
}

#[derive(Clone, Debug)]
pub(crate) enum ChartRows {
    Uniform(RowMetrics),
    Sparse(Arc<SparseChartGrid>),
}

#[derive(Debug)]
pub struct EmbeddedColumnChart {
    pub sheet: String,
    pub object_id: u16,
    pub object_offset: usize,
    pub shape_id: u32,
    pub bof_offset: usize,
    pub eof_offset: usize,
    pub gap_width: u16,
    /// flags, left column/fraction, top row/fraction, right column/fraction, bottom row/fraction.
    pub anchor: [i32; 9],
    pub series: Vec<ColumnSeries>,
    pub(crate) groups: Vec<ChartGroup>,
    pub(crate) columns: Option<[ChartColumn; 2]>,
    pub(crate) column_grid: Option<Arc<[Option<ChartColumn>; 256]>>,
    pub(crate) rows: Option<ChartRows>,
    pub(crate) empty_linked_caches_have_counts: bool,
    pub(crate) title: ChartTitle,
    pub(crate) title_font: Option<ChartTitleFont>,
    pub(crate) axis_titles: [Option<ChartAxisTitle>; 2],
    pub(crate) default_shape: bool,
    pub(crate) shape_name: Option<String>,
    pub(crate) layout: ChartLayout,
    pub(crate) plot_display: Option<PlotDisplay>,
    pub(crate) style: ChartStyle,
}

impl EmbeddedColumnChart {
    fn qualifies_arial_uniform_zero_grid(&self) -> bool {
        // Moving and absolute anchors re-anchor. The fixed zero-grid
        // empty-cache policy is qualified only for local single-column links.
        self.anchor[0] == 0
            && self.series.iter().all(|series| {
                std::iter::once(&series.values)
                    .chain(series.categories.iter())
                    .all(|data| {
                        matches!(data, SeriesData::Reference { range, cached, .. }
                            if range.sheet == self.sheet && range.first_col == range.last_col
                                && cached.is_empty())
                    })
            })
    }

    fn qualify_sparse_grid(&mut self, workbook_grid: &WorkbookGrid) -> bool {
        matches!(self.anchor[0], 0 | 2 | 3)
            && self.series.iter_mut().all(|series| {
                std::iter::once(&mut series.values)
                    .chain(series.categories.iter_mut())
                    .all(|data| {
                        let SeriesData::Reference {
                            range,
                            cached,
                            sparse_cross_sheet_count,
                        } = data
                        else {
                            return false;
                        };
                        if range.first_col != range.last_col {
                            return false;
                        }
                        if range.sheet == self.sheet {
                            return true;
                        }
                        if !cached.is_empty() {
                            return false;
                        }
                        *sparse_cross_sheet_count =
                            workbook_grid.sheet(&range.sheet).ok().and_then(|grid| {
                                grid.cross_sheet_chart_empty_cache_count(
                                    range.first_row,
                                    range.last_row,
                                )
                            });
                        sparse_cross_sheet_count.is_some()
                    })
            })
    }

    pub(crate) fn count_empty_linked_cache(&self, data: &SeriesData) -> bool {
        if let Some(ChartRows::Sparse(grid)) = &self.rows {
            if let SeriesData::Reference {
                sparse_cross_sheet_count: Some(count),
                ..
            } = data
            {
                return *count;
            }
            return data.range().is_some_and(|range| {
                let start = grid
                    .overrides
                    .partition_point(|row| row.index < range.first_row);
                let end = grid
                    .overrides
                    .partition_point(|row| row.index <= range.last_row);
                let slots = usize::from(range.last_row - range.first_row) + 1;
                (grid.default_retains_linked_count && end - start < slots)
                    || grid.overrides[start..end]
                        .iter()
                        .any(|row| row.retains_linked_count)
            });
        }
        self.empty_linked_caches_have_counts
    }
}

#[derive(Debug)]
pub struct OpenChart {
    pub sheet: String,
    pub source_offset: usize,
    pub reason: String,
}

#[derive(Debug, Default)]
pub struct Inventory {
    pub charts: Vec<EmbeddedColumnChart>,
    pub gaps: Vec<OpenChart>,
}

type Record = (u16, usize, usize);

struct Shape {
    object_id: u16,
    object_offset: usize,
    shape_id: u32,
    anchor: [i32; 9],
    default_shape: bool,
    name: Option<String>,
    name_qualified: bool,
}

fn word(raw: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes(raw[offset..offset + 2].try_into().unwrap())
}

fn chart_shapes(
    stream: &[u8],
    roots: &[Record],
    drawing: &DrawingStream,
) -> Result<BTreeMap<usize, Result<Shape>>> {
    let tree = nodes(&drawing.bytes, 0, 0)?;
    let mut containers = Vec::new();
    visit(&tree, 0xf004, &mut containers);
    let mut found = BTreeMap::new();
    for node in containers {
        let Some(client) = node.children.iter().find(|child| child.kind == 0xf011) else {
            continue;
        };
        // Other shapes may use different Obj layouts. Only consider a client
        // whose actual following root Obj declares an embedded chart.
        let Some(fragment) = drawing.fragments.iter().find(|f| f.end == client.at + 8) else {
            continue;
        };
        let Some(&(_, offset, length)) = roots
            .iter()
            .find(|&&(kind, offset, _)| kind == 0x005d && offset == fragment.next_record)
        else {
            continue;
        };
        let raw = &stream[offset + 4..offset + 4 + length];
        if raw.len() < 6 || word(raw, 4) != 5 {
            continue;
        }
        let child_bof = offset + 4 + length;
        ensure!(
            !found.contains_key(&child_bof),
            "multiple drawing shapes for chart BOF {child_bof}"
        );
        found.insert(child_bof, shape(stream, roots, drawing, node));
    }
    Ok(found)
}

fn shape(
    stream: &[u8],
    roots: &[Record],
    drawing: &DrawingStream,
    node: &Node<'_>,
) -> Result<Shape> {
    let (object_offset, obj) = object(stream, roots, drawing, one(node, 0xf011)?)?;
    let fsp = one(node, 0xf00a)?;
    ensure!(fsp.payload.len() == 8, "invalid chart FSP");
    let props = properties(one(node, 0xf00b)?)?;
    let name = props
        .iter()
        .find(|prop| prop.id == 0x380)
        .map(text)
        .transpose()?
        .filter(|name| !name.is_empty());
    let name_qualified = !node
        .children
        .iter()
        .any(|child| matches!(child.kind, 0xf121 | 0xf122));
    let descriptors = || {
        props
            .iter()
            .filter(|prop| prop.id != 0x380)
            .map(|prop| (prop.id, prop.bid, prop.complex.is_some()))
    };
    let original_host = descriptors()
        .eq([0x007f, 0x00bf, 0x01bf, 0x01c0, 0x01ff, 0x023f].map(|id| (id, false, false)));
    // The measured workbook uses the same chart host with four extra
    // noncomplex FOPTs. Its fill/line controls leave drawing geometry and
    // chart content unchanged in net48. Keep the internal chart styles.
    let measured_host = descriptors().eq([
        0x007f, 0x00bf, 0x0180, 0x0181, 0x0182, 0x01bf, 0x01c0, 0x01c1, 0x01ff, 0x023f,
    ]
    .map(|id| (id, false, false)))
        && props
            .iter()
            .any(|prop| prop.id == 0x0180 && matches!(prop.value, 0 | 9));
    let default_shape = u32::from_le_bytes(fsp.payload[4..].try_into()?) == 2560
        && node.children.len() == 4
        && (original_host || measured_host);
    let anchor = one(node, 0xf010)?;
    ensure!(
        anchor.version == 0 && anchor.instance == 0 && anchor.payload.len() == 18,
        "invalid chart ClientAnchorSheet"
    );
    let words = std::array::from_fn(|index| {
        let value = word(anchor.payload, index * 2);
        match index {
            2 | 4 | 6 | 8 => i32::from(value as i16),
            _ => i32::from(value),
        }
    });
    Ok(Shape {
        object_id: word(obj, 6),
        object_offset,
        shape_id: u32::from_le_bytes(fsp.payload[..4].try_into()?),
        anchor: words,
        default_shape,
        name,
        name_qualified,
    })
}

impl Inventory {
    pub(crate) fn classify_categories(&mut self, sheet: &str, cells: &Range<Data>) {
        for series in self.charts.iter_mut().flat_map(|chart| &mut chart.series) {
            let Some(category) = series
                .categories
                .as_ref()
                .and_then(SeriesData::range)
                .filter(|range| range.sheet == sheet)
            else {
                continue;
            };
            series.string_categories = (category.first_row..=category.last_row).any(|row| {
                (category.first_col..=category.last_col).any(|col| {
                    matches!(
                        cells.get_value((u32::from(row), u32::from(col))),
                        Some(Data::String(_))
                    )
                })
            });
        }
    }
}

fn local_sheet(links: &Links, xti: u16) -> Result<String> {
    Ok(links
        .local_worksheet_for_chart(usize::from(xti))?
        .to_owned())
}

enum LinkedChartText {
    Title,
    SeriesName,
}

fn linked_chart_cell(
    raw: &[u8],
    links: &Links,
    source_offset: usize,
    target: LinkedChartText,
) -> Result<SeriesRange> {
    ensure!(
        raw.len() == 15 && raw[1] == 2 && word(raw, 6) == 7 && raw[8] == 0x3a,
        "linked chart text needs one absolute internal PtgRef3d"
    );
    let xti = word(raw, 9);
    let row = word(raw, 11);
    let encoded_col = word(raw, 13);
    let col = match target {
        // XLSX chart titles use an absolute A1 address for RgceLoc coordinates.
        LinkedChartText::Title => encoded_col & 0x3fff,
        LinkedChartText::SeriesName => encoded_col,
    };
    ensure!(
        col < 256,
        "linked chart text uses relative flags or an invalid column"
    );
    Ok(SeriesRange {
        sheet: local_sheet(links, xti)?,
        xti,
        first_row: row,
        last_row: row,
        first_col: col,
        last_col: col,
        source_offset,
    })
}

fn series_range(raw: &[u8], links: &Links, source_offset: usize) -> Result<SeriesRange> {
    ensure!(
        raw.len() == 19 && raw[1] == 2 && word(raw, 6) == 11 && raw[8] == 0x3b,
        "chart BRAI needs one absolute internal PtgArea3d"
    );
    let xti = word(raw, 9);
    let first_row = word(raw, 11);
    let last_row = word(raw, 13);
    let first_col = word(raw, 15);
    let last_col = word(raw, 17);
    ensure!(
        first_row <= last_row && first_col <= last_col && last_col < 256,
        "chart BRAI range has relative flags or invalid bounds"
    );
    Ok(SeriesRange {
        sheet: local_sheet(links, xti)?,
        xti,
        first_row,
        last_row,
        first_col,
        last_col,
        source_offset,
    })
}

fn data_reference(raw: &[u8], links: &Links, offset: usize) -> Result<DataReference> {
    if raw.len() == 8 && raw[1..] == [1, 0, 0, 0, 0, 0, 0] {
        Ok(DataReference::Literal)
    } else {
        Ok(DataReference::Range(series_range(raw, links, offset)?))
    }
}

fn read_chart(
    raw: &[u8],
    links: &Links,
    sheet: &str,
    bof: usize,
    eof: usize,
    shape: Shape,
    styles: Option<&WorkbookStyles>,
) -> Result<EmbeddedColumnChart> {
    let mut groups = Vec::new();
    let mut previous = None;
    let mut series = Vec::<SeriesRecords>::new();
    let mut chart_groups = Vec::new();
    let mut formats = Vec::new();
    let mut advanced_pie = false;
    let mut axis_parent = None;
    let mut pending_text = &[][..];
    let mut title_records = TitleRecords::default();
    let mut title = ChartTitle::Unspecified;
    let mut title_font = None;
    let mut axis_titles = [None, None];
    let mut seen_axis_title = [false; 2];
    let mut plot_display = None;
    let mut seen_display = false;
    let mut cache_roles = 0u8;
    let mut cache_role = 0u16;
    let mut cache = BTreeMap::<(u16, u16), PointCache>::new();
    for record in RecordCursor::new(raw) {
        let record = record?;
        if cache_role != 0 && !matches!(record.id, 0x1065 | 0x000a) {
            ensure!(
                record.data.len() >= 6 && word(record.data, 4) == 0,
                "formatted or short BIFF chart point record"
            );
            ensure!(
                cache_role != 3,
                "bubble cache values are outside the qualified chart types"
            );
            let data = chart_point(record.id, record.data)?;
            let row = word(record.data, 0);
            let series_no = word(record.data, 2);
            ensure!(
                cache
                    .entry((series_no, cache_role))
                    .or_default()
                    .insert(row, data)
                    .is_none(),
                "duplicate BIFF chart point position"
            );
            continue;
        }
        match record.id {
            0x1033 => {
                groups.push(previous.context("chart Begin without preceding record")?);
                if previous == Some(0x1025) {
                    title_records = TitleRecords {
                        flags: pending_text.get(24).copied(),
                        color_index: pending_text.get(26..28).map(|raw| word(raw, 0)),
                        rotation: pending_text.get(30..32).map(|raw| word(raw, 0)),
                        ..TitleRecords::default()
                    };
                }
            }
            0x1034 => {
                groups.pop().context("chart End without Begin")?;
            }
            0x1003 if groups.as_slice() == [0x1002] => series.push(SeriesRecords::default()),
            0x1025 => pending_text = record.data,
            0x1026 if groups.last() == Some(&0x1025) && record.data.len() == 2 => {
                title_records.font_index = Some(word(record.data, 0));
            }
            0x100d if groups.last() == Some(&0x1025) => title_records.text = Some(record.data),
            0x1051 if groups.last() == Some(&0x1025) && record.data.first() == Some(&0) => {
                title_records.reference = Some((bof + record.offset, record.data));
            }
            0x1027 if groups.last() == Some(&0x1025) && record.data == [1, 0, 0, 0, 0, 0] => {
                title = if matches!(title, ChartTitle::Unspecified) {
                    title_font = styles.and_then(|source| title_records.font(source));
                    title_records.resolve(links)
                } else {
                    title_font = None;
                    ChartTitle::Unresolved
                };
            }
            0x1027 if groups.last() == Some(&0x1025) && matches!(record.data, [2 | 3, 0, ..]) => {
                let axis = usize::from(record.data[0] == 2);
                if groups.as_slice() != [0x1002, 0x1041, 0x1025]
                    || axis_parent != Some(0)
                    || !matches!(record.data, [2 | 3, 0, 0, 0, 0, 0])
                {
                    eprintln!("chart-axis-title-open sheet={sheet:?} source_bof={bof} reason=unqualified axis binding");
                } else {
                    axis_titles[axis] = if seen_axis_title[axis] {
                        None
                    } else {
                        title_records.axis_title(links, styles)
                    };
                    seen_axis_title[axis] = true;
                    if let Some(title) = &axis_titles[axis] {
                        if title.font.is_none() {
                            eprintln!("chart-axis-title-font-open sheet={sheet:?} source_bof={bof} axis={axis}");
                        }
                    } else {
                        eprintln!("chart-axis-title-open sheet={sheet:?} source_bof={bof} axis={axis} reason=duplicate or unqualified text");
                    }
                }
            }
            0x1065 if record.data.len() == 2 && groups.is_empty() => {
                cache_role = word(record.data, 0);
                ensure!(
                    (1..=3).contains(&cache_role) && cache_roles & (1 << cache_role) == 0,
                    "invalid or duplicate BIFF chart cache role"
                );
                cache_roles |= 1 << cache_role;
            }
            0x1044 if groups.as_slice() == [0x1002] => {
                plot_display = if seen_display {
                    None
                } else {
                    PlotDisplay::read(record.data)
                };
                seen_display = true;
            }
            0x1041 if groups.as_slice() == [0x1002] && record.data.len() == 18 => {
                let index = usize::from(word(record.data, 0));
                ensure!(index < 2, "unknown BIFF chart axis parent");
                axis_parent = Some(index);
            }
            0x1014 => {
                ensure!(
                    groups.last() == Some(&0x1041) && record.data.len() == 20,
                    "chart format lacks a supported axis parent"
                );
                formats.push((
                    axis_parent.context("chart format without an axis parent")?,
                    word(record.data, 16) & 1 != 0,
                    usize::from(word(record.data, 18)),
                ));
            }
            0x103a | 0x100c => advanced_pie = true,
            0x1027 if groups.last() == Some(&0x1025) && record.data.starts_with(&[4, 0]) => {
                advanced_pie = true;
            }
            0x1006 if record.data != [0xff, 0xff, 0, 0, 0, 0, 0, 0] => {
                advanced_pie = true;
            }
            0x100b if record.data != [0, 0] => advanced_pie = true,
            0x1007 | 0x100a | 0x1009 if groups.last() == Some(&0x1006) => {
                advanced_pie = true;
            }
            0x1017..=0x1019 => {
                ensure!(
                    groups.last() == Some(&0x1014) && formats.len() == chart_groups.len() + 1,
                    "invalid chart group record ownership"
                );
                let (axis, varied, draw_order) = *formats
                    .last()
                    .context("chart type without a chart format")?;
                let kind = if record.id == 0x1017 {
                    ensure!(
                        record.data.len() == 6 && word(record.data, 4) == 0,
                        "chart is outside the observed clustered column chart layout"
                    );
                    let gap_width = word(record.data, 2);
                    let overlap = word(record.data, 0) as i16;
                    ensure!(
                        gap_width <= 500 && (-100..=100).contains(&overlap),
                        "column spacing is out of range"
                    );
                    ChartGroupKind::Column {
                        gap_width,
                        overlap: -overlap,
                    }
                } else if record.id == 0x1018 {
                    ensure!(record.data.len() == 2, "invalid BIFF Line record size");
                    let grouping = match word(record.data, 0) {
                        0 => "standard",
                        1 => "stacked",
                        3 => "percentStacked",
                        _ => anyhow::bail!("unsupported flags in the BIFF Line record"),
                    };
                    ChartGroupKind::Line { grouping }
                } else {
                    ensure!(record.data.len() == 6, "invalid BIFF Pie record size");
                    let angle = word(record.data, 0);
                    let hole_size = match word(record.data, 2) {
                        0 => None,
                        size @ 10..=90 => Some(size),
                        _ => anyhow::bail!("BIFF Pie hole size is out of range"),
                    };
                    ensure!(
                        angle <= 360 && word(record.data, 4) & !2 == 0,
                        "unqualified BIFF Pie angle, shadow or reserved flags"
                    );
                    ChartGroupKind::Pie { angle, hole_size }
                };
                chart_groups.push(ChartGroup {
                    axis,
                    draw_order,
                    varied,
                    kind,
                });
            }
            0x1051 if groups.last() == Some(&0x1003) => {
                let series = series.last_mut().context("chart BRAI without a series")?;
                let offset = bof + record.offset;
                match record.data.first() {
                    Some(0) if record.data.get(1) == Some(&2) => ensure!(
                        series
                            .name_link
                            .replace(linked_chart_cell(
                                record.data,
                                links,
                                offset,
                                LinkedChartText::SeriesName
                            )?)
                            .is_none(),
                        "duplicate linked chart series name"
                    ),
                    Some(1) => ensure!(
                        series
                            .values
                            .replace(data_reference(record.data, links, offset)?)
                            .is_none(),
                        "duplicate chart value range"
                    ),
                    Some(2) if record.data != [2, 0, 0, 0, 0, 0, 0, 0] => ensure!(
                        series
                            .categories
                            .replace(data_reference(record.data, links, offset)?)
                            .is_none(),
                        "duplicate chart category range"
                    ),
                    Some(_) => {}
                    None => anyhow::bail!("empty chart BRAI"),
                }
            }
            0x100d if groups.last() == Some(&0x1003) => {
                let series = series.last_mut().context("chart text without a series")?;
                let data = record.data.get(2..).context("short chart series text")?;
                let text = crate::biff_records::parse_short_unicode_string(data)?;
                ensure!(
                    series.name_text.replace(text).is_none(),
                    "duplicate chart series text"
                );
            }
            0x1045 if groups.last() == Some(&0x1003) => {
                let series = series.last_mut().context("SerToCrt without a series")?;
                ensure!(
                    record.data.len() == 2 && series.group.replace(word(record.data, 0)).is_none(),
                    "invalid or duplicate series chart-group binding"
                );
            }
            _ => {}
        }
        previous = Some(record.id);
    }
    ensure!(
        groups.is_empty()
            && !series.is_empty()
            && formats.len() == chart_groups.len()
            && (1..=2).contains(&chart_groups.len())
            && chart_groups[0].axis == 0,
        "chart group composition is outside the qualified embedded chart scope"
    );
    chart_groups.sort_by_key(|group| group.draw_order);
    ensure!(
        chart_groups
            .iter()
            .enumerate()
            .all(|(index, group)| group.draw_order == index),
        "chart group draw order cannot be bound to series"
    );
    ensure!(
        cache_roles == 0b1110,
        "chart cache lacks its three BIFF sections"
    );
    let series = series
        .into_iter()
        .enumerate()
        .map(|(index, series)| {
            let index = u16::try_from(index).context("chart series index overflow")?;
            series.finish(
                cache.remove(&(index, 2)).unwrap_or_default(),
                cache.remove(&(index, 1)).unwrap_or_default(),
            )
        })
        .collect::<Result<Vec<_>>>()?;
    ensure!(
        cache.is_empty(),
        "BIFF chart cache refers to a missing series"
    );
    ensure!(
        series.iter().all(|item| item.group < chart_groups.len())
            && (0..chart_groups.len()).all(|group| series.iter().any(|item| item.group == group)),
        "series and chart groups do not have complete ownership"
    );
    if chart_groups
        .iter()
        .any(|group| matches!(group.kind, ChartGroupKind::Pie { .. }))
    {
        ensure!(
            chart_groups.len() == 1 && series.len() == 1 && !advanced_pie,
            "unqualified pie composition, data labels, explosion, 3D, or point formatting"
        );
        let series = &series[0];
        ensure!(
            series.categories.is_some()
                && [&series.values]
                    .into_iter()
                    .chain(series.categories.iter())
                    .all(|data| data.range().is_some() && data.points().is_empty()),
            "unqualified pie category/value link or chart point cache"
        );
    }
    Ok(EmbeddedColumnChart {
        sheet: sheet.to_owned(),
        object_id: shape.object_id,
        object_offset: shape.object_offset,
        shape_id: shape.shape_id,
        bof_offset: bof,
        eof_offset: eof,
        gap_width: chart_groups
            .iter()
            .find_map(|group| match group.kind {
                ChartGroupKind::Column { gap_width, .. } => Some(gap_width),
                ChartGroupKind::Line { .. } | ChartGroupKind::Pie { .. } => None,
            })
            .unwrap_or(150),
        anchor: shape.anchor,
        series,
        groups: chart_groups,
        columns: None,
        column_grid: None,
        rows: None,
        empty_linked_caches_have_counts: true,
        title,
        title_font,
        axis_titles,
        default_shape: shape.default_shape,
        shape_name: None,
        layout: ChartLayout::read(raw)?,
        plot_display,
        style: styles
            .map(|styles| ChartStyle::read(raw, &styles.palette))
            .transpose()?
            .unwrap_or_default(),
    })
}

fn chart_columns(grid: &SheetGrid) -> Option<[Option<ChartColumn>; 256]> {
    let default_pixels = grid.default_column_metrics()?.pixels;
    let mut columns = [None; 256];
    let mut origin = 0;
    for (slot, widths) in columns
        .iter_mut()
        .zip(grid.chart_column_widths(default_pixels))
    {
        let Some((visible_width, retained_marker_width)) = widths else {
            break;
        };
        *slot = Some(ChartColumn {
            origin,
            visible_width,
            retained_marker_width,
        });
        origin += visible_width;
    }
    Some(columns)
}

fn chart_shape_names(
    shapes: &BTreeMap<usize, Result<Shape>>,
    source_bofs: &BTreeSet<usize>,
) -> BTreeMap<usize, String> {
    let mut names: BTreeMap<_, _> = shapes
        .iter()
        .filter_map(|(&bof, shape)| {
            let shape = shape.as_ref().ok().filter(|shape| shape.name_qualified)?;
            Some((bof, shape.name.as_ref()?.clone()))
        })
        .collect();
    // Allocate before filtering unsupported chart bodies. The namespace contains
    // all explicit chart names on this sheet, even those encountered later.
    if !shapes.keys().eq(source_bofs.iter())
        || !shapes
            .values()
            .all(|shape| shape.as_ref().is_ok_and(|shape| shape.name_qualified))
    {
        return names;
    }
    let reserved: BTreeSet<_> = names.values().cloned().collect();
    let mut available = (1usize..)
        .map(|index| format!("Chart {index}"))
        .filter(|name| !reserved.contains(name));
    for &bof in source_bofs {
        names
            .entry(bof)
            .or_insert_with(|| available.next().expect("unbounded default chart names"));
    }
    names
}

pub fn read(path: &Path) -> Result<Inventory> {
    let stream = read_workbook_stream(path)?;
    let (_, sheets) = stream_sheet_ranges(&stream)?;
    let mut result = Inventory::default();
    let mut links = None;
    let mut drawing_grid = None;
    let mut styles = None;
    for (start, end, _, sheet) in sheets {
        let (start, end) = (start as usize, end as usize);
        let mut records = WorksheetRootCursor::new(&stream[start..end]);
        let roots: Vec<_> = records
            .by_ref()
            .map(|item| {
                let record = item?;
                Ok((record.id, start + record.offset, record.data.len()))
            })
            .collect::<Result<_>>()?;
        if records.embedded_charts().is_empty() {
            continue;
        }
        let links = links.get_or_insert_with(|| globals(&stream));
        let styles =
            styles.get_or_insert_with(|| crate::biff_records::parse_globals_styles(&stream));
        let workbook_grid = drawing_grid
            .get_or_insert_with(|| WorkbookGrid::parse(&stream))
            .as_ref()
            .ok();
        let grid = workbook_grid.and_then(|grid| grid.sheet(&sheet).ok());
        let rows = grid.and_then(SheetGrid::chart_uniform_rows);
        let arial_zero_rows = grid.is_some_and(SheetGrid::arial_uniform_zero_chart_rows);
        let sparse_rows = grid.and_then(SheetGrid::chart_sparse_rows).map(Arc::new);
        let columns = grid.and_then(chart_columns).map(Arc::new);
        let drawing = collect_stream(&stream, &roots, 0x00ec);
        let mut shapes = chart_shapes(&stream, &roots, &drawing);
        let bofs = records
            .embedded_charts()
            .iter()
            .map(|range| start + range.bof_offset)
            .collect();
        let mut names = shapes
            .as_ref()
            .map(|shapes| chart_shape_names(shapes, &bofs))
            .unwrap_or_default();
        for range in records.embedded_charts() {
            let bof = start + range.bof_offset;
            let parsed = (|| {
                let links = links.as_ref().map_err(|e| anyhow::anyhow!("{e:#}"))?;
                let shape = shapes
                    .as_mut()
                    .map_err(|e| anyhow::anyhow!("{e:#}"))?
                    .remove(&bof)
                    .context("chart BOF lacks a matching OfficeArt shape and Obj")??;
                read_chart(
                    &stream[bof..start + range.end],
                    links,
                    &sheet,
                    bof,
                    start + range.eof_offset,
                    shape,
                    styles.as_ref().ok(),
                )
            })();
            match parsed {
                Ok(mut chart) => {
                    chart.columns = columns.as_ref().and_then(|columns| {
                        let from = columns.get(usize::try_from(chart.anchor[1]).ok()?)?;
                        let to = columns.get(usize::try_from(chart.anchor[5]).ok()?)?;
                        Some([(*from)?, (*to)?])
                    });
                    chart.column_grid = columns.clone();
                    chart.rows = rows
                        .clone()
                        .filter(|_| !arial_zero_rows || chart.qualifies_arial_uniform_zero_grid())
                        .map(ChartRows::Uniform)
                        .or_else(|| {
                            sparse_rows
                                .as_ref()
                                .filter(|_| {
                                    workbook_grid
                                        .is_some_and(|grid| chart.qualify_sparse_grid(grid))
                                })
                                .cloned()
                                .map(ChartRows::Sparse)
                        });
                    chart.empty_linked_caches_have_counts =
                        grid.is_none_or(SheetGrid::chart_empty_linked_cache_has_count);
                    chart.shape_name = names.remove(&bof);
                    result.charts.push(chart);
                }
                Err(error) => result.gaps.push(OpenChart {
                    sheet: sheet.clone(),
                    source_offset: bof,
                    reason: format!("{error:#}"),
                }),
            }
        }
    }
    Ok(result)
}
