use crate::biff::{unicode, word, Position, Sheet};
use crate::layout::Layout;
use crate::office_art::{ArtRecord, DrawingStream};
use anyhow::{bail, ensure, Context, Result};
use calamine::{Data, Range};
use rust_xlsxwriter::{
    Chart, ChartAxis, ChartAxisCrossing, ChartAxisDateUnitType, ChartAxisLabelPosition,
    ChartEmptyCells, ChartFormat, ChartLine, ChartLineDashType, ChartMarker, ChartMarkerType,
    ChartSolidFill, ChartType, Color, ExcelDateTime, ObjectMovement, Worksheet,
};
use std::collections::{BTreeMap, BTreeSet};

pub type ChartStreams<'a> = BTreeMap<usize, Vec<(u16, &'a [u8])>>;
pub type FormulaInputs = BTreeMap<String, BTreeSet<Position>>;

#[derive(Default)]
pub struct Charts(Vec<EmbeddedChart>);

#[derive(Clone, Debug)]
pub(super) struct ChartDrawingIdentity {
    pub source_order: usize,
    pub object_id: Option<u16>,
    pub object_name: Option<String>,
    pub default_name: Option<String>,
    pub anchor: [u16; 9],
}

fn chart_object_identity(record: &[u8]) -> Option<(u16, bool)> {
    if record.get(..2) != Some(&[0x15, 0])
        || record.get(2..4) != Some(&[0x12, 0])
        || record.get(4..6) != Some(&[5, 0])
    {
        return None;
    }
    let object_id = word(record.get(6..8)?);
    (object_id != 0).then(|| (object_id, record.get(22..) == Some(&[0, 0, 0, 0])))
}

fn default_chart_name(object_id: u16) -> String {
    #[cfg(windows)]
    let language = unsafe { windows_sys::Win32::Globalization::GetUserDefaultUILanguage() };
    #[cfg(not(windows))]
    let language = 0;

    let prefix = match language {
        0x0804 => "图表",
        0x0404 => "圖表",
        0x0411 => "グラフ",
        0x0412 => "차트",
        _ => {
            #[cfg(not(windows))]
            {
                let locale = std::env::var("LC_ALL")
                    .or_else(|_| std::env::var("LC_MESSAGES"))
                    .or_else(|_| std::env::var("LANG"))
                    .unwrap_or_default()
                    .to_ascii_lowercase();
                if locale.starts_with("zh_tw") || locale.starts_with("zh-hant") {
                    "圖表"
                } else if locale.starts_with("zh") {
                    "图表"
                } else if locale.starts_with("ja") {
                    "グラフ"
                } else if locale.starts_with("ko") {
                    "차트"
                } else {
                    "Chart"
                }
            }
            #[cfg(windows)]
            {
                "Chart"
            }
        }
    };
    format!("{prefix} {object_id}")
}

fn chart_shape_name(shape: &ArtRecord<'_>) -> Option<String> {
    let properties = shape.single(0xf00b).ok()?;
    if properties.version != 3 {
        return None;
    }
    let (table, mut complex) = properties
        .payload
        .split_at_checked(usize::from(properties.instance).checked_mul(6)?)?;
    let mut name = None;
    for property in table.chunks_exact(6) {
        let key = word(property);
        if key & 0x8000 == 0 {
            continue;
        }
        let length = usize::try_from(u32::from_le_bytes(property[2..6].try_into().ok()?)).ok()?;
        let (bytes, remaining) = complex.split_at_checked(length)?;
        complex = remaining;
        if key & 0x3fff != 0x0380 {
            continue;
        }
        if name.is_some() {
            return None;
        }
        let bytes = bytes.strip_suffix(&[0, 0])?;
        if bytes.len() % 2 != 0 {
            return None;
        }
        let units = bytes
            .chunks_exact(2)
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect::<Vec<_>>();
        let value = String::from_utf16(&units).ok()?;
        if !value.is_empty() {
            name = Some(value);
        }
    }
    name
}

#[derive(Default)]
struct EmbeddedChart {
    source_order: usize,
    object_id: Option<u16>,
    object_name: Option<String>,
    default_name: Option<String>,
    pie_point_style_omitted: bool,
    anchor: [u16; 9],
    series: Vec<Series>,
    title: Option<Title>,
    category_title: Option<Title>,
    value_title: Option<Title>,
    x_scale: Option<ValueScale>,
    value_scale: Option<ValueScale>,
    category_scale: Option<CategoryScale>,
    date_scale: Option<DateScale>,
    legend: bool,
    display: Option<(bool, ChartEmptyCells)>,
    kind: Option<ChartKind>,
}

enum Title {
    Literal(String),
    Linked(Binding),
}

impl Title {
    fn read_binding(
        data: &[u8],
        resolve_sheet: &impl Fn(u16) -> Result<String>,
    ) -> Result<Binding> {
        ensure!(
            data.len() == 15
                && data[..2] == [0, 2]
                && word(&data[2..]) & 1 == 0
                && word(&data[6..]) == 7
                && matches!(data[8], 0x3a | 0x5a | 0x7a),
            "UNSUPPORTED: linked BIFF chart title requires one internal cell"
        );
        // PtgRef3d stores the actual column in RgceLoc, plus two copy-relative flags.
        let col = word(&data[13..]) & 0x3fff;
        ensure!(col < 256, "invalid linked BIFF chart title column");
        let position = (u32::from(word(&data[11..])), col);
        Ok(Binding {
            sheet: resolve_sheet(word(&data[9..]))?,
            first: position,
            last: position,
        })
    }

    fn apply_axis(&self, axis: &mut ChartAxis) {
        match self {
            Self::Literal(text) => axis.set_name(text.as_str()),
            Self::Linked(cell) => axis.set_name((cell.sheet.as_str(), cell.first.0, cell.first.1)),
        };
    }
}

struct CategoryScale {
    crossing: ChartAxisCrossing,
    label_interval: u16,
    tick_interval: u16,
    between_ticks: bool,
    reverse: bool,
}

impl CategoryScale {
    fn read(data: &[u8], is_date: bool) -> Result<Self> {
        ensure!(data.len() == 8, "invalid BIFF category-axis scale length");
        let flags = word(&data[6..]);
        let index = word(data);
        let label_interval = word(&data[2..]);
        let tick_interval = word(&data[4..]);
        ensure!(
            is_date
                || ((flags & 2 != 0 || (1..=31999).contains(&index))
                    && (1..=31999).contains(&label_interval)
                    && (1..=31999).contains(&tick_interval)),
            "invalid BIFF category-axis crossing or interval"
        );
        Ok(Self {
            crossing: if flags & 2 != 0 {
                ChartAxisCrossing::Max
            } else if is_date {
                ChartAxisCrossing::Automatic
            } else {
                ChartAxisCrossing::CategoryNumber(u32::from(index))
            },
            label_interval: if is_date { 1 } else { label_interval },
            tick_interval: if is_date { 1 } else { tick_interval },
            between_ticks: flags & 1 != 0,
            reverse: flags & 4 != 0,
        })
    }

    fn apply(&self, axis: &mut ChartAxis) {
        axis.set_crossing(self.crossing)
            .set_label_interval(self.label_interval)
            .set_tick_interval(self.tick_interval)
            .set_position_between_ticks(self.between_ticks);
        if self.reverse {
            axis.set_reverse();
        }
    }
}

struct DateScale {
    base: Option<ChartAxisDateUnitType>,
    min: Option<f64>,
    max: Option<f64>,
    crossing: Option<f64>,
    major: Option<(u16, ChartAxisDateUnitType)>,
    minor: Option<(u16, ChartAxisDateUnitType)>,
}

impl DateScale {
    fn read(data: &[u8], cross_at_end: bool) -> Result<Option<Self>> {
        ensure!(data.len() == 18, "invalid BIFF date-axis extension length");
        let flags = word(&data[16..]);
        if flags & 0x10 == 0 {
            return Ok(None);
        }
        let read_unit = |value| match value {
            0 => Ok(ChartAxisDateUnitType::Days),
            1 => Ok(ChartAxisDateUnitType::Months),
            2 => Ok(ChartAxisDateUnitType::Years),
            _ => bail!("invalid BIFF date-axis unit"),
        };
        let base = (flags & 0x20 == 0)
            .then(|| read_unit(word(&data[12..])))
            .transpose()?;
        let read_coordinate = |offset: usize, automatic: bool| -> Result<Option<f64>> {
            if automatic {
                return Ok(None);
            }
            let value = word(&data[offset..]);
            // BIFF month/year coordinates count from January 1900 in the supported
            // epoch. OOXML always stores the corresponding serial day.
            let serial = match base {
                Some(ChartAxisDateUnitType::Days) => f64::from(value),
                Some(ChartAxisDateUnitType::Months) => {
                    ExcelDateTime::from_ymd(1900 + value / 12, (value % 12 + 1) as u8, 1)?.to_excel()
                }
                Some(ChartAxisDateUnitType::Years) => {
                    let year = value.checked_add(1900).context("BIFF date-axis year overflow")?;
                    ExcelDateTime::from_ymd(year, 1, 1)?.to_excel()
                }
                None => bail!("UNSUPPORTED: BIFF chart date axis with fixed coordinates and an automatic base"),
            };
            Ok(Some(serial))
        };
        let min = read_coordinate(0, flags & 1 != 0)?;
        let max = read_coordinate(2, flags & 2 != 0 || cross_at_end)?;
        let crossing = read_coordinate(14, flags & 0x40 != 0 || cross_at_end)?;
        ensure!(
            min.zip(max).is_none_or(|(min, max)| min < max),
            "invalid BIFF date-axis bounds"
        );
        let read_interval = |offset, auto_flag| -> Result<Option<_>> {
            if flags & auto_flag != 0 {
                return Ok(None);
            }
            let count = word(&data[offset..]);
            ensure!(count > 0, "invalid BIFF date-axis tick interval");
            let unit = read_unit(word(&data[offset + 2..]))?;
            Ok(Some((count, unit)))
        };
        Ok(Some(Self {
            base,
            min,
            max,
            crossing,
            major: read_interval(4, 4)?,
            minor: read_interval(8, 8)?,
        }))
    }

    fn apply(&self, axis: &mut ChartAxis) {
        axis.set_date_axis(true);
        if let Some(min) = self.min {
            axis.set_min(min);
        }
        if let Some(max) = self.max {
            axis.set_max(max);
        }
        if let Some(crossing) = self.crossing {
            axis.set_crossing(ChartAxisCrossing::AxisValue(crossing));
        }
        if let Some((count, unit)) = self.major {
            axis.set_major_unit(f64::from(count))
                .set_major_unit_date_type(unit);
        }
        if let Some((count, unit)) = self.minor {
            axis.set_minor_unit(f64::from(count))
                .set_minor_unit_date_type(unit);
        }
    }
}

struct ValueScale {
    min: Option<f64>,
    max: Option<f64>,
    major: Option<f64>,
    minor: Option<f64>,
    crossing: ChartAxisCrossing,
    reverse: bool,
    log_base: Option<u16>,
}

impl ValueScale {
    fn read(data: &[u8]) -> Result<Self> {
        ensure!(data.len() == 42, "invalid BIFF value-axis scale length");
        let flags = word(&data[40..]);
        let logarithmic = flags & 0x20 != 0;
        ensure!(
            !logarithmic || flags & 0x0c == 0x0c,
            "UNSUPPORTED: fixed ticks on a logarithmic BIFF chart axis"
        );
        let mut values = [None; 5];
        for (index, bytes) in data[..40].chunks_exact(8).enumerate() {
            // Crossing at the maximum overrides the stored crossing number.
            if flags & (1 << index) == 0 && !(index == 4 && flags & 0x80 != 0) {
                let value = f64::from_le_bytes(bytes.try_into()?);
                ensure!(value.is_finite(), "non-finite BIFF value-axis setting");
                values[index] = Some(value);
            }
        }
        let [min, max, major, minor, crossing] = values;
        ensure!(
            major.is_none_or(|unit| unit > 0.0)
                && minor.is_none_or(|unit| unit > 0.0)
                && major.zip(minor).is_none_or(|(major, minor)| major >= minor),
            "invalid BIFF value-axis tick intervals"
        );
        Ok(Self {
            min,
            max,
            major,
            minor,
            crossing: if flags & 0x80 != 0 {
                ChartAxisCrossing::Max
            } else {
                crossing.map_or(ChartAxisCrossing::Automatic, ChartAxisCrossing::AxisValue)
            },
            reverse: flags & 0x40 != 0,
            log_base: logarithmic.then_some(10),
        })
    }

    fn read_log_extension(&mut self, data: &[u8]) -> Result<()> {
        // DVAXIS orders the optional maximum, minimum and base tokens.
        ensure!(
            matches!(data.len(), 40 | 56 | 72)
                && word(data) == 0x089e
                && data[12..16] == ((data.len() - 20) as u32).to_le_bytes()
                && data[16] == 0
                && word(&data[18..]) == 1,
            "UNSUPPORTED: logarithmic BIFF chart axis extension with an unfamiliar token chain"
        );
        let mut tokens = data[20..data.len() - 4].chunks_exact(16).peekable();
        let mut read_token = |tag| -> Result<Option<f64>> {
            if !tokens.peek().is_some_and(|token| word(&token[2..]) == tag) {
                return Ok(None);
            }
            let token = tokens.next().context("missing BIFF chart axis token")?;
            let value = f64::from_le_bytes(token[8..16].try_into()?);
            ensure!(
                token[0] == 3 && value.is_finite() && value > 0.0,
                "UNSUPPORTED: invalid logarithmic BIFF chart axis extension value"
            );
            Ok(Some(value))
        };
        let max = read_token(0x0055)?;
        let min = read_token(0x0056)?;
        let base = read_token(0)?
            .context("UNSUPPORTED: logarithmic BIFF chart axis extension without a base token")?;
        ensure!(
            tokens.next().is_none(),
            "UNSUPPORTED: logarithmic BIFF chart axis extension with unexpected tokens"
        );
        ensure!(
            (2.0..=1000.0).contains(&base) && base.fract() == 0.0 && base != 10.0,
            "UNSUPPORTED: logarithmic BIFF chart axis extension requires a custom integer base"
        );
        ensure!(
            self.log_base == Some(10)
                && self.min.is_some() == min.is_some()
                && self.max.is_some() == max.is_some()
                && !matches!(self.crossing, ChartAxisCrossing::AxisValue(_)),
            "UNSUPPORTED: logarithmic BIFF chart axis extension with inconsistent bounds, fixed crossing or duplicate base"
        );
        self.min = min;
        self.max = max;
        self.log_base = Some(base as u16);
        Ok(())
    }

    fn finish(&mut self) -> Result<()> {
        if self.log_base == Some(10) {
            let expand = |exponent: f64| {
                let value = 10.0_f64.powf(exponent);
                ensure!(
                    value.is_finite() && value > 0.0,
                    "BIFF logarithmic value-axis exponent is out of range"
                );
                Ok(value)
            };
            self.min = self.min.map(expand).transpose()?;
            self.max = self.max.map(expand).transpose()?;
            if let ChartAxisCrossing::AxisValue(exponent) = self.crossing {
                self.crossing = ChartAxisCrossing::AxisValue(expand(exponent)?);
            }
        }
        ensure!(
            self.min.zip(self.max).is_none_or(|(min, max)| min < max),
            "invalid BIFF value-axis bounds"
        );
        Ok(())
    }

    fn apply(&self, axis: &mut ChartAxis) {
        if let Some(base) = self.log_base {
            axis.set_log_base(base);
        }
        if let Some(min) = self.min {
            axis.set_min(min);
        }
        if let Some(max) = self.max {
            axis.set_max(max);
        }
        if let Some(major) = self.major {
            axis.set_major_unit(major);
        }
        if let Some(minor) = self.minor {
            axis.set_minor_unit(minor);
        }
        if self.reverse {
            axis.set_reverse();
        }
        axis.set_crossing(self.crossing);
    }
}

#[derive(Clone, Copy)]
enum ChartKind {
    Bars { flags: u16, gap: u16, overlap: i8 },
    Line { grouping: u16 },
    Area { grouping: u16 },
    Pie { rotation: u16, hole: u8 },
    Radar { filled: bool, labels: bool },
    Scatter,
}

impl ChartKind {
    fn read(kind: u16, data: &[u8]) -> Result<Self> {
        match kind {
            0x1017 => {
                ensure!(data.len() == 6, "invalid BIFF bar/column chart record");
                let flags = word(&data[4..]);
                ensure!(
                    matches!(flags, 0..=3 | 6 | 7),
                    "unsupported BIFF bar/column grouping or shadow"
                );
                let overlap = word(data) as i16;
                let gap = word(&data[2..]);
                ensure!(
                    (-100..=100).contains(&overlap) && gap <= 500,
                    "invalid BIFF bar/column overlap or gap"
                );
                Ok(Self::Bars {
                    flags,
                    gap,
                    overlap: -i8::try_from(overlap)?,
                })
            }
            0x1018 => {
                ensure!(
                    data.len() == 2 && matches!(word(data), 0 | 1 | 3),
                    "unsupported BIFF line chart grouping or shadow"
                );
                Ok(Self::Line {
                    grouping: word(data),
                })
            }
            0x1019 => {
                ensure!(data.len() == 6, "invalid BIFF pie chart record");
                let rotation = word(data);
                let hole = word(&data[2..]);
                ensure!(
                    rotation <= 360 && matches!(hole, 0 | 10..=90) && word(&data[4..]) & !2 == 0,
                    "unsupported BIFF pie rotation, hole size or shadow"
                );
                Ok(Self::Pie {
                    rotation,
                    hole: u8::try_from(hole)?,
                })
            }
            0x101a => {
                ensure!(
                    data.len() == 2 && matches!(word(data), 0 | 1 | 3),
                    "unsupported BIFF area chart grouping or shadow"
                );
                Ok(Self::Area {
                    grouping: word(data),
                })
            }
            0x103e | 0x1040 => {
                ensure!(
                    data.len() == 4 && word(data) & !1 == 0,
                    "unsupported BIFF radar flags or shadow"
                );
                Ok(Self::Radar {
                    filled: kind == 0x1040,
                    labels: word(data) & 1 != 0,
                })
            }
            0x101b => {
                ensure!(
                    data.len() == 6 && word(&data[4..]) & !2 == 0,
                    "unsupported BIFF bubble, shadow or scatter flags"
                );
                Ok(Self::Scatter)
            }
            _ => bail!("unsupported BIFF chart type"),
        }
    }

    fn new_chart(self) -> Chart {
        let mut chart = Chart::new(match self {
            Self::Bars { flags: 1, .. } => ChartType::Bar,
            Self::Bars { flags: 2, .. } => ChartType::ColumnStacked,
            Self::Bars { flags: 3, .. } => ChartType::BarStacked,
            Self::Bars { flags: 6, .. } => ChartType::ColumnPercentStacked,
            Self::Bars { flags: 7, .. } => ChartType::BarPercentStacked,
            Self::Bars { .. } => ChartType::Column,
            Self::Line { grouping: 1 } => ChartType::LineStacked,
            Self::Line { grouping: 3 } => ChartType::LinePercentStacked,
            Self::Line { .. } => ChartType::Line,
            Self::Area { grouping: 1 } => ChartType::AreaStacked,
            Self::Area { grouping: 3 } => ChartType::AreaPercentStacked,
            Self::Area { .. } => ChartType::Area,
            Self::Pie { hole: 0, .. } => ChartType::Pie,
            Self::Pie { .. } => ChartType::Doughnut,
            Self::Radar { filled: false, .. } => ChartType::Radar,
            Self::Radar { filled: true, .. } => ChartType::RadarFilled,
            Self::Scatter => ChartType::Scatter,
        });
        if let Self::Pie { rotation, hole } = self {
            chart.set_rotation(rotation);
            if hole != 0 {
                chart.set_hole_size(hole);
            }
        }
        if matches!(self, Self::Radar { labels: false, .. }) {
            chart
                .x_axis()
                .set_label_position(ChartAxisLabelPosition::None);
        }
        chart
    }
}

#[derive(Default)]
struct Series {
    values: Option<Binding>,
    categories: Option<Binding>,
    name: Option<String>,
    name_cell: Option<Binding>,
    roles: BTreeSet<u8>,
    marker: Option<ChartMarker>,
    line: Option<ChartLine>,
    smooth: Option<bool>,
}

struct Binding {
    sheet: String,
    first: (u32, u16),
    last: (u32, u16),
}

impl Binding {
    fn point_count(&self) -> u32 {
        (self.last.0 - self.first.0 + 1) * u32::from(self.last.1 - self.first.1 + 1)
    }

    fn validate(
        &self,
        inventory: &[Sheet],
        cells: &Range<Data>,
        numbers_only: bool,
        allow_missing: bool,
        formula_inputs: &mut FormulaInputs,
    ) -> Result<()> {
        let sheet = inventory
            .iter()
            .find(|item| item.name == self.sheet)
            .context("missing chart data worksheet")?;
        for row in self.first.0..=self.last.0 {
            for col in self.first.1..=self.last.1 {
                let position = (row, u32::from(col));
                let formula = sheet.formulas.all.contains(&position)
                    && !sheet.formulas.omitted.contains(&position);
                let value = cells.get_value(position);
                ensure!(
                    matches!(
                        value,
                        Some(Data::Int(_) | Data::Float(_) | Data::DateTime(_))
                    ) || (!numbers_only
                        && matches!(value, Some(Data::String(text)) if !text.is_empty()))
                        || (allow_missing && !formula && matches!(value, None | Some(Data::Empty))),
                    "chart data contains a blank, error, or unsupported type"
                );
                if formula {
                    formula_inputs
                        .entry(self.sheet.clone())
                        .or_default()
                        .insert(position);
                }
            }
        }
        Ok(())
    }
}

impl Charts {
    pub fn from_chart_sheet(
        records: &[(u16, &[u8])],
        resolve_sheet: impl Fn(u16) -> Result<String>,
    ) -> Result<Self> {
        // Keep the source tab identity, but place its chart on the resulting
        // worksheet. Chart-sheet print geometry has no worksheet equivalent.
        let anchor = [0, 0, 0, 0, 0, 12, 0, 24, 0];
        let chart = EmbeddedChart::read(anchor, records, &resolve_sheet)?;
        Ok(Self(vec![chart]))
    }

    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub fn has_omitted_pie_point_styles(&self) -> bool {
        self.0.iter().any(|chart| chart.pie_point_style_omitted)
    }

    pub fn has_fixed_date_base(&self) -> bool {
        self.0.iter().any(|chart| {
            chart
                .date_scale
                .as_ref()
                .is_some_and(|scale| scale.base.is_some())
        })
    }

    pub fn len(&self) -> usize {
        self.0.len()
    }

    #[cfg(test)]
    pub fn drawing_order(&self, layout: &Layout) -> Result<Vec<usize>> {
        Ok(self
            .in_package_order(layout)?
            .map(|chart| chart.source_order)
            .collect())
    }

    pub fn drawing_identities(&self, layout: &Layout) -> Result<Vec<ChartDrawingIdentity>> {
        Ok(self
            .in_package_order(layout)?
            .map(|chart| ChartDrawingIdentity {
                source_order: chart.source_order,
                object_id: chart.object_id,
                object_name: chart.object_name.clone(),
                default_name: chart.default_name.clone(),
                anchor: chart.anchor,
            })
            .collect())
    }

    pub fn date_bases(&self, layout: &Layout) -> Result<Vec<Option<ChartAxisDateUnitType>>> {
        Ok(self
            .in_package_order(layout)?
            .map(|chart| chart.date_scale.as_ref().and_then(|scale| scale.base))
            .collect())
    }

    fn in_package_order<'a>(
        &'a self,
        layout: &Layout,
    ) -> Result<impl Iterator<Item = &'a EmbeddedChart>> {
        // The pinned xlsxwriter numbers chart parts in worksheet order, then
        // sorts by (row, column, y offset, x offset) within each worksheet.
        // Reject duplicate keys before insertion, which would replace a chart.
        let mut order = BTreeMap::new();
        for chart in &self.0 {
            let [_, col, _, row, ..] = chart.anchor;
            let (x, y) = chart.origin_offsets(layout);
            ensure!(
                order.insert((row, col, y, x), chart).is_none(),
                "BIFF charts have overlapping insertion coordinates"
            );
        }
        Ok(order.into_values())
    }

    pub fn read(
        worksheet: &[(u16, &[u8])],
        mut streams: ChartStreams<'_>,
        resolve_sheet: impl Fn(u16) -> Result<String>,
        mut report: impl FnMut(usize, anyhow::Error),
    ) -> Result<Self> {
        for (index, &(kind, data)) in worksheet.iter().enumerate() {
            if kind == 0x005d && data.get(4..6) == Some(&[5, 0]) && !streams.contains_key(&index) {
                report(
                    index,
                    anyhow::anyhow!("chart object without a chart substream"),
                );
            }
        }
        if streams.is_empty() {
            return Ok(Self::default());
        }
        let drawing = DrawingStream::collect(worksheet, 0x00ec);
        let roots = drawing.nodes()?;
        let mut charts = Vec::new();
        for shape in roots
            .iter()
            .filter(|node| node.kind == 0xf002)
            .flat_map(|node| node.children.iter().filter(|node| node.kind == 0xf003))
            .flat_map(|node| node.children.iter().filter(|node| node.kind == 0xf004))
        {
            let Some(client) = shape.children.iter().find(|node| node.kind == 0xf011) else {
                continue;
            };
            let Ok(index) = drawing.following_record(client) else {
                continue;
            };
            let Some(records) = streams.remove(&index) else {
                continue;
            };
            let object_name = chart_shape_name(shape);
            let chart_identity = worksheet
                .get(index)
                .and_then(|(kind, data)| (*kind == 0x005d).then_some(*data))
                .and_then(chart_object_identity);
            let parsed = (|| -> Result<EmbeddedChart> {
                let anchor = shape.single(0xf010)?;
                ensure!(
                    anchor.version == 0 && anchor.instance == 0 && anchor.payload.len() == 18,
                    "invalid BIFF chart anchor"
                );
                let anchor = std::array::from_fn(|index| word(&anchor.payload[index * 2..]));
                let mut chart = EmbeddedChart::read(anchor, &records, &resolve_sheet)?;
                chart.source_order = index;
                if let Some((object_id, has_default_name)) = chart_identity {
                    chart.object_id = Some(object_id);
                    chart.object_name = object_name;
                    if has_default_name && chart.object_name.is_none() {
                        chart.default_name = Some(default_chart_name(object_id));
                    }
                }
                Ok(chart)
            })();
            match parsed {
                Ok(chart) => charts.push(chart),
                Err(error) => report(index, error),
            }
        }
        for index in streams.keys() {
            report(
                *index,
                anyhow::anyhow!("chart substream without a root-level drawing anchor"),
            );
        }
        Ok(Self(charts))
    }

    pub fn collect_formula_inputs(
        &self,
        inventory: &[Sheet],
        layout: &Layout,
        mut read: impl FnMut(&str) -> Result<Range<Data>>,
        formula_inputs: &mut FormulaInputs,
        mut report: impl FnMut(usize, anyhow::Error),
    ) -> BTreeSet<usize> {
        let mut skipped = BTreeSet::new();
        let mut positions = BTreeSet::new();
        for item in &self.0 {
            let mut inputs = FormulaInputs::new();
            let result = (|| -> Result<()> {
                let [_, col, _, row, ..] = item.anchor;
                let [x, y, _, _] = item.geometry(layout)?;
                let key = (row, col, y, x);
                ensure!(
                    !positions.contains(&key),
                    "BIFF charts have overlapping insertion coordinates"
                );
                item.collect_sources(inventory, &mut read, &mut inputs)?;
                positions.insert(key);
                Ok(())
            })();
            match result {
                Ok(()) => {
                    for (name, cells) in inputs {
                        formula_inputs.entry(name).or_default().extend(cells);
                    }
                }
                Err(error) => {
                    skipped.insert(item.source_order);
                    report(item.source_order, error);
                }
            }
        }
        skipped
    }

    pub fn remove_skipped(&mut self, skipped: &BTreeSet<usize>) {
        self.0
            .retain(|chart| !skipped.contains(&chart.source_order));
    }

    pub fn apply(&self, layout: &Layout, worksheet: &mut Worksheet) -> Result<()> {
        for item in self.in_package_order(layout)? {
            item.apply(layout, worksheet)?;
        }
        Ok(())
    }
}

impl EmbeddedChart {
    fn collect_sources(
        &self,
        inventory: &[Sheet],
        mut read: impl FnMut(&str) -> Result<Range<Data>>,
        formula_inputs: &mut FormulaInputs,
    ) -> Result<()> {
        let item = self;
        for title in [&item.title, &item.category_title, &item.value_title] {
            if let Some(Title::Linked(cell)) = title {
                let cells = read(&cell.sheet)?;
                let position = (cell.first.0, u32::from(cell.first.1));
                let value = cells.get_value(position);
                let empty = matches!(value, None | Some(Data::Empty))
                    || matches!(value, Some(Data::String(text)) if text.is_empty());
                if empty {
                    // Preserve a link to an empty cell or a formula whose saved
                    // result is empty. Do not synthesize a chart-cache value.
                    continue;
                }
                ensure!(
                    matches!(
                        cells.get_value((cell.first.0, u32::from(cell.first.1))),
                        Some(Data::String(text)) if !text.is_empty()
                    ),
                    "UNSUPPORTED: linked BIFF chart title requires saved non-empty text"
                );
                cell.validate(inventory, &cells, false, false, formula_inputs)?;
            }
        }
        for series in &item.series {
            let scatter = matches!(item.kind, Some(ChartKind::Scatter));
            let numeric_categories = item.date_scale.is_some();
            for (binding, numbers_only, allow_missing) in [
                (series.values.as_ref(), true, true),
                (
                    series.categories.as_ref(),
                    numeric_categories,
                    !scatter && !numeric_categories,
                ),
                (series.name_cell.as_ref(), false, false),
            ] {
                if let Some(binding) = binding {
                    binding.validate(
                        inventory,
                        &read(&binding.sheet)?,
                        numbers_only,
                        allow_missing,
                        formula_inputs,
                    )?;
                }
            }
        }
        Ok(())
    }
    fn read(
        anchor: [u16; 9],
        records: &[(u16, &[u8])],
        resolve_sheet: &impl Fn(u16) -> Result<String>,
    ) -> Result<Self> {
        let mut chart = Self {
            anchor,
            ..Self::default()
        };
        let mut parents = Vec::new();
        let mut previous = None;
        let mut axis_type = None;
        let mut category_range = None;
        let mut category_date_extension = None;
        let mut group_seen = false;
        let mut pie_style_unsupported = false;
        let mut series_format = None;
        let mut series_styles = Vec::new();
        let mut cache = false;
        let mut text = None;
        let mut text_binding = None;
        for &(kind, data) in records {
            ensure!(
                !cache || matches!(kind, 0x1065 | 0x089e | 0x089f | 0x000a),
                "independent BIFF chart point cache is unsupported"
            );
            match kind {
                0x1033 => {
                    let owner = previous.context("chart Begin without owner")?;
                    parents.push(owner);
                    if owner == 0x1025 {
                        text = None;
                        text_binding = None;
                    }
                }
                0x1034 => {
                    parents.pop().context("chart End without Begin")?;
                }
                0x1003 if parents.as_slice() == [0x1002] => chart.series.push(Series::default()),
                0x1041 => ensure!(
                    data.starts_with(&[0, 0]),
                    "secondary chart axis unsupported"
                ),
                0x101d if parents.as_slice() == [0x1002, 0x1041] => {
                    axis_type = data.get(..2).map(word);
                }
                0x1020
                    if axis_type == Some(0) && parents.as_slice() == [0x1002, 0x1041, 0x101d] =>
                {
                    ensure!(
                        category_range.replace(data).is_none(),
                        "duplicate BIFF category-axis scale"
                    );
                }
                0x1062
                    if axis_type == Some(0) && parents.as_slice() == [0x1002, 0x1041, 0x101d] =>
                {
                    ensure!(
                        category_date_extension.replace(data).is_none(),
                        "duplicate BIFF date-axis extension"
                    );
                }
                0x101f => {
                    ensure!(
                        parents.as_slice() == [0x1002, 0x1041, 0x101d],
                        "UNSUPPORTED: BIFF scale outside a unique primary value axis"
                    );
                    let target = match axis_type {
                        Some(0) => &mut chart.x_scale,
                        Some(1) => &mut chart.value_scale,
                        _ => bail!("UNSUPPORTED: BIFF scale outside a unique primary value axis"),
                    };
                    ensure!(target.is_none(), "duplicate BIFF value-axis scale");
                    *target = Some(ValueScale::read(data)?);
                }
                0x089e | 0x089f if parents.as_slice() == [0x1002, 0x1041, 0x101d] => {
                    let scale = match axis_type {
                        Some(0) => chart.x_scale.as_mut(),
                        Some(1) => chart.value_scale.as_mut(),
                        _ => None,
                    };
                    if let Some(scale) = scale.filter(|axis| axis.log_base.is_some()) {
                        ensure!(
                            kind == 0x089e,
                            "UNSUPPORTED: continued logarithmic BIFF chart axis extension"
                        );
                        scale.read_log_extension(data)?;
                    }
                }
                0x1045 => ensure!(data == [0, 0], "series assigned to unsupported chart group"),
                0x1014 => {
                    ensure!(
                        !group_seen
                            && parents.as_slice() == [0x1002, 0x1041]
                            && data.len() == 20
                            && word(&data[18..]) == 0,
                        "only a single primary BIFF chart group is supported"
                    );
                    group_seen = true;
                }
                0x1017..=0x101b | 0x103e | 0x1040 => {
                    ensure!(
                        group_seen && chart.kind.is_none() && parents.last() == Some(&0x1014),
                        "invalid BIFF chart group ownership or duplicate type"
                    );
                    chart.kind = Some(ChartKind::read(kind, data)?);
                }
                0x101c | 0x103f | 0x103a | 0x1048 | 0x104b | 0x105b | 0x1061 | 0x1063 => {
                    bail!("unsupported BIFF chart type or additional data series feature")
                }
                0x1006 => {
                    pie_style_unsupported |= data != [0xff, 0xff, 0, 0, 0, 0, 0, 0];
                    series_format = (parents.as_slice() == [0x1002, 0x1003] && data.len() == 8)
                        .then(|| (word(data), usize::from(word(&data[2..]))));
                }
                0x1007 | 0x1009 | 0x105d
                    if kind == 0x1009 || parents.starts_with(&[0x1002, 0x1003]) =>
                {
                    let owner = if parents.as_slice() == [0x1002, 0x1003, 0x1006] {
                        chart
                            .series
                            .len()
                            .checked_sub(1)
                            .filter(|&index| series_format == Some((u16::MAX, index)))
                    } else {
                        None
                    };
                    series_styles.push((kind, owner, data));
                }
                0x100b if data != [0, 0] => pie_style_unsupported = true,
                0x1044 if parents.as_slice() == [0x1002] => {
                    let [flags, _, blanks, _] = data else {
                        bail!("invalid chart display settings")
                    };
                    let blanks = match blanks {
                        0 => ChartEmptyCells::Gaps,
                        1 => ChartEmptyCells::Zero,
                        2 => ChartEmptyCells::Connected,
                        _ => bail!("unsupported chart blank display mode"),
                    };
                    ensure!(
                        chart.display.replace((flags & 2 != 0, blanks)).is_none(),
                        "duplicate chart display settings"
                    );
                }
                0x1015 => chart.legend = true,
                0x1051 if parents.last() == Some(&0x1003) => {
                    chart
                        .series
                        .last_mut()
                        .context("chart data reference outside a series")?
                        .read_reference(data, resolve_sheet)?;
                }
                0x100d if parents.last() == Some(&0x1003) => {
                    let series = chart
                        .series
                        .last_mut()
                        .context("chart text outside a series")?;
                    ensure!(
                        series.name.replace(short_text(data)?).is_none(),
                        "duplicate series name"
                    );
                }
                0x100d if parents.last() == Some(&0x1025) => text = Some(short_text(data)?),
                0x1051 if parents.last() == Some(&0x1025) && data.get(1) == Some(&2) => {
                    ensure!(text_binding.is_none(), "duplicate chart title reference");
                    text_binding = Some(Title::read_binding(data, resolve_sheet)?);
                }
                0x1027 if parents.last() == Some(&0x1025) => {
                    let target = match data {
                        [1, 0, 0, 0, 0, 0] => &mut chart.title,
                        [2, 0, 0, 0, 0, 0] => &mut chart.value_title,
                        [3, 0, 0, 0, 0, 0] => &mut chart.category_title,
                        _ => bail!("unsupported BIFF chart label target"),
                    };
                    ensure!(target.is_none(), "duplicate chart title");
                    *target = if let Some(cell) = text_binding.take() {
                        Some(Title::Linked(cell))
                    } else {
                        text.take()
                            .filter(|value| !value.is_empty())
                            .map(Title::Literal)
                    };
                }
                0x1065 if parents.is_empty() => cache = true,
                _ => (),
            }
            previous = Some(kind);
        }
        if let Some(extension) = category_date_extension {
            let cross_at_end = category_range
                .and_then(|range| range.get(6..8))
                .is_some_and(|flags| word(flags) & 2 != 0);
            chart.date_scale = DateScale::read(extension, cross_at_end)?;
        }
        if let Some(category) = category_range {
            chart.category_scale = Some(CategoryScale::read(category, chart.date_scale.is_some())?);
        }
        if chart.date_scale.is_some() {
            ensure!(
                chart.category_scale.is_some()
                    && chart.series.iter().all(|series| series.categories.is_some())
                    && matches!(
                        chart.kind,
                        Some(ChartKind::Bars { flags: 0 | 2 | 6, .. } | ChartKind::Line { .. } | ChartKind::Area { .. })
                    ),
                "UNSUPPORTED: BIFF chart date axis outside a supported primary category axis with explicit dates"
            );
        }
        for scale in [&mut chart.x_scale, &mut chart.value_scale]
            .into_iter()
            .flatten()
        {
            scale.finish()?;
        }
        ensure!(
            chart.category_scale.is_none()
                || matches!(
                    chart.kind,
                    Some(
                        ChartKind::Bars { .. }
                            | ChartKind::Line { .. }
                            | ChartKind::Area { .. }
                            | ChartKind::Radar { .. }
                    )
                ),
            "UNSUPPORTED: BIFF category scale on a chart without a category axis"
        );
        ensure!(
            parents.is_empty()
                && chart.kind.is_some()
                && !chart.series.is_empty()
                && chart.series.iter().all(|series| series.values.is_some()),
            "incomplete BIFF chart group or series range"
        );
        for series in &chart.series {
            if let (Some(categories), Some(values)) = (&series.categories, &series.values) {
                ensure!(
                    categories.point_count() == values.point_count(),
                    "chart category and value ranges have different lengths"
                );
            }
        }
        if matches!(chart.kind, Some(ChartKind::Pie { .. })) {
            ensure!(
                chart
                        .series
                        .iter()
                        .all(|series| series.categories.is_some())
                    && chart.value_scale.is_none()
                    && chart.category_title.is_none()
                    && chart.value_title.is_none(),
                "pie and doughnut require explicit category ranges and supported axes (missing categories: {}, value axis: {}, category title: {}, value title: {})",
                chart.series.iter().any(|series| series.categories.is_none()),
                chart.value_scale.is_some(),
                chart.category_title.is_some(),
                chart.value_title.is_some()
            );
            chart.pie_point_style_omitted = pie_style_unsupported;
        }
        if matches!(chart.kind, Some(ChartKind::Radar { .. })) {
            ensure!(
                chart
                    .series
                    .iter()
                    .all(|series| series.categories.is_some()),
                "BIFF radar requires explicit category ranges"
            );
        }
        if matches!(chart.kind, Some(ChartKind::Scatter)) {
            ensure!(
                chart
                    .series
                    .iter()
                    .all(|series| series.categories.is_some()),
                "BIFF scatter requires explicit X and Y ranges"
            );
        } else {
            ensure!(
                chart.x_scale.is_none(),
                "BIFF horizontal value-axis scale requires a scatter chart"
            );
        }
        if matches!(
            chart.kind,
            Some(ChartKind::Line { .. } | ChartKind::Radar { .. } | ChartKind::Scatter)
        ) {
            let mut seen = BTreeSet::new();
            for (kind, owner, data) in series_styles {
                let field = match kind {
                    0x1007 => "line",
                    0x1009 => "marker",
                    _ => "smoothing",
                };
                let index = owner.with_context(|| {
                    format!("unsupported BIFF point {field} or mismatched series owner")
                })?;
                ensure!(seen.insert((index, kind)), "duplicate BIFF series {field}");
                let series = &mut chart.series[index];
                match kind {
                    0x1007 => series.line = read_series_line(data)?,
                    0x1009 => series.marker = Some(read_marker(data)?),
                    _ => {
                        ensure!(
                            data.len() == 2 && word(data) & !3 == 0,
                            "unsupported BIFF series smoothing flags or shadow"
                        );
                        let smooth = word(data) & 1 != 0;
                        ensure!(
                            !smooth || !matches!(chart.kind, Some(ChartKind::Radar { .. })),
                            "unsupported BIFF radar smoothing"
                        );
                        series.smooth = Some(smooth);
                    }
                }
            }
        }
        Ok(chart)
    }

    fn origin_offsets(&self, layout: &Layout) -> (u64, u64) {
        let [_, col, dx, row, dy, ..] = self.anchor;
        (
            u64::from(layout.picture_column_pixels(col)) * u64::from(dx) / 1024,
            u64::from(layout.picture_row_twips(row)) * u64::from(dy) * 96 / (256 * 1440),
        )
    }

    fn geometry(&self, layout: &Layout) -> Result<[u32; 4]> {
        let [movement, left, start_dx, top, start_dy, right, end_dx, bottom, end_dy] = self.anchor;
        ensure!(
            matches!(movement, 0 | 2 | 3),
            "unsupported BIFF chart movement"
        );
        ensure!(
            left < 256
                && right < 256
                && start_dx <= 1024
                && end_dx <= 1024
                && start_dy <= 256
                && end_dy <= 256,
            "unsupported BIFF chart anchor bounds"
        );
        let x = |column, fraction| {
            u64::from(layout.picture_column_pixels(column)) * u64::from(fraction) / 1024
        };
        let y = |row, fraction| {
            u64::from(layout.picture_row_twips(row)) * u64::from(fraction) * 96 / (256 * 1440)
        };
        let (dx, dy) = self.origin_offsets(layout);
        let width = (layout.picture_col_offset(right) / 9525 + x(right, end_dx))
            .checked_sub(layout.picture_col_offset(left) / 9525 + dx)
            .filter(|value| *value > 0)
            .context("empty BIFF chart width")?;
        let height = (layout.picture_row_offset(bottom) / 9525 + y(bottom, end_dy))
            .checked_sub(layout.picture_row_offset(top) / 9525 + dy)
            .filter(|value| *value > 0)
            .context("empty BIFF chart height")?;
        Ok([
            u32::try_from(dx)?,
            u32::try_from(dy)?,
            u32::try_from(width)?,
            u32::try_from(height)?,
        ])
    }

    fn apply(&self, layout: &Layout, worksheet: &mut Worksheet) -> Result<()> {
        let [movement, left, _, top, ..] = self.anchor;
        let [dx, dy, _, height] = self.geometry(layout)?;
        let width = layout.chart_width_for_writer(self.anchor)?;
        let kind = self.kind.context("missing chart group")?;
        let mut chart = kind.new_chart();
        chart.set_width(width).set_height(height);
        chart.set_object_movement(match movement {
            0 => ObjectMovement::MoveAndSizeWithCells,
            2 => ObjectMovement::MoveButDontSizeWithCells,
            3 => ObjectMovement::DontMoveOrSizeWithCells,
            _ => bail!("unsupported BIFF chart movement"),
        });
        match &self.title {
            Some(Title::Literal(text)) => chart.title().set_name(text.as_str()),
            Some(Title::Linked(cell)) => {
                chart
                    .title()
                    .set_name((cell.sheet.as_str(), cell.first.0, cell.first.1))
            }
            None => chart.title().set_hidden(),
        };
        if !self.legend {
            chart.legend().set_hidden();
        }
        let horizontal = matches!(
            kind,
            ChartKind::Bars {
                flags: 1 | 3 | 7,
                ..
            }
        );
        if let Some(scale) = &self.category_scale {
            scale.apply(if horizontal {
                chart.y_axis()
            } else {
                chart.x_axis()
            });
        }
        if let Some(scale) = &self.date_scale {
            scale.apply(chart.x_axis());
        }
        if let Some(title) = &self.category_title {
            let axis = if horizontal {
                chart.y_axis()
            } else {
                chart.x_axis()
            };
            title.apply_axis(axis);
        }
        if let Some(title) = &self.value_title {
            let axis = if horizontal {
                chart.x_axis()
            } else {
                chart.y_axis()
            };
            title.apply_axis(axis);
        }
        if let Some(scale) = &self.value_scale {
            scale.apply(if horizontal {
                chart.x_axis()
            } else {
                chart.y_axis()
            });
        }
        if let Some(scale) = &self.x_scale {
            scale.apply(chart.x_axis());
        }
        if let Some((visible_only, blanks)) = &self.display {
            chart.show_empty_cells_as(blanks.clone());
            if !visible_only {
                chart.show_hidden_data();
            }
        }
        for (index, item) in self.series.iter().enumerate() {
            let series = chart.add_series();
            if let Some(marker) = &item.marker {
                series.set_marker(marker);
            }
            if let Some(line) = &item.line {
                series.set_format(&mut line.clone());
            }
            if let Some(smooth) = item.smooth {
                series.set_smooth(smooth);
            }
            let values = item.values.as_ref().context("missing chart values")?;
            series.set_values((
                values.sheet.as_str(),
                values.first.0,
                values.first.1,
                values.last.0,
                values.last.1,
            ));
            if index == 0 {
                if let ChartKind::Bars { gap, overlap, .. } = kind {
                    series.set_gap(gap).set_overlap(overlap);
                }
            }
            if let Some(categories) = &item.categories {
                // For XY charts BIFF category links are X and value links are Y.
                // This follows the Series metadata and LibreOffice's BIFF reader.
                series.set_categories((
                    categories.sheet.as_str(),
                    categories.first.0,
                    categories.first.1,
                    categories.last.0,
                    categories.last.1,
                ));
            }
            if let Some(name) = &item.name_cell {
                series.set_name((name.sheet.as_str(), name.first.0, name.first.1));
            } else if let Some(name) = item.name.as_deref().filter(|name| !name.is_empty()) {
                series.set_name(name);
            }
        }
        worksheet.insert_chart_with_offset(u32::from(top), left, &chart, dx, dy)?;
        Ok(())
    }
}

fn read_marker(data: &[u8]) -> Result<ChartMarker> {
    ensure!(data.len() == 20, "invalid BIFF MarkerFormat length");
    let mut marker = ChartMarker::new();
    let shape = match word(&data[8..]) {
        0 => {
            marker.set_none();
            return Ok(marker);
        }
        1 => ChartMarkerType::Square,
        2 => ChartMarkerType::Diamond,
        3 => ChartMarkerType::Triangle,
        4 => ChartMarkerType::X,
        5 => ChartMarkerType::Star,
        6 => ChartMarkerType::ShortDash,
        7 => ChartMarkerType::LongDash,
        8 => ChartMarkerType::Circle,
        9 => ChartMarkerType::PlusSign,
        _ => bail!("unsupported BIFF marker shape"),
    };
    let flags = word(&data[10..]);
    ensure!(flags & !0x31 == 0, "invalid BIFF marker flags");
    if flags & 1 != 0 {
        marker.set_automatic();
        return Ok(marker);
    }
    let twips = u32::from_le_bytes(data[16..20].try_into()?);
    ensure!(
        (40..=1440).contains(&twips) && twips % 20 == 0,
        "unsupported BIFF marker size"
    );
    let mut format = ChartFormat::new();
    if flags & 0x10 != 0 {
        format.set_no_fill();
    } else {
        format.set_solid_fill(ChartSolidFill::new().set_color(chart_rgb(&data[4..])));
    }
    if flags & 0x20 != 0 {
        format.set_no_line();
    } else {
        format.set_line(ChartLine::new().set_color(chart_rgb(data)));
    }
    marker
        .set_type(shape)
        .set_size(u8::try_from(twips / 20)?)
        .set_format(&mut format);
    Ok(marker)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::biff::FormulaInventory;

    fn art(kind: u16, options: u16, payload: &[u8]) -> Vec<u8> {
        [
            options.to_le_bytes().as_slice(),
            kind.to_le_bytes().as_slice(),
            u32::try_from(payload.len())
                .unwrap()
                .to_le_bytes()
                .as_slice(),
            payload,
        ]
        .concat()
    }

    #[test]
    fn chart_shape_name_reads_office_art_complex_name_property() -> Result<()> {
        let name = "ParityChart1";
        let encoded = name
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .chain([0, 0])
            .collect::<Vec<_>>();
        let mut properties = Vec::new();
        properties.extend_from_slice(&0xc380_u16.to_le_bytes());
        properties.extend_from_slice(&u32::try_from(encoded.len())?.to_le_bytes());
        properties.extend_from_slice(&encoded);
        let fopt = art(0xf00b, 0x0013, &properties);
        let shape = art(0xf004, 0x000f, &fopt);
        let parsed = crate::office_art::parse_records(&shape, 0, 0)?;

        assert_eq!(chart_shape_name(&parsed[0]).as_deref(), Some(name));
        Ok(())
    }

    #[test]
    fn one_chart_with_unusable_data_does_not_discard_a_sibling() -> Result<()> {
        let inventory = [Sheet {
            name: "Data".to_owned(),
            formulas: FormulaInventory {
                all: BTreeSet::from([(0, 0)]),
                ..FormulaInventory::default()
            },
            visibility: 0,
            vba_module_tab: false,
            layout: Layout::default(),
        }];
        let linked_title = |source_order, col| EmbeddedChart {
            source_order,
            anchor: [0, 0, 0, 0, 0, 2, 0, 2, 0],
            title: Some(Title::Linked(Binding {
                sheet: "Data".to_owned(),
                first: (0, col),
                last: (0, col),
            })),
            ..EmbeddedChart::default()
        };
        let mut charts = Charts(vec![
            linked_title(1, 1),
            linked_title(3, 0),
            linked_title(5, 0),
        ]);
        let mut inputs = FormulaInputs::new();
        let mut warnings = Vec::new();
        let skipped = charts.collect_formula_inputs(
            &inventory,
            &inventory[0].layout,
            |_| {
                let mut cells = Range::new((0, 0), (0, 1));
                cells.set_value((0, 0), Data::String("Title".to_owned()));
                cells.set_value((0, 1), Data::Float(42.0));
                Ok(cells)
            },
            &mut inputs,
            |index, error| warnings.push((index, error.to_string())),
        );
        assert_eq!(skipped, BTreeSet::from([1, 5]));
        assert!(warnings[0].1.contains("saved non-empty text"));
        assert!(warnings[1].1.contains("overlapping insertion"));
        assert_eq!(inputs["Data"], BTreeSet::from([(0, 0)]));
        charts.remove_skipped(&skipped);
        assert_eq!(charts.drawing_order(&inventory[0].layout)?, [3]);
        Ok(())
    }
}

fn chart_rgb(data: &[u8]) -> Color {
    Color::RGB(u32::from_be_bytes([0, data[0], data[1], data[2]]))
}

fn read_series_line(data: &[u8]) -> Result<Option<ChartLine>> {
    ensure!(data.len() == 12, "invalid BIFF LineFormat length");
    let flags = word(&data[8..]);
    if flags & 1 != 0 {
        return Ok(None);
    }
    let mut line = ChartLine::new();
    let dash = match word(&data[4..]) {
        0 => ChartLineDashType::Solid,
        1 => ChartLineDashType::Dash,
        2 => ChartLineDashType::RoundDot,
        3 => ChartLineDashType::DashDot,
        4 => ChartLineDashType::LongDashDotDot,
        5 => {
            line.set_hidden(true);
            return Ok(Some(line));
        }
        _ => bail!("unsupported BIFF series line pattern"),
    };
    // BIFF stores named weights. Use point widths close to those categories.
    let width = match word(&data[6..]) as i16 {
        -1 => 0.25,
        0 => 1.0,
        1 => 2.0,
        2 => 3.0,
        _ => bail!("unsupported BIFF series line weight"),
    };
    line.set_dash_type(dash).set_width(width);
    if flags & 8 == 0 {
        line.set_color(chart_rgb(data));
    }
    Ok(Some(line))
}

impl Series {
    fn read_reference(
        &mut self,
        data: &[u8],
        resolve_sheet: &impl Fn(u16) -> Result<String>,
    ) -> Result<()> {
        ensure!(
            data.len() >= 8 && usize::from(word(&data[6..])) == data.len() - 8,
            "invalid BIFF chart data reference"
        );
        let role = data[0];
        ensure!(
            role <= 3 && self.roles.insert(role),
            "invalid or duplicate chart data role"
        );
        let tokens = &data[8..];
        if role != 1 && tokens.is_empty() && matches!(data[1], 0 | 1) {
            return Ok(());
        }
        ensure!(
            role <= 2 && data[1] == 2 && matches!(tokens.len(), 7 | 11),
            "unsupported BIFF chart data reference"
        );
        let sheet = resolve_sheet(word(&tokens[1..]))?;
        if role == 0 {
            ensure!(
                tokens.len() == 7
                    && matches!(tokens[0], 0x3a | 0x5a | 0x7a)
                    && word(&tokens[5..]) < 256,
                "unsupported linked series name"
            );
            let cell = (u32::from(word(&tokens[3..])), word(&tokens[5..]));
            self.name_cell = Some(Binding {
                sheet,
                first: cell,
                last: cell,
            });
        } else {
            ensure!(
                tokens.len() == 11 && matches!(tokens[0], 0x3b | 0x5b | 0x7b),
                "chart series requires an internal range"
            );
            let (r0, r1, c0, c1) = (
                word(&tokens[3..]),
                word(&tokens[5..]),
                word(&tokens[7..]),
                word(&tokens[9..]),
            );
            ensure!(
                r0 <= r1 && c0 <= c1 && c1 < 256 && (r0 == r1 || c0 == c1),
                "unsupported chart range bounds"
            );
            let range = Binding {
                sheet,
                first: (u32::from(r0), c0),
                last: (u32::from(r1), c1),
            };
            if role == 1 {
                self.values = Some(range);
            } else {
                self.categories = Some(range);
            }
        }
        Ok(())
    }
}

fn short_text(data: &[u8]) -> Result<String> {
    let body = data.get(2..).context("truncated chart text id")?;
    ensure!(body.len() >= 2, "truncated chart text");
    let (length, encoding) = (usize::from(body[0]), body[1]);
    ensure!(
        encoding <= 1 && body.len() == 2 + length * (usize::from(encoding) + 1),
        "invalid chart text encoding or length"
    );
    unicode(&body[2..], length, encoding)
}
