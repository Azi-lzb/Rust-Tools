//! Bounded BIFF8 shape and primary value-axis major gridline projection.
use crate::biff_records::{builtin_palette, RecordCursor};
use anyhow::{ensure, Context, Result};
use std::collections::BTreeMap;

#[derive(Debug, Default)]
pub(crate) struct ChartStyle {
    chart: ShapeStyle,
    plot: ShapeStyle,
    series: BTreeMap<u16, SeriesStyles>,
    group_markers: BTreeMap<u16, Marker>,
    grid: [Option<Stroke>; 2],
}

#[derive(Debug, Default)]
struct ShapeStyle {
    fill: Option<Fill>,
    border: Option<Stroke>,
}

#[derive(Debug, Default)]
struct SeriesStyle {
    shape: ShapeStyle,
    invert_negative: bool,
    marker: Option<Marker>,
    smooth: bool,
}

#[derive(Debug, Default)]
struct SeriesStyles {
    series: SeriesStyle,
    points: BTreeMap<u16, SeriesStyle>,
}

#[derive(Debug)]
enum Marker {
    Automatic,
    None,
    Explicit {
        symbol: &'static str,
        size: u32,
        fill: Option<[u8; 3]>,
        outline: Option<[u8; 3]>,
    },
}

impl Marker {
    fn read(raw: &[u8], palette: &Palette) -> Option<Self> {
        if raw.len() != 20 {
            return None;
        }
        let shape = usize::from(word(raw, 8));
        let flags = word(raw, 10);
        if flags & 1 != 0 {
            return Some(Self::Automatic);
        }
        if shape == 0 {
            return Some(Self::None);
        }
        if flags & !0x30 != 0 {
            return None;
        }
        let symbol = *[
            "", "square", "diamond", "triangle", "x", "star", "dot", "dash", "circle", "plus",
        ]
        .get(shape)?;
        let size = u32::from_le_bytes(raw[16..20].try_into().ok()?) / 20;
        if !(2..=72).contains(&size) {
            return None;
        }
        let color = |offset| {
            let index = word(raw, offset);
            palette
                .get(&index)
                .copied()
                .or_else(|| builtin_palette(index))
        };
        Some(Self::Explicit {
            symbol,
            size,
            fill: if flags & 0x10 == 0 {
                Some(color(14)?)
            } else {
                None
            },
            outline: if flags & 0x20 == 0 {
                Some(color(12)?)
            } else {
                None
            },
        })
    }

    fn xml(&self) -> String {
        match self {
            Self::Automatic => "<c:marker/>".to_owned(),
            Self::None => "<c:marker><c:symbol val=\"none\"/></c:marker>".to_owned(),
            Self::Explicit {
                symbol,
                size,
                fill,
                outline,
            } => {
                let color =
                    |rgb: &Option<[u8; 3]>| rgb.map_or_else(|| "<a:noFill/>".to_owned(), solid);
                format!(
                    concat!(
                        "<c:marker><c:symbol val=\"{}\"/><c:size val=\"{}\"/>",
                        "<c:spPr>{}<a:ln>{}</a:ln></c:spPr></c:marker>"
                    ),
                    symbol,
                    size,
                    color(fill),
                    color(outline)
                )
            }
        }
    }
}

#[derive(Debug)]
enum Fill {
    Hidden,
    Solid([u8; 3]),
}

#[derive(Debug)]
enum Stroke {
    Auto,
    Explicit {
        width: u32,
        paint: Paint,
        dash: Option<&'static str>,
    },
}

#[derive(Debug)]
enum Paint {
    ThemeDefault,
    Hidden,
    Solid([u8; 3]),
    Pattern(&'static str),
}

type Palette = BTreeMap<u16, [u8; 3]>;

fn word(raw: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([raw[offset], raw[offset + 1]])
}

fn fill(raw: &[u8], allowed_flags: u16) -> Option<Fill> {
    // Automatic fill and pattern carriers are separate from a stored LongRGB.
    if raw.len() != 16
        || word(raw, 10) & !allowed_flags != 0
        || word(raw, 10) & 1 != 0
        || raw[3] != 0
    {
        return None;
    }
    match word(raw, 8) {
        0 => Some(Fill::Hidden),
        1 => Some(Fill::Solid(raw[..3].try_into().ok()?)),
        _ => None,
    }
}

fn line(raw: &[u8], palette: &Palette) -> Option<Stroke> {
    if raw.len() != 12 || word(raw, 8) & !9 != 0 {
        return None;
    }
    if word(raw, 8) & 1 != 0 {
        return Some(Stroke::Auto);
    }
    let width = match word(raw, 6) as i16 {
        -1 => 3175,
        0 => 12700,
        1 => 25400,
        2 => 38100,
        _ => return None,
    };
    let kind = word(raw, 4);
    let index = word(raw, 10);
    let indexed_color = || match index {
        0x4d..=0x4f => Some(Paint::ThemeDefault),
        0..=63 => palette
            .get(&index)
            .copied()
            .or_else(|| builtin_palette(index))
            .map(Paint::Solid),
        _ => None,
    };
    let (paint, dash) = match kind {
        0..=4 => (
            indexed_color()?,
            [
                None,
                Some("dash"),
                Some("sysDash"),
                Some("dashDot"),
                Some("lgDashDotDot"),
            ][usize::from(kind)],
        ),
        5 if width == 3175 && index == 0x4d => (Paint::Hidden, None),
        6..=8 => (
            Paint::Pattern(["pct75", "pct50", "pct25"][usize::from(kind - 6)]),
            None,
        ),
        _ => return None,
    };
    Some(Stroke::Explicit { width, paint, dash })
}

fn solid([r, g, b]: [u8; 3]) -> String {
    format!("<a:solidFill><a:srgbClr val=\"{r:02X}{g:02X}{b:02X}\"/></a:solidFill>")
}

impl Stroke {
    fn xml(&self) -> String {
        let Self::Explicit { width, paint, dash } = self else {
            return String::new();
        };
        let content = match paint {
            Paint::ThemeDefault => String::new(),
            Paint::Hidden => "<a:noFill/>".to_owned(),
            Paint::Solid(color) => solid(*color),
            Paint::Pattern(pattern) => format!(
                concat!(
                    "<a:pattFill prst=\"{}\"><a:fgClr><a:srgbClr val=\"000000\"/></a:fgClr>",
                    "<a:bgClr><a:srgbClr val=\"FFFFFF\"/></a:bgClr></a:pattFill>"
                ),
                pattern
            ),
        };
        let dash = dash.map_or_else(String::new, |kind| format!("<a:prstDash val=\"{kind}\"/>"));
        if content.is_empty() && dash.is_empty() {
            format!("<a:ln w=\"{width}\"/>")
        } else {
            format!("<a:ln w=\"{width}\">{content}{dash}</a:ln>")
        }
    }
}

#[derive(Clone, Copy, Default)]
enum Group {
    #[default]
    Other,
    Chart,
    ChartFrame,
    PlotFrame,
    Series(u16),
    SeriesStyle(u16),
    PointStyle {
        series: u16,
        point: u16,
    },
    AxisParent(usize),
    ChartFormat(u16),
    ChartGroupStyle(u16),
    ValueAxis(usize),
}

impl ShapeStyle {
    fn read_record(&mut self, id: u16, data: &[u8], palette: &Palette, area_flags: u16) {
        match id {
            0x1007 => self.border = line(data, palette),
            0x100a => self.fill = fill(data, area_flags),
            _ => {}
        }
    }

    fn xml(&self) -> String {
        let mut xml = match self.fill {
            None => String::new(),
            Some(Fill::Hidden) => "<a:noFill/>".to_owned(),
            Some(Fill::Solid(color)) => solid(color),
        };
        if let Some(stroke) = &self.border {
            xml.push_str(&stroke.xml());
        }
        if xml.is_empty() {
            xml
        } else {
            format!("<c:spPr>{xml}</c:spPr>")
        }
    }
}

impl SeriesStyle {
    fn read_record(&mut self, id: u16, data: &[u8], palette: &Palette) {
        self.shape.read_record(id, data, palette, 3);
        match id {
            0x100a if data.len() == 16 => self.invert_negative = word(data, 10) & 2 != 0,
            0x1009 => self.marker = Marker::read(data, palette),
            0x105d if data.len() == 2 => self.smooth = word(data, 0) & 1 != 0,
            _ => {}
        }
    }

    fn inversion_xml(&self) -> String {
        format!(
            "<c:invertIfNegative val=\"{}\"/>",
            u8::from(self.invert_negative)
        )
    }
}

impl ChartStyle {
    pub(crate) fn read(raw: &[u8], palette: &Palette) -> Result<Self> {
        let mut output = Self::default();
        let mut parents = Vec::new();
        let mut previous = 0;
        let mut previous_group = Group::Other;
        let mut grid_line = false;
        let mut series_count = 0;
        for item in RecordCursor::new(raw) {
            let record = item?;
            let parent = parents.last().copied().unwrap_or_default();
            match (parent, record.id) {
                (_, 0x1033) => parents.push(previous_group),
                (_, 0x1034) => {
                    parents.pop().context("chart style End without Begin")?;
                }
                (Group::ChartFrame, id @ (0x1007 | 0x100a)) => {
                    output.chart.read_record(id, record.data, palette, 1);
                }
                (Group::PlotFrame, id @ (0x1007 | 0x100a)) => {
                    output.plot.read_record(id, record.data, palette, 1);
                }
                (Group::SeriesStyle(index), id @ (0x1007 | 0x1009 | 0x100a | 0x105d)) => {
                    output.series.entry(index).or_default().series.read_record(
                        id,
                        record.data,
                        palette,
                    );
                }
                (Group::PointStyle { series, point }, id @ (0x1007 | 0x100a)) => {
                    output
                        .series
                        .entry(series)
                        .or_default()
                        .points
                        .entry(point)
                        .or_default()
                        .read_record(id, record.data, palette);
                }
                (Group::ChartGroupStyle(group), 0x1009) => {
                    if let Some(marker) = Marker::read(record.data, palette) {
                        output.group_markers.insert(group, marker);
                    }
                }
                (Group::ValueAxis(axis), 0x1007) if grid_line => {
                    output.grid[axis] = line(record.data, palette)
                }
                _ => {}
            }
            grid_line = record.id == 0x1021 && record.data == [1, 0];
            previous_group = match (parent, record.id) {
                (_, 0x1002) if parents.is_empty() => Group::Chart,
                (_, 0x1032) if previous == 0x1035 => Group::PlotFrame,
                (Group::Chart, 0x1032) => Group::ChartFrame,
                (Group::Chart, 0x1003) => {
                    let index =
                        u16::try_from(series_count).context("chart series index overflow")?;
                    series_count += 1;
                    Group::Series(index)
                }
                (Group::Series(series), 0x1006) => {
                    ensure!(
                        record.data.len() == 8 && word(record.data, 2) == series,
                        "DataFormat series ID does not match its BIFF series group"
                    );
                    match word(record.data, 0) {
                        0xffff => Group::SeriesStyle(series),
                        point => Group::PointStyle { series, point },
                    }
                }
                (Group::Chart, 0x1041) if record.data.len() == 18 && word(record.data, 0) < 2 => {
                    Group::AxisParent(usize::from(word(record.data, 0)))
                }
                (Group::AxisParent(_), 0x1014) if record.data.len() == 20 => {
                    Group::ChartFormat(word(record.data, 18))
                }
                (Group::ChartFormat(group), 0x1006) if record.data.len() == 8 => {
                    Group::ChartGroupStyle(group)
                }
                (Group::AxisParent(axis), 0x101d) if record.data.starts_with(&[1, 0]) => {
                    Group::ValueAxis(axis)
                }
                _ => Group::Other,
            };
            previous = record.id;
        }
        Ok(output)
    }

    pub(crate) fn write_chart(&self) -> String {
        self.chart.xml()
    }

    pub(crate) fn write_plot(&self) -> String {
        self.plot.xml()
    }

    pub(crate) fn write_series(&self, series: u16) -> String {
        let Some(style) = self.series.get(&series) else {
            return SeriesStyle::default().inversion_xml();
        };
        let mut xml = style.series.shape.xml();
        xml.push_str(&style.series.inversion_xml());
        for (index, point) in &style.points {
            let shape = point.shape.xml();
            if !shape.is_empty() || point.invert_negative {
                xml.push_str(&format!(
                    "<c:dPt><c:idx val=\"{index}\"/>{}{shape}</c:dPt>",
                    point.inversion_xml()
                ));
            }
        }
        xml
    }

    pub(crate) fn write_line_series(&self, series: u16, group: u16) -> (String, bool) {
        let specific = self.series.get(&series).map(|style| &style.series);
        let mut shape = specific.map_or_else(String::new, |style| style.shape.xml());
        let smooth = specific.is_some_and(|style| style.smooth);
        let marker = if let Some(marker) = specific.and_then(|style| style.marker.as_ref()) {
            marker.xml()
        } else {
            match self.group_markers.get(&group) {
                Some(Marker::Automatic) => {
                    let symbols = [
                        "diamond", "square", "triangle", "x", "star", "circle", "plus", "dot",
                        "dash",
                    ];
                    let symbol = symbols[usize::from(series) % symbols.len()];
                    format!("<c:marker><c:symbol val=\"{symbol}\"/><c:size val=\"5\"/></c:marker>")
                }
                Some(marker) => marker.xml(),
                None => Marker::Automatic.xml(),
            }
        };
        shape.push_str(&marker);
        (shape, smooth)
    }

    pub(crate) fn write_major_grid(&self, axis: usize) -> String {
        match &self.grid[axis] {
            None => String::new(),
            Some(Stroke::Auto) => "<c:majorGridlines/>".to_owned(),
            Some(stroke) => format!(
                "<c:majorGridlines><c:spPr>{}</c:spPr></c:majorGridlines>",
                stroke.xml()
            ),
        }
    }
}
