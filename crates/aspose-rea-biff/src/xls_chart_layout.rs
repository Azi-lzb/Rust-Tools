//! Bounded BIFF8 column chart presentation mapping. Record ownership separates
//! plot coordinates from the similarly shaped title and legend coordinates.
use crate::biff_records::RecordCursor;
use anyhow::{Context, Result};

#[derive(Debug, Default)]
pub(crate) struct ChartLayout {
    plot: Option<[u16; 4]>,
    legend: Option<&'static str>,
    pub(crate) axes: [AxisLayout; 2],
}

#[derive(Debug, Default)]
pub(crate) struct AxisLayout {
    category: Option<Category>,
    value: Option<Value>,
    category_ticks: Option<Ticks>,
    value_ticks: Option<Ticks>,
    value_ticks_present: bool,
    category_hidden: bool,
    value_hidden: bool,
}

#[derive(Debug)]
struct Category {
    crossing: u16,
    label_skip: u16,
    mark_skip: u16,
    between: bool,
    maximum: bool,
    reversed: bool,
}

#[derive(Debug)]
struct Value {
    min: Option<f64>,
    max: Option<f64>,
    major: Option<f64>,
    minor: Option<f64>,
    crossing: Option<f64>,
    maximum: bool,
    reversed: bool,
}

#[derive(Debug)]
struct Ticks {
    major: &'static str,
    minor: &'static str,
    labels: &'static str,
}

fn word(raw: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([raw[offset], raw[offset + 1]])
}

fn plot(raw: &[u8]) -> Option<[u16; 4]> {
    if raw.len() != 20 || raw[..4] != [2, 0, 2, 0] {
        return None;
    }
    let result = [4, 8, 12, 16].map(|offset| word(raw, offset));
    let [x, y, w, h] = result;
    (w != 0 && h != 0 && u32::from(x) + u32::from(w) <= 4000 && u32::from(y) + u32::from(h) <= 4000)
        .then_some(result)
}

fn category(raw: &[u8]) -> Option<Category> {
    if raw.len() != 8 || word(raw, 6) & !7 != 0 {
        return None;
    }
    let [crossing, label_skip, mark_skip, flags] = [0, 2, 4, 6].map(|offset| word(raw, offset));
    if ![crossing, label_skip, mark_skip]
        .iter()
        .all(|value| (1..=31999).contains(value))
    {
        return None;
    }
    Some(Category {
        crossing,
        label_skip,
        mark_skip,
        between: flags & 1 != 0,
        maximum: flags & 2 != 0,
        reversed: flags & 4 != 0,
    })
}

fn value(raw: &[u8]) -> Option<Value> {
    if raw.len() != 42 {
        return None;
    }
    let flags = word(raw, 40);
    if flags & !0x01df != 0 {
        // Logarithmic and unknown scale flags need their own field evidence.
        return None;
    }
    let mut numbers = [None; 5];
    for (index, chunk) in raw[..40].chunks_exact(8).enumerate() {
        if flags & (1 << index) == 0 {
            let value = f64::from_le_bytes(chunk.try_into().ok()?);
            if !value.is_finite() || ((index == 2 || index == 3) && value <= 0.0) {
                return None;
            }
            numbers[index] = Some(value);
        }
    }
    let [min, max, major, minor, crossing] = numbers;
    if min.zip(max).is_some_and(|(min, max)| min >= max) {
        return None;
    }
    Some(Value {
        min,
        max,
        major,
        minor,
        crossing,
        maximum: flags & 0x80 != 0,
        reversed: flags & 0x40 != 0,
    })
}

fn ticks(raw: &[u8]) -> Option<Ticks> {
    let [major, minor, labels, ..] = raw else {
        return None;
    };
    let marks = ["none", "in", "out", "cross"];
    Some(Ticks {
        major: marks.get(usize::from(*major))?,
        minor: marks.get(usize::from(*minor))?,
        labels: ["none", "low", "high", "nextTo"].get(usize::from(*labels))?,
    })
}

fn legend(raw: &[u8]) -> Option<&'static str> {
    if raw.len() != 20 || !matches!(word(raw, 18), 0x001e | 0x001f) {
        return None;
    }
    // The specification marks byte 16 unused. These positions follow the
    // fixed net48 replay, including the explicitly observed fallback values.
    match raw[16] {
        0 => Some("b"),
        1 => Some("tr"),
        2 => Some("t"),
        3 | 5 | 6 | 255 => Some("r"),
        4 => Some("l"),
        _ => None,
    }
}

impl ChartLayout {
    pub(crate) fn read(raw: &[u8]) -> Result<Self> {
        let mut output = Self::default();
        let mut groups = Vec::new();
        let mut previous = (0, None);
        let mut axis_line = false;
        for item in RecordCursor::new(raw) {
            let record = item?;
            let axis_slot = groups
                .iter()
                .rev()
                .find_map(|&(kind, index)| (kind == 0x1041).then_some(index).flatten());
            let parent = groups.last().copied();
            match (parent, record.id) {
                (_, 0x1033) => groups.push(previous),
                (_, 0x1034) => {
                    groups.pop().context("chart layout End without Begin")?;
                }
                (Some((0x1041, Some(0))), 0x104f) if output.plot.is_none() => {
                    output.plot = plot(record.data)
                }
                (Some((0x1014, _)), 0x1015) => output.legend = legend(record.data),
                (Some((0x101d, Some(axis))), id) => {
                    if let Some(slot) = axis_slot.filter(|slot| *slot < 2) {
                        let layout = &mut output.axes[usize::from(slot)];
                        match (axis, id) {
                            (0, 0x1020) => layout.category = category(record.data),
                            (1, 0x101f) => layout.value = value(record.data),
                            (0, 0x101e) => layout.category_ticks = ticks(record.data),
                            (1, 0x101e) => {
                                layout.value_ticks_present = true;
                                layout.value_ticks = ticks(record.data);
                            }
                            (0, 0x1007) if axis_line => {
                                layout.category_hidden = hidden_line(record.data)
                            }
                            (1, 0x1007) if axis_line => {
                                layout.value_hidden = hidden_line(record.data)
                            }
                            _ => {}
                        }
                    }
                }
                _ => {}
            }
            previous = (
                record.id,
                (matches!(record.id, 0x101d | 0x1041) && record.data.len() >= 2)
                    .then(|| word(record.data, 0)),
            );
            axis_line = record.id == 0x1021 && record.data == [0, 0];
        }
        Ok(output)
    }

    pub(crate) fn write_plot(&self) -> String {
        let Some([x, y, width, height]) = self.plot else {
            return String::new();
        };
        format!(
            concat!(
                "<c:layout><c:manualLayout><c:xMode val=\"edge\"/><c:yMode val=\"edge\"/>",
                "<c:x val=\"{}\"/><c:y val=\"{}\"/><c:w val=\"{}\"/><c:h val=\"{}\"/>",
                "</c:manualLayout></c:layout>"
            ),
            f64::from(x) / 4000.0,
            f64::from(y) / 4000.0,
            f64::from(width) / 4000.0,
            f64::from(height) / 4000.0
        )
    }

    pub(crate) fn write_legend(&self) -> String {
        self.legend.map_or_else(String::new, |position|
            format!("<c:legend><c:legendPos val=\"{position}\"/><c:layout/><c:overlay val=\"0\"/></c:legend>"))
    }
}

fn hidden_line(raw: &[u8]) -> bool {
    raw.len() == 12 && word(raw, 4) == 5 && word(raw, 8) & 1 == 0
}

impl AxisLayout {
    pub(crate) fn hidden(&self) -> bool {
        self.category_hidden || self.value_hidden
    }

    pub(crate) fn qualified(&self) -> bool {
        self.category.is_some()
            && self.value.is_some()
            && self.category_ticks.is_some()
            && (!self.value_ticks_present || self.value_ticks.is_some())
    }

    pub(crate) fn write_axes(
        &self,
        pair: usize,
        major_grid: &str,
        titles: [&str; 2],
        full: bool,
    ) -> String {
        let [category_title, value_title] = titles;
        let category_id = 2 * pair + 1;
        let value_id = category_id + 1;
        let (Some(category), Some(value), Some(category_ticks), false) = (
            &self.category,
            &self.value,
            &self.category_ticks,
            self.value_ticks_present && !full,
        ) else {
            return format!(
                concat!(
                    "<c:catAx><c:axId val=\"1\"/><c:scaling/><c:axPos val=\"b\"/>{}<c:crossAx val=\"2\"/></c:catAx>",
                    "<c:valAx><c:axId val=\"2\"/><c:scaling/><c:axPos val=\"l\"/>{}<c:crossAx val=\"1\"/></c:valAx>"
                ),
                category_title, value_title
            );
        };
        let default_value_ticks = Ticks {
            major: "cross",
            minor: "none",
            labels: "nextTo",
        };
        let value_ticks = self.value_ticks.as_ref().unwrap_or(&default_value_ticks);
        let node = |name: &str, value: &str| format!("<c:{name} val=\"{value}\"/>");
        let delete = |hidden| {
            if full {
                node("delete", if hidden { "1" } else { "0" })
            } else {
                String::new()
            }
        };
        let format_code = |hidden: bool| {
            if full && !hidden {
                "<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/>"
            } else {
                ""
            }
        };
        let category_defaults = if full {
            concat!("<c:auto val=\"1\"/>", "<c:lblOffset val=\"100\"/>")
        } else {
            ""
        };
        let multilevel_default = if full {
            "<c:noMultiLvlLbl val=\"0\"/>"
        } else {
            ""
        };
        let number = |name: &str, value: Option<f64>| {
            value.map_or_else(String::new, |v| node(name, &v.to_string()))
        };
        let orientation =
            |reversed| node("orientation", if reversed { "maxMin" } else { "minMax" });
        let ticks = |t: &Ticks| {
            node("majorTickMark", t.major)
                + &node("minorTickMark", t.minor)
                + &node("tickLblPos", t.labels)
        };
        let skip = |name, interval: u16| {
            if interval == 1 {
                String::new()
            } else {
                node(name, &interval.to_string())
            }
        };
        let category_crossing = if value.maximum {
            node("crosses", "max")
        } else if value.crossing.is_some() {
            number("crossesAt", value.crossing)
        } else {
            node("crosses", "autoZero")
        };
        let value_crossing = if category.maximum {
            node("crosses", "max")
        } else {
            node("crossesAt", &category.crossing.to_string())
        };
        let mut xml = format!(
            concat!(
                "<c:catAx><c:axId val=\"{}\"/><c:scaling>{}</c:scaling>{}{}{}{}{}",
                "<c:crossAx val=\"{}\"/>{}{}{}{}{}</c:catAx>"
            ),
            category_id,
            orientation(category.reversed),
            delete(self.category_hidden),
            node("axPos", if value.reversed { "t" } else { "b" }),
            category_title,
            format_code(self.category_hidden),
            ticks(category_ticks),
            value_id,
            category_crossing,
            category_defaults,
            skip("tickLblSkip", category.label_skip),
            skip("tickMarkSkip", category.mark_skip),
            multilevel_default
        );
        xml.push_str(&format!(
            concat!(
                "<c:valAx><c:axId val=\"{}\"/><c:scaling>{}{}{}</c:scaling>{}{}{}{}{}{}",
                "<c:crossAx val=\"{}\"/>{}{}{}{}</c:valAx>"
            ),
            value_id,
            orientation(value.reversed),
            number("max", value.max),
            number("min", value.min),
            delete(self.value_hidden),
            node("axPos", if category.reversed { "r" } else { "l" }),
            major_grid,
            value_title,
            format_code(self.value_hidden),
            ticks(value_ticks),
            category_id,
            value_crossing,
            node(
                "crossBetween",
                if category.between {
                    "between"
                } else {
                    "midCat"
                }
            ),
            number("majorUnit", value.major),
            number("minorUnit", value.minor)
        ));
        xml
    }
}
