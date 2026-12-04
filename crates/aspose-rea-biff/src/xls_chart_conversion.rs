//! Writes the qualified source geometry and series projection. Chart formatting
//! remains open beyond the measured axis, legend and plot projections.
use crate::xls_3d_formula::needs_quote;
use crate::xls_chart_source::{
    BlankPlotMode, ChartAxisTitle, ChartColumn, ChartGroupKind, ChartPoint, ChartRows, ChartTitle,
    ChartTitleFont, ColumnSeries, EmbeddedColumnChart, Inventory, PointCache, SeriesData,
    SeriesName, SeriesRange,
};
use crate::xls_drawing_grid::SparseChartGrid;
use crate::xls_number_text::g15;
use crate::xls_picture_conversion::{
    add_relationship, append_part, content_type, WorksheetDrawing,
};
use crate::{
    escape_attr, escape_text, escape_xstring, part_text, relationships_part_path, sheet_order,
    upsert_root_child, XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{Context, Result};
use std::collections::{BTreeMap, BTreeSet};

const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CHART_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const EMU: i64 = 9525;

struct Geometry {
    points: [[i64; 4]; 2],
    transform: [i64; 4],
    edit_as: &'static str,
}

struct VerticalGeometry {
    // Row index and offset in 1/256-pixel units.
    markers: [[i64; 2]; 2],
    origin: i64,
    extent: i64,
}

struct SparseProjection {
    source_marker: [i64; 2],
    biased: i64,
    truncated: i64,
}

fn project_sparse_row(
    grid: &SparseChartGrid,
    [index, fraction]: [i32; 2],
) -> Option<SparseProjection> {
    let fraction = i64::from(fraction);
    let default_local = i64::from(grid.default.transform_local_pixels.value()?);
    let default_bias = i64::from(grid.default.visible_pixels.value()?);
    let mut result = SparseProjection {
        source_marker: [i64::from(index), default_local * fraction],
        biased: i64::from(index) * default_bias * 256 + default_local * fraction,
        truncated: (i64::from(index) * 256 + fraction) * default_local,
    };
    for row in grid
        .overrides
        .iter()
        .take_while(|row| i32::from(row.index) <= index)
    {
        let local = i64::from(row.metrics.transform_local_pixels.value()?);
        if i32::from(row.index) == index {
            result.source_marker[1] =
                i64::from(row.metrics.anchor_local_pixels.value()?) * fraction;
            result.biased += (local - default_local) * fraction;
            result.truncated += (local - default_local) * fraction;
        } else {
            result.biased += (i64::from(row.metrics.visible_pixels.value()?) - default_bias) * 256;
            result.truncated += (local - default_local) * 256;
        }
    }
    Some(result)
}

fn invert_sparse_row(
    grid: &SparseChartGrid,
    offset: i64,
    interior_start_row: Option<i64>,
) -> Option<([i64; 2], i64)> {
    if offset == 0 {
        return Some(([0, 0], 0));
    }
    let marker = |index, within, pitch| {
        let headroom = pitch - within;
        if headroom == 0 || headroom < 256 && interior_start_row != Some(index) {
            ([index + 1, 0], offset + headroom)
        } else {
            ([index, within], offset)
        }
    };
    let default_pitch = i64::from(grid.default.visible_pixels.value()?) * 256;
    let default_marker = |first, remaining| {
        // Bias an exact run boundary towards the preceding row. The marker
        // rule advances it once, even if the following override is hidden.
        let steps = (remaining - 1) / default_pitch;
        marker(
            first + steps,
            remaining - steps * default_pitch,
            default_pitch,
        )
    };

    let mut remaining = offset;
    let mut next_row = 0;
    for row in &grid.overrides {
        let index = i64::from(row.index);
        let implicit = (index - next_row) * default_pitch;
        if remaining <= implicit {
            return Some(default_marker(next_row, remaining));
        }
        remaining -= implicit;
        let pitch = i64::from(row.metrics.visible_pixels.value()?) * 256;
        if remaining <= pitch {
            return Some(marker(index, remaining, pitch));
        }
        remaining -= pitch;
        next_row = index + 1;
    }
    if default_pitch != 0 {
        return Some(default_marker(next_row, remaining));
    }

    // Zero-height tail: keep the subpixel remainder on the last stored
    // row marker, while capping the transform coordinate at the grid end.
    Some((
        [i64::from(grid.last_stored_row), remaining],
        offset - remaining,
    ))
}

fn sparse_row_geometry(
    grid: &SparseChartGrid,
    flags: i32,
    top: [i32; 2],
    bottom: [i32; 2],
) -> Option<VerticalGeometry> {
    let top = project_sparse_row(grid, top)?;
    let bottom = project_sparse_row(grid, bottom)?;
    if flags == 0 {
        return Some(VerticalGeometry {
            markers: [top.source_marker, bottom.source_marker],
            origin: top.biased,
            extent: (bottom.biased - top.biased).max(0),
        });
    }
    let (from, origin) = if flags == 2 {
        (top.source_marker, top.biased)
    } else {
        invert_sparse_row(grid, top.truncated, None)?
    };
    let projected_extent = (bottom.truncated - top.truncated).max(0);
    let (to, end) = if projected_extent == 0 {
        (from, origin)
    } else {
        let interior_start_row = (from[1] != 0).then_some(from[0]);
        invert_sparse_row(grid, origin + projected_extent, interior_start_row)?
    };
    Some(VerticalGeometry {
        markers: [from, to],
        origin,
        extent: end - origin,
    })
}

// Convert an absolute 1/1024-pixel coordinate to an OOXML column marker.
// At a boundary the reference uses the immediately following column, even
// if that column has zero visible width.
fn invert_chart_column(grid: &[Option<ChartColumn>; 256], offset: i64) -> Option<[i64; 2]> {
    if offset == 0 {
        return Some([0, 0]);
    }
    for (index, column) in grid.iter().enumerate() {
        let column = column.as_ref()?;
        let origin = i64::from(column.origin) * 1024;
        let end = origin + i64::from(column.visible_width) * 1024;
        if offset <= end {
            return if offset == end {
                Some([i64::try_from(index).ok()? + 1, 0])
            } else {
                Some([
                    i64::try_from(index).ok()?,
                    ((offset - origin) * EMU + 512) / 1024,
                ])
            };
        }
    }
    None
}

fn geometry(chart: &EmbeddedColumnChart) -> Option<Geometry> {
    let [flags, left, dx_l, top, dy_t, right, dx_r, bottom, dy_b] = chart.anchor;
    // The fixed reference maps out-of-range fractions to the cell end in
    // qualified grids; moving modes also require marker re-anchoring.
    let project = |fraction, limit| {
        if fraction < 0 || fraction >= limit {
            limit
        } else {
            fraction
        }
    };
    let [from, to] = chart.columns?;
    let rows = chart.rows.as_ref()?;
    let moving_qualified = matches!(flags, 2 | 3)
        && chart
            .column_grid
            .as_ref()
            .is_some_and(|grid| grid.iter().all(Option::is_some))
        && matches!(rows, ChartRows::Uniform(metrics)
            if metrics.visible_pixels.value().is_some_and(|height| height > 0
                && metrics.anchor_local_pixels.value() == Some(height)
                && metrics.transform_local_pixels.value() == Some(height)));
    let (dx_l, dy_t, dx_r, dy_b) = if flags == 0 || moving_qualified {
        (
            project(dx_l, 1024),
            project(dy_t, 256),
            project(dx_r, 1024),
            project(dy_b, 256),
        )
    } else {
        (dx_l, dy_t, dx_r, dy_b)
    };
    if !(0..=255).contains(&left)
        || !(0..=255).contains(&right)
        || !(0..=1024).contains(&dx_l)
        || (!moving_qualified && flags != 0 && dx_l == 1024)
        || !(0..=1024).contains(&dx_r)
        || (!moving_qualified && flags != 0 && dx_r == 1024)
        || !(0..=256).contains(&dy_t)
        || (!moving_qualified && flags != 0 && dy_t == 256)
        || !(0..=256).contains(&dy_b)
        || (!moving_qualified && flags != 0 && dy_b == 256)
        || !(0..=65535).contains(&top)
        || !(0..=65535).contains(&bottom)
    {
        return None;
    }
    let edit_as = match flags {
        0 => "",
        2 => " editAs=\"oneCell\"",
        3 => " editAs=\"absolute\"",
        _ => return None,
    };
    let vertical = match rows {
        ChartRows::Sparse(rows) => sparse_row_geometry(rows, flags, [top, dy_t], [bottom, dy_b])?,
        ChartRows::Uniform(metrics) if moving_qualified => {
            let grid = SparseChartGrid {
                overrides: Vec::new(),
                default: metrics.clone(),
                default_retains_linked_count: false,
                last_stored_row: u16::MAX,
            };
            sparse_row_geometry(&grid, flags, [top, dy_t], [bottom, dy_b])?
        }
        ChartRows::Uniform(metrics) => {
            let prefix_pitch = i64::from(metrics.visible_pixels.value()?);
            let marker_pitch = i64::from(metrics.anchor_local_pixels.value()?);
            let transform_pitch = i64::from(metrics.transform_local_pixels.value()?);
            let position = |index, fraction| {
                i64::from(index) * prefix_pitch * 256 + i64::from(fraction) * transform_pitch
            };
            let origin = position(top, dy_t);
            let end = position(bottom, dy_b);
            VerticalGeometry {
                markers: [
                    [i64::from(top), i64::from(dy_t) * marker_pitch],
                    [i64::from(bottom), i64::from(dy_b) * marker_pitch],
                ],
                origin,
                extent: (end - origin).max(0),
            }
        }
    };
    let marker = |col, dx, marker_width, [row, offset]: [i64; 2]| {
        [
            i64::from(col),
            (i64::from(dx) * i64::from(marker_width) * EMU + 512) / 1024,
            row,
            (offset * EMU + 128) / 256,
        ]
    };
    let grid_x = |column: ChartColumn, dx| {
        i64::from(column.origin) * 1024 + i64::from(dx) * i64::from(column.visible_width)
    };
    let left_x = grid_x(from, dx_l);
    let dx = grid_x(to, dx_r) - left_x;
    // Round extents independently of the origin. A reversed axis keeps its
    // anchor markers and has a zero transform extent.
    let width = (dx.max(0) + 512) / 1024;
    let height = (vertical.extent + 128) / 256;
    // Move-and-size preserves both hidden marker widths. Move-only preserves
    // the initial marker width, while absolute placement uses visible widths.
    let from_width = if flags == 3 {
        from.visible_width
    } else {
        from.retained_marker_width
    };
    let to_width = if flags == 0 {
        to.retained_marker_width
    } else {
        to.visible_width
    };
    let points = if moving_qualified {
        let grid = chart.column_grid.as_ref()?;
        let start = if flags == 2 {
            let original = marker(left, dx_l, from_width, vertical.markers[0]);
            [original[0], original[1]]
        } else {
            invert_chart_column(grid, left_x)?
        };
        let end = invert_chart_column(grid, left_x + dx.max(0))?;
        [
            [
                start[0],
                start[1],
                vertical.markers[0][0],
                (vertical.markers[0][1] * EMU + 128) / 256,
            ],
            [
                end[0],
                end[1],
                vertical.markers[1][0],
                (vertical.markers[1][1] * EMU + 128) / 256,
            ],
        ]
    } else {
        [
            marker(left, dx_l, from_width, vertical.markers[0]),
            marker(right, dx_r, to_width, vertical.markers[1]),
        ]
    };
    Some(Geometry {
        points,
        transform: [
            ((left_x + 512) / 1024) * EMU,
            ((vertical.origin + 128) / 256) * EMU,
            width * EMU,
            height * EMU,
        ],
        edit_as,
    })
}

fn marker(side: &str, [col, x, row, y]: [i64; 4]) -> String {
    format!("<xdr:{side}><xdr:col>{col}</xdr:col><xdr:colOff>{x}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{y}</xdr:rowOff></xdr:{side}>")
}

fn frame(id: u16, name: &str, relation: usize, g: Geometry, shared_drawing: bool) -> String {
    let [x, y, cx, cy] = g.transform;
    let name = escape_attr(&escape_xstring(name));
    let from = marker("from", g.points[0]);
    let to = marker("to", g.points[1]);
    let chart_namespace = if shared_drawing {
        format!(" xmlns:c=\"{CHART}\"")
    } else {
        String::new()
    };
    format!(concat!(
        "<xdr:twoCellAnchor{}>", "{}{}", "<xdr:graphicFrame>",
        "<xdr:nvGraphicFramePr><xdr:cNvPr id=\"{}\" name=\"{}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>",
        "<xdr:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></xdr:xfrm>",
        "<a:graphic><a:graphicData uri=\"{}\"><c:chart{} r:id=\"rId{}\"/></a:graphicData></a:graphic>",
        "</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"
    ), g.edit_as, from, to, id, name, x, y, cx, cy, CHART, chart_namespace, relation)
}

fn formula(range: &SeriesRange, single: bool) -> String {
    use rust_xlsxwriter::utility::column_number_to_name;
    let scope = if needs_quote(&range.sheet) {
        format!("'{}'", range.sheet.replace('\'', "''"))
    } else {
        range.sheet.clone()
    };
    let mut reference = format!(
        "{scope}!${}${}",
        column_number_to_name(range.first_col),
        u32::from(range.first_row) + 1
    );
    if !single {
        reference.push_str(&format!(
            ":${}${}",
            column_number_to_name(range.last_col),
            u32::from(range.last_row) + 1
        ));
    }
    escape_text(&reference)
}

fn has_text_points(points: &PointCache) -> bool {
    points
        .values()
        .any(|point| matches!(point, ChartPoint::Text(_) | ChartPoint::Blank))
}

fn point_text(point: Option<&ChartPoint>) -> Result<Option<String>> {
    match point {
        None => Ok(Some("0".to_owned())),
        Some(ChartPoint::Blank) => Ok(None),
        Some(ChartPoint::Number(value)) => Ok(Some(g15(*value)?)),
        Some(ChartPoint::Text(value)) => {
            Ok((!value.is_empty()).then(|| escape_text(&escape_xstring(value))))
        }
        Some(ChartPoint::BoolErr { value, .. }) => {
            // The fixed reference interprets cached BoolErr by its value byte.
            let error = match value {
                0x00 => "#NULL!",
                0x07 => "#DIV/0!",
                0x0f => "#VALUE!",
                0x17 => "#REF!",
                0x1d => "#NAME?",
                0x24 => "#NUM!",
                0x01 | 0x2a | 0x2b => "#N/A",
                _ => anyhow::bail!("unqualified BIFF chart cached error {value:#04x}"),
            };
            Ok(Some(error.to_owned()))
        }
    }
}

fn data_xml(
    role: &str,
    data: &SeriesData,
    text_if_empty: bool,
    count_empty_linked_cache: bool,
) -> Result<String> {
    let points = data.points();
    let extent = points
        .last_key_value()
        .map(|(index, _)| u32::from(*index) + 1);
    let kind = if role == "cat" && (has_text_points(points) || points.is_empty() && text_if_empty) {
        "str"
    } else {
        "num"
    };
    let mut entries = String::new();
    if let Some(count) = extent {
        for index in 0..count {
            if let Some(value) = point_text(points.get(&(index as u16)))? {
                entries.push_str(&format!("<c:pt idx=\"{index}\"><c:v>{value}</c:v></c:pt>"));
            }
        }
    }
    Ok(match (data, extent) {
        (SeriesData::Literal(_), None) => String::new(),
        (SeriesData::Literal(_), Some(count)) => format!(
            "<c:{role}><c:{kind}Lit><c:ptCount val=\"{count}\"/>{entries}</c:{kind}Lit></c:{role}>"
        ),
        (SeriesData::Reference { range, .. }, count) => {
            let reference = formula(range, false);
            let count = count.or_else(|| {
                count_empty_linked_cache.then(|| u32::from(range.last_row - range.first_row) + 1)
            });
            let point_count =
                count.map_or_else(String::new, |count| format!("<c:ptCount val=\"{count}\"/>"));
            format!("<c:{role}><c:{kind}Ref><c:f>{reference}</c:f><c:{kind}Cache>{point_count}{entries}</c:{kind}Cache></c:{kind}Ref></c:{role}>")
        }
    })
}

fn write_series(
    chart: &EmbeddedColumnChart,
    index: usize,
    series: &ColumnSeries,
    kind: ChartGroupKind,
) -> Result<String> {
    let name = match &series.name {
        SeriesName::None => String::new(),
        SeriesName::Literal(text) => format!(
            "<c:tx><c:v>{}</c:v></c:tx>",
            escape_text(&escape_xstring(text))
        ),
        SeriesName::Linked { cell, cached } => format!(
            concat!(
                "<c:tx><c:strRef><c:f>{}</c:f><c:strCache><c:ptCount val=\"1\"/>",
                "<c:pt idx=\"0\"><c:v>{}</c:v></c:pt></c:strCache></c:strRef></c:tx>"
            ),
            formula(cell, true),
            escape_text(&escape_xstring(cached))
        ),
    };
    let (style, smooth) = match kind {
        ChartGroupKind::Line { .. } => {
            let (style, smooth) = chart
                .style
                .write_line_series(index as u16, series.group as u16);
            (style, format!("<c:smooth val=\"{}\"/>", u8::from(smooth)))
        }
        ChartGroupKind::Column { .. } => (chart.style.write_series(index as u16), String::new()),
        ChartGroupKind::Pie { .. } => ("<c:explosion val=\"0\"/>".to_owned(), String::new()),
    };
    let categories = series
        .categories
        .as_ref()
        .map(|data| {
            data_xml(
                "cat",
                data,
                series.string_categories,
                chart.count_empty_linked_cache(data),
            )
        })
        .transpose()?
        .unwrap_or_default();
    let values = data_xml(
        "val",
        &series.values,
        false,
        chart.count_empty_linked_cache(&series.values),
    )?;
    Ok(format!("<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>{name}{style}{categories}{values}{smooth}</c:ser>"))
}

fn full_axes(chart: &EmbeddedColumnChart) -> bool {
    chart.groups.len() > 1
        || chart.layout.axes[0].hidden()
        || chart
            .groups
            .iter()
            .any(|group| matches!(group.kind, ChartGroupKind::Line { .. }))
        || chart.series.iter().any(|series| {
            [&series.values]
                .into_iter()
                .chain(series.categories.iter())
                .any(|data| data.range().is_none() || !data.points().is_empty())
        })
}

fn chart_title_font_xml(style: &ChartTitleFont, literal: bool) -> String {
    let font = &style.font;
    let size = (font.height_pt * 100.0).round() as u32;
    let bold = u8::from(font.bold);
    let italic = u8::from(font.italic);
    let underline = if font.underline == 2 { "dbl" } else { "none" };
    let face = escape_attr(&escape_xstring(&font.name));
    let color = style
        .color
        .map(|[red, green, blue]| {
            format!(
                "<a:solidFill><a:srgbClr val=\"{red:02X}{green:02X}{blue:02X}\"/></a:solidFill>"
            )
        })
        .unwrap_or_default();
    let complex = if literal && font.color_index == 0x7fff && style.color.is_none() {
        format!("<a:cs typeface=\"{face}\"/>")
    } else {
        String::new()
    };
    format!(concat!(
        "<a:pPr><a:defRPr lang=\"en-US\" sz=\"{size}\" b=\"{bold}\" i=\"{italic}\" u=\"{underline}\" baseline=\"0\">",
        "{color}<a:latin typeface=\"{face}\"/><a:ea typeface=\"{face}\"/>{complex}</a:defRPr></a:pPr>"
    ), size=size, bold=bold, italic=italic, underline=underline, color=color, face=face, complex=complex)
}

fn chart_title_xml(title: &ChartTitle, font: Option<&ChartTitleFont>) -> String {
    let style = font
        .map(|style| chart_title_font_xml(style, matches!(title, ChartTitle::Literal(_))))
        .unwrap_or_default();
    match title {
        ChartTitle::Unspecified | ChartTitle::Unresolved => String::new(),
        ChartTitle::Deleted => r#"<c:autoTitleDeleted val="1"/>"#.to_owned(),
        ChartTitle::Empty => r#"<c:autoTitleDeleted val="0"/>"#.to_owned(),
        ChartTitle::Automatic => concat!(
            "<c:title><c:layout/><c:overlay val=\"0\"/>",
            "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:title>",
            "<c:autoTitleDeleted val=\"0\"/>"
        )
        .to_owned(),
        ChartTitle::Literal(text) => {
            let text = escape_text(&escape_xstring(text));
            format!(
                concat!(
                    "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>{}<a:r><a:t>{}</a:t>",
                    "</a:r></a:p></c:rich></c:tx></c:title><c:autoTitleDeleted val=\"0\"/>"
                ),
                style, text
            )
        }
        ChartTitle::Linked(cell) => {
            let reference = formula(cell, true);
            let properties = if style.is_empty() {
                String::new()
            } else {
                format!("<c:txPr><a:bodyPr/><a:lstStyle/><a:p>{style}</a:p></c:txPr>")
            };
            format!(
                concat!(
                    "<c:title><c:tx><c:strRef><c:f>{}</c:f></c:strRef></c:tx>{}</c:title>",
                    "<c:autoTitleDeleted val=\"0\"/>"
                ),
                reference, properties
            )
        }
    }
}

fn axis_title_xml(title: Option<&ChartAxisTitle>) -> String {
    let Some(title) = title else {
        return String::new();
    };
    let rotation = title.rotation;
    let vertical = if title.stacked { "wordArtVert" } else { "horz" };
    let font = title
        .font
        .as_ref()
        .map(|font| chart_title_font_xml(font, true))
        .unwrap_or_default();
    let text = escape_text(&escape_xstring(&title.text));
    format!(
        concat!(
            "<c:title><c:tx><c:rich>",
            "<a:bodyPr vert=\"{}\" rot=\"{}\" anchorCtr=\"0\" wrap=\"square\"/><a:lstStyle/>",
            "<a:p>{}<a:r><a:rPr lang=\"en-US\"/><a:t>{}</a:t></a:r></a:p></c:rich></c:tx>",
            "<c:layout/><c:overlay val=\"0\"/>",
            "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:title>"
        ),
        vertical, rotation, font, text
    )
}

fn chart_part(chart: &EmbeddedColumnChart) -> Result<String> {
    let full = full_axes(chart);
    let mut groups = String::new();
    let mut axes = String::new();
    let mut axis_slots = [None; 2];
    let mut next_pair = 0;
    for (index, group) in chart.groups.iter().enumerate() {
        let series = chart
            .series
            .iter()
            .enumerate()
            .filter(|(_, item)| item.group == index);
        if let ChartGroupKind::Pie { angle, hole_size } = group.kind {
            let tag = if hole_size.is_some() {
                "doughnutChart"
            } else {
                "pieChart"
            };
            let varied = u8::from(group.varied);
            groups.push_str(&format!("<c:{tag}><c:varyColors val=\"{varied}\"/>"));
            for (index, series) in series {
                groups.push_str(&write_series(chart, index, series, group.kind)?);
            }
            if angle != 0 {
                groups.push_str(&format!("<c:firstSliceAng val=\"{angle}\"/>"));
            }
            if let Some(hole_size) = hole_size {
                groups.push_str(&format!("<c:holeSize val=\"{hole_size}\"/>"));
            }
            groups.push_str(&format!("</c:{tag}>"));
            continue;
        }
        let (tag, grouping, columns) = match group.kind {
            ChartGroupKind::Column { gap_width, overlap } => {
                ("barChart", "clustered", Some((gap_width, overlap)))
            }
            ChartGroupKind::Line { grouping } => ("lineChart", grouping, None),
            ChartGroupKind::Pie { .. } => unreachable!("pie charts are written without axes"),
        };
        groups.push_str(&format!("<c:{tag}>"));
        if columns.is_some() {
            groups.push_str("<c:barDir val=\"col\"/>");
        }
        groups.push_str(&format!("<c:grouping val=\"{grouping}\"/>"));
        if full || group.varied {
            let varied = u8::from(group.varied && series.clone().count() == 1);
            groups.push_str(&format!("<c:varyColors val=\"{varied}\"/>"));
        }
        for (index, series) in series {
            groups.push_str(&write_series(chart, index, series, group.kind)?);
        }
        if let Some((gap_width, overlap)) = columns {
            if gap_width != 150 {
                groups.push_str(&format!("<c:gapWidth val=\"{gap_width}\"/>"));
            }
            if overlap != 0 {
                groups.push_str(&format!("<c:overlap val=\"{overlap}\"/>"));
            }
        } else {
            groups.push_str("<c:marker val=\"1\"/>");
        }
        let pair = *axis_slots[group.axis].get_or_insert_with(|| {
            let pair = next_pair;
            next_pair += 1;
            pair
        });
        let category_id = 2 * pair + 1;
        let value_id = category_id + 1;
        groups.push_str(&format!(
            "<c:axId val=\"{category_id}\"/><c:axId val=\"{value_id}\"/></c:{tag}>"
        ));
    }
    for (axis, pair) in axis_slots.into_iter().enumerate() {
        if let Some(pair) = pair {
            let titles = if axis == 0 {
                std::array::from_fn(|slot| axis_title_xml(chart.axis_titles[slot].as_ref()))
            } else {
                [String::new(), String::new()]
            };
            axes.push_str(&chart.layout.axes[axis].write_axes(
                pair,
                &chart.style.write_major_grid(axis),
                [&titles[0], &titles[1]],
                full,
            ));
        }
    }
    let title = chart_title_xml(&chart.title, chart.title_font.as_ref());
    let plot = chart.layout.write_plot();
    let plot_style = chart.style.write_plot();
    let chart_style = chart.style.write_chart();
    let legend = chart.layout.write_legend();
    let mut display_xml = String::new();
    if let Some(display) = chart.plot_display {
        let visible = u8::from(display.visible_only);
        display_xml.push_str(&format!("<c:plotVisOnly val=\"{visible}\"/>"));
        if let Some(blanks) = display.blanks {
            let value = match blanks {
                BlankPlotMode::Gap => "gap",
                BlankPlotMode::Zero => "zero",
                BlankPlotMode::Span => "span",
            };
            display_xml.push_str(&format!("<c:dispBlanksAs val=\"{value}\"/>"));
        }
    }
    Ok(format!(
        concat!(
            "<c:chartSpace xmlns:c=\"{}\" xmlns:a=\"{}\"><c:chart>",
            "{}",
            "<c:plotArea>{}{}{}{}</c:plotArea>{}{}</c:chart>{}</c:chartSpace>"
        ),
        CHART, DRAWING, title, plot, groups, axes, plot_style, legend, display_xml, chart_style
    ))
}

fn available_part(editor: &XlsxEditor, stem: &str) -> Result<(usize, String)> {
    (1..)
        .find_map(|number| {
            let part = format!("{stem}{number}.xml");
            let links = relationships_part_path(&part);
            (!editor
                .parts
                .iter()
                .any(|member| member.name == part || member.name == links))
            .then_some((number, part))
        })
        .context("chart drawing or chart part identity exhausted")
}

fn merge_drawing(
    editor: &mut XlsxEditor,
    drawing: &WorksheetDrawing,
    frames: Vec<(usize, String)>,
    relationships: &str,
) -> Result<()> {
    let xml = part_text(&editor.parts, &drawing.part)?;
    let merged = drawing.merge_anchors(&xml, &frames)?;
    roxmltree::Document::parse(&merged).context("validate combined picture and chart drawing")?;
    roxmltree::Document::parse(relationships).context("validate combined drawing relationships")?;
    editor.set_part_text(&drawing.part, &merged)?;
    let relations = relationships_part_path(&drawing.part);
    if drawing.relationship_count == 0 {
        append_part(editor, &relations, relationships.as_bytes().to_vec())?;
    } else {
        editor.set_part_text(&relations, relationships)?;
    }
    Ok(())
}

pub(crate) fn write(
    editor: &mut XlsxEditor,
    inventory: &Inventory,
    drawings: &BTreeMap<String, WorksheetDrawing>,
) -> Result<usize> {
    for gap in &inventory.gaps {
        eprintln!(
            "chart-open sheet={:?} source_bof={} reason={:?}",
            gap.sheet, gap.source_offset, gap.reason
        );
    }
    let mut written = 0;
    for sheet in editor.sheets().to_vec() {
        let mut frames = Vec::new();
        let sheet_xml = part_text(&editor.parts, &sheet.part)?;
        let doc = roxmltree::Document::parse(&sheet_xml)?;
        let drawing_exists = doc
            .root_element()
            .children()
            .any(|node| node.has_tag_name((MAIN_NS, "drawing")));
        let existing = drawings.get(&sheet.name);
        let (mut links, base_relationships, mut known_ids) = if let Some(picture) = existing {
            let part = relationships_part_path(&picture.part);
            let start = if picture.relationship_count == 0 {
                format!("<Relationships xmlns=\"{RELS}\">")
            } else {
                let xml = part_text(&editor.parts, &part)?;
                xml.strip_suffix("</Relationships>")
                    .context("invalid generated drawing relationships")?
                    .to_owned()
            };
            (
                start,
                picture.relationship_count,
                picture
                    .anchors
                    .iter()
                    .map(|anchor| anchor.object_id)
                    .collect::<BTreeSet<_>>(),
            )
        } else {
            (
                format!("<Relationships xmlns=\"{RELS}\">"),
                0,
                BTreeSet::new(),
            )
        };
        for chart in inventory
            .charts
            .iter()
            .filter(|chart| chart.sheet == sheet.name)
        {
            let projection = geometry(chart).filter(|_| {
                chart.default_shape
                    && (!full_axes(chart)
                        || chart
                            .groups
                            .iter()
                            .all(|group| chart.layout.axes[group.axis].qualified()))
                    && (!drawing_exists || existing.is_some())
                    && (0..=500).contains(&chart.gap_width)
                    && chart.series.iter().all(|series| {
                        [&series.values]
                            .into_iter()
                            .chain(series.categories.iter())
                            .all(|data| {
                                data.range()
                                    .is_none_or(|range| range.first_col == range.last_col)
                            })
                    })
                    && known_ids.insert(chart.object_id)
            });
            let Some(geometry) = projection else {
                eprintln!("chart-open sheet={:?} source_bof={} reason=unqualified geometry, cache, shape ID, or drawing coexistence", chart.sheet, chart.bof_offset);
                continue;
            };
            if chart.groups.len() == 2
                && chart.series.len() == 4
                && chart.groups[0].axis != chart.groups[1].axis
                && chart
                    .groups
                    .iter()
                    .filter(|g| matches!(g.kind, ChartGroupKind::Line { .. }))
                    .count()
                    == 1
            {
                eprintln!(
                    "chart-open sheet={:?} source_bof={} reason=reference-stock-classification",
                    chart.sheet, chart.bof_offset
                );
            }
            if chart.series.iter().any(|series| matches!(&series.values, SeriesData::Literal(points) if has_text_points(points))) {
                eprintln!("chart-open sheet={:?} source_bof={} reason=reference-string-literal-under-values", chart.sheet, chart.bof_offset);
            }
            let (number, part) = available_part(editor, "xl/charts/chart")?;
            let relation = base_relationships + frames.len() + 1;
            links.push_str(&format!("<Relationship Id=\"rId{relation}\" Type=\"{OFFICE_REL_NS}/chart\" Target=\"../charts/chart{number}.xml\"/>"));
            let fallback;
            let name = if let Some(name) = &chart.shape_name {
                name
            } else {
                eprintln!("chart-name-open sheet={:?} source_bof={} reason=unqualified chart name sequence",
                          chart.sheet, chart.bof_offset);
                fallback = format!("Chart {}", chart.object_id);
                &fallback
            };
            frames.push((
                chart.object_offset,
                frame(
                    chart.object_id,
                    name,
                    relation,
                    geometry,
                    existing.is_some(),
                ),
            ));
            append_part(editor, &part, chart_part(chart)?.into_bytes())?;
            content_type(
                editor,
                "Override",
                "PartName",
                &format!("/{part}"),
                CHART_TYPE,
            )?;
            if chart
                .plot_display
                .is_none_or(|display| display.blanks.is_none())
            {
                eprintln!(
                    "chart-plot-display-open sheet={:?} source_bof={} reason=missing, duplicate, malformed or unsupported ShtProps",
                    chart.sheet, chart.bof_offset
                );
            }
            if matches!(chart.title, ChartTitle::Unresolved) {
                eprintln!(
                    "chart-title-open sheet={:?} source_bof={} reason=unqualified title record or link",
                    chart.sheet, chart.bof_offset
                );
            }
            if matches!(chart.title, ChartTitle::Literal(_) | ChartTitle::Linked(_))
                && chart.title_font.is_none()
            {
                eprintln!(
                    "chart-title-font-open sheet={:?} source_bof={} reason=unqualified title font or palette",
                    chart.sheet, chart.bof_offset
                );
            }
            written += 1;
            eprintln!("chart-written-partial sheet={:?} source_bof={} open=chart-style-layout-axis-legend", chart.sheet, chart.bof_offset);
        }
        if frames.is_empty() {
            continue;
        }
        links.push_str("</Relationships>");
        if let Some(drawing) = existing {
            merge_drawing(editor, drawing, frames, &links)?;
            continue;
        }
        let frames: String = frames.into_iter().map(|(_, markup)| markup).collect();
        let (number, part) = available_part(editor, "xl/drawings/drawing")?;
        let rid = add_relationship(
            editor,
            &sheet.part,
            &format!("../drawings/drawing{number}.xml"),
        )?;
        let attrs = BTreeMap::from([
            ("xmlns:r".to_owned(), OFFICE_REL_NS.to_owned()),
            ("r:id".to_owned(), rid),
        ]);
        let updated = upsert_root_child(
            &sheet_xml,
            "drawing",
            &attrs,
            &BTreeSet::new(),
            "",
            sheet_order(),
        )?;
        editor.set_part_text(&sheet.part, &updated)?;
        let drawing = format!("<xdr:wsDr xmlns:xdr=\"{XDR}\" xmlns:a=\"{DRAWING}\" xmlns:r=\"{OFFICE_REL_NS}\" xmlns:c=\"{CHART}\">{frames}</xdr:wsDr>");
        append_part(editor, &part, drawing.into_bytes())?;
        append_part(editor, &relationships_part_path(&part), links.into_bytes())?;
        content_type(
            editor,
            "Override",
            "PartName",
            &format!("/{part}"),
            DRAWING_TYPE,
        )?;
    }
    Ok(written)
}
