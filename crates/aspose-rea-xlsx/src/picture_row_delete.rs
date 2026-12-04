//! Preserve embedded picture sizes and remove fully deleted arrow anchors.

use super::{
    apply_xml_edits, check_drawing_markup, direct_child, drawing_coordinate, drawing_offset,
    form_button_rows::height_pixels, part_text, worksheet_drawing_part, AxisShift, Part,
    WorksheetAxis, DRAWING_NS, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Node;
use std::collections::BTreeMap;
use std::ops::Range;

const GRAPHICS_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const EMU_PER_PIXEL: u64 = 9525;

pub(super) enum DrawingEdit {
    Replace(String, String),
    Detach(String),
}

pub(super) fn plan(
    parts: &[Part],
    sheet_part: &str,
    worksheet: Node<'_, '_>,
    drawing: Node<'_, '_>,
    shift: AxisShift,
    planned_form: Option<&(String, String)>,
) -> Result<Option<DrawingEdit>> {
    let part = worksheet_drawing_part(parts, sheet_part, drawing)?;
    let markup = match planned_form {
        Some((identified, markup)) => {
            ensure!(
                identified == &part,
                "picture and button drawing parts disagree"
            );
            markup.clone()
        }
        None => part_text(parts, &part)?,
    };
    let mut updates = Vec::new();
    let mut heights = None;
    let mut retained = planned_form.is_some();
    check_drawing_markup(
        parts,
        &part,
        &markup,
        planned_form.is_some(),
        |from, to, is_picture| {
            let last_row = drawing_coordinate(to, WorksheetAxis::Rows)?;
            if last_row + 1 < shift.first {
                retained = true;
                return Ok(());
            }
            if !is_picture {
                let first = drawing_coordinate(from, WorksheetAxis::Rows)? + 1;
                ensure!(
                    first >= shift.first && first <= last_row + 1 && last_row < shift.last,
                    "row deletion cuts or moves an arrow anchor"
                );
                let anchor = from.parent().context("arrow has no two-cell anchor")?;
                updates.push((anchor.range(), String::new()));
                return Ok(());
            }
            retained = true;
            let first = drawing_coordinate(from, WorksheetAxis::Rows)? + 1;
            let initial_offset = u64::try_from(drawing_offset(from, WorksheetAxis::Rows)?)?;
            let offset = u64::try_from(drawing_offset(to, WorksheetAxis::Rows)?)?;
            let (transform_offset, y, extent) = absolute_geometry(to)?;
            if heights.is_none() {
                heights = Some(RowHeights::read(worksheet)?);
            }
            let heights = heights
                .as_ref()
                .context("picture row heights are missing")?;
            ensure!(first <= last_row + 1, "picture anchor is reversed");
            let absolute_anchor = heights.height(1..first)? + initial_offset;
            let actual = (heights.height(first..last_row + 1)? + offset)
                .checked_sub(initial_offset)
                .context("picture has reversed offsets")?;
            // Source anchor fractions retain subpixel precision. The transform is pixel-rounded.
            ensure!(
                initial_offset < heights.in_emu(first)?
                    && offset < heights.in_emu(last_row + 1)?
                    && actual.abs_diff(extent) < EMU_PER_PIXEL
                    && absolute_anchor.abs_diff(y) < EMU_PER_PIXEL,
                "picture anchor disagrees with its absolute height"
            );
            let (new_first, start_offset, new_y) = if first < shift.first {
                (first, initial_offset, y)
            } else if first > shift.last {
                let removed = heights.height(shift.first..shift.last + 1)?;
                (
                    first - shift.count(),
                    initial_offset,
                    y.checked_sub(removed)
                        .context("picture position underflows")?,
                )
            } else {
                (shift.first, 0, heights.height(1..shift.first)?)
            };
            let (last, remainder) =
                heights.end_after_deletion(new_first, actual + start_offset, shift)?;
            if new_first != first {
                updates.push(marker_edit(from, "row", new_first - 1)?);
            }
            if start_offset != initial_offset {
                updates.push(marker_edit(from, "rowOff", start_offset)?);
            }
            if last != last_row {
                updates.push(marker_edit(to, "row", last)?);
            }
            if remainder != offset {
                updates.push(marker_edit(to, "rowOff", remainder)?);
            }
            if new_y != y {
                let attribute = transform_offset
                    .attributes()
                    .find(|attribute| attribute.name() == "y")
                    .context("picture transform offset has no y attribute")?;
                updates.push((attribute.range_value(), new_y.to_string()));
            }
            Ok(())
        },
    )?;
    if updates.is_empty() {
        Ok(None)
    } else if retained {
        Ok(Some(DrawingEdit::Replace(
            part,
            apply_xml_edits(&markup, updates),
        )))
    } else {
        Ok(Some(DrawingEdit::Detach(part)))
    }
}

pub(super) fn deleted_pixels(worksheet: Node<'_, '_>, shift: AxisShift) -> Result<i64> {
    let heights = RowHeights::read(worksheet)?;
    let emu = heights.height(shift.first..shift.last + 1)?;
    Ok(i64::try_from(emu / EMU_PER_PIXEL)?)
}

struct RowHeights {
    default: u32,
    explicit: BTreeMap<u32, u32>,
}

impl RowHeights {
    fn read(worksheet: Node<'_, '_>) -> Result<Self> {
        let format =
            direct_child(worksheet, "sheetFormatPr").context("picture row defaults missing")?;
        ensure!(
            !matches!(format.attribute("zeroHeight"), Some("1" | "true")),
            "row deletion with a picture and hidden default rows is unsupported"
        );
        let default = height_pixels(
            format
                .attribute("defaultRowHeight")
                .context("default row height missing")?,
        )?;
        let data = direct_child(worksheet, "sheetData").context("picture row data missing")?;
        let mut explicit = BTreeMap::new();
        for row in data
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "row")))
        {
            let index = row
                .attribute("r")
                .context("picture row index missing")?
                .parse::<u32>()?;
            let pixels = if matches!(row.attribute("hidden"), Some("1" | "true")) {
                Some(0)
            } else {
                row.attribute("ht").map(height_pixels).transpose()?
            };
            if let Some(pixels) = pixels {
                ensure!(
                    explicit.insert(index, pixels).is_none(),
                    "duplicate picture row height"
                );
            }
        }
        Ok(Self { default, explicit })
    }

    fn in_emu(&self, row: u32) -> Result<u64> {
        let pixels = self.explicit.get(&row).copied().unwrap_or(self.default);
        ensure!(
            pixels > 0,
            "row deletion with a picture spanning hidden or zero-height rows is unsupported"
        );
        Ok(u64::from(pixels) * EMU_PER_PIXEL)
    }

    fn height(&self, rows: Range<u32>) -> Result<u64> {
        rows.into_iter()
            .try_fold(0, |total, row| Ok(total + self.in_emu(row)?))
    }

    fn end_after_deletion(
        &self,
        start: u32,
        mut height: u64,
        shift: AxisShift,
    ) -> Result<(u32, u64)> {
        for row in start..=WorksheetAxis::Rows.limit() {
            let original = if row < shift.first {
                row
            } else {
                row + shift.count()
            };
            let segment = self.in_emu(original)?;
            if height < segment {
                return Ok((row - 1, height));
            }
            height -= segment;
        }
        anyhow::bail!("row deletion leaves the picture outside the grid")
    }
}

fn absolute_geometry<'a, 'input>(marker: Node<'a, 'input>) -> Result<(Node<'a, 'input>, u64, u64)> {
    let anchor = marker.parent().context("picture has no two-cell anchor")?;
    let picture = anchor
        .children()
        .find(|node| node.has_tag_name((DRAWING_NS, "pic")))
        .context("picture anchor has no object")?;
    let properties = picture
        .children()
        .find(|node| node.has_tag_name((DRAWING_NS, "spPr")))
        .context("picture has no shape properties")?;
    let transform = properties
        .children()
        .find(|node| node.has_tag_name((GRAPHICS_NS, "xfrm")))
        .context("picture lacks an absolute transform")?;
    let offset = transform
        .children()
        .find(|node| node.has_tag_name((GRAPHICS_NS, "off")))
        .context("picture has no absolute offset")?;
    let y = offset
        .attribute("y")
        .context("picture lacks an absolute y offset")?
        .parse::<u64>()?;
    let height = transform
        .children()
        .find(|node| node.has_tag_name((GRAPHICS_NS, "ext")))
        .and_then(|node| node.attribute("cy"))
        .context("picture has no absolute height")?
        .parse::<u64>()?;
    ensure!(height > 0, "invalid picture height");
    Ok((offset, y, height))
}

fn marker_edit(
    marker: Node<'_, '_>,
    field: &str,
    value: impl ToString,
) -> Result<(Range<usize>, String)> {
    let text = marker
        .children()
        .find(|node| node.has_tag_name((DRAWING_NS, field)))
        .and_then(|node| node.first_child())
        .filter(Node::is_text)
        .context("picture marker text is missing")?;
    ensure!(
        text.next_sibling().is_none(),
        "unsupported picture marker content"
    );
    Ok((text.range(), value.to_string()))
}
