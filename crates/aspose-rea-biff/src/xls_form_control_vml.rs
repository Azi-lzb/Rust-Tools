//! VML form-control geometry. Pixel dimensions come from the converted
//! worksheet grid so prefixes include effective heights and hidden rows.

use anyhow::{ensure, Context, Result};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct ControlGeometry {
    pub vml_anchor: [u32; 8],
    pub emu_anchor: [u32; 8],
    pub left_pixels: u32,
    pub top_pixels: u32,
    pub width_pixels: u32,
    pub height_pixels: u32,
}

fn axis(
    extents: &[u32],
    prefix_extents: &[u32],
    index: u16,
    relative: u16,
    fraction_units: u64,
) -> Result<(u32, u64, u32)> {
    let index = usize::from(index);
    let extent = *extents.get(index).context("anchor outside control grid")?;
    let prefix: u64 = prefix_extents[..index].iter().copied().map(u64::from).sum();
    let inner = u64::from(extent) * u64::from(relative);
    let offset = u32::try_from((inner + fraction_units / 2) / fraction_units)?;
    let emu = u32::try_from((inner * 9525 + fraction_units / 2) / fraction_units)?;
    Ok((offset, prefix * fraction_units + inner, emu))
}

impl ControlGeometry {
    pub(crate) fn from_grid(
        anchor: [u16; 9],
        columns: &[u32],
        rows: &[u32],
        row_prefix: &[u32],
    ) -> Result<Self> {
        let [_, left_col, left_frac, top_row, top_frac, right_col, right_frac, bottom_row, bottom_frac] =
            anchor;
        ensure!(
            left_frac <= 1024 && right_frac <= 1024 && top_frac <= 256 && bottom_frac <= 256,
            "unqualified form-control anchor fraction"
        );

        let (left_offset, left, left_emu) = axis(columns, columns, left_col, left_frac, 1024)?;
        let (right_offset, right, right_emu) = axis(columns, columns, right_col, right_frac, 1024)?;
        let (top_offset, top, top_emu) = axis(rows, row_prefix, top_row, top_frac, 256)?;
        let (bottom_offset, bottom, bottom_emu) =
            axis(rows, row_prefix, bottom_row, bottom_frac, 256)?;
        ensure!(
            left <= right && top <= bottom,
            "reversed form-control geometry"
        );
        let nearest = |raw: u64, units: u64| u32::try_from((raw + units / 2) / units);
        Ok(Self {
            vml_anchor: [
                u32::from(left_col),
                left_offset,
                u32::from(top_row),
                top_offset,
                u32::from(right_col),
                right_offset,
                u32::from(bottom_row),
                bottom_offset,
            ],
            emu_anchor: [
                u32::from(left_col),
                left_emu,
                u32::from(top_row),
                top_emu,
                u32::from(right_col),
                right_emu,
                u32::from(bottom_row),
                bottom_emu,
            ],
            left_pixels: nearest(left, 1024)?,
            top_pixels: nearest(top, 256)?,
            width_pixels: nearest(right - left, 1024)?,
            height_pixels: nearest(bottom - top, 256)?,
        })
    }
}
