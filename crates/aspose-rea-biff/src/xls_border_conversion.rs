//! Direct XF/XFExt borders, inherited from Spire research. Diagonal IcvXF zero
//! is preserved as indexed zero when a diagonal line style is present, matching
//! the Aspose.Cells 26.10.0 public-API baseline.
use crate::biff_records::WorkbookStyles;
use crate::xls_xfext_conversion::PaintColor;
use anyhow::{bail, ensure, Result};
use std::collections::BTreeMap;

const STYLES: [&str; 14] = [
    "none",
    "thin",
    "medium",
    "dashed",
    "dotted",
    "thick",
    "double",
    "hair",
    "mediumDashed",
    "dashDot",
    "mediumDashDot",
    "dashDotDot",
    "mediumDashDotDot",
    "slantDashDot",
];
const SIDES: [&str; 5] = ["left", "right", "top", "bottom", "diagonal"];

#[derive(Clone, Default, PartialEq, Eq, PartialOrd, Ord)]
struct BorderKey {
    styles: [u8; 5],
    colors: [Option<PaintColor>; 5],
    diagonal: u8,
}

fn color(index: u8) -> Result<Option<u8>> {
    match index {
        0 => Ok(Some(0)),
        1..=7 => Ok(Some(index)),
        8..=63 => Ok(Some(index)),
        64 | 65 | 72 => Ok(None),
        _ => bail!("unmapped BIFF border color {index}"),
    }
}

fn diagonal_color(index: u8) -> Result<Option<PaintColor>> {
    match index {
        0..=63 => Ok(Some(PaintColor::legacy(index))),
        64 | 65 | 72 => Ok(Some(PaintColor::automatic())),
        _ => bail!("unmapped BIFF diagonal border color {index}"),
    }
}

fn key(workbook: &WorkbookStyles, index: usize) -> Result<BorderKey> {
    let xf = &workbook.xfs[index];
    ensure!(
        xf.border_styles.iter().all(|&s| s <= 13),
        "invalid BIFF border style {:?}",
        xf.border_styles
    );
    ensure!(xf.diagonal_flags <= 3, "invalid BIFF diagonal flags");
    let mut styles = xf.border_styles;
    let mut diagonal = xf.diagonal_flags;
    // DYNAMIC: disabled or zero-style diagonals do not distinguish borders.
    if diagonal == 0 || styles[4] == 0 {
        styles[4] = 0;
        diagonal = 0;
    }
    if styles == [0; 5] {
        return Ok(BorderKey::default());
    }
    let mut colors: [Option<PaintColor>; 5] = Default::default();
    for (side, &property) in [9, 10, 7, 8, 11].iter().enumerate() {
        if side == 4 && diagonal == 0 {
            continue;
        }
        colors[side] = match crate::xls_xfext_conversion::color(workbook, index, property, true)? {
            Some(attrs) => PaintColor::extended(attrs),
            // DYNAMIC: Aspose.Cells .NET 26.10.0 net48 retains the legacy
            // diagonal IcvXF index directly; 0x40/0x41/0x48 become auto=1.
            None if side == 4 => diagonal_color(xf.border_colors[side])?,
            None => color(xf.border_colors[side])?.map(PaintColor::legacy),
        };
    }
    Ok(BorderKey {
        styles,
        colors,
        diagonal,
    })
}

pub(crate) fn validate(styles: &WorkbookStyles) -> Result<()> {
    for index in 0..styles.xfs.len() {
        key(styles, index)?;
    }
    Ok(())
}

fn xml(key: BorderKey, p: &str) -> String {
    if key == BorderKey::default() {
        return format!(
            "<{p}border><{p}left/><{p}right/><{p}top/><{p}bottom/><{p}diagonal/></{p}border>"
        );
    }
    let mut result = format!("<{p}border");
    if key.diagonal & 1 != 0 {
        result.push_str(" diagonalDown=\"1\"");
    }
    if key.diagonal & 2 != 0 {
        result.push_str(" diagonalUp=\"1\"");
    }
    result.push('>');
    for (index, side) in SIDES.iter().enumerate() {
        if index == 4 && key.diagonal == 0 {
            continue;
        }
        result.push_str(&format!("<{p}{side}"));
        if key.styles[index] != 0 {
            result.push_str(&format!(
                " style=\"{}\"",
                STYLES[usize::from(key.styles[index])]
            ));
        }
        result.push('>');
        if let Some(color) = &key.colors[index] {
            result.push_str(&format!("<{p}color {}/>", color.attributes));
        }
        result.push_str(&format!("</{p}{side}>"));
    }
    result.push_str(&format!("</{p}border>"));
    result
}

pub(crate) fn tables(styles: &WorkbookStyles, p: &str) -> Result<(Vec<String>, Vec<usize>)> {
    let initial = BorderKey::default();
    let mut entries = vec![xml(initial.clone(), p)];
    let mut ids = BTreeMap::from([(initial, 0)]);
    let mut mapped = vec![0; styles.xfs.len()];
    // DYNAMIC: in the qualified CellXF15/StyleXF2 matrix, Aspose assigns
    // border IDs by first-use order across CellXFs before StyleXFs.
    let order = (0..styles.xfs.len())
        .filter(|&index| !styles.xfs[index].is_style)
        .chain((0..styles.xfs.len()).filter(|&index| styles.xfs[index].is_style));
    for index in order {
        let key = key(styles, index)?;
        let id = *ids.entry(key.clone()).or_insert_with(|| {
            let id = entries.len();
            entries.push(xml(key, p));
            id
        });
        mapped[index] = id;
    }
    Ok((entries, mapped))
}

#[cfg(test)]
mod tests {
    use super::{color, tables};
    use crate::biff_records::{AlignmentSpec, WorkbookStyles, XfSpec};

    fn xf(is_style: bool, diagonal_flags: u8, diagonal_color: u8) -> XfSpec {
        XfSpec {
            font: 0,
            num_format: 0,
            is_style,
            parent: 0,
            locked: true,
            hidden: false,
            quote_prefix: false,
            pivot_button: false,
            attribute_flags: 0,
            f_atr_num: false,
            fill_pattern: 0,
            fill_foreground: 0,
            fill_background: 0,
            border_styles: [0, 0, 0, 0, u8::from(diagonal_flags != 0)],
            border_colors: [64, 64, 64, 64, diagonal_color],
            diagonal_flags,
            alignment: AlignmentSpec {
                horizontal: 0,
                vertical: 2,
                rotation: 0,
                indent: 0,
                reading_order: 0,
                wrap: false,
                shrink: false,
                justify_last: false,
                f_atr_alc: false,
            },
        }
    }

    #[test]
    fn assigns_cell_xf_border_ids_before_parent_style_xf_ids() {
        let styles = WorkbookStyles {
            xfs: vec![xf(true, 0, 64), xf(true, 1, 10), xf(false, 2, 10)],
            ..WorkbookStyles::default()
        };

        let (borders, ids) =
            tables(&styles, "").expect("the supported legacy diagonal colors should map");

        assert_eq!(ids, [0, 2, 1]);
        assert!(borders[1].contains("diagonalUp=\"1\""));
        assert!(borders[2].contains("diagonalDown=\"1\""));
    }

    #[test]
    fn maps_diagonal_legacy_palette_indices_without_offset() {
        let mut xfs = vec![xf(true, 0, 64)];
        xfs.extend((0..=7).map(|color| xf(false, 1, color)));
        let styles = WorkbookStyles {
            xfs,
            ..WorkbookStyles::default()
        };

        let (borders, ids) = tables(&styles, "").expect("BIFF IcvXF 0..7 should map");

        assert_eq!(&ids[1..], &[1, 2, 3, 4, 5, 6, 7, 8]);
        for color in 0u8..=7 {
            assert!(borders[usize::from(color + 1)].contains(&format!("indexed=\"{color}\"")));
        }
    }

    #[test]
    fn maps_non_diagonal_builtin_colors_without_palette_offset() {
        for index in 0u8..=7 {
            assert_eq!(color(index).expect("built-in ICV should map"), Some(index));
        }
    }

    #[test]
    fn zero_diagonal_style_discards_color_even_when_the_flag_is_set() {
        let mut xfs = vec![xf(true, 0, 64)];
        for color in [0, 10, 64] {
            let mut style = xf(false, 1, color);
            style.border_styles[4] = 0;
            xfs.push(style);
        }
        let styles = WorkbookStyles {
            xfs,
            ..WorkbookStyles::default()
        };

        let (borders, ids) = tables(&styles, "").expect("a zero-style diagonal has no paint");

        assert_eq!(ids, [0, 0, 0, 0]);
        assert_eq!(borders.len(), 1);
        assert!(!borders[0].contains("diagonalDown=\"1\""));
        assert!(!borders[0].contains("indexed=\"0\""));
    }

    #[test]
    fn maps_diagonal_automatic_colors_to_auto_and_deduplicates_them() {
        let styles = WorkbookStyles {
            xfs: vec![
                xf(true, 0, 64),
                xf(false, 1, 64),
                xf(false, 1, 65),
                xf(false, 1, 72),
            ],
            ..WorkbookStyles::default()
        };

        let (borders, ids) = tables(&styles, "").expect("BIFF automatic IcvXF values should map");

        assert_eq!(ids, [0, 1, 1, 1]);
        assert!(borders[1].contains("<color auto=\"1\"/>"));
    }
}
