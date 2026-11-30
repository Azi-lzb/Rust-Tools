use crate::biff::word;
use anyhow::{bail, ensure, Context, Result};
use std::fmt::Write;

const HEADER_SIZE: usize = 48;
const STOP_SIZE: usize = 22;

// MS-XLS XFExtGradient / GradStop. Only emit a fill after every stop can
// be represented so the caller can keep the BIFF base fill on failure.
pub(super) fn read(
    data: &[u8],
    has_theme: bool,
    indexed_rgb: impl Fn(u32) -> Option<u32>,
) -> Result<String> {
    let header = data.get(..HEADER_SIZE).context("渐变填充记录截断")?;
    let count = dword(&header[44..]) as usize;
    ensure!(
        (2..=256).contains(&count) && data.len() == HEADER_SIZE + count * STOP_SIZE,
        "渐变色标数量或长度无效"
    );

    let mut xml = String::from("<gradientFill");
    match dword(header) {
        0 => {
            let angle = number(&header[4..]);
            ensure!((0.0..=360.0).contains(&angle), "渐变方向无效");
            if angle != 0.0 {
                write!(xml, r#" degree="{angle}""#)?;
            }
        }
        1 => {
            xml.push_str(r#" type="path""#);
            for (name, offset) in [("left", 12), ("right", 20), ("top", 28), ("bottom", 36)] {
                let bound = number(&header[offset..]);
                ensure!((0.0..=1.0).contains(&bound), "矩形渐变边界无效");
                if bound != 0.0 {
                    write!(xml, r#" {name}="{bound}""#)?;
                }
            }
        }
        _ => bail!("未知的渐变类型"),
    }
    xml.push('>');

    let mut previous_position = -1.0;
    for stop in data[HEADER_SIZE..].chunks_exact(STOP_SIZE) {
        let position = number(&stop[6..]);
        let tint = number(&stop[14..]);
        ensure!(
            (0.0..=1.0).contains(&position) && position > previous_position,
            "渐变色标位置无效或顺序不明确"
        );
        ensure!((-1.0..=1.0).contains(&tint), "渐变色标的明暗调整无效");
        previous_position = position;

        let value = dword(&stop[2..]);
        write!(xml, r#"<stop position="{position}"><color"#)?;
        match word(stop) {
            1 => {
                let rgb = indexed_rgb(value).context("渐变色标引用的调色板索引无法解析")?;
                write!(xml, r#" rgb="FF{rgb:06X}""#)?;
            }
            2 if stop[5] == 255 => {
                let [red, green, blue] = [stop[2], stop[3], stop[4]];
                write!(xml, r#" rgb="FF{red:02X}{green:02X}{blue:02X}""#)?;
            }
            2 => bail!("渐变色标使用未验证的透明度"),
            3 if value < 12 && has_theme => write!(xml, r#" theme="{value}""#)?,
            3 => bail!("渐变色标的源主题或主题索引无法确认"),
            _ => bail!("不支持的渐变色标颜色类型"),
        }
        if tint != 0.0 {
            write!(xml, r#" tint="{tint}""#)?;
        }
        xml.push_str("/></stop>");
    }
    xml.push_str("</gradientFill>");
    Ok(xml)
}

fn dword(bytes: &[u8]) -> u32 {
    u32::from_le_bytes(bytes[..4].try_into().unwrap())
}

fn number(bytes: &[u8]) -> f64 {
    f64::from_le_bytes(bytes[..8].try_into().unwrap())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn fixture() -> Vec<u8> {
        let mut raw = Vec::new();
        raw.extend_from_slice(&0u32.to_le_bytes());
        for param in [37.0f64, 0.2, 0.75, 0.15, 0.7] {
            raw.extend_from_slice(&param.to_le_bytes());
        }
        raw.extend_from_slice(&3u32.to_le_bytes());
        for (kind, value, position, tint) in [
            (2u16, 0xffae_2298u32, 0.0f64, 0.0f64),
            (3, 4, 0.35, -0.25),
            (1, 8, 1.0, 0.0),
        ] {
            raw.extend_from_slice(&kind.to_le_bytes());
            raw.extend_from_slice(&value.to_le_bytes());
            raw.extend_from_slice(&position.to_le_bytes());
            raw.extend_from_slice(&tint.to_le_bytes());
        }
        raw
    }

    #[test]
    fn gradient_preserves_angles_bounds_positions_and_colors() -> Result<()> {
        let mut raw = fixture();
        let palette = |index| (index == 8).then_some(0xe7_6f15);
        let linear = read(&raw, true, palette)?;
        assert_eq!(
            linear,
            r#"<gradientFill degree="37"><stop position="0"><color rgb="FF9822AE"/></stop><stop position="0.35"><color theme="4" tint="-0.25"/></stop><stop position="1"><color rgb="FFE76F15"/></stop></gradientFill>"#
        );
        raw[0] = 1;
        let path = read(&raw, true, palette)?;
        assert!(path.starts_with(
            r#"<gradientFill type="path" left="0.2" right="0.75" top="0.15" bottom="0.7">"#
        ));
        assert_eq!(
            path.split_once('>').unwrap().1,
            linear.split_once('>').unwrap().1
        );
        Ok(())
    }

    #[test]
    fn gradient_rejects_invalid_geometry_and_unavailable_colors() {
        let mut raw = fixture();
        let palette = |_| Some(0);
        assert!(read(&raw[..raw.len() - 1], true, palette).is_err());
        assert!(read(&raw, false, palette).is_err());
        assert!(read(&raw, true, |_| None).is_err());
        raw[4..12].copy_from_slice(&f64::NAN.to_le_bytes());
        assert!(read(&raw, true, palette).is_err());
        raw[4..12].copy_from_slice(&0.0f64.to_le_bytes());
        raw[76..84].copy_from_slice(&0.0f64.to_le_bytes()); // duplicate stop position
        assert!(read(&raw, true, palette).is_err());
    }
}
