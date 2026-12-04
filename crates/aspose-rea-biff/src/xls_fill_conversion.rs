//! Direct XF/XFExt pattern fills, independently mapped from frozen Spire oracles.
use crate::biff_records::WorkbookStyles;
use crate::xls_xfext_conversion::PaintColor;
use anyhow::{bail, ensure, Result};
use std::collections::BTreeMap;

const PATTERNS: [&str; 19] = [
    "none",
    "solid",
    "mediumGray",
    "darkGray",
    "lightGray",
    "darkHorizontal",
    "darkVertical",
    "darkDown",
    "darkUp",
    "darkGrid",
    "darkTrellis",
    "lightHorizontal",
    "lightVertical",
    "lightDown",
    "lightUp",
    "lightGrid",
    "lightTrellis",
    "gray125",
    "gray0625",
];

type FillKey = (u8, Option<PaintColor>, Option<PaintColor>);

fn color(index: u8) -> Result<Option<u8>> {
    // DYNAMIC: fixed colors 1..7 alias palette 9..15 even with overrides;
    // the three legal display-dependent choices share the automatic group.
    match index {
        1..=7 => Ok(Some(index + 8)),
        8..=63 => Ok(Some(index)),
        64 | 65 | 72 => Ok(None),
        _ => bail!("unmapped BIFF fill color {index}"),
    }
}

fn mapped_color(
    styles: &WorkbookStyles,
    index: usize,
    property: u16,
    raw: u8,
    emitted: bool,
) -> Result<Option<PaintColor>> {
    match crate::xls_xfext_conversion::color(styles, index, property, emitted)? {
        Some(attrs) => Ok(PaintColor::extended(attrs)),
        None => Ok(color(raw)?.map(PaintColor::legacy)),
    }
}

fn key(styles: &WorkbookStyles, index: usize) -> Result<FillKey> {
    let xf = &styles.xfs[index];
    ensure!(
        xf.fill_pattern <= 18,
        "invalid BIFF fill pattern {}",
        xf.fill_pattern
    );
    if xf.fill_pattern == 0 {
        Ok((0, None, None))
    } else {
        Ok((
            xf.fill_pattern,
            mapped_color(styles, index, 4, xf.fill_foreground, true)?,
            mapped_color(styles, index, 5, xf.fill_background, xf.fill_pattern != 1)?,
        ))
    }
}

pub(crate) fn validate(styles: &WorkbookStyles) -> Result<()> {
    for index in 0..styles.xfs.len() {
        if crate::xls_gradient_conversion::fill(styles, index, "")?.is_none() {
            key(styles, index)?;
        }
    }
    Ok(())
}

fn xml((pattern, foreground, background): FillKey, prefix: &str) -> String {
    if pattern == 0 {
        // DYNAMIC: Aspose .NET emits the default pattern as explicit `none`.
        // SPEC: OOXML also defines `none` as the value when patternType is absent.
        return format!(
            "<{prefix}fill><{prefix}patternFill patternType=\"none\" /></{prefix}fill>"
        );
    }
    let mut result = format!(
        "<{prefix}fill><{prefix}patternFill patternType=\"{}\">",
        PATTERNS[usize::from(pattern)]
    );
    if pattern == 1 {
        result.push_str(&format!(
            "<{prefix}fgColor {}/><{prefix}bgColor indexed=\"64\"/>",
            foreground
                .as_ref()
                .map(|c| c.attributes.as_str())
                .unwrap_or("indexed=\"65\"")
        ));
    } else {
        if let Some(color) = foreground {
            result.push_str(&format!("<{prefix}fgColor {}/>", color.attributes));
        }
        if let Some(color) = background {
            result.push_str(&format!("<{prefix}bgColor {}/>", color.attributes));
        }
    }
    result.push_str(&format!("</{prefix}patternFill></{prefix}fill>"));
    result
}

pub(crate) fn tables(styles: &WorkbookStyles, prefix: &str) -> Result<(Vec<String>, Vec<usize>)> {
    let initial = [(0, None, None), (17, None, None)];
    let mut entries: Vec<_> = initial.iter().map(|key| xml(key.clone(), prefix)).collect();
    let mut ids: BTreeMap<_, _> = initial
        .into_iter()
        .enumerate()
        .map(|(id, key)| (key, id))
        .collect();
    let mut mapped = Vec::with_capacity(styles.xfs.len());
    for index in 0..styles.xfs.len() {
        if let Some(gradient) = crate::xls_gradient_conversion::fill(styles, index, prefix)? {
            // OBSERVED: separate gradient XFs retain distinct fill identities,
            // even when their raw gradient payloads are byte-for-byte equal.
            mapped.push(entries.len());
            entries.push(gradient);
            continue;
        }
        let key = key(styles, index)?;
        let id = *ids.entry(key.clone()).or_insert_with(|| {
            let id = entries.len();
            entries.push(xml(key, prefix));
            id
        });
        // A solid background serializes as 64 but retains its sharing identity.
        mapped.push(id);
    }
    Ok((entries, mapped))
}

#[cfg(test)]
mod tests {
    use super::xml;

    #[test]
    fn default_pattern_fill_matches_explicit_none() {
        assert_eq!(
            xml((0, None, None), ""),
            r#"<fill><patternFill patternType="none" /></fill>"#
        );
    }
}
