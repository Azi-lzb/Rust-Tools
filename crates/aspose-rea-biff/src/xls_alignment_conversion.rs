//! Direct legacy XF alignments, independently mapped from frozen Spire output.
use crate::biff_records::{AlignmentSpec, WorkbookStyles};
use anyhow::{ensure, Result};
use std::collections::BTreeMap;

const HORIZONTAL: [&str; 8] = [
    "general",
    "left",
    "center",
    "right",
    "fill",
    "justify",
    "centerContinuous",
    "distributed",
];
const VERTICAL: [&str; 5] = ["top", "center", "bottom", "justify", "distributed"];

fn validate_one(a: &AlignmentSpec) -> Result<()> {
    ensure!(
        a.horizontal <= 7 && a.vertical <= 4,
        "invalid BIFF horizontal/vertical alignment"
    );
    ensure!(
        a.rotation <= 180 || a.rotation == 255,
        "invalid BIFF alignment rotation {}",
        a.rotation
    );
    ensure!(
        a.indent <= 15 && a.reading_order <= 2,
        "invalid BIFF alignment indent/reading order"
    );
    ensure!(
        !a.justify_last || a.horizontal == 7,
        "invalid BIFF justify-last alignment"
    );
    Ok(())
}

pub(crate) fn validate(styles: &WorkbookStyles) -> Result<()> {
    for (index, xf) in styles.xfs.iter().enumerate() {
        validate_one(&xf.alignment)?;
        extended_indent(styles, index)?;
    }
    Ok(())
}

/// SPEC: ExtProp 0x0F is an unsigned two-byte indentation, at most 250.
pub(crate) fn extended_indent(styles: &WorkbookStyles, index: usize) -> Result<Option<u16>> {
    let Some(properties) = styles.xf_extensions.get(&(index as u16)) else {
        return Ok(None);
    };
    let mut values = properties.iter().filter(|p| p.kind == 0x0F);
    let Some(value) = values.next() else {
        return Ok(None);
    };
    ensure!(values.next().is_none(), "duplicate XFExt indentation");
    ensure!(value.data.len() == 2, "invalid XFExt indentation width");
    let value = u16::from_le_bytes(value.data.as_slice().try_into()?);
    ensure!(value <= 250, "invalid XFExt indentation value {value}");
    Ok(Some(value))
}

pub(crate) fn xml(styles: &WorkbookStyles, index: usize, p: &str) -> Result<String> {
    let a = &styles.xfs[index].alignment;
    validate_one(a)?;
    let extended = extended_indent(styles, index)?;
    // DYNAMIC: setting even zero replaces the legacy indentation. General,
    // left, right and distributed remain; other horizontal modes become left.
    let horizontal = if extended.is_some() && !matches!(a.horizontal, 0 | 1 | 3 | 7) {
        1
    } else {
        a.horizontal
    };
    let indent = extended.unwrap_or(u16::from(a.indent));
    let mut attrs = BTreeMap::new();
    if horizontal != 0 {
        attrs.insert("horizontal", HORIZONTAL[usize::from(horizontal)].to_owned());
    }
    if a.vertical != 2 {
        attrs.insert("vertical", VERTICAL[usize::from(a.vertical)].to_owned());
    }
    if a.rotation != 0 {
        attrs.insert("textRotation", a.rotation.to_string());
    }
    if indent != 0 {
        attrs.insert("indent", indent.to_string());
    }
    if a.reading_order != 0 {
        attrs.insert("readingOrder", a.reading_order.to_string());
    }
    if a.wrap {
        attrs.insert("wrapText", "1".to_owned());
    }
    if a.shrink {
        attrs.insert("shrinkToFit", "1".to_owned());
    }
    // DYNAMIC: fJustLast is not emitted in the frozen direct-XF oracles.
    // Keep it and fAtrAlc raw in AlignmentSpec; complete inheritance is separate.
    let mut result = format!("<{p}alignment");
    for (name, value) in attrs {
        result.push_str(&format!(" {name}=\"{value}\""));
    }
    result.push_str("/>");
    Ok(result)
}
