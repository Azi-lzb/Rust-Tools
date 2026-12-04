//! Direct FORMAT/XF number formats, based on public layouts and frozen oracles.
use crate::biff_records::WorkbookStyles;
use crate::escape_attr;
use anyhow::{ensure, Context, Result};
use std::collections::{BTreeMap, BTreeSet};

pub(crate) struct Mapping {
    pub table: Option<String>,
    pub ids: Vec<u16>,
}

fn code_attribute(code: &str) -> Result<String> {
    ensure!(
        (1..=255).contains(&code.encode_utf16().count()),
        "invalid BIFF FORMAT code length"
    );
    ensure!(code.chars().all(|c| matches!(c,'\t'|'\n'|'\r') || (c>='\u{20}' && c!='\u{FFFE}' && c!='\u{FFFF}')),
        "UNSUPPORTED_REFERENCE_PACKAGE: non-XML number format character; refusing before candidate write");
    // Keep literal escape-looking underscores, matching the reference's raw
    // formatCode spelling. OBSERVED: reference tabs become spaces after XML
    // attribute normalization; line feed/carriage return are preserved.
    Ok(escape_attr(code)
        .replace('\t', " ")
        .replace('\n', "&#xA;")
        .replace('\r', "&#xD;"))
}

pub(crate) fn prepare(styles: &WorkbookStyles, p: &str) -> Result<Mapping> {
    let mut first_by_code = BTreeMap::new();
    let mut seen = BTreeSet::new();
    let mut body = String::new();
    for (index, code) in &styles.format_records {
        ensure!(
            seen.insert(*index),
            "duplicate BIFF FORMAT identifier {index}"
        );
        ensure!(
            styles.formats.get(index) == Some(code),
            "inconsistent BIFF FORMAT tables"
        );
        let escaped = code_attribute(code)?;
        first_by_code.entry(code.as_str()).or_insert(*index);
        body.push_str(&format!(
            "<{p}numFmt numFmtId=\"{index}\" formatCode=\"{escaped}\"/>"
        ));
    }
    ensure!(
        seen.len() == styles.formats.len(),
        "inconsistent ordered BIFF FORMAT table"
    );
    let mut ids = Vec::with_capacity(styles.xfs.len());
    for xf in &styles.xfs {
        ids.push(if let Some(code) = styles.formats.get(&xf.num_format) {
            *first_by_code
                .get(code.as_str())
                .context("missing canonical FORMAT reference")?
        } else {
            // OBSERVED: retain implicit IDs, including the separately qualified
            // locale/reserved range probes. Custom IDs require a definition.
            ensure!(
                xf.num_format < 164,
                "unmapped BIFF number format {}",
                xf.num_format
            );
            xf.num_format
        });
    }
    let table = (!styles.format_records.is_empty()).then(|| {
        format!(
            "<{p}numFmts count=\"{}\">{body}</{p}numFmts>",
            styles.format_records.len()
        )
    });
    Ok(Mapping { table, ids })
}
