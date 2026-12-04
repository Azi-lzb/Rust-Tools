//! Single-run captions in the TxO and CONTINUE records bound to a
//! shape's final ClientTextbox marker.

use anyhow::{ensure, Context, Result};

use crate::xls_picture_source::{self as art, DrawingStream, Node};

type Record = (u16, usize, usize);

#[derive(Debug)]
pub(crate) struct Caption {
    pub text: String,
    pub font: u16,
}

fn word(raw: &[u8], p: usize) -> u16 {
    u16::from_le_bytes([raw[p], raw[p + 1]])
}

pub(crate) fn read(
    stream: &[u8],
    records: &[Record],
    drawing: &DrawingStream,
    shape: &Node<'_>,
) -> Result<Caption> {
    let marker = art::one(shape, 0xf00d)?;
    ensure!(
        marker.version == 0 && marker.instance == 0 && marker.payload.is_empty(),
        "invalid form button textbox marker"
    );
    let tail = marker.at + 8;
    let extent = drawing
        .fragments
        .iter()
        .find(|f| f.start < tail && f.end == tail)
        .context("form button textbox crosses an unqualified drawing fragment")?;
    let index = records
        .iter()
        .position(|&(k, at, _)| k == 0x01b6 && at == extent.next_record)
        .context("form button textbox is missing its adjacent TxO record")?;
    let (_, start, size) = records[index];
    let txo = &stream[start + 4..start + 4 + size];
    ensure!(
        txo.len() == 18 && word(txo, 0) == 0x0224 && word(txo, 12) == 16,
        "unqualified form button text layout"
    );
    let count = usize::from(word(txo, 10));
    ensure!(count != 0, "unqualified empty form button caption");
    let mut units = Vec::with_capacity(count);
    let mut following = records[index + 1..].iter().copied();
    while units.len() < count {
        let (kind, at, len) = following
            .next()
            .context("form button text CONTINUE missing")?;
        ensure!(
            kind == 0x003c && len >= 2,
            "invalid form button text CONTINUE"
        );
        let b = &stream[at + 4..at + 4 + len];
        match b[0] {
            0 => units.extend(b[1..].iter().copied().map(u16::from)),
            1 if (len - 1).is_multiple_of(2) => {
                units.extend(b[1..].chunks_exact(2).map(|c| word(c, 0)))
            }
            _ => anyhow::bail!("unqualified form button text encoding"),
        }
        ensure!(
            units.len() <= count,
            "form button text exceeds TxO character count"
        );
    }
    let (kind, at, len) = following
        .next()
        .context("form button formatting CONTINUE missing")?;
    ensure!(
        kind == 0x003c && len == 16,
        "unqualified form button formatting length"
    );
    let formatting = &stream[at + 4..at + 4 + len];
    ensure!(
        word(formatting, 0) == 0 && usize::from(word(formatting, 8)) == count,
        "unqualified form button formatting runs"
    );
    Ok(Caption {
        text: String::from_utf16(&units).context("form button caption is invalid UTF16")?,
        font: word(formatting, 2),
    })
}
