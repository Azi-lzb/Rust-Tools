//! Source-side decoding for the measured BIFF sheet controls. The caller
//! supplies a complete Obj associated with a validated OfficeArt ClientData.

use anyhow::{ensure, Context, Result};

#[derive(Debug, PartialEq, Eq)]
pub(crate) struct CellLink {
    pub row: u16,
    pub column: u8,
}

#[derive(Debug, PartialEq, Eq)]
pub(crate) struct ChoiceRange {
    pub xti: u16,
    pub bounds: Option<[u16; 4]>,
}

#[derive(Debug, PartialEq, Eq)]
pub(crate) struct MacroBinding {
    pub xti: u16,
    pub name_slot: u32,
}

#[derive(Debug, PartialEq, Eq)]
pub(crate) enum ControlKind {
    Button,
    DropDown {
        choices: ChoiceRange,
        selection: u16,
        item_count: u16,
        increment: u16,
        scrollbar_width: u16,
        drop_lines: u16,
    },
    CheckBox {
        fallback_state: u16,
        no_three_d: bool,
    },
}

#[derive(Debug, PartialEq, Eq)]
pub(crate) struct ControlProperties {
    pub id: u16,
    pub flags: u16,
    pub link: Option<CellLink>,
    pub macro_binding: Option<MacroBinding>,
    pub kind: ControlKind,
}

fn word(bytes: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([bytes[at], bytes[at + 1]])
}

fn formula(bytes: &[u8]) -> Result<(&[u8], &[u8])> {
    ensure!(bytes.len() >= 8, "truncated ObjFmla");
    let size = usize::from(word(bytes, 0));
    let cce = usize::from(word(bytes, 2));
    ensure!(
        size % 2 == 0 && size + 2 <= bytes.len() && 6 + cce <= size,
        "invalid ObjFmla extent"
    );
    Ok((&bytes[8..8 + cce], &bytes[size + 2..]))
}

fn cell_link(data: &[u8]) -> Result<CellLink> {
    let (token, rest) = formula(data)?;
    ensure!(rest.is_empty(), "trailing ObjLinkFmla bytes");
    ensure!(
        matches!(token, [0x24, _, _, _, 0]),
        "unqualified control cell link"
    );
    Ok(CellLink {
        row: word(token, 1),
        column: token[3],
    })
}

fn macro_binding(data: &[u8]) -> Result<MacroBinding> {
    let (token, rest) = formula(data)?;
    ensure!(rest.is_empty(), "trailing FtMacro bytes");
    ensure!(
        matches!(token, [0x39, _, _, _, _, _, _]),
        "unqualified control macro binding"
    );
    let xti = word(token, 1);
    let name_slot = u32::from_le_bytes(token[3..7].try_into()?);
    ensure!(name_slot > 0, "invalid macro name ordinal");
    Ok(MacroBinding { xti, name_slot })
}

fn dropdown(data: &[u8], scrollbar: (u16, u16)) -> Result<ControlKind> {
    let (token, rest) = formula(data)?;
    ensure!(
        matches!(token, [0x3b | 0x3d, _, _, _, _, _, _, _, _, _, _]),
        "unqualified control choice range"
    );
    ensure!(rest.len() == 18, "unqualified FtLbsData extent");
    let item_count = word(rest, 0);
    let selection = word(rest, 2);
    // Fixed worksheet drop-down profile with no separate edit control,
    // no indexed list strings and a six-byte LbsDropData before the
    // qualified empty trailing string data.
    ensure!(
        selection <= item_count && word(rest, 4) == 8 && word(rest, 6) == 0,
        "unqualified dropdown selection or flags"
    );
    let bounds = if token[0] == 0x3b {
        let values = [
            word(token, 3),
            word(token, 5),
            word(token, 7),
            word(token, 9),
        ];
        ensure!(
            values[0] <= values[1] && values[2] <= values[3] && values[3] < 256,
            "unqualified dropdown choice area"
        );
        Some(values)
    } else {
        None
    };
    Ok(ControlKind::DropDown {
        choices: ChoiceRange {
            xti: word(token, 1),
            bounds,
        },
        selection,
        item_count,
        increment: scrollbar.0,
        scrollbar_width: scrollbar.1,
        drop_lines: word(rest, 10),
    })
}

pub(crate) fn decode_object(bytes: &[u8]) -> Result<Option<ControlProperties>> {
    ensure!(
        bytes.len() >= 22 && word(bytes, 0) == 0x15 && word(bytes, 2) == 18,
        "invalid control FtCmo"
    );
    let object_type = word(bytes, 4);
    if !matches!(object_type, 0x07 | 0x0b | 0x14) {
        return Ok(None);
    }
    let id = word(bytes, 6);
    let flags = word(bytes, 8);
    let mut raw = &bytes[22..];
    let mut macro_name = None;
    let mut link = None;
    let mut scroll = None;
    let mut kind = (object_type == 0x07).then_some(ControlKind::Button);
    while !raw.is_empty() {
        ensure!(raw.len() >= 4, "truncated control subrecord");
        let ft = word(raw, 0);
        let length = usize::from(word(raw, 2));
        if ft == 0x13 && object_type == 0x14 {
            kind = Some(dropdown(
                &raw[4..],
                scroll.context("missing dropdown FtSbs")?,
            )?);
            break;
        }
        let end = 4 + length;
        ensure!(end <= raw.len(), "control subrecord exceeds Obj");
        let data = &raw[4..end];
        match (object_type, ft) {
            (_, 0x04) if macro_name.is_none() => macro_name = Some(macro_binding(&raw[2..end])?),
            (0x0b, 0x14) | (0x14, 0x0e) if link.is_none() => {
                link = Some(cell_link(&raw[2..end])?);
            }
            (0x0b, 0x0a) if length == 12 => {}
            (0x14, 0x0c) if length == 20 && scroll.is_none() => {
                scroll = Some((word(data, 10), word(data, 16)));
            }
            (0x0b, 0x12) if length == 8 && kind.is_none() => {
                let fallback_state = word(data, 0);
                ensure!(fallback_state <= 2, "invalid checkbox state");
                kind = Some(ControlKind::CheckBox {
                    fallback_state,
                    no_three_d: word(data, 6) & 1 != 0,
                });
            }
            (0x07 | 0x0b, 0) if raw == [0; 4] => break,
            _ => anyhow::bail!("unqualified control subrecord {ft:#06x}"),
        }
        raw = &raw[end..];
    }
    ensure!(
        object_type == 0x07 || link.is_some(),
        "missing control cell link"
    );
    ensure!(
        object_type != 0x07 || macro_name.is_some(),
        "form button has no bound name"
    );
    Ok(Some(ControlProperties {
        id,
        flags,
        link,
        macro_binding: macro_name,
        kind: kind.context("missing control properties")?,
    }))
}
