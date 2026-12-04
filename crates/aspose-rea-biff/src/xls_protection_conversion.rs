//! Preserve BIFF8 editing protection when writing a new OOXML workbook.
//!
//! Scoped legacy records follow MS-XLS Protect, WinProtect, ObjProtect,
//! ScenProtect, Password and FeatProtection. Worksheet permissions and
//! editable-range serialization follow the frozen Aspose .NET controls
//! documented in report 391.

use super::{parse_xl_unicode_string, read_u16, Record};
use crate::{
    element_prefix, escape_attr, escape_xstring, part_text, sheet_order, upsert_root_child,
    workbook_order, CellCoord, XlsxEditor,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::{collections::BTreeMap, fmt::Write};

const PROTECT: u16 = 0x0012;
const PASSWORD: u16 = 0x0013;
const WIN_PROTECT: u16 = 0x0019;
const OBJ_PROTECT: u16 = 0x0063;
const SCEN_PROTECT: u16 = 0x00dd;
const FEAT_HEADER: u16 = 0x0867;
const FEAT: u16 = 0x0868;
const ISF_PROTECTION: u16 = 2;

type Attributes = BTreeMap<String, String>;

#[derive(Clone, Debug, Default)]
pub(crate) struct Protection {
    structure: Option<u16>,
    windows: Option<u16>,
    verifier: Option<u16>,
    sheets: Vec<(String, SheetState)>,
}

#[derive(Clone, Debug, Default)]
pub(super) struct SheetState {
    contents: Option<u16>,
    objects: Option<u16>,
    scenarios: Option<u16>,
    verifier: Option<u16>,
    permissions: Option<u32>,
    ranges: Vec<EditableRange>,
}

/// The title of an edit exception and its ordered source rectangles.
#[derive(Clone, Debug)]
struct EditableRange {
    title: String,
    rectangles: Vec<[u16; 4]>,
    verifier: u16,
}

impl Protection {
    pub(super) fn read_globals(stream: &[u8], records: &[(u16, usize, usize)]) -> Result<Self> {
        let mut result = Self::default();
        for &(id, offset, size) in records {
            let body = &stream[offset + 4..offset + 4 + size];
            match id {
                PROTECT => flag(&mut result.structure, body, offset)?,
                WIN_PROTECT => flag(&mut result.windows, body, offset)?,
                PASSWORD => observe(&mut result.verifier, scalar(body, offset)?, offset)?,
                FEAT_HEADER if feature_type(body) == Some(ISF_PROTECTION) && body.len() > 19 => {
                    eprintln!(
                        "protection-unqualified scope=globals offset={offset} reason=common-enhanced-rules"
                    );
                }
                _ => {}
            }
        }
        Ok(result)
    }

    pub(super) fn insert_sheet(&mut self, name: &str, state: SheetState) {
        if state.contents.is_some()
            || state.objects.is_some()
            || state.scenarios.is_some()
            || state.verifier.is_some()
            || state.permissions.is_some()
            || !state.ranges.is_empty()
        {
            self.sheets.push((name.to_owned(), state));
        }
    }

    pub(crate) fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        let mut attrs = Attributes::new();
        lock(&mut attrs, "lockStructure", self.structure);
        lock(&mut attrs, "lockWindows", self.windows);
        if !attrs.is_empty() {
            push_verifier(&mut attrs, "workbookPassword", self.verifier);
            let workbook = editor.workbook_part.clone();
            update(
                editor,
                &workbook,
                "workbookProtection",
                &attrs,
                workbook_order(),
            )?;
        }
        for (name, state) in &self.sheets {
            let attrs = state.attributes();
            if attrs.is_empty() && state.ranges.is_empty() {
                continue;
            }
            let path = editor.sheet(name)?.part.clone();
            if !attrs.is_empty() {
                update(editor, &path, "sheetProtection", &attrs, sheet_order())
                    .with_context(|| format!("write protection for worksheet {name:?}"))?;
            }
            if !state.ranges.is_empty() {
                write_editable_ranges(editor, &path, &state.ranges)
                    .with_context(|| format!("write editable ranges for worksheet {name:?}"))?;
            }
        }
        Ok(())
    }
}

impl SheetState {
    pub(super) fn observe(&mut self, record: &Record<'_>, start: usize, name: &str) -> Result<()> {
        let offset = start + record.offset;
        let body = record.data;
        match record.id {
            PROTECT => flag(&mut self.contents, body, offset)?,
            OBJ_PROTECT => flag(&mut self.objects, body, offset)?,
            SCEN_PROTECT => flag(&mut self.scenarios, body, offset)?,
            PASSWORD => observe(&mut self.verifier, scalar(body, offset)?, offset)?,
            FEAT_HEADER if feature_type(body) == Some(ISF_PROTECTION) => match body {
                [0x67, 0x08, .., 0x02, 0x00, 0x01, 0xff, 0xff, 0xff, 0xff, a, b, c, d]
                    if body.len() == 23 =>
                {
                    let mask = u32::from_le_bytes([*a, *b, *c, *d]) & 0x7fff;
                    observe(&mut self.permissions, mask, offset)?;
                }
                // MS-XLS's worksheet form has no inline payload. A
                // following Feat can still describe protected ranges.
                [.., 0x01, 0x00, 0x00, 0x00, 0x00] if body.len() == 19 => {}
                _ => eprintln!(
                    "protection-unqualified sheet={name:?} offset={offset} reason=enhanced-header-shape"
                ),
            },
            FEAT if feature_type(body) == Some(ISF_PROTECTION) => {
                if let Some(range) = EditableRange::read(body, offset, name)? {
                    self.ranges.push(range);
                }
            }

            _ => {}
        }
        Ok(())
    }

    fn attributes(&self) -> Attributes {
        let mut attrs = Attributes::new();
        lock(&mut attrs, "sheet", self.contents);
        lock(&mut attrs, "objects", self.objects);
        lock(&mut attrs, "scenarios", self.scenarios);
        push_verifier(&mut attrs, "password", self.verifier);

        if let Some(permissions) = self.permissions {
            // The object and scenario locks come from the legacy records,
            // including when the worksheet permissions disagree.
            for (bit, name) in [
                (2, "formatCells"),
                (3, "formatColumns"),
                (4, "formatRows"),
                (5, "insertColumns"),
                (6, "insertRows"),
                (7, "insertHyperlinks"),
                (8, "deleteColumns"),
                (9, "deleteRows"),
                (11, "sort"),
                (12, "autoFilter"),
                (13, "pivotTables"),
            ] {
                if permissions & (1 << bit) != 0 {
                    attrs.insert(name.to_owned(), "0".to_owned());
                }
            }
            for (bit, name) in [(10, "selectLockedCells"), (14, "selectUnlockedCells")] {
                if permissions & (1 << bit) == 0 {
                    attrs.insert(name.to_owned(), "1".to_owned());
                }
            }
        }
        attrs
    }
}

impl EditableRange {
    fn read(body: &[u8], offset: usize, sheet: &str) -> Result<Option<Self>> {
        ensure!(
            body.len() >= 27 && read_u16(body, 0) == FEAT,
            "invalid protection Feat header at {offset}"
        );
        let count = usize::from(read_u16(body, 19));
        let end = 27 + count * 8;
        ensure!(
            count != 0 && body.len() >= end + 11,
            "invalid protection Feat range count or payload at {offset}"
        );
        let feature = &body[end..];
        let flags = u32::from_le_bytes(feature[..4].try_into()?);
        let password = u32::from_le_bytes(feature[4..8].try_into()?);
        if flags & 1 != 0 || password > u32::from(u16::MAX) {
            // Do not grant editable access by discarding an attached rule.
            eprintln!(
                "protection-unqualified sheet={sheet:?} offset={offset} reason=range-security-descriptor-or-verifier"
            );
            return Ok(None);
        }
        let title = &feature[8..];
        let units = usize::from(read_u16(title, 0));
        let unit_width = usize::from(title[2] & 1) + 1;
        ensure!(
            title.len() == 3 + units * unit_width,
            "invalid protection Feat title payload at {offset}"
        );
        let title = parse_xl_unicode_string(title)?;
        let mut rectangles = Vec::with_capacity(count);
        for rectangle in body[27..end].chunks_exact(8) {
            let [top, bottom, left, right] = [0, 2, 4, 6].map(|at| read_u16(rectangle, at));
            ensure!(
                top <= bottom && left <= right && right < 256,
                "invalid protection Feat Ref8U at {offset}"
            );
            rectangles.push([top, bottom, left, right]);
        }
        Ok(Some(Self {
            title,
            rectangles,
            verifier: u16::try_from(password)?,
        }))
    }
}

fn write_editable_ranges(
    editor: &mut XlsxEditor,
    part: &str,
    ranges: &[EditableRange],
) -> Result<()> {
    let xml = part_text(&editor.parts, part)?;
    let doc = Document::parse(&xml).context("parse worksheet for protected ranges")?;
    let prefix = element_prefix(&xml, doc.root_element())?;
    let qualified = if prefix.is_empty() {
        "protectedRange".to_owned()
    } else {
        format!("{prefix}:protectedRange")
    };
    let coord = |row: u16, col: u16| CellCoord {
        row: u32::from(row) + 1,
        col: u32::from(col) + 1,
    };
    let mut children = String::new();
    for range in ranges {
        write!(&mut children, "<{qualified}")?;
        if range.verifier != 0 {
            write!(&mut children, " password=\"{:04X}\"", range.verifier)?;
        }
        children.push_str(" sqref=\"");
        for (i, &[top, bottom, left, right]) in range.rectangles.iter().enumerate() {
            if i != 0 {
                children.push(' ');
            }
            let first = coord(top, left);
            let last = coord(bottom, right);
            children.push_str(&first.reference());
            if first != last {
                children.push(':');
                children.push_str(&last.reference());
            }
        }
        write!(
            &mut children,
            "\" name=\"{}\"/>",
            escape_attr(&escape_xstring(&range.title))
        )?;
    }
    let updated = upsert_root_child(
        &xml,
        "protectedRanges",
        &Default::default(),
        &Default::default(),
        &children,
        sheet_order(),
    )?;
    editor.set_part_text(part, &updated)
}

fn feature_type(data: &[u8]) -> Option<u16> {
    let bytes = data.get(12..14)?.try_into().ok()?;
    Some(u16::from_le_bytes(bytes))
}

fn flag(slot: &mut Option<u16>, data: &[u8], offset: usize) -> Result<()> {
    let value = scalar(data, offset)?;
    ensure!(value <= 1, "invalid protection Boolean at {offset}");
    observe(slot, value, offset)
}

fn scalar(data: &[u8], offset: usize) -> Result<u16> {
    let bytes = data
        .try_into()
        .with_context(|| format!("invalid protection record length at {offset}"))?;
    Ok(u16::from_le_bytes(bytes))
}

fn observe<T: Copy + PartialEq>(slot: &mut Option<T>, value: T, offset: usize) -> Result<()> {
    ensure!(
        slot.is_none_or(|previous| previous == value),
        "UNKNOWN: conflicting BIFF8 protection record at {offset}"
    );
    *slot = Some(value);
    Ok(())
}

fn lock(attrs: &mut Attributes, attr: &str, state: Option<u16>) {
    if state == Some(1) {
        attrs.insert(attr.to_owned(), "1".to_owned());
    }
}

fn push_verifier(attrs: &mut Attributes, attr: &str, state: Option<u16>) {
    if let Some(value) = state.filter(|value| *value != 0) {
        attrs.insert(attr.to_owned(), format!("{value:04X}"));
    }
}

fn update(
    editor: &mut XlsxEditor,
    path: &str,
    element: &str,
    attributes: &Attributes,
    order: &[&str],
) -> Result<()> {
    let xml = part_text(&editor.parts, path)?;
    let updated = upsert_root_child(&xml, element, attributes, &Default::default(), "", order)?;
    editor.set_part_text(path, &updated)
}
