use crate::biff::{unicode, word};
use crate::office_art::DrawingStream;
use crate::package::{escape_text, SHEET_NS};
use crate::style::StyleRecords;
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::{Format, Note, ObjectMovement, Worksheet};
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

const EXCEL_VML: &str = "urn:schemas-microsoft-com:office:excel";

#[derive(Default)]
pub struct Notes {
    entries: BTreeMap<(u16, u16), CellNote>,
}

struct CellNote {
    author: String,
    text: String,
    visible: bool,
    anchor: [u16; 9],
    font: u16,
    rich_runs: Vec<(String, u16)>,
    rich_xml: Option<String>,
}

impl Notes {
    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }

    pub(super) fn cell_texts(&self) -> BTreeMap<String, String> {
        self.entries
            .iter()
            .map(|(&(row, col), note)| {
                (
                    rust_xlsxwriter::utility::row_col_to_cell(u32::from(row), col),
                    note.text.clone(),
                )
            })
            .collect()
    }

    /// Resolve note text from BIFF object identities when the drawing
    /// container is unusable. No drawing geometry is inferred here.
    pub(super) fn cell_texts_from_biff(
        records: &[(u16, &[u8])],
    ) -> Result<BTreeMap<String, String>> {
        let mut notes = BTreeMap::new();
        for (_, note) in records.iter().filter(|(kind, _)| *kind == 0x001c) {
            ensure!(
                note.len() >= 11 && word(&note[2..]) < 256,
                "invalid BIFF note address"
            );
            let address =
                rust_xlsxwriter::utility::row_col_to_cell(word(note).into(), word(&note[2..]));
            ensure!(
                notes.insert(word(&note[6..]), address).is_none(),
                "duplicate BIFF note object"
            );
        }
        let mut text_by_cell = BTreeMap::new();
        for (index, &(kind, body)) in records.iter().enumerate() {
            if kind != 0x005d || body.len() < 22 || body[..6] != [0x15, 0, 18, 0, 25, 0] {
                continue;
            }
            let Some(address) = notes.remove(&word(&body[6..])) else {
                anyhow::bail!("BIFF comment object has no unique note");
            };
            ensure!(
                records
                    .get(index + 1)
                    .is_some_and(|(kind, marker)| *kind == 0x00ec
                        && *marker == [0, 0, 0x0d, 0xf0, 0, 0, 0, 0]),
                "unsupported BIFF note text boundary: {address}"
            );
            let (runs, formula) = read_text_runs(&records[index + 2..])?;
            ensure!(formula.is_empty(), "linked BIFF note text: {address}");
            let text = runs.into_iter().map(|(text, _)| text).collect::<String>();
            ensure!(
                text_by_cell.insert(address, text).is_none(),
                "duplicate BIFF note address"
            );
        }
        ensure!(notes.is_empty(), "missing BIFF note objects");
        Ok(text_by_cell)
    }

    pub fn read(
        records: &[(u16, &[u8])],
        notices: &mut BTreeSet<&'static str>,
        mut report: impl FnMut(String),
    ) -> Result<Self> {
        let mut by_id = BTreeMap::new();
        let mut ambiguous = BTreeSet::new();
        for (index, &(_, data)) in records
            .iter()
            .enumerate()
            .filter(|(_, (kind, _))| *kind == 0x001c)
        {
            let identity = (|| -> Result<_> {
                ensure!(data.len() >= 11, "truncated BIFF NoteSh");
                let (row, col, flags, id) = (
                    word(data),
                    word(&data[2..]),
                    word(&data[4..]),
                    word(&data[6..]),
                );
                ensure!(
                    col < 256 && flags & !0x018a == 0,
                    "unsupported BIFF NoteSh flags or address"
                );
                let size = usize::from(word(&data[8..]));
                let wide = data[10];
                ensure!(
                    wide <= 1 && size <= 54,
                    "invalid BIFF note author flags or length"
                );
                let end = 11 + size * (usize::from(wide) + 1);
                // Some WPS files omit NoteSh's unused byte or store an empty
                // author. The explicit length still identifies the full author.
                ensure!(
                    data.len() == end || data.len() == end + 1,
                    "invalid BIFF note author length"
                );
                let author = unicode(&data[11..end], size, wide)?;
                ensure!(
                    author.chars().count() <= 52 && !author.contains('\0'),
                    "unsupported BIFF note author"
                );
                Ok((id, ((row, col), flags & 2 != 0, author)))
            })();
            match identity {
                Ok((id, identity)) if !ambiguous.contains(&id) && !by_id.contains_key(&id) => {
                    by_id.insert(id, identity);
                }
                Ok((id, _)) => {
                    by_id.remove(&id);
                    ambiguous.insert(id);
                    report(format!(
                        "BIFF 记录 {index} 的批注对象编号 {id} 重复，已略过"
                    ));
                }
                Err(error) => report(format!("BIFF 记录 {index} 的批注未迁移：{error:#}")),
            }
        }
        if by_id.is_empty() {
            return Ok(Self::default());
        }

        let drawings = DrawingStream::collect(records, 0x00ec);
        let nodes = drawings.nodes().context("parse OfficeArt note stream")?;
        let mut notes = Self::default();
        for shape in nodes
            .iter()
            .filter(|node| node.kind == 0xf002)
            .flat_map(|drawing| drawing.children.iter().filter(|node| node.kind == 0xf003))
            .flat_map(|group| group.children.iter().filter(|node| node.kind == 0xf004))
        {
            if !shape
                .children
                .iter()
                .any(|node| node.kind == 0xf00a && node.instance == 202)
            {
                continue;
            }
            let parsed = (|| -> Result<()> {
                let object_index = drawings.following_record(shape.single(0xf011)?)?;
                let &(kind, object) = records
                    .get(object_index)
                    .context("missing NoteSh Obj record")?;
                ensure!(
                    kind == 0x005d
                        && object.len() >= 22
                        && word(object) == 0x0015
                        && word(&object[2..]) == 18,
                    "invalid BIFF note Obj record"
                );
                if word(&object[4..]) != 25 {
                    return Ok(());
                }
                let id = word(&object[6..]);
                let ((row, col), visible, author) = by_id.remove(&id).with_context(|| {
                    format!("missing or duplicate NoteSh identity for object {id}")
                })?;
                let marker = shape.single(0xf00d)?;
                let text_index = drawings.following_record(marker)?;
                let (runs, formula) =
                    read_text_runs(records.get(text_index..).context("missing comment text")?)?;
                ensure!(
                    formula.is_empty(),
                    "UNSUPPORTED: linked TxO text in this drawing object"
                );
                let font = runs.first().context("missing TxO font")?.1;
                let text = runs.iter().map(|(text, _)| text.as_str()).collect();
                let rich = runs.iter().any(|(_, index)| *index != font);
                let coordinates = shape.single(0xf010)?;
                ensure!(
                    coordinates.version == 0
                        && coordinates.instance == 0
                        && coordinates.payload.len() == 18,
                    "invalid OfficeArt note anchor layout"
                );
                let anchor: [u16; 9] = std::array::from_fn(|i| word(&coordinates.payload[2 * i..]));
                ensure!(
                    matches!(anchor[0], 0 | 2 | 3)
                        && anchor[1] < 256
                        && anchor[5] < 256
                        && anchor[2] <= 1024
                        && anchor[6] <= 1024
                        && anchor[4] <= 256
                        && anchor[8] <= 256
                        && (anchor[1], anchor[2]) <= (anchor[5], anchor[6])
                        && (anchor[3], anchor[4]) <= (anchor[7], anchor[8]),
                    "unsupported OfficeArt note anchor"
                );
                ensure!(
                    !notes.entries.contains_key(&(row, col)),
                    "duplicate note on a cell"
                );
                notes.entries.insert(
                    (row, col),
                    CellNote {
                        author,
                        text,
                        visible,
                        anchor,
                        font,
                        rich_runs: if rich { runs } else { Vec::new() },
                        rich_xml: None,
                    },
                );
                Ok(())
            })();
            if let Err(error) = parsed {
                report(format!("绘图流中的批注未迁移：{error:#}"));
            }
        }
        for (id, ((row, col), _, _)) in by_id {
            let address = rust_xlsxwriter::utility::row_col_to_cell(u32::from(row), col);
            report(format!(
                "{address} 的批注未迁移：未找到对象编号 {id} 的可用绘图锚点"
            ));
        }
        if !notes.is_empty() {
            notices.insert("批注已搬运文字、作者、显示状态和单元格锚点；原批注框外观待验收");
        }
        Ok(notes)
    }

    pub fn fonts(&self) -> impl Iterator<Item = u16> + '_ {
        self.entries.values().map(|note| note.font)
    }

    pub fn prepare_rich_text(&mut self, styles: &StyleRecords<'_>, mut report: impl FnMut(String)) {
        for (&(row, col), note) in &mut self.entries {
            let runs = std::mem::take(&mut note.rich_runs);
            if runs.is_empty() {
                continue;
            }
            let result = (|| -> Result<String> {
                let mut text = String::new();
                for (content, index) in runs {
                    let font = note_run_properties(styles, index)?;
                    let content = escape_text(&content)?;
                    write!(
                        text,
                        r#"<r>{font}<t xml:space="preserve">{content}</t></r>"#
                    )?;
                }
                Ok(text)
            })();
            match result {
                Ok(xml) => note.rich_xml = Some(xml),
                Err(error) => {
                    let cell = rust_xlsxwriter::utility::row_col_to_cell(u32::from(row), col);
                    report(format!(
                        "{cell} 的批注字符格式未完整迁移，已保留批注文字：{error:#}"
                    ));
                }
            }
        }
    }

    pub fn has_rich_text(&self) -> bool {
        self.entries.values().any(|note| note.rich_xml.is_some())
    }

    pub fn rich_text_or_original(&self, xml: String, report: impl FnOnce(anyhow::Error)) -> String {
        match self.restore_rich_text(&xml) {
            Ok(restored) => restored,
            Err(error) => {
                report(error);
                xml
            }
        }
    }

    fn restore_rich_text(&self, xml: &str) -> Result<String> {
        let pending: BTreeMap<_, _> = self
            .entries
            .iter()
            .filter_map(|(&(row, col), note)| {
                note.rich_xml.as_deref().map(|markup| {
                    (
                        rust_xlsxwriter::utility::row_col_to_cell(u32::from(row), col),
                        markup,
                    )
                })
            })
            .collect();
        let document = Document::parse(xml)?;
        let mut edits = Vec::new();
        let mut seen = BTreeSet::new();
        for note in document
            .descendants()
            .filter(|node| node.has_tag_name((SHEET_NS, "comment")))
        {
            let Some(cell) = note.attribute("ref") else {
                continue;
            };
            let Some(markup) = pending.get(cell) else {
                continue;
            };
            ensure!(seen.insert(cell), "duplicate OOXML legacy note reference");
            let text = note
                .children()
                .find(|node| node.has_tag_name((SHEET_NS, "text")))
                .context("missing note text element")?;
            edits.push((text.range(), format!("<text>{markup}</text>")));
        }
        ensure!(
            seen.len() == pending.len(),
            "missing rich note in workbook comments"
        );
        let mut result = xml.to_owned();
        edits.sort_by_key(|(range, _)| range.start);
        for (range, value) in edits.into_iter().rev() {
            result.replace_range(range, &value);
        }
        Document::parse(&result).context("validating restored rich note text")?;
        Ok(result)
    }

    pub fn apply(&self, sheet: &mut Worksheet, fonts: &BTreeMap<u16, Format>) -> Result<()> {
        for (&(row, col), note) in &self.entries {
            let movement = match note.anchor[0] {
                0 => ObjectMovement::MoveAndSizeWithCells,
                2 => ObjectMovement::MoveButDontSizeWithCells,
                _ => ObjectMovement::DontMoveOrSizeWithCells,
            };
            let format = fonts
                .get(&note.font)
                .context("missing BIFF note font")?
                .clone();
            let cell_note = Note::new(&note.text)
                .set_author(&note.author)
                .add_author_prefix(false)
                .set_visible(note.visible)
                .set_format(format)
                .set_object_movement(movement);
            sheet.insert_note(u32::from(row), col, &cell_note)?;
        }
        Ok(())
    }

    pub fn restore_anchors(&self, xml: &str, layout: &crate::layout::Layout) -> Result<String> {
        let document = Document::parse(xml)?;
        let mut edits = Vec::new();
        let mut seen = BTreeSet::new();
        for data in document.descendants().filter(|n| {
            n.has_tag_name((EXCEL_VML, "ClientData")) && n.attribute("ObjectType") == Some("Note")
        }) {
            let child = |name| {
                data.children()
                    .find(|node| node.has_tag_name((EXCEL_VML, name)))
                    .with_context(|| format!("missing VML note {name}"))
            };
            let number = |name| -> Result<u16> {
                Ok(child(name)?
                    .text()
                    .context("missing note cell coordinate")?
                    .parse()?)
            };
            let position = (number("Row")?, number("Column")?);
            let original = self
                .entries
                .get(&position)
                .context("unexpected VML note cell coordinate")?;
            ensure!(seen.insert(position), "repeated VML note cell coordinate");
            let anchor = child("Anchor")?
                .children()
                .find(|node| node.is_text())
                .context("missing VML anchor contents")?;
            let replacement = layout
                .note_vml_anchor_coordinates(original.anchor)?
                .iter()
                .map(u16::to_string)
                .collect::<Vec<_>>()
                .join(", ");
            edits.push((anchor.range(), replacement));
        }
        ensure!(
            seen.len() == self.entries.len(),
            "missing source note in VML output"
        );
        let mut updated = xml.to_owned();
        edits.sort_by_key(|(range, _)| range.start);
        for (range, value) in edits.into_iter().rev() {
            updated.replace_range(range, &value);
        }
        Document::parse(&updated).context("validating restored note anchor geometry")?;
        Ok(updated)
    }
}

fn note_run_properties(styles: &StyleRecords<'_>, index: u16) -> Result<String> {
    ensure!(index != 4, "reserved BIFF font index");
    let data = styles.indexed_font_record(index)?;
    let name = escape_text(&unicode(&data[16..], usize::from(data[14]), data[15])?)?
        .replace('"', "&quot;");
    let mut xml = format!(
        r#"<rPr><rFont val="{name}"/><charset val="{}"/><family val="{}"/>"#,
        data[12], data[11]
    );
    for (enabled, tag) in [
        (word(&data[6..]) >= 700, "b"),
        (data[2] & 2 != 0, "i"),
        (data[2] & 8 != 0, "strike"),
    ] {
        if enabled {
            write!(xml, "<{tag}/>")?;
        }
    }
    if let Some(rgb) = styles.indexed_rgb(u32::from(word(&data[4..]))) {
        write!(xml, r#"<color rgb="FF{rgb:06X}"/>"#)?;
    } else if word(&data[4..]) == 65 {
        xml.push_str(r#"<color rgb="FFFFFFFF"/>"#);
    } else {
        xml.push_str(r#"<color auto="1"/>"#);
    }
    let size = f64::from(word(data)) / 20.0;
    ensure!(size > 0.0, "invalid BIFF note font size");
    write!(xml, r#"<sz val="{size}"/>"#)?;
    if let Some(underline) = match data[10] {
        1 => Some("single"),
        2 => Some("double"),
        0x21 => Some("singleAccounting"),
        0x22 => Some("doubleAccounting"),
        _ => None,
    } {
        write!(xml, r#"<u val="{underline}"/>"#)?;
    }
    if let Some(script) = match word(&data[8..]) {
        1 => Some("superscript"),
        2 => Some("subscript"),
        _ => None,
    } {
        write!(xml, r#"<vertAlign val="{script}"/>"#)?;
    }
    xml.push_str("</rPr>");
    Ok(xml)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn restore_anchors_converts_biff_fraction_offsets_for_vml() -> Result<()> {
        let notes = Notes {
            entries: BTreeMap::from([(
                (0, 5),
                CellNote {
                    author: "Author".into(),
                    text: "note".into(),
                    visible: false,
                    anchor: [0, 6, 213, 0, 27, 7, 1010, 6, 67],
                    font: 0,
                    rich_runs: Vec::new(),
                    rich_xml: None,
                },
            )]),
        };
        let mut layout = crate::layout::Layout::default();
        let mut notices = BTreeSet::new();
        layout.read(0x0055, &8_u16.to_le_bytes(), &mut notices, true)?;
        layout.read(0x0225, &[0, 0, 0x1d, 0x01], &mut notices, true)?;
        let xml = format!(
            r#"<xml xmlns:x="{EXCEL_VML}"><x:ClientData ObjectType="Note"><x:Anchor>6, 213, 0, 27, 7, 1010, 6, 67</x:Anchor><x:Row>0</x:Row><x:Column>5</x:Column></x:ClientData></xml>"#
        );

        let updated = notes.restore_anchors(&xml, &layout)?;
        assert!(updated.contains("<x:Anchor>6, 15, 0, 2, 7, 71, 6, 5</x:Anchor>"));
        Ok(())
    }

    #[test]
    fn rich_note_failure_keeps_the_generated_comments_part() {
        let notes = Notes {
            entries: BTreeMap::from([(
                (0, 0),
                CellNote {
                    author: "Author".into(),
                    text: "original".into(),
                    visible: false,
                    anchor: [0; 9],
                    font: 0,
                    rich_runs: Vec::new(),
                    rich_xml: Some("<r><t>original</t></r>".into()),
                },
            )]),
        };
        let original = format!(
            r#"<comments xmlns="{SHEET_NS}"><commentList><comment ref="B1" authorId="0"><text><t>other</t></text></comment></commentList></comments>"#
        );
        let mut warning = None;
        let saved = notes.rich_text_or_original(original.clone(), |error| warning = Some(error));
        assert_eq!(saved, original);
        assert!(warning.is_some_and(|error| error.to_string().contains("missing rich note")));
    }
}

pub(crate) fn read_text(records: &[(u16, &[u8])]) -> Result<(String, u16, bool)> {
    let (runs, formula) = read_text_runs(records)?;
    ensure!(
        formula.is_empty(),
        "UNSUPPORTED: linked TxO text in this drawing object"
    );
    let font = runs.first().context("missing TxO font")?.1;
    let rich = runs.iter().any(|(_, index)| *index != font);
    let text = runs.into_iter().map(|(part, _)| part).collect::<String>();
    Ok((text, font, rich))
}

pub(crate) fn read_text_runs<'a>(
    records: &[(u16, &'a [u8])],
) -> Result<(Vec<(String, u16)>, &'a [u8])> {
    let &(kind, data) = records.first().context("missing TxO")?;
    ensure!(kind == 0x01b6 && data.len() >= 18, "invalid TxO header");
    let formula = &data[18..];
    ensure!(
        formula.len() == usize::from(word(&data[16..])) && formula.len() % 2 == 0,
        "invalid TxO object formula length"
    );
    let tokens = if formula.is_empty() {
        formula
    } else {
        ensure!(formula.len() >= 8, "truncated TxO object formula");
        let size = usize::from(word(formula) & 0x7fff);
        ensure!(
            size != 0 && (6 + size).next_multiple_of(2) == formula.len(),
            "invalid TxO formula tokens or padding"
        );
        &formula[6..6 + size]
    };
    let length = usize::from(word(&data[10..]));
    let run_size = usize::from(word(&data[12..]));
    if length == 0 {
        ensure!(run_size == 0, "invalid empty TxO formatting");
        return Ok((vec![(String::new(), word(&data[14..]))], tokens));
    }
    ensure!(
        run_size >= 16 && run_size % 8 == 0,
        "invalid TxO formatting extent"
    );
    let mut text = Vec::<u16>::with_capacity(length);
    let mut continuations = records[1..].iter();
    while text.len() < length {
        let &(kind, data) = continuations
            .next()
            .context("missing TxO text continuation")?;
        let (&wide, body) = data.split_first().context("empty TxO text continuation")?;
        ensure!(
            kind == 0x003c && wide <= 1 && !body.is_empty(),
            "invalid TxO text continuation"
        );
        if wide == 1 {
            ensure!(body.len() % 2 == 0, "invalid TxO UTF-16 extent");
            text.extend(body.chunks_exact(2).map(word));
        } else {
            text.extend(body.iter().copied().map(u16::from));
        }
        ensure!(text.len() <= length, "TxO text exceeds its declared length");
    }
    let mut formatting = Vec::with_capacity(run_size);
    while formatting.len() < run_size {
        let &(kind, data) = continuations
            .next()
            .context("missing TxO formatting continuation")?;
        ensure!(
            kind == 0x003c && !data.is_empty() && formatting.len() + data.len() <= run_size,
            "invalid TxO formatting continuation"
        );
        formatting.extend_from_slice(data);
    }
    ensure!(
        usize::from(word(&formatting[run_size - 8..])) == length,
        "invalid TxO final run marker"
    );
    let mut runs = Vec::with_capacity(run_size / 8 - 1);
    let mut prior = None;
    for run in formatting[..run_size - 8].chunks_exact(8) {
        let at = usize::from(word(run));
        ensure!(
            at < length && prior.map_or(at == 0, |(previous, _)| previous < at),
            "invalid TxO style run index"
        );
        if let Some((start, font)) = prior.replace((at, word(&run[2..]))) {
            runs.push((
                String::from_utf16(&text[start..at]).context("invalid TxO UTF-16 run boundary")?,
                font,
            ));
        }
    }
    let (start, font) = prior.context("missing TxO font")?;
    runs.push((
        String::from_utf16(&text[start..]).context("invalid TxO final UTF-16 run")?,
        font,
    ));
    Ok((runs, tokens))
}
