//! Worksheet-scoped OOXML Excel notes for the worker's SetComment operation.
use crate::{
    apply_xml_edits, closing_tag_start, decode_xstring, escape_text, parse_cell_range, part_text,
    relationships_part_path, resolve_part_target, rich_string_payload, sheet_order, start_tag_end,
    start_tag_name, update_start_tag, upsert_root_child,
    package_comment_parts::{append, content_type, relation},
    CellCoord, Part, WorksheetAxis, XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::{
    collections::{BTreeMap, BTreeSet},
    ops::Range,
};

const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const COMMENTS_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const VML_TYPE: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";
const V: &str = "urn:schemas-microsoft-com:vml";
const O: &str = "urn:schemas-microsoft-com:office:office";
const X: &str = "urn:schemas-microsoft-com:office:excel";
const CONTENT_TYPES: &str = "[Content_Types].xml";

type Position = (u32, u32);
type Splice = (Range<usize>, String);

struct Links<'a> {
    notes: Node<'a, 'a>,
    vml: Node<'a, 'a>,
    notes_path: String,
    vml_path: String,
}

struct Notes<'a> {
    authors: Node<'a, 'a>,
    author_names: Vec<String>,
    list: Node<'a, 'a>,
    cells: BTreeMap<Position, Node<'a, 'a>>,
}

struct Shapes<'a> {
    doc_root: Node<'a, 'a>,
    blocks: Vec<u32>,
    ids: BTreeSet<u32>,
    cells: BTreeMap<Position, Node<'a, 'a>>,
}

impl XlsxEditor {
    pub(crate) fn read_worker_comments(
        &self,
        sheet: &str,
    ) -> Result<BTreeMap<String, (String, String)>> {
        let part = &self.sheet(sheet)?.part;
        let xml = part_text(&self.parts, part)?;
        let doc = Document::parse(&xml).context("parse note worksheet")?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "worksheet")),
            "expected worksheet XML"
        );
        let legacy = legacy_drawing(root)?;
        let rel_path = relationships_part_path(part);
        let rel_xml = self.note_relationship_xml(&rel_path)?;
        let rel_doc = rel_xml.as_deref().map(Document::parse).transpose()?;
        let Some(links) = note_links(part, legacy, rel_doc.as_ref())? else {
            return Ok(BTreeMap::new());
        };
        self.check_note_ownership(part, &links)?;
        let notes_xml = part_text(&self.parts, &links.notes_path)?;
        let vml_xml = part_text(&self.parts, &links.vml_path)?;
        let notes_doc = Document::parse(&notes_xml).context("parse legacy note part")?;
        let vml_doc = Document::parse(&vml_xml).context("parse legacy note drawing")?;
        let notes = read_notes(&notes_doc)?;
        let shapes = read_shapes(&vml_doc)?;
        check_note_locations(&notes, &shapes)?;
        notes
            .cells
            .into_values()
            .map(|note| {
                let address = note
                    .attribute("ref")
                    .context("note has no cell reference")?;
                let coord = CellCoord::parse(address)?.reference();
                let author = note_author_index(note)?;
                let text = rich_string_payload(unique_child(note, MAIN_NS, "text")?)?;
                Ok((coord, (text, notes.author_names[author].clone())))
            })
            .collect()
    }

    pub(crate) fn set_worker_comment(
        &mut self,
        sheet: &str,
        cell: &str,
        text: Option<&str>,
        author: Option<&str>,
    ) -> Result<()> {
        self.check_delete_signature()?;
        let at = CellCoord::parse(cell)?;
        let routed = self.sheet(sheet)?.part.clone();
        let xml = part_text(&self.parts, &routed)?;
        let doc = Document::parse(&xml).context("parse note worksheet")?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "worksheet")),
            "expected worksheet XML"
        );
        ensure!(
            !root
                .children()
                .any(|node| node.has_tag_name((MAIN_NS, "sheetProtection"))),
            "cannot edit notes on a protected worksheet"
        );
        for area in root
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "mergeCells")))
            .flat_map(|node| node.children())
            .filter(|node| node.has_tag_name((MAIN_NS, "mergeCell")))
        {
            let (first, last) = parse_cell_range(
                area.attribute("ref")
                    .context("merge range has no reference")?,
            )?;
            ensure!(
                !(first.row..=last.row).contains(&at.row)
                    || !(first.col..=last.col).contains(&at.col),
                "cannot edit a note in merged range {}",
                area.attribute("ref").unwrap_or_default()
            );
        }
        let legacy = legacy_drawing(root)?;
        let rel_path = relationships_part_path(&routed);
        let rel_xml = self.note_relationship_xml(&rel_path)?;
        let rel_doc = rel_xml.as_deref().map(Document::parse).transpose()?;
        let links = note_links(&routed, legacy, rel_doc.as_ref())?;
        let author = author.filter(|name| !name.is_empty()).unwrap_or("pytools");
        if let Some(text) = text {
            ensure!(
                text.encode_utf16().count() <= 32_767,
                "note text exceeds the Excel character limit"
            );
        }
        let Some(links) = links else {
            return if let Some(text) = text {
                self.create_worker_note(&routed, &rel_path, at, text, author)
            } else {
                Ok(())
            };
        };
        self.check_note_ownership(&routed, &links)?;
        let notes_xml = part_text(&self.parts, &links.notes_path)?;
        let vml_xml = part_text(&self.parts, &links.vml_path)?;
        let notes_doc = Document::parse(&notes_xml).context("parse legacy note part")?;
        let vml_doc = Document::parse(&vml_xml).context("parse legacy note drawing")?;
        let notes = read_notes(&notes_doc)?;
        let shapes = read_shapes(&vml_doc)?;
        check_note_locations(&notes, &shapes)?;
        let key = (at.row, at.col);
        let note = notes.cells.get(&key).copied();
        match (text, note) {
            (None, None) => Ok(()),
            (None, Some(_)) if notes.cells.len() == 1 => {
                let rel_xml = rel_xml
                    .as_deref()
                    .context("note relationships are missing")?;
                let drawing = legacy.context("note drawing is missing")?;
                let sheet_xml = apply_xml_edits(&xml, vec![(drawing.range(), String::new())]);
                let rel_xml = apply_xml_edits(
                    rel_xml,
                    vec![
                        (links.notes.range(), String::new()),
                        (links.vml.range(), String::new()),
                    ],
                );
                let types = part_text(&self.parts, CONTENT_TYPES)?;
                let changed_types = remove_note_override(&types, &links.notes_path)?;
                self.set_part_text(&routed, &sheet_xml)?;
                self.set_part_text(&rel_path, &rel_xml)?;
                self.set_part_text(CONTENT_TYPES, &changed_types)?;
                self.parts
                    .retain(|p| p.name != links.notes_path && p.name != links.vml_path);
                Ok(())
            }
            (None, Some(note)) => {
                let shape = shapes.cells[&key];
                let notes_xml = apply_xml_edits(&notes_xml, vec![(note.range(), String::new())]);
                let vml_xml = apply_xml_edits(&vml_xml, vec![(shape.range(), String::new())]);
                self.set_part_text(&links.notes_path, &notes_xml)?;
                self.set_part_text(&links.vml_path, &vml_xml)
            }
            (Some(text), maybe_note) => {
                let notes_xml = write_note(&notes_xml, &notes, maybe_note, at, author, text)?;
                let new_vml = if maybe_note.is_none() {
                    let shape_id = shapes.next_id()?;
                    let shape = note_shape(at, shape_id);
                    let edit = append_child(&vml_xml, shapes.doc_root, &shape)?;
                    Some(apply_xml_edits(&vml_xml, vec![edit]))
                } else {
                    None
                };
                self.set_part_text(&links.notes_path, &notes_xml)?;
                if let Some(vml) = new_vml {
                    self.set_part_text(&links.vml_path, &vml)?;
                }
                Ok(())
            }
        }
    }

    fn create_worker_note(
        &mut self,
        sheet_part: &str,
        rel_part: &str,
        at: CellCoord,
        text: &str,
        author: &str,
    ) -> Result<()> {
        let notes = format!(
            "<comments xmlns=\"{MAIN_NS}\"><authors>{}</authors><commentList>{}</commentList></comments>",
            author_markup(author)?,
            note_markup(at, 0, text)?
        );
        let vml = format!(
            "{header}{shape}</xml>",
            header = vml_header(),
            shape = note_shape(at, 1025)
        );
        let (notes_path, vml_path) = (1..=self.parts.len() + 1)
            .map(|id| {
                (
                    format!("xl/comments{id}.xml"),
                    format!("xl/drawings/vmlDrawing{id}.vml"),
                )
            })
            .find(|(comment, vml)| {
                !self.parts.iter().any(|part| {
                    part.name.eq_ignore_ascii_case(comment) || part.name.eq_ignore_ascii_case(vml)
                })
            })
            .context("cannot allocate unique note package parts")?;

        // Existing package services operate on the three touched parts. Run
        // them on a small private copy so failed validation cannot add half of
        // a note, and repeatedly editing a workbook need not clone all sheets.
        let selected = [sheet_part, rel_part, CONTENT_TYPES];
        let mut staged = XlsxEditor {
            source: None,
            parts: self
                .parts
                .iter()
                .filter(|p| selected.contains(&p.name.as_str()))
                .cloned()
                .collect::<Vec<Part>>(),
            workbook_part: self.workbook_part.clone(),
            shared_strings_part: None,
            styles_part: None,
            sheets: Vec::new(),
            dimension_bounds: BTreeMap::new(),
        };
        relation(
            &mut staged,
            sheet_part,
            "comments",
            &format!("/{notes_path}"),
        )?;
        let vml_id = relation(
            &mut staged,
            sheet_part,
            "vmlDrawing",
            &format!("/{vml_path}"),
        )?;
        let xml = part_text(&staged.parts, sheet_part)?;
        let xml = upsert_root_child(
            &xml,
            "legacyDrawing",
            &BTreeMap::from([
                ("xmlns:r".to_owned(), OFFICE_REL_NS.to_owned()),
                ("r:id".to_owned(), vml_id),
            ]),
            &BTreeSet::new(),
            "",
            sheet_order(),
        )?;
        staged.set_part_text(sheet_part, &xml)?;
        append(&mut staged, &notes_path, notes.into_bytes())?;
        append(&mut staged, &vml_path, vml.into_bytes())?;
        content_type(
            &mut staged,
            "Override",
            "PartName",
            &format!("/{notes_path}"),
            COMMENTS_TYPE,
        )?;
        content_type(&mut staged, "Default", "Extension", "vml", VML_TYPE)?;
        for part in staged.parts {
            if let Some(original) = self.parts.iter_mut().find(|p| p.name == part.name) {
                *original = part;
            } else {
                self.parts.push(part);
            }
        }
        Ok(())
    }

    fn note_relationship_xml(&self, path: &str) -> Result<Option<String>> {
        self.parts
            .iter()
            .find(|part| part.name == path)
            .map(|part| Ok(std::str::from_utf8(&part.bytes)?.to_owned()))
            .transpose()
    }

    fn check_note_ownership(&self, sheet_part: &str, links: &Links<'_>) -> Result<()> {
        for other in self.sheets().iter().filter(|s| s.part != sheet_part) {
            let rel = relationships_part_path(&other.part);
            let Some(part) = self.parts.iter().find(|p| p.name == rel) else {
                continue;
            };
            let xml = std::str::from_utf8(&part.bytes)?;
            let doc = Document::parse(xml)?;
            for link in doc.root_element().children().filter(|node| {
                node.has_tag_name((PKG_REL, "Relationship"))
                    && matches!(node.attribute("TargetMode"), None | Some("Internal"))
            }) {
                if let Some(target) = link.attribute("Target") {
                    let resolved = resolve_part_target(&other.part, target)?;
                    ensure!(
                        !resolved.eq_ignore_ascii_case(&links.notes_path)
                            && !resolved.eq_ignore_ascii_case(&links.vml_path),
                        "legacy notes or drawing part has more than one worksheet owner"
                    );
                }
            }
        }
        Ok(())
    }
}

fn legacy_drawing<'a, 'input>(root: Node<'a, 'input>) -> Result<Option<Node<'a, 'input>>> {
    let mut drawings = root
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "legacyDrawing")));
    let legacy = drawings.next();
    ensure!(
        drawings.next().is_none(),
        "multiple worksheet legacy drawings"
    );
    Ok(legacy)
}

fn check_note_locations(notes: &Notes<'_>, shapes: &Shapes<'_>) -> Result<()> {
    ensure!(
        notes.cells.keys().eq(shapes.cells.keys()),
        "legacy drawing shape locations do not match the worksheet notes"
    );
    Ok(())
}

fn note_links<'a>(
    sheet: &str,
    legacy: Option<Node<'_, '_>>,
    doc: Option<&'a Document<'a>>,
) -> Result<Option<Links<'a>>> {
    let mut links = BTreeMap::new();
    let mut notes = None;
    if let Some(doc) = doc {
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((PKG_REL, "Relationships")),
            "unexpected worksheet relationships root"
        );
        for link in root.children().filter(Node::is_element) {
            ensure!(
                link.has_tag_name((PKG_REL, "Relationship")),
                "unknown worksheet relationship element"
            );
            let id = link
                .attribute("Id")
                .context("worksheet relationship has no Id")?;
            ensure!(
                links.insert(id, link).is_none(),
                "duplicate worksheet relationship Id"
            );
            let kind = link
                .attribute("Type")
                .context("worksheet relationship has no type")?;
            let kind_name = kind.rsplit('/').next().unwrap_or_default();
            ensure!(
                !kind_name.to_ascii_lowercase().contains("threadedcomment"),
                "cannot edit legacy notes on a worksheet with threaded comments"
            );
            if kind == format!("{OFFICE_REL_NS}/comments") {
                ensure!(
                    notes.replace(link).is_none(),
                    "multiple worksheet note relationships"
                );
            }
        }
    }
    match (legacy, notes) {
        (None, None) => Ok(None),
        (Some(legacy), Some(notes)) => {
            let id = legacy
                .attribute((OFFICE_REL_NS, "id"))
                .context("legacyDrawing has no Id")?;
            let &vml = links.get(id).context("legacyDrawing has no relationship")?;
            let vml_type = format!("{OFFICE_REL_NS}/vmlDrawing");
            ensure!(
                vml.attribute("Type") == Some(vml_type.as_str()),
                "legacyDrawing does not refer to VML"
            );
            let notes_path = resolve_note_link(sheet, notes)?;
            let vml_path = resolve_note_link(sheet, vml)?;
            ensure!(
                notes_path.to_ascii_lowercase().ends_with(".xml")
                    && vml_path.to_ascii_lowercase().ends_with(".vml"),
                "invalid note package part names"
            );
            for link in links
                .values()
                .copied()
                .filter(|link| *link != notes && *link != vml)
            {
                if matches!(link.attribute("TargetMode"), None | Some("Internal")) {
                    if let Some(target) = link.attribute("Target") {
                        let path = resolve_part_target(sheet, target)?;
                        ensure!(
                            !path.eq_ignore_ascii_case(&notes_path)
                                && !path.eq_ignore_ascii_case(&vml_path),
                            "note or legacy drawing also has a non-note relationship"
                        );
                    }
                }
            }
            Ok(Some(Links {
                notes,
                vml,
                notes_path,
                vml_path,
            }))
        }
        _ => anyhow::bail!("worksheet has a non-note or incomplete legacy drawing"),
    }
}

fn resolve_note_link(sheet: &str, link: Node<'_, '_>) -> Result<String> {
    ensure!(
        matches!(link.attribute("TargetMode"), None | Some("Internal")),
        "external note package part"
    );
    let path = link
        .attribute("Target")
        .context("note relationship has no target")?;
    resolve_part_target(sheet, path)
}

fn read_notes<'a>(doc: &'a Document<'a>) -> Result<Notes<'a>> {
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((MAIN_NS, "comments")),
        "unexpected notes XML root"
    );
    let authors = unique_child(root, MAIN_NS, "authors")?;
    let list = unique_child(root, MAIN_NS, "commentList")?;
    let mut author_names = Vec::new();
    for author in authors.children().filter(Node::is_element) {
        ensure!(
            author.has_tag_name((MAIN_NS, "author")),
            "unknown note author element"
        );
        author_names.push(decode_xstring(author.text().unwrap_or_default())?);
    }
    let mut cells = BTreeMap::new();
    for note in list.children().filter(Node::is_element) {
        ensure!(
            note.has_tag_name((MAIN_NS, "comment")),
            "unknown notes list element"
        );
        let cell = CellCoord::parse(
            note.attribute("ref")
                .context("note has no cell reference")?,
        )?;
        let author = note_author_index(note)?;
        ensure!(author < author_names.len(), "invalid note author index");
        ensure!(
            cells.insert((cell.row, cell.col), note).is_none(),
            "duplicate note at a cell"
        );
    }
    Ok(Notes {
        authors,
        author_names,
        list,
        cells,
    })
}

fn note_author_index(note: Node<'_, '_>) -> Result<usize> {
    Ok(note
        .attribute("authorId")
        .context("note has no author index")?
        .parse()?)
}

fn read_shapes<'a>(doc: &'a Document<'a>) -> Result<Shapes<'a>> {
    let doc_root = doc.root_element();
    ensure!(doc_root.has_tag_name("xml"), "unexpected note VML root");
    let layout = unique_child(doc_root, O, "shapelayout")?;
    let idmap = unique_child(layout, O, "idmap")?;
    let blocks = idmap
        .attribute("data")
        .context("VML idmap has no data")?
        .split(',')
        .map(|part| part.trim().parse::<u32>())
        .collect::<std::result::Result<Vec<_>, _>>()?;
    ensure!(
        !blocks.is_empty() && blocks.iter().all(|&b| b <= u32::MAX / 1024 - 1),
        "opaque or overflowing VML ID block"
    );
    let note_type = unique_child(doc_root, V, "shapetype")?;
    ensure!(
        note_type.attribute("id") == Some("_x0000_t202"),
        "unknown VML note shape type"
    );
    let mut cells = BTreeMap::new();
    let mut ids = BTreeSet::new();
    for shape in doc_root.children().filter(Node::is_element) {
        if shape == layout || shape == note_type {
            continue;
        }
        ensure!(
            shape.has_tag_name((V, "shape")) && shape.attribute("type") == Some("#_x0000_t202"),
            "opaque or mixed-use legacy note drawing"
        );
        let id = shape
            .attribute("id")
            .and_then(|raw| raw.strip_prefix("_x0000_s"))
            .context("non-standard VML note shape Id")?
            .parse::<u32>()?;
        ensure!(
            blocks.contains(&(id / 1024)) && ids.insert(id),
            "duplicate VML note shape ID or opaque ID block"
        );
        let data = unique_child(shape, X, "ClientData")?;
        ensure!(
            data.attribute("ObjectType") == Some("Note"),
            "non-note VML client data"
        );
        let row = vml_index(data, "Row", WorksheetAxis::Rows.limit())?;
        let col = vml_index(data, "Column", WorksheetAxis::Columns.limit())?;
        ensure!(
            cells.insert((row, col), shape).is_none(),
            "duplicate VML note cell location"
        );
    }
    Ok(Shapes {
        doc_root,
        blocks,
        ids,
        cells,
    })
}

impl Shapes<'_> {
    fn next_id(&self) -> Result<u32> {
        self.blocks
            .iter()
            .flat_map(|block| (block * 1024 + 1)..((block + 1) * 1024))
            .find(|id| !self.ids.contains(id))
            .context("legacy drawing note ID blocks are full")
    }
}

fn unique_child<'a>(parent: Node<'a, 'a>, namespace: &str, name: &str) -> Result<Node<'a, 'a>> {
    let mut nodes = parent
        .children()
        .filter(|node| node.has_tag_name((namespace, name)));
    let node = nodes
        .next()
        .with_context(|| format!("missing {name} element in note package"))?;
    ensure!(
        nodes.next().is_none(),
        "duplicate {name} element in note package"
    );
    Ok(node)
}

fn vml_index(data: Node<'_, '_>, name: &str, limit: u32) -> Result<u32> {
    let index: u32 = unique_child(data, X, name)?
        .text()
        .context("missing VML note coordinate")?
        .trim()
        .parse()?;
    ensure!(index < limit, "VML note coordinate outside worksheet grid");
    Ok(index + 1)
}

fn write_note(
    xml: &str,
    notes: &Notes<'_>,
    existing: Option<Node<'_, '_>>,
    at: CellCoord,
    author: &str,
    text: &str,
) -> Result<String> {
    let author_id = notes.author_names.iter().position(|name| name == author);
    let id = author_id.unwrap_or(notes.author_names.len());
    let mut edits = Vec::new();
    if author_id.is_none() {
        edits.push(append_child(xml, notes.authors, &author_markup(author)?)?);
    }
    if let Some(note) = existing {
        let body = unique_child(note, MAIN_NS, "text")?;
        let old_author = note_author_index(note)?;
        if old_author == id && rich_string_payload(body)? == text {
            return Ok(xml.to_owned());
        }
        edits.push((body.range(), text_markup(text)?));
        if old_author != id {
            let first = note.range().start;
            let end = start_tag_end(xml, first)?;
            edits.push((
                first..end,
                update_start_tag(
                    &xml[first..end],
                    &BTreeMap::from([("authorId".to_owned(), id.to_string())]),
                    &BTreeSet::new(),
                )?,
            ));
        }
    } else {
        edits.push(append_child(xml, notes.list, &note_markup(at, id, text)?)?);
    }
    Ok(apply_xml_edits(xml, edits))
}

fn append_child(xml: &str, parent: Node<'_, '_>, markup: &str) -> Result<Splice> {
    let range = parent.range();
    let token = &xml[range.clone()];
    if token.trim_end().ends_with("/>") {
        let token = token.trim_end();
        let name = start_tag_name(token)?;
        return Ok((
            range,
            format!("{}>{markup}</{name}>", &token[..token.len() - 2]),
        ));
    }
    let position = range.start + closing_tag_start(xml, parent)?;
    Ok((position..position, markup.to_owned()))
}

fn remove_note_override(xml: &str, part: &str) -> Result<String> {
    let doc = Document::parse(xml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((CT, "Types")),
        "unexpected package types root"
    );
    let path = format!("/{part}");
    let mut types = root.children().filter(|node| {
        node.has_tag_name((CT, "Override")) && node.attribute("PartName") == Some(&path)
    });
    let found = types.next().context("missing legacy note content type")?;
    ensure!(
        types.next().is_none() && found.attribute("ContentType") == Some(COMMENTS_TYPE),
        "unexpected legacy note content type"
    );
    Ok(apply_xml_edits(xml, vec![(found.range(), String::new())]))
}

fn note_markup(at: CellCoord, author_id: usize, text: &str) -> Result<String> {
    Ok(format!(
        "<comment xmlns=\"{MAIN_NS}\" ref=\"{}\" authorId=\"{author_id}\" shapeId=\"0\">{}</comment>",
        at.reference(),
        text_markup(text)?
    ))
}

fn author_markup(author: &str) -> Result<String> {
    Ok(format!(
        "<author xmlns=\"{MAIN_NS}\">{}</author>",
        escaped_xstring(author)?
    ))
}

fn text_markup(text: &str) -> Result<String> {
    Ok(format!(
        "<text xmlns=\"{MAIN_NS}\"><t xml:space=\"preserve\">{}</t></text>",
        escaped_xstring(text)?
    ))
}

fn escaped_xstring(value: &str) -> Result<String> {
    let mut escaped = String::with_capacity(value.len());
    for (offset, character) in value.char_indices() {
        let segment = &value.as_bytes()[offset..];
        if character == '_'
            && segment.len() >= 7
            && segment[1] == b'x'
            && segment[2..6].iter().all(u8::is_ascii_hexdigit)
            && segment[6] == b'_'
        {
            escaped.push_str("_x005F_");
        } else if character == '\r' {
            escaped.push_str("_x000d_");
        } else {
            ensure!(
                (character >= ' ' || matches!(character, '\n' | '\t'))
                    && !matches!(character, '\u{fffe}' | '\u{ffff}'),
                "invalid XML character in note"
            );
            escaped.push(character);
        }
    }
    Ok(escape_text(&escaped))
}

fn vml_header() -> String {
    format!(
        r#"<xml xmlns:v="{V}" xmlns:o="{O}" xmlns:x="{X}"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>"#
    )
}

fn note_shape(at: CellCoord, id: u32) -> String {
    let row = at.row - 1;
    let column = at.col - 1;
    let top = row.min(WorksheetAxis::Rows.limit() - 6);
    let left = (column + 1).min(WorksheetAxis::Columns.limit() - 4);
    let bottom = top + 4;
    let right = left + 3;
    format!(
        r##"<v:shape xmlns:v="{V}" xmlns:o="{O}" xmlns:x="{X}" id="_x0000_s{id}" type="#_x0000_t202" style="position:absolute;margin-left:0pt;margin-top:0pt;width:108pt;height:59.25pt;z-index:{id};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{left}, 8, {top}, 4, {right}, 8, {bottom}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{column}</x:Column></x:ClientData></v:shape>"##
    )
}
