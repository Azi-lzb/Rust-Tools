use std::{collections::BTreeMap, path::Path};

use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};

use crate::{
    biff_records::{list_worksheet_root_records, read_workbook_stream, WorkbookStyles},
    part_text, relationships_part_path, resolve_part_target, sheet_order, upsert_root_child,
    xls_picture_conversion::WorksheetDrawing,
    CellCoord, XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};

#[path = "xls_form_control_caption.rs"]
pub(crate) mod xls_form_control_caption;
#[path = "xls_form_control_layout.rs"]
mod xls_form_control_layout;
#[path = "xls_form_control_modern.rs"]
mod xls_form_control_modern;
#[path = "xls_form_control_source.rs"]
mod xls_form_control_source;
#[path = "xls_form_control_vml.rs"]
mod xls_form_control_vml;
#[path = "xls_form_control_writer.rs"]
mod xls_form_control_writer;

use xls_form_control_layout::{bind_controls, AnchoredControl};
use xls_form_control_modern::{ModernButtonLabel, ModernControl};
use xls_form_control_source::ControlKind;
use xls_form_control_vml::ControlGeometry;
use xls_form_control_writer::{LegacyClientData, LegacyControl, FORM_CONTROL_SHAPE_TYPE};

#[derive(Default)]
pub(crate) struct FormControls {
    sheets: BTreeMap<String, Vec<AnchoredControl>>,
    links: Option<crate::xls_3d_formula::Links>,
    macro_names: Vec<Option<String>>,
    digit_width: u32,
    fonts: Vec<crate::biff_records::FontSpec>,
    default_minor: Option<&'static str>,
    button_prefix: bool,
}

fn word(data: &[u8], p: usize) -> u16 {
    u16::from_le_bytes([data[p], data[p + 1]])
}

fn macro_name(data: &[u8]) -> Option<String> {
    if data.len() < 15 || !matches!(word(data, 0), 0x0000 | 0x000c | 0x038c) || word(data, 8) != 0 {
        return None;
    }
    let count = usize::from(data[3]);
    match data[14] {
        0 => Some(
            data.get(15..15 + count)?
                .iter()
                .copied()
                .map(char::from)
                .collect(),
        ),
        1 => {
            let raw = data.get(15..15 + count * 2)?;
            String::from_utf16(&raw.chunks_exact(2).map(|b| word(b, 0)).collect::<Vec<_>>()).ok()
        }
        _ => None,
    }
}

fn absolute_cell(row: u16, column: u16) -> String {
    format!(
        "\u{24}{}\u{24}{}",
        CellCoord::column_name(u32::from(column) + 1),
        u32::from(row) + 1
    )
}

fn scalar(node: Node<'_, '_>, key: &str) -> Result<f64> {
    let value: f64 = node
        .attribute(key)
        .with_context(|| format!("missing {key}"))?
        .parse()?;
    ensure!(
        value.is_finite() && (0.0..=4096.0).contains(&value),
        "invalid control grid {key}"
    );
    Ok(value)
}

pub(crate) fn geometry_grid(
    doc: &Document<'_>,
    columns: usize,
    rows: usize,
    digit_width: u32,
    button_prefix: bool,
) -> Result<(Vec<u32>, Vec<u32>, Vec<u32>)> {
    let root = doc.root_element();
    let default = root
        .children()
        .find(|n| n.has_tag_name((MAIN_NS, "sheetFormatPr")))
        .context("missing control sheet grid")?;
    let default_row = scalar(default, "defaultRowHeight")? * 4.0 / 3.0;
    let to_prefix = |height: f64| {
        if button_prefix {
            height as u32
        } else {
            height.round() as u32
        }
    };
    let default_column = if default.attribute("defaultColWidth").is_some() {
        Some((scalar(default, "defaultColWidth")? * f64::from(digit_width)).round() as u32)
    } else {
        None
    };
    let mut col = vec![default_column; columns];
    if let Some(records) = root.children().find(|n| n.has_tag_name((MAIN_NS, "cols"))) {
        for record in records
            .children()
            .filter(|n| n.has_tag_name((MAIN_NS, "col")))
        {
            let first: usize = record
                .attribute("min")
                .context("control column min")?
                .parse()?;
            let last: usize = record
                .attribute("max")
                .context("control column max")?
                .parse()?;
            ensure!(first > 0 && first <= last, "invalid control column span");
            if first > columns {
                continue;
            }
            let px = if record.attribute("hidden") == Some("1") {
                0
            } else {
                (scalar(record, "width")? * f64::from(digit_width)).round() as u32
            };
            col[first - 1..last.min(columns)].fill(Some(px));
        }
    }
    let col = col
        .into_iter()
        .collect::<Option<Vec<_>>>()
        .context("missing effective control column width")?;
    let mut row = vec![default_row.round() as u32; rows];
    let mut prefix = vec![to_prefix(default_row); rows];
    let sheet_data = root
        .children()
        .find(|n| n.has_tag_name((MAIN_NS, "sheetData")))
        .context("missing control cell grid")?;
    for record in sheet_data
        .children()
        .filter(|n| n.has_tag_name((MAIN_NS, "row")))
    {
        let index: usize = record
            .attribute("r")
            .context("control row index")?
            .parse()?;
        ensure!(index > 0, "invalid control row index");
        if index > rows {
            continue;
        }
        let height = if record.attribute("hidden") == Some("1") {
            0.0
        } else if record.attribute("ht").is_some() {
            scalar(record, "ht")? * 4.0 / 3.0
        } else {
            default_row
        };
        row[index - 1] = height.round() as u32;
        prefix[index - 1] = to_prefix(height);
    }
    Ok((col, row, prefix))
}

fn checkbox_state(doc: &Document<'_>, address: &str) -> Result<u16> {
    let needle = address.replace('\u{24}', "");
    let cell = doc
        .descendants()
        .find(|n| n.has_tag_name((MAIN_NS, "c")) && n.attribute("r") == Some(&needle))
        .context("checkbox has no bound output cell")?;
    ensure!(
        cell.attribute("t") == Some("b"),
        "unqualified checkbox bound cell type"
    );
    let value = cell
        .children()
        .find(|n| n.has_tag_name((MAIN_NS, "v")))
        .and_then(|n| n.text())
        .context("checkbox has no bound value")?;
    match value {
        "0" => Ok(0),
        "1" => Ok(1),
        _ => anyhow::bail!("invalid checkbox bound Boolean value"),
    }
}

fn note_vml(
    editor: &XlsxEditor,
    worksheet: &str,
    legacy: Node<'_, '_>,
) -> Result<(String, String, u32)> {
    const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const VML: &str = "urn:schemas-microsoft-com:vml";
    const EXCEL: &str = "urn:schemas-microsoft-com:office:excel";
    const OFFICE: &str = "urn:schemas-microsoft-com:office:office";
    let id = legacy
        .attribute((OFFICE_REL_NS, "id"))
        .context("missing legacy drawing relationship")?;
    let relations = part_text(&editor.parts, &relationships_part_path(worksheet))?;
    let relations = Document::parse(&relations)?;
    let root = relations.root_element();
    ensure!(
        root.has_tag_name((PACKAGE, "Relationships")),
        "invalid worksheet relationships"
    );
    let vml_type = format!("{OFFICE_REL_NS}/vmlDrawing");
    let comments_type = format!("{OFFICE_REL_NS}/comments");
    ensure!(
        root.children()
            .filter(|n| n.has_tag_name((PACKAGE, "Relationship"))
                && n.attribute("Type") == Some(&comments_type)
                && n.attribute("TargetMode").is_none())
            .count()
            == 1,
        "legacy drawing has no unique notes relationship"
    );
    let mut drawings = root.children().filter(|n| {
        n.has_tag_name((PACKAGE, "Relationship")) && n.attribute("Type") == Some(&vml_type)
    });
    let relation = drawings.next().context("missing VML relationship")?;
    ensure!(
        drawings.next().is_none()
            && relation.attribute("Id") == Some(id)
            && relation.attribute("TargetMode").is_none(),
        "ambiguous VML relationship"
    );
    let part = resolve_part_target(
        worksheet,
        relation.attribute("Target").context("missing VML target")?,
    )?;
    let vml = part_text(&editor.parts, &part)?;
    let doc = Document::parse(&vml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name("xml")
            && root.lookup_namespace_uri(Some("v")) == Some(VML)
            && root.lookup_namespace_uri(Some("x")) == Some(EXCEL)
            && root.lookup_namespace_uri(Some("o")) == Some(OFFICE),
        "legacy drawing has a different VML namespace context"
    );
    let mut note_count = 0;
    let mut type_count = 0;
    for node in root.children().filter(Node::is_element) {
        if node.has_tag_name((VML, "shape")) {
            ensure!(
                node.attribute("type") == Some("#_x0000_t202")
                    && node
                        .children()
                        .any(|n| n.has_tag_name((EXCEL, "ClientData"))
                            && n.attribute("ObjectType") == Some("Note")),
                "legacy drawing already contains a different shape"
            );
            note_count += 1;
        } else if node.has_tag_name((VML, "shapetype"))
            && node.attribute("id") == Some("_x0000_t202")
        {
            type_count += 1;
        } else {
            ensure!(
                node.has_tag_name((OFFICE, "shapelayout")),
                "unexpected notes VML child"
            );
        }
    }
    ensure!(
        type_count == 1 && note_count != 0,
        "legacy notes VML is incomplete"
    );
    Ok((part, vml, note_count))
}

impl FormControls {
    pub(crate) fn read(path: &Path, styles: Option<&WorkbookStyles>) -> Result<Self> {
        let Some(styles) = styles else {
            return Ok(Self::default());
        };
        let country = crate::xls_xfext_conversion::default_theme_country(styles);
        let stream = read_workbook_stream(path)?;
        let groups = list_worksheet_root_records(&stream)?;
        let Some((_, globals)) = groups.first() else {
            return Ok(Self::default());
        };
        let legal_aid_font: &[u8] = &[
            200, 0, 0, 0, 255, 127, 144, 1, 0, 0, 0, 0, 0, 57, 5, 1, 65, 0, 114, 0, 105, 0, 97, 0,
            108, 0,
        ];
        let button_grid = styles.country_records.as_slice() == [vec![1, 0, 44, 0]]
            && styles
                .theme
                .as_deref()
                .is_some_and(|b| b.len() == 3340 && b[12..16] == [0; 4])
            && globals
                .iter()
                .find(|&&(kind, _, _)| kind == 0x0031)
                .is_some_and(|&(_, at, n)| &stream[at + 4..at + 4 + n] == legal_aid_font);
        if country.is_none() && !button_grid {
            return Ok(Self::default());
        }
        let mut result = Self {
            digit_width: if button_grid || matches!(country, Some(1 | 44)) {
                7
            } else {
                8
            },
            default_minor: crate::xls_xfext_conversion::default_theme_font_names(styles)
                .map(|v| v[1]),
            fonts: styles.fonts.clone(),
            button_prefix: button_grid,
            ..Self::default()
        };
        result.macro_names = globals
            .iter()
            .filter(|&&(kind, _, _)| kind == 0x0018)
            .map(|&(_, at, len)| macro_name(&stream[at + 4..at + 4 + len]))
            .collect();
        for (name, records) in groups.iter().skip(1) {
            match bind_controls(&stream, records, !button_grid) {
                Ok(controls) if !controls.is_empty() => {
                    result.sheets.insert(name.clone(), controls);
                }
                Ok(_) => {}
                Err(error) => eprintln!("form-control-gap sheet={name:?} reason={error:#}"),
            }
        }
        if !result.sheets.is_empty() {
            result.links = Some(crate::xls_3d_formula::globals(&stream)?);
        }
        Ok(result)
    }

    fn write_controls(
        &self,
        sheet: &str,
        xml: &str,
        controls: &[AnchoredControl],
        first_order: u32,
    ) -> Result<(String, Vec<ModernControl>)> {
        let doc = Document::parse(xml)?;
        let cols = controls
            .iter()
            .map(|o| usize::from(o.anchor[5]))
            .max()
            .context("controls missing")?
            + 1;
        let rows = controls
            .iter()
            .map(|o| usize::from(o.anchor[7]))
            .max()
            .context("controls missing")?
            + 1;
        let (columns, rows, prefix) =
            geometry_grid(&doc, cols, rows, self.digit_width, self.button_prefix)?;
        let links = self
            .links
            .as_ref()
            .context("control workbook links missing")?;
        let mut body = String::new();
        let mut modern = Vec::new();
        for (index, control) in controls.iter().enumerate() {
            ensure!(
                control.officeart_shape_type == 201
                    && control.shape_flags == 2560
                    && matches!(control.anchor[0], 0 | 2)
                    && control.description.is_none(),
                "unqualified control drawing properties"
            );
            let g = ControlGeometry::from_grid(control.anchor, &columns, &rows, &prefix)?;
            let props = &control.properties;
            let cmo_flags = match props.kind {
                ControlKind::Button => 16385,
                ControlKind::DropDown { .. } => 8721,
                ControlKind::CheckBox { .. } => 529,
            };
            ensure!(
                props.flags == cmo_flags,
                "unqualified form-control FtCmo flags"
            );
            let address = props
                .link
                .as_ref()
                .map(|link| absolute_cell(link.row, u16::from(link.column)));
            let binding = props
                .macro_binding
                .as_ref()
                .map(|name| {
                    ensure!(
                        links.valid_control_macro_book(usize::from(name.xti)),
                        "unqualified control macro workbook"
                    );
                    self.macro_names
                        .get(usize::try_from(name.name_slot)? - 1)
                        .and_then(|name| name.as_deref())
                        .with_context(|| {
                            format!("unqualified control macro name ordinal {}", name.name_slot)
                        })
                })
                .transpose()?;
            let range;
            let (fallback, data) = match &props.kind {
                ControlKind::Button => {
                    let label = control
                        .caption
                        .as_ref()
                        .context("form button has no caption")?;
                    let font = self
                        .fonts
                        .get(crate::xls_font_conversion::font_index(label.font)?)
                        .context("form button font index")?;
                    let face = if label.font == 0 {
                        self.default_minor.unwrap_or(&font.name)
                    } else {
                        &font.name
                    };
                    (
                        format!("Button {}", props.id),
                        LegacyClientData::Button {
                            text: &label.text,
                            face,
                            twips: (font.height_pt * 20.0).round() as u16,
                            color: if font.color_index == 0x7fff {
                                8
                            } else {
                                font.color_index
                            },
                        },
                    )
                }
                ControlKind::DropDown {
                    choices,
                    selection,
                    item_count: _,
                    increment,
                    scrollbar_width,
                    drop_lines,
                } => {
                    let scope = links.local_worksheet_for_chart(usize::from(choices.xti))?;
                    let quoted = if crate::xls_3d_formula::needs_quote(scope) {
                        format!("'{}'", scope.replace('\'', "''"))
                    } else {
                        scope.to_owned()
                    };
                    range = if let Some([r0, r1, c0, c1]) = choices.bounds {
                        format!(
                            "{quoted}!{}:{}",
                            absolute_cell(r0, c0),
                            absolute_cell(r1, c1)
                        )
                    } else {
                        format!("{quoted}!#REF!")
                    };
                    (
                        format!("Drop Down {}", props.id),
                        LegacyClientData::DropDown {
                            input_range: &range,
                            selection: *selection,
                            increment: *increment,
                            scrollbar_width: *scrollbar_width,
                            drop_lines: *drop_lines,
                        },
                    )
                }
                ControlKind::CheckBox {
                    fallback_state: _,
                    no_three_d,
                } => (
                    format!("Check Box {}", props.id),
                    LegacyClientData::CheckBox {
                        state: checkbox_state(
                            &doc,
                            address.as_deref().context("missing checkbox cell link")?,
                        )?,
                        no_three_d: *no_three_d,
                    },
                ),
            };
            let name = control.name.as_deref().unwrap_or(&fallback);
            LegacyControl {
                name,
                shape_id: control.officeart_shape_id,
                order: first_order + u32::try_from(index)?,
                hidden: control.hidden,
                geometry: &g,
                linked_cell: address.as_deref(),
                size_with_cells: control.anchor[0] == 2,
                macro_name: binding,
                data,
            }
            .write(&mut body)
            .with_context(|| format!("{sheet:?} control at {}", control.object_offset))?;
            if let LegacyClientData::CheckBox { state, no_three_d } = data {
                modern.push(ModernControl {
                    name: name.to_owned(),
                    shape_id: control.officeart_shape_id,
                    object_id: props.id,
                    object_offset: control.object_offset,
                    geometry: g,
                    linked_cell: Some(address.context("missing checkbox cell link")?),
                    size_with_cells: false,
                    label: None,
                    macro_name: binding.map(str::to_owned),
                    state,
                    no_three_d,
                });
            } else if let LegacyClientData::Button {
                text,
                face,
                twips,
                color,
            } = data
            {
                ensure!(
                    matches!(color, 8 | 32),
                    "unqualified form button caption color"
                );
                let label = control.caption.as_ref().context("missing button caption")?;
                modern.push(ModernControl {
                    name: name.to_owned(),
                    shape_id: control.officeart_shape_id,
                    object_id: props.id,
                    object_offset: control.object_offset,
                    geometry: g,
                    linked_cell: None,
                    macro_name: binding.map(str::to_owned),
                    state: 0,
                    no_three_d: false,
                    size_with_cells: control.anchor[0] == 0,
                    label: Some(ModernButtonLabel {
                        text: text.to_owned(),
                        font: face.to_owned(),
                        twips,
                        color,
                        theme_minor: label.font == 0 && self.default_minor.is_some(),
                    }),
                });
            }
        }
        Ok((body, modern))
    }

    pub(crate) fn apply(
        &self,
        editor: &mut XlsxEditor,
        drawings: &BTreeMap<String, WorksheetDrawing>,
    ) -> Result<()> {
        for (index, (name, controls)) in self.sheets.iter().enumerate() {
            let part = editor.sheet(name)?.part.clone();
            let xml = part_text(&editor.parts, &part)?;
            let doc = Document::parse(&xml)?;
            let mut legacy = doc
                .root_element()
                .children()
                .filter(|p| p.has_tag_name((MAIN_NS, "legacyDrawing")));
            let notes = if let Some(drawing) = legacy.next() {
                if legacy.next().is_some() {
                    eprintln!("form-control-gap sheet={name:?} reason=duplicate-legacy-drawing");
                    continue;
                }
                match note_vml(editor, &part, drawing) {
                    Ok(notes) => Some(notes),
                    Err(error) => {
                        eprintln!("form-control-gap sheet={name:?} reason={error:#}");
                        continue;
                    }
                }
            } else {
                None
            };
            let first_order = notes.as_ref().map_or(1, |(_, _, count)| *count);
            let (body, modern) = match self.write_controls(name, &xml, controls, first_order) {
                Ok(body) => body,
                Err(error) => {
                    eprintln!("form-control-gap sheet={name:?} reason={error:#}");
                    continue;
                }
            };
            let updated = if let Some((notes_part, vml, _)) = notes {
                let controls = format!("{FORM_CONTROL_SHAPE_TYPE}{body}");
                let updated = crate::insert_child_ordered(&vml, "xml", &controls, None, &[])?;
                Document::parse(&updated)?;
                editor.set_part_text(&notes_part, &updated)?;
                xml.clone()
            } else {
                let filename = format!("formControls{}.vml", index + 1);
                let target = format!("../drawings/{filename}");
                let drawing = format!(
                    concat!(
                        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" ",
                        "xmlns:x=\"urn:schemas-microsoft-com:office:excel\" ",
                        "xmlns:o=\"urn:schemas-microsoft-com:office:office\">{}{}</xml>"
                    ),
                    FORM_CONTROL_SHAPE_TYPE, body
                );
                let rid =
                    crate::xls_comment_conversion::relation(editor, &part, "vmlDrawing", &target)?;
                let attributes = BTreeMap::from([
                    (
                        "xmlns:r".to_owned(),
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                            .to_owned(),
                    ),
                    ("r:id".to_owned(), rid),
                ]);
                let updated = upsert_root_child(
                    &xml,
                    "legacyDrawing",
                    &attributes,
                    &Default::default(),
                    "",
                    sheet_order(),
                )?;
                crate::xls_comment_conversion::append(
                    editor,
                    &format!("xl/drawings/{filename}"),
                    drawing.into_bytes(),
                )?;
                crate::xls_comment_conversion::content_type(
                    editor,
                    "Default",
                    "Extension",
                    "vml",
                    "application/vnd.openxmlformats-officedocument.vmlDrawing",
                )?;
                updated
            };
            let updated = if modern.is_empty() {
                updated
            } else if doc
                .root_element()
                .children()
                .any(|p| p.has_tag_name((MAIN_NS, "drawing")))
            {
                let merged = drawings
                    .get(name)
                    .context("existing worksheet drawing unavailable for control merge")
                    .and_then(|drawing| {
                        let xml =
                            xls_form_control_modern::mix(editor, &part, &doc, drawing, &modern)?;
                        Ok((drawing.part.as_str(), xml))
                    });
                match merged {
                    Ok(drawing) => xls_form_control_modern::apply(
                        editor,
                        &part,
                        index + 1,
                        &updated,
                        &modern,
                        Some(drawing),
                    )?,
                    Err(error) => {
                        eprintln!("form-control-gap sheet={name:?} reason={error:#}");
                        updated
                    }
                }
            } else {
                xls_form_control_modern::apply(editor, &part, index + 1, &updated, &modern, None)?
            };
            editor.set_part_text(&part, &updated)?;
        }
        Ok(())
    }
}
