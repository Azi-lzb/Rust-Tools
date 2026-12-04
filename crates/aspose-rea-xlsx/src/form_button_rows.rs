//! Apply a whole-row translation to the three representations of a form button.

use super::{
    apply_xml_edits, direct_child, formula_refs, internal_relationship_target, part_text,
    range_edit::{Rectangle, Transfer},
    AxisShift, CellCoord, Part, WorksheetAxis, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const GRAPHICS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const COMPAT: &str = "http://schemas.microsoft.com/office/drawing/2010/main";
const VML: &str = "urn:schemas-microsoft-com:vml";
const EXCEL: &str = "urn:schemas-microsoft-com:office:excel";
const OFFICE: &str = "urn:schemas-microsoft-com:office:office";
const PACKAGE_LINKS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const MARKUP_COMPAT: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

struct Button<'a, 'input> {
    rows: [Node<'a, 'input>; 2],
    cols: [u32; 2],
    macro_name: &'a str,
}

pub(super) struct PlannedButtons {
    pub worksheet_xml: String,
    pub drawing_xml: (String, String),
    pub vml_xml: (String, String),
}

pub(super) fn plan_foreign_controls(
    parts: &[Part],
    sheet_part: &str,
    worksheet: &str,
    root: Node<'_, '_>,
    owner: &str,
    target: &str,
    shift: AxisShift,
) -> Result<PlannedButtons> {
    ensure!(
        owner != target,
        "foreign control plan cannot move an anchor"
    );
    plan_foreign_bindings(parts, sheet_part, worksheet, root, |value| {
        control_reference(value, |reference| {
            formula_refs::rewrite_formula(reference, Some(owner), target, shift)
        })
    })
}

pub(super) fn verify_foreign_move_controls(
    parts: &[Part],
    sheet_part: &str,
    worksheet: &str,
    root: Node<'_, '_>,
    owner: &str,
    target: &str,
    transfer: Transfer,
) -> Result<()> {
    ensure!(
        owner != target,
        "foreign range move cannot move a control anchor"
    );
    plan_foreign_bindings(parts, sheet_part, worksheet, root, |value| {
        let revised = control_reference(value, |reference| {
            formula_refs::rewrite_moved_range(reference, Some(owner), target, transfer)
        })?;
        ensure!(
            revised == value,
            "range move affects a foreign control binding"
        );
        Ok(revised)
    })?;
    Ok(())
}

fn plan_foreign_bindings(
    parts: &[Part],
    sheet_part: &str,
    worksheet: &str,
    root: Node<'_, '_>,
    binding: impl Fn(&str) -> Result<String>,
) -> Result<PlannedButtons> {
    let resolve = |element: Node<'_, '_>, kind| {
        let id = element
            .attribute((PACKAGE_LINKS, "id"))
            .context("form relationship missing")?;
        internal_relationship_target(parts, sheet_part, id, &format!("{PACKAGE_LINKS}/{kind}"))
    };
    let drawing_part = resolve(unique(root, MAIN_NS, "drawing")?, "drawing")?;
    let vml_part = resolve(unique(root, MAIN_NS, "legacyDrawing")?, "vmlDrawing")?;
    let drawings = part_text(parts, &drawing_part)?;
    let legacy = part_text(parts, &vml_part)?;
    let modern = Document::parse(&drawings).context("parse foreign form drawing")?;
    let vml = Document::parse(&legacy).context("parse foreign VML")?;
    let mut worksheet_ids = BTreeSet::new();
    let mut modern_ids = BTreeSet::new();
    let mut legacy_ids = BTreeSet::new();
    let mut edits = Vec::new();
    let containers = root
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "controls")))
        .collect::<Vec<_>>();
    let &[container] = containers.as_slice() else {
        anyhow::bail!("unsupported worksheet control owners")
    };
    ensure!(
        container.ancestors().any(|node| node.parent() == Some(root)
            && node.has_tag_name((MARKUP_COMPAT, "AlternateContent"))),
        "unsupported worksheet control container"
    );
    for control in root
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "control")))
    {
        ensure!(
            control.ancestors().any(|node| node == container),
            "foreign control outside its container"
        );
        let id = control
            .attribute("shapeId")
            .context("control has no shape ID")?
            .parse::<u32>()?;
        ensure!(worksheet_ids.insert(id), "duplicate control shape ID");
        let props = unique(control, MAIN_NS, "controlPr")?;
        for attr in props.attributes() {
            match attr.name() {
                "linkedCell" | "listFillRange" => ensure!(
                    binding(attr.value())? == attr.value(),
                    "worksheet control binding is affected"
                ),
                "macro" => controlled_macro(attr.value())?,
                "defaultSize" | "print" | "autoLine" | "autoPict" => (),
                _ => anyhow::bail!("worksheet control property is not recognized"),
            }
        }
        let prop = part_text(parts, &resolve(control, "ctrlProp")?)?;
        let prop_doc = Document::parse(&prop)?;
        let p = prop_doc.root_element();
        ensure!(
            p.has_tag_name((X14, "formControlPr"))
                && matches!(
                    p.attribute("objectType"),
                    Some("Button" | "CheckBox" | "Drop")
                )
                && !p.children().any(|child| child.is_element()),
            "unsupported foreign control property part"
        );
        for attr in p.attributes() {
            match attr.name() {
                "fmlaLink" | "fmlaRange" => ensure!(
                    binding(attr.value())? == attr.value(),
                    "control property binding is affected"
                ),
                "objectType" | "lockText" | "noThreeD" | "checked" => (),
                _ => anyhow::bail!("foreign control property is not recognized"),
            }
        }
    }

    let book_drawing = modern.root_element();
    ensure!(
        book_drawing.has_tag_name((DRAWING, "wsDr")),
        "unsupported foreign form drawing root"
    );
    for compatible in book_drawing
        .children()
        .filter(|node| node.has_tag_name((MARKUP_COMPAT, "AlternateContent")))
    {
        let choice = unique(compatible, MARKUP_COMPAT, "Choice")?;
        let anchor = unique(choice, DRAWING, "twoCellAnchor")?;
        let shape = unique(anchor, DRAWING, "sp")?;
        ensure!(
            compatible.children().filter(Node::is_element).count() == 1
                && choice.children().filter(Node::is_element).count() == 1
                && anchor.children().filter(Node::is_element).count() == 4
                && !shape
                    .descendants()
                    .filter(Node::is_element)
                    .any(|node| matches!(
                        node.tag_name().name(),
                        "hlinkClick" | "hlinkHover" | "AlternateContent" | "fld"
                    ) || node
                        .attributes()
                        .any(|attr| attr.namespace() == Some(PACKAGE_LINKS)))
                && shape.attributes().all(|attr| attr.name() == "macro"),
            "unsupported references in foreign form drawing"
        );
        if let Some(value) = shape.attribute("macro") {
            controlled_macro(value)?;
        }
        position(anchor, DRAWING)?;
        let mut ids = shape
            .descendants()
            .filter(|node| node.has_tag_name((COMPAT, "compatExt")));
        let id = compat_id(ids.next().and_then(|node| node.attribute("spid")))?;
        ensure!(
            ids.next().is_none() && modern_ids.insert(id),
            "ambiguous foreign form drawing ID"
        );
    }

    ensure!(
        vml.root_element().has_tag_name("xml"),
        "unsupported foreign VML root"
    );
    for node in vml.root_element().children().filter(Node::is_element) {
        if node.has_tag_name((VML, "shapetype")) || node.has_tag_name((OFFICE, "shapelayout")) {
            continue;
        }
        ensure!(
            node.has_tag_name((VML, "shape")),
            "unexpected foreign VML object"
        );
        let client = unique(node, EXCEL, "ClientData")?;
        match client.attribute("ObjectType") {
            Some("Note") => ensure!(
                node.attribute((OFFICE, "spid")).is_none(),
                "ambiguous note shape ID"
            ),
            Some("Button" | "Checkbox" | "Drop") => {
                let id = compat_id(node.attribute((OFFICE, "spid")))?;
                ensure!(
                    legacy_ids.insert(id),
                    "duplicate foreign VML control identity"
                );
            }
            _ => anyhow::bail!("unsupported foreign VML client type"),
        }
        ensure!(
            !node
                .descendants()
                .filter(Node::is_element)
                .any(|child| child
                    .attributes()
                    .any(|attr| matches!(attr.name(), "href" | "relid" | "src")))
                && node.children().filter(Node::is_element).all(|child| child
                    .has_tag_name((EXCEL, "ClientData"))
                    || (child.tag_name().namespace() == Some(VML)
                        && matches!(
                            child.tag_name().name(),
                            "fill" | "shadow" | "path" | "textbox" | "stroke"
                        ))),
            "foreign VML object contains unknown content"
        );
        for field in client.children().filter(Node::is_element) {
            ensure!(
                field.tag_name().namespace() == Some(EXCEL),
                "unknown VML client field namespace"
            );
            match field.tag_name().name() {
                "FmlaLink" | "FmlaRange" => {
                    let value = field.text().context("empty VML control binding")?;
                    let adjusted = binding(value)?;
                    if adjusted != value {
                        edits.push(text_edit(field, super::escape_text(&adjusted))?);
                    }
                }
                "FmlaMacro" => controlled_macro(field.text().context("empty control macro name")?)?,
                "Anchor" | "AutoFill" | "AutoLine" | "Checked" | "Column" | "DropLines"
                | "DropStyle" | "Dx" | "Inc" | "LCT" | "MoveWithCells" | "NoThreeD"
                | "NoThreeD2" | "PrintObject" | "Row" | "Sel" | "SizeWithCells" | "TextHAlign"
                | "TextVAlign" => (),
                _ => anyhow::bail!("unrecognized VML client field {}", field.tag_name().name()),
            }
        }
    }
    ensure!(
        !worksheet_ids.is_empty()
            && worksheet_ids == modern_ids
            && worksheet_ids.is_subset(&legacy_ids),
        "foreign form representations disagree"
    );
    Ok(PlannedButtons {
        worksheet_xml: worksheet.to_owned(),
        drawing_xml: (drawing_part, drawings),
        vml_xml: (vml_part, apply_xml_edits(&legacy, edits)),
    })
}

fn unique<'a, 'input>(
    root: Node<'a, 'input>,
    namespace: &str,
    name: &str,
) -> Result<Node<'a, 'input>> {
    let mut matches = root
        .children()
        .filter(|node| node.has_tag_name((namespace, name)));
    let element = matches.next().with_context(|| format!("missing {name}"))?;
    ensure!(matches.next().is_none(), "duplicate {name}");
    Ok(element)
}

fn controlled_macro(value: &str) -> Result<()> {
    ensure!(
        value
            .strip_prefix("[0]!")
            .is_some_and(|name| !name.is_empty()
                && name
                    .bytes()
                    .all(|byte| byte.is_ascii_alphanumeric() || byte == b'_')),
        "unsupported control macro name"
    );
    Ok(())
}

fn control_reference(value: &str, rewrite: impl FnOnce(&str) -> Result<String>) -> Result<String> {
    let reference = value.trim();
    if reference == "#REF!"
        || reference
            .strip_suffix("!#REF!")
            .is_some_and(simple_sheet_name)
    {
        return Ok(value.to_owned());
    }
    let area = if let Some((qualifier, area)) = reference.rsplit_once('!') {
        ensure!(
            simple_sheet_name(qualifier),
            "unsupported control worksheet qualifier"
        );
        area
    } else {
        reference
    };
    let (first, last) = area.split_once(':').unwrap_or((area, area));
    CellCoord::parse(first).context("unsupported control binding start")?;
    CellCoord::parse(last).context("unsupported control binding end")?;
    rewrite(reference)
}

fn simple_sheet_name(name: &str) -> bool {
    !name.is_empty()
        && name
            .bytes()
            .all(|byte| byte.is_ascii_alphanumeric() || byte == b'_')
}

pub(super) fn plan(
    parts: &[Part],
    sheet: &str,
    worksheet: &str,
    root: Node<'_, '_>,
    shift: Option<AxisShift>,
) -> Result<PlannedButtons> {
    let resolve = |element: Node<'_, '_>, kind| {
        let id = element
            .attribute((PACKAGE_LINKS, "id"))
            .context("form object relationship missing")?;
        internal_relationship_target(parts, sheet, id, &format!("{PACKAGE_LINKS}/{kind}"))
    };
    let drawing = direct_child(root, "drawing").context("button drawing missing")?;
    let legacy = direct_child(root, "legacyDrawing").context("button VML missing")?;
    ensure!(
        root.descendants()
            .filter(|node| node.has_tag_name("legacyDrawing"))
            .count()
            == 1
            && legacy.has_tag_name((MAIN_NS, "legacyDrawing")),
        "ambiguous worksheet VML owner"
    );
    let mut containers = root
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "controls")));
    let controls = containers
        .next()
        .context("worksheet button container missing")?;
    ensure!(
        containers.next().is_none()
            && controls.ancestors().any(|node| node.parent() == Some(root)
                && node.has_tag_name((MARKUP_COMPAT, "AlternateContent"))),
        "unsupported worksheet button container"
    );
    let drawing_part = resolve(drawing, "drawing")?;
    let legacy_part = resolve(legacy, "vmlDrawing")?;
    for control in root
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "control")))
    {
        ensure!(
            control.ancestors().any(|node| node == controls),
            "control is outside the worksheet button container"
        );
        let part = resolve(control, "ctrlProp")?;
        let xml = part_text(parts, &part)?;
        let properties = Document::parse(&xml)?;
        let root = properties.root_element();
        ensure!(
            root.has_tag_name((X14, "formControlPr"))
                && root.attribute("objectType") == Some("Button")
                && !root.children().any(|node| node.is_element())
                && root
                    .attributes()
                    .all(|field| matches!(field.name(), "objectType" | "lockText")),
            "only basic unlinked button properties can be preserved"
        );
    }
    let drawing = part_text(parts, &drawing_part)?;
    let legacy = part_text(parts, &legacy_part)?;
    let (worksheet_xml, drawing_xml, vml_xml) = move_buttons(worksheet, &drawing, &legacy, shift)?;
    Ok(PlannedButtons {
        worksheet_xml,
        drawing_xml: (drawing_part, drawing_xml),
        vml_xml: (legacy_part, vml_xml),
    })
}

fn move_buttons(
    worksheet: &str,
    drawing: &str,
    legacy: &str,
    shift: Option<AxisShift>,
) -> Result<(String, String, String)> {
    ensure!(
        shift.is_none_or(|edit| edit.axis == WorksheetAxis::Rows),
        "button movement currently requires a row edit"
    );
    let sheet = Document::parse(worksheet).context("parse worksheet control anchors")?;
    let modern = Document::parse(drawing).context("parse modern button anchors")?;
    let vml = Document::parse(legacy).context("parse VML button anchors")?;
    let pixels = shift
        .map(|edit| {
            if edit.inserting {
                Ok(i64::from(inserted_pixels(sheet.root_element(), edit)?))
            } else {
                super::picture_row_delete::deleted_pixels(sheet.root_element(), edit)
                    .map(|pixels| -pixels)
            }
        })
        .transpose()?
        .unwrap_or(0);
    ensure!(
        modern.root_element().has_tag_name((DRAWING, "wsDr"))
            && vml.root_element().has_tag_name("xml")
            && vml
                .root_element()
                .children()
                .filter(Node::is_element)
                .all(|node| {
                    node.has_tag_name((VML, "shape")) || node.has_tag_name((VML, "shapetype"))
                }),
        "unsupported mixed form or drawing part"
    );
    let mut worksheet_edits = Vec::new();
    let mut drawing_edits = Vec::new();
    let mut legacy_edits = Vec::new();
    let mut controls = BTreeMap::new();
    for control in sheet
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "control")))
    {
        let id = control
            .attribute("shapeId")
            .context("worksheet control has no shape ID")?
            .parse::<u32>()?;
        let properties = direct_child(control, "controlPr").context("button properties missing")?;
        let macro_name = properties
            .attribute("macro")
            .context("button has no macro name")?;
        ensure!(
            properties.attribute("linkedCell").is_none()
                && properties.attribute("listFillRange").is_none()
                && properties.attributes().all(|field| matches!(
                    field.name(),
                    "defaultSize" | "autoLine" | "autoPict" | "print" | "macro"
                )),
            "linked form button is unsupported"
        );
        let anchor =
            direct_child(properties, "anchor").context("button worksheet anchor missing")?;
        ensure!(
            anchor.attribute("moveWithCells") == Some("1")
                && anchor.attribute("sizeWithCells") == Some("1"),
            "unsupported button positioning policy"
        );
        let (rows, cols) = position(anchor, MAIN_NS)?;
        ensure!(
            controls
                .insert(
                    id,
                    Button {
                        rows,
                        cols,
                        macro_name
                    }
                )
                .is_none(),
            "duplicate worksheet button"
        );
    }
    ensure!(!controls.is_empty(), "no worksheet form buttons");
    let mut drawings = BTreeMap::new();
    for compat in modern
        .descendants()
        .filter(|node| node.has_tag_name((COMPAT, "compatExt")))
    {
        let id = compat_id(compat.attribute("spid"))?;
        let shape = compat
            .ancestors()
            .find(|node| node.has_tag_name((DRAWING, "sp")))
            .context("button shape missing")?;
        let anchor = shape
            .parent()
            .filter(|node| node.has_tag_name((DRAWING, "twoCellAnchor")))
            .context("button has no modern anchor")?;
        ensure!(
            anchor.attribute("editAs").is_none(),
            "unsupported modern button positioning"
        );
        let choice = anchor
            .parent()
            .filter(|node| node.has_tag_name((MARKUP_COMPAT, "Choice")))
            .context("button choice missing")?;
        let wrapper = choice
            .parent()
            .filter(|node| node.has_tag_name((MARKUP_COMPAT, "AlternateContent")))
            .context("button wrapper missing")?;
        ensure!(
            wrapper.parent() == Some(modern.root_element())
                && wrapper.children().filter(Node::is_element).count() == 1
                && choice.children().filter(Node::is_element).count() == 1,
            "unsupported button compatibility choices"
        );
        ensure!(
            drawings.insert(id, (anchor, shape)).is_none(),
            "duplicate modern button"
        );
    }
    ensure!(
        modern
            .root_element()
            .children()
            .filter(|node| node.has_tag_name((MARKUP_COMPAT, "AlternateContent")))
            .count()
            == drawings.len(),
        "mixed compatibility drawing is unsupported"
    );
    let mut shapes = BTreeMap::new();
    for shape in vml
        .root_element()
        .children()
        .filter(|n| n.has_tag_name((VML, "shape")))
    {
        let id = compat_id(shape.attribute((OFFICE, "spid")))?;
        ensure!(shapes.insert(id, shape).is_none(), "duplicate VML button");
    }
    ensure!(
        controls.keys().eq(drawings.keys()) && controls.keys().eq(shapes.keys()),
        "button representations disagree"
    );
    for (id, button) in controls {
        let (anchor, shape) = drawings[&id];
        ensure!(
            shape.attribute("macro") == Some(button.macro_name),
            "button macro names disagree"
        );
        let (draw_rows, draw_cols) = position(anchor, DRAWING)?;
        let indices = [number(button.rows[0])?, number(button.rows[1])?];
        ensure!(
            indices[1] < WorksheetAxis::Rows.limit()
                && button.cols[1] < WorksheetAxis::Columns.limit(),
            "button is outside worksheet"
        );
        ensure!(
            indices == [number(draw_rows[0])?, number(draw_rows[1])?] && button.cols == draw_cols,
            "worksheet and drawing button anchor disagree"
        );
        let vml_shape = shapes[&id];
        let client = vml_shape
            .children()
            .find(|node| node.has_tag_name((EXCEL, "ClientData")))
            .context("button VML client data missing")?;
        ensure!(
            client.attribute("ObjectType") == Some("Button")
                && client.children().all(|node| !matches!(
                    node.tag_name().name(),
                    "MoveWithCells" | "SizeWithCells" | "FmlaLink" | "FmlaRange"
                ))
                && client
                    .children()
                    .find(|node| node.has_tag_name((EXCEL, "FmlaMacro")))
                    .and_then(|node| node.text())
                    == Some(button.macro_name),
            "unsupported VML button behavior"
        );
        let vml_anchor = client
            .children()
            .find(|node| node.has_tag_name((EXCEL, "Anchor")))
            .context("button VML coordinates missing")?;
        let values = vml_anchor.text().context("empty VML anchor")?;
        let mut values: [u32; 8] = values
            .split(',')
            .map(|value| value.trim().parse::<u32>())
            .collect::<std::result::Result<Vec<_>, _>>()?
            .try_into()
            .map_err(|_| anyhow::anyhow!("invalid VML anchor coordinate count"))?;
        ensure!(
            [values[2], values[6]] == indices && [values[0], values[4]] == button.cols,
            "VML button anchor disagrees with worksheet"
        );
        let Some(shift) = shift else { continue };
        let boundary = shift.first - 1;
        if indices[1] < boundary {
            continue;
        }
        ensure!(
            shift.inserting || indices[0] >= shift.last,
            "row deletion cuts a form button anchor"
        );
        let translates = indices[0] >= boundary;
        for (position, index) in indices.into_iter().enumerate() {
            if index < boundary {
                continue;
            }
            let new_row = shift
                .map_index(index + 1)
                .context("button moves outside worksheet")?
                - 1;
            worksheet_edits.push(text_edit(button.rows[position], new_row.to_string())?);
            drawing_edits.push(text_edit(draw_rows[position], new_row.to_string())?);
            values[2 + position * 4] = new_row;
        }
        legacy_edits.push(text_edit(
            vml_anchor,
            values.map(|n| n.to_string()).join(","),
        )?);
        let (field, attribute, margin) = if translates {
            ("off", "y", "margin-top")
        } else {
            ("ext", "cy", "height")
        };
        let transform = shape
            .descendants()
            .find(|node| node.has_tag_name((GRAPHICS, "xfrm")))
            .context("button drawing transform missing")?;
        let coordinate = transform
            .children()
            .find(|node| node.has_tag_name((GRAPHICS, field)))
            .context("button drawing geometry missing")?;
        let old = coordinate
            .attribute(attribute)
            .context("button has no vertical geometry")?
            .parse::<u64>()?;
        let moved = old
            .checked_add_signed(pixels * 9525)
            .context("button geometry overflow")?;
        drawing_edits.push(attribute_edit(
            drawing,
            coordinate,
            attribute,
            moved.to_string(),
        )?);
        let old_style = vml_shape
            .attribute("style")
            .context("button has no VML layout")?;
        let style = offset_margin(old_style, margin, pixels)?;
        legacy_edits.push(attribute_edit(legacy, vml_shape, "style", style)?);
    }
    Ok((
        apply_xml_edits(worksheet, worksheet_edits),
        apply_xml_edits(drawing, drawing_edits),
        apply_xml_edits(legacy, legacy_edits),
    ))
}

pub(super) fn picture_rows_preserved(
    sheet: Node<'_, '_>,
    from: Node<'_, '_>,
    to: Node<'_, '_>,
    shift: AxisShift,
) -> Result<bool> {
    if shift.axis != WorksheetAxis::Rows {
        return Ok(false);
    }
    let marker = |node: Node<'_, '_>, field| -> Result<u32> {
        number(
            node.children()
                .find(|child| child.has_tag_name((DRAWING, field)))
                .context("picture drawing marker missing")?,
        )
    };
    let first = marker(from, "row")? + 1;
    let mut last = marker(to, "row")? + 1;
    if marker(to, "rowOff")? == 0 {
        last -= 1;
    }
    let options = direct_child(sheet, "sheetFormatPr").context("picture row defaults missing")?;
    if matches!(options.attribute("zeroHeight"), Some("1" | "true")) {
        return Ok(false);
    }
    let default = height_pixels(
        options
            .attribute("defaultRowHeight")
            .context("default row height missing")?,
    )?;
    let data = direct_child(sheet, "sheetData").context("picture row data missing")?;
    let mut heights = BTreeMap::new();
    for row in data
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "row")))
    {
        let index = row
            .attribute("r")
            .context("row index missing")?
            .parse::<u32>()?;
        if index < first || index > last {
            continue;
        }
        let visible = if matches!(row.attribute("hidden"), Some("1" | "true")) {
            0
        } else {
            row.attribute("ht")
                .map(height_pixels)
                .transpose()?
                .unwrap_or(default)
        };
        heights.insert(index, visible);
    }
    let density = |row| heights.get(&row).copied().unwrap_or(default);
    let new_height = inserted_pixels(sheet, shift)? / shift.count();
    Ok((first..=last).all(|row| {
        let after = if row < shift.first {
            density(row)
        } else if row <= shift.last {
            new_height
        } else {
            density(row - shift.count())
        };
        after == density(row)
    }))
}

fn inserted_pixels(sheet: Node<'_, '_>, shift: AxisShift) -> Result<u32> {
    let default =
        direct_child(sheet, "sheetFormatPr").and_then(|node| node.attribute("defaultRowHeight"));
    let previous = (shift.first - 1).to_string();
    let row = direct_child(sheet, "sheetData").and_then(|data| {
        data.children().find(|node| {
            node.has_tag_name((MAIN_NS, "row"))
                && node.attribute("r") == Some(previous.as_str())
                && matches!(node.attribute("customHeight"), Some("1" | "true"))
        })
    });
    let height = row
        .and_then(|node| node.attribute("ht"))
        .or(default)
        .context("inserted row height is unavailable")?;
    height_pixels(height)?
        .checked_mul(shift.count())
        .context("inserted row height overflow")
}

pub(super) fn height_pixels(height: &str) -> Result<u32> {
    let height = height.parse::<f64>()?;
    ensure!(
        height.is_finite() && (0.0..=409.5).contains(&height),
        "invalid row height"
    );
    Ok((height * 4.0 / 3.0).floor() as u32)
}

fn compat_id(value: Option<&str>) -> Result<u32> {
    Ok(value
        .and_then(|id| id.strip_prefix("_x0000_s"))
        .context("unrecognized button shape ID")?
        .parse::<u32>()?)
}

fn position<'a, 'input>(
    anchor: Node<'a, 'input>,
    marker_ns: &str,
) -> Result<([Node<'a, 'input>; 2], [u32; 2])> {
    let marker = |name| {
        let endpoint = anchor
            .children()
            .find(|node| node.has_tag_name((marker_ns, name)))
            .context("button anchor endpoint missing")?;
        let get = |field| {
            endpoint
                .children()
                .find(|node| node.has_tag_name((DRAWING, field)))
                .context("button anchor marker missing")
        };
        Ok::<_, anyhow::Error>((get("row")?, number(get("col")?)?))
    };
    let ((first, left), (last, right)) = (marker("from")?, marker("to")?);
    ensure!(
        number(first)? <= number(last)? && left <= right,
        "reversed button anchor"
    );
    Ok(([first, last], [left, right]))
}

pub(super) fn require_disjoint_buttons(root: Node<'_, '_>, affected: &[Rectangle]) -> Result<()> {
    for control in root
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "control")))
    {
        let props = unique(control, MAIN_NS, "controlPr")?;
        let anchor = unique(props, MAIN_NS, "anchor")?;
        let ([first, last], [left, right]) = position(anchor, MAIN_NS)?;
        let (top, bottom) = (number(first)?, number(last)?);
        ensure!(
            bottom < WorksheetAxis::Rows.limit() && right < WorksheetAxis::Columns.limit(),
            "button anchor is outside the grid"
        );
        let bounds = Rectangle::enclosing(
            CellCoord {
                row: top + 1,
                col: left + 1,
            },
            CellCoord {
                row: bottom + 1,
                col: right + 1,
            },
        );
        ensure!(
            affected.iter().all(|area| !area.intersects(bounds)),
            "range copy intersects a form button anchor"
        );
    }
    Ok(())
}

fn number(node: Node<'_, '_>) -> Result<u32> {
    Ok(node
        .text()
        .context("empty button position")?
        .parse::<u32>()?)
}

fn text_edit(node: Node<'_, '_>, value: String) -> Result<(Range<usize>, String)> {
    let text = node
        .first_child()
        .filter(Node::is_text)
        .context("button marker text missing")?;
    ensure!(text.next_sibling().is_none(), "complex button marker");
    Ok((text.range(), value))
}

fn attribute_edit(
    xml: &str,
    node: Node<'_, '_>,
    name: &str,
    value: String,
) -> Result<(Range<usize>, String)> {
    let range = node.range();
    let opening = super::start_tag_end(&xml[range.clone()], 0)?;
    let tag = range.start..range.start + opening;
    let content = super::update_start_tag(
        &xml[tag.clone()],
        &BTreeMap::from([(name.to_string(), value)]),
        &BTreeSet::new(),
    )?;
    Ok((tag, content))
}

fn offset_margin(style: &str, field: &str, pixels: i64) -> Result<String> {
    let prefix = format!("{field}:");
    let mut declarations = style.split(';').map(str::to_owned).collect::<Vec<_>>();
    let [index] = declarations
        .iter()
        .enumerate()
        .filter_map(|(index, item)| item.starts_with(&prefix).then_some(index))
        .collect::<Vec<_>>()[..]
    else {
        anyhow::bail!("unsupported VML button vertical margin");
    };
    let points = declarations[index]
        .strip_prefix(&prefix)
        .and_then(|item| item.strip_suffix("pt"))
        .context("button VML vertical margin is not in points")?
        .parse::<f64>()?;
    ensure!(
        points.is_finite() && (points * 4.0).fract() == 0.0,
        "unsupported VML button margin precision"
    );
    declarations[index] = format!("{prefix}{}pt", points + pixels as f64 * 0.75);
    Ok(declarations.join(";"))
}
