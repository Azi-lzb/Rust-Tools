//! Binding between BIFF form-control properties and their OfficeArt shapes.

use anyhow::{ensure, Context, Result};

use crate::xls_picture_source::{self as art, Node};

type Record = (u16, usize, usize);

use super::xls_form_control_source::{decode_object, ControlProperties};

#[derive(Debug)]
pub(crate) struct AnchoredControl {
    pub object_offset: usize,
    pub officeart_shape_id: u32,
    pub officeart_shape_type: u16,
    pub shape_flags: u32,
    pub anchor: [u16; 9],
    pub hidden: bool,
    pub name: Option<String>,
    pub description: Option<String>,
    pub caption: Option<super::xls_form_control_caption::Caption>,
    pub properties: ControlProperties,
}

fn word(data: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([data[offset], data[offset + 1]])
}

fn dword(data: &[u8], offset: usize) -> u32 {
    u32::from_le_bytes(data[offset..offset + 4].try_into().unwrap())
}

fn object_type(payload: &[u8]) -> Option<u16> {
    (payload.len() >= 22 && word(payload, 0) == 0x15 && word(payload, 2) == 18)
        .then(|| word(payload, 4))
}

fn read_shape(
    node: &Node<'_>,
    object_offset: usize,
    properties: ControlProperties,
    caption: Option<super::xls_form_control_caption::Caption>,
) -> Result<AnchoredControl> {
    let shape = art::one(node, 0xf00a)?;
    ensure!(shape.payload.len() == 8, "invalid form-control FSP extent");
    let anchor_node = art::one(node, 0xf010)?;
    ensure!(
        anchor_node.version == 0 && anchor_node.instance == 0 && anchor_node.payload.len() == 18,
        "invalid form-control ClientAnchorSheet"
    );
    let anchor = std::array::from_fn(|i| word(anchor_node.payload, i * 2));
    ensure!(
        matches!(anchor[0], 0 | 2 | 3)
            && anchor[1] < 256
            && anchor[5] < 256
            && anchor[1..=2] <= anchor[5..=6]
            && anchor[3..=4] <= anchor[7..=8]
            && anchor[2] <= 1024
            && anchor[6] <= 1024
            && anchor[4] <= 256
            && anchor[8] <= 256,
        "unqualified form-control anchor coordinates"
    );

    let mut hidden = false;
    let mut name = None;
    let mut description = None;
    if let Ok(opt) = art::one(node, 0xf00b) {
        for property in art::properties(opt)? {
            match property.id {
                0x380 => name = Some(art::text(&property)?),
                0x381 => description = Some(art::text(&property)?),
                0x3bf => hidden = property.value & 0x0002_0002 == 0x0002_0002,
                _ => {}
            }
        }
    }
    Ok(AnchoredControl {
        object_offset,
        officeart_shape_id: dword(shape.payload, 0),
        officeart_shape_type: shape.instance,
        shape_flags: dword(shape.payload, 4),
        anchor,
        hidden,
        name,
        description,
        caption,
        properties,
    })
}

pub(crate) fn bind_controls(
    stream: &[u8],
    records: &[Record],
    include_selection_controls: bool,
) -> Result<Vec<AnchoredControl>> {
    let objects = records
        .iter()
        .filter(|&&(kind, offset, len)| {
            if kind != 0x005d {
                return false;
            }
            match object_type(&stream[offset + 4..offset + 4 + len]) {
                Some(0x07) => true,
                Some(0x0b | 0x14) => include_selection_controls,
                _ => false,
            }
        })
        .map(|&(_, offset, len)| (offset, &stream[offset + 4..offset + 4 + len]))
        .collect::<std::collections::BTreeMap<_, _>>();
    if objects.is_empty() {
        return Ok(Vec::new());
    }
    let drawing = art::collect_split_sheet_drawing(stream, records)?;
    let nodes = art::nodes(&drawing.bytes, 0, 0)?;
    let mut shapes = Vec::new();
    art::visit(&nodes, 0xf004, &mut shapes);
    let mut controls = std::collections::BTreeMap::new();
    for shape in shapes {
        let Ok(client) = art::one(shape, 0xf011) else {
            continue;
        };
        ensure!(
            client.version == 0 && client.instance == 0 && client.payload.is_empty(),
            "invalid form-control ClientData"
        );
        let end = client.at + 8;
        let Some(fragment) = drawing
            .fragments
            .iter()
            .find(|f| f.start < end && f.end == end)
        else {
            continue;
        };
        let offset = fragment.next_record;
        let Some(&object) = objects.get(&offset) else {
            continue;
        };
        let properties = decode_object(object)?.context("unqualified control object type")?;
        let caption = if matches!(
            properties.kind,
            super::xls_form_control_source::ControlKind::Button
        ) {
            Some(super::xls_form_control_caption::read(
                stream, records, &drawing, shape,
            )?)
        } else {
            None
        };
        let record = read_shape(shape, offset, properties, caption)?;
        ensure!(
            controls.insert(offset, record).is_none(),
            "ambiguous OfficeArt binding for control Obj at {offset}"
        );
    }
    ensure!(
        controls.len() == objects.len(),
        "form-control shapes missing their adjacent BIFF Obj"
    );
    Ok(controls.into_values().collect())
}
