use crate::biff::word;
use anyhow::{ensure, Context, Result};
use std::collections::BTreeMap;

pub struct DrawingStream {
    data: Vec<u8>,
    next_biff_record: BTreeMap<usize, usize>,
}

impl DrawingStream {
    pub fn collect(records: &[(u16, &[u8])], drawing_record: u16) -> Self {
        let mut data = Vec::new();
        let mut next_biff_record = BTreeMap::new();
        let mut continuing = false;
        for (index, &(kind, bytes)) in records.iter().enumerate() {
            continuing = kind == drawing_record || (kind == 0x003c && continuing);
            if continuing {
                data.extend_from_slice(bytes);
                next_biff_record.insert(data.len(), index + 1);
            }
        }
        Self {
            data,
            next_biff_record,
        }
    }

    pub fn nodes(&self) -> Result<Vec<ArtRecord<'_>>> {
        parse_records(&self.data, 0, 0)
    }

    pub fn following_record(&self, marker: &ArtRecord<'_>) -> Result<usize> {
        ensure!(
            marker.version == 0 && marker.instance == 0 && marker.payload.is_empty(),
            "unsupported OfficeArt client marker"
        );
        self.next_biff_record
            .get(&marker.end)
            .copied()
            .context("OfficeArt client marker does not end at its BIFF boundary")
    }
}

pub struct ArtRecord<'a> {
    pub kind: u16,
    pub version: u16,
    pub instance: u16,
    pub payload: &'a [u8],
    pub children: Vec<ArtRecord<'a>>,
    end: usize,
}

impl<'a> ArtRecord<'a> {
    pub fn single(&self, kind: u16) -> Result<&ArtRecord<'a>> {
        let mut children = self.children.iter().filter(|node| node.kind == kind);
        let element = children
            .next()
            .with_context(|| format!("missing OfficeArt child {kind:#06x}"))?;
        ensure!(
            children.next().is_none(),
            "duplicate OfficeArt child {kind:#06x}"
        );
        Ok(element)
    }
}

pub fn parse_records(mut data: &[u8], mut offset: usize, depth: u8) -> Result<Vec<ArtRecord<'_>>> {
    ensure!(depth <= 32, "OfficeArt nesting exceeds supported depth");
    let mut nodes = Vec::new();
    while !data.is_empty() {
        let header = data.get(..8).context("truncated OfficeArt header")?;
        let size = usize::try_from(u32::from_le_bytes(header[4..8].try_into()?))?;
        let (payload, tail) = data[8..]
            .split_at_checked(size)
            .context("truncated OfficeArt record body")?;
        let flags = word(header);
        let version = flags & 15;
        let payload_start = offset + 8;
        offset = payload_start + size;
        let children = if version == 15 {
            parse_records(payload, payload_start, depth + 1)?
        } else {
            Vec::new()
        };
        nodes.push(ArtRecord {
            kind: word(&header[2..4]),
            version,
            instance: flags >> 4,
            payload,
            children,
            end: offset,
        });
        data = tail;
    }
    Ok(nodes)
}
