//! A worksheet-owned record view, distinct from the complete diagnostic dump.
//! MS-XLS permits embedded chart BOF/EOF pairs inside a worksheet. Their cell-
//! shaped and layout records do not belong to the parent (report60).
use super::{
    read_u16, Record, RecordCursor, BOF_TYPE_WORKSHEET, BOF_VERSION_BIFF8, RECORD_BOF, RECORD_EOF,
};
use anyhow::{ensure, Context, Result};

const BOF_TYPE_CHART: u16 = 0x0020;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EmbeddedChartRange {
    /// Offsets relative to the worksheet range, including both BOF and EOF.
    pub bof_offset: usize,
    pub eof_offset: usize,
    pub end: usize,
    pub record_count: usize,
}

/// Streams only root worksheet records without copying or modifying input.
/// Consume through root EOF to validate closure/tail and collect all charts.
/// Only the observed BIFF8 worksheet -> chart nesting is qualified here; other
/// child kinds or deeper nesting fail explicitly instead of being flattened.
pub struct WorksheetRootCursor<'a> {
    source: &'a [u8],
    records: RecordCursor<'a>,
    started: bool,
    done: bool,
    child: Option<(usize, usize)>,
    charts: Vec<EmbeddedChartRange>,
}

impl<'a> WorksheetRootCursor<'a> {
    pub fn new(source: &'a [u8]) -> Self {
        Self {
            source,
            records: RecordCursor::new(source),
            started: false,
            done: false,
            child: None,
            charts: Vec::new(),
        }
    }

    pub fn embedded_charts(&self) -> &[EmbeddedChartRange] {
        &self.charts
    }

    fn next_root(&mut self) -> Result<Record<'a>> {
        loop {
            let record = self.records.next().transpose()?.with_context(|| {
                if self.child.is_some() {
                    "embedded chart is missing EOF"
                } else {
                    "worksheet is missing BOF or closing EOF"
                }
            })?;
            if record.id == RECORD_BOF {
                ensure!(record.data.len() >= 4, "truncated worksheet/chart BOF");
                ensure!(
                    read_u16(record.data, 0) == BOF_VERSION_BIFF8,
                    "UNKNOWN: worksheet/chart BOF is not BIFF8"
                );
                let kind = read_u16(record.data, 2);
                if !self.started {
                    ensure!(
                        record.offset == 0 && kind == BOF_TYPE_WORKSHEET,
                        "range does not start with worksheet BOF"
                    );
                    self.started = true;
                    return Ok(record);
                }
                ensure!(
                    self.child.is_none(),
                    "UNKNOWN: nesting inside embedded chart is not qualified"
                );
                ensure!(
                    kind == BOF_TYPE_CHART,
                    "UNKNOWN: nested BOF kind {kind:#06x} is not a qualified embedded chart"
                );
                self.child = Some((record.offset, 1));
                continue;
            }
            ensure!(self.started, "worksheet record precedes BOF");
            if let Some((start, count)) = self.child.as_mut() {
                *count += 1;
                if record.id == RECORD_EOF {
                    ensure!(record.data.is_empty(), "embedded chart EOF has a payload");
                    self.charts.push(EmbeddedChartRange {
                        bof_offset: *start,
                        eof_offset: record.offset,
                        end: record.end(),
                        record_count: *count,
                    });
                    self.child = None;
                }
                continue;
            }
            if record.id == RECORD_EOF {
                ensure!(record.data.is_empty(), "worksheet EOF has a payload");
                // Qualified inputs have no tail or zero-filled storage padding.
                // Nonzero bytes after closure are never silently discarded.
                ensure!(
                    self.source[record.end()..].iter().all(|b| *b == 0),
                    "UNKNOWN: nonzero data follows worksheet EOF"
                );
                self.done = true;
            }
            return Ok(record);
        }
    }
}

impl<'a> Iterator for WorksheetRootCursor<'a> {
    type Item = Result<Record<'a>>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.done {
            return None;
        }
        let result = self.next_root();
        if result.is_err() {
            self.done = true;
        }
        Some(result)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn record(out: &mut Vec<u8>, id: u16, payload: &[u8]) {
        out.extend(id.to_le_bytes());
        out.extend((payload.len() as u16).to_le_bytes());
        out.extend(payload);
    }

    fn bof(out: &mut Vec<u8>, kind: u16) {
        record(out, RECORD_BOF, &[0, 6, kind as u8, (kind >> 8) as u8]);
    }

    #[test]
    fn root_view_excludes_child_collisions_and_resumes_after_each_child() {
        let mut bytes = Vec::new();
        bof(&mut bytes, BOF_TYPE_WORKSHEET);
        record(&mut bytes, 0x0014, b"parent");
        let first = bytes.len();
        for _ in 0..2 {
            bof(&mut bytes, BOF_TYPE_CHART);
            record(&mut bytes, 0x0014, b"");
            record(&mut bytes, 0x0203, &[0; 14]);
            record(&mut bytes, RECORD_EOF, &[]);
        }
        record(&mut bytes, 0x0041, &[0; 10]);
        record(&mut bytes, RECORD_EOF, &[]);
        bytes.extend([0; 7]);
        let original = bytes.clone();
        let mut cursor = WorksheetRootCursor::new(&bytes);
        let root = cursor
            .by_ref()
            .map(|r| r.map(|r| r.id))
            .collect::<Result<Vec<_>>>()
            .unwrap();
        assert_eq!(root, [RECORD_BOF, 0x0014, 0x0041, RECORD_EOF]);
        let charts = cursor.embedded_charts();
        assert_eq!(charts.len(), 2);
        assert_eq!(charts[0].bof_offset, first);
        assert_eq!(charts[0].end, charts[1].bof_offset);
        for chart in charts {
            let raw = &bytes[chart.bof_offset..chart.end];
            assert_eq!(RecordCursor::new(raw).count(), chart.record_count);
            assert_eq!(chart.record_count, 4);
            assert_eq!(chart.end, chart.eof_offset + 4);
        }
        assert_eq!(bytes, original);
    }

    #[test]
    fn malformed_or_unqualified_scopes_fail_and_terminate() {
        let mut good = Vec::new();
        bof(&mut good, BOF_TYPE_WORKSHEET);
        record(&mut good, RECORD_EOF, &[]);
        let mut cases = vec![vec![], vec![9], good[..8].to_vec(), good[..10].to_vec()];
        for kind in [BOF_TYPE_CHART, 0x0040] {
            let mut wrong_root = Vec::new();
            bof(&mut wrong_root, kind);
            record(&mut wrong_root, RECORD_EOF, &[]);
            cases.push(wrong_root);
        }
        let mut wrong_version = good.clone();
        wrong_version[5] = 5;
        cases.push(wrong_version);
        let mut extra_eof = good.clone();
        record(&mut extra_eof, RECORD_EOF, &[]);
        cases.push(extra_eof);
        for kind in [BOF_TYPE_WORKSHEET, 0x0040] {
            let mut wrong_child = good[..8].to_vec();
            bof(&mut wrong_child, kind);
            record(&mut wrong_child, RECORD_EOF, &[]);
            record(&mut wrong_child, RECORD_EOF, &[]);
            cases.push(wrong_child);
        }
        let mut child = good[..8].to_vec();
        bof(&mut child, BOF_TYPE_CHART);
        cases.push(child.clone()); // Child EOF missing.
        record(&mut child, RECORD_EOF, &[]);
        cases.push(child.clone()); // Parent EOF missing.
        let mut grandchild = child[..16].to_vec();
        bof(&mut grandchild, BOF_TYPE_CHART);
        cases.push(grandchild);
        let mut payload_eof = good[..8].to_vec();
        record(&mut payload_eof, RECORD_EOF, &[0]);
        cases.push(payload_eof);
        for bytes in cases {
            let mut cursor = WorksheetRootCursor::new(&bytes);
            let result: Result<Vec<_>> = cursor.by_ref().collect();
            assert!(result.is_err(), "unexpectedly accepted {bytes:?}");
            assert!(cursor.next().is_none(), "failed iterator did not terminate");
        }
    }
}
