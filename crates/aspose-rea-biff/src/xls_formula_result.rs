//! Original FORMULA result provenance, separate from generic reader strings.
//!
//! Source03 -> absent OOXML cache is qualified against normal net48 output.
//! No evaluation, result inference or reinterpretation of undefined bytes.
use crate::{
    apply_xml_edits, biff_records, part_text, start_tag_end, update_start_tag, CellCoord,
    XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use calamine::Data;
use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
};

#[derive(Default)]
pub(crate) struct FormulaResults {
    values: BTreeMap<String, BTreeMap<(u32, u32), [u8; 8]>>,
    calculate_cells: BTreeMap<String, BTreeSet<(u32, u32)>>,
}

fn word(raw: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([raw[at], raw[at + 1]])
}

impl FormulaResults {
    pub fn count(&self) -> usize {
        self.values.values().map(BTreeMap::len).sum()
    }

    pub fn sole_formula_worksheet(&self) -> Option<&str> {
        let mut occupied = self.values.iter().filter(|(_, cells)| !cells.is_empty());
        let (name, _) = occupied.next()?;
        occupied.next().is_none().then_some(name.as_str())
    }

    pub fn contains(&self, sheet: &str, row: u32, col: u32) -> bool {
        self.values
            .get(sheet)
            .is_some_and(|cells| cells.contains_key(&(row, col)))
    }

    pub fn read(input: &Path) -> Result<Self> {
        let stream = biff_records::read_workbook_stream(input)?;
        let listing = biff_records::list_sheet_records(&stream)?;
        let mut values = BTreeMap::new();
        let mut calculate_cells: BTreeMap<String, BTreeSet<(u32, u32)>> = BTreeMap::new();
        for (sheet, records) in listing.iter().skip(1) {
            let mut cells = BTreeMap::new();
            for (index, &(id, offset, size)) in records.iter().enumerate() {
                if id != 6 {
                    continue;
                }
                ensure!(size >= 22, "truncated source FORMULA result");
                let raw = &stream[offset + 4..offset + 4 + size];
                ensure!(
                    22 + usize::from(word(raw, 20)) <= size,
                    "truncated source FORMULA tokens"
                );
                let result: [u8; 8] = raw[6..14].try_into()?;
                if result[6..] == [255, 255] {
                    ensure!(
                        result[0] <= 3,
                        "UNKNOWN: source FORMULA result discriminator"
                    );
                }
                if result[0] == 3 && result[6..] == [255, 255] {
                    // An anchor's group declaration may intervene before its
                    // associated STRING. Its presence here is ambiguous source
                    // input; never infer that source03 means real STRING00.
                    let next = records[index + 1..]
                        .iter()
                        .find(|r| !matches!(r.0, 0x221 | 0x4bc));
                    ensure!(
                        next.is_none_or(|r| r.0 != 0x207),
                        "UNKNOWN: source03 FORMULA has a conflicting STRING record"
                    );
                }
                let position = (u32::from(word(raw, 0)), u32::from(word(raw, 2)));
                let flags = word(raw, 14);
                let tokens = &raw[22..22 + usize::from(word(raw, 20))];
                // Ordinary and shared FORMULA fAlwaysCalc map to f@ca.
                // PtgExp without fShrFmla and PtgTbl use separate declarations.
                if flags & 1 != 0
                    && match tokens.first() {
                        Some(0x01) => flags & 8 != 0,
                        Some(0x02) | None => false,
                        _ => flags & 8 == 0,
                    }
                {
                    calculate_cells
                        .entry(sheet.clone())
                        .or_default()
                        .insert(position);
                }
                ensure!(
                    cells.insert(position, result).is_none(),
                    "UNKNOWN: duplicate source FORMULA result position"
                );
            }
            ensure!(
                values.insert(sheet.clone(), cells).is_none(),
                "duplicate formula-result sheet"
            );
        }
        Ok(Self {
            values,
            calculate_cells,
        })
    }

    pub(crate) fn apply_calculate_cells(&self, editor: &mut XlsxEditor) -> Result<()> {
        let updates = BTreeMap::from([("ca".to_owned(), "1".to_owned())]);
        let removes = BTreeSet::new();
        for (sheet, addresses) in &self.calculate_cells {
            let part = editor.sheet(sheet)?.part.clone();
            let xml = part_text(&editor.parts, &part)?;
            let doc = roxmltree::Document::parse(&xml)?;
            let mut edits = Vec::new();
            for cell in doc.descendants().filter(|n| {
                n.has_tag_name((MAIN_NS, "c"))
                    && n.parent().is_some_and(|p| p.has_tag_name((MAIN_NS, "row")))
            }) {
                let reference = cell.attribute("r").context("cell has no reference")?;
                let coordinate = CellCoord::parse(reference)?;
                if !addresses.contains(&(coordinate.row - 1, coordinate.col - 1)) {
                    continue;
                }
                let formula = cell
                    .children()
                    .find(|n| n.has_tag_name((MAIN_NS, "f")))
                    .with_context(|| {
                        format!("missing fAlwaysCalc output formula at {sheet}!{reference}")
                    })?;
                ensure!(
                    matches!(formula.attribute("t"), None | Some("normal" | "shared")),
                    "fAlwaysCalc output formula has an unqualified type at {sheet}!{reference}"
                );
                let start = formula.range().start;
                let range = start..start_tag_end(&xml, start)?;
                let updated = update_start_tag(&xml[range.clone()], &updates, &removes)?;
                edits.push((range, updated));
            }
            ensure!(
                edits.len() == addresses.len(),
                "missing fAlwaysCalc formula on {sheet:?}"
            );
            editor.set_part_text(&part, &apply_xml_edits(&xml, edits))?;
        }
        Ok(())
    }

    pub fn is_source_blank(&self, sheet: &str, row: u32, col: u32, value: &Data) -> Result<bool> {
        let result = self
            .values
            .get(sheet)
            .and_then(|cells| cells.get(&(row, col)))
            .context("formula output has no original FORMULA result provenance")?;
        let blank = result[0] == 3 && result[6..] == [255, 255];
        if blank {
            ensure!(
                matches!(value, Data::Empty) || matches!(value, Data::String(s) if s.is_empty()),
                "source03 result disagrees with reader value; refusing inferred cache repair"
            );
        }
        Ok(blank)
    }
}
