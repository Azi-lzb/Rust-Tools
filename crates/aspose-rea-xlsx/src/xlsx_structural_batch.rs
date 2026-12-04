use crate::{
    part_text, validate_axis_interval,
    xlsx_append_batch::XlsxBatchCell,
    xlsx_delete_batch::{is_layout_print_name, XlsxDeleteRows},
    AxisShift, CellCoord, WorksheetAxis, XlsxAppendValue, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::BTreeMap;

pub(crate) enum StructuralOperation {
    Rows { edit: XlsxDeleteRows, insert: bool },
    Write(XlsxBatchCell),
}

#[derive(Default)]
pub(crate) struct StructuralSummary {
    pub(crate) deleted_rows: u64,
    pub(crate) inserted_rows: u64,
    pub(crate) delete_ranges: usize,
    pub(crate) insert_ranges: usize,
    pub(crate) written_cells: usize,
    pub(crate) cleared_caches: usize,
    pub(crate) requires_recalc: bool,
    pub(crate) final_writes: Vec<XlsxBatchCell>,
    targets: BTreeMap<String, u32>,
    print_names: PrintNames,
}

type PrintNameKey = (String, String);
type PrintNames = BTreeMap<PrintNameKey, String>;
type StagedWrites = BTreeMap<String, BTreeMap<(u32, u32), XlsxBatchCell>>;

impl XlsxEditor {
    /// Execute ordered row and literal edits on a private candidate.
    pub(crate) fn apply_structural_batch(
        &mut self,
        operations: Vec<StructuralOperation>,
    ) -> Result<StructuralSummary> {
        self.check_delete_signature()?;
        let mut targets = BTreeMap::<_, u32>::new();
        for operation in &operations {
            let (sheet, first) = match operation {
                StructuralOperation::Rows { edit, .. } => {
                    validate_axis_interval(
                        edit.first_row,
                        edit.count,
                        WorksheetAxis::Rows.limit(),
                    )?;
                    (&edit.sheet, edit.first_row)
                }
                StructuralOperation::Write(cell) => {
                    ensure!(
                        !matches!(cell.edit.value, XlsxAppendValue::Formula(_)),
                        "row plans support literal writes only"
                    );
                    (&cell.edit.sheet, CellCoord::parse(&cell.edit.address)?.row)
                }
            };
            let name = self.sheet(sheet)?.name.as_str();
            targets
                .entry(name.to_owned())
                .and_modify(|row| *row = (*row).min(first))
                .or_insert(first);
        }
        let (risk, had_saved_cache) =
            self.structural_cache_risk(&borrow_targets(&targets), true)?;
        let workbook = part_text(&self.parts, &self.workbook_part)?;
        let print_names = print_name_markup(&workbook)?;
        let mut summary = StructuralSummary {
            targets,
            print_names,
            ..StructuralSummary::default()
        };
        let mut writes = Vec::new();
        let mut staged = StagedWrites::new();
        for operation in operations {
            match operation {
                StructuralOperation::Write(edit) => writes.push(edit),
                StructuralOperation::Rows { edit, insert } => {
                    self.flush_structural_writes(&mut writes, &mut staged, &mut summary)?;
                    let axis = WorksheetAxis::Rows;
                    let (first, last) =
                        validate_axis_interval(edit.first_row, edit.count, axis.limit())?;
                    self.shift_rows_for_worker(&edit.sheet, first, edit.count, insert)
                        .with_context(|| format!("shift rows at {:?}!{first}", edit.sheet))?;
                    if insert {
                        summary.insert_ranges += 1;
                        summary.inserted_rows += u64::from(edit.count);
                    } else {
                        summary.delete_ranges += 1;
                        summary.deleted_rows += u64::from(edit.count);
                    }
                    if let Some(cells) = staged.get_mut(&edit.sheet) {
                        let shift = AxisShift {
                            axis,
                            first,
                            last,
                            inserting: insert,
                        };
                        *cells = std::mem::take(cells)
                            .into_iter()
                            .filter_map(|((row, col), mut cell)| {
                                let row = shift.map_index(row)?;
                                cell.edit.address = CellCoord { row, col }.reference();
                                Some(((row, col), cell))
                            })
                            .collect();
                    }
                }
            }
        }
        self.flush_structural_writes(&mut writes, &mut staged, &mut summary)?;
        summary.final_writes = staged
            .into_values()
            .flat_map(BTreeMap::into_values)
            .collect();
        if risk {
            summary.cleared_caches = self.clear_delete_caches()?;
        }
        summary.requires_recalc = risk || had_saved_cache;
        if summary.requires_recalc {
            self.mark_structural_recalculation()?;
        }
        Ok(summary)
    }

    fn flush_structural_writes(
        &mut self,
        writes: &mut Vec<XlsxBatchCell>,
        staged: &mut StagedWrites,
        summary: &mut StructuralSummary,
    ) -> Result<()> {
        self.apply_cell_batch(writes)?;
        summary.written_cells += writes.len();
        for cell in writes.drain(..) {
            let coord = CellCoord::parse(&cell.edit.address)?;
            staged
                .entry(cell.edit.sheet.clone())
                .or_default()
                .insert((coord.row, coord.col), cell);
        }
        Ok(())
    }

    pub(crate) fn verify_structural_batch(&self, summary: &StructuralSummary) -> Result<()> {
        self.verify_structural_candidate(
            &borrow_targets(&summary.targets),
            summary.cleared_caches,
            summary.requires_recalc,
        )?;
        let workbook = part_text(&self.parts, &self.workbook_part)?;
        ensure!(
            print_name_markup(&workbook)? == summary.print_names,
            "saved print names differ from the input"
        );
        Ok(())
    }
}

fn borrow_targets(targets: &BTreeMap<String, u32>) -> BTreeMap<&str, u32> {
    targets
        .iter()
        .map(|(name, &row)| (name.as_str(), row))
        .collect()
}

fn print_name_markup(xml: &str) -> Result<PrintNames> {
    let document = Document::parse(xml).context("inspect workbook print names")?;
    let mut names = BTreeMap::new();
    for node in document
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "definedName")) && is_layout_print_name(*node))
    {
        let name = node.attribute("name").context("print name lacks name")?;
        let sheet = node
            .attribute("localSheetId")
            .context("print name lacks worksheet index")?;
        let key = (sheet.to_owned(), name.to_ascii_lowercase());
        ensure!(
            names.insert(key, xml[node.range()].to_owned()).is_none(),
            "duplicate print name"
        );
    }
    Ok(names)
}
