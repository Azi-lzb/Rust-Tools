use crate::{
    part_text,
    xlsx_append_batch::{XlsxBatchCell, XlsxWriteMode},
    xlsx_append_worker::{sha256_file, update_overwrite_caches},
    xlsx_rename_batch::XlsxRenameSheet,
    xlsx_structural_batch::StructuralOperation,
    xlsx_worker_import::{closed_import_caches, WorkerCopyRange, WorkerImportRange},
    xlsx_worker_layout::PageSettings,
    XlsxEditor,
};
use anyhow::{ensure, Context, Result};
use std::{
    collections::BTreeMap,
    fs::File,
    path::{Path, PathBuf},
};

pub(crate) enum WorkbookEdit {
    Write(XlsxBatchCell),
    Rows(StructuralOperation),
    Rename(XlsxRenameSheet),
    Create {
        name: String,
        index: Option<usize>,
    },
    Delete {
        name: String,
    },
    Comment {
        sheet: String,
        cell: String,
        text: Option<String>,
        author: Option<String>,
    },
    ColumnWidth {
        sheet: String,
        column: u32,
        width: f64,
    },
    RowHeight {
        sheet: String,
        row: u32,
        height: f64,
    },
    Freeze {
        sheet: String,
        cell: Option<String>,
    },
    Filter {
        sheet: String,
        range: Option<String>,
    },
    Calculation {
        full_calc_on_load: Option<bool>,
        force_full_calc: Option<bool>,
    },
    Page {
        sheet: String,
        settings: PageSettings,
    },
    Header {
        sheet: String,
        search: String,
        replacement: String,
    },
    Import(WorkerImportRange),
    Copy(WorkerCopyRange),
}

#[derive(Default)]
pub(crate) struct WorkbookSummary {
    pub(crate) operations: usize,
    pub(crate) imported_cells: usize,
    pub(crate) copied_cells: usize,
    pub(crate) imported_formula_caches: usize,
    pub(crate) header_replacements: usize,
    pub(crate) invalidated_caches: u64,
    pub(crate) marked_for_recalculation: bool,
}

struct ImportSource {
    digest: [u8; 32],
    workbook: XlsxEditor,
}

#[derive(Default)]
pub(crate) struct ImportSources {
    paths: BTreeMap<PathBuf, PathBuf>,
    opened: BTreeMap<PathBuf, ImportSource>,
}

impl ImportSources {
    pub(crate) fn prepare(operations: &[WorkbookEdit]) -> Result<Self> {
        let mut sources = Self::default();
        for op in operations {
            let WorkbookEdit::Import(import) = op else {
                continue;
            };
            let path = &import.source_workbook;
            if sources.paths.contains_key(path) {
                continue;
            }
            ensure!(
                path.is_absolute()
                    && path
                        .extension()
                        .is_some_and(|value| value.eq_ignore_ascii_case("xlsx")
                            || value.eq_ignore_ascii_case("xlsm")),
                "import source must be an absolute XLSX or read-only XLSM path"
            );
            let canonical = path.canonicalize().context("resolve import source path")?;
            ensure!(
                canonical.is_file(),
                "import source does not refer to a file"
            );
            if !sources.opened.contains_key(&canonical) {
                let digest = sha256_file(&canonical)?;
                let workbook =
                    open_import_source(&canonical).context("open read-only import source")?;
                sources
                    .opened
                    .insert(canonical.clone(), ImportSource { digest, workbook });
            }
            sources.paths.insert(path.clone(), canonical);
        }
        sources.verify()?;
        Ok(sources)
    }

    fn source(&self, path: &Path) -> Result<&ImportSource> {
        let canonical = self
            .paths
            .get(path)
            .context("import path was not prepared")?;
        self.opened
            .get(canonical)
            .context("import workbook was not opened")
    }

    pub(crate) fn verify(&self) -> Result<()> {
        for (path, source) in &self.opened {
            ensure!(
                sha256_file(path)? == source.digest,
                "import source changed during editing"
            );
        }
        for (path, canonical) in &self.paths {
            ensure!(
                path.canonicalize()? == *canonical,
                "import source path changed during editing"
            );
        }
        Ok(())
    }
}

pub(crate) fn open_import_source(path: &Path) -> Result<XlsxEditor> {
    if path
        .extension()
        .is_some_and(|value| value.eq_ignore_ascii_case("xlsx"))
    {
        return XlsxEditor::open(path);
    }
    ensure!(
        path.extension()
            .is_some_and(|value| value.eq_ignore_ascii_case("xlsm")),
        "import source changed workbook format after resolving its path"
    );
    let workbook = XlsxEditor::read_archive(Some(path.to_owned()), File::open(path)?, None)?;
    let types = part_text(&workbook.parts, "[Content_Types].xml")?;
    let document = roxmltree::Document::parse(&types).context("parse source package types")?;
    let name = format!("/{}", workbook.workbook_part);
    ensure!(
        document.root_element().children().any(|node| {
            node.has_tag_name("Override")
                && node.attribute("PartName") == Some(&name)
                && node.attribute("ContentType")
                    == Some("application/vnd.ms-excel.sheet.macroEnabled.main+xml")
        }),
        "XLSM source does not declare a macro-enabled workbook"
    );
    Ok(workbook)
}

impl XlsxEditor {
    pub(crate) fn apply_workbook_batch(
        &mut self,
        operations: Vec<WorkbookEdit>,
        sources: &ImportSources,
    ) -> Result<WorkbookSummary> {
        self.check_delete_signature()?;
        let mut summary = WorkbookSummary {
            operations: operations.len(),
            ..WorkbookSummary::default()
        };
        // The template planner interleaves CreateSheet and ImportRange.
        // Forward references can target later creations in this transaction.
        let declared_sheets: Vec<_> = if operations
            .iter()
            .all(|op| matches!(op, WorkbookEdit::Create { .. } | WorkbookEdit::Import(_)))
        {
            operations
                .iter()
                .filter_map(|op| match op {
                    WorkbookEdit::Create { name, .. } => Some(name.clone()),
                    _ => None,
                })
                .collect()
        } else {
            Vec::new()
        };
        let preserve_import_caches = if declared_sheets.is_empty() || sources.opened.len() != 1 {
            false
        } else {
            let imports: Vec<_> = operations
                .iter()
                .filter_map(|op| match op {
                    WorkbookEdit::Import(import) => Some(import),
                    _ => None,
                })
                .collect();
            let source = sources.opened.values().next().expect("one import source");
            closed_import_caches(&source.workbook, self, &imports, &declared_sheets)?
        };
        let mut operations = operations.into_iter().peekable();
        while let Some(operation) = operations.next() {
            match operation {
                WorkbookEdit::Rows(row_edit) => {
                    let mut rows = vec![row_edit];
                    while matches!(operations.peek(), Some(WorkbookEdit::Rows(_))) {
                        let Some(WorkbookEdit::Rows(row_edit)) = operations.next() else {
                            unreachable!()
                        };
                        rows.push(row_edit);
                    }
                    let shifted = self.apply_structural_batch(rows)?;
                    summary.invalidated_caches += shifted.cleared_caches as u64;
                    summary.marked_for_recalculation |=
                        shifted.requires_recalc && shifted.cleared_caches == 0;
                }
                WorkbookEdit::Write(cell) => {
                    let mut cells = vec![cell];
                    while matches!(operations.peek(), Some(WorkbookEdit::Write(_))) {
                        let Some(WorkbookEdit::Write(cell)) = operations.next() else {
                            unreachable!()
                        };
                        cells.push(cell);
                    }
                    self.apply_cell_batch(&cells)?;
                    if cells
                        .iter()
                        .any(|cell| cell.mode == XlsxWriteMode::OverwriteExisting)
                    {
                        let cache = update_overwrite_caches(self, &cells)?;
                        if cache["status"] == "marked_for_recalculation" {
                            summary.marked_for_recalculation = true;
                        }
                        summary.invalidated_caches += cache["affected_count"].as_u64().unwrap_or(0);
                    }
                }
                WorkbookEdit::Rename(rename) => {
                    let mut renames = vec![rename];
                    while matches!(operations.peek(), Some(WorkbookEdit::Rename(_))) {
                        let Some(WorkbookEdit::Rename(rename)) = operations.next() else {
                            unreachable!()
                        };
                        renames.push(rename);
                    }
                    self.apply_rename_batch(&renames)?;
                }
                WorkbookEdit::Create { name, index } => self.create_worker_sheet(&name, index)?,
                WorkbookEdit::Delete { name } => self.delete_worker_sheet(&name)?,
                WorkbookEdit::Comment {
                    sheet,
                    cell,
                    text,
                    author,
                } => {
                    self.set_worker_comment(&sheet, &cell, text.as_deref(), author.as_deref())?;
                }
                WorkbookEdit::ColumnWidth {
                    sheet,
                    column,
                    width,
                } => self.set_worker_column_width(&sheet, column, width)?,
                WorkbookEdit::RowHeight { sheet, row, height } => {
                    self.set_worker_row_height(&sheet, row, height)?
                }
                WorkbookEdit::Freeze { sheet, cell } => {
                    self.set_worker_freeze(&sheet, cell.as_deref())?
                }
                WorkbookEdit::Filter { sheet, range } => {
                    self.set_worker_filter(&sheet, range.as_deref())?
                }
                WorkbookEdit::Calculation {
                    full_calc_on_load,
                    force_full_calc,
                } => {
                    self.set_worker_calculation(full_calc_on_load, force_full_calc)?;
                }
                WorkbookEdit::Page { sheet, settings } => {
                    self.set_worker_page_settings(&sheet, &settings)?
                }
                WorkbookEdit::Header {
                    sheet,
                    search,
                    replacement,
                } => {
                    summary.header_replacements +=
                        self.replace_worker_header(&sheet, &search, &replacement)?;
                }
                WorkbookEdit::Import(edit) => {
                    let source = sources.source(&edit.source_workbook)?;
                    let mut imports = vec![edit];
                    while let Some(WorkbookEdit::Import(next)) = operations.peek() {
                        if next.source_workbook != imports[0].source_workbook
                            || next.transfer_profile != imports[0].transfer_profile
                            || next.style_mode != imports[0].style_mode
                        {
                            break;
                        }
                        let Some(WorkbookEdit::Import(next)) = operations.next() else {
                            unreachable!()
                        };
                        imports.push(next);
                    }
                    let (written, caches) = self.apply_worker_import(
                        &source.workbook,
                        &imports,
                        &declared_sheets,
                        preserve_import_caches,
                    )?;
                    summary.imported_cells += written;
                    summary.imported_formula_caches += caches;
                }
                WorkbookEdit::Copy(edit) => {
                    summary.copied_cells += self.apply_worker_copy(&edit)?
                }
            }
        }
        Ok(summary)
    }
}
