//! Shared primitives for editing existing XLSX workbooks.

use anyhow::{Context, Result};
use std::path::Path;

mod filesystem_path;
mod native_ooxml_backend;
mod ooxml_header_backend;
mod openpyxl_backend;
mod plan;
mod umya_backend;
mod workbook_profile;
mod worker_process;

pub use filesystem_path::path_for_external_io;
pub use native_ooxml_backend::{NativeOoxmlValidator, RustNativeOoxmlBackend};
pub use ooxml_header_backend::{OoxmlHeaderTextBackend, OoxmlHeaderTextValidator};
pub use openpyxl_backend::{
    expected_sheet_names_after_edit,
    read_explicit_empty_formula_results, style_tables_have_original_prefix, with_openpyxl_worker_reuse, ArrayFormulaResults, OpenpyxlWorkerConfig,
    OpenpyxlXlsxBackend, OpenpyxlXlsxValidator,
};
pub use plan::{
    BackendAttempt, BackendAttemptOutcome, BackendCapability, BackendErrorKind, BackendFailure,
    BackendRouteDecision, CapabilityEvidence, CapabilityStatus, CellValue, EditBackend,
    EditExecutionReport, EditOperation, EditOperationKind, EngineId, ExcelEditPlan, ExcelModifier,
    ExcelModifierError, ExcelModifierErrorKind, OutputValidator, PageMargins, PageOrientation,
    PageSettings, PreservationRequirement, RangeStyleMode, ValidationFailureObserver,
    ValidationReviewOutput, WorkbookFeature, WorkbookFormat, WorkbookProfile,
    WorkbookValidationReceipt,
};
pub use umya_backend::{apply_umya_append_operations, UmyaXlsxBackend, UmyaXlsxValidator};
pub use umya_spreadsheet::{BorderStyleValues, Cell, Workbook};
pub use workbook_profile::{inspect_ooxml_workbook_profile, inspect_ooxml_workbook_profile_for_parts, inspect_xlsx_profile};
pub use workbook_profile::inspect_ooxml_workbook_profile as inspect_import_source_profile;

/// Opens an existing XLSX workbook with umya-spreadsheet.
pub fn open_xlsx(path: impl AsRef<Path>) -> Result<Workbook> {
    let path = path.as_ref();
    umya_spreadsheet::reader::xlsx::read(path)
        .with_context(|| format!("open workbook {}", path.display()))
}

/// Saves an edited workbook to a new or existing path.
pub fn save_xlsx(workbook: &Workbook, path: impl AsRef<Path>) -> Result<()> {
    let path = path.as_ref();
    umya_spreadsheet::writer::xlsx::write(workbook, path)
        .with_context(|| format!("save workbook {}", path.display()))
}
