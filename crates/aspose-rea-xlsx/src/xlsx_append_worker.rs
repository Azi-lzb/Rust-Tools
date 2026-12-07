use crate::{
    part_text, upsert_root_child, workbook_order,
    xlsx_append_batch::{XlsxBatchCell, XlsxWriteMode},
    xlsx_delete_batch::XlsxDeleteRows,
    xlsx_fill_batch::XlsxFillCell,
    xlsx_publish,
    xlsx_rename_batch::XlsxRenameSheet,
    xlsx_structural_batch::StructuralOperation,
    xlsx_workbook_batch::{ImportSources, WorkbookEdit},
    xlsx_worker_import::{WorkerCopyRange, WorkerImportRange},
    xlsx_worker_layout::PageSettings,
    CellCoord, CellRecord, CellValue, XlsxAppendCell, XlsxAppendValue, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use serde::Deserialize;
use serde_json::{json, Value};
use sha2::{Digest, Sha256};
use std::{
    collections::{BTreeMap, BTreeSet},
    fmt,
    fs::{self, File},
    io::{self, BufRead, Read, Write},
    path::{Path, PathBuf},
    time::Instant,
};

const PROTOCOL_VERSION: u32 = 1;
const MAX_ATTEMPTS: u32 = 99;
const MAX_REQUEST: usize = 1024 * 1024;
const MAX_RESPONSE: usize = 1024 * 1024;
const MAX_SIDECAR: u64 = 64 * 1024 * 1024;
const ENGINE: &str = "ASPOSE RUST";

#[derive(Debug)]
struct Unsupported(&'static str);

impl fmt::Display for Unsupported {
    fn fmt(&self, out: &mut fmt::Formatter<'_>) -> fmt::Result {
        out.write_str(self.0)
    }
}

impl std::error::Error for Unsupported {}

#[derive(Debug)]
struct CandidateValidation;

impl fmt::Display for CandidateValidation {
    fn fmt(&self, out: &mut fmt::Formatter<'_>) -> fmt::Result {
        out.write_str("staged candidate failed readback")
    }
}

impl std::error::Error for CandidateValidation {}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Request {
    protocol_version: u32,
    request_id: String,
    run_id: String,
    method: String,
    input: Option<PathBuf>,
    candidate: Option<PathBuf>,
    operations: Option<Vec<Operation>>,
    operations_file: Option<PathBuf>,
    operations_sha256: Option<String>,
    // Existing v1 clients may ask for verification. Fill and overwrite
    // candidates are always reopened before publication.
    #[serde(rename = "verify_content")]
    _verify_content: Option<bool>,
}

#[derive(Deserialize)]
#[serde(tag = "op", rename_all = "snake_case", deny_unknown_fields)]
enum Operation {
    SetValue {
        sheet: String,
        cell: String,
        value: DirectValue,
    },
    SetFormula {
        sheet: String,
        cell: String,
        formula: String,
    },
    OverwriteValue {
        sheet: String,
        cell: String,
        value: DirectValue,
    },
    ReplaceHeaderText {
        sheet: String,
        search: String,
        replacement: String,
    },
    EditPlanOperation {
        operation: PlanOperation,
        #[serde(default)]
        write_mode: PlanWriteMode,
    },
    #[serde(other)]
    Unsupported,
}

#[derive(Clone, Copy, Default, Deserialize)]
#[serde(rename_all = "snake_case")]
enum PlanWriteMode {
    #[default]
    Append,
    OverwriteExisting,
}

#[derive(Deserialize)]
#[serde(tag = "operation", rename_all = "snake_case", deny_unknown_fields)]
enum PlanOperation {
    SetCellValue {
        sheet: String,
        cell: String,
        value: PlanValue,
    },
    SetFormulaText {
        sheet: String,
        cell: String,
        formula: String,
    },
    SetCellFillColor {
        sheet: String,
        cell: String,
        argb: String,
    },
    DeleteRows {
        sheet: String,
        first_row: u32,
        count: u32,
    },
    InsertRows {
        sheet: String,
        first_row: u32,
        count: u32,
    },
    RenameSheet {
        old_name: String,
        new_name: String,
    },
    CreateSheet {
        name: String,
    },
    CreateSheetAt {
        name: String,
        index: usize,
    },
    DeleteSheet {
        name: String,
    },
    SetComment {
        sheet: String,
        cell: String,
        text: Option<String>,
        author: Option<String>,
    },
    SetColumnWidth {
        sheet: String,
        column_index: u32,
        width: f64,
    },
    SetRowHeight {
        sheet: String,
        row_index: u32,
        height: f64,
    },
    SetFreezePanes {
        sheet: String,
        cell: Option<String>,
    },
    SetAutoFilter {
        sheet: String,
        range: Option<String>,
    },
    SetWorkbookCalculationProperties {
        full_calc_on_load: Option<bool>,
        force_full_calc: Option<bool>,
    },
    SetPageSettings {
        sheet: String,
        settings: PageSettings,
    },
    ReplaceHeaderText {
        sheet: String,
        search: String,
        replacement: String,
    },
    ImportRange(WorkerImportRange),
    CopyRange(WorkerCopyRange),
    #[serde(other)]
    Unsupported,
}

#[derive(Deserialize)]
#[serde(
    tag = "type",
    content = "value",
    rename_all = "snake_case",
    deny_unknown_fields
)]
enum DirectValue {
    Text(String),
    Number(f64),
    Decimal(String),
    Boolean(bool),
    Blank,
}

impl DirectValue {
    fn into_literal(self, overwrite: bool) -> Result<CellValue> {
        Ok(match self {
            Self::Text(text) => CellValue::Text(text),
            Self::Number(number) => {
                ensure!(number.is_finite(), "nonfinite number");
                CellValue::Number(number.to_string())
            }
            Self::Decimal(raw) => CellValue::Number(decimal(raw, overwrite)?),
            Self::Boolean(boolean) => CellValue::Boolean(boolean),
            Self::Blank => CellValue::Blank,
        })
    }
}

#[derive(Deserialize)]
#[serde(
    tag = "type",
    content = "value",
    rename_all = "snake_case",
    deny_unknown_fields
)]
enum PlanValue {
    Text(String),
    Decimal(String),
    Boolean(bool),
    Blank,
    Error(String),
    DateTime(DateValue),
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct DateValue {
    serial: String,
    number_format: String,
}

impl Operation {
    fn into_edit(self) -> Result<XlsxBatchCell> {
        use XlsxAppendValue::{DateTime, Formula, Literal};
        use XlsxWriteMode::{Append, OverwriteExisting};

        let (mode, sheet, address, value) = match self {
            Self::SetValue { sheet, cell, value } => {
                (Append, sheet, cell, Literal(value.into_literal(false)?))
            }
            Self::OverwriteValue { sheet, cell, value } => (
                OverwriteExisting,
                sheet,
                cell,
                Literal(value.into_literal(true)?),
            ),
            Self::SetFormula {
                sheet,
                cell,
                formula,
            } => {
                ensure!(formula.starts_with('='), "formula must start with =");
                (Append, sheet, cell, Formula(formula))
            }
            Self::EditPlanOperation {
                operation,
                write_mode,
            } => match operation {
                PlanOperation::SetCellValue { sheet, cell, value } => {
                    let overwrite = matches!(write_mode, PlanWriteMode::OverwriteExisting);
                    let value = match value {
                        PlanValue::Text(text) => Literal(CellValue::Text(text)),
                        PlanValue::Decimal(raw) => {
                            Literal(CellValue::Number(decimal(raw, overwrite)?))
                        }
                        PlanValue::Boolean(boolean) => Literal(CellValue::Boolean(boolean)),
                        PlanValue::Blank => Literal(CellValue::Blank),
                        PlanValue::Error(error) => {
                            if !matches!(
                                error.as_str(),
                                "#NULL!"
                                    | "#DIV/0!"
                                    | "#VALUE!"
                                    | "#REF!"
                                    | "#NAME?"
                                    | "#NUM!"
                                    | "#N/A"
                            ) {
                                return Err(Unsupported("unvalidated Excel error type").into());
                            }
                            Literal(CellValue::Error(error))
                        }
                        PlanValue::DateTime(date) => {
                            let serial = date.serial.trim();
                            ensure!(
                                serial.parse::<f64>().is_ok_and(f64::is_finite),
                                "invalid date serial"
                            );
                            DateTime {
                                serial: serial.to_owned(),
                                number_format: date.number_format,
                            }
                        }
                    };
                    let mode = match write_mode {
                        PlanWriteMode::Append => Append,
                        PlanWriteMode::OverwriteExisting => OverwriteExisting,
                    };
                    (mode, sheet, cell, value)
                }
                PlanOperation::SetFormulaText {
                    sheet,
                    cell,
                    formula,
                } => {
                    if matches!(write_mode, PlanWriteMode::OverwriteExisting) {
                        return Err(Unsupported(
                            "overwrite target must receive an ordinary literal value",
                        )
                        .into());
                    }
                    (Append, sheet, cell, Formula(formula))
                }
                PlanOperation::SetCellFillColor { .. } => {
                    return Err(Unsupported("fill plans do not accept an overwrite mode").into());
                }
                PlanOperation::DeleteRows { .. } | PlanOperation::InsertRows { .. } => {
                    return Err(Unsupported("row edits do not accept an overwrite mode").into());
                }
                PlanOperation::RenameSheet { .. } => {
                    return Err(Unsupported("worksheet renames require a separate request").into());
                }
                _ => {
                    return Err(Unsupported("edit plan operation outside XLSX append scope").into());
                }
            },
            Self::Unsupported | Self::ReplaceHeaderText { .. } => {
                return Err(Unsupported("workbook operation outside XLSX append scope").into());
            }
        };
        ensure!(
            CellCoord::parse(&address)?.reference() == address,
            "cell must use canonical A1 notation"
        );
        if matches!(mode, OverwriteExisting)
            && !matches!(
                value,
                Literal(
                    CellValue::Text(_)
                        | CellValue::Number(_)
                        | CellValue::Boolean(_)
                        | CellValue::Blank
                )
            )
        {
            return Err(
                Unsupported("overwrite target must receive an ordinary literal value").into(),
            );
        }
        Ok(XlsxBatchCell {
            edit: XlsxAppendCell {
                sheet,
                address,
                value,
            },
            mode,
        })
    }
}

fn decimal(raw: String, overwrite: bool) -> Result<String> {
    let raw = raw.trim();
    let number = raw.parse::<f64>().context("invalid decimal value")?;
    let digits: String = raw
        .split(['e', 'E'])
        .next()
        .unwrap_or_default()
        .chars()
        .filter(char::is_ascii_digit)
        .collect();
    let significant_digits = digits.trim_matches('0');
    if !number.is_finite()
        || (overwrite && number == 0.0 && !significant_digits.is_empty())
        || (!overwrite
            && significant_digits.len() > 15
            && !(number.fract() != 0.0 && number.to_string() == raw))
    {
        return Err(Unsupported("decimal cannot be preserved at Excel precision").into());
    }
    Ok(raw.to_owned())
}

pub(super) fn sha256_file(path: &Path) -> Result<[u8; 32]> {
    let mut file = File::open(path).context("open source for fingerprint")?;
    let mut digest = Sha256::new();
    let mut chunk = [0; 64 * 1024];
    loop {
        let size = file
            .read(&mut chunk)
            .context("read source for fingerprint")?;
        if size == 0 {
            return Ok(digest.finalize().into());
        }
        digest.update(&chunk[..size]);
    }
}

fn hex_digest(bytes: [u8; 32]) -> String {
    bytes.iter().map(|byte| format!("{byte:02x}")).collect()
}

#[derive(Default)]
struct Batch {
    cells: Vec<XlsxBatchCell>,
    fills: Vec<XlsxFillCell>,
    row_deletions: Vec<XlsxDeleteRows>,
    structural: Vec<StructuralOperation>,
    renames: Vec<XlsxRenameSheet>,
    workbook: Vec<WorkbookEdit>,
}

fn is_workbook_edit(operation: &Operation) -> bool {
    match operation {
        Operation::ReplaceHeaderText { .. } => true,
        Operation::EditPlanOperation { operation, .. } => !matches!(
            operation,
            PlanOperation::SetCellValue { .. }
                | PlanOperation::SetFormulaText { .. }
                | PlanOperation::SetCellFillColor { .. }
                | PlanOperation::DeleteRows { .. }
                | PlanOperation::InsertRows { .. }
                | PlanOperation::RenameSheet { .. }
                | PlanOperation::Unsupported
        ),
        _ => false,
    }
}

fn workbook_edit(operation: Operation) -> Result<WorkbookEdit> {
    if plan_row_edit(&operation).is_some() {
        return Ok(WorkbookEdit::Rows(structural_operation(operation)?));
    }
    if !is_workbook_edit(&operation) {
        return match operation {
            Operation::EditPlanOperation {
                operation: PlanOperation::RenameSheet { old_name, new_name },
                write_mode: PlanWriteMode::Append,
            } => Ok(WorkbookEdit::Rename(XlsxRenameSheet {
                sheet: old_name,
                new_name,
            })),
            value => Ok(WorkbookEdit::Write(value.into_edit()?)),
        };
    }
    let operation = match operation {
        Operation::EditPlanOperation {
            operation,
            write_mode: PlanWriteMode::Append,
        } => operation,
        Operation::ReplaceHeaderText {
            sheet,
            search,
            replacement,
        } => {
            return Ok(WorkbookEdit::Header {
                sheet,
                search,
                replacement,
            });
        }
        _ => return Err(Unsupported("workbook edits do not accept an overwrite mode").into()),
    };
    Ok(match operation {
        PlanOperation::CreateSheet { name } => WorkbookEdit::Create { name, index: None },
        PlanOperation::CreateSheetAt { name, index } => WorkbookEdit::Create {
            name,
            index: Some(index),
        },
        PlanOperation::DeleteSheet { name } => WorkbookEdit::Delete { name },
        PlanOperation::SetComment {
            sheet,
            cell,
            text,
            author,
        } => WorkbookEdit::Comment {
            sheet,
            cell,
            text,
            author,
        },
        PlanOperation::SetColumnWidth {
            sheet,
            column_index,
            width,
        } => WorkbookEdit::ColumnWidth {
            sheet,
            column: column_index,
            width,
        },
        PlanOperation::SetRowHeight {
            sheet,
            row_index,
            height,
        } => WorkbookEdit::RowHeight {
            sheet,
            row: row_index,
            height,
        },
        PlanOperation::SetFreezePanes { sheet, cell } => WorkbookEdit::Freeze { sheet, cell },
        PlanOperation::SetAutoFilter { sheet, range } => WorkbookEdit::Filter { sheet, range },
        PlanOperation::SetWorkbookCalculationProperties {
            full_calc_on_load,
            force_full_calc,
        } => WorkbookEdit::Calculation {
            full_calc_on_load,
            force_full_calc,
        },
        PlanOperation::SetPageSettings { sheet, settings } => {
            WorkbookEdit::Page { sheet, settings }
        }
        PlanOperation::ReplaceHeaderText {
            sheet,
            search,
            replacement,
        } => WorkbookEdit::Header {
            sheet,
            search,
            replacement,
        },
        PlanOperation::ImportRange(edit) => WorkbookEdit::Import(edit),
        PlanOperation::CopyRange(edit) => WorkbookEdit::Copy(edit),
        _ => return Err(Unsupported("workbook operation is unsupported").into()),
    })
}

fn plan_row_edit(operation: &Operation) -> Option<bool> {
    match operation {
        Operation::EditPlanOperation {
            operation: PlanOperation::InsertRows { .. },
            ..
        } => Some(true),
        Operation::EditPlanOperation {
            operation: PlanOperation::DeleteRows { .. },
            ..
        } => Some(false),
        _ => None,
    }
}

fn structural_operation(operation: Operation) -> Result<StructuralOperation> {
    let insert = plan_row_edit(&operation);
    match operation {
        Operation::EditPlanOperation {
            operation:
                PlanOperation::DeleteRows {
                    sheet,
                    first_row,
                    count,
                }
                | PlanOperation::InsertRows {
                    sheet,
                    first_row,
                    count,
                },
            write_mode: PlanWriteMode::Append,
        } => Ok(StructuralOperation::Rows {
            edit: XlsxDeleteRows {
                sheet,
                first_row,
                count,
            },
            insert: insert.context("missing row operation kind")?,
        }),
        other => Ok(StructuralOperation::Write(other.into_edit()?)),
    }
}

fn operations(
    inline: Vec<Operation>,
    sidecar: Option<PathBuf>,
    fingerprint: Option<String>,
) -> Result<Batch> {
    let raw = if let Some(path) = sidecar {
        let fingerprint = fingerprint.context("missing operations sidecar SHA-256")?;
        ensure!(inline.is_empty(), "ambiguous inline and sidecar operations");
        ensure!(
            path.is_absolute() && fs::metadata(&path)?.is_file(),
            "operations sidecar must be an absolute file path"
        );
        let mut bytes = Vec::new();
        File::open(path)?
            .take(MAX_SIDECAR + 1)
            .read_to_end(&mut bytes)
            .context("read operations sidecar")?;
        ensure!(
            bytes.len() as u64 <= MAX_SIDECAR,
            "operations sidecar exceeds 64 MiB"
        );
        ensure!(
            format!("{:x}", Sha256::digest(&bytes)).eq_ignore_ascii_case(&fingerprint),
            "operations sidecar SHA-256 mismatch"
        );
        serde_json::from_slice(&bytes).context("parse operations sidecar")?
    } else {
        ensure!(
            fingerprint.is_none(),
            "sidecar SHA-256 supplied without a path"
        );
        inline
    };
    ensure!(!raw.is_empty(), "nonempty operations required");
    if raw.iter().any(is_workbook_edit) {
        if raw.iter().any(|op| plan_row_edit(op).is_some()) {
            ensure!(
                raw.iter().filter(|op| is_workbook_edit(op)).all(|op| match op {
                    Operation::EditPlanOperation { operation, .. } => match operation {
                        PlanOperation::ImportRange(import) => import.covers_styles_only(),
                        PlanOperation::SetRowHeight { .. } => true,
                        _ => false,
                    },
                    _ => false,
                }),
                Unsupported("row edits only combine with style-only imports and explicit row heights")
            );
        }
        return Ok(Batch {
            workbook: raw.into_iter().map(workbook_edit).collect::<Result<_>>()?,
            ..Batch::default()
        });
    }
    let has_row_edits = raw.iter().any(|op| plan_row_edit(op).is_some());
    if has_row_edits && !raw.iter().all(|op| plan_row_edit(op) == Some(false)) {
        return Ok(Batch {
            structural: raw
                .into_iter()
                .map(structural_operation)
                .collect::<Result<_>>()?,
            ..Batch::default()
        });
    }
    let mut batch = Batch::default();
    for operation in raw {
        match operation {
            Operation::EditPlanOperation {
                operation: PlanOperation::SetCellFillColor { sheet, cell, argb },
                write_mode: PlanWriteMode::Append,
            } => {
                ensure!(
                    CellCoord::parse(&cell)?.reference() == cell,
                    "cell must use canonical A1 notation"
                );
                batch.fills.push(XlsxFillCell {
                    sheet,
                    address: cell,
                    argb,
                });
            }
            Operation::EditPlanOperation {
                operation:
                    PlanOperation::DeleteRows {
                        sheet,
                        first_row,
                        count,
                    },
                write_mode: PlanWriteMode::Append,
            } => batch.row_deletions.push(XlsxDeleteRows {
                sheet,
                first_row,
                count,
            }),
            Operation::EditPlanOperation {
                operation: PlanOperation::RenameSheet { old_name, new_name },
                write_mode: PlanWriteMode::Append,
            } => batch.renames.push(XlsxRenameSheet {
                sheet: old_name,
                new_name,
            }),
            value => batch.cells.push(value.into_edit()?),
        }
    }
    let active_kinds = [
        batch.cells.is_empty(),
        batch.fills.is_empty(),
        batch.row_deletions.is_empty(),
        batch.renames.is_empty(),
    ]
    .into_iter()
    .filter(|empty| !empty)
    .count();
    ensure!(
        active_kinds == 1,
        Unsupported(
            "fill and worksheet renames each require a separate request from other edit kinds"
        )
    );
    Ok(batch)
}

fn active_sheet(editor: &XlsxEditor) -> Result<usize> {
    let xml = part_text(&editor.parts, &editor.workbook_part)?;
    let doc = Document::parse(&xml).context("parse workbook view")?;
    let active = doc
        .root_element()
        .children()
        .find(|node| node.has_tag_name((MAIN_NS, "bookViews")))
        .and_then(|views| {
            views
                .children()
                .find(|node| node.has_tag_name((MAIN_NS, "workbookView")))
        })
        .and_then(|view| view.attribute("activeTab"))
        .unwrap_or("0")
        .parse()
        .context("invalid active worksheet index")?;
    ensure!(
        active < editor.sheets().len(),
        "active worksheet out of bounds"
    );
    Ok(active)
}

fn exists(path: &Path) -> Result<bool> {
    match fs::symlink_metadata(path) {
        Ok(_) => Ok(true),
        Err(e) if e.kind() == io::ErrorKind::NotFound => Ok(false),
        Err(e) => Err(e.into()),
    }
}

pub(super) fn update_overwrite_caches(
    editor: &mut XlsxEditor,
    edits: &[XlsxBatchCell],
) -> Result<Value> {
    let plan = editor.invalidate_literal_edit_caches(
        edits
            .iter()
            .map(|cell| (cell.edit.sheet.as_str(), cell.edit.address.as_str())),
    );
    let report = match plan {
        Ok(result) if result.affected.is_empty() => {
            return Ok(json!({ "status": "preserved", "affected_count": 0 }));
        }
        Ok(result) => json!({
            "status": "invalidated",
            "affected_count": result.affected.len(),
        }),
        Err(error) => json!({
            "status": "marked_for_recalculation",
            "reason": error.to_string().chars().take(512).collect::<String>(),
        }),
    };
    let workbook = editor.workbook_part.clone();
    let xml = part_text(&editor.parts, &workbook)?;
    let xml = upsert_root_child(
        &xml,
        "calcPr",
        &BTreeMap::from([
            ("fullCalcOnLoad".to_owned(), "1".to_owned()),
            ("forceFullCalc".to_owned(), "1".to_owned()),
        ]),
        &BTreeSet::new(),
        "",
        workbook_order(),
    )?;
    editor.set_part_text(&workbook, &xml)?;
    Ok(report)
}

fn matches_edit(record: &CellRecord, expected: &XlsxAppendValue) -> bool {
    let stored = record.value.as_deref();
    let kind = record.value_type.as_deref();
    let numeric = record.formula.is_none() && matches!(kind, None | Some("n"));
    match expected {
        XlsxAppendValue::Literal(CellValue::Text(text)) => {
            record.formula.is_none() && kind == Some("inlineStr") && stored == Some(text.as_str())
        }
        XlsxAppendValue::Literal(CellValue::Number(number))
        | XlsxAppendValue::DateTime { serial: number, .. } => {
            numeric && stored == Some(number.as_str())
        }
        XlsxAppendValue::Literal(CellValue::Boolean(value)) => {
            record.formula.is_none()
                && kind == Some("b")
                && stored == Some(if *value { "1" } else { "0" })
        }
        XlsxAppendValue::Literal(CellValue::Blank) => numeric && stored.is_none_or(str::is_empty),
        XlsxAppendValue::Literal(CellValue::Error(error)) => {
            record.formula.is_none() && kind == Some("e") && stored == Some(error.as_str())
        }
        XlsxAppendValue::Formula(formula) => {
            record.formula.as_deref() == Some(formula.strip_prefix('=').unwrap_or(formula))
        }
    }
}

fn reopen_candidate(path: &Path, expected: &XlsxEditor, active: usize) -> Result<XlsxEditor> {
    let actual = XlsxEditor::read_archive(None, File::open(path)?, None)?;
    ensure!(
        expected.parts.len() == actual.parts.len()
            && expected
                .parts
                .iter()
                .zip(&actual.parts)
                .all(|(a, b)| a.name == b.name && a.bytes == b.bytes),
        "serialized package differs from the staged parts"
    );
    ensure!(
        active_sheet(&actual)? == active,
        "candidate active worksheet changed"
    );
    ensure!(
        actual
            .sheets()
            .iter()
            .map(|sheet| &sheet.name)
            .eq(expected.sheets().iter().map(|sheet| &sheet.name)),
        "reopened worksheet order and identities differ"
    );
    Ok(actual)
}

struct MacroPackagePreservation {
    protected: BTreeMap<String, [u8; 32]>,
    calculation_chain: Option<(String, [u8; 32])>,
    workbook_without_calculation: String,
    sheet_properties: Vec<Option<String>>,
}

impl MacroPackagePreservation {
    fn capture(editor: &XlsxEditor) -> Result<Self> {
        ensure!(
            !editor.parts.iter().any(|part| {
                let name = part.name.to_ascii_lowercase();
                name.starts_with("_xmlsignatures/")
                    || name.contains("/_xmlsignatures/")
                    || name.contains("vbaprojectsignature")
            }),
            "signed XLSM packages cannot be edited without invalidating a signature"
        );
        let sheets: BTreeSet<_> = editor.sheets().iter().map(|sheet| sheet.part.as_str()).collect();
        // Allow changes to worksheet XML and the styles edited by the cell operations.
        // Everything else, including every VBA/control relationship and binary, must match.
        let mut protected: BTreeMap<_, _> = editor.parts.iter()
            .filter(|part| part.name != editor.workbook_part
                && editor.styles_part.as_ref() != Some(&part.name)
                && !sheets.contains(part.name.as_str()))
            .map(|part| (part.name.clone(), Sha256::digest(&part.bytes).into()))
            .collect();
        // Cached formulas may invalidate Excel's calculation chain. Normalize only
        // the chain's own part, relationship and content-type override.
        let mut chain_metadata = Vec::new();
        let calculation_chain = editor.prepare_calculation_chain_removal(&mut chain_metadata)?
            .map(|chain| {
                let digest = protected.remove(&chain).context("calculation chain is not inventoried")?;
                Ok::<_, anyhow::Error>((chain, digest))
            }).transpose()?;
        for (name, xml) in chain_metadata {
            protected.insert(name, Sha256::digest(xml.as_bytes()).into());
        }
        let mut workbook = part_text(&editor.parts, &editor.workbook_part)?;
        let calculation = Document::parse(&workbook)?.root_element().children()
            .find(|node| node.has_tag_name((MAIN_NS, "calcPr")))
            .map(|node| node.range());
        if let Some(range) = calculation {
            workbook.replace_range(range, "");
        }
        let sheet_properties = editor.sheets().iter().map(|sheet| {
            let xml = part_text(&editor.parts, &sheet.part)?;
            let document = Document::parse(&xml)?;
            Ok(document.root_element().children()
                .find(|node| node.has_tag_name((MAIN_NS, "sheetPr")))
                .map(|node| xml[node.range()].to_owned()))
        }).collect::<Result<_>>()?;
        Ok(Self { protected, calculation_chain, workbook_without_calculation: workbook, sheet_properties })
    }

    fn verify(&self, candidate: &XlsxEditor) -> Result<()> {
        let actual = Self::capture(candidate)?;
        ensure!(actual.calculation_chain.is_none() || self.calculation_chain == actual.calculation_chain,
            "XLSM gained a new or modified calculation chain");
        if let Some(name) = self.protected.keys().chain(actual.protected.keys()).find(|name| {
            self.protected.get(*name) != actual.protected.get(*name)
        }) {
            anyhow::bail!("XLSM protected ZIP part changed: {name}");
        }
        ensure!(self.workbook_without_calculation == actual.workbook_without_calculation,
            "XLSM workbook metadata outside calcPr changed");
        ensure!(self.sheet_properties == actual.sheet_properties, "XLSM worksheet properties changed");
        Ok(())
    }
}

fn validate_values(actual: &XlsxEditor, edits: &[XlsxBatchCell]) -> Result<()> {
    let mut destinations = BTreeMap::<&str, BTreeMap<&str, &XlsxAppendValue>>::new();
    for cell in edits {
        destinations
            .entry(&cell.edit.sheet)
            .or_default()
            .insert(&cell.edit.address, &cell.edit.value);
    }
    for (sheet, mut pending) in destinations {
        let part = &actual.sheet(sheet)?.part;
        let xml = part_text(&actual.parts, part)?;
        let doc = Document::parse(&xml)?;
        for cell in doc
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "c")))
        {
            let Some(address) = cell.attribute("r") else {
                continue;
            };
            if let Some(value) = pending.remove(address) {
                let record = actual.cell_record(&doc, cell, CellCoord::parse(address)?)?;
                ensure!(
                    matches_edit(&record, value),
                    "candidate value/type mismatch at {sheet:?}!{address}"
                );
            }
        }
        ensure!(
            pending.is_empty(),
            "candidate missing planned cells on worksheet {sheet:?}"
        );
    }
    Ok(())
}

fn process(request: Request, attempts: &mut u32) -> Result<Value> {
    if request.protocol_version != PROTOCOL_VERSION {
        return Err(Unsupported("unsupported protocol version").into());
    }
    let pid = std::process::id();
    match request.method.as_str() {
        "Ping" => {
            return Ok(json!({
                "request_id": request.request_id, "ok": true, "pid": pid, "attempts": attempts
            }));
        }
        "Modify" => {}
        _ => return Err(Unsupported("use Modify for XLSX cell edits or Ping for health").into()),
    }
    let total = Instant::now();
    let input = request.input.context("missing input path")?;
    let candidate = request.candidate.context("missing candidate path")?;
    ensure!(
        input.is_absolute() && candidate.is_absolute(),
        "input and candidate require absolute paths"
    );
    let extension_is = |path: &Path, format: &str| {
        path.extension().is_some_and(|ext| ext.eq_ignore_ascii_case(format))
    };
    let macro_workbook = extension_is(&input, "xlsm");
    let format = if macro_workbook { "xlsm" } else { "xlsx" };
    if !extension_is(&input, format) || !extension_is(&candidate, format) {
        return Err(Unsupported("cell edits require matching XLSX or XLSM input and candidate formats").into());
    }
    ensure!(!exists(&candidate)?, "candidate already exists");
    if *attempts >= MAX_ATTEMPTS {
        return Err(Unsupported("worker draining; start another process").into());
    }
    let batch = operations(
        request.operations.context("missing operations array")?,
        request.operations_file,
        request.operations_sha256,
    )?;
    let overwrite_cells = batch
        .cells
        .iter()
        .filter(|cell| matches!(cell.mode, XlsxWriteMode::OverwriteExisting))
        .count();
    let has_fills = !batch.fills.is_empty();
    let has_deletions = !batch.row_deletions.is_empty();
    let has_structural = !batch.structural.is_empty();
    let has_renames = !batch.renames.is_empty();
    let has_workbook = !batch.workbook.is_empty();
    let checked = macro_workbook || has_fills
        || has_deletions
        || has_structural
        || has_renames
        || has_workbook
        || overwrite_cells != 0;

    *attempts += 1;
    let loading = Instant::now();
    let source_hash = sha256_file(&input)?;
    let mut editor = crate::xlsx_workbook_batch::open_import_source(&input)?;
    let import_sources = ImportSources::prepare(&batch.workbook)?;
    let content_types = part_text(&editor.parts, "[Content_Types].xml")?;
    if !macro_workbook && (content_types.to_ascii_lowercase().contains("macroenabled")
        || editor.parts.iter().any(|p| p.name.to_ascii_lowercase().ends_with("/vbaproject.bin")))
    {
        anyhow::bail!("macro-enabled input must use the .xlsm extension");
    }
    let macro_preservation = macro_workbook.then(|| MacroPackagePreservation::capture(&editor)).transpose()?;
    if macro_workbook && (has_deletions || has_structural || has_renames
        || batch.workbook.iter().any(|edit| !matches!(edit, WorkbookEdit::Header { .. })))
    {
        return Err(Unsupported("XLSM supports cell writes, fills and header text edits; structural edits may affect VBA bindings").into());
    }
    let active = active_sheet(&editor)?;
    let sheets: Vec<_> = editor
        .sheets()
        .iter()
        .map(|sheet| sheet.name.clone())
        .collect();
    let load_ms = loading.elapsed().as_secs_f64() * 1000.0;
    let transforming = Instant::now();
    let deleted = if has_deletions {
        Some(
            editor
                .apply_delete_batch(&batch.row_deletions)
                .context(Unsupported(
                    "row deletion batch is unsupported before writing",
                ))?,
        )
    } else {
        None
    };
    let structural = if has_structural {
        Some(
            editor
                .apply_structural_batch(batch.structural)
                .context(Unsupported(
                    "ordered row batch is unsupported before writing",
                ))?,
        )
    } else {
        None
    };
    let workbook = if has_workbook {
        Some(
            editor
                .apply_workbook_batch(batch.workbook, &import_sources)
                .context(Unsupported("workbook batch is unsupported before writing"))?,
        )
    } else {
        None
    };
    let cache_report = if let Some(summary) = &deleted {
        Some(json!({
            "status": if summary.cleared_caches == 0 { "preserved" } else { "invalidated" },
            "affected_count": summary.cleared_caches,
            "recalculate_on_open": summary.requires_recalc,
        }))
    } else if let Some(summary) = &structural {
        Some(json!({
            "status": if summary.cleared_caches == 0 { "preserved" } else { "invalidated" },
            "affected_count": summary.cleared_caches,
            "recalculate_on_open": summary.requires_recalc,
        }))
    } else if let Some(summary) = &workbook {
        let status = if summary.marked_for_recalculation {
            "marked_for_recalculation"
        } else if summary.invalidated_caches != 0 {
            "invalidated"
        } else {
            "preserved"
        };
        Some(json!({ "status": status, "affected_count": summary.invalidated_caches }))
    } else if has_renames {
        editor
            .apply_rename_batch(&batch.renames)
            .context(Unsupported(
                "worksheet rename batch is unsupported before writing",
            ))?;
        Some(json!({ "status": "preserved", "affected_count": 0 }))
    } else if has_fills {
        editor
            .apply_fill_batch(&batch.fills)
            .context(Unsupported("fill batch is unsupported before writing"))?;
        Some(json!({ "status": "preserved", "affected_count": 0 }))
    } else if overwrite_cells == 0 {
        editor.apply_cell_batch(&batch.cells)?;
        None
    } else {
        editor
            .apply_cell_batch(&batch.cells)
            .context(Unsupported("batch is unsupported before writing"))?;
        Some(update_overwrite_caches(&mut editor, &batch.cells)?)
    };
    let transform_ms = transforming.elapsed().as_secs_f64() * 1000.0;
    let output_sheets: Vec<_> = editor.sheets().iter().map(|sheet| &sheet.name).collect();
    let output_active = if has_workbook {
        active_sheet(&editor)?
    } else {
        active
    };
    ensure!(
        sha256_file(&input)? == source_hash,
        "source changed during editing"
    );
    let mut reply = json!({
        "request_id": request.request_id,
        "run_id": request.run_id,
        "ok": true,
        "candidate": candidate,
        "evaluation_output": false,
        "source_sheets": sheets,
        "source_active_index": active,
        "output_sheets": output_sheets,
        "output_active_index": output_active,
        "load_ms": load_ms,
        "transform_ms": transform_ms,
        "pid": pid,
        "attempts": attempts,
        "draining": *attempts == MAX_ATTEMPTS,
    });
    if let Some(cache_report) = cache_report {
        if let Some(summary) = &deleted {
            reply["deleted_rows"] = json!(summary.requested_rows);
            reply["delete_ranges"] = json!(batch.row_deletions.len());
        } else if let Some(summary) = &structural {
            reply["deleted_rows"] = json!(summary.deleted_rows);
            reply["inserted_rows"] = json!(summary.inserted_rows);
            reply["delete_ranges"] = json!(summary.delete_ranges);
            reply["insert_ranges"] = json!(summary.insert_ranges);
            reply["written_cells"] = json!(summary.written_cells);
        } else if has_renames {
            reply["renamed_sheets"] = json!(sheets
                .iter()
                .zip(&output_sheets)
                .filter(|(old, new)| old.as_str() != new.as_str())
                .count());
        } else if let Some(summary) = &workbook {
            reply["operation_count"] = json!(summary.operations);
            reply["imported_cells"] = json!(summary.imported_cells);
            reply["imported_formula_caches"] = json!(summary.imported_formula_caches);
            reply["copied_cells"] = json!(summary.copied_cells);
            reply["header_replacements"] = json!(summary.header_replacements);
        } else if has_fills {
            reply["fill_cells"] = json!(batch.fills.len());
        } else {
            reply["append_cells"] = json!(batch.cells.len() - overwrite_cells);
            reply["overwrite_cells"] = json!(overwrite_cells);
        }
        reply["formula_cache"] = cache_report;
        reply["input_sha256"] = json!(hex_digest(source_hash));
    }
    let saving = Instant::now();
    xlsx_publish::publish_new_checked(
        &candidate,
        |file| editor.write_package(file),
        |staged| {
            if checked {
                let started = Instant::now();
                let actual = reopen_candidate(staged, &editor, output_active)
                    .context(CandidateValidation)?;
                if let Some(original) = &macro_preservation {
                    original.verify(&actual).context(CandidateValidation)?;
                }
                if let Some(summary) = &deleted {
                    actual
                        .verify_delete_batch(&batch.row_deletions, summary)
                        .context(CandidateValidation)?;
                } else if let Some(summary) = &structural {
                    actual
                        .verify_structural_batch(summary)
                        .context(CandidateValidation)?;
                    validate_values(&actual, &summary.final_writes).context(CandidateValidation)?;
                } else if has_fills {
                    actual
                        .verify_fill_batch(&batch.fills)
                        .context(CandidateValidation)?;
                } else if !has_renames && !has_workbook {
                    validate_values(&actual, &batch.cells).context(CandidateValidation)?;
                }
                reply["candidate_sha256"] = json!(hex_digest(
                    sha256_file(staged).context(CandidateValidation)?
                ));
                reply["validation_ms"] = json!(started.elapsed().as_secs_f64() * 1000.0);
            }
            ensure!(
                sha256_file(&input)? == source_hash,
                "source changed before publication"
            );
            import_sources.verify()?;
            reply["save_ms"] = json!(saving.elapsed().as_secs_f64() * 1000.0);
            reply["processing_ms"] = json!(total.elapsed().as_secs_f64() * 1000.0);
            ensure!(
                serde_json::to_vec(&reply)?.len() <= MAX_RESPONSE,
                "worker response exceeds 1 MiB"
            );
            Ok(reply)
        },
    )
}

fn emit(output: &mut impl Write, value: &Value) -> Result<()> {
    serde_json::to_writer(&mut *output, value).context("serialize worker response")?;
    output.write_all(b"\n")?;
    output.flush()?;
    Ok(())
}

/// Apply the same candidate transaction as the command-line service in the
/// caller's process. The operation payload is passed in memory.
pub fn modify_in_process(
    request_id: &str,
    run_id: &str,
    input: &Path,
    candidate: &Path,
    operations: Value,
) -> Value {
    let mut attempts = 0;
    let result = serde_json::from_value(operations)
        .context("decode in-process operations")
        .and_then(|operations| process(Request {
            protocol_version: PROTOCOL_VERSION,
            request_id: request_id.to_owned(),
            run_id: run_id.to_owned(),
            method: "Modify".to_owned(),
            input: Some(input.to_path_buf()),
            candidate: Some(candidate.to_path_buf()),
            operations: Some(operations),
            operations_file: None,
            operations_sha256: None,
            _verify_content: None,
        }, &mut attempts));
    result.unwrap_or_else(|error| failure(json!(request_id), json!(run_id), error, attempts))
}

fn failure(request_id: Value, run_id: Value, error: anyhow::Error, attempts: u32) -> Value {
    json!({
        "request_id": request_id,
        "run_id": run_id,
        "ok": false,
        "code": if error.is::<Unsupported>() {
            "UNSUPPORTED"
        } else if error.is::<CandidateValidation>() {
            "CANDIDATE_VALIDATION_FAILED"
        } else {
            "ENGINE_ERROR"
        },
        "message": format!("{error:#}"),
        "pid": std::process::id(),
        "attempts": attempts,
        "draining": attempts == MAX_ATTEMPTS,
    })
}

/// Processes the same JSON request and reply as the Worker v1 stdio protocol.
/// Each independent caller owns a session and observes the returned drain flag.
#[derive(Default)]
pub struct WorkerSession {
    attempts: u32,
}

impl WorkerSession {
    pub fn execute(&mut self, payload: &[u8]) -> Value {
        let reply = if payload.len() > MAX_REQUEST {
            failure(
                Value::Null,
                Value::Null,
                anyhow::anyhow!("request exceeds 1 MiB"),
                self.attempts,
            )
        } else {
            match serde_json::from_slice::<Request>(payload) {
                Ok(request) => {
                    let id = json!(request.request_id);
                    let run = json!(request.run_id);
                    match process(request, &mut self.attempts) {
                        Ok(reply) => reply,
                        Err(error) => failure(id, run, error, self.attempts),
                    }
                }
                Err(error) => {
                    let parsed = serde_json::from_slice::<Value>(payload).unwrap_or_default();
                    failure(
                        parsed["request_id"].clone(),
                        parsed["run_id"].clone(),
                        error.into(),
                        self.attempts,
                    )
                }
            }
        };
        match serde_json::to_vec(&reply) {
            Ok(bytes) if bytes.len() <= MAX_RESPONSE => reply,
            _ => failure(
                Value::Null,
                Value::Null,
                anyhow::anyhow!("worker response exceeds 1 MiB"),
                self.attempts,
            ),
        }
    }
}

fn serve(mut input: impl BufRead, mut output: impl Write) -> Result<()> {
    emit(
        &mut output,
        &json!({
            "ready": true,
            "protocol_version": PROTOCOL_VERSION,
            "engine": ENGINE,
            "sdk": env!("CARGO_PKG_VERSION"),
            "pid": std::process::id(),
            "evaluation_mode": false,
            "max_attempts": MAX_ATTEMPTS,
        }),
    )?;
    let mut session = WorkerSession::default();
    let mut line = Vec::new();
    loop {
        line.clear();
        if (&mut input)
            .take((MAX_REQUEST + 2) as u64)
            .read_until(b'\n', &mut line)?
            == 0
        {
            return Ok(());
        }
        let ended = line.last() == Some(&b'\n');
        let payload = line.strip_suffix(b"\n").unwrap_or(&line);
        let payload = payload.strip_suffix(b"\r").unwrap_or(payload);
        if payload.len() > MAX_REQUEST && !ended {
            input.skip_until(b'\n')?;
        }
        emit(&mut output, &session.execute(payload))?;
    }
}

/// Serve Aspose Worker v1 for XLSX append, overwrite, fill and ordered row edits.
pub fn run() -> Result<()> {
    serve(io::stdin().lock(), io::stdout().lock())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn failure_classes_distinguish_rejection_execution_and_candidate_validation() {
        let errors = [
            (
                anyhow::anyhow!("formula destination").context(Unsupported("write refused")),
                "UNSUPPORTED",
            ),
            (anyhow::anyhow!("source changed"), "ENGINE_ERROR"),
            (
                anyhow::anyhow!("typed value mismatch").context(CandidateValidation),
                "CANDIDATE_VALIDATION_FAILED",
            ),
        ];
        for (error, code) in errors {
            let response = failure(json!("request"), json!("run"), error, 1);
            assert_eq!(response["code"], code);
            assert_eq!(response["request_id"], "request");
            assert_eq!(response["ok"], false);
            assert!(response.get("candidate").is_none());
        }
    }
}
