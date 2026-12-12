//! Explicit calculation of a bounded subset of XLSX formulas.
use super::{part_text, CellCoord, XlsxEditor, WorksheetAxis, MAIN_NS};
use anyhow::{bail, ensure, Context, Result};
use calamine::{Data, Reader, Xlsx};
use roxmltree::{Document, Node};
use std::{
    borrow::Cow,
    collections::{BTreeMap, BTreeSet},
    fs,
    io::Cursor,
    path::Path,
    sync::{Arc, OnceLock},
};

mod address_functions;
mod cache_invalidation;
mod coordinates;
mod data_table;
mod date;
mod decimal;
mod dynamic;
mod financial;
mod formulatext;
mod iteration;
mod legacy_array;
mod names;
mod read_history;
mod refs;
mod rich_error;
mod row_function;
pub(crate) mod shared;
mod structured;
mod subtotal;
mod syntax;
mod text;
mod writeback;
pub use cache_invalidation::CacheInvalidation;
use read_history::{ReadCheckpoint, ReadEffect, ReadHistory, ReadKind, ReadPrefix};
use refs::{Area, Operand};
use syntax::{Binary, Expr, Reference, Unary};
pub use writeback::recalculate_copy;

const MAX_DEPTH: usize = 128;
const MAX_VISITS: usize = 250_000;
type Position = (u32, u32);
type Address = (usize, Position);

/// The platform lacks an Excel-compatible text comparer.
#[derive(Debug)]
pub struct TextCollationUnavailable;

impl std::fmt::Display for TextCollationUnavailable {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("text collation is unavailable for this comparison on this platform")
    }
}

impl std::error::Error for TextCollationUnavailable {}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum CalculationError {
    Div0,
    NA,
    Name,
    Null,
    Num,
    Ref,
    Value,
    GettingData,
    Spill,
}

impl From<calamine::CellErrorType> for CalculationError {
    fn from(error: calamine::CellErrorType) -> Self {
        use calamine::CellErrorType;
        match error {
            CellErrorType::Div0 => Self::Div0,
            CellErrorType::NA => Self::NA,
            CellErrorType::Name => Self::Name,
            CellErrorType::Null => Self::Null,
            CellErrorType::Num => Self::Num,
            CellErrorType::Ref => Self::Ref,
            CellErrorType::Value => Self::Value,
            CellErrorType::GettingData => Self::GettingData,
        }
    }
}

impl std::fmt::Display for CalculationError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(match self {
            Self::Div0 => "#DIV/0!",
            Self::NA => "#N/A",
            Self::Name => "#NAME?",
            Self::Null => "#NULL!",
            Self::Num => "#NUM!",
            Self::Ref => "#REF!",
            Self::Value => "#VALUE!",
            Self::GettingData => "#DATA!",
            Self::Spill => "#SPILL!",
        })
    }
}

#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    Blank,
    Number(f64),
    Boolean(bool),
    Text(String),
    Utf16Text(Vec<u16>),
    Error(CalculationError),
}

#[derive(Debug, PartialEq)]
pub struct Preview {
    pub cell: String,
    pub cached: Value,
    pub calculated: Value,
}

pub struct NumericEdit {
    pub sheet: String,
    pub cell: String,
    pub number: f64,
}

pub struct Scenario {
    pub initial: Vec<Preview>,
    pub steps: Vec<ScenarioStep>,
}

pub struct ScenarioStep {
    pub invalidated: Vec<(String, String)>,
    pub results: Vec<Preview>,
}

struct Sheet {
    name: String,
    values: BTreeMap<Position, Data>,
    formulas: BTreeMap<Position, Formula>,
    excluded: Vec<(CellCoord, CellCoord)>,
}

struct Formula {
    text: Arc<str>,
    offset: (i32, i32),
    contains_subtotal: OnceLock<bool>,
}

impl Formula {
    fn ordinary(text: String) -> Self {
        Self {
            text: text.into(),
            offset: (0, 0),
            contains_subtotal: OnceLock::new(),
        }
    }
}

/// Calculate the requested cells against a single read-only snapshot of an XLSX file.
/// Explicitly enabled circular iteration uses stored caches as initial values.
pub fn preview(input: &Path, sheet: &str, cells: &[String]) -> Result<Vec<Preview>> {
    Calculation::open(input)?.preview(sheet, cells)
}

/// Calculate once, apply each numeric edit in memory, and report invalidated formulas and results.
pub fn what_if(
    input: &Path,
    sheet: &str,
    cells: &[String],
    edits: &[NumericEdit],
) -> Result<Scenario> {
    ensure!(!edits.is_empty(), "provide at least one numeric edit");
    let mut calc = Calculation::open(input)?;
    let initial = calc.preview(sheet, cells)?;
    let steps = edits
        .iter()
        .map(|edit| {
            let invalidated = calc.edit(edit)?;
            let results = calc.preview(sheet, cells)?;
            Ok(ScenarioStep {
                invalidated,
                results,
            })
        })
        .collect::<Result<_>>()?;
    Ok(Scenario { initial, steps })
}

fn read_snapshot(input: &Path) -> Result<Vec<u8>> {
    ensure!(
        input
            .extension()
            .and_then(|ext| ext.to_str())
            .is_some_and(|ext| ext.eq_ignore_ascii_case("xlsx")),
        "independent calculation accepts .xlsx only"
    );
    fs::read(input).with_context(|| format!("read {}", input.display()))
}

fn prepare_calculation_worksheet(xml: &str, doc: &Document<'_>) -> Result<Option<String>> {
    let coordinates = coordinates::normalize_worksheet(xml, doc)?;
    let positioned = coordinates.as_deref().unwrap_or(xml);
    let positioned_doc = coordinates.as_deref().map(Document::parse).transpose()?;
    let positioned_doc = positioned_doc.as_ref().unwrap_or(doc);
    let shared = shared::normalize_ranges(positioned, positioned_doc)?;
    let grouped = shared.as_deref().unwrap_or(positioned);
    let grouped_doc = shared.as_deref().map(Document::parse).transpose()?;
    Ok(
        remove_invalid_formulas(grouped, grouped_doc.as_ref().unwrap_or(positioned_doc))
            .or(shared)
            .or(coordinates),
    )
}

fn remove_invalid_formulas(xml: &str, doc: &Document<'_>) -> Option<String> {
    let edits: Vec<_> = doc
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "f")))
        .filter(|formula| {
            if !matches!(formula.attribute("t"), None | Some("normal"))
                || !formula.parent().is_some_and(|cell| {
                    cell.has_tag_name((MAIN_NS, "c"))
                        && cell
                            .children()
                            .any(|node| node.has_tag_name((MAIN_NS, "v")))
                })
            {
                return false;
            }
            let raw = formula_content(*formula);
            let start = raw.trim_start().trim_start_matches('=').trim_start();
            let Some((name, _)) = start.split_once('(') else {
                return false;
            };
            let name = name.trim_end();
            if !["ROW", "FORMULATEXT", "_XLFN.FORMULATEXT"]
                .into_iter()
                .any(|function| name.eq_ignore_ascii_case(function))
            {
                return false;
            }
            match formula_text(&raw).and_then(|text| syntax::parse(&text, (0, 0))) {
                Ok(Expr::Call(name, args)) if name == "ROW" => args.len() > 1,
                Ok(Expr::Call(name, args))
                    if matches!(name.as_str(), "FORMULATEXT" | "_XLFN.FORMULATEXT") =>
                {
                    args.len() != 1
                }
                _ => false,
            }
        })
        .map(|node| (node.range(), String::new()))
        .collect();
    // In these malformed calls, net48 loads the existing value as a literal.
    (!edits.is_empty()).then(|| crate::apply_xml_edits(xml, edits))
}

fn load_sheets(
    snapshot: &[u8],
    editor: &XlsxEditor,
    dynamic: &mut dynamic::Arrays,
    cell_order: &mut CellOrder,
    tables: &mut data_table::Tables,
    repaired_parts: &mut BTreeMap<String, String>,
) -> Result<Vec<Sheet>> {
    let mut workbook = Xlsx::new(Cursor::new(snapshot)).context("read XLSX cell values")?;
    let metadata = dynamic::metadata_indices(editor)?;
    let rich_spills = rich_error::spill_indices(editor)?;
    editor
        .sheets()
        .iter()
        .enumerate()
        .map(|(sheet_index, info)| {
            let xml = part_text(&editor.parts, &info.part)?;
            let doc = Document::parse(&xml).context("parse calculation worksheet XML")?;
            let repaired = prepare_calculation_worksheet(&xml, &doc)
                .with_context(|| format!("resolve coordinates for worksheet {:?}", info.name))?;
            let data = if let Some(repaired) = &repaired {
                // Decode values and styles with the same reader used by an
                // ordinary workbook, with the logical coordinates in place.
                let mut edits = rich_error::PackageEdits::default();
                edits.replace.insert(info.part.clone(), repaired.clone());
                let cursor = writeback::rewrite_archive(snapshot, Cursor::new(Vec::new()), edits)?;
                let mut view = Xlsx::new(Cursor::new(cursor.into_inner()))?;
                view.worksheet_range(&info.name)
            } else {
                workbook.worksheet_range(&info.name)
            }
            .with_context(|| format!("read values for worksheet {:?}", info.name))?;
            let mut values = BTreeMap::new();
            if let Some((row, col)) = data.start() {
                values.extend(data.used_cells().map(|(r, c, value)| {
                    ((row + r as u32 + 1, col + c as u32 + 1), value.clone())
                }));
            }
            let revised_doc = repaired.as_deref().map(Document::parse).transpose()?;
            let worksheet = revised_doc.as_ref().unwrap_or(&doc).root_element();
            if !rich_spills.is_empty() {
                for cell in worksheet
                    .descendants()
                    .filter(|node| node.has_tag_name((MAIN_NS, "c")))
                {
                    if cell
                        .attribute("vm")
                        .and_then(|value| value.parse().ok())
                        .is_some_and(|index| rich_spills.contains_key(&index))
                    {
                        let at = CellCoord::parse(
                            cell.attribute("r").context("rich error has no address")?,
                        )?;
                        dynamic
                            .original_errors
                            .insert((sheet_index, (at.row, at.col)));
                    }
                }
            }
            let sheet = read_formulas_in_worksheet(
                &info.name,
                worksheet,
                values,
                dynamic,
                sheet_index,
                &metadata,
                Some((cell_order, tables)),
            )
            .with_context(|| format!("read formulas for worksheet {:?}", info.name))?;
            dynamic.verify_sheet(sheet_index, &sheet)?;
            tables.verify_sheet(sheet_index, &sheet, dynamic)?;
            if let Some(repaired) = repaired {
                repaired_parts.insert(info.part.clone(), repaired);
            }
            Ok(sheet)
        })
        .collect()
}

#[cfg(test)]
fn read_formulas(name: &str, xml: &str, values: BTreeMap<Position, Data>) -> Result<Sheet> {
    read_formulas_with_groups(
        name,
        xml,
        values,
        &mut dynamic::Arrays::default(),
        0,
        &BTreeSet::new(),
        None,
    )
}

#[cfg(test)]
fn read_formulas_with_groups(
    name: &str,
    xml: &str,
    values: BTreeMap<Position, Data>,
    dynamic: &mut dynamic::Arrays,
    sheet_index: usize,
    metadata: &BTreeSet<usize>,
    scan: Option<(&mut CellOrder, &mut data_table::Tables)>,
) -> Result<Sheet> {
    let doc = Document::parse(xml).context("parse formula worksheet XML")?;
    read_formulas_in_worksheet(
        name,
        doc.root_element(),
        values,
        dynamic,
        sheet_index,
        metadata,
        scan,
    )
}

fn read_formulas_in_worksheet(
    name: &str,
    worksheet: Node<'_, '_>,
    values: BTreeMap<Position, Data>,
    dynamic: &mut dynamic::Arrays,
    sheet_index: usize,
    metadata: &BTreeSet<usize>,
    mut scan: Option<(&mut CellOrder, &mut data_table::Tables)>,
) -> Result<Sheet> {
    ensure!(
        worksheet.has_tag_name((MAIN_NS, "worksheet")),
        "unqualified worksheet namespace"
    );
    let mut formulas = BTreeMap::new();
    let mut markers = Vec::new();
    let mut inactive_arrays = Vec::new();
    let mut excluded = Vec::new();
    let mut shared = shared::Groups::default();
    let mut seen = BTreeSet::new();
    let mut previous_position = None;
    if let Some(data) = worksheet
        .children()
        .find(|n| n.has_tag_name((MAIN_NS, "sheetData")))
    {
        if let Some((order, _)) = scan.as_mut() {
            order.read_hidden_rows(sheet_index, data);
        }
        for cell in data
            .descendants()
            .filter(|n| n.has_tag_name((MAIN_NS, "c")))
        {
            let address = cell.attribute("r").map(CellCoord::parse);
            if let (Some((order, _)), Some(Ok(at))) = (scan.as_mut(), address.as_ref()) {
                match previous_position {
                    Some((row, col)) if row == at.row && col > at.col => {
                        order.skipped_cells.insert((sheet_index, (row, at.col)));
                    }
                    _ => previous_position = Some((at.row, at.col)),
                }
            }
            let mut nodes = cell.children().filter(|n| n.has_tag_name((MAIN_NS, "f")));
            let Some(formula) = nodes.next() else {
                continue;
            };
            let address = address.context("formula cell has no address")??;
            let position = (address.row, address.col);
            ensure!(
                nodes.next().is_none() && seen.insert(position),
                "duplicate formula at {}",
                address.reference()
            );
            match formula.attribute("t") {
                None if dynamic::is_member_marker(cell, formula) => markers.push(position),
                None | Some("normal") => {
                    formulas.insert(position, Formula::ordinary(formula_content(formula)));
                }
                Some("shared") => shared.record(address, formula)?,
                Some("array")
                    if scan.as_ref().is_some_and(|(order, _)| {
                        order.skipped_cells.contains(&(sheet_index, position))
                    }) && dynamic.is_anchor((sheet_index, position), metadata, cell) =>
                {
                    if let Some(reference) = formula.attribute("ref") {
                        inactive_arrays.push(super::parse_cell_range(reference)?);
                    }
                }
                Some("array")
                    if dynamic.record(sheet_index, metadata, cell, formula, address)? =>
                {
                    formulas.insert(position, Formula::ordinary(formula_content(formula)));
                }
                Some("array")
                    if cell.attribute("cm").is_none()
                        && cell.attribute("vm").is_none()
                        && !scan.as_ref().is_some_and(|(order, _)| {
                            order.skipped_cells.contains(&(sheet_index, position))
                        }) =>
                {
                    dynamic.legacy.record(sheet_index, formula, address)?;
                    formulas.insert(position, Formula::ordinary(formula_content(formula)));
                }
                Some("dataTable")
                    if match &mut scan {
                        Some((_, tables)) => tables.record(sheet_index, position, formula)?,
                        None => false,
                    } => {}
                _ => {
                    let bounds = formula
                        .attribute("ref")
                        .map(super::parse_cell_range)
                        .transpose()?
                        .unwrap_or((address, address));
                    excluded.push(bounds);
                    excluded.push((address, address));
                }
            }
        }
    }
    // Resolve empty markers after all array anchors have been recorded.
    for position @ (row, col) in markers {
        let address = (sheet_index, position);
        if dynamic.members.contains_key(&address) {
            continue;
        }
        if inactive_arrays.iter().any(|(first, last)| {
            (first.row..=last.row).contains(&row) && (first.col..=last.col).contains(&col)
        }) {
            dynamic.inactive_markers.insert(address);
        } else {
            formulas.insert(position, Formula::ordinary(String::new()));
        }
    }
    shared.bind(&mut formulas)?;
    Ok(Sheet {
        name: name.to_owned(),
        values,
        formulas,
        excluded,
    })
}

fn formula_content(node: roxmltree::Node<'_, '_>) -> String {
    node.children()
        .filter(|child| child.is_text())
        .filter_map(|child| child.text())
        .collect()
}

fn formula_text(raw: &str) -> Result<Cow<'_, str>> {
    if !raw.contains("_x") && !raw.contains('\r') {
        return Ok(Cow::Borrowed(raw));
    }
    // Decode each Excel escape once. A protected underscore must not start another escape.
    let mut units = Vec::new();
    let mut start = 0;
    for (at, _) in raw.match_indices("_x") {
        if at < start {
            continue;
        }
        let Some(escape) = raw.get(at + 2..at + 7) else {
            continue;
        };
        let Some(digits) = escape.strip_suffix('_') else {
            continue;
        };
        if digits.len() != 4 || !digits.bytes().all(|digit| digit.is_ascii_hexdigit()) {
            continue;
        }
        units.extend(raw[start..at].encode_utf16());
        units.push(u16::from_str_radix(digits, 16)?);
        start = at + 7;
    }
    units.extend(raw[start..].encode_utf16());
    units.retain(|&unit| unit != u16::from(b'\r'));
    Ok(Cow::Owned(
        String::from_utf16(&units).context("invalid UTF-16 escape in formula")?,
    ))
}

fn read_value(value: Option<&Data>) -> Result<Value> {
    Ok(match value {
        None | Some(Data::Empty) => Value::Blank,
        Some(Data::Int(number)) => Value::Number(*number as f64),
        Some(Data::Float(number)) => numeric_result(*number),
        Some(Data::DateTime(date)) => numeric_result(date.as_f64()),
        Some(Data::Bool(value)) => Value::Boolean(*value),
        Some(Data::String(value)) => Value::Text(value.clone()),
        Some(Data::Error(error)) => Value::Error(error.clone().into()),
        Some(Data::DateTimeIso(_) | Data::DurationIso(_)) => {
            bail!("ISO date/time value outside the calculation preview")
        }
    })
}

#[derive(Clone, Default)]
struct CellOrder {
    skipped_cells: BTreeSet<Address>,
    hidden_rows: Arc<BTreeSet<(usize, u32)>>,
}

struct Calculation {
    sheets: Arc<[Sheet]>,
    repaired_parts: BTreeMap<String, String>,
    cell_order: CellOrder,
    names: Arc<names::Names>,
    date_system: date::DateSystem,
    iteration: Option<iteration::Iteration>,
    volatile: BTreeSet<Address>,
    active_names: BTreeSet<(usize, usize)>,
    memo: BTreeMap<Address, Value>,
    active: BTreeSet<Address>,
    scheduled: BTreeSet<Address>,
    visits_left: usize,
    inputs: BTreeMap<Address, f64>,
    scenario_inputs: BTreeMap<Address, Value>,
    reads: Vec<EvaluationFrame>,
    dependencies: BTreeMap<Address, BTreeSet<Address>>,
    dependents: BTreeMap<Address, BTreeSet<Address>>,
    range_reads: BTreeMap<Address, BTreeSet<Area>>,
    read_history: ReadHistory,
    dynamic: dynamic::Arrays,
    structured_tables: Arc<structured::Tables>,
    tables: Arc<data_table::Tables>,
    active_tables: BTreeSet<Address>,
}

struct EvaluationFrame {
    address: Address,
    dependencies: BTreeSet<Address>,
    ranges: BTreeSet<Area>,
    read_effects: Vec<ReadEffect>,
    read_checkpoint: ReadCheckpoint,
    observed_from: usize,
    in_sumproduct_argument: bool,
    consumes_read_history: bool,
    clock: Option<f64>,
    volatile_dependency: bool,
}

#[derive(Debug)]
struct DeferredFormula {
    address: Address,
    prefix: ReadPrefix,
}

impl std::fmt::Display for DeferredFormula {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(formatter, "resolve formula at {:?}", self.address)
    }
}

impl std::error::Error for DeferredFormula {}

impl Calculation {
    fn open(input: &Path) -> Result<Self> {
        let snapshot = read_snapshot(input)?;
        let editor =
            XlsxEditor::read_archive(Some(input.to_path_buf()), Cursor::new(&snapshot), None)?;
        Self::from_archive(&snapshot, &editor)
    }

    fn from_archive(snapshot: &[u8], editor: &XlsxEditor) -> Result<Self> {
        let xml = part_text(&editor.parts, &editor.workbook_part)?;
        let workbook = Document::parse(&xml).context("read calculation workbook properties")?;
        let mut dynamic = dynamic::Arrays::default();
        let mut cell_order = CellOrder::default();
        let mut tables = data_table::Tables::default();
        let mut repaired_parts = BTreeMap::new();
        let sheets = load_sheets(
            snapshot,
            editor,
            &mut dynamic,
            &mut cell_order,
            &mut tables,
            &mut repaired_parts,
        )?;
        let mut calc = Self::from_sheets(sheets);
        calc.repaired_parts = repaired_parts;
        calc.cell_order = cell_order;
        calc.names = Arc::new(names::Names::read(&workbook, editor.sheets().len())?);
        calc.date_system = date::DateSystem::read(&workbook);
        calc.iteration = iteration::Settings::read(&workbook)?.map(iteration::Iteration::new);
        ensure!(
            calc.iteration.is_none()
                || (dynamic.members.is_empty() && dynamic.legacy.members.is_empty()),
            "iterative array calculation is unsupported"
        );
        dynamic.original = dynamic.members.clone();
        calc.dynamic = dynamic;
        calc.structured_tables = Arc::new(structured::Tables::read(editor)?);
        calc.tables = Arc::new(tables);
        Ok(calc)
    }

    fn from_sheets(sheets: impl Into<Arc<[Sheet]>>) -> Self {
        Self {
            sheets: sheets.into(),
            repaired_parts: BTreeMap::new(),
            cell_order: CellOrder::default(),
            names: Arc::default(),
            date_system: date::DateSystem::default(),
            iteration: None,
            volatile: BTreeSet::new(),
            active_names: BTreeSet::new(),
            memo: BTreeMap::new(),
            active: BTreeSet::new(),
            scheduled: BTreeSet::new(),
            visits_left: MAX_VISITS,
            inputs: BTreeMap::new(),
            scenario_inputs: BTreeMap::new(),
            reads: Vec::new(),
            dependencies: BTreeMap::new(),
            dependents: BTreeMap::new(),
            range_reads: BTreeMap::new(),
            read_history: ReadHistory::default(),
            dynamic: dynamic::Arrays::default(),
            structured_tables: Arc::default(),
            tables: Arc::default(),
            active_tables: BTreeSet::new(),
        }
    }

    fn preview(&mut self, sheet: &str, cells: &[String]) -> Result<Vec<Preview>> {
        ensure!(!cells.is_empty(), "provide at least one cell reference");
        let sheet = self.sheet_index(sheet)?;
        self.visits_left = MAX_VISITS;
        self.settle_iterations()?;
        self.refresh_dynamic_layout()?;
        cells
            .iter()
            .map(|reference| {
                let cell = CellCoord::parse(reference)?;
                let address = (sheet, (cell.row, cell.col));
                let calculated = self.cell(address, 0)?;
                let cached = if self.dynamic.original_errors.contains(&address) {
                    Value::Error(CalculationError::Spill)
                } else {
                    read_value(self.sheets[sheet].values.get(&address.1))?
                };
                Ok(Preview {
                    cell: cell.reference(),
                    cached,
                    calculated,
                })
            })
            .collect()
    }

    fn edit(&mut self, edit: &NumericEdit) -> Result<Vec<(String, String)>> {
        ensure!(
            edit.number.is_finite(),
            "input edit requires a finite number"
        );
        let sheet = self.sheet_index(&edit.sheet)?;
        let cell = CellCoord::parse(&edit.cell)?;
        let position = (cell.row, cell.col);
        let data = &self.sheets[sheet];
        let address = (sheet, position);
        ensure!(
            !data.formulas.contains_key(&position)
                && !data.is_grouped(position)
                && !self.dynamic.members.contains_key(&address)
                && !self.dynamic.legacy.members.contains_key(&address)
                && !self.tables.members.contains_key(&address),
            "what-if edit targets a formula at {}!{}",
            data.name,
            cell.reference()
        );
        self.inputs.insert(address, edit.number);
        let mut invalidated = BTreeSet::new();
        let mut pending = vec![address];
        let iterative = self.iteration.as_mut().map(|state| state.edit(&self.memo));
        let prior_consumers = self.read_history.start_pass();
        for formula in self
            .volatile
            .iter()
            .chain(iterative.into_iter().flatten())
            .copied()
            .chain(prior_consumers)
        {
            if self.memo.remove(&formula).is_some() {
                invalidated.insert(formula);
                pending.push(formula);
            }
        }
        while let Some(changed) = pending.pop() {
            let direct = self.dependents.get(&changed).into_iter().flatten().copied();
            let ranges = self.range_reads.iter().filter_map(|(&formula, ranges)| {
                ranges
                    .iter()
                    .any(|area| area.contains(changed))
                    .then_some(formula)
            });
            for dependent in direct.chain(ranges) {
                if self.memo.remove(&dependent).is_some() {
                    invalidated.insert(dependent);
                    pending.push(dependent);
                }
            }
        }
        self.read_history.discard(&invalidated);
        if !self.dynamic.anchors.is_empty() {
            self.visits_left = MAX_VISITS;
            invalidated.extend(self.refresh_dynamic_layout()?);
        }
        Ok(invalidated
            .into_iter()
            .map(|(sheet, (row, col))| {
                (
                    self.sheets[sheet].name.clone(),
                    CellCoord { row, col }.reference(),
                )
            })
            .collect())
    }

    fn save_reads(&mut self, formula: Address, current: BTreeSet<Address>) {
        if let Some(previous) = self.dependencies.insert(formula, current.clone()) {
            for address in previous.difference(&current) {
                if let Some(dependents) = self.dependents.get_mut(address) {
                    dependents.remove(&formula);
                    if dependents.is_empty() {
                        self.dependents.remove(address);
                    }
                }
            }
        }
        for address in current {
            self.dependents.entry(address).or_default().insert(formula);
        }
    }

    fn record_area_read(&mut self, area: Area, kind: ReadKind) {
        if area.count() > 1 {
            if let Some(frame) = self.reads.last_mut() {
                frame.read_effects.push(ReadEffect::Area(area, kind));
                self.read_history.observe(frame.address, area, kind);
            }
        }
    }

    fn record_provider(&mut self, address: Address) {
        if self.read_history.has_effects(address) {
            if let Some(frame) = self.reads.last_mut() {
                frame.read_effects.push(ReadEffect::Formula(address));
            }
        }
    }

    fn rewind_reads(&mut self, checkpoint: ReadCheckpoint) {
        let replayed = self.read_history.rewind(checkpoint);
        self.invalidate_consumers(replayed);
    }

    fn invalidate_consumers(&mut self, replayed: Vec<Address>) {
        let mut pending: Vec<_> = replayed
            .into_iter()
            .filter(|&address| self.read_history.is_consumer(address))
            .collect();
        let mut invalidated = BTreeSet::new();
        while let Some(address) = pending.pop() {
            if self.memo.remove(&address).is_some() {
                invalidated.insert(address);
                pending.extend(self.dependents.get(&address).into_iter().flatten().copied());
            }
        }
        self.read_history.discard(&invalidated);
    }

    fn sheet_index(&self, name: &str) -> Result<usize> {
        self.sheets
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(name))
            .with_context(|| format!("unknown worksheet {name:?}"))
    }

    fn location(&self, sheet: usize, reference: &Reference) -> Result<Address> {
        Ok((
            reference
                .sheet
                .as_deref()
                .map(|name| self.sheet_index(name))
                .transpose()?
                .unwrap_or(sheet),
            (reference.cell.row, reference.cell.col),
        ))
    }

    fn visit(&mut self, depth: usize) -> Result<()> {
        ensure!(depth < MAX_DEPTH, "calculation preview depth limit");
        self.visits_left = self
            .visits_left
            .checked_sub(1)
            .context("calculation preview visit limit")?;
        Ok(())
    }

    fn cell(&mut self, address: Address, depth: usize) -> Result<Value> {
        self.visit(depth)?;
        if let Some(frame) = self.reads.last_mut() {
            frame.dependencies.insert(address);
        }
        if let Some(value) = self.scenario_inputs.get(&address) {
            return Ok(value.clone());
        }
        if let Some(member) = self.dynamic.legacy.members.get(&address).copied() {
            if member.anchor != address {
                if !member.shadow {
                    self.cell(member.anchor, depth + 1)?;
                }
                return self.dynamic.legacy.result(address);
            }
        }
        if let Some(&anchor) = self.dynamic.members.get(&address) {
            if anchor != address {
                self.cell(anchor, depth + 1)?;
                return self.dynamic.result(anchor, address.1);
            }
        } else if self.cell_order.skipped_cells.contains(&address) {
            // A descending physical cell is absent from the calculation view.
            // Keep its original cached value available for preview and writeback.
            return Ok(self
                .inputs
                .get(&address)
                .map_or(Value::Blank, |&number| Value::Number(number)));
        }
        if let Some(iteration) = &self.iteration {
            if let Some(value) = iteration.resolve(address)? {
                return Ok(value);
            }
        }
        if let Some(value) = self.memo.get(&address) {
            let value = value.clone();
            self.read_history.replay_memo(address);
            self.record_provider(address);
            return Ok(value);
        }
        let (sheet, (row, col)) = address;
        let sheet_data = &self.sheets[sheet];
        let cell = CellCoord { row, col }.reference();
        ensure!(
            !sheet_data.is_grouped((row, col)),
            "unsupported grouped formula at {}!{cell}",
            sheet_data.name
        );
        if !sheet_data.formulas.contains_key(&(row, col))
            && !self.tables.members.contains_key(&address)
        {
            if let Some(number) = self.inputs.get(&address) {
                return Ok(Value::Number(*number));
            }
            if self.dynamic.original.contains_key(&address) {
                return Ok(Value::Blank);
            }
            if self.dynamic.original_errors.contains(&address) {
                return Ok(Value::Error(CalculationError::Spill));
            }
            return read_value(sheet_data.values.get(&(row, col)));
        }
        if self.active.contains(&address) || self.scheduled.contains(&address) {
            if self
                .iteration
                .as_ref()
                .is_some_and(iteration::Iteration::discover)
            {
                return Err(iteration::WaitForIteration.into());
            }
            bail!("circular dependency at {}!{cell}", sheet_data.name);
        }
        if self.reads.is_empty() {
            return self.evaluate_chain(address);
        }
        if depth >= MAX_DEPTH / 2 {
            let checkpoint = self.reads[0].read_checkpoint;
            let prefix = self.read_history.suspend(checkpoint);
            return Err(DeferredFormula { address, prefix }.into());
        }
        let value = self.evaluate_formula(address, depth)?;
        self.record_provider(address);
        Ok(value)
    }

    fn evaluate_chain(&mut self, root: Address) -> Result<Value> {
        let start = self.read_history.checkpoint();
        let mut stack = vec![(root, start)];
        let mut retried = Vec::new();
        self.scheduled.insert(root);
        let result = loop {
            let &(address, resume_at) = stack.last().expect("scheduled formula");
            match self.evaluate_formula(address, 0) {
                Ok(value) => {
                    self.scheduled.remove(&address);
                    stack.pop();
                    if stack.is_empty() {
                        break Ok(value);
                    }
                    // The retry establishes the real read order again.
                    // Keep the child memo and replay its effects when reached.
                    retried.extend(self.read_history.rewind(resume_at));
                }
                Err(error) => {
                    if error.is::<iteration::WaitForIteration>() {
                        if let Some(iteration) = &mut self.iteration {
                            iteration.defer(stack.iter().map(|&(address, _)| address));
                        }
                    }
                    let Some(deferred) = error.downcast_ref::<DeferredFormula>() else {
                        break Err(error);
                    };
                    if !self.scheduled.insert(deferred.address) {
                        break Err(error.context("circular deferred formula"));
                    }
                    let checkpoint = self.read_history.checkpoint();
                    self.read_history.restore(&deferred.prefix);
                    stack.push((deferred.address, checkpoint));
                }
            }
        };
        if result.is_err() {
            retried.extend(self.read_history.rewind(start));
            self.invalidate_consumers(retried);
        }
        self.scheduled.clear();
        result
    }

    fn evaluate_formula(&mut self, address: Address, depth: usize) -> Result<Value> {
        let (sheet, (row, col)) = address;
        let sheet_data = &self.sheets[sheet];
        let cell = CellCoord { row, col }.reference();
        let context = format!("evaluate {}!{cell}", sheet_data.name);
        let checkpoint = self.read_history.checkpoint();
        self.active.insert(address);
        self.reads.push(EvaluationFrame {
            address,
            dependencies: BTreeSet::new(),
            ranges: BTreeSet::new(),
            read_effects: Vec::new(),
            read_checkpoint: checkpoint,
            observed_from: self.read_history.position(),
            in_sumproduct_argument: false,
            consumes_read_history: false,
            clock: None,
            volatile_dependency: false,
        });
        let result = if let Some(&anchor) = self.tables.members.get(&address) {
            self.evaluate_data_table(anchor, address, depth + 1)
        } else {
            let formula = &self.sheets[sheet].formulas[&(row, col)];
            formula_text(&formula.text)
                .and_then(|text| syntax::parse_cell_formula(&text, formula.offset))
                .and_then(|(expr, final_add_or_subtract)| {
                    if self.dynamic.anchors.contains_key(&address) {
                        self.evaluate_dynamic(address, &expr, depth + 1)
                    } else if self.dynamic.legacy.anchors.contains(&address) {
                        self.evaluate_legacy_array(address, &expr, depth + 1)
                    } else {
                        match &expr {
                            Expr::Binary(op, left, right) if final_add_or_subtract => {
                                // Match the normal operand path's visit and depth accounting.
                                self.visit(depth + 1)?;
                                self.eval_binary(sheet, *op, left, right, depth + 3, true)
                            }
                            _ => self.eval_formula(sheet, &expr, depth + 1),
                        }
                    }
                })
        };
        self.active.remove(&address);
        let reads = self.reads.pop().expect("formula read stack");
        if let Some(iteration) = &mut self.iteration {
            if result.as_ref().is_err_and(|error| {
                error.is::<DeferredFormula>() || error.is::<iteration::WaitForIteration>()
            }) {
                iteration.record_interrupted(address, &reads.dependencies);
            }
        }
        if result
            .as_ref()
            .is_err_and(|error| error.is::<iteration::WaitForIteration>())
        {
            if let Some(iteration) = &mut self.iteration {
                iteration.defer([address]);
            }
        }
        let value = match result.with_context(|| context) {
            Ok(Value::Blank) => Value::Number(0.0),
            Ok(value) => value,
            Err(error) => {
                if error.is::<DeferredFormula>() {
                    self.read_history.rewind(checkpoint);
                } else {
                    self.rewind_reads(checkpoint);
                }
                return Err(error);
            }
        };
        self.read_history
            .finish_formula(address, reads.read_effects, reads.consumes_read_history);
        self.save_reads(address, reads.dependencies);
        if reads.ranges.is_empty() {
            self.range_reads.remove(&address);
        } else {
            self.range_reads.insert(address, reads.ranges);
        }
        if reads.clock.is_some() || reads.volatile_dependency {
            self.volatile.insert(address);
        } else {
            self.volatile.remove(&address);
        }
        self.memo.insert(address, value.clone());
        Ok(value)
    }

    fn eval_binary(
        &mut self,
        sheet: usize,
        op: Binary,
        left: &Expr,
        right: &Expr,
        depth: usize,
        final_arithmetic: bool,
    ) -> Result<Value> {
        let left = self.operand(sheet, left, depth)?;
        // Preparing a reference can execute a subexpression. Dereference in
        // value order and preserve deferred dependencies.
        let right = match self.operand(sheet, right, depth) {
            Err(error) if error.is::<DeferredFormula>() => return Err(error),
            outcome => outcome,
        };
        let left = self.evaluate_operand(left, depth)?;
        if matches!(left, Value::Error(_)) {
            return Ok(left);
        }
        let right = self.evaluate_operand(right?, depth)?;
        binary_with_final_rule(op, left, right, final_arithmetic)
    }

    fn eval_scalar(&mut self, sheet: usize, expr: &Expr, depth: usize) -> Result<Value> {
        let next = depth + 1;
        Ok(match expr {
            Expr::Literal(value) => value.clone(),
            Expr::ArrayConstant(_) => bail!("array constant requires an array-aware calculation"),
            Expr::OmittedArgument => Value::Number(0.0),
            Expr::Reference(_)
            | Expr::StructuredReference(_)
            | Expr::Range(_, _)
            | Expr::Intersection(_, _)
            | Expr::Name { .. } => unreachable!(),
            Expr::ThreeDimensionalReference {
                first_sheet,
                last_sheet,
                area,
            } => {
                bail!("unsupported three-dimensional reference {first_sheet}:{last_sheet}!{area:?}")
            }
            Expr::Union(_) => bail!("unsupported union reference"),
            Expr::ReferenceOutsideGrid => {
                bail!("shifted shared formula reference crosses XLSX grid boundary")
            }
            Expr::Unary(op, inner) => unary(*op, self.eval(sheet, inner, next)?),
            Expr::Binary(op, left, right) => {
                self.eval_binary(sheet, *op, left, right, next, false)?
            }
            Expr::Call(name, args) => match (name.as_str(), args.as_slice()) {
                ("IF", [test, yes, otherwise @ ..]) if otherwise.len() <= 1 => {
                    match self.select_if_branch(sheet, test, yes, otherwise.first(), next)? {
                        Ok(Some(selected)) => self.eval(sheet, selected, next)?,
                        Ok(None) => Value::Boolean(false),
                        Err(error) => Value::Error(error),
                    }
                }
                ("IFERROR" | "IFNA" | "_XLFN.IFNA", [value, fallback]) => {
                    let value = self.eval(sheet, value, next)?;
                    if matches!(&value, Value::Error(error)
                        if error == &CalculationError::NA
                            || (name == "IFERROR" && error != &CalculationError::GettingData))
                    {
                        self.eval(sheet, fallback, next)?
                    } else {
                        value
                    }
                }
                ("NA", []) => Value::Error(CalculationError::NA),
                ("PMT", _) => self.payment(sheet, args, next)?,
                ("NOW" | "TODAY", []) => self.current_date(name == "NOW")?,
                ("DATE" | "TIME", [year, month, day]) => {
                    self.date_function(sheet, name, &[year, month, day], next)?
                }
                ("YEAR" | "MONTH" | "DAY", [serial]) => {
                    let value = self.eval(sheet, serial, next)?;
                    self.date_part(name, value)
                }
                ("CONCATENATE", [_, ..]) => {
                    let mut combined = Vec::new();
                    for arg in args {
                        if matches!(arg, Expr::OmittedArgument) {
                            continue;
                        }
                        match self.text_argument(sheet, arg, next)? {
                            Ok(units) => combined.extend(units),
                            Err(error) => return Ok(Value::Error(error)),
                        }
                        ensure!(
                            combined.len() <= 32_767,
                            "calculated text exceeds XLSX cell limit"
                        );
                    }
                    text::value(&combined)
                }
                ("TEXT", [value, format]) => {
                    let value = self.eval(sheet, value, next)?;
                    if matches!(value, Value::Error(_)) {
                        return Ok(value);
                    }
                    let format = self.eval(sheet, format, next)?;
                    text::formatted(value, format)?
                }
                ("LEN", [value]) => match self.text_argument(sheet, value, next)? {
                    Ok(units) => Value::Number(units.len() as f64),
                    Err(error) => Value::Error(error),
                },
                ("TRIM", [value]) => match self.text_argument(sheet, value, next)? {
                    Ok(units) => text::trim_spaces(&units),
                    Err(error) => Value::Error(error),
                },
                ("SUBSTITUTE", _) => self.substitute_text(sheet, args, next)?,
                ("LEFT" | "RIGHT", [value, rest @ ..]) if rest.len() <= 1 => {
                    let units = match self.text_argument(sheet, value, next)? {
                        Ok(units) => units,
                        Err(error) => return Ok(Value::Error(error)),
                    };
                    let count = match rest.first() {
                        Some(arg) => match as_number(self.eval(sheet, arg, next)?) {
                            Ok(count) if count >= 0.0 => (count as usize).min(units.len()),
                            Ok(_) => return Ok(Value::Error(CalculationError::Value)),
                            Err(error) => return Ok(Value::Error(error)),
                        },
                        None => 1.min(units.len()),
                    };
                    if name == "LEFT" {
                        text::value(&units[..count])
                    } else {
                        text::value(&units[units.len() - count..])
                    }
                }
                ("MID", [value, start, count]) => {
                    let units = match self.text_argument(sheet, value, next)? {
                        Ok(units) => units,
                        Err(error) => return Ok(Value::Error(error)),
                    };
                    let start = match as_number(self.eval(sheet, start, next)?) {
                        Ok(start) if start >= 1.0 => ((start as usize) - 1).min(units.len()),
                        Ok(_) => return Ok(Value::Error(CalculationError::Value)),
                        Err(error) => return Ok(Value::Error(error)),
                    };
                    let count = match as_number(self.eval(sheet, count, next)?) {
                        Ok(count) if count >= 0.0 => (count as usize).min(units.len() - start),
                        Ok(_) => return Ok(Value::Error(CalculationError::Value)),
                        Err(error) => return Ok(Value::Error(error)),
                    };
                    text::value(&units[start..start + count])
                }
                ("INT" | "ABS", [value]) => match as_number(self.eval(sheet, value, next)?) {
                    Ok(value) if name == "INT" => numeric_result(value.floor()),
                    Ok(value) => numeric_result(value.abs()),
                    Err(error) => Value::Error(error),
                },
                ("ROUND" | "ROUNDUP" | "ROUNDDOWN" | "MOD", [value, parameter]) => {
                    let value = match as_number(self.eval(sheet, value, next)?) {
                        Ok(value) => value,
                        Err(error) => return Ok(Value::Error(error)),
                    };
                    let parameter = match as_number(self.eval(sheet, parameter, next)?) {
                        Ok(parameter) => parameter,
                        Err(error) => return Ok(Value::Error(error)),
                    };
                    match decimal::Rounding::from_function(name) {
                        Some(mode) => decimal::round(value, parameter, mode),
                        None if parameter == 0.0 => Value::Error(CalculationError::Div0),
                        None => {
                            let remainder = value % parameter;
                            if remainder != 0.0
                                && remainder.is_sign_negative() != parameter.is_sign_negative()
                            {
                                numeric_result(remainder + parameter)
                            } else {
                                numeric_result(remainder)
                            }
                        }
                    }
                }
                ("MATCH", args) if (2..=3).contains(&args.len()) => {
                    self.lookup_match(sheet, args, next)?
                }
                ("XMATCH" | "_XLFN.XMATCH", args) if (2..=4).contains(&args.len()) => {
                    self.xmatch(sheet, args, next)?
                }
                ("LOOKUP", [_, _, ..]) if args.len() <= 3 => {
                    self.lookup_vector(sheet, args, next)?
                }
                ("VLOOKUP" | "HLOOKUP", [_, _, _, ..]) if args.len() <= 4 => {
                    self.lookup_table(sheet, name == "HLOOKUP", args, next)?
                }
                ("COUNTIF", [_, _]) => {
                    self.conditional_aggregate(sheet, Aggregate::Count, args, next)?
                }
                ("SUMIF" | "AVERAGEIF", [_, _, ..]) if args.len() <= 3 => {
                    let aggregate = if name == "SUMIF" {
                        Aggregate::Sum
                    } else {
                        Aggregate::Average
                    };
                    self.conditional_aggregate(sheet, aggregate, args, next)?
                }
                ("COUNTIFS", [_, _, ..]) if args.len() % 2 == 0 => {
                    self.multi_criteria_aggregate(sheet, Aggregate::Count, None, args, next)?
                }
                ("ROW", _) => self.coordinate_function(sheet, args, next, WorksheetAxis::Rows)?,
                ("COLUMN", _) => self.coordinate_function(sheet, args, next, WorksheetAxis::Columns)?,
                ("ADDRESS", _) => self.address_function(sheet, args, next)?,
                ("CELL", _) => self.cell_information(sheet, args, next)?,
                ("ROWS" | "COLUMNS", _) => self.rows_columns_function(sheet, name, args, next)?,
                ("FORMULATEXT" | "_XLFN.FORMULATEXT", _) => self.formulatext(sheet, args, next)?,
                ("SUBTOTAL", _) => self.subtotal(sheet, args, next)?,
                ("SUMPRODUCT", [_, ..]) => self.sumproduct(sheet, args, next)?,
                ("SUMIFS" | "AVERAGEIFS", [value, criteria @ ..])
                    if criteria.len() >= 2 && criteria.len() % 2 == 0 =>
                {
                    let aggregate = if name == "SUMIFS" {
                        Aggregate::Sum
                    } else {
                        Aggregate::Average
                    };
                    self.multi_criteria_aggregate(sheet, aggregate, Some(value), criteria, next)?
                }
                ("NOT", [value]) => match as_logical(self.eval(sheet, value, next)?) {
                    Ok(value) => Value::Boolean(!value),
                    Err(error) => Value::Error(error),
                },
                ("ISERROR", [value]) => {
                    Value::Boolean(matches!(self.eval(sheet, value, next)?, Value::Error(_)))
                }
                ("ISERR", [value]) => Value::Boolean(
                    matches!(self.eval(sheet, value, next)?, Value::Error(error) if error != CalculationError::NA),
                ),
                ("ISNA", [value]) => Value::Boolean(matches!(
                    self.eval(sheet, value, next)?,
                    Value::Error(CalculationError::NA)
                )),
                ("ISBLANK", [value]) => {
                    Value::Boolean(matches!(self.eval(sheet, value, next)?, Value::Blank))
                }
                ("ISNUMBER", [value]) => {
                    Value::Boolean(matches!(self.eval(sheet, value, next)?, Value::Number(_)))
                }
                ("ISTEXT", [value]) => Value::Boolean(matches!(
                    self.eval(sheet, value, next)?,
                    Value::Text(_) | Value::Utf16Text(_)
                )),
                ("ISLOGICAL", [value]) => {
                    Value::Boolean(matches!(self.eval(sheet, value, next)?, Value::Boolean(_)))
                }
                (name, args) => {
                    let kind = Aggregate::from_name(name)
                        .with_context(|| format!("unsupported function or arguments {name}"))?;
                    self.aggregate(sheet, kind, args, next)?
                }
            },
        })
    }

    fn text_argument(
        &mut self,
        sheet: usize,
        argument: &Expr,
        depth: usize,
    ) -> Result<Result<Vec<u16>, CalculationError>> {
        if matches!(argument, Expr::OmittedArgument) {
            return Ok(Ok(Vec::new()));
        }
        Ok(text::units(self.eval(sheet, argument, depth)?))
    }

    fn substitute_text(&mut self, sheet: usize, args: &[Expr], depth: usize) -> Result<Value> {
        let [source, old, new, rest @ ..] = args else {
            return Ok(Value::Error(CalculationError::Value));
        };
        let mut strings = [Vec::new(), Vec::new(), Vec::new()];
        for (output, expression) in strings.iter_mut().zip([source, old, new]) {
            *output = match self.text_argument(sheet, expression, depth)? {
                Ok(units) => units,
                Err(error) => return Ok(Value::Error(error)),
            };
        }
        let occurrence = match rest {
            [] | [Expr::OmittedArgument] => None,
            [instance] => match as_number(self.eval(sheet, instance, depth)?) {
                Ok(number) if number >= 1.0 => Some(number.trunc() as usize),
                Ok(_) => return Ok(Value::Error(CalculationError::Value)),
                Err(error) => return Ok(Value::Error(error)),
            },
            _ => return Ok(Value::Error(CalculationError::Value)),
        };
        let [source, old, new] = strings;
        Ok(text::substituted(&source, &old, &new, occurrence))
    }

    fn select_if_branch<'a>(
        &mut self,
        sheet: usize,
        test: &Expr,
        yes: &'a Expr,
        no: Option<&'a Expr>,
        depth: usize,
    ) -> Result<Result<Option<&'a Expr>, CalculationError>> {
        let condition = as_logical(self.eval(sheet, test, depth)?);
        if self
            .reads
            .last()
            .is_some_and(|frame| frame.in_sumproduct_argument)
            && !test.is_literal_expression()
        {
            if !matches!(condition, Ok(true)) {
                self.read_unselected_sums(sheet, yes, depth)?;
            }
            if !matches!(condition, Ok(false)) {
                if let Some(no) = no {
                    self.read_unselected_sums(sheet, no, depth)?;
                }
            }
        }
        Ok(condition.map(|selected| if selected { Some(yes) } else { no }))
    }

    // Array argument preparation can run SUM in a dynamic IF branch whose value
    // is never used. Keep its reads without choosing its value or Excel error.
    fn read_unselected_sums(&mut self, sheet: usize, expr: &Expr, depth: usize) -> Result<()> {
        self.visit(depth)?;
        let next = depth + 1;
        match expr {
            Expr::Call(name, _) if name == "SUM" => {
                self.eval_scalar(sheet, expr, depth)?;
            }
            Expr::Call(name, args) => {
                if let ("IF", [test, yes, rest @ ..]) = (name.as_str(), args.as_slice()) {
                    if test.is_literal_expression() && rest.len() <= 1 {
                        let selected = match as_logical(self.eval(sheet, test, next)?) {
                            Ok(true) => Some(yes),
                            Ok(false) => rest.first(),
                            Err(_) => None,
                        };
                        if let Some(branch) = selected {
                            self.read_unselected_sums(sheet, branch, next)?;
                        }
                        return Ok(());
                    }
                }
                for arg in args {
                    self.read_unselected_sums(sheet, arg, next)?;
                }
            }
            Expr::Unary(_, inner) => self.read_unselected_sums(sheet, inner, next)?,
            Expr::Binary(_, left, right)
            | Expr::Range(left, right)
            | Expr::Intersection(left, right) => {
                self.read_unselected_sums(sheet, left, next)?;
                self.read_unselected_sums(sheet, right, next)?;
            }
            _ => {}
        }
        Ok(())
    }

    fn aggregate(
        &mut self,
        sheet: usize,
        kind: Aggregate,
        args: &[Expr],
        depth: usize,
    ) -> Result<Value> {
        ensure!(!args.is_empty(), "aggregate requires an argument");
        if matches!(kind, Aggregate::CountBlank) {
            ensure!(
                args.len() == 1,
                "COUNTBLANK preview requires one cell reference or range"
            );
        }
        let mut state = AggregateState::default();
        for arg in args {
            match self.operand(sheet, arg, depth)? {
                Operand::Reference(area) => {
                    let occupied = self.sparse_cells(area)?;
                    self.record_area_read(area, ReadKind::Aggregate);
                    if matches!(kind, Aggregate::CountBlank) {
                        if let Some(cells) = &occupied {
                            state.count += area.count() - cells.len() as u64;
                        }
                    }
                    for address in area.cells_with(occupied) {
                        let value = self.cell(address, depth)?;
                        if let Err(error) = state.record(kind, value, true) {
                            return Ok(Value::Error(error));
                        }
                    }
                }
                Operand::Scalar(value) => {
                    if matches!(kind, Aggregate::CountBlank) {
                        if matches!(value, Value::Error(_)) {
                            return Ok(value);
                        }
                        bail!("COUNTBLANK preview requires one cell reference or range");
                    }
                    if let Err(error) = state.record(kind, value, false) {
                        return Ok(Value::Error(error));
                    }
                }
            }
        }
        Ok(state.finish(kind))
    }
}

impl Sheet {
    fn is_grouped(&self, (row, col): Position) -> bool {
        self.excluded.iter().any(|(start, end)| {
            (start.row..=end.row).contains(&row) && (start.col..=end.col).contains(&col)
        })
    }
}

#[derive(Clone, Copy)]
enum Aggregate {
    Sum,
    Average,
    Min,
    Max,
    Count,
    CountA,
    CountBlank,
    And,
    Or,
}

impl Aggregate {
    fn from_name(name: &str) -> Option<Self> {
        Some(match name {
            "SUM" => Self::Sum,
            "AVERAGE" => Self::Average,
            "MIN" => Self::Min,
            "MAX" => Self::Max,
            "COUNT" => Self::Count,
            "COUNTA" => Self::CountA,
            "COUNTBLANK" => Self::CountBlank,
            "AND" => Self::And,
            "OR" => Self::Or,
            _ => return None,
        })
    }
}

#[derive(Default)]
struct AggregateState {
    count: u64,
    total: f64,
    extreme: Option<f64>,
    logical: Option<bool>,
}

impl AggregateState {
    fn record(
        &mut self,
        kind: Aggregate,
        value: Value,
        reference: bool,
    ) -> Result<(), CalculationError> {
        use Aggregate::*;
        match kind {
            And | Or => {
                let test = match value {
                    Value::Blank | Value::Text(_) | Value::Utf16Text(_) => return Ok(()),
                    _ => as_logical(value)?,
                };
                self.logical = Some(match self.logical {
                    Some(previous) if matches!(kind, And) => previous && test,
                    Some(previous) => previous || test,
                    None => test,
                });
            }
            CountA => self.count += u64::from(!matches!(value, Value::Blank)),
            CountBlank => {
                let blank = matches!(&value, Value::Blank)
                    || matches!(&value, Value::Text(text) if text.is_empty());
                self.count += u64::from(blank);
            }
            Count => {
                let counted = if reference {
                    matches!(value, Value::Number(_))
                } else {
                    !matches!(value, Value::Blank) && as_number(value).is_ok()
                };
                self.count += u64::from(counted);
            }
            Sum | Average | Min | Max => {
                if reference
                    && matches!(
                        value,
                        Value::Blank | Value::Boolean(_) | Value::Text(_) | Value::Utf16Text(_)
                    )
                {
                    return Ok(());
                }
                let number = as_number(value)?;
                self.count += 1;
                match kind {
                    Min => self.extreme = Some(self.extreme.map_or(number, |v| v.min(number))),
                    Max => self.extreme = Some(self.extreme.map_or(number, |v| v.max(number))),
                    _ => self.total += number,
                }
            }
        }
        Ok(())
    }

    fn finish(self, kind: Aggregate) -> Value {
        use Aggregate::*;
        match kind {
            Sum => numeric_result(self.total),
            Average if self.count == 0 => Value::Error(CalculationError::Div0),
            Average => numeric_result(self.total / self.count as f64),
            Min | Max => numeric_result(self.extreme.unwrap_or(0.0)),
            Count | CountA | CountBlank => Value::Number(self.count as f64),
            And | Or => self
                .logical
                .map(Value::Boolean)
                .unwrap_or(Value::Error(CalculationError::Value)),
        }
    }
}

fn as_logical(value: Value) -> Result<bool, CalculationError> {
    match value {
        Value::Blank => Ok(false),
        Value::Number(value) => Ok(value != 0.0),
        Value::Boolean(value) => Ok(value),
        Value::Text(value) if value.eq_ignore_ascii_case("TRUE") => Ok(true),
        Value::Text(value) if value.eq_ignore_ascii_case("FALSE") => Ok(false),
        Value::Text(_) | Value::Utf16Text(_) => Err(CalculationError::Value),
        Value::Error(error) => Err(error),
    }
}

fn as_number(value: Value) -> Result<f64, CalculationError> {
    match value {
        Value::Blank => Ok(0.0),
        Value::Number(number) => Ok(number),
        Value::Boolean(value) => Ok(f64::from(u8::from(value))),
        Value::Text(value) => value
            .trim()
            .parse::<f64>()
            .ok()
            .filter(|x| x.is_finite())
            .ok_or(CalculationError::Value),
        Value::Utf16Text(_) => Err(CalculationError::Value),
        Value::Error(error) => Err(error),
    }
}

fn binary(op: Binary, left: Value, right: Value) -> Result<Value> {
    binary_with_final_rule(op, left, right, false)
}

fn binary_with_final_rule(op: Binary, left: Value, right: Value, final_arithmetic: bool) -> Result<Value> {
    use Binary::*;
    if matches!(left, Value::Error(_)) {
        return Ok(left);
    }
    if matches!(right, Value::Error(_)) {
        return Ok(right);
    }
    if matches!(op, Concatenate) {
        return Ok(text::concatenated(left, right));
    }
    if matches!(op, Equal | NotEqual) {
        return Ok(Value::Boolean(
            text::equal(left, right)? == matches!(op, Equal),
        ));
    }
    if matches!(op, Less | LessEqual | Greater | GreaterEqual) {
        let comparison = text::compare(left, right)?;
        return Ok(Value::Boolean(match op {
            Less => comparison.is_lt(),
            LessEqual => comparison.is_le(),
            Greater => comparison.is_gt(),
            GreaterEqual => comparison.is_ge(),
            _ => unreachable!(),
        }));
    }
    let (a, b) = match (as_number(left), as_number(right)) {
        (Ok(a), Ok(b)) => (a, b),
        (Err(error), _) | (_, Err(error)) => return Ok(Value::Error(error)),
    };
    if final_arithmetic && matches!(op, Add | Subtract) {
        let magnitude = a.abs().max(b.abs());
        let ulp = magnitude.next_up() - magnitude;
        let result = if matches!(op, Add) { a + b } else { a - b };
        // Excel COM rounds final cancellation below eight ULPs to zero.
        if magnitude.is_normal() && ulp.is_finite() && result.abs() < 8.0 * ulp {
            return Ok(Value::Number(0.0));
        }
    }
    Ok(match op {
        Add => numeric_result(a + b),
        Subtract => numeric_result(a - b),
        Multiply => numeric_result(a * b),
        Divide if b == 0.0 => Value::Error(CalculationError::Div0),
        Divide => numeric_result(a / b),
        Power if a == 0.0 && b == 0.0 => Value::Error(CalculationError::Num),
        Power if a == 0.0 && b < 0.0 => Value::Error(CalculationError::Div0),
        Power => numeric_result(a.powf(b)),
        Concatenate | Equal | NotEqual | Less | LessEqual | Greater | GreaterEqual => {
            unreachable!()
        }
    })
}

fn unary(op: Unary, value: Value) -> Value {
    if matches!(op, Unary::Plus) {
        return value;
    }
    match as_number(value) {
        Ok(value) => numeric_result(match op {
            Unary::Plus => unreachable!(),
            Unary::Minus => -value,
            Unary::Percent => value / 100.0,
        }),
        Err(error) => Value::Error(error),
    }
}

fn numeric_result(value: f64) -> Value {
    if value.is_finite() {
        Value::Number(value)
    } else {
        Value::Error(CalculationError::Num)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn scalar_final_cancellation_keeps_nested_and_genuine_differences() {
        let cases = [
            ("(1+7*2^-52)-1", 0.0),
            ("(1+8*2^-52)-1", 8.0 * f64::EPSILON),
            ("((1+7*2^-52)-1)", 7.0 * f64::EPSILON),
            ("IF((1+7*2^-52)-1=0,1,2)", 2.0),
            ("2E-300-1E-300", 1e-300),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Cases".into(),
            values: BTreeMap::new(),
            formulas: cases
                .iter()
                .enumerate()
                .map(|(row, (formula, _))| ((row as u32 + 1, 1), Formula::ordinary((*formula).into())))
                .collect(),
            excluded: Vec::new(),
        }]);
        for (row, (formula, expected)) in cases.into_iter().enumerate() {
            assert_eq!(calculation.cell((0, (row as u32 + 1, 1)), 0).unwrap(), Value::Number(expected), "{formula}");
        }
    }

    #[test]
    fn empty_calculation_markers_belong_only_to_registered_dynamic_members() {
        let worksheet = |member_formula| {
            format!(
                r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
                    <row r="1"><c r="A1" cm="1"><f t="array" ref="A1:B1">SEQUENCE(1,2)</f></c>
                    <c r="B1">{member_formula}<v>2</v></c>
                    <c r="C1"><f ca="1"/><v>3</v></c></row>
                </sheetData></worksheet>"#
            )
        };
        for (markup, member) in [
            (r#"<f ca="1"/>"#, true),
            (r#"<f ca="true"></f>"#, true),
            (r#"<f ca="0"/>"#, false),
            (r#"<f ca="1">1+1</f>"#, false),
            (r#"<f ca="1" ref="B1"/>"#, false),
        ] {
            let mut arrays = dynamic::Arrays::default();
            let sheet = read_formulas_with_groups(
                "Results",
                &worksheet(markup),
                BTreeMap::new(),
                &mut arrays,
                0,
                &BTreeSet::from([1]),
                None,
            )
            .unwrap();
            assert_eq!(arrays.verify_sheet(0, &sheet).is_ok(), member, "{markup}");
            assert_eq!(sheet.formulas.contains_key(&(1, 2)), !member);
            assert!(sheet.formulas.contains_key(&(1, 3)));
        }
    }

    #[cfg(windows)]
    #[test]
    fn edits_refresh_reached_clock_formulas_and_remove_inactive_ones() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Dates".into(),
            values: BTreeMap::from([((1, 2), Data::Int(0))]),
            formulas: BTreeMap::from([
                ((1, 1), Formula::ordinary("IF(B1,NOW(),5)".into())),
                ((2, 1), Formula::ordinary("A1".into())),
                ((3, 1), Formula::ordinary("TODAY()".into())),
            ]),
            excluded: Vec::new(),
        }]);
        let cells = ["A1".into(), "A2".into(), "A3".into()];
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Dates".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
            .into_iter()
            .map(|(_, cell)| cell)
            .collect::<Vec<_>>()
        };
        calc.preview("Dates", &cells).unwrap();
        assert_eq!(edit(&mut calc, "B2", 1.0), ["A3"]);
        calc.preview("Dates", &cells).unwrap();
        assert_eq!(edit(&mut calc, "B1", 1.0), ["A1", "A2", "A3"]);
        let calculated = calc.preview("Dates", &cells).unwrap();
        assert_eq!(calculated[0].calculated, calculated[1].calculated);
        assert_ne!(calculated[0].calculated, Value::Number(5.0));
        assert_eq!(edit(&mut calc, "B2", 2.0), ["A1", "A2", "A3"]);
        calc.preview("Dates", &cells).unwrap();
        assert_eq!(edit(&mut calc, "B1", 0.0), ["A1", "A2", "A3"]);
        assert_eq!(
            calc.preview("Dates", &cells).unwrap()[1].calculated,
            Value::Number(5.0)
        );
        assert_eq!(edit(&mut calc, "B2", 3.0), ["A3"]);
    }

    #[test]
    fn deep_dependencies_finish_and_deferred_cycles_are_rejected() {
        fn chain(cyclic: bool) -> Calculation {
            let mut formulas: BTreeMap<_, _> = (1..=550)
                .map(|row| ((row, 1), Formula::ordinary(format!("A{}+1", row + 1))))
                .collect();
            if cyclic {
                formulas.insert((551, 1), Formula::ordinary("A1".into()));
            }
            Calculation::from_sheets(vec![Sheet {
                name: "Chain".into(),
                values: BTreeMap::from([((551, 1), Data::Int(1))]),
                formulas,
                excluded: Vec::new(),
            }])
        }
        let request = ["A1".into()];
        let mut calc = chain(false);
        assert_eq!(
            calc.preview("Chain", &request).unwrap()[0].calculated,
            Value::Number(551.0)
        );
        assert_eq!(
            calc.edit(&NumericEdit {
                sheet: "Chain".into(),
                cell: "A551".into(),
                number: 5.0,
            })
            .unwrap()
            .len(),
            550
        );
        assert_eq!(
            calc.preview("Chain", &request).unwrap()[0].calculated,
            Value::Number(555.0)
        );
        let mut cycle = chain(true);
        let error = cycle.preview("Chain", &request).unwrap_err();
        assert!(format!("{error:#}").contains("circular dependency"));
        assert!(cycle.scheduled.is_empty() && cycle.active.is_empty() && cycle.reads.is_empty());
    }

    #[test]
    fn range_endpoint_rebinds_dependencies_to_the_selected_cells() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((2, 1), Data::Int(6)),
                ((3, 1), Data::Int(9)),
                ((1, 2), Data::Int(1)),
            ]),
            formulas: BTreeMap::from([(
                (1, 3),
                Formula::ordinary("SUM(A1:INDEX(A1:A3,B1))".into()),
            )]),
            excluded: Vec::new(),
        }]);
        let cells = ["C1".into()];
        let read =
            |calc: &mut Calculation| calc.preview("Data", &cells).unwrap().remove(0).calculated;
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
        };
        let changed = [("Data".to_owned(), "C1".to_owned())];
        assert_eq!(read(&mut calc), Value::Number(2.0));
        assert!(edit(&mut calc, "A2", 8.0).is_empty());
        assert_eq!(edit(&mut calc, "B1", 2.0), changed);
        assert_eq!(read(&mut calc), Value::Number(10.0));
        assert!(edit(&mut calc, "A3", 12.0).is_empty());
        assert_eq!(edit(&mut calc, "A2", 9.0), changed);
        assert_eq!(read(&mut calc), Value::Number(11.0));
    }

    #[test]
    fn omitted_argument_slots_differ_from_blank_references_and_missing_if_branch() {
        let formulas = BTreeMap::from([
            ((1, 2), Formula::ordinary("COUNT(,A1)".into())),
            ((2, 2), Formula::ordinary("AVERAGE(2,,4)".into())),
            ((3, 2), Formula::ordinary("IF(FALSE,5)".into())),
            ((4, 2), Formula::ordinary("IF(FALSE,5,)".into())),
        ]);
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::new(),
            formulas,
            excluded: Vec::new(),
        }]);
        let cells = ["B1".into(), "B2".into(), "B3".into(), "B4".into()];
        let actual: Vec<_> = calc
            .preview("Data", &cells)
            .unwrap()
            .into_iter()
            .map(|row| row.calculated)
            .collect();
        assert_eq!(
            actual,
            [
                Value::Number(1.0),
                Value::Number(2.0),
                Value::Boolean(false),
                Value::Number(0.0),
            ]
        );
    }

    #[test]
    fn table_lookup_rebinds_output_dependencies_after_key_edits() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(10)),
                ((1, 2), Data::Int(101)),
                ((2, 1), Data::Int(30)),
                ((2, 2), Data::Int(301)),
                ((3, 1), Data::Int(20)),
                ((3, 2), Data::Int(201)),
            ]),
            formulas: BTreeMap::from([
                (
                    (1, 3),
                    Formula::ordinary("VLOOKUP(20,A1:B3,2,FALSE)".into()),
                ),
                ((2, 3), Formula::ordinary("VLOOKUP(20,A1:B3,2,TRUE)".into())),
            ]),
            excluded: Vec::new(),
        }]);
        let results = ["C1".into(), "C2".into()];
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Data", &results)
                .unwrap()
                .into_iter()
                .map(|entry| entry.calculated)
                .collect::<Vec<_>>()
        };
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
        };
        let exact = ("Data".to_owned(), "C1".to_owned());
        let approximate = ("Data".to_owned(), "C2".to_owned());

        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(201.0), Value::Number(101.0)]
        );
        assert_eq!(
            edit(&mut calc, "A2", 20.0),
            [exact.clone(), approximate.clone()]
        );
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(301.0), Value::Number(201.0)]
        );
        assert_eq!(edit(&mut calc, "B2", 310.0), [exact]);
        assert_eq!(edit(&mut calc, "B3", 222.0), [approximate]);
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(310.0), Value::Number(222.0)]
        );
    }

    #[cfg(any(windows, target_os = "linux"))]
    #[test]
    fn exact_text_criteria_and_lookups_match_excel_for_common_labels() {
        let formulas = [
            ("SUMIFS(B1:B4,A1:A4,\"惠州分行（本级）\")", Value::Number(10.0)),
            ("SUMIFS(B1:B4,A1:A4,\"zk01\")", Value::Number(30.0)),
            ("COUNTIFS(A1:A4,\"<>惠州分行（本级）\")", Value::Number(3.0)),
            ("COUNTIF(A1:A4,\"惠州*\")", Value::Number(3.0)),
            ("COUNTIF(A1:A4,\"惠州~*\")", Value::Number(1.0)),
            ("A1=A2", Value::Boolean(false)),
            ("A3=\"zk01\"", Value::Boolean(true)),
            ("VLOOKUP(\"zk01\",A1:B4,2,FALSE)", Value::Number(30.0)),
            ("MATCH(\"zk01\",A1:A4,0)", Value::Number(3.0)),
            ("_xlfn.XLOOKUP(\"zk01\",A1:A4,B1:B4)", Value::Number(30.0)),
        ];
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::String("惠州分行（本级）".into())),
                ((2, 1), Data::String("惠州分行(本级)".into())),
                ((3, 1), Data::String("ZK01".into())),
                ((4, 1), Data::String("惠州*".into())),
                ((1, 2), Data::Int(10)),
                ((2, 2), Data::Int(20)),
                ((3, 2), Data::Int(30)),
                ((4, 2), Data::Int(40)),
            ]),
            formulas: formulas
                .iter()
                .enumerate()
                .map(|(row, (formula, _))| ((row as u32 + 1, 3), Formula::ordinary((*formula).into())))
                .collect(),
            excluded: Vec::new(),
        }]);
        for (row, (formula, expected)) in formulas.iter().enumerate() {
            let result = calc.preview("Data", &[format!("C{}", row + 1)]).unwrap();
            assert_eq!(&result[0].calculated, expected, "{formula}");
        }
    }

    #[cfg(any(windows, target_os = "linux"))]
    #[test]
    fn width_distinct_text_and_numeric_criteria_follow_excel() {
        let labels = ["ＡＢＣ", "ABC", "ａｂｃ", "ＡＢＣ１", "１", "1", "１２，３４５", "１００％"];
        let formulas = [
            ("A1=A2", Value::Boolean(false)),
            ("A1=A3", Value::Boolean(true)),
            ("A5=A6", Value::Boolean(false)),
            ("\"惠 州\"=\"惠　州\"", Value::Boolean(false)),
            ("SUMIFS(B1:B8,A1:A8,\"ＡＢＣ\")", Value::Number(40.0)),
            ("COUNTIF(A1:A8,\"ＡＢ*\")", Value::Number(3.0)),
            ("VLOOKUP(\"ＡＢＣ\",A1:B8,2,FALSE)", Value::Number(10.0)),
            ("COUNTIF(A5:A8,\"１\")", Value::Number(3.0)),
            ("COUNTIF(A5:A8,\"１２，３４５\")", Value::Number(1.0)),
            ("COUNTIF(A5:A8,\"＜１\")", Value::Number(0.0)),
        ];
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: labels
                .iter()
                .enumerate()
                .flat_map(|(index, label)| {
                    let row = index as u32 + 1;
                    [((row, 1), Data::String((*label).into())), ((row, 2), Data::Int(i64::from(row) * 10))]
                })
                .collect(),
            formulas: formulas
                .iter()
                .enumerate()
                .map(|(index, (formula, _))| ((index as u32 + 1, 3), Formula::ordinary((*formula).into())))
                .collect(),
            excluded: Vec::new(),
        }]);
        for (index, (formula, expected)) in formulas.iter().enumerate() {
            let result = calc.preview("Data", &[format!("C{}", index + 1)]).unwrap();
            assert_eq!(&result[0].calculated, expected, "{formula}");
        }
    }

    #[cfg(target_os = "linux")]
    #[test]
    fn unqualified_text_collation_refuses_without_a_guessed_result() {
        for (op, left, right) in [
            (Binary::Equal, "é", "e\u{301}"),
            (Binary::Less, "甲", "乙"),
        ] {
            let result = binary(op, Value::Text(left.into()), Value::Text(right.into()));
            assert!(result.unwrap_err().is::<TextCollationUnavailable>());
        }

        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([((1, 1), Data::String("XA".into()))]),
            formulas: BTreeMap::from([((1, 2), Formula::ordinary("COUNTIF(A1,\"X~A*\")".into()))]),
            excluded: Vec::new(),
        }]);
        let result = calc.preview("Data", &["B1".to_owned()]);
        assert!(result.unwrap_err().is::<TextCollationUnavailable>());
    }

    #[test]
    fn conditional_sum_tracks_only_matching_values_in_the_resized_range() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(1)),
                ((2, 1), Data::Int(2)),
                ((3, 1), Data::Int(1)),
                ((1, 2), Data::Int(10)),
                ((2, 2), Data::Int(99)),
                ((3, 2), Data::Int(30)),
            ]),
            formulas: BTreeMap::from([
                ((1, 3), Formula::ordinary("SUMIF(A1:A3,1,B1)".into())),
                ((2, 3), Formula::ordinary("COUNTIF(A1:A3,1)".into())),
            ]),
            excluded: Vec::new(),
        }]);
        let results = ["C1".into(), "C2".into()];
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Data", &results)
                .unwrap()
                .into_iter()
                .map(|entry| entry.calculated)
                .collect::<Vec<_>>()
        };
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
        };
        let sum_cell = ("Data".to_owned(), "C1".to_owned());
        let count_cell = ("Data".to_owned(), "C2".to_owned());

        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(40.0), Value::Number(2.0)]
        );
        assert!(edit(&mut calc, "B2", 25.0).is_empty());
        assert_eq!(edit(&mut calc, "A2", 1.0), [sum_cell.clone(), count_cell]);
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(65.0), Value::Number(3.0)]
        );
        assert_eq!(edit(&mut calc, "B1", 7.0), [sum_cell]);
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(62.0), Value::Number(3.0)]
        );
    }

    #[test]
    fn modern_lookups_follow_selected_ranges_and_only_evaluate_needed_fallbacks() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(1)),
                ((2, 1), Data::Int(2)),
                ((3, 1), Data::Int(2)),
                ((2, 2), Data::Int(20)),
                ((3, 2), Data::Int(30)),
                ((1, 3), Data::Int(99)),
            ]),
            formulas: BTreeMap::from([
                (
                    (1, 4),
                    Formula::ordinary("_xlfn.XLOOKUP(2,A1:A3,B1:B3,C1)".into()),
                ),
                (
                    (2, 4),
                    Formula::ordinary("_xlfn.XMATCH(2,A1:A3,0,-1)".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Data", &["D1".into(), "D2".into()])
                .unwrap()
                .into_iter()
                .map(|item| item.calculated)
                .collect::<Vec<_>>()
        };
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
        };
        let xlookup = ("Data".to_owned(), "D1".to_owned());
        let xmatch = ("Data".to_owned(), "D2".to_owned());
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(20.0), Value::Number(3.0)]
        );
        assert!(edit(&mut calc, "C1", 77.0).is_empty());
        assert_eq!(edit(&mut calc, "A2", 9.0), [xlookup.clone()]);
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(30.0), Value::Number(3.0)]
        );
        assert_eq!(edit(&mut calc, "A3", 9.0), [xlookup, xmatch]);
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(77.0), Value::Error(CalculationError::NA)]
        );
    }

    #[test]
    fn sumproduct_recomputes_array_expressions_after_edits() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((2, 1), Data::Int(3)),
                ((1, 2), Data::Int(5)),
                ((2, 2), Data::Int(7)),
            ]),
            formulas: BTreeMap::from([(
                (1, 3),
                Formula::ordinary("SUMPRODUCT(--(A1:A2>=2),B1:B2,{2;3})".into()),
            )]),
            excluded: Vec::new(),
        }]);
        let calculate = |calc: &mut Calculation| {
            calc.preview("Data", &["C1".into()]).unwrap()[0]
                .calculated
                .clone()
        };
        assert_eq!(calculate(&mut calc), Value::Number(31.0));
        let invalidated = calc
            .edit(&NumericEdit {
                sheet: "Data".into(),
                cell: "A1".into(),
                number: 0.0,
            })
            .unwrap();
        assert_eq!(invalidated, [("Data".to_owned(), "C1".to_owned())]);
        assert_eq!(calculate(&mut calc), Value::Number(21.0));
    }

    #[test]
    fn sumproduct_rounding_tracks_precision_cells_and_preserves_shape_errors() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Float(1.25)),
                ((2, 1), Data::Float(2.75)),
                ((1, 2), Data::Int(0)),
                ((2, 2), Data::Int(0)),
            ]),
            formulas: BTreeMap::from([
                (
                    (1, 3),
                    Formula::ordinary("SUMPRODUCT(ROUND(A1:A2,B1:B2))".into()),
                ),
                (
                    (2, 3),
                    Formula::ordinary("SUMPRODUCT(ROUNDUP({1;-2;3},{1;2}))".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Data", &["C1".into(), "C2".into()])
                .unwrap()
                .into_iter()
                .map(|cell| cell.calculated)
                .collect::<Vec<_>>()
        };
        let error = Value::Error(CalculationError::NA);
        assert_eq!(evaluate(&mut calc), [Value::Number(4.0), error.clone()]);
        assert_eq!(
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: "B1".into(),
                number: 1.0,
            })
            .unwrap(),
            [("Data".to_owned(), "C1".to_owned())]
        );
        assert_eq!(evaluate(&mut calc), [Value::Number(4.3), error]);
    }

    #[test]
    fn whole_column_sumproduct_recomputes_when_a_missing_cell_is_filled() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((1, 2), Data::Int(3)),
                ((1_048_576, 1), Data::Int(4)),
            ]),
            formulas: BTreeMap::from([
                ((1, 3), Formula::ordinary("SUMPRODUCT(A:A,B:B)".into())),
                ((2, 3), Formula::ordinary("SUMPRODUCT((A:A>0)*B:B)".into())),
                ((3, 3), Formula::ordinary("SUMPRODUCT(D:D+1)".into())),
            ]),
            excluded: Vec::new(),
        }]);
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Data", &["C1".into(), "C2".into(), "C3".into()])
                .unwrap()
                .into_iter()
                .map(|cell| cell.calculated)
                .collect::<Vec<_>>()
        };
        let million = Value::Number(1_048_576.0);
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(6.0), Value::Number(3.0), million.clone()]
        );
        assert_eq!(
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: "B1048576".into(),
                number: 5.0,
            })
            .unwrap(),
            [
                ("Data".to_owned(), "C1".to_owned()),
                ("Data".to_owned(), "C2".to_owned()),
            ]
        );
        assert_eq!(
            evaluate(&mut calc),
            [Value::Number(26.0), Value::Number(8.0), million]
        );
    }

    #[test]
    fn whole_column_expressions_preserve_broadcasts_padding_and_prefix_errors() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((1, 2), Data::Error(calamine::CellErrorType::Div0)),
            ]),
            formulas: BTreeMap::from([
                ((1, 3), Formula::ordinary("SUMPRODUCT(A:A+{1,2})".into())),
                ((2, 3), Formula::ordinary("SUMPRODUCT(A:A+{0;1})".into())),
                ((3, 3), Formula::ordinary("SUMPRODUCT(B:B+{0;1})".into())),
                ((4, 3), Formula::ordinary("SUMPRODUCT(D:D+0.1)".into())),
                (
                    (5, 3),
                    Formula::ordinary("SUMPRODUCT({1,2,\"x\"}+{1,2,#N/A})".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        let values = calc
            .preview(
                "Data",
                &[
                    "C1".into(),
                    "C2".into(),
                    "C3".into(),
                    "C4".into(),
                    "C5".into(),
                ],
            )
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                Value::Number(3_145_732.0),
                Value::Error(CalculationError::NA),
                Value::Error(CalculationError::Div0),
                Value::Number(104_857.6),
                Value::Error(CalculationError::Value),
            ]
        );
    }

    #[test]
    fn wider_row_selects_a_square_with_blank_columns_and_error_rows() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((1, 2), Data::Int(3)),
                ((2, 1), Data::Int(7)),
                ((2, 2), Data::Int(11)),
                ((3, 1), Data::Int(17)),
                ((3, 2), Data::Int(19)),
                ((5, 2), Data::Int(43)),
            ]),
            formulas: BTreeMap::from([
                (
                    (1, 3),
                    Formula::ordinary("SUMPRODUCT(A1:B5+{1,2,3})".into()),
                ),
                (
                    (2, 3),
                    Formula::ordinary("SUMPRODUCT(A1:B2+{1,2,3})".into()),
                ),
                (
                    (3, 3),
                    Formula::ordinary("SUMPRODUCT({1,2,3}-A1:B5)".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        let values = |calc: &mut Calculation| {
            calc.preview("Data", &["C1".into(), "C2".into(), "C3".into()])
                .unwrap()
                .into_iter()
                .map(|item| item.calculated)
                .collect::<Vec<_>>()
        };
        let missing = Value::Error(CalculationError::NA);
        let initial = [Value::Number(77.0), missing.clone(), Value::Number(-41.0)];
        assert_eq!(values(&mut calc), initial);
        for (cell, number) in [("B5", 92.0), ("B3", 20.0)] {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
            .unwrap();
            if cell == "B5" {
                assert_eq!(values(&mut calc), initial);
            }
        }
        assert_eq!(
            values(&mut calc),
            [Value::Number(78.0), missing, Value::Number(-42.0)]
        );
    }

    #[test]
    fn wider_row_evaluates_operations_in_the_new_columns_of_a_nested_array() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((1, 2), Data::Int(3)),
                ((2, 1), Data::Int(7)),
                ((2, 2), Data::Int(11)),
                ((3, 1), Data::Int(17)),
                ((3, 2), Data::Int(19)),
            ]),
            formulas: BTreeMap::from([
                (
                    (1, 3),
                    Formula::ordinary("SUMPRODUCT((A1:B5+2)+{1,2,3})".into()),
                ),
                (
                    (2, 3),
                    Formula::ordinary(
                        "SUMPRODUCT(--(((A1:B5&\"x\")&{\"a\",\"b\",\"c\"})=\"xc\"))".into(),
                    ),
                ),
                (
                    (3, 3),
                    Formula::ordinary("SUMPRODUCT((A1:B5/{1;2})+{1,2,3})".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        let values = calc
            .preview("Data", &["C1".into(), "C3".into()])
            .unwrap()
            .into_iter()
            .map(|item| item.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [Value::Number(95.0), Value::Error(CalculationError::NA)]
        );

        let text_result = calc.preview("Data", &["C2".into()]);
        if cfg!(any(windows, target_os = "linux")) {
            assert_eq!(text_result.unwrap()[0].calculated, Value::Number(3.0));
        } else {
            assert!(text_result.unwrap_err().is::<TextCollationUnavailable>());
        }
    }

    #[test]
    fn sumproduct_projects_nested_columns_and_orders_padding_errors() {
        let formulas = [
            "SUMPRODUCT(({2,3;7,11;17,19;29,31;41,43}+({1;2;3;4;5}+2))+{1,2,3})",
            "SUMPRODUCT(({2,3;7,11;17,19;29,31;41,43}+{1;2;3;4})+{1,2,3})",
            "SUMPRODUCT(({2,3;7,#REF!;17,19;29,31;41,43}+{1;2;3;4})+{1,2,3})",
            "SUMPRODUCT(({2,#REF!;7,11;17,19;29,31;41,43}+{1;2;3;4})+{1,2,3})",
            "SUMPRODUCT(({2,3;7,11;17,19;29,31;#N/A,43}+0)+{1,2,3})",
        ];
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::new(),
            formulas: formulas
                .into_iter()
                .enumerate()
                .map(|(index, formula)| ((index as u32 + 1, 1), Formula::ordinary(formula.into())))
                .collect(),
            excluded: Vec::new(),
        }]);
        let cells = (1..=formulas.len())
            .map(|row| format!("A{row}"))
            .collect::<Vec<_>>();
        let values = calc
            .preview("Data", &cells)
            .unwrap()
            .into_iter()
            .map(|item| item.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                Value::Number(107.0),
                Value::Error(CalculationError::NA),
                Value::Error(CalculationError::NA),
                Value::Error(CalculationError::Ref),
                Value::Number(77.0),
            ]
        );
    }

    #[test]
    fn sumproduct_distinguishes_empty_source_positions_from_computed_values() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((2, 1), Data::Int(2)),
                ((3, 2), Data::Error(calamine::CellErrorType::Div0)),
                ((4, 1), Data::Error(calamine::CellErrorType::NA)),
                ((6, 1), Data::Error(calamine::CellErrorType::Ref)),
            ]),
            formulas: [
                "SUMPRODUCT(A1:A8,B1:B8)",
                "SUMPRODUCT(A:A+1,B:B+1)",
                "SUMPRODUCT({0;2;0;#N/A;0;#REF!;0;0},B1:B8)",
                "SUMPRODUCT(A1:A8,B1:B7)",
                "SUMPRODUCT(A1:A8,#DIV/0!)",
                "SUMPRODUCT(A1:A8,{1}/{0})",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 3), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let cells = (1..=6).map(|row| format!("C{row}")).collect::<Vec<_>>();
        let values = calc
            .preview("Data", &cells)
            .unwrap()
            .into_iter()
            .map(|item| item.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                CalculationError::Ref,
                CalculationError::Ref,
                CalculationError::NA,
                CalculationError::NA,
                CalculationError::Div0,
                CalculationError::NA,
            ]
            .map(Value::Error)
        );
    }

    #[test]
    fn sumproduct_uses_a_single_shared_position_before_scanning_other_errors() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((2, 1), Data::Error(calamine::CellErrorType::NA)),
                ((3, 1), Data::Int(2)),
                ((4, 1), Data::Error(calamine::CellErrorType::Ref)),
                ((2, 2), Data::Error(calamine::CellErrorType::Value)),
                ((3, 2), Data::Int(3)),
                ((4, 2), Data::Error(calamine::CellErrorType::Div0)),
                ((3, 3), Data::Int(4)),
                ((3, 4), Data::Int(0)),
                ((3, 5), Data::Error(calamine::CellErrorType::Div0)),
                ((2, 6), Data::Error(calamine::CellErrorType::NA)),
                ((4, 6), Data::Error(calamine::CellErrorType::Ref)),
            ]),
            formulas: [
                "SUMPRODUCT(A1:A5,B1:B5,C1:C5)",
                "SUMPRODUCT(A:A+1,B:B+1,C:C)",
                "SUMPRODUCT(A1:A5,B1:B5,D1:D5)",
                "SUMPRODUCT(A1:A5,B1:B5,E1:E5)",
                "SUMPRODUCT(A1:A5,F1:F5,C1:C5)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 7), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let cells = (1..=5).map(|row| format!("G{row}")).collect::<Vec<_>>();
        let values = calc
            .preview("Data", &cells)
            .unwrap()
            .into_iter()
            .map(|item| item.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                Value::Number(24.0),
                Value::Number(48.0),
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
                Value::Error(CalculationError::NA),
            ]
        );
    }

    #[test]
    fn sumproduct_advances_multiple_factors_past_source_gaps() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((3, 1), Data::Error(calamine::CellErrorType::Ref)),
                ((2, 2), Data::Error(calamine::CellErrorType::NA)),
                ((4, 2), Data::Error(calamine::CellErrorType::Num)),
                ((1, 3), Data::Error(calamine::CellErrorType::Div0)),
                ((1, 6), Data::Error(calamine::CellErrorType::Ref)),
                ((2, 5), Data::Error(calamine::CellErrorType::NA)),
                ((2, 7), Data::Error(calamine::CellErrorType::Num)),
                ((3, 4), Data::Error(calamine::CellErrorType::Div0)),
            ]),
            formulas: [
                "SUMPRODUCT(A1:A6+1,B1:B6+1,C1:C6+1)",
                "SUMPRODUCT(A1:A6,B1:B6,C1:C6)",
                "SUMPRODUCT(D1:I1+1,D2:I2+1,D3:I3+1)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 10), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let values = calc
            .preview("Data", &["J1".into(), "J2".into(), "J3".into()])
            .unwrap()
            .into_iter()
            .map(|item| item.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                CalculationError::Num,
                CalculationError::Ref,
                CalculationError::Num
            ]
            .map(Value::Error)
        );
    }

    #[test]
    fn sumproduct_uses_single_numeric_source_with_operand_order_and_common_bounds() {
        let mut values = BTreeMap::from([
            ((2, 1), Data::Int(2)),
            ((3, 4), Data::Error(calamine::CellErrorType::Ref)),
        ]);
        for row in 1..=6 {
            values.insert((row, 2), Data::Int(2));
            values.insert((row, 3), Data::Int(3));
        }
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(1/A1:A6,B1:B6,C1:C6)",
                "SUMPRODUCT(B1:B6,1/A1:A6,C1:C6)",
                "SUMPRODUCT(1/A1:A6,B1:B6,D1:D6)",
                "SUMPRODUCT(1/A1:A6,E1:E6,D1:D6)",
                "SUMPRODUCT(B1:B6,1/A1:A6,E1:E6)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 8), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let values = calc
            .preview(
                "Data",
                &[
                    "H1".into(),
                    "H2".into(),
                    "H3".into(),
                    "H4".into(),
                    "H5".into(),
                ],
            )
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                Value::Number(3.0),
                Value::Error(CalculationError::Value),
                Value::Error(CalculationError::Ref),
                Value::Error(CalculationError::Ref),
                Value::Error(CalculationError::Value),
            ]
        );
    }

    #[test]
    fn sumproduct_keeps_source_errors_in_partial_mixed_ranges() {
        let mut values = BTreeMap::from([
            ((1, 1), Data::Int(3)),
            ((1, 5), Data::Int(1)),
            ((3, 5), Data::Error(calamine::CellErrorType::Num)),
            ((6, 5), Data::Int(6)),
            ((1, 7), Data::Error(calamine::CellErrorType::Ref)),
            ((4, 7), Data::Int(4)),
            ((3, 8), Data::Int(3)),
            ((1, 9), Data::Int(1)),
            ((6, 9), Data::Int(6)),
        ]);
        for row in 1..=6 {
            values.insert((row, 2), Data::Int(i64::from(row)));
        }
        for row in [2, 3, 5] {
            values.insert((row, 3), Data::Int(i64::from(row)));
        }
        for row in [2, 4, 6] {
            values.insert((row, 4), Data::Int(i64::from(row)));
        }
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(1/A1:A6,B1:B6,B1:B6,1/C1:C6,1/E1:E6,F1:F6)",
                "SUMPRODUCT(1/A1:A6,1/B1:B6,C1:C6,B1:B6,1/D1:D6)",
                "SUMPRODUCT(1/A1:A6,G1:G6,1/F1:F6,C1:C6)",
                "SUMPRODUCT(1/A1:A6,C1:C6,1/E1:E6,B1:B6,1/E1:E6)",
                "SUMPRODUCT(1/A1:A6,G1:G6,1/E1:E6,B1:B6,1/E1:E6)",
                "SUMPRODUCT(1/H1:H6,D1:D6,1/I1:I6,B1:B6)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 11), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let targets = (1..=6).map(|row| format!("K{row}")).collect::<Vec<_>>();
        let values = calc
            .preview("Data", &targets)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                Value::Error(CalculationError::Num),
                Value::Number(0.0),
                Value::Error(CalculationError::Ref),
                Value::Error(CalculationError::Num),
                Value::Error(CalculationError::Ref),
                Value::Number(0.0),
            ]
        );
    }

    #[test]
    fn sumproduct_retains_implicit_errors_after_the_same_empty_range_is_read() {
        let values = BTreeMap::from([
            ((1, 1), Data::Int(3)),
            ((2, 3), Data::Int(2)),
            ((4, 3), Data::Int(4)),
            ((2, 4), Data::Int(2)),
            ((4, 4), Data::Int(4)),
            ((6, 4), Data::Int(6)),
            ((1, 19), Data::Int(5)),
        ]);
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(1/A1:A6,D1:D6,1/F1:F6,C1:C6)",
                "SUMPRODUCT(1/A1:A6,D1:D6,1/F1:F6,C1:C6)",
                "SUM(G1:G6)",
                "SUMPRODUCT(1/A1:A6,D1:D6,1/G1:G6,C1:C6)",
                "SUMPRODUCT(1/A1:A6,D1:D6,1/H1:H6,C1:C6)",
                "SUM(J1:J6)+SUMPRODUCT(1/A1:A6,D1:D6,1/J1:J6,C1:C6)",
                "SUMPRODUCT(1/A1:A6,D1:D6,1/K1:K6,C1:C6)+SUM(K1:K6)",
                "IF(SUM(L1:L6)=0,SUMPRODUCT(1/A1:A6,D1:D6,1/L1:L6,C1:C6),0)",
                "SUM(T1:T3)+SUMPRODUCT(1/A1:A6,D1:D6,1/T1:T6,C1:C6)",
                "SUM(U1:U7)+SUMPRODUCT(1/A1:A6,D1:D6,1/U1:U6,C1:C6)",
                "COUNT(V3:V6)+SUMPRODUCT(1/A1:A6,D1:D6,1/V1:V6,C1:C6)",
                "SUM(W3:W5)+SUMPRODUCT(1/A1:A6,D1:D6,1/W1:W6,C1:C6)",
                "SUM(S1:S4)+SUMPRODUCT(1/A1:A6,D1:D6,1/S2:S7,C1:C6)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 14), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let targets = (1..=13).map(|row| format!("N{row}")).collect::<Vec<_>>();
        let values = calc
            .preview("Data", &targets)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
                Value::Error(CalculationError::Div0),
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
            ]
        );
    }

    #[test]
    fn numeric_edits_replay_cached_reads_in_the_current_formula_order() {
        let values = BTreeMap::from([
            ((9, 1), Data::Int(3)),
            ((10, 2), Data::Int(2)),
            ((12, 2), Data::Int(4)),
            ((14, 2), Data::Int(6)),
            ((10, 4), Data::Int(2)),
            ((12, 4), Data::Int(4)),
            ((1, 17), Data::Int(0)),
        ]);
        let formulas = [
            "IF(Q1=0,SUM(C9:C11),0)",
            "SUMPRODUCT(1/A9:A14,B9:B14,1/C9:C14,D9:D14)",
            "IFERROR(N2,5)",
            "N7+0",
            "SUMPRODUCT(1/A9:A14,B9:B14,1/E9:E14,D9:D14)",
            "SUMPRODUCT(1/A9:A14,B9:B14,1/F9:F14,D9:D14)",
            "SUM(E9:E11)",
            "SUM(F9:F11)",
            "Q1+0",
        ]
        .into_iter()
        .enumerate()
        .map(|(i, text)| ((i as u32 + 1, 14), Formula::ordinary(text.into())))
        .collect();
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas,
            excluded: Vec::new(),
        }]);
        let targets = ["N1", "N2", "N3", "N4", "N5", "N6", "N8", "N9"].map(str::to_owned);
        for (step, switch) in [0.0, 1.0, 0.0].into_iter().enumerate() {
            if step != 0 {
                let invalidated = calc
                    .edit(&NumericEdit {
                        sheet: "Data".into(),
                        cell: "Q1".into(),
                        number: switch,
                    })
                    .unwrap();
                assert_eq!(
                    invalidated,
                    ["N1", "N2", "N3", "N5", "N6", "N9"]
                        .map(|cell| ("Data".to_owned(), cell.to_owned()))
                );
            }
            let values = calc.preview("Data", &targets).unwrap();
            let error = Value::Error(CalculationError::Div0);
            let zero = Value::Number(0.0);
            assert_eq!(
                values[1].calculated,
                if step == 1 {
                    zero.clone()
                } else {
                    error.clone()
                }
            );
            assert_eq!(
                values[2].calculated,
                Value::Number(if step == 1 { 0.0 } else { 5.0 })
            );
            assert_eq!(values[4].calculated, error);
            assert_eq!(values[5].calculated, zero);
            assert_eq!(values[7].calculated, Value::Number(switch));
        }
    }

    #[test]
    fn sumproduct_tracks_aggregate_reads_without_using_unselected_errors() {
        let values = BTreeMap::from([
            ((9, 1), Data::Int(3)),
            ((10, 2), Data::Int(2)),
            ((12, 2), Data::Int(4)),
            ((14, 2), Data::Int(6)),
            ((10, 4), Data::Int(2)),
            ((12, 4), Data::Int(4)),
            ((1, 17), Data::Int(1)),
        ]);
        let cases = [
            ("E", "OFFSET(B9,IF(Q1=0,SUM(E9:E11)+#REF!,0),0,6,1)"),
            ("F", "OFFSET(B9,IF(Q1=0,COUNT(F9:F11),0),0,6,1)"),
            ("G", "OFFSET(B9,IF(FALSE,SUM(G9:G11),0),0,6,1)"),
            ("H", "ROUND(B9:B14,IF(Q1=0,SUM(H9:H11),0))"),
            ("I", "B9:B14+IF(Q1=0,SUM(I9:I11),0)"),
            ("J", "OFFSET(B9,IF(Q1<>0,#REF!,SUM(J9:J11)),0,6,1)"),
            ("K", "OFFSET(B9,IF(Q1=0,IF(FALSE,SUM(K9:K11),0),0),0,6,1)"),
        ];
        let formulas = cases
            .into_iter()
            .enumerate()
            .map(|(index, (column, argument))| {
                let formula =
                    format!("SUMPRODUCT(1/A9:A14,{argument},1/{column}9:{column}14,D9:D14)");
                ((index as u32 + 1, 14), Formula::ordinary(formula))
            })
            .collect();
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas,
            excluded: Vec::new(),
        }]);
        let targets = ["N1", "N2", "N3", "N4", "N5", "N6", "N7"].map(str::to_owned);
        let calculated = calc
            .preview("Data", &targets)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            calculated,
            [
                Value::Error(CalculationError::Div0),
                Value::Number(0.0),
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
                Value::Error(CalculationError::Div0),
                Value::Error(CalculationError::Ref),
                Value::Number(0.0),
            ]
        );
    }

    #[test]
    fn conditional_aggregates_record_the_ranges_used_by_sumproduct() {
        let values = BTreeMap::from([
            ((9, 1), Data::Int(3)),
            ((10, 2), Data::Int(2)),
            ((12, 2), Data::Int(4)),
            ((14, 2), Data::Int(6)),
            ((10, 4), Data::Int(2)),
            ((12, 4), Data::Int(4)),
            ((1, 26), Data::Int(0)),
            ((10, 26), Data::Int(2)),
        ]);
        let cases = [
            ("E", "SUMIF(Z9:Z11,\"<0\",E9)"),
            ("F", "SUMIF(F9:F11,\"=\",Y9:Y11)"),
            ("G", "IFERROR(COUNTIFS(G9:G11,\"missing\",Z9:Z10,\">0\"),0)"),
            ("H", "IFERROR(COUNTIFS(Z9:Z10,\">0\",H9:H11,\"missing\"),0)"),
            ("I", "IF(Z1=0,SUMIFS(I9:I11,Z9:Z11,\">0\"),0)"),
            ("J", "SUMIFS(Y9:Y11,Z9:Z11,\"<0\",J9:J11,\"=\")"),
            ("K", "IFERROR(SUMIFS(K9:K11,Z9:Z10,\">0\"),0)"),
        ];
        let mut formulas: BTreeMap<_, _> = cases
            .into_iter()
            .enumerate()
            .map(|(index, (column, parameter))| {
                let formula = format!(
                    "SUMPRODUCT(1/A9:A14,OFFSET(B9,{parameter},0,6,1),1/{column}9:{column}14,D9:D14)"
                );
                ((index as u32 + 1, 14), Formula::ordinary(formula))
            })
            .collect();
        formulas.insert(
            (8, 14),
            Formula::ordinary(
                "COUNTIFS(L9:L11,\"=\",Z9:Z11,IF(IFERROR(SUMPRODUCT(1/A9:A14,B9:B14,1/L9:L14,D9:D14),-1)=0,\">0\",\"<0\"))"
                    .into(),
            ),
        );
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas,
            excluded: Vec::new(),
        }]);
        let targets = ["N1", "N2", "N3", "N4", "N5", "N6", "N7", "N8"].map(str::to_owned);
        let div0 = Value::Error(CalculationError::Div0);
        let zero = Value::Number(0.0);
        let mut expected = [
            div0.clone(),
            zero.clone(),
            div0.clone(),
            zero.clone(),
            div0.clone(),
            div0,
            zero.clone(),
            Value::Number(1.0),
        ];
        for switch in [0.0, 1.0] {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: "Z1".into(),
                number: switch,
            })
            .unwrap();
            if switch == 1.0 {
                expected[4] = zero.clone();
            }
            let actual = calc
                .preview("Data", &targets)
                .unwrap()
                .into_iter()
                .map(|cell| cell.calculated)
                .collect::<Vec<_>>();
            assert_eq!(actual, expected);
        }
    }

    #[test]
    fn sumproduct_reads_rectangles_in_calculation_order() {
        let values = BTreeMap::from([
            ((9, 1), Data::Int(3)),
            ((10, 2), Data::Int(2)),
            ((12, 2), Data::Int(4)),
            ((14, 2), Data::Int(6)),
            ((10, 4), Data::Int(2)),
            ((12, 4), Data::Int(4)),
            ((9, 27), Data::Int(3)),
            ((10, 30), Data::Int(2)),
            ((12, 30), Data::Int(4)),
            ((14, 30), Data::Int(6)),
            ((10, 36), Data::Int(2)),
            ((12, 36), Data::Int(4)),
        ]);
        let formulas = [
            "N3+(0+COUNT(F9:F11))",
            "COUNTIF(E8:E16,\">0\")+SUMPRODUCT(1/A9:A14,B9:B14,1/E9:E14,D9:D14)",
            "SUMPRODUCT(1/A9:A14,B9:B14,1/F9:F14,D9:D14)",
            "COUNT(G7:G17)+COUNT(G7:G17)+SUMPRODUCT(1/A9:A14,B9:B14,1/G9:G14,D9:D14)",
            "COUNT(H7:H17)+SUMPRODUCT(1/A9:A14,B9:B14,1/H9:H14,D9:D14)",
            "COUNT(AH9:AH14)+SUMPRODUCT(1/AA9:AB14,AD9:AE14,1/AG9:AH14,AJ9:AK14)",
            "#REF!+COUNT(J9:J11)",
            "SUMPRODUCT(1/A9:A14,B9:B14,1/J9:J14,D9:D14)",
        ]
        .into_iter()
        .enumerate()
        .map(|(index, expression)| ((index as u32 + 1, 14), Formula::ordinary(expression.into())))
        .collect();
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas,
            excluded: Vec::new(),
        }]);
        let targets = ["N1", "N2", "N3", "N4", "N5", "N6", "N7", "N8"].map(str::to_owned);
        let actual: Vec<_> = calculation
            .preview("Data", &targets)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect();
        let div0 = Value::Error(CalculationError::Div0);
        assert_eq!(
            actual,
            [
                div0.clone(),
                div0.clone(),
                div0.clone(),
                div0.clone(),
                Value::Number(0.0),
                div0.clone(),
                Value::Error(CalculationError::Ref),
                div0,
            ]
        );
    }

    #[test]
    fn sumproduct_keeps_read_order_across_deferred_formulas() {
        const PRODUCT: &str = "SUMPRODUCT(1/A9:A14,B9:B14,1/C9:C14,D9:D14)";
        const COUNT: &str = "COUNT(C9:C11)";
        let div0 = Value::Error(CalculationError::Div0);
        let zero = Value::Number(0.0);
        let cases = [
            (
                format!("{COUNT}+N3"),
                PRODUCT,
                Some(div0.clone()),
                div0.clone(),
            ),
            (
                format!("IFERROR({COUNT}+N3,0)+UNKNOWN_TEST_FUNCTION()"),
                PRODUCT,
                None,
                zero,
            ),
            (
                "#REF!+(N3+0)".to_owned(),
                COUNT,
                Some(Value::Error(CalculationError::Ref)),
                div0,
            ),
        ];
        for (head, tail, expected, next_formula) in cases {
            let mut formulas = BTreeMap::from([
                ((1, 14), Formula::ordinary(head)),
                ((2, 14), Formula::ordinary(PRODUCT.into())),
                ((70, 14), Formula::ordinary(tail.into())),
            ]);
            for row in 3..70 {
                formulas.insert((row, 14), Formula::ordinary(format!("N{}+0", row + 1)));
            }
            let mut calculation = Calculation::from_sheets(vec![Sheet {
                name: "Data".into(),
                values: BTreeMap::from([
                    ((9, 1), Data::Int(3)),
                    ((10, 2), Data::Int(2)),
                    ((12, 2), Data::Int(4)),
                    ((14, 2), Data::Int(6)),
                    ((10, 4), Data::Int(2)),
                    ((12, 4), Data::Int(4)),
                ]),
                formulas,
                excluded: Vec::new(),
            }]);
            let result = calculation.cell((0, (1, 14)), 0);
            if let Some(expected) = expected {
                assert_eq!(result.unwrap(), expected);
            } else {
                assert!(result.is_err());
                assert!(!calculation.memo.contains_key(&(0, (70, 14))));
            }
            assert_eq!(calculation.cell((0, (2, 14)), 0).unwrap(), next_formula);
        }
    }

    #[test]
    fn sumproduct_finishes_deferred_array_arguments_after_an_array_error() {
        let mut formulas = BTreeMap::from([
            (
                (1, 14),
                Formula::ordinary("SUMPRODUCT(1/A9:A14,OFFSET(B9,N5,0,6,1),D9:D14)".into()),
            ),
            (
                (2, 14),
                Formula::ordinary("SUMPRODUCT(1/A9:A14,B9:B14,1/C9:C14,D9:D14)".into()),
            ),
            ((3, 14), Formula::ordinary("IFERROR(N1,71)".into())),
            ((70, 14), Formula::ordinary("COUNT(C9:C11)".into())),
        ]);
        for row in 5..70 {
            formulas.insert((row, 14), Formula::ordinary(format!("N{}+0", row + 1)));
        }
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((9, 1), Data::Int(3)),
                ((10, 2), Data::Int(2)),
                ((12, 2), Data::Int(4)),
                ((14, 2), Data::Int(6)),
                ((10, 4), Data::Int(2)),
                ((12, 4), Data::Int(4)),
            ]),
            formulas,
            excluded: Vec::new(),
        }]);
        for (row, expected) in [
            (1, Value::Number(0.0)),
            (2, Value::Error(CalculationError::Div0)),
            (3, Value::Number(0.0)),
        ] {
            assert_eq!(calculation.cell((0, (row, 14)), 0).unwrap(), expected);
        }
    }

    #[test]
    fn sumproduct_uses_the_intersection_of_shortened_prefix_ranges() {
        let values = BTreeMap::from([
            ((2, 1), Data::Int(1)),
            ((4, 1), Data::Int(3)),
            ((1, 2), Data::Int(2)),
            ((3, 4), Data::Error(calamine::CellErrorType::Ref)),
            ((6, 5), Data::Int(1)),
        ]);
        let formulas = [
            "SUMPRODUCT(A1:A6,1/B1:B6,C1:C6)",
            "SUMPRODUCT(A1:A6,1/B1:B6,D1:D6)",
            "SUMPRODUCT(A1:A6,E1:E6,1/B1:B6,C1:C6)",
            "SUMPRODUCT(A1:A6,E1:E6,1/B1:B6,D1:D6)",
        ]
        .into_iter()
        .enumerate()
        .map(|(index, expression)| ((index as u32 + 1, 14), Formula::ordinary(expression.into())))
        .collect();
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas,
            excluded: Vec::new(),
        }]);
        for (offset, expected) in [
            Value::Error(CalculationError::Value),
            Value::Error(CalculationError::Ref),
            Value::Number(0.0),
            Value::Error(CalculationError::Ref),
        ]
        .into_iter()
        .enumerate()
        {
            assert_eq!(
                calculation.cell((0, (offset as u32 + 1, 14)), 0).unwrap(),
                expected
            );
        }
    }

    #[test]
    fn sumproduct_checks_dimensions_when_a_numeric_source_has_generated_errors() {
        let mut values = BTreeMap::from([
            ((8, 1), Data::Int(2)),
            ((4, 3), Data::Int(0)),
            ((8, 3), Data::Int(2)),
            ((7, 4), Data::Error(calamine::CellErrorType::NA)),
        ]);
        for row in 1..=8 {
            values.insert((row, 2), Data::Int(2));
        }
        let cases = [
            ("SUMPRODUCT(1/A1:A8,B1:B8)", CalculationError::Div0),
            ("SUMPRODUCT(1/A1:A8,B1:B8,2)", CalculationError::Value),
            ("SUMPRODUCT(1/A1:A8,B1:B7)", CalculationError::Value),
            ("SUMPRODUCT(1/A1:A8,D1:D7)", CalculationError::NA),
            ("SUMPRODUCT(1/C1:C8,D1:D7)", CalculationError::Div0),
            ("SUMPRODUCT(0,1/E1:E8,B1:B8)", CalculationError::Value),
            ("SUMPRODUCT(1/E1:E8,B1:B8,0)", CalculationError::Div0),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(row, (expr, _))| ((row as u32 + 1, 14), Formula::ordinary((*expr).into())))
                .collect(),
            excluded: Vec::new(),
        }]);
        for (row, (_, error)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (row as u32 + 1, 14)), 0).unwrap(),
                Value::Error(error)
            );
        }
    }

    #[test]
    fn sumproduct_handles_zero_tails_and_sources_after_an_empty_range() {
        let cases = [
            (
                "SUMPRODUCT(1/A20:H20,1/A21:H21,A22:H22)",
                Value::Error(CalculationError::Value),
            ),
            (
                "SUMPRODUCT(1/A20:H20,1/A21:H21,A22:H22,A23:H23)",
                Value::Error(CalculationError::Ref),
            ),
            (
                "SUMPRODUCT(1/A20:H20,1/A24:H24,A22:H22)",
                Value::Number(0.0),
            ),
            (
                "SUMPRODUCT(1/A30:A37,1/B30:B37,C30:C37,(-1)^(D30:D37/2+0.5))",
                Value::Error(CalculationError::Num),
            ),
            (
                "SUMPRODUCT(1/A30:A37,1/F30:F37,C30:C37,1/E30:E37,(-1)^(D30:D37/2+0.5))",
                Value::Error(CalculationError::Num),
            ),
            (
                "SUMPRODUCT(1/A30:A37,1/F30:F37,1/E30:E37,C30:C37,(-1)^(D30:D37/2+0.5))",
                Value::Error(CalculationError::Div0),
            ),
            (
                "SUMPRODUCT(1/A20:H20,1/A21:H21,(-1)^(A25:H25/2+0.5),A23:H23,A22:H22)",
                Value::Error(CalculationError::Num),
            ),
            (
                "SUMPRODUCT(1/A30:A37,1/G30:G37,H30:H37,I30:I37)",
                Value::Error(CalculationError::Ref),
            ),
            (
                "SUMPRODUCT(1/A30:A37,1/G30:G37,H30:H37,J30:J37)",
                Value::Error(CalculationError::Num),
            ),
            (
                "SUMPRODUCT(1/A30:A37,1/F30:F37,H30:H37,J30:J37)",
                Value::Error(CalculationError::Ref),
            ),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((20, 2), Data::Int(3)),
                ((20, 8), Data::Int(2)),
                ((21, 1), Data::Int(3)),
                ((21, 7), Data::Int(2)),
                ((23, 8), Data::Error(calamine::CellErrorType::Ref)),
                ((24, 1), Data::Int(2)),
                ((24, 8), Data::Int(4)),
                ((31, 1), Data::Int(3)),
                ((37, 1), Data::Int(2)),
                ((30, 2), Data::Int(3)),
                ((36, 2), Data::Int(2)),
                ((31, 4), Data::Int(2)),
                ((34, 4), Data::Int(5)),
                ((30, 6), Data::Int(2)),
                ((37, 6), Data::Int(2)),
                ((30, 7), Data::Int(2)),
                ((34, 7), Data::Error(calamine::CellErrorType::Num)),
                ((37, 7), Data::Int(2)),
                ((37, 8), Data::Error(calamine::CellErrorType::Ref)),
                ((37, 9), Data::Int(0)),
                ((34, 10), Data::Int(4)),
            ]),
            formulas: cases
                .iter()
                .enumerate()
                .map(|(row, (expr, _))| ((row as u32 + 1, 14), Formula::ordinary((*expr).into())))
                .collect(),
            excluded: Vec::new(),
        }]);
        for (row, (_, value)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (row as u32 + 1, 14)), 0).unwrap(),
                value
            );
        }
    }

    #[test]
    fn sumproduct_preserves_stored_errors_before_shortened_projections() {
        let mut values = BTreeMap::from([
            ((7, 2), Data::Error(calamine::CellErrorType::Ref)),
            ((8, 2), Data::Int(5)),
            ((7, 3), Data::Int(5)),
            ((1, 4), Data::Int(3)),
            ((8, 4), Data::Int(5)),
            ((5, 5), Data::Int(2)),
            ((2, 6), Data::Error(calamine::CellErrorType::Ref)),
            ((5, 6), Data::Int(3)),
            ((2, 7), Data::Error(calamine::CellErrorType::Ref)),
            ((5, 7), Data::Error(calamine::CellErrorType::Null)),
            ((1, 9), Data::Int(3)),
            ((5, 9), Data::Int(5)),
            ((7, 9), Data::Int(3)),
        ]);
        for row in 1..=8 {
            values.insert((row, 1), Data::Int(2));
        }
        let cases = [
            ("SUMPRODUCT(A1:A8,B1:B8,1/C1:C8)", CalculationError::Ref),
            ("SUMPRODUCT(A1:A8,B1:B8,1/D1:D8)", CalculationError::Div0),
            (
                "SUMPRODUCT(A1:A8,B1:B8+1,1/D1:D8,1/C1:C8)",
                CalculationError::Ref,
            ),
            (
                "SUMPRODUCT(E1:E8,F1:F8,(-1)^(H1:H8/2+0.5))",
                CalculationError::Ref,
            ),
            ("SUMPRODUCT(E1:E8,G1:G8,1/D1:D8)", CalculationError::Null),
            ("SUMPRODUCT(E1:E8,G1:G8+1,1/I1:I8)", CalculationError::Ref),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(index, (formula, _))| {
                    ((index as u32 + 1, 14), Formula::ordinary((*formula).into()))
                })
                .collect(),
            excluded: Vec::new(),
        }]);
        for (index, (_, error)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (index as u32 + 1, 14)), 0).unwrap(),
                Value::Error(error)
            );
        }
    }

    #[test]
    fn sumproduct_checks_source_bounds_before_propagating_leading_errors() {
        let values = BTreeMap::from([
            ((5, 1), Data::Int(3)),
            ((6, 1), Data::Int(3)),
            ((1, 2), Data::Int(2)),
            ((1, 3), Data::Int(2)),
            ((1, 4), Data::Error(calamine::CellErrorType::Ref)),
            ((5, 5), Data::Error(calamine::CellErrorType::NA)),
            ((6, 5), Data::Int(3)),
            ((12, 2), Data::Int(3)),
            ((12, 3), Data::Int(3)),
            ((13, 1), Data::Int(3)),
            ((13, 2), Data::Int(3)),
            ((13, 3), Data::Int(3)),
            ((12, 6), Data::Int(2)),
            ((12, 10), Data::Int(2)),
            ((23, 1), Data::Int(2)),
            ((25, 1), Data::Int(3)),
            ((21, 11), Data::Int(3)),
            ((28, 11), Data::Int(4)),
            ((28, 12), Data::Int(0)),
            ((32, 1), Data::Int(4)),
            ((34, 1), Data::Int(6)),
            ((37, 1), Data::Int(2)),
            ((31, 11), Data::Int(2)),
            ((37, 11), Data::Int(3)),
            ((31, 12), Data::Int(0)),
        ]);
        let cases = [
            ("SUMPRODUCT(1/A1:A8,B1:B8,C1:C8)", Value::Number(0.0)),
            (
                "SUMPRODUCT(1/A1:A8,D1:D8,C1:C8)",
                Value::Error(CalculationError::Ref),
            ),
            (
                "SUMPRODUCT(1/A1:A8,(-1)^(H1:H8/2+0.5),B1:B8,C1:C8)",
                Value::Error(CalculationError::Num),
            ),
            (
                "SUMPRODUCT(1/A1:A8,B1:B8,C1:C8,(-1)^(H1:H8/2+0.5))",
                Value::Number(0.0),
            ),
            (
                "SUMPRODUCT(1/E1:E8,(-1)^(H1:H8/2+0.5),B1:B8,C1:C8)",
                Value::Error(CalculationError::NA),
            ),
            (
                "SUMPRODUCT(1/A11:C13,F11:H13,J11:L13)",
                Value::Error(CalculationError::Div0),
            ),
            (
                "SUMPRODUCT(1/A21:A29,1/K21:K29,L21:L29)",
                Value::Error(CalculationError::Value),
            ),
            (
                "SUMPRODUCT(1/A31:A37,1/K31:K37,(-1)^(H31:H37/2+0.5),L31:L37)",
                Value::Error(CalculationError::Num),
            ),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(index, (formula, _))| {
                    ((index as u32 + 1, 14), Formula::ordinary((*formula).into()))
                })
                .collect(),
            excluded: Vec::new(),
        }]);
        for (index, (formula, expected)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (index as u32 + 1, 14)), 0).unwrap(),
                expected,
                "{formula}",
            );
        }
    }

    #[test]
    fn sumproduct_reduces_the_common_rectangle_to_a_sourced_point() {
        let values = BTreeMap::from([
            ((6, 1), Data::Int(3)),
            ((7, 1), Data::Int(5)),
            ((1, 2), Data::Int(2)),
            ((6, 2), Data::Int(2)),
            ((1, 3), Data::Int(3)),
            ((6, 3), Data::Int(3)),
            ((1, 4), Data::Int(2)),
            ((6, 4), Data::Int(0)),
            ((1, 5), Data::Int(3)),
            ((7, 5), Data::Error(calamine::CellErrorType::Value)),
            ((1, 6), Data::Int(2)),
            ((6, 6), Data::Error(calamine::CellErrorType::Ref)),
            ((1, 7), Data::Int(1)),
            ((7, 7), Data::Int(1)),
            ((6, 8), Data::Error(calamine::CellErrorType::NA)),
            ((7, 8), Data::Int(5)),
        ]);
        let cases = [
            ("SUMPRODUCT(1/A1:A7,B1:B7,C1:C7)", Value::Number(2.0)),
            (
                "SUMPRODUCT(1/A1:A7,D1:D7,1/E1:E7)",
                Value::Error(CalculationError::Value),
            ),
            (
                "SUMPRODUCT(1/A1:A7,F1:F7,E1:E7+1,G1:G7)",
                Value::Error(CalculationError::Ref),
            ),
            (
                "SUMPRODUCT(1/H1:H7,B1:B7,1/E1:E7,G1:G7)",
                Value::Error(CalculationError::NA),
            ),
            (
                "SUMPRODUCT(1/A1:A7,B1:B7,1/E1:E7)",
                Value::Error(CalculationError::Div0),
            ),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(index, (formula, _))| {
                    ((index as u32 + 1, 14), Formula::ordinary((*formula).into()))
                })
                .collect(),
            excluded: Vec::new(),
        }]);
        for (index, (formula, expected)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (index as u32 + 1, 14)), 0).unwrap(),
                expected,
                "{formula}"
            );
        }
    }

    #[test]
    fn sumproduct_orders_references_and_calculated_ranges_at_one_point() {
        let values = BTreeMap::from([
            ((6, 1), Data::Int(3)),
            ((7, 1), Data::Int(5)),
            ((6, 2), Data::Int(2)),
            ((1, 3), Data::Int(3)),
            ((7, 3), Data::Error(calamine::CellErrorType::Value)),
            ((4, 4), Data::Int(3)),
            ((7, 4), Data::Error(calamine::CellErrorType::Value)),
            ((6, 5), Data::Int(0)),
            ((1, 6), Data::Int(3)),
            ((6, 6), Data::Int(3)),
            ((7, 6), Data::Error(calamine::CellErrorType::Value)),
            ((1, 7), Data::Int(1)),
            ((7, 7), Data::Int(1)),
        ]);
        let cases = [
            (
                "SUMPRODUCT(1/A1:A7,B1:B7,1/C1:C7)",
                Value::Error(CalculationError::Div0),
            ),
            (
                "SUMPRODUCT(1/A1:A7,B1:B7,1/D1:D7)",
                Value::Error(CalculationError::Value),
            ),
            (
                "SUMPRODUCT(1/A1:A7,E1:E7,1/F1:F7)",
                Value::Error(CalculationError::Value),
            ),
            (
                "SUMPRODUCT(1/A1:A7,1/F1:F7,E1:E7,G1:G7)",
                Value::Number(0.0),
            ),
            (
                "SUMPRODUCT(1/A1:A7,1/C1:C7,E1:E7,G1:G7)",
                Value::Error(CalculationError::Div0),
            ),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(index, (formula, _))| {
                    ((index as u32 + 1, 10), Formula::ordinary((*formula).into()))
                })
                .collect(),
            excluded: Vec::new(),
        }]);
        for (index, (formula, expected)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (index as u32 + 1, 10)), 0).unwrap(),
                expected,
                "{formula}",
            );
        }
    }

    #[test]
    fn sumproduct_prefers_the_leading_stored_error_when_a_later_source_is_clipped() {
        let values = BTreeMap::from([
            ((1, 1), Data::Error(calamine::CellErrorType::NA)),
            ((5, 1), Data::Int(3)),
            ((8, 1), Data::Int(5)),
            ((5, 2), Data::Int(2)),
            ((1, 3), Data::Int(3)),
            ((8, 3), Data::Error(calamine::CellErrorType::Value)),
            ((6, 4), Data::Error(calamine::CellErrorType::Value)),
            ((8, 4), Data::Int(5)),
            ((1, 5), Data::Int(3)),
            ((5, 5), Data::Int(3)),
            ((8, 5), Data::Error(calamine::CellErrorType::NA)),
            ((4, 6), Data::Int(3)),
            ((6, 6), Data::Int(3)),
        ]);
        let cases = [
            ("SUMPRODUCT(1/A1:A8,B1:B8,1/D1:D8)", CalculationError::NA),
            ("SUMPRODUCT(1/E1:E8,1/D1:D8,B1:B8)", CalculationError::NA),
            ("SUMPRODUCT(1/A1:A8,B1:B8,1/F1:F8)", CalculationError::NA),
            ("SUMPRODUCT(1/A1:A8,B1:B8,1/C1:C8)", CalculationError::Div0),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(index, (formula, _))| {
                    ((index as u32 + 1, 10), Formula::ordinary((*formula).into()))
                })
                .collect(),
            excluded: Vec::new(),
        }]);
        for (index, (formula, expected)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (index as u32 + 1, 10)), 0).unwrap(),
                Value::Error(expected),
                "{formula}",
            );
        }
    }

    #[test]
    fn sumproduct_uses_the_common_point_and_order_of_complete_computed_ranges() {
        let mut values: BTreeMap<_, _> = (1..=8).map(|row| ((row, 1), Data::Int(3))).collect();
        values.extend([
            ((1, 2), Data::Error(calamine::CellErrorType::NA)),
            ((5, 2), Data::Int(3)),
            ((8, 2), Data::Int(5)),
            ((5, 3), Data::Int(2)),
            ((5, 4), Data::Int(0)),
            ((1, 5), Data::Int(3)),
            ((8, 5), Data::Error(calamine::CellErrorType::Value)),
            ((1, 6), Data::Int(3)),
            ((4, 6), Data::Error(calamine::CellErrorType::Value)),
            ((1, 8), Data::Int(3)),
            ((8, 8), Data::Int(5)),
        ]);
        let cases = [
            ("SUMPRODUCT(A1:A8,C1:C8,1/F1:F8)", CalculationError::Value),
            ("SUMPRODUCT(A1:A8,C1:C8,1/E1:E8)", CalculationError::Div0),
            (
                "SUMPRODUCT(A1:A8,1/H1:H8,(-1)^(G1:G8/2+0.5),C1:C8)",
                CalculationError::Num,
            ),
            (
                "SUMPRODUCT(A1:A8,1/E1:E8,(-1)^(G1:G8/2+0.5),C1:C8)",
                CalculationError::Value,
            ),
            ("SUMPRODUCT(1/B1:B8,D1:D8,1/E1:E8)", CalculationError::Value),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(index, (formula, _))| {
                    ((index as u32 + 1, 11), Formula::ordinary((*formula).into()))
                })
                .collect(),
            excluded: Vec::new(),
        }]);
        for (index, (formula, expected)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (index as u32 + 1, 11)), 0).unwrap(),
                Value::Error(expected),
                "{formula}",
            );
        }
    }

    #[test]
    fn sumproduct_selects_a_stored_error_beyond_the_first_operand_sources() {
        use calamine::CellErrorType;

        for (start, anchor, expected) in [
            (
                Data::Error(CellErrorType::NA),
                Data::Int(2),
                CalculationError::NA,
            ),
            (
                Data::Int(3),
                Data::Error(CellErrorType::Ref),
                CalculationError::Ref,
            ),
            (Data::Int(3), Data::Int(2), CalculationError::Value),
        ] {
            let mut calculation = Calculation::from_sheets(vec![Sheet {
                name: "Data".into(),
                values: BTreeMap::from([
                    ((1, 1), start),
                    ((6, 1), Data::Int(3)),
                    ((7, 2), anchor),
                    ((1, 3), Data::Int(3)),
                    ((13, 3), Data::Error(CellErrorType::Value)),
                ]),
                formulas: BTreeMap::from([(
                    (1, 5),
                    Formula::ordinary("SUMPRODUCT(1/A1:A13,B1:B13,C1:C13)".into()),
                )]),
                excluded: Vec::new(),
            }]);
            assert_eq!(
                calculation.cell((0, (1, 5)), 0).unwrap(),
                Value::Error(expected),
            );
        }
    }

    #[test]
    fn sumproduct_orders_generated_errors_against_a_common_point_reference() {
        let reference = "A5:C7";
        let generated = "(-1)^(A9:C11/2+0.5)";
        for (first_column, first_later, second_later, expected) in [
            (1, reference, generated, Value::Number(0.0)),
            (1, generated, reference, Value::Error(CalculationError::Num)),
            (2, reference, generated, Value::Error(CalculationError::Num)),
        ] {
            let expression = format!("SUMPRODUCT(1/A1:C3,{first_later},{second_later})");
            let mut calculation = Calculation::from_sheets(vec![Sheet {
                name: "Data".into(),
                values: BTreeMap::from([
                    ((1, first_column), Data::Int(3)),
                    ((2, 1), Data::Int(1)),
                    ((6, 2), Data::Int(0)),
                ]),
                formulas: BTreeMap::from([((1, 5), Formula::ordinary(expression.clone()))]),
                excluded: Vec::new(),
            }]);
            assert_eq!(
                calculation.cell((0, (1, 5)), 0).unwrap(),
                expected,
                "{expression}"
            );
        }
    }

    #[test]
    fn sumproduct_reuses_reads_of_generated_errors_before_later_stored_errors() {
        let values = BTreeMap::from([
            ((1, 1), Data::Int(3)),
            ((2, 1), Data::Int(1)),
            ((6, 2), Data::Int(2)),
            ((14, 2), Data::Error(calamine::CellErrorType::Ref)),
        ]);
        for (prior, expected) in [
            ("COUNT(A1:C3)", CalculationError::Ref),
            ("COUNT(A9:C11)", CalculationError::Num),
        ] {
            let mut calculation = Calculation::from_sheets(vec![Sheet {
                name: "Data".into(),
                values: values.clone(),
                formulas: BTreeMap::from([
                    ((1, 5), Formula::ordinary(prior.into())),
                    (
                        (2, 5),
                        Formula::ordinary(
                            "SUMPRODUCT(1/A1:C3,A5:C7,(-1)^(A9:C11/2+0.5),A13:C15)".into(),
                        ),
                    ),
                ]),
                excluded: Vec::new(),
            }]);
            calculation.cell((0, (1, 5)), 0).unwrap();
            assert_eq!(
                calculation.cell((0, (2, 5)), 0).unwrap(),
                Value::Error(expected),
                "{prior}"
            );
        }
    }

    #[test]
    fn sumproduct_uses_stored_errors_in_clipped_computed_ranges_after_numeric_references() {
        let data = BTreeMap::from([
            ((1, 1), Data::Int(2)),
            ((4, 1), Data::Int(2)),
            ((5, 2), Data::Error(calamine::CellErrorType::NA)),
            ((6, 2), Data::Int(5)),
            ((2, 3), Data::Int(2)),
            ((5, 3), Data::Int(2)),
        ]);
        for (first_source, expected) in [(2, CalculationError::NA), (1, CalculationError::Div0)] {
            let mut values = data.clone();
            values.insert((first_source, 2), Data::Int(3));
            values.insert((first_source + 1, 2), Data::Int(4));
            let mut calculation = Calculation::from_sheets(vec![Sheet {
                name: "Data".into(),
                values,
                formulas: BTreeMap::from([(
                    (1, 5),
                    Formula::ordinary("SUMPRODUCT(A1:A6,1/B1:B6,C1:C6)".into()),
                )]),
                excluded: Vec::new(),
            }]);
            assert_eq!(
                calculation.cell((0, (1, 5)), 0).unwrap(),
                Value::Error(expected),
            );
        }
    }

    #[test]
    fn sumproduct_keeps_stored_errors_after_a_full_range_point_product_stops() {
        let base = BTreeMap::from([
            ((5, 1), Data::Int(4)),
            ((1, 2), Data::Int(2)),
            ((8, 2), Data::Int(4)),
            ((1, 3), Data::Int(4)),
            ((8, 3), Data::Int(2)),
        ]);
        let scenarios = [
            (
                None,
                None,
                None,
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
            ),
            (
                Some(0),
                None,
                Some(calamine::CellErrorType::Value),
                Value::Error(CalculationError::Value),
                Value::Error(CalculationError::Div0),
            ),
            (
                None,
                Some(Data::Int(2)),
                Some(calamine::CellErrorType::NA),
                Value::Error(CalculationError::NA),
                Value::Number(0.0),
            ),
            (
                Some(2),
                Some(Data::Int(2)),
                None,
                Value::Number(0.25),
                Value::Number(0.25),
            ),
            (
                None,
                Some(Data::Error(calamine::CellErrorType::Ref)),
                None,
                Value::Error(CalculationError::Ref),
                Value::Error(CalculationError::Ref),
            ),
        ];
        for (gate, middle, last_error, gate_first, tail_first) in scenarios {
            let mut values = base.clone();
            if let Some(gate) = gate {
                values.insert((5, 2), Data::Int(gate));
            }
            if let Some(middle) = middle {
                values.insert((5, 3), middle);
            }
            if let Some(error) = last_error {
                values.insert((8, 3), Data::Error(error));
            }
            let mut calculation = Calculation::from_sheets(vec![Sheet {
                name: "Data".into(),
                values,
                formulas: BTreeMap::from([
                    (
                        (1, 5),
                        Formula::ordinary("SUMPRODUCT(1/A1:A8,B1:B8,1/C1:C8)".into()),
                    ),
                    (
                        (2, 5),
                        Formula::ordinary("SUMPRODUCT(1/A1:A8,1/C1:C8,B1:B8)".into()),
                    ),
                ]),
                excluded: Vec::new(),
            }]);
            assert_eq!(calculation.cell((0, (1, 5)), 0).unwrap(), gate_first);
            assert_eq!(calculation.cell((0, (2, 5)), 0).unwrap(), tail_first);
        }
    }

    #[test]
    fn sumproduct_uses_the_stored_extent_after_a_single_reference_value() {
        let values = BTreeMap::from([
            ((4, 1), Data::Int(2)),
            ((1, 2), Data::Int(4)),
            ((4, 2), Data::Int(2)),
            ((8, 2), Data::Error(calamine::CellErrorType::Value)),
            ((2, 3), Data::Error(calamine::CellErrorType::Ref)),
            ((4, 3), Data::Int(4)),
            ((8, 3), Data::Int(2)),
        ]);
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: values.clone(),
            formulas: BTreeMap::from([
                (
                    (1, 5),
                    Formula::ordinary("SUMPRODUCT(A1:A8,1/B1:B8,1/C1:C8)".into()),
                ),
                (
                    (2, 5),
                    Formula::ordinary("SUMPRODUCT(A1:A8,1/C1:C8,1/B1:B8)".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        assert_eq!(
            calculation.cell((0, (1, 5)), 0).unwrap(),
            Value::Error(CalculationError::Value)
        );
        assert_eq!(
            calculation.cell((0, (2, 5)), 0).unwrap(),
            Value::Error(CalculationError::Ref)
        );

        let mut full = values;
        full.insert((1, 3), Data::Int(2));
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: full,
            formulas: BTreeMap::from([(
                (1, 5),
                Formula::ordinary("SUMPRODUCT(A1:A8,1/B1:B8,1/C1:C8)".into()),
            )]),
            excluded: Vec::new(),
        }]);
        assert_eq!(
            calculation.cell((0, (1, 5)), 0).unwrap(),
            Value::Number(0.25)
        );
    }

    #[test]
    fn sumproduct_keeps_stored_errors_across_disjoint_computed_ranges() {
        let mut values = BTreeMap::from([
            ((4, 3), Data::Error(calamine::CellErrorType::NA)),
            ((1, 5), Data::Int(2)),
            ((4, 5), Data::Error(calamine::CellErrorType::Ref)),
            ((8, 5), Data::Int(2)),
            ((1, 7), Data::Int(2)),
            ((8, 7), Data::Int(2)),
        ]);
        values.extend((1..=7).map(|row| ((row, 1), Data::Int(4))));
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: BTreeMap::from([
                (
                    (1, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,B1:B8,1/D1:D8,C1:C8)".into()),
                ),
                (
                    (2, 9),
                    Formula::ordinary(
                        "COUNT(D1:D8)+SUMPRODUCT(1/A1:A8,B1:B8,1/D1:D8,C1:C8)".into(),
                    ),
                ),
                (
                    (3, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,1/E1:E8,C1:C8,B1:B8)".into()),
                ),
                (
                    (4, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,1/G1:G8,B1:B8)".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        for (row, expected) in [
            (1, Value::Error(CalculationError::NA)),
            (2, Value::Error(CalculationError::Div0)),
            (3, Value::Error(CalculationError::Ref)),
            (4, Value::Number(0.0)),
        ] {
            assert_eq!(calculation.cell((0, (row, 9)), 0).unwrap(), expected);
        }
    }

    #[test]
    fn sumproduct_checks_prior_reads_after_disjoint_references() {
        use calamine::CellErrorType;

        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((4, 2), Data::Int(3)),
                ((4, 5), Data::Error(CellErrorType::Num)),
            ]),
            formulas: [
                "SUMPRODUCT(A1:A4,B1:B4,1/C1:C4)",
                "0*SUM(D1:D4)+SUMPRODUCT(A1:A4,B1:B4,1/D1:D4)",
                "SUMPRODUCT(A1:A4,B1:B4,1/F1:F4,E1:E4)",
                "SUMPRODUCT(A1:A4,B1:B4,1/G1:G4)+0*SUM(G1:G4)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 9), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        for (row, expected) in [
            (1, Value::Number(0.0)),
            (2, Value::Error(CalculationError::Div0)),
            (3, Value::Error(CalculationError::Num)),
            (4, Value::Number(0.0)),
        ] {
            assert_eq!(calc.cell((0, (row, 9)), 0).unwrap(), expected);
        }
        calc.edit(&NumericEdit {
            sheet: "Data".into(),
            cell: "B1".into(),
            number: 3.0,
        })
        .unwrap();
        assert_eq!(
            calc.cell((0, (1, 9)), 0).unwrap(),
            Value::Error(CalculationError::Div0)
        );
    }

    #[test]
    fn sumproduct_preserves_error_projection_after_rectangular_read() {
        use calamine::CellErrorType as Error;

        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 2), Data::Error(Error::Div0)),
                ((2, 1), Data::Error(Error::Div0)),
                ((2, 2), Data::Error(Error::Num)),
                ((4, 2), Data::Error(Error::Null)),
                ((2, 5), Data::Error(Error::Value)),
                ((4, 4), Data::Int(0)),
                ((4, 5), Data::Error(Error::Ref)),
                ((1, 7), Data::Error(Error::Ref)),
                ((4, 8), Data::Error(Error::Num)),
                ((1, 26), Data::Int(0)),
            ]),
            formulas: [
                "IF(Z1,IFERROR(SUM(A1:B4),0),0)",
                "SUMPRODUCT(A1:B4+0,D1:E4+0,G1:H4+0)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 10), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        for (toggle, expected) in [
            (0.0, CalculationError::Div0),
            (1.0, CalculationError::Num),
            (0.0, CalculationError::Div0),
        ] {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: "Z1".into(),
                number: toggle,
            })
            .unwrap();
            calc.cell((0, (1, 10)), 0).unwrap();
            assert_eq!(calc.cell((0, (2, 10)), 0).unwrap(), Value::Error(expected));
        }
    }

    #[test]
    fn sumproduct_keeps_earlier_stored_error_when_numeric_range_reaches_past_gap() {
        use calamine::CellErrorType;

        let mut values = BTreeMap::from([
            ((3, 3), Data::Error(CellErrorType::Ref)),
            ((5, 3), Data::Int(1)),
            ((5, 4), Data::Int(1)),
            ((6, 4), Data::Error(CellErrorType::NA)),
        ]);
        for row in 1..=6 {
            values.insert((row, 2), Data::Int(1));
            if row < 6 {
                values.insert((row, 1), Data::Int(2));
                values.insert((row, 6), Data::Int(1));
            }
        }
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(1/A1:A6,1/B1:B6,C1:C6+0)",
                "SUMPRODUCT(1/A1:A6,D1:D6,B1:B6)",
                "SUMPRODUCT(1/A1:A6,1/F1:F6,C1:C6)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 5), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        assert_eq!(
            calc.cell((0, (1, 5)), 0).unwrap(),
            Value::Error(CalculationError::Ref)
        );
        assert_eq!(
            calc.cell((0, (2, 5)), 0).unwrap(),
            Value::Error(CalculationError::Div0)
        );
        assert_eq!(
            calc.cell((0, (3, 5)), 0).unwrap(),
            Value::Error(CalculationError::Ref)
        );
        calc.edit(&NumericEdit {
            sheet: "Data".into(),
            cell: "A6".into(),
            number: 0.0,
        })
        .unwrap();
        assert_eq!(
            calc.cell((0, (1, 5)), 0).unwrap(),
            Value::Error(CalculationError::Div0)
        );
    }

    #[test]
    fn sumproduct_reads_stored_errors_after_zero_division_at_a_shared_point() {
        use calamine::CellErrorType;

        let mut values = BTreeMap::from([
            ((3, 2), Data::Int(2)),
            ((3, 3), Data::Int(3)),
            ((1, 6), Data::Error(CellErrorType::Ref)),
            ((3, 6), Data::Int(2)),
            ((1, 26), Data::Int(0)),
        ]);
        for row in 2..=5 {
            values.insert((row, 1), Data::Int(2));
            values.insert((row, 4), Data::Int(2));
        }
        values.insert((5, 4), Data::Error(CellErrorType::Num));
        for row in 1..=5 {
            values.insert((row, 5), Data::Int(0));
        }
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(Z1/A1:A5,B1:B5,C1:C5)",
                "SUMPRODUCT(0/D1:D5,B1:B5,C1:C5)",
                "SUMPRODUCT(E1:E5/A1:A5,B1:B5,C1:C5)",
                "SUMPRODUCT(0/A1:A5,F1:F5,C1:C5+0)",
                "SUMPRODUCT(0/A1:A5,B1:B5,C1:C5+1)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 7), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        for (row, expected) in [
            (1, Value::Number(0.0)),
            (2, Value::Error(CalculationError::Num)),
            (3, Value::Error(CalculationError::Div0)),
            (4, Value::Error(CalculationError::Ref)),
            (5, Value::Number(0.0)),
        ] {
            assert_eq!(calc.cell((0, (row, 7)), 0).unwrap(), expected);
        }
        calc.edit(&NumericEdit {
            sheet: "Data".into(),
            cell: "Z1".into(),
            number: 1.0,
        })
        .unwrap();
        assert_eq!(calc.cell((0, (1, 7)), 0).unwrap(), Value::Number(3.0));
    }

    #[test]
    fn sumproduct_retains_a_stored_error_past_a_computed_gap_with_zero_ranges() {
        use calamine::CellErrorType;

        let mut values = BTreeMap::from([
            ((1, 1), Data::Int(1)),
            ((3, 1), Data::Error(CellErrorType::Null)),
            ((6, 1), Data::Error(CellErrorType::NA)),
            ((8, 1), Data::String("abc".into())),
        ]);
        for row in 1..=8 {
            values.insert((row, 2), Data::Int(0));
            values.insert((row, 3), Data::Int(if row == 1 { 2 } else { 0 }));
            values.insert((row, 4), Data::Int(3));
            values.insert((row, 5), Data::Int(if row == 2 { 0 } else { 2 }));
            values.insert((row, 6), Data::Int(if row == 8 { 1 } else { 0 }));
        }
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: BTreeMap::from([
                (
                    (1, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,1/B1:B8,1/C1:C8)".into()),
                ),
                (
                    (2, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,1/B1:B8,1/D1:D8,1/C1:C8)".into()),
                ),
                (
                    (3, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,D1:D8,1/E1:E8)".into()),
                ),
                (
                    (4, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,1/E1:E8,1/B1:B8)".into()),
                ),
                (
                    (5, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,1/E1:E8,1/F1:F8)".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        for (row, expected) in [
            (1, CalculationError::Null),
            (2, CalculationError::Null),
            (3, CalculationError::Div0),
            (4, CalculationError::Null),
            (5, CalculationError::Null),
        ] {
            assert_eq!(
                calculation.cell((0, (row, 9)), 0).unwrap(),
                Value::Error(expected)
            );
        }
    }

    #[test]
    fn sumproduct_retains_the_first_reference_error_before_a_generated_tail_error() {
        use calamine::CellErrorType;

        let values = BTreeMap::from([
            ((2, 1), Data::Error(CellErrorType::Value)),
            ((8, 1), Data::Error(CellErrorType::Null)),
            ((1, 2), Data::Int(4)),
            ((8, 2), Data::Error(CellErrorType::NA)),
            ((3, 3), Data::Int(1)),
            ((8, 3), Data::Int(3)),
            ((2, 4), Data::Int(2)),
            ((8, 4), Data::Int(4)),
            ((5, 5), Data::Error(CellErrorType::Value)),
            ((8, 5), Data::Error(CellErrorType::Null)),
            ((1, 6), Data::Int(0)),
            ((8, 6), Data::Int(0)),
            ((1, 7), Data::Int(4)),
            ((8, 7), Data::Int(4)),
        ]);
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: BTreeMap::from([
                (
                    (1, 9),
                    Formula::ordinary("SUMPRODUCT(A1:A8,B1:B8,1/C1:C8)".into()),
                ),
                (
                    (2, 9),
                    Formula::ordinary("SUMPRODUCT(A1:A8,B1:B8,D1:D8,(-1)^(C1:C8/2+0.5))".into()),
                ),
                (
                    (3, 9),
                    Formula::ordinary("SUMPRODUCT(E1:E8,F1:F8,1/G1:G8)".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        for (row, expected) in [
            (1, CalculationError::Value),
            (2, CalculationError::Value),
            (3, CalculationError::Null),
        ] {
            assert_eq!(
                calculation.cell((0, (row, 9)), 0).unwrap(),
                Value::Error(expected)
            );
        }
    }

    #[test]
    fn sumproduct_uses_stored_errors_and_common_generated_coordinates() {
        let mut values = BTreeMap::new();
        for row in 1..=8 {
            for col in [1, 2, 3, 4, 5, 7] {
                if !matches!((row, col), (4, 1) | (2, 2) | (4, 4) | (1, 5)) {
                    values.insert((row, col), Data::Int(2));
                }
            }
        }
        values.insert((8, 1), Data::Error(calamine::CellErrorType::NA));
        values.insert((8, 2), Data::Error(calamine::CellErrorType::Ref));
        values.insert((8, 4), Data::Error(calamine::CellErrorType::Ref));
        values.insert((4, 6), Data::Error(calamine::CellErrorType::Ref));
        values.insert((1, 7), Data::Error(calamine::CellErrorType::Num));
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: BTreeMap::from([
                (
                    (1, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,1/B1:B8,C1:C8)".into()),
                ),
                (
                    (2, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,C1:C8,1/D1:D8)".into()),
                ),
                (
                    (3, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,C1:C8,F1:F8,1/E1:E8)".into()),
                ),
                (
                    (4, 9),
                    Formula::ordinary("SUMPRODUCT(1/A1:A8,C1:C8,G1:G8)".into()),
                ),
            ]),
            excluded: Vec::new(),
        }]);
        for (row, expected) in [
            (1, CalculationError::NA),
            (2, CalculationError::Div0),
            (3, CalculationError::NA),
            (4, CalculationError::NA),
        ] {
            assert_eq!(
                calculation.cell((0, (row, 9)), 0).unwrap(),
                Value::Error(expected)
            );
        }
    }

    #[test]
    fn sumproduct_reads_a_stored_error_across_a_row_boundary() {
        let values = BTreeMap::from([
            ((2, 4), Data::Error(calamine::CellErrorType::Ref)),
            ((3, 1), Data::Error(calamine::CellErrorType::NA)),
            ((4, 5), Data::Int(5)),
            ((6, 1), Data::Int(3)),
            ((8, 1), Data::Int(5)),
            ((9, 5), Data::Error(calamine::CellErrorType::Value)),
            ((13, 1), Data::Int(2)),
        ]);
        for (read, expected) in [
            ("0", CalculationError::NA),
            ("COUNT(A1:E4)", CalculationError::Ref),
            ("COUNT(A3:E4)", CalculationError::Ref),
            ("COUNT(A1:F4)", CalculationError::NA),
        ] {
            let mut calculation = Calculation::from_sheets(vec![Sheet {
                name: "Data".into(),
                values: values.clone(),
                formulas: BTreeMap::from([
                    ((1, 7), Formula::ordinary(read.into())),
                    (
                        (2, 7),
                        Formula::ordinary("SUMPRODUCT(15/A1:E4,15/A6:E9,A11:E14)".into()),
                    ),
                ]),
                excluded: Vec::new(),
            }]);
            calculation.cell((0, (1, 7)), 0).unwrap();
            assert_eq!(
                calculation.cell((0, (2, 7)), 0).unwrap(),
                Value::Error(expected),
                "prior formula {read}",
            );
        }
    }

    #[test]
    fn sumproduct_prefers_a_stored_head_error_before_an_unsourced_array() {
        let values = BTreeMap::from([
            ((4, 1), Data::Error(calamine::CellErrorType::Ref)),
            ((6, 1), Data::Error(calamine::CellErrorType::NA)),
            ((11, 1), Data::Int(5)),
            ((6, 2), Data::Int(2)),
        ]);
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: BTreeMap::from([(
                (1, 4),
                Formula::ordinary("SUMPRODUCT(A1:A11,B1:B11,1/C1:C11)".into()),
            )]),
            excluded: Vec::new(),
        }]);
        assert_eq!(
            calculation.cell((0, (1, 4)), 0).unwrap(),
            Value::Error(CalculationError::Ref),
        );
    }

    #[test]
    fn sumproduct_handles_blanks_before_a_clipped_computed_range() {
        let values = BTreeMap::from([
            ((1, 1), Data::Int(3)),
            ((7, 1), Data::Int(3)),
            ((12, 1), Data::Int(5)),
            ((1, 2), Data::Int(3)),
            ((12, 2), Data::Int(3)),
            ((8, 3), Data::Int(3)),
            ((12, 3), Data::Int(5)),
            ((7, 4), Data::Int(2)),
        ]);
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: BTreeMap::from([(
                (1, 5),
                Formula::ordinary(
                    "SUMPRODUCT(A1:A12,1/B1:B12,((-1)^(C1:C12/2+0.5)),D1:D12)".into(),
                ),
            )]),
            excluded: Vec::new(),
        }]);
        assert_eq!(
            calculation.cell((0, (1, 5)), 0).unwrap(),
            Value::Error(CalculationError::Value),
        );
    }

    #[test]
    fn sumproduct_preserves_error_after_a_computed_singleton_and_empty_tail() {
        for error_row in [1, 6] {
            let mut values: BTreeMap<_, _> = (1..=6).map(|row| ((row, 1), Data::Int(2))).collect();
            values.insert((1, 2), Data::Int(2));
            values.insert((error_row, 4), Data::Error(calamine::CellErrorType::Ref));
            let mut calculation = Calculation::from_sheets(vec![Sheet {
                name: "Data".into(),
                values,
                formulas: BTreeMap::from([(
                    (1, 5),
                    Formula::ordinary("SUMPRODUCT(A1:A6,1/B1:B6,1/C1:C6,D1:D6)".into()),
                )]),
                excluded: Vec::new(),
            }]);
            assert_eq!(
                calculation.cell((0, (1, 5)), 0).unwrap(),
                Value::Error(CalculationError::Ref),
                "stored error at row {error_row}"
            );
        }
    }

    #[test]
    fn sumproduct_orders_errors_after_the_last_numeric_source() {
        let mut values = BTreeMap::from([
            ((1, 2), Data::Int(3)),
            ((7, 2), Data::Int(5)),
            ((1, 3), Data::Int(3)),
            ((5, 3), Data::Error(calamine::CellErrorType::Ref)),
            ((1, 5), Data::Int(3)),
            ((2, 5), Data::Int(5)),
            ((4, 5), Data::Error(calamine::CellErrorType::Ref)),
            ((7, 5), Data::Int(5)),
            ((1, 7), Data::Int(3)),
            ((4, 7), Data::Error(calamine::CellErrorType::Ref)),
            ((7, 7), Data::Int(5)),
            ((1, 12), Data::Int(3)),
            ((5, 12), Data::Int(5)),
            ((10, 1), Data::Int(3)),
            ((10, 6), Data::Int(5)),
        ]);
        for row in 1..7 {
            values.insert((row, 1), Data::Int(3));
        }
        for position in 1..=7 {
            values.insert((position, 11), Data::Int(3));
            values.insert((9, position), Data::Int(3));
        }
        for row in [1, 3, 4, 5, 6, 7] {
            values.insert((row, 6), Data::Int(3));
        }
        let cases = [
            ("SUMPRODUCT(1/A1:A7,E1:E7+1)", CalculationError::Ref),
            ("SUMPRODUCT(1/A1:A7,B1:B7)", CalculationError::Div0),
            ("SUMPRODUCT(1/A1:A7,1/C1:C7,1/B1:B7)", CalculationError::Ref),
            (
                "SUMPRODUCT(1/A1:A7,1/B1:B7,(-1)^(D1:D7/2+0.5))",
                CalculationError::Num,
            ),
            (
                "SUMPRODUCT(1/A1:A7,E1:E7+1,(-1)^(F1:F7/2+0.5))",
                CalculationError::Ref,
            ),
            (
                "SUMPRODUCT(1/A1:A7,G1:G7+1,(-1)^(F1:F7/2+0.5))",
                CalculationError::Num,
            ),
            ("SUMPRODUCT(1/A1:A7,1/C1:C7,H1:H7)", CalculationError::Ref),
            (
                "SUMPRODUCT(1/K1:K7,1/B1:B7,(-1)^(D1:D7/2+0.5))",
                CalculationError::Num,
            ),
            (
                "SUMPRODUCT(1/A9:G9,1/A10:G10,(-1)^(A11:G11/2+0.5))",
                CalculationError::Num,
            ),
            (
                "SUMPRODUCT(1/K1:K7,1/L1:L7,(-1)^(D1:D7/2+0.5),1/E1:E7)",
                CalculationError::Ref,
            ),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(index, (expr, _))| {
                    ((index as u32 + 1, 14), Formula::ordinary((*expr).into()))
                })
                .collect(),
            excluded: Vec::new(),
        }]);
        for (index, (_, error)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (index as u32 + 1, 14)), 0).unwrap(),
                Value::Error(error)
            );
        }
    }

    #[test]
    fn sumproduct_selects_the_error_from_a_single_stored_cell() {
        let mut values = BTreeMap::from([
            ((4, 1), Data::Error(calamine::CellErrorType::Num)),
            ((4, 3), Data::String("left operand".into())),
            ((1, 4), Data::Error(calamine::CellErrorType::Ref)),
        ]);
        for row in 1..=8 {
            values.insert((row, 2), Data::Int(2));
        }
        let cases = [
            ("SUMPRODUCT(1/A1:A8)", CalculationError::Div0),
            ("SUMPRODUCT(1/A1:A8,2)", CalculationError::Num),
            ("SUMPRODUCT(1/A1:A8,B1:B8)", CalculationError::Div0),
            ("SUMPRODUCT(1/A1:A8,B1:B8,1)", CalculationError::Num),
            ("SUMPRODUCT(1/A1:A8,B1:B7)", CalculationError::Num),
            ("SUMPRODUCT(D1:D8,1/C1:C8,B1:B8)", CalculationError::Ref),
            ("SUMPRODUCT(1/C1:C8,B1:B8,B1:B8)", CalculationError::Value),
            ("SUMPRODUCT(1/E1:E8,1/A1:A8,B1:B8)", CalculationError::Div0),
            (
                "SUMPRODUCT((-1)^(E1:E8+0.5),1/C1:C8,B1:B8)",
                CalculationError::Num,
            ),
        ];
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: cases
                .iter()
                .enumerate()
                .map(|(row, (expr, _))| ((row as u32 + 1, 14), Formula::ordinary((*expr).into())))
                .collect(),
            excluded: Vec::new(),
        }]);
        for (row, (_, error)) in cases.into_iter().enumerate() {
            assert_eq!(
                calculation.cell((0, (row as u32 + 1, 14)), 0).unwrap(),
                Value::Error(error)
            );
        }
    }

    #[test]
    fn sumproduct_only_retains_an_empty_tail_error_after_a_matching_read() {
        let mut calculation = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((2, 1), Data::Int(1)),
                ((4, 1), Data::Int(3)),
                ((1, 2), Data::Int(2)),
                ((3, 4), Data::Error(calamine::CellErrorType::Ref)),
                ((1, 10), Data::Int(2)),
                ((6, 10), Data::Int(4)),
            ]),
            formulas: [
                "SUMPRODUCT(A1:A6,1/B1:B6,1/C1:C6,D1:D6)",
                "0*COUNT(E1:E6)+SUMPRODUCT(A1:A6,1/B1:B6,1/E1:E6,D1:D6)",
                "SUMPRODUCT(F1:F6,1/B1:B6,1/G1:G6,D1:D6)+0*COUNT(G1:G6)",
                "0*COUNT(H1:H6)+SUMPRODUCT(F1:F6,1/B1:B6,1/H1:H6,D1:D6)",
                "0*COUNT(I1:I6)+SUMPRODUCT(A1:A6,1/B1:B6,D1:D6,1/I1:I6)",
                "SUMPRODUCT(J1:J6,1/B1:B6,1/K1:K6,J1:J6)",
                "0*COUNT(L1:L6)+SUMPRODUCT(J1:J6,1/B1:B6,1/L1:L6,J1:J6)",
                "0*COUNT(M1:M6)+SUMPRODUCT(J1:J6,1/B1:B6,M1:M6+\"x\",D1:D6)",
                "0*COUNT(O1:O6)+SUMPRODUCT(J1:J6,1/B1:B6,(-1)^(O1:O6+0.5),D1:D6)",
            ]
            .into_iter()
            .enumerate()
            .map(|(row, expression)| ((row as u32 + 1, 14), Formula::ordinary(expression.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        for (index, error) in [
            CalculationError::Ref,
            CalculationError::Div0,
            CalculationError::Ref,
            CalculationError::Div0,
            CalculationError::Ref,
            CalculationError::Value,
            CalculationError::Div0,
            CalculationError::Value,
            CalculationError::Num,
        ]
        .into_iter()
        .enumerate()
        {
            assert_eq!(
                calculation.cell((0, (index as u32 + 1, 14)), 0).unwrap(),
                Value::Error(error)
            );
        }
    }

    #[test]
    fn sumproduct_selects_errors_after_a_later_multi_source_numeric_range() {
        let mut values = BTreeMap::from([
            ((2, 2), Data::Int(2)),
            ((3, 2), Data::Int(3)),
            ((1, 3), Data::Int(2)),
            ((6, 3), Data::Int(6)),
            ((1, 9), Data::Int(1)),
            ((2, 9), Data::Int(1)),
            ((5, 10), Data::Int(1)),
            ((6, 10), Data::Int(1)),
        ]);
        for row in 1..=6 {
            values.insert((row, 1), Data::Int(1));
            values.insert(
                (row, 4),
                if row == 3 {
                    Data::Error(calamine::CellErrorType::Ref)
                } else {
                    Data::Int(1)
                },
            );
            values.insert(
                (row, 5),
                if row == 1 {
                    Data::Error(calamine::CellErrorType::Num)
                } else {
                    Data::Int(1)
                },
            );
        }
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(A1:A6,1/B1:B6,A1:A6)",
                "SUMPRODUCT(A1:A6,1/B1:B6,D1:D6,E1:E6)",
                "SUMPRODUCT(A1:A6,1/C1:C6,D1:D6,E1:E6)",
                "SUMPRODUCT(A1:A6,1/C1:C6,E1:E6,D1:D6)",
                "SUMPRODUCT(A1:A6,1/C1:C6,D1:D6,A1:A6)",
                "SUMPRODUCT(I1:I6,1/B1:B6,I1:I6)",
                "SUMPRODUCT(I1:I6,J1:J6,1/B1:B6)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 8), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let cells = (1..=7).map(|row| format!("H{row}")).collect::<Vec<_>>();
        let actual = calc
            .preview("Data", &cells)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            actual,
            [
                Value::Error(CalculationError::Value),
                Value::Error(CalculationError::Ref),
                Value::Error(CalculationError::Ref),
                Value::Error(CalculationError::Num),
                Value::Error(CalculationError::Div0),
                Value::Error(CalculationError::Value),
                Value::Number(0.0),
            ]
        );
    }

    #[test]
    fn sumproduct_whole_columns_use_visible_cells_of_nonascending_rows() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
                <row r="1"><c r="A1"/><c r="E1"/><c r="B1"/><c r="C1"/><c r="D1"/></row>
                <row r="2"><c r="E2"/><c r="B2"/><c r="D2"/></row>
                <row r="3"><c r="H3"><f>SUMPRODUCT(A:A,1/B:B,C:C)</f></c></row>
                <row r="4"><c r="H4"><f>SUMPRODUCT(C:C,1/B:B,D:D)</f></c></row>
                <row r="5"><c r="H5"><f>SUMPRODUCT(C:C,1/B:B,E:E)</f></c></row>
                <row r="6"><c r="H6"><f>SUMPRODUCT(B:B)</f></c></row>
                <row r="7"><c r="H7"><f>SUMPRODUCT(F1:F6,1/G1:G6,I1:I6)</f></c></row>
                </sheetData></worksheet>"#,
        );
        let mut order = CellOrder::default();
        let sheet = read_formulas_with_groups(
            "Data",
            &xml,
            BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((1, 2), Data::Int(3)),
                ((1, 3), Data::Int(4)),
                ((1, 4), Data::Int(5)),
                ((1, 5), Data::Error(calamine::CellErrorType::Ref)),
                ((2, 2), Data::Int(6)),
                ((2, 4), Data::Int(7)),
                ((2, 5), Data::Int(8)),
            ]),
            &mut dynamic::Arrays::default(),
            0,
            &BTreeSet::new(),
            Some((&mut order, &mut data_table::Tables::default())),
        )
        .unwrap();
        let mut calc = Calculation::from_sheets(vec![sheet]);
        calc.cell_order = order;
        let cells = (3..=7).map(|row| format!("H{row}")).collect::<Vec<_>>();
        let actual = calc
            .preview("Data", &cells)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            actual,
            [
                Value::Error(CalculationError::Div0),
                Value::Number(0.0),
                Value::Error(CalculationError::Ref),
                Value::Number(0.0),
                Value::Number(0.0),
            ]
        );
    }

    #[test]
    fn sumproduct_orders_later_numeric_factor_bounds_and_stored_errors() {
        let mut values = BTreeMap::from([
            ((2, 1), Data::Int(2)),
            ((3, 1), Data::Int(3)),
            ((1, 2), Data::Int(1)),
            ((5, 2), Data::Int(1)),
            ((1, 4), Data::Error(calamine::CellErrorType::Ref)),
            ((8, 2), Data::Int(2)),
            ((8, 3), Data::Int(3)),
            ((9, 2), Data::Int(1)),
            ((9, 4), Data::Int(1)),
        ]);
        for row in 1..=6 {
            values.insert((row, 6), Data::Int(1));
        }
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(1/A1:A6,1/B1:B6,1/C1:C6)",
                "SUMPRODUCT(1/A1:A6,1/D1:D6,1/C1:C6)",
                "SUMPRODUCT(1/A1:A6,1/F1:F6,1/F1:F6)",
                "SUMPRODUCT(1/A8:F8,1/A9:F9,1/A10:F10)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 8), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let values = calc
            .preview(
                "Data",
                &["H1".into(), "H2".into(), "H3".into(), "H4".into()],
            )
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                CalculationError::Value,
                CalculationError::Ref,
                CalculationError::Div0,
                CalculationError::Div0
            ]
            .map(Value::Error)
        );
    }

    #[test]
    fn sumproduct_resolves_outer_bounds_around_a_later_numeric_range() {
        let mut values = BTreeMap::new();
        for row in 1..=8 {
            values.insert((row, 1), Data::Int(row.into()));
            if row != 2 {
                values.insert((row, 2), Data::Int(row.into()));
            }
            if row <= 3 {
                values.insert((row, 3), Data::Int(row.into()));
            }
            values.insert((row, 4), Data::Int(row.into()));
            values.insert((row, 6), Data::Int(row.into()));
        }
        values.insert((1, 4), Data::Error(calamine::CellErrorType::Ref));
        values.insert((7, 6), Data::Error(calamine::CellErrorType::Num));
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(A1:A8,C1:C8,1/B1:B8,1/C1:C8,A1:A8)",
                "SUMPRODUCT(A1:A8,C1:C8,1/B1:B8,D1:D8,A1:A8)",
                "SUMPRODUCT(A1:A7,1/B1:B7,E1:E7,1/F1:F7,A1:A7)",
                "SUMPRODUCT(A1:A7,1/B1:B7,1/E1:E7,1/F1:F7,A1:A7)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 8), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let values = calc
            .preview(
                "Data",
                &["H1".into(), "H2".into(), "H3".into(), "H4".into()],
            )
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                CalculationError::Value,
                CalculationError::Ref,
                CalculationError::Num,
                CalculationError::Div0,
            ]
            .map(Value::Error)
        );
    }

    #[test]
    fn sumproduct_selects_tail_errors_when_prefix_ranges_do_not_overlap() {
        let values = BTreeMap::from([
            ((1, 1), Data::Int(2)),
            ((2, 1), Data::Int(3)),
            ((7, 2), Data::Int(4)),
            ((8, 2), Data::Int(5)),
            ((2, 3), Data::Int(2)),
            ((8, 3), Data::Int(8)),
            ((8, 4), Data::Error(calamine::CellErrorType::Ref)),
            ((11, 1), Data::Int(2)),
            ((11, 2), Data::Int(3)),
            ((12, 7), Data::Int(4)),
            ((12, 8), Data::Int(5)),
            ((13, 2), Data::Int(2)),
            ((13, 8), Data::Int(8)),
            ((14, 8), Data::Error(calamine::CellErrorType::Ref)),
        ]);
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(A1:A8,B1:B8,1/C1:C8)",
                "SUMPRODUCT(A1:A8,B1:B8,1/C1:C8,1/E1:E8,D1:D8)",
                "SUMPRODUCT(A11:H11,A12:H12,1/A13:H13)",
                "SUMPRODUCT(A11:H11,A12:H12,1/A13:H13,1/A15:H15,A14:H14)",
                "SUMPRODUCT(A11:H11,A12:H12,1/A13:H13,A14:H14,1/A15:H15)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 9), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let values = calc
            .preview(
                "Data",
                &[
                    "I1".into(),
                    "I2".into(),
                    "I3".into(),
                    "I4".into(),
                    "I5".into(),
                ],
            )
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                Value::Number(0.0),
                Value::Error(CalculationError::Ref),
                Value::Number(0.0),
                Value::Error(CalculationError::Div0),
                Value::Error(CalculationError::Ref),
            ]
        );
    }

    #[test]
    fn sumproduct_checks_source_bounds_when_generated_errors_fill_all_factors() {
        let mut values = BTreeMap::from([
            ((3, 1), Data::Int(2)),
            ((4, 1), Data::Error(calamine::CellErrorType::NA)),
            ((5, 1), Data::Int(3)),
            ((4, 4), Data::Error(calamine::CellErrorType::Num)),
        ]);
        for row in 1..=6 {
            values.insert((row, 2), Data::Int(1));
            if row != 6 {
                values.insert((row, 3), Data::Int(1));
            }
            if row != 3 {
                values.insert((row, 5), Data::Int(1));
            }
        }
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values,
            formulas: [
                "SUMPRODUCT(1/A1:A6,1/B1:B6,1/C1:C6)",
                "SUMPRODUCT(1/A1:A6,1/B1:B6,1/E1:E6)",
                "SUMPRODUCT(1/D1:D6,1/B1:B6,1/B1:B6)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 8), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let values = calc
            .preview("Data", &["H1".into(), "H2".into(), "H3".into()])
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                CalculationError::NA,
                CalculationError::Div0,
                CalculationError::Num
            ]
            .map(Value::Error)
        );
    }

    #[test]
    fn sumproduct_disjoint_ranges_distinguish_generated_errors_from_stored_zeroes() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((2, 1), Data::Error(calamine::CellErrorType::NA)),
                ((1, 4), Data::Int(0)),
                ((2, 4), Data::Error(calamine::CellErrorType::NA)),
                ((2, 5), Data::Int(3)),
                ((2, 6), Data::Error(calamine::CellErrorType::Ref)),
            ]),
            formulas: [
                "SUMPRODUCT(1/A1:A4,B1:B4,C1:C4)",
                "SUMPRODUCT(1/D1:D4,B1:B4,C1:C4)",
                "SUMPRODUCT(1/E1:E4,B1:B4,C1:C4)",
                "SUMPRODUCT(1/E1:E4,B1:B4,F1:F4)",
                "SUMPRODUCT(1/E1:E4,B1:B4)",
            ]
            .into_iter()
            .enumerate()
            .map(|(index, formula)| ((index as u32 + 1, 8), Formula::ordinary(formula.into())))
            .collect(),
            excluded: Vec::new(),
        }]);
        let coordinates = (1..=5).map(|row| format!("H{row}")).collect::<Vec<_>>();
        let values = calc
            .preview("Data", &coordinates)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect::<Vec<_>>();
        assert_eq!(
            values,
            [
                Value::Error(CalculationError::NA),
                Value::Error(CalculationError::Div0),
                Value::Number(0.0),
                Value::Error(CalculationError::Ref),
                Value::Error(CalculationError::Div0),
            ]
        );
    }

    #[test]
    fn sumproduct_checks_stored_column_order_for_shared_physical_rows() {
        let read = |row: &str| {
            let xml = format!(
                r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
                    <row r="1">{row}</row>
                    <row r="2"><c r="A2"><f>SUMPRODUCT(A1:F1+1,G1:L1+1,M1:R1+1)</f></c></row>
                    </sheetData></worksheet>"#
            );
            let mut order = CellOrder::default();
            let sheet = read_formulas_with_groups(
                "Data",
                &xml,
                BTreeMap::from([
                    ((1, 3), Data::Error(calamine::CellErrorType::Ref)),
                    ((1, 8), Data::Error(calamine::CellErrorType::NA)),
                    ((1, 10), Data::Error(calamine::CellErrorType::Num)),
                    ((1, 13), Data::Error(calamine::CellErrorType::Div0)),
                ]),
                &mut dynamic::Arrays::default(),
                0,
                &BTreeSet::new(),
                Some((&mut order, &mut data_table::Tables::default())),
            )
            .unwrap();
            let mut calc = Calculation::from_sheets(vec![sheet]);
            calc.cell_order = order;
            let values = calc.preview("Data", &["A2".into()]).unwrap();
            (
                calc.cell_order.skipped_cells,
                values.into_iter().next().unwrap().calculated,
            )
        };
        let ordered = read(r#"<c r="C1"/><c r="H1"/><c r="J1"/><c r="M1"/>"#);
        assert_eq!(
            ordered,
            (BTreeSet::new(), Value::Error(CalculationError::Num))
        );
        let reversed = read(r#"<c r="M1"/><c r="C1"/><c r="H1"/><c r="J1"/>"#);
        assert_eq!(
            reversed,
            (
                BTreeSet::from([(0, (1, 3)), (0, (1, 8)), (0, (1, 10))]),
                Value::Error(CalculationError::Div0),
            )
        );
    }

    #[test]
    fn invisible_dynamic_anchor_leaves_original_member_values_as_stored_cells() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
                <row r="1"><c r="A1"><f>SUM(C5:D6)</f></c></row>
                <row r="2"><c r="A2"><f>SUM(_xlfn.ANCHORARRAY(C5))</f></c></row>
                <row r="5"><c r="AA5"/><c r="C5" cm="1"><f t="array" ref="C5:D6">_xlfn.SEQUENCE(2,2,10,2)</f></c><c r="D5"/></row>
                <row r="6"><c r="C6"><f ca="1"/></c><c r="D6"/></row>
                </sheetData></worksheet>"#
        );
        let mut order = CellOrder::default();
        let mut dynamic = dynamic::Arrays::default();
        let sheet = read_formulas_with_groups(
            "Data",
            &xml,
            BTreeMap::from([
                ((5, 3), Data::Int(10)),
                ((5, 4), Data::Int(12)),
                ((5, 27), Data::Int(99)),
                ((6, 3), Data::Int(14)),
                ((6, 4), Data::Int(16)),
            ]),
            &mut dynamic,
            0,
            &BTreeSet::from([1]),
            Some((&mut order, &mut data_table::Tables::default())),
        )
        .unwrap();
        assert!(dynamic.anchors.is_empty());
        assert_eq!(dynamic.inactive_markers, BTreeSet::from([(0, (6, 3))]));
        let mut calc = Calculation::from_sheets(vec![sheet]);
        calc.cell_order = order;
        calc.dynamic = dynamic;
        let cells = ["A1", "A2", "C5", "C6"].map(str::to_owned);
        let result = calc.preview("Data", &cells).unwrap();
        assert_eq!(result[0].calculated, Value::Number(30.0));
        assert_eq!(result[1].calculated, Value::Error(CalculationError::Ref));
        assert_eq!(result[2].cached, Value::Number(10.0));
        assert_eq!(result[2].calculated, Value::Blank);
        assert_eq!(result[3].calculated, Value::Number(14.0));
    }

    #[test]
    fn calculation_uses_physical_row_visibility_without_replacing_caches() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
                <row r="1"><c r="A1"/><c r="AA1"/><c r="B1"/><c r="C1"><f>A1+1</f><v>3</v></c></row>
                <row r="2"><c r="C2"/><c r="D2"><f>B1</f></c><c r="E2"><f>COUNT(B1:C2)</f></c>
                <c r="F2"><f>SUM(B:C)</f></c></row>
                </sheetData></worksheet>"#
        );
        let mut order = CellOrder::default();
        let sheet = read_formulas_with_groups(
            "Data",
            &xml,
            BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((1, 2), Data::Int(3)),
                ((1, 3), Data::Int(3)),
                ((1, 27), Data::Int(9)),
                ((2, 3), Data::Int(8)),
            ]),
            &mut dynamic::Arrays::default(),
            0,
            &BTreeSet::new(),
            Some((&mut order, &mut data_table::Tables::default())),
        )
        .unwrap();
        let mut calc = Calculation::from_sheets(vec![sheet]);
        calc.cell_order = order;
        let cells = ["B1", "C1", "D2", "E2", "F2"].map(str::to_owned);
        let preview = calc.preview("Data", &cells).unwrap();
        assert!(preview[..2]
            .iter()
            .all(|item| item.cached == Value::Number(3.0) && item.calculated == Value::Blank));
        assert_eq!(preview[2].calculated, Value::Number(0.0));
        assert_eq!(preview[3].calculated, Value::Number(1.0));
        assert_eq!(preview[4].calculated, Value::Number(8.0));

        calc.edit(&NumericEdit {
            sheet: "Data".into(),
            cell: "B1".into(),
            number: 7.0,
        })
        .unwrap();
        let edited = calc.preview("Data", &cells).unwrap();
        assert_eq!(edited[0].cached, Value::Number(3.0));
        assert_eq!(edited[2].calculated, Value::Number(7.0));
        assert_eq!(edited[3].calculated, Value::Number(2.0));
        assert_eq!(edited[4].calculated, Value::Number(15.0));
    }

    #[test]
    fn conditional_aggregates_follow_insertions_in_whole_axis_ranges() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([((1, 1), Data::Int(1)), ((2, 2), Data::Int(10))]),
            formulas: BTreeMap::from([
                (
                    (1, 3),
                    Formula::ordinary("COUNTIFS(A:A,\"=\",B:B,\"=\")".into()),
                ),
                ((2, 3), Formula::ordinary("SUMIFS(B:B,A:A,\"=\")".into())),
                (
                    (3, 3),
                    Formula::ordinary("AVERAGEIFS(B:B,A:A,\"=\")".into()),
                ),
                ((4, 3), Formula::ordinary("AVERAGEIF(A:A,\"=\",B:B)".into())),
            ]),
            excluded: Vec::new(),
        }]);
        let results = ["C1".into(), "C2".into(), "C3".into(), "C4".into()];
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Data", &results)
                .unwrap()
                .into_iter()
                .map(|entry| entry.calculated)
                .collect::<Vec<_>>()
        };
        assert_eq!(
            evaluate(&mut calc),
            [1_048_574.0, 10.0, 10.0, 10.0].map(Value::Number)
        );
        let invalidated = calc
            .edit(&NumericEdit {
                sheet: "Data".into(),
                cell: "B50000".into(),
                number: 5.0,
            })
            .unwrap();
        assert_eq!(invalidated.len(), 4);
        assert_eq!(
            evaluate(&mut calc),
            [1_048_573.0, 15.0, 7.5, 7.5].map(Value::Number)
        );
    }

    #[test]
    fn whole_axis_reads_follow_insertions_in_previously_empty_cells() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([
                ((1, 1), Data::Int(10)),
                ((1, 2), Data::Int(101)),
                ((2, 2), Data::Int(777)),
                ((3, 1), Data::Int(20)),
                ((3, 2), Data::Int(201)),
            ]),
            formulas: BTreeMap::from([
                ((1, 3), Formula::ordinary("VLOOKUP(15,A:B,2,TRUE)".into())),
                ((2, 3), Formula::ordinary("COUNTIF(A:A,\"=\")".into())),
                ((3, 3), Formula::ordinary("SUMIF(A:A,20,B1)".into())),
                ((4, 3), Formula::ordinary("SUMIF(A:A,\"=\",B:B)".into())),
            ]),
            excluded: Vec::new(),
        }]);
        let results = ["C1".into(), "C2".into(), "C3".into(), "C4".into()];
        let compute = |calc: &mut Calculation| {
            calc.preview("Data", &results)
                .unwrap()
                .into_iter()
                .map(|result| result.calculated)
                .collect::<Vec<_>>()
        };
        let update = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
        };
        let numbers = |values: [f64; 4]| values.map(Value::Number);
        assert_eq!(
            compute(&mut calc),
            numbers([101.0, 1_048_574.0, 201.0, 777.0])
        );
        let changes = update(&mut calc, "A2", 15.0);
        assert_eq!(changes.len(), 4);
        assert_eq!(
            compute(&mut calc),
            numbers([777.0, 1_048_573.0, 201.0, 0.0])
        );
        assert_eq!(
            update(&mut calc, "B50000", 5.0),
            [("Data".to_owned(), "C4".to_owned())]
        );
        assert_eq!(
            compute(&mut calc),
            numbers([777.0, 1_048_573.0, 201.0, 5.0])
        );
    }

    #[test]
    fn error_fallback_tracks_only_the_evaluated_branch() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Data".into(),
            values: BTreeMap::from([((1, 1), Data::Int(2)), ((2, 1), Data::Int(7))]),
            formulas: BTreeMap::from([((1, 2), Formula::ordinary("IFERROR(10/A1,A2)".into()))]),
            excluded: Vec::new(),
        }]);
        let cells = ["B1".into()];
        let result =
            |calc: &mut Calculation| calc.preview("Data", &cells).unwrap().remove(0).calculated;
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
        };
        let affected = [("Data".to_owned(), "B1".to_owned())];
        assert_eq!(result(&mut calc), Value::Number(5.0));
        assert!(edit(&mut calc, "A2", 9.0).is_empty());
        assert_eq!(edit(&mut calc, "A1", 0.0), affected);
        assert_eq!(result(&mut calc), Value::Number(9.0));
        assert_eq!(edit(&mut calc, "A2", 11.0), affected);
        assert_eq!(result(&mut calc), Value::Number(11.0));
        assert_eq!(edit(&mut calc, "A1", 5.0), affected);
        assert_eq!(result(&mut calc), Value::Number(2.0));
        assert!(edit(&mut calc, "A2", 13.0).is_empty());
    }

    #[test]
    fn shared_followers_ignore_local_text_and_track_shifted_dependencies() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
<row r="2"><c r="B2"><f t="shared" si="0" ref="B2:B4">A2+$A$1</f></c></row>
<row r="3"><c r="B3"><f>100</f></c></row>
<row r="4"><c r="B4"><f t="shared" si="0">999</f></c><c r="C4"><f>B4+B3</f></c></row>
</sheetData></worksheet>"#
        );
        let sheet = read_formulas(
            "Data",
            &xml,
            BTreeMap::from([
                ((1, 1), Data::Int(2)),
                ((2, 1), Data::Int(4)),
                ((4, 1), Data::Int(8)),
            ]),
        )
        .unwrap();
        let mut calc = Calculation::from_sheets(vec![sheet]);
        let requested = ["B2".into(), "B4".into(), "C4".into()];
        let values = |calc: &mut Calculation| {
            calc.preview("Data", &requested)
                .unwrap()
                .into_iter()
                .map(|entry| entry.calculated)
                .collect::<Vec<_>>()
        };
        assert_eq!(
            values(&mut calc),
            [
                Value::Number(6.0),
                Value::Number(10.0),
                Value::Number(110.0)
            ]
        );
        assert_eq!(
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: "A4".into(),
                number: 12.0
            })
            .unwrap(),
            [("Data".into(), "B4".into()), ("Data".into(), "C4".into())]
        );
        assert_eq!(
            values(&mut calc),
            [
                Value::Number(6.0),
                Value::Number(14.0),
                Value::Number(114.0)
            ]
        );
    }

    #[test]
    fn branch_changes_refresh_dependencies_and_propagate_through_formula_cells() {
        let data = Sheet {
            name: "Data".into(),
            values: BTreeMap::from([((1, 1), Data::Int(2)), ((2, 1), Data::Int(9))]),
            formulas: BTreeMap::from([((7, 1), Formula::ordinary("A1*3".into()))]),
            excluded: Vec::new(),
        };
        let results = Sheet {
            name: "Results".into(),
            values: BTreeMap::new(),
            formulas: BTreeMap::from([
                (
                    (1, 1),
                    Formula::ordinary("IF(Data!A1>3,Data!A2,Data!A7)".into()),
                ),
                ((2, 1), Formula::ordinary("A1*2".into())),
            ]),
            excluded: Vec::new(),
        };
        let mut calc = Calculation::from_sheets(vec![data, results]);
        let result_cell = ["A2".into()];
        let evaluate = |calc: &mut Calculation| {
            calc.preview("Results", &result_cell)
                .unwrap()
                .remove(0)
                .calculated
        };
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Data".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
        };
        let result_dependencies: [(String, String); 2] = [
            ("Results".into(), "A1".into()),
            ("Results".into(), "A2".into()),
        ];

        assert_eq!(evaluate(&mut calc), Value::Number(12.0));
        assert!(edit(&mut calc, "A2", 10.0).is_empty());
        let all = edit(&mut calc, "A1", 4.0);
        assert_eq!(all.len(), 3);
        assert_eq!(all[0], ("Data".to_owned(), "A7".to_owned()));
        assert_eq!(all[1..], result_dependencies);
        assert_eq!(evaluate(&mut calc), Value::Number(20.0));
        assert_eq!(edit(&mut calc, "A2", 11.0), result_dependencies);
        assert_eq!(evaluate(&mut calc), Value::Number(22.0));
        assert_eq!(edit(&mut calc, "A1", 2.0), result_dependencies);
        assert_eq!(evaluate(&mut calc), Value::Number(12.0));
        assert!(edit(&mut calc, "A2", 12.0).is_empty());
        assert_eq!(evaluate(&mut calc), Value::Number(12.0));
    }
}
