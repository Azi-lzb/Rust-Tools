//! Opt-in bridge from Calamine's XLSX reader into the BetterOffice formula
//! model and back into formula cached values in the original OOXML package.

use super::{
    element_prefix, escape_text, find_cell, part_text, start_tag_end, update_start_tag, CellCoord,
    Part, XlsxEditor,
};
use anyhow::{bail, ensure, Context, Result};
use calamine::{CellErrorType, Data, Reader, Xlsx};
use roxmltree::Document;
use std::{
    collections::{BTreeMap, BTreeSet},
    io::Cursor,
    ops::Range,
};
use xlsx_calc::{parse_formula, rebuild_and_recalc_all, Expr};
use xlsx_model::{
    Cell, CellRef, CellValue as FormulaValue, DateSystem, DefinedName, ErrorValue, Sheet, SheetId,
    Workbook,
};
use zip::{write::SimpleFileOptions, ZipWriter};

/// Result of running the opt-in BetterOffice formula subset on an editor's
/// current in-memory XLSX state.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct FormulaRecalcSummary {
    pub formula_cells: usize,
    pub changed_cells: usize,
    pub cycle_cells: usize,
    pub limited_cells: usize,
}

impl XlsxEditor {
    /// Recalculate formulas with the research BetterOffice engine and update
    /// only their cached `<v>` values. Formula expressions and other package
    /// parts remain intact. The opt-in engine supports a formula subset; this
    /// call refuses formulas it cannot parse or functions it does not know.
    pub fn recalculate_formulas(&mut self) -> Result<FormulaRecalcSummary> {
        let package = package_bytes(&self.parts)?;
        let mut reader =
            Xlsx::new(Cursor::new(package)).context("open in-memory XLSX with Calamine")?;
        let sheet_names = reader.sheet_names();
        ensure!(
            sheet_names.len() == self.sheets.len(),
            "Calamine worksheet list differs from the editor worksheet list"
        );

        let mut formula_workbook = Workbook::default();
        formula_workbook.date_system = workbook_date_system(self)?;
        for (sheet_index, name) in sheet_names.iter().enumerate() {
            ensure!(
                self.sheets
                    .get(sheet_index)
                    .is_some_and(|sheet| sheet.name == *name),
                "worksheet order differs between Calamine and the editor at index {sheet_index}"
            );
            let values = reader
                .worksheet_range(name)
                .with_context(|| format!("read worksheet values for {name:?}"))?;
            let formulas = reader
                .worksheet_formula(name)
                .with_context(|| format!("read worksheet formulas for {name:?}"))?;

            let mut sheet = Sheet::new(name);
            if let Some((base_row, base_col)) = values.start() {
                for (row, col, value) in values.used_cells() {
                    let at = CellRef::new(base_row + row as u32, base_col + col as u32);
                    sheet.set_cell(
                        at,
                        Cell {
                            value: formula_value(value),
                            ..Cell::default()
                        },
                    );
                }
            }
            if let Some((base_row, base_col)) = formulas.start() {
                for (row, col, expression) in formulas.used_cells() {
                    let at = CellRef::new(base_row + row as u32, base_col + col as u32);
                    let mut cell = sheet.cell(at).cloned().unwrap_or_default();
                    cell.formula = Some(
                        expression
                            .strip_prefix('=')
                            .unwrap_or(expression)
                            .to_owned(),
                    );
                    sheet.set_cell(at, cell);
                }
            }
            formula_workbook.sheets.push(sheet);
        }

        formula_workbook.defined_names = workbook_defined_names(self, &sheet_names)?;
        preflight_formulas(&formula_workbook)?;

        let (graph, result) = rebuild_and_recalc_all(&mut formula_workbook, None);
        ensure!(
            !result.budget_exhausted,
            "formula calculation budget exhausted; cached values were left unchanged"
        );
        ensure!(
            result.limited_cells.is_empty(),
            "one or more formulas hit the evaluator limit; cached values were left unchanged"
        );
        let formula_count = graph.formula_cells().count();

        let mut cache_updates: Vec<Vec<(CellRef, FormulaValue)>> =
            (0..formula_workbook.sheets.len())
                .map(|_| Vec::new())
                .collect();
        for (sheet_index, sheet) in formula_workbook.sheets.iter().enumerate() {
            for (at, cell) in sheet.iter_cells() {
                if cell.formula.is_some() {
                    cache_updates[sheet_index].push((at, cell.value.clone()));
                }
            }
        }

        // Build every replacement before mutating the editor so an invalid
        // worksheet leaves its in-memory package untouched.
        let mut changed_parts: Vec<(String, String)> = Vec::new();
        for (sheet_index, updates) in cache_updates.iter().enumerate() {
            if updates.is_empty() {
                continue;
            }
            let sheet = &self.sheets[sheet_index];
            let xml = part_text(&self.parts, &sheet.part)?;
            let updated = update_formula_caches(&xml, updates)
                .with_context(|| format!("write formula caches for worksheet {:?}", sheet.name))?;
            changed_parts.push((sheet.part.clone(), updated));
        }
        for (part, xml) in changed_parts {
            self.set_part_text(&part, &xml)?;
        }

        Ok(FormulaRecalcSummary {
            formula_cells: formula_count,
            changed_cells: result.changed.len(),
            cycle_cells: result.cycle_cells.len(),
            limited_cells: result.limited_cells.len(),
        })
    }
}

fn package_bytes(parts: &[Part]) -> Result<Vec<u8>> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    for part in parts {
        if part.is_dir {
            writer.add_directory(&part.name, SimpleFileOptions::default())?;
        } else {
            let options = SimpleFileOptions::default().compression_method(part.compression);
            writer.start_file(&part.name, options)?;
            use std::io::Write as _;
            writer
                .write_all(&part.bytes)
                .with_context(|| format!("serialize package part {}", part.name))?;
        }
    }
    Ok(writer.finish()?.into_inner())
}

fn formula_value(value: &Data) -> FormulaValue {
    match value {
        Data::Int(value) => FormulaValue::Number {
            value: *value as f64,
        },
        Data::Float(value) => FormulaValue::Number { value: *value },
        Data::Bool(value) => FormulaValue::Bool { value: *value },
        Data::String(value) | Data::DateTimeIso(value) | Data::DurationIso(value) => {
            FormulaValue::Text {
                value: value.clone(),
            }
        }
        Data::DateTime(value) => FormulaValue::Number {
            value: value.as_f64(),
        },
        Data::Error(error) => FormulaValue::Error {
            value: match error {
                CellErrorType::Div0 => ErrorValue::Div0,
                CellErrorType::NA => ErrorValue::NA,
                CellErrorType::Name => ErrorValue::Name,
                CellErrorType::Null => ErrorValue::Null,
                CellErrorType::Num => ErrorValue::Num,
                CellErrorType::Ref => ErrorValue::Ref,
                CellErrorType::Value | CellErrorType::GettingData => ErrorValue::Value,
            },
        },
        Data::Empty => FormulaValue::Empty,
    }
}

fn workbook_date_system(editor: &XlsxEditor) -> Result<DateSystem> {
    let xml = part_text(&editor.parts, &editor.workbook_part)?;
    let document = Document::parse(&xml).context("parse workbook date system")?;
    let date_1904 = document
        .descendants()
        .find(|node| {
            node.is_element()
                && node.tag_name().name() == "workbookPr"
                && node.attribute("date1904").is_some()
        })
        .and_then(|node| node.attribute("date1904"))
        .is_some_and(|value| value == "1" || value.eq_ignore_ascii_case("true"));
    Ok(if date_1904 {
        DateSystem::V1904
    } else {
        DateSystem::V1900
    })
}

fn workbook_defined_names(editor: &XlsxEditor, sheets: &[String]) -> Result<Vec<DefinedName>> {
    let xml = part_text(&editor.parts, &editor.workbook_part)?;
    let document = Document::parse(&xml).context("parse workbook defined names")?;
    let mut result = Vec::new();
    for node in document
        .descendants()
        .filter(|node| node.is_element() && node.tag_name().name() == "definedName")
    {
        let Some(name) = node.attribute("name") else {
            continue;
        };
        // These are print metadata, not names intended for formula lookup.
        if name.starts_with("_xlnm.") {
            continue;
        }
        let local_sheet = node
            .attribute("localSheetId")
            .map(|value| {
                let index = value
                    .parse::<usize>()
                    .with_context(|| format!("invalid localSheetId {value:?}"))?;
                ensure!(
                    index < sheets.len(),
                    "localSheetId {index} is outside worksheet list"
                );
                Ok::<SheetId, anyhow::Error>(SheetId(index as u32))
            })
            .transpose()?;
        result.push(DefinedName {
            name: name.to_owned(),
            formula: node
                .text()
                .unwrap_or_default()
                .strip_prefix('=')
                .unwrap_or(node.text().unwrap_or_default())
                .to_owned(),
            local_sheet,
            hidden: node
                .attribute("hidden")
                .is_some_and(|value| value == "1" || value.eq_ignore_ascii_case("true")),
        });
    }
    Ok(result)
}

fn preflight_formulas(workbook: &Workbook) -> Result<()> {
    for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
        for (at, cell) in sheet.iter_cells() {
            let Some(formula) = cell.formula.as_deref() else {
                continue;
            };
            let expression = parse_formula(formula).with_context(|| {
                format!(
                    "formula {:?}!{} is outside the parser subset",
                    sheet.name,
                    at.to_a1()
                )
            })?;
            ensure_supported_expression(&expression, workbook, Some(SheetId(sheet_index as u32)))
                .with_context(|| {
                format!(
                    "formula {:?}!{} is outside the evaluator subset",
                    sheet.name,
                    at.to_a1()
                )
            })?;
        }
    }
    for name in &workbook.defined_names {
        let expression = parse_formula(&name.formula).with_context(|| {
            format!("defined name {:?} has an unsupported expression", name.name)
        })?;
        ensure_supported_expression(&expression, workbook, name.local_sheet).with_context(
            || format!("defined name {:?} has an unsupported expression", name.name),
        )?;
    }
    Ok(())
}

fn ensure_supported_expression(
    expression: &Expr,
    workbook: &Workbook,
    context_sheet: Option<SheetId>,
) -> Result<()> {
    match expression {
        Expr::FuncCall { func, name, args } => {
            ensure!(func.is_some(), "unknown function {name:?}");
            ensure!(
                ["SUM", "IF", "SUMIF", "VLOOKUP"]
                    .iter()
                    .any(|supported| name.eq_ignore_ascii_case(supported)),
                "function {name:?} is outside the verified research subset"
            );
            for argument in args {
                ensure_supported_expression(argument, workbook, context_sheet)?;
            }
        }
        Expr::ArrayLiteral { values, .. } => {
            for value in values {
                ensure_supported_expression(value, workbook, context_sheet)?;
            }
        }
        Expr::Unary { expr, .. } | Expr::Percent(expr) => {
            ensure_supported_expression(expr, workbook, context_sheet)?
        }
        Expr::Binary { lhs, rhs, .. }
        | Expr::RangeJoin {
            start: lhs,
            end: rhs,
        } => {
            ensure_supported_expression(lhs, workbook, context_sheet)?;
            ensure_supported_expression(rhs, workbook, context_sheet)?;
        }
        Expr::TableRef { table, .. } => {
            bail!("structured table reference {table:?} is not imported")
        }
        Expr::Name { scope, name } => {
            let sheet = scope
                .as_deref()
                .and_then(|sheet| workbook.sheet_by_name(sheet).map(|(id, _)| id))
                .or(context_sheet)
                .unwrap_or(SheetId(0));
            ensure!(
                workbook.defined_name(sheet, name).is_some(),
                "unresolved defined name {name:?}"
            );
        }
        _ => {}
    }
    Ok(())
}

fn update_formula_caches(xml: &str, updates: &[(CellRef, FormulaValue)]) -> Result<String> {
    let document = Document::parse(xml).context("parse worksheet before cache update")?;
    let root = document.root_element();
    let prefix = element_prefix(xml, root)?;
    let qualified_v = if prefix.is_empty() {
        "v".to_owned()
    } else {
        format!("{prefix}:v")
    };
    let mut edits: Vec<(Range<usize>, String)> = Vec::with_capacity(updates.len() * 2);

    for (at, value) in updates {
        let coord = CellCoord {
            row: at.row + 1,
            col: at.col + 1,
        };
        let cell = find_cell(&document, coord)
            .with_context(|| format!("formula cell {} is missing from worksheet", at.to_a1()))?;
        ensure!(
            cell.children()
                .any(|child| child.is_element() && child.tag_name().name() == "f"),
            "cell {} no longer contains a formula",
            at.to_a1()
        );

        let (cached_markup, cell_type) = cached_value_markup(value, &qualified_v)?;
        let removes = if cell_type.is_none() {
            BTreeSet::from(["t".to_owned()])
        } else {
            BTreeSet::new()
        };
        let attributes = cell_type
            .map(|value_type| BTreeMap::from([("t".to_owned(), value_type)]))
            .unwrap_or_default();

        let cell_range = cell.range();
        let cell_markup = &xml[cell_range.clone()];
        let tag_end = start_tag_end(cell_markup, 0)?;
        let updated_tag = update_start_tag(&cell_markup[..tag_end], &attributes, &removes)?;
        edits.push((cell_range.start..cell_range.start + tag_end, updated_tag));

        if let Some(cached) = cell
            .children()
            .find(|child| child.is_element() && child.tag_name().name() == "v")
        {
            edits.push((cached.range(), cached_markup));
        } else {
            let formula = cell
                .children()
                .find(|child| child.is_element() && child.tag_name().name() == "f")
                .expect("formula presence checked above");
            edits.push((formula.range().end..formula.range().end, cached_markup));
        }
    }

    edits.sort_by(|left, right| right.0.start.cmp(&left.0.start));
    let mut changed = xml.to_owned();
    for (range, replacement) in edits {
        changed.replace_range(range, &replacement);
    }
    Ok(changed)
}

fn cached_value_markup(
    value: &FormulaValue,
    qualified_v: &str,
) -> Result<(String, Option<String>)> {
    let (text, cell_type) = match value {
        FormulaValue::Empty => return Ok((format!("<{qualified_v}/>"), None)),
        FormulaValue::Number { value } => {
            ensure!(value.is_finite(), "formula produced a non-finite number");
            return Ok((format!("<{qualified_v}>{value}</{qualified_v}>"), None));
        }
        FormulaValue::Text { value } => (value.clone(), "str"),
        FormulaValue::Bool { value } => ((if *value { "1" } else { "0" }).to_owned(), "b"),
        FormulaValue::Error { value } => (value.as_str().to_owned(), "e"),
    };
    Ok((
        format!("<{qualified_v}>{}</{qualified_v}>", escape_text(&text)),
        Some(cell_type.to_owned()),
    ))
}
