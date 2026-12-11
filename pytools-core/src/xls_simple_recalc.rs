//! Formula cache refresh for Rust BIFF8 conversion candidates.
//!
//! The linked converter refreshes local formula caches with ASPOSE RUST, then BetterOffice.
//! The extended probe can also recalculate external references limited to
//! values available in saved external-link caches, using calculation-only
//! sheets in a scratch workbook. Both paths write only formula caches back to
//! the candidate.

use anyhow::{Context, Result, ensure};
use betteroffice_xlsx::{CalculationOptions, Workbook as BetterOffice};
use roxmltree::Document;
use rust_xlsxwriter::{Formula, Workbook, utility::quote_sheet_name};
use sha2::{Digest, Sha256};
use std::{
    collections::{BTreeMap, BTreeSet, HashMap},
    fs::{self, File, OpenOptions},
    io::{Cursor, Read, Write},
    path::Path,
    time::{SystemTime, UNIX_EPOCH},
};
use zip::{CompressionMethod, ZipArchive, ZipWriter, write::SimpleFileOptions};

const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub struct ExternalFormulaRecalcReport {
    pub recalculated: Vec<String>,
    pub skipped: Vec<String>,
}

#[derive(Debug, Clone)]
struct SheetPart {
    name: String,
    part: String,
}

#[derive(Debug, Clone)]
struct FormulaCell {
    sheet_index: usize,
    sheet_name: String,
    sheet_part: String,
    reference: String,
    row: u32,
    col: u32,
    formula: String,
}

#[derive(Debug, Clone, PartialEq)]
enum ScratchValue {
    Number(f64),
    Text(String),
    Bool(bool),
}

#[derive(Debug, Clone)]
struct CachedLinkSheet {
    helper_name: String,
    cells: BTreeMap<String, ScratchValue>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct FormulaCache {
    cell_type: Option<String>,
    value: String,
}

#[derive(Debug, Clone)]
struct CacheUpdate {
    expected_formula: String,
    cache: FormulaCache,
}

const LEGACY_FUTURE_FUNCTION_PREFIX: &str = "User(_xlfn.";
const LEGACY_IFERROR_PREFIX: &str = "User(_xlfn.IFERROR,";

fn has_unresolved_future_function(formula: &str) -> bool {
    let mut quoted = false;
    let mut previous_is_name_char = false;
    for (offset, ch) in formula.char_indices() {
        if ch == '"' {
            quoted = !quoted;
        }
        if !quoted
            && !previous_is_name_char
            && formula[offset..].starts_with(LEGACY_FUTURE_FUNCTION_PREFIX)
        {
            return true;
        }
        previous_is_name_char = ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\');
    }
    false
}

fn verified_legacy_iferror<'a>(legacy: &str, decoded: &'a str) -> Option<&'a str> {
    let arguments = legacy.strip_prefix(LEGACY_IFERROR_PREFIX)?;
    (decoded.strip_prefix("IFERROR(") == Some(arguments)).then_some(decoded)
}

/// Check formula coverage against the source BIFF records independently of
/// formula decoding. Array and data-table results may share a single anchor.
pub(crate) fn verify_converted_formula_cells(source: &Path, candidate: &Path) -> Result<usize> {
    use aspose_rea_biff::biff_records::{list_worksheet_root_records, read_workbook_stream};

    let stream = read_workbook_stream(source)?;
    let parts: BTreeMap<_, _> = ooxml_patch::strict_sheet_parts(candidate)?.into_iter().collect();
    let mut archive = ZipArchive::new(File::open(candidate)?)?;
    let mut checked = 0;
    let mut loss = crate::conversion::FormulaLoss {
        missing: 0,
        cache_only: 0,
        locations: Vec::new(),
        review_copy: None,
    };
    for (sheet, records) in list_worksheet_root_records(&stream)?.into_iter().skip(1) {
        let formula_records = records.into_iter().filter(|record| record.0 == 0x0006);
        let mut formula_records = formula_records.peekable();
        if formula_records.peek().is_none() {
            continue;
        }
        let part = parts.get(&sheet).with_context(|| format!("公式校验缺少工作表「{sheet}」"))?;
        let mut xml = String::new();
        archive.by_name(part)?.read_to_string(&mut xml)?;
        let doc = Document::parse(&xml)?;
        let mut formulas = BTreeSet::new();
        let mut shared_anchors = BTreeSet::new();
        let mut shared_members = Vec::new();
        let mut groups = Vec::new();
        for formula in doc.descendants().filter(|node| node.has_tag_name((MAIN_NS, "f"))) {
            let Some(cell) = formula.parent_element().filter(|cell| cell.has_tag_name((MAIN_NS, "c"))) else {
                continue;
            };
            let address = cell.attribute("r").context("候选公式缺少单元格地址")?;
            let has_text = formula.text().is_some_and(|text| !text.trim().is_empty());
            let kind = formula.attribute("t");
            if let Some(id) = formula.attribute("si").filter(|_| kind == Some("shared")) {
                if has_text {
                    shared_anchors.insert(id);
                } else {
                    shared_members.push((address, id));
                }
            }
            if matches!(kind, Some("array" | "dataTable")) {
                let reference = formula.attribute("ref").context("候选公式组缺少范围")?;
                let anchor = reference.split(':').next().context("候选公式组缺少锚点")?;
                ensure!(parse_a1_cell(anchor)? == parse_a1_cell(address)?,
                    "候选公式组锚点和范围不一致：{sheet}!{address}");
                if has_text || (kind == Some("dataTable") && formula.attribute("r1").is_some()) {
                    groups.push(reference.to_owned());
                    formulas.insert(address);
                }
            } else if has_text {
                formulas.insert(address);
            }
        }
        formulas.extend(shared_members.into_iter().filter_map(|(cell, id)| {
            shared_anchors.contains(id).then_some(cell)
        }));
        let groups = excel_editor::ArrayFormulaResults::from_references(BTreeMap::from([
            (sheet.clone(), groups),
        ]))?;
        let mut missing_cells = BTreeSet::new();
        for (_, offset, len) in formula_records {
            ensure!(len >= 4, "源 XLS 公式记录缺少坐标：{sheet}");
            let row = u16::from_le_bytes([stream[offset + 4], stream[offset + 5]]);
            let col = u16::from_le_bytes([stream[offset + 6], stream[offset + 7]]);
            let address = row_col_to_cell(u32::from(row), u32::from(col));
            checked += 1;
            if !formulas.contains(address.as_str()) && !groups.contains(&sheet, &address)? {
                if loss.locations.len() < 10 {
                    loss.locations.push(format!("{sheet}!{address}"));
                }
                missing_cells.insert(address);
            }
        }
        if !missing_cells.is_empty() {
            loss.missing += missing_cells.len();
            loss.cache_only += doc
                .descendants()
                .filter(|cell| {
                    cell.has_tag_name((MAIN_NS, "c"))
                        && cell.attribute("r").is_some_and(|r| missing_cells.contains(r))
                        && cell.children().any(|value| {
                            value.has_tag_name((MAIN_NS, "is"))
                                || value.has_tag_name((MAIN_NS, "v"))
                                    && (value.text().is_some() || cell.attribute("t") == Some("str"))
                        })
                })
                .count();
        }
    }
    if loss.missing != 0 {
        return Err(loss.into());
    }
    Ok(checked)
}

/// Correct candidate formulas only when source BIFF8 decoding proves the
/// corrected formula at the same sheet and cell.
pub(crate) fn correct_converted_formulas(source: &Path, candidate: &Path) -> Result<usize> {
    let corrections = excel_xls_simple::legacy_formula_corrections(source)?;
    let original = fs::read(candidate)?;
    let mut archive = ZipArchive::new(Cursor::new(original.as_slice()))?;
    let workbook = read_part(&mut archive, "xl/workbook.xml")?;
    let relationships = read_part(&mut archive, "xl/_rels/workbook.xml.rels")?;
    let sheets = workbook_sheets(&workbook, &relationships)?;
    let mut decoded_formulas = None;
    let mut parts = BTreeMap::new();
    let mut count = 0;
    for sheet in &sheets {
        let sheet_corrections = corrections.get(&sheet.name);
        let part = read_part(&mut archive, &sheet.part)?;
        let xml = std::str::from_utf8(&part)?;
        if sheet_corrections.is_none() && !xml.contains(LEGACY_FUTURE_FUNCTION_PREFIX) {
            continue;
        }
        let document = Document::parse(xml)?;
        let shared_iferror_ids = document
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "f")))
            .filter(|node| node.attribute("t") == Some("shared"))
            .filter(|node| node.text().is_some_and(|text| text.starts_with(LEGACY_IFERROR_PREFIX)))
            .filter_map(|node| node.attribute("si"))
            .collect::<BTreeSet<_>>();
        let mut edits = Vec::new();
        for cell in document.descendants().filter(|node| node.has_tag_name((MAIN_NS, "c"))) {
            let Some(address) = cell.attribute("r") else {
                continue;
            };
            let Some(formula) = cell.children().find(|node| node.has_tag_name((MAIN_NS, "f"))) else {
                continue;
            };
            let text = formula.text();
            let ordinary = matches!(formula.attribute("t"), None | Some("normal"));
            let shared_iferror = formula.attribute("t") == Some("shared")
                && formula.attribute("si").is_some_and(|id| shared_iferror_ids.contains(id));
            let corrected = if shared_iferror || text.is_some_and(|text| text.starts_with(LEGACY_IFERROR_PREFIX)) {
                ensure!(
                    ordinary || shared_iferror,
                    "旧版 IFERROR 公式类型无法核验：{}!{address}",
                    sheet.name
                );
                if decoded_formulas.is_none() {
                    decoded_formulas = Some((
                        excel_xls_simple::read_biff8_formulas(source, candidate)?,
                        excel_reader::read_workbook(candidate)?,
                    ));
                }
                let (inventory, saved) = decoded_formulas.as_ref().expect("formula inventory initialized");
                let expanded = saved.sheets.iter()
                    .find(|saved_sheet| saved_sheet.name == sheet.name)
                    .and_then(|saved_sheet| saved_sheet.formulas.get(address))
                    .with_context(|| format!("转换候选缺少已展开的 IFERROR 公式：{}!{address}", sheet.name))?;
                let decoded = inventory.get(&sheet.name)
                    .and_then(|formulas| formulas.get(address))
                    .and_then(|decoded| verified_legacy_iferror(expanded, decoded))
                    .with_context(|| format!("转换候选的 IFERROR 无法与原公式核对：{}!{address}", sheet.name))?;
                if shared_iferror && text.is_none() {
                    // Shared members change when the anchor is rewritten.
                    count += 1;
                    continue;
                }
                ensure!(
                    text == Some(expanded.as_str()) && (!shared_iferror || formula.attribute("ref").is_some()),
                    "转换候选的 IFERROR 公式锚点不一致：{}!{address}",
                    sheet.name
                );
                decoded
            } else {
                ensure!(
                    !text.is_some_and(has_unresolved_future_function),
                    "转换候选包含未解析的 BIFF8 扩展函数：{}!{address}",
                    sheet.name
                );
                let Some((legacy, corrected)) = sheet_corrections.and_then(|entries| entries.get(address)) else {
                    continue;
                };
                if !ordinary || text != Some(legacy.as_str()) {
                    continue;
                }
                corrected.as_str()
            };
            ensure!(
                !has_unresolved_future_function(corrected),
                "转换候选包含未解析的 BIFF8 扩展函数：{}!{address}",
                sheet.name
            );
            let node = formula.first_child().filter(|node| node.is_text())
                .context("转换候选公式缺少文本节点")?;
            ensure!(node.next_sibling().is_none(), "转换候选公式文本结构不受支持");
            edits.push((node.range(), escape_xml_text(corrected)));
            count += 1;
        }
        if !edits.is_empty() {
            let mut patched = xml.to_owned();
            for (range, replacement) in edits.into_iter().rev() {
                patched.replace_range(range, &replacement);
            }
            Document::parse(&patched)?;
            parts.insert(sheet.part.clone(), patched.into_bytes());
        }
    }
    if count > 0 {
        let output = replace_worksheet_parts(&original, &parts)?;
        publish_recalculated_candidate(candidate, &original, &output)?;
    }
    Ok(count)
}

#[derive(Debug, serde::Serialize)]
pub(crate) struct ConvertedRecalculation {
    engine: &'static str,
    status: &'static str,
    updated_caches: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    fallback_reason: Option<String>,
}

type FormulaUpdates = BTreeMap<String, BTreeMap<String, CacheUpdate>>;
type FormulaText = BTreeMap<String, String>;

/// Recalculate a private conversion candidate and publish only formula caches.
/// Scope refusal leaves the candidate and its saved caches intact.
pub(crate) fn recalculate_converted_formula_caches(path: &Path) -> Result<ConvertedRecalculation> {
    let original = fs::read(path)?;
    let mut archive = ZipArchive::new(Cursor::new(&original[..]))?;
    let workbook_xml = read_part(&mut archive, "xl/workbook.xml")?;
    let relationships = read_part(&mut archive, "xl/_rels/workbook.xml.rels")?;
    let sheets = workbook_sheets(&workbook_xml, &relationships)?;
    let mut formulas = BTreeMap::new();
    let mut formula_parts = BTreeMap::new();
    for sheet in &sheets {
        let part = read_part(&mut archive, &sheet.part)?;
        let xml = std::str::from_utf8(&part)?;
        // Every XML <f> start tag has either a bare name or a namespace
        // prefix. A substring hit only selects a sheet for normal parsing.
        if !xml.contains("<f") && !xml.contains(":f") {
            continue;
        }
        let document = Document::parse(xml)?;
        let mut entries = BTreeMap::new();
        for node in document
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "f")))
        {
            let reference = node
                .parent()
                .and_then(|cell| cell.attribute("r"))
                .context("公式单元格缺少地址")?;
            ensure!(
                matches!(node.attribute("t"), None | Some("normal" | "shared")),
                "{}!{} 包含数组公式或模拟运算表，保留原缓存",
                sheet.name,
                node.attribute("ref").unwrap_or(reference)
            );
            ensure!(
                entries
                    .insert(reference.to_owned(), node.text().unwrap_or_default().to_owned())
                    .is_none(),
                "公式地址重复：{reference}"
            );
        }
        if !entries.is_empty() {
            formulas.insert(sheet.name.as_str(), entries);
            formula_parts.insert(sheet.part.clone(), part);
        }
    }
    if formulas.is_empty() {
        return Ok(ConvertedRecalculation {
            engine: "aspose-rust",
            status: "completed",
            updated_caches: 0,
            fallback_reason: None,
        });
    }
    ensure!(
        !archive.file_names().any(|name| name.starts_with("xl/externalLinks/")),
        "包含外部工作簿链接，无法安全执行整本重算"
    );

    let (engine, updates, fallback_reason) =
        match aspose_conversion_cache_updates(path, &sheets, &formulas, &formula_parts) {
            Ok(updates) => ("aspose-rust", updates, None),
            Err(error) => {
                let reason = crate::run_logging::summarize_error_message(&format!("{error:#}"));
                let updates = betteroffice_conversion_cache_updates(&original, &sheets, &formulas)
                    .with_context(|| format!("ASPOSE RUST 和 BetterOffice 均未应用。ASPOSE RUST：{reason}"))?;
                ("betteroffice", updates, Some(reason))
            }
        };
    let count = updates.values().map(BTreeMap::len).sum();
    if count != 0 {
        let output = patch_formula_caches(&original, &formula_parts, &updates)?;
        publish_recalculated_candidate(path, &original, &output)?;
    }
    Ok(ConvertedRecalculation {
        engine,
        status: "completed",
        updated_caches: count,
        fallback_reason,
    })
}

fn aspose_conversion_cache_updates(
    input: &Path,
    sheets: &[SheetPart],
    formulas: &BTreeMap<&str, FormulaText>,
    formula_parts: &BTreeMap<String, Vec<u8>>,
) -> Result<FormulaUpdates> {
    use crate::conversion_engine::{TempDirGuard, unique_temp_dir};

    let parent = input.parent().context("转换候选缺少父目录")?;
    let scratch = TempDirGuard(unique_temp_dir(parent)?);
    let extension = input.extension().context("转换候选缺少扩展名")?;
    let computed = scratch.0.join("recalculated").with_extension(extension);
    std::panic::catch_unwind(|| excel_aspose::recalculate_rust_xlsx_copy(input, &computed))
        .map_err(|_| anyhow::anyhow!("ASPOSE RUST 重算发生内部异常"))??;

    let bytes = fs::read(computed)?;
    let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice()))?;
    let mut updates = BTreeMap::new();
    for sheet in sheets {
        let Some(expected) = formulas.get(sheet.name.as_str()) else {
            continue;
        };
        let original = formula_cache_cells(&formula_parts[&sheet.part], expected, false)?;
        let computed = formula_cache_cells(&read_part(&mut archive, &sheet.part)?, expected, true)?;
        for (reference, cache) in computed {
            let cache = cache.with_context(|| format!("ASPOSE RUST 缺少公式缓存：{}!{reference}", sheet.name))?;
            ensure!(
                cache.cell_type.as_deref() != Some("e")
                    || !matches!(cache.value.as_str(), "#NAME?" | "#REF!" | "#SPILL!" | "#CALC!"),
                "ASPOSE RUST 存在未支持的公式或引用，保留原缓存"
            );
            if original.get(&reference).and_then(Option::as_ref) != Some(&cache) {
                updates.entry(sheet.part.clone()).or_insert_with(BTreeMap::new).insert(
                    reference.clone(),
                    CacheUpdate { expected_formula: expected[&reference].clone(), cache },
                );
            }
        }
    }
    Ok(updates)
}

fn formula_cache_cells(
    xml: &[u8],
    expected: &FormulaText,
    validate_cache: bool,
) -> Result<BTreeMap<String, Option<FormulaCache>>> {
    let document = Document::parse(std::str::from_utf8(xml)?)?;
    let mut caches = BTreeMap::new();
    for cell in document.descendants().filter(|node| node.has_tag_name((MAIN_NS, "c"))) {
        let Some(reference) = cell.attribute("r") else {
            continue;
        };
        let Some(formula) = cell.children().find(|node| node.has_tag_name((MAIN_NS, "f"))) else {
            continue;
        };
        let formula_text = formula.text().unwrap_or_default();
        ensure!(
            expected.get(reference).is_some_and(|text| text == formula_text),
            "重算候选公式文本或地址不一致：{reference}"
        );
        let cache = cell.children().find(|node| node.has_tag_name((MAIN_NS, "v")))
            .map(|value| FormulaCache {
                cell_type: Some(cell.attribute("t").unwrap_or("n").to_owned()),
                value: value.text().unwrap_or_default().to_owned(),
            });
        if let Some(cache) = cache.as_ref().filter(|_| validate_cache) {
            ensure!(
                match cache.cell_type.as_deref() {
                    Some("n") => cache.value.parse::<f64>().is_ok_and(f64::is_finite),
                    Some("b") => matches!(cache.value.as_str(), "0" | "1"),
                    Some("str" | "e") => true,
                    _ => false,
                },
                "重算候选包含无法安全移植的缓存类型：{reference}"
            );
        }
        ensure!(caches.insert(reference.to_owned(), cache).is_none(), "重算候选公式地址重复：{reference}");
    }
    ensure!(caches.len() == expected.len(), "重算候选缺少公式地址");
    Ok(caches)
}

fn betteroffice_conversion_cache_updates(
    original: &[u8],
    sheets: &[SheetPart],
    formulas: &BTreeMap<&str, FormulaText>,
) -> Result<FormulaUpdates> {
    use betteroffice_xlsx::{CellValue, DateSystem, ErrorValue};

    let mut workbook = BetterOffice::open(original).context("BetterOffice 无法读取转换候选")?;
    let mut now_serial = crate::bo_calc::current_excel_serial();
    if workbook.model().date_system == DateSystem::V1904 {
        now_serial -= 1462.0;
    }
    let options = CalculationOptions {
        now_serial: Some(now_serial),
    };
    let mut changed = BTreeSet::new();
    for _ in 0..2 {
        let (result, retained) = xlsx_calc::engine::with_retained_formula_cache_count(|| {
            workbook.recalculate_all(options)
        });
        ensure!(retained == 0, "BetterOffice 有 {retained} 个公式未重算，保留原缓存");
        ensure!(
            !result.budget_exhausted
                && result.limited_cells.is_empty()
                && result.cycle_cells.is_empty(),
            "BetterOffice 发现循环引用或达到计算预算"
        );
        changed.extend(
            result
                .changed
                .into_iter()
                .map(|address| (address.sheet.0, address.cell.row, address.cell.col)),
        );
    }
    let mut updates: BTreeMap<String, BTreeMap<String, CacheUpdate>> = BTreeMap::new();
    for sheet in sheets {
        let (index, stored) = workbook
            .model()
            .sheets
            .iter()
            .enumerate()
            .find(|(_, item)| item.name == sheet.name)
            .with_context(|| format!("BetterOffice 缺少工作表「{}」", sheet.name))?;
        for (address, cell) in stored.iter_cells() {
            if cell.formula.is_none() {
                continue;
            }
            ensure!(
                !matches!(
                    cell.value,
                    CellValue::Error {
                        value: ErrorValue::Name | ErrorValue::Ref | ErrorValue::Spill | ErrorValue::Calc
                    }
                ),
                "BetterOffice 存在未支持的公式或引用，保留原缓存"
            );
            if !changed.contains(&(index as u32, address.row, address.col)) {
                continue;
            }
            let reference = row_col_to_cell(address.row, address.col);
            let text = formulas
                .get(sheet.name.as_str())
                .and_then(|entries| entries.get(&reference))
                .with_context(|| format!("对应的公式地址缺失：{}!{reference}", sheet.name))?;
            let (kind, value) = match &cell.value {
                CellValue::Number { value } if value.is_finite() => ("n", value.to_string()),
                CellValue::Bool { value } => ("b", if *value { "1" } else { "0" }.to_owned()),
                CellValue::Text { value } => ("str", value.clone()),
                CellValue::Error { value } => ("e", value.as_str().to_owned()),
                _ => anyhow::bail!("BetterOffice 未给出可回填的缓存：{}!{reference}", sheet.name),
            };
            updates.entry(sheet.part.clone()).or_default().insert(
                reference,
                CacheUpdate {
                    expected_formula: text.clone(),
                    cache: FormulaCache {
                        cell_type: Some(kind.to_owned()),
                        value,
                    },
                },
            );
        }
    }
    Ok(updates)
}

/// Refresh only external-reference formula caches that can be resolved from
/// the workbook's saved external-link cache and whose remaining inputs are
/// constants/functions. Unsupported formulas retain their current caches.
pub fn recalculate_external_formula_caches(path: &Path) -> Result<ExternalFormulaRecalcReport> {
    let original =
        fs::read(path).with_context(|| format!("read XLSX candidate {}", path.display()))?;
    let package = PackageView::parse(&original)?;
    let has_external_links = !package.external_links.is_empty();
    let mut report = ExternalFormulaRecalcReport::default();
    let mut formula_cells = Vec::new();
    for (sheet_index, sheet) in package.sheets.iter().enumerate() {
        let xml = package
            .parts
            .get(&sheet.part)
            .with_context(|| format!("missing worksheet part {}", sheet.part))?;
        let xml = std::str::from_utf8(xml)?;
        if !has_external_links && !xml.contains("array") && !xml.contains("dataTable") {
            continue;
        }
        let document = Document::parse(xml)?;
        for cell in document
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "c")))
        {
            let Some(formula_node) = cell
                .children()
                .find(|node| node.has_tag_name((MAIN_NS, "f")))
            else {
                continue;
            };
            if let Some(kind @ ("array" | "dataTable")) = formula_node.attribute("t") {
                let kind = if kind == "array" { "数组公式" } else { "模拟运算表" };
                let address = formula_node.attribute("ref").or_else(|| cell.attribute("r")).unwrap_or("?");
                report.skipped.push(format!(
                    "{}!{address} 的{kind}保留原缓存",
                    sheet.name,
                ));
                continue;
            }
            let formula = formula_node.text().unwrap_or_default().trim().to_owned();
            if !has_external_links || !formula.contains('[') {
                continue;
            }
            if formula_node
                .attribute("t")
                .is_some_and(|kind| kind != "normal")
            {
                report.skipped.push(format!(
                    "{}!{}: 组公式不进行单格缓存重算，保留原缓存",
                    sheet.name,
                    cell.attribute("r").unwrap_or("?")
                ));
                continue;
            }
            let reference = cell
                .attribute("r")
                .context("external formula cell has no address")?
                .to_owned();
            let (row, col) = parse_a1_cell(&reference)
                .with_context(|| format!("parse external formula address {reference}"))?;
            formula_cells.push(FormulaCell {
                sheet_index,
                sheet_name: sheet.name.clone(),
                sheet_part: sheet.part.clone(),
                reference,
                row,
                col,
                formula,
            });
        }
    }
    if formula_cells.is_empty() {
        return Ok(report);
    }

    let helper_sheets = package.external_links.clone();
    let mut eligible = Vec::new();
    for cell in formula_cells {
        match rewrite_external_formula(&cell.formula, (cell.row, cell.col), &helper_sheets) {
            Ok((formula, references))
                if references > 0 && !has_unqualified_cell_reference(&formula) =>
            {
                eligible.push((cell, formula));
            }
            Ok(_) => report.skipped.push(format!(
                "{}!{}: 外部公式还有本地单元格/名称依赖，保留原缓存",
                cell.sheet_name, cell.reference
            )),
            Err(error) => report.skipped.push(format!(
                "{}!{}: 外部引用不能从缓存安全映射（{}），保留原缓存",
                cell.sheet_name, cell.reference, error
            )),
        }
    }
    if eligible.is_empty() {
        return Ok(report);
    }

    let scratch = make_calculation_workbook(&package.sheets, &helper_sheets, &eligible)?;
    let mut workbook =
        BetterOffice::open(&scratch).context("open external-link calculation scratch")?;
    let calculation = workbook.recalculate_all(CalculationOptions::default());
    if calculation.budget_exhausted {
        report.skipped.extend(eligible.iter().map(|(cell, _)| {
            format!(
                "{}!{}: BetterOffice 重算预算耗尽，保留原缓存",
                cell.sheet_name, cell.reference
            )
        }));
        return Ok(report);
    }

    let changed = calculation
        .changed
        .iter()
        .map(|address| (address.sheet.0 as usize, address.cell.row, address.cell.col))
        .collect::<BTreeSet<_>>();
    let blocked = calculation
        .cycle_cells
        .iter()
        .chain(calculation.limited_cells.iter())
        .map(|address| (address.sheet.0 as usize, address.cell.row, address.cell.col))
        .collect::<BTreeSet<_>>();
    let scratch_output = workbook
        .save()
        .context("save external-link calculation scratch")?;
    let recalculated_package = PackageView::parse(&scratch_output)?;
    let mut updates: BTreeMap<String, BTreeMap<String, CacheUpdate>> = BTreeMap::new();
    for (cell, _) in eligible {
        let key = (cell.sheet_index, cell.row, cell.col);
        let display = format!("{}!{}", cell.sheet_name, cell.reference);
        if blocked.contains(&key) || !changed.contains(&key) {
            report
                .skipped
                .push(format!("{display}: 计算引擎未给出新结果，保留原缓存"));
            continue;
        }
        let scratch_part = &recalculated_package.sheets[cell.sheet_index].part;
        let cache = read_formula_cache(
            recalculated_package
                .parts
                .get(scratch_part)
                .with_context(|| format!("missing calculated worksheet {scratch_part}"))?,
            &cell.reference,
        )?
        .with_context(|| format!("BetterOffice returned no cache for {display}"))?;
        updates.entry(cell.sheet_part.clone()).or_default().insert(
            cell.reference.clone(),
            CacheUpdate {
                expected_formula: cell.formula.clone(),
                cache,
            },
        );
        report.recalculated.push(display);
    }
    if updates.is_empty() {
        return Ok(report);
    }

    let output = patch_formula_caches(&original, &package.parts, &updates)?;
    publish_recalculated_candidate(path, &original, &output)?;
    Ok(report)
}

fn read_part(archive: &mut ZipArchive<Cursor<&[u8]>>, name: &str) -> Result<Vec<u8>> {
    let mut part = Vec::new();
    archive.by_name(name)?.read_to_end(&mut part)?;
    Ok(part)
}

fn workbook_sheets(workbook_xml: &[u8], rels_xml: &[u8]) -> Result<Vec<SheetPart>> {
    let workbook_doc = Document::parse(std::str::from_utf8(workbook_xml)?)?;
    let rels_doc = Document::parse(std::str::from_utf8(rels_xml)?)?;
    let relationships = rels_doc
        .descendants()
        .filter(|node| node.has_tag_name((PACKAGE_REL_NS, "Relationship")))
        .filter_map(|node| {
            Some((
                node.attribute("Id")?.to_owned(),
                node.attribute("Target")?.to_owned(),
            ))
        })
        .collect::<HashMap<_, _>>();
    let mut sheets = Vec::new();
    for sheet in workbook_doc
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "sheet")))
    {
        let name = sheet
            .attribute("name")
            .context("worksheet is missing its name")?
            .to_owned();
        let relationship_id = sheet
            .attribute((REL_NS, "id"))
            .context("worksheet is missing its relationship id")?;
        let target = relationships
            .get(relationship_id)
            .with_context(|| format!("missing worksheet relationship {relationship_id}"))?;
        let part = normalize_part("xl", target);
        sheets.push(SheetPart { name, part });
    }
    ensure!(!sheets.is_empty(), "XLSX contains no worksheets");
    Ok(sheets)
}

struct PackageView {
    parts: BTreeMap<String, Vec<u8>>,
    sheets: Vec<SheetPart>,
    external_links: HashMap<(usize, String), CachedLinkSheet>,
}

impl PackageView {
    fn parse(bytes: &[u8]) -> Result<Self> {
        let mut archive = ZipArchive::new(Cursor::new(bytes))?;
        let mut parts = BTreeMap::new();
        let mut names = Vec::with_capacity(archive.len());
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index)?;
            let name = entry.name().to_owned();
            let mut content = Vec::new();
            if !entry.is_dir() {
                entry.read_to_end(&mut content)?;
            }
            names.push(name.clone());
            parts.insert(name, content);
        }

        let workbook_xml = parts
            .get("xl/workbook.xml")
            .context("XLSX workbook.xml is missing")?;
        let rels_xml = parts
            .get("xl/_rels/workbook.xml.rels")
            .context("XLSX workbook relationships are missing")?;
        let sheets = workbook_sheets(workbook_xml, rels_xml)?;
        for sheet in &sheets {
            ensure!(parts.contains_key(&sheet.part), "worksheet part {} is missing", sheet.part);
        }

        let mut external_links = HashMap::new();
        let mut external_indexes = names
            .iter()
            .filter_map(|name| parse_external_link_index(name))
            .collect::<Vec<_>>();
        external_indexes.sort_unstable();
        external_indexes.dedup();
        for index in external_indexes {
            let part = format!("xl/externalLinks/externalLink{index}.xml");
            let Some(xml) = parts.get(&part) else {
                continue;
            };
            let document = Document::parse(std::str::from_utf8(xml)?)?;
            let sheet_names = document
                .descendants()
                .filter(|node| node.has_tag_name((MAIN_NS, "sheetName")))
                .filter_map(|node| node.attribute("val").map(str::to_owned))
                .collect::<Vec<_>>();
            for data in document
                .descendants()
                .filter(|node| node.has_tag_name((MAIN_NS, "sheetData")))
            {
                let Some(sheet_id) = data
                    .attribute("sheetId")
                    .and_then(|value| value.parse::<usize>().ok())
                else {
                    continue;
                };
                let Some(sheet_name) = sheet_names.get(sheet_id).cloned() else {
                    continue;
                };
                let helper_name = unique_helper_name(index, sheet_id, &sheets, &external_links);
                let mut cells = BTreeMap::new();
                for cell in data
                    .descendants()
                    .filter(|node| node.has_tag_name((MAIN_NS, "cell")))
                {
                    let Some(address) = cell.attribute("r") else {
                        continue;
                    };
                    let Some(value) = cell
                        .children()
                        .find(|node| node.has_tag_name((MAIN_NS, "v")))
                        .and_then(|node| node.text())
                    else {
                        continue;
                    };
                    let value = match cell.attribute("t").unwrap_or("n") {
                        "str" => ScratchValue::Text(value.to_owned()),
                        "b" => ScratchValue::Bool(matches!(value, "1" | "true")),
                        "n" | "" => match value.parse::<f64>() {
                            Ok(value) if value.is_finite() => ScratchValue::Number(value),
                            _ => continue,
                        },
                        // Error and unsupported cached types must not be
                        // silently converted into numbers or text.
                        _ => continue,
                    };
                    cells.insert(address.to_owned(), value);
                }
                external_links.insert((index, sheet_name), CachedLinkSheet { helper_name, cells });
            }
        }
        Ok(Self {
            parts,
            sheets,
            external_links,
        })
    }
}

fn make_calculation_workbook(
    sheets: &[SheetPart],
    external_links: &HashMap<(usize, String), CachedLinkSheet>,
    formulas: &[(FormulaCell, String)],
) -> Result<Vec<u8>> {
    let mut workbook = Workbook::new();
    for sheet in sheets {
        workbook.add_worksheet().set_name(&sheet.name)?;
    }
    for helper in external_links.values() {
        workbook.add_worksheet().set_name(&helper.helper_name)?;
    }
    for (cell, formula) in formulas {
        let col = u16::try_from(cell.col).context("formula column exceeds XLSX bounds")?;
        workbook
            .worksheet_from_name(&cell.sheet_name)?
            .write_formula(cell.row, col, Formula::new(formula))?;
    }
    for helper in external_links.values() {
        let sheet = workbook.worksheet_from_name(&helper.helper_name)?;
        for (address, value) in &helper.cells {
            let (row, col) = parse_a1_cell(address)?;
            let col = u16::try_from(col).context("external cache column exceeds XLSX bounds")?;
            match value {
                ScratchValue::Number(value) => {
                    sheet.write_number(row, col, *value)?;
                }
                ScratchValue::Text(value) => {
                    sheet.write_string(row, col, value)?;
                }
                ScratchValue::Bool(value) => {
                    sheet.write_boolean(row, col, *value)?;
                }
            }
        }
    }
    workbook.save_to_buffer().map_err(Into::into)
}

fn rewrite_external_formula(
    formula: &str,
    formula_cell: (u32, u32),
    external_links: &HashMap<(usize, String), CachedLinkSheet>,
) -> Result<(String, usize)> {
    let chars = formula.chars().collect::<Vec<_>>();
    let mut output = String::with_capacity(formula.len() + 16);
    let mut index = 0;
    let mut references = 0;
    while index < chars.len() {
        if chars[index] == '"' {
            let start = index;
            index += 1;
            while index < chars.len() {
                if chars[index] == '"' {
                    if chars.get(index + 1) == Some(&'"') {
                        index += 2;
                    } else {
                        index += 1;
                        break;
                    }
                } else {
                    index += 1;
                }
            }
            output.extend(chars[start..index].iter());
            continue;
        }
        if chars[index] == '@' {
            let Some(qualifier) = parse_external_qualifier(&chars, index + 1) else {
                output.push(chars[index]);
                index += 1;
                continue;
            };
            let key = (qualifier.workbook_index, qualifier.sheet_name.clone());
            let helper = external_links.get(&key).with_context(|| {
                format!(
                    "external link {} sheet {:?} has no cached sheet",
                    key.0, key.1
                )
            })?;
            let (address_end, address) = parse_reference_token(&chars, qualifier.end)?;
            let (row, col) = implicit_intersection(&address, formula_cell).with_context(|| {
                format!("cannot safely resolve implicit intersection {address}")
            })?;
            output.push_str(&quote_sheet_name(&helper.helper_name));
            output.push('!');
            output.push_str(&row_col_to_cell(row, col));
            references += 1;
            index = address_end;
            continue;
        }
        if chars[index] == '\'' {
            if let Some(qualifier) = parse_external_qualifier(&chars, index) {
                let key = (qualifier.workbook_index, qualifier.sheet_name.clone());
                let helper = external_links.get(&key).with_context(|| {
                    format!(
                        "external link {} sheet {:?} has no cached sheet",
                        key.0, key.1
                    )
                })?;
                output.push_str(&quote_sheet_name(&helper.helper_name));
                output.push('!');
                references += 1;
                index = qualifier.end;
                continue;
            }
        }
        output.push(chars[index]);
        index += 1;
    }
    Ok((output, references))
}

struct ExternalQualifier {
    workbook_index: usize,
    sheet_name: String,
    end: usize,
}

fn parse_external_qualifier(chars: &[char], start: usize) -> Option<ExternalQualifier> {
    if chars.get(start) == Some(&'\'') {
        let mut index = start + 1;
        let mut raw = String::new();
        while index < chars.len() {
            if chars[index] == '\'' {
                if chars.get(index + 1) == Some(&'\'') {
                    raw.push('\'');
                    index += 2;
                    continue;
                }
                if chars.get(index + 1) == Some(&'!') {
                    return qualifier_parts(&raw, index + 2);
                }
                return None;
            }
            raw.push(chars[index]);
            index += 1;
        }
        None
    } else if chars.get(start) == Some(&'[') {
        let close = chars[start + 1..].iter().position(|value| *value == ']')? + start + 1;
        let bang = chars[close + 1..].iter().position(|value| *value == '!')? + close + 1;
        let raw = chars[start..bang].iter().collect::<String>();
        qualifier_parts(&raw, bang + 1)
    } else {
        None
    }
}

fn qualifier_parts(raw: &str, end: usize) -> Option<ExternalQualifier> {
    let open = raw.find('[')?;
    let close = raw[open + 1..].find(']')? + open + 1;
    let workbook_index = raw[open + 1..close].parse::<usize>().ok()?;
    let sheet_name = raw[close + 1..].to_owned();
    (!sheet_name.is_empty()).then_some(ExternalQualifier {
        workbook_index,
        sheet_name,
        end,
    })
}

fn parse_reference_token(chars: &[char], start: usize) -> Result<(usize, String)> {
    let mut end = start;
    while let Some(value) = chars.get(end) {
        if matches!(
            value,
            ',' | ';'
                | '+'
                | '-'
                | '*'
                | '/'
                | '^'
                | '&'
                | '='
                | '<'
                | '>'
                | '('
                | ')'
                | '%'
                | ' '
                | '\t'
                | '\r'
                | '\n'
        ) {
            break;
        }
        end += 1;
    }
    ensure!(
        end > start,
        "external reference has no cell or range address"
    );
    let address = chars[start..end].iter().collect::<String>();
    let parts = address.split(':').collect::<Vec<_>>();
    ensure!(
        parts.len() <= 2 && parts.iter().all(|part| parse_a1_cell(part).is_ok()),
        "unsupported external reference address {address}"
    );
    Ok((end, address))
}

fn implicit_intersection(address: &str, formula_cell: (u32, u32)) -> Option<(u32, u32)> {
    let mut parts = address.split(':');
    let start = parse_a1_cell(parts.next()?).ok()?;
    let end = parts.next().map(parse_a1_cell).transpose().ok()??;
    if start.0 == end.0 && formula_cell.1 >= start.1 && formula_cell.1 <= end.1 {
        return Some((start.0, formula_cell.1));
    }
    if start.1 == end.1 && formula_cell.0 >= start.0 && formula_cell.0 <= end.0 {
        return Some((formula_cell.0, start.1));
    }
    if formula_cell.0 >= start.0
        && formula_cell.0 <= end.0
        && formula_cell.1 >= start.1
        && formula_cell.1 <= end.1
    {
        return Some(formula_cell);
    }
    (start == end).then_some(start)
}

fn has_unqualified_cell_reference(formula: &str) -> bool {
    let chars = formula.chars().collect::<Vec<_>>();
    let mut index = 0;
    let mut in_string = false;
    while index < chars.len() {
        if chars[index] == '"' {
            if in_string && chars.get(index + 1) == Some(&'"') {
                index += 2;
                continue;
            }
            in_string = !in_string;
            index += 1;
            continue;
        }
        if in_string {
            index += 1;
            continue;
        }
        if chars[index] == '\'' {
            if let Some(end) = chars[index..].iter().position(|value| *value == '!') {
                index += end + 1;
                while let Some(value) = chars.get(index) {
                    if matches!(
                        value,
                        ',' | ';'
                            | '+'
                            | '-'
                            | '*'
                            | '/'
                            | '^'
                            | '&'
                            | '='
                            | '<'
                            | '>'
                            | '('
                            | ')'
                            | '%'
                            | ' '
                    ) {
                        break;
                    }
                    index += 1;
                }
                continue;
            }
        }
        let boundary = index == 0 || !chars[index - 1].is_ascii_alphanumeric();
        if boundary && (chars[index].is_ascii_alphabetic() || chars[index] == '_') {
            let mut end = index + 1;
            while chars
                .get(end)
                .is_some_and(|value| value.is_ascii_alphanumeric() || matches!(value, '_' | '.'))
            {
                end += 1;
            }
            if chars.get(end) == Some(&'!') {
                index = end + 1;
                while let Some(value) = chars.get(index) {
                    if matches!(
                        value,
                        ',' | ';'
                            | '+'
                            | '-'
                            | '*'
                            | '/'
                            | '^'
                            | '&'
                            | '='
                            | '<'
                            | '>'
                            | '('
                            | ')'
                            | '%'
                            | ' '
                    ) {
                        break;
                    }
                    index += 1;
                }
                continue;
            }
        }
        if boundary && (chars[index] == '$' || chars[index].is_ascii_alphabetic()) {
            let mut end = index;
            while chars.get(end) == Some(&'$') {
                end += 1;
            }
            while chars.get(end).is_some_and(char::is_ascii_alphabetic) {
                end += 1;
            }
            while chars.get(end) == Some(&'$') {
                end += 1;
            }
            let row_start = end;
            while chars.get(end).is_some_and(char::is_ascii_digit) {
                end += 1;
            }
            if end > row_start
                && chars
                    .get(end)
                    .is_none_or(|value| !value.is_ascii_alphanumeric())
            {
                if index == 0 || !matches!(chars[index - 1], '!' | ':') {
                    return true;
                }
            }
        }
        index += 1;
    }
    false
}

fn read_formula_cache(xml: &[u8], reference: &str) -> Result<Option<FormulaCache>> {
    let document = Document::parse(std::str::from_utf8(xml)?)?;
    let Some(cell) = document
        .descendants()
        .filter(|node| node.has_tag_name((MAIN_NS, "c")))
        .find(|node| node.attribute("r") == Some(reference))
    else {
        return Ok(None);
    };
    if !cell
        .children()
        .any(|node| node.has_tag_name((MAIN_NS, "f")))
    {
        return Ok(None);
    }
    let Some(value) = cell
        .children()
        .find(|node| node.has_tag_name((MAIN_NS, "v")))
        .and_then(|node| node.text())
    else {
        return Ok(None);
    };
    Ok(Some(FormulaCache {
        cell_type: cell.attribute("t").map(str::to_owned),
        value: value.to_owned(),
    }))
}

fn patch_formula_caches(
    original: &[u8],
    parts: &BTreeMap<String, Vec<u8>>,
    updates: &BTreeMap<String, BTreeMap<String, CacheUpdate>>,
) -> Result<Vec<u8>> {
    let mut patched_parts = BTreeMap::new();
    for (part, cells) in updates {
        let xml = parts
            .get(part)
            .with_context(|| format!("missing formula worksheet {part}"))?;
        patched_parts.insert(part.clone(), patch_worksheet_formula_caches(xml, cells)?);
    }
    replace_worksheet_parts(original, &patched_parts)
}

fn replace_worksheet_parts(
    original: &[u8],
    patched_parts: &BTreeMap<String, Vec<u8>>,
) -> Result<Vec<u8>> {
    let mut archive = ZipArchive::new(Cursor::new(original))?;
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let entry = archive.by_index(index)?;
        if let Some(patched) = patched_parts.get(entry.name()) {
            let options =
                SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
            output.start_file(entry.name(), options)?;
            output.write_all(patched)?;
        } else {
            output.raw_copy_file(entry)?;
        }
    }
    Ok(output.finish()?.into_inner())
}

fn patch_worksheet_formula_caches(
    xml: &[u8],
    updates: &BTreeMap<String, CacheUpdate>,
) -> Result<Vec<u8>> {
    let xml = std::str::from_utf8(xml)?;
    let document = Document::parse(xml)?;
    let mut cells = HashMap::new();
    for cell in document.descendants().filter(|node| node.has_tag_name((MAIN_NS, "c"))) {
        if let Some(reference) = cell.attribute("r").filter(|r| updates.contains_key(*r)) {
            ensure!(cells.insert(reference, cell).is_none(), "duplicate cell address {reference}");
        }
    }
    let mut edits = Vec::<(std::ops::Range<usize>, String)>::new();
    for (reference, update) in updates {
        let cell = cells.get(reference.as_str())
            .with_context(|| format!("formula cell {reference} disappeared"))?;
        let formula = cell
            .children()
            .find(|node| node.has_tag_name((MAIN_NS, "f")))
            .and_then(|node| node.text())
            .unwrap_or_default();
        ensure!(
            formula == update.expected_formula,
            "formula changed before cache update at {reference}"
        );
        let cell_range = cell.range();
        let cell_xml = &xml[cell_range.clone()];
        let start_end = cell_xml
            .find('>')
            .context("malformed worksheet cell start tag")?
            + 1;
        let start_range = cell_range.start..cell_range.start + start_end;
        let start_tag =
            set_type_attribute(&xml[start_range.clone()], update.cache.cell_type.as_deref());
        edits.push((start_range, start_tag));
        let value_xml = format!("<v>{}</v>", escape_xml_text(&update.cache.value));
        if let Some(value_node) = cell
            .children()
            .find(|node| node.has_tag_name((MAIN_NS, "v")))
        {
            edits.push((value_node.range(), value_xml));
        } else {
            let close_offset = cell_xml
                .rfind("</")
                .context("formula cell has no closing tag")?;
            let insert_at = cell_range.start + close_offset;
            edits.push((insert_at..insert_at, value_xml));
        }
    }
    edits.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
    let mut patched = xml.to_owned();
    for (range, replacement) in edits {
        patched.replace_range(range, &replacement);
    }
    Document::parse(&patched)?;
    Ok(patched.into_bytes())
}

fn set_type_attribute(start_tag: &str, cell_type: Option<&str>) -> String {
    let body = start_tag.strip_suffix('>').unwrap_or(start_tag);
    let mut parts = body
        .split_whitespace()
        .filter(|part| !part.starts_with("t="))
        .map(str::to_owned)
        .collect::<Vec<_>>();
    if let Some(cell_type) = cell_type {
        parts.push(format!("t=\"{}\"", escape_xml_attr(cell_type)));
    }
    format!("{}>", parts.join(" "))
}

fn publish_recalculated_candidate(path: &Path, original: &[u8], output: &[u8]) -> Result<()> {
    use crate::file_commit::{replace_target_from_candidate, sha256_file};

    let expected = format!("{:x}", Sha256::digest(original));
    let parent = path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or(Path::new("."));
    let extension = path
        .extension()
        .and_then(|value| value.to_str())
        .unwrap_or("xlsx");
    let stem = path
        .file_stem()
        .and_then(|value| value.to_str())
        .unwrap_or("workbook");
    let mut candidate = None;
    for attempt in 0..100u32 {
        let nonce = SystemTime::now().duration_since(UNIX_EPOCH)?.as_nanos();
        let candidate_path = parent.join(format!(
            ".{stem}.cache-refresh-{}-{nonce}-{attempt}.{extension}",
            std::process::id()
        ));
        match OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&candidate_path)
        {
            Ok(mut file) => {
                file.write_all(output)?;
                file.sync_all()?;
                candidate = Some(candidate_path);
                break;
            }
            Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(error).context("create external formula cache candidate"),
        }
    }
    let candidate = candidate.context("could not allocate external formula cache candidate")?;
    let result = (|| {
        let _: ZipArchive<File> = ZipArchive::new(File::open(&candidate)?)?;
        ensure!(
            sha256_file(path)? == expected,
            "converted workbook changed during formula recalculation"
        );
        replace_target_from_candidate(&candidate, path, &expected)?;
        Ok(())
    })();
    let cleanup = fs::remove_file(&candidate);
    match result {
        Ok(()) => cleanup.context("remove temporary formula cache candidate")?,
        Err(error) => {
            let _ = cleanup;
            return Err(error);
        }
    }
    Ok(())
}

fn parse_external_link_index(name: &str) -> Option<usize> {
    let number = name
        .strip_prefix("xl/externalLinks/externalLink")?
        .strip_suffix(".xml")?;
    if number.contains('/') {
        return None;
    }
    number.parse().ok()
}

fn unique_helper_name(
    link_index: usize,
    sheet_index: usize,
    sheets: &[SheetPart],
    existing: &HashMap<(usize, String), CachedLinkSheet>,
) -> String {
    let base = format!("__rt_ext_{link_index}_{sheet_index}");
    let mut name = base.clone();
    let mut suffix = 0;
    while sheets
        .iter()
        .any(|sheet| sheet.name.eq_ignore_ascii_case(&name))
        || existing
            .values()
            .any(|sheet| sheet.helper_name.eq_ignore_ascii_case(&name))
    {
        suffix += 1;
        name = format!("{base}_{suffix}");
    }
    name
}

fn normalize_part(base: &str, target: &str) -> String {
    let combined = if target.starts_with('/') {
        target.trim_start_matches('/').to_owned()
    } else {
        format!("{base}/{target}")
    };
    let mut parts = Vec::new();
    for part in combined.split('/') {
        match part {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            _ => parts.push(part),
        }
    }
    parts.join("/")
}

fn parse_a1_cell(reference: &str) -> Result<(u32, u32)> {
    let reference = reference.replace('$', "");
    let mut letters = 0u32;
    let mut index = 0;
    for byte in reference.bytes() {
        if byte.is_ascii_alphabetic() {
            letters = letters
                .checked_mul(26)
                .and_then(|value| {
                    value.checked_add(u32::from(byte.to_ascii_uppercase() - b'A' + 1))
                })
                .context("A1 column overflow")?;
            index += 1;
        } else {
            break;
        }
    }
    ensure!(index > 0, "invalid A1 cell reference {reference}");
    let row = reference[index..]
        .parse::<u32>()
        .context("invalid A1 row")?;
    ensure!(row > 0, "A1 rows are one-based");
    Ok((row - 1, letters - 1))
}

fn row_col_to_cell(row: u32, col: u32) -> String {
    let mut value = col + 1;
    let mut letters = Vec::new();
    while value > 0 {
        let rem = (value - 1) % 26;
        letters.push((b'A' + rem as u8) as char);
        value = (value - 1) / 26;
    }
    letters.reverse();
    format!("{}{}", letters.iter().collect::<String>(), row + 1)
}

fn escape_xml_text(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn escape_xml_attr(value: &str) -> String {
    escape_xml_text(value).replace('"', "&quot;")
}

#[cfg(test)]
mod tests {
    use super::{
        CachedLinkSheet, PackageView, ScratchValue, has_unqualified_cell_reference,
        implicit_intersection, parse_a1_cell, read_formula_cache,
        recalculate_external_formula_caches, rewrite_external_formula,
    };
    use anyhow::Context;
    use std::collections::HashMap;

    #[test]
    fn formula_coverage_rejects_a_saved_number_in_place_of_a_formula() -> anyhow::Result<()> {
        use super::verify_converted_formula_cells;
        use crate::conversion_engine::{TempDirGuard, unique_temp_dir};
        use rust_xlsxwriter::{Formula, Workbook};
        use std::{fs, path::Path};

        let scratch = TempDirGuard(unique_temp_dir(&std::env::temp_dir().canonicalize()?)?);
        let source = scratch.0.join("source.xls");
        fs::copy(
            Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/sheet_rename/com_input.xls"),
            &source,
        )?;
        let candidate = scratch.0.join("result.xlsx");
        let mut workbook = Workbook::new();
        workbook.add_worksheet().set_name("人民币")?;
        let sheet = workbook.add_worksheet().set_name("外币")?;
        sheet.write_number(0, 0, 2)?;
        sheet.write_formula(1, 0, Formula::new("1+1").set_result("2"))?;
        workbook.save(&candidate)?;
        let error = verify_converted_formula_cells(&source, &candidate).unwrap_err();
        assert!(error.to_string().contains("外币!A1"), "{error:#}");
        let loss = crate::conversion::FormulaLoss::from_error(&error).context("missing formula loss details")?;
        assert_eq!((loss.missing, loss.cache_only), (1, 1));

        workbook
            .worksheet_from_name("外币")?
            .write_formula(0, 0, Formula::new("1+1").set_result("2"))?;
        workbook.save(&candidate)?;
        assert_eq!(verify_converted_formula_cells(&source, &candidate)?, 1);
        Ok(())
    }

    #[test]
    fn pure_rust_reports_group_cache_without_external_links() -> anyhow::Result<()> {
        use crate::conversion_engine::{TempDirGuard, unique_temp_dir};
        use rust_xlsxwriter::{Formula, Workbook};

        let scratch = TempDirGuard(unique_temp_dir(&std::env::temp_dir().canonicalize()?)?);
        let candidate = scratch.0.join("array.xlsx");
        let mut workbook = Workbook::new();
        workbook.add_worksheet().write_array_formula(
            1, 1, 3, 1, Formula::new("A2:A4*2").set_result("0"),
        )?;
        workbook.save(&candidate)?;
        let report = recalculate_external_formula_caches(&candidate)?;
        assert!(report.recalculated.is_empty());
        assert_eq!(report.skipped, ["Sheet1!B2:B4 的数组公式保留原缓存"]);
        Ok(())
    }

    #[test]
    fn legacy_iferror_requires_the_same_source_arguments() {
        use super::verified_legacy_iferror;

        let legacy = r#"User(_xlfn.IFERROR,(C5-B5)/B5,"")"#;
        let decoded = r#"IFERROR((C5-B5)/B5,"")"#;
        assert_eq!(verified_legacy_iferror(legacy, decoded), Some(decoded));
        assert_eq!(
            verified_legacy_iferror(legacy, r#"IFERROR((C6-B6)/B6,"")"#),
            None
        );
        assert_eq!(verified_legacy_iferror("User(Custom,A1,0)", "IFERROR(A1,0)"), None);
    }

    #[test]
    fn refuses_unresolved_future_calls_without_treating_literals_as_calls() {
        use super::has_unresolved_future_function;

        assert!(has_unresolved_future_function("User(_xlfn.IFNA,A1,0)"));
        assert!(has_unresolved_future_function("IFERROR(User(_xlfn.XLOOKUP,A1),0)"));
        assert!(!has_unresolved_future_function(r#"IF(A1,"""User(_xlfn.IFNA,A1,0)""",_xlfn.IFNA(A1,0))"#));
        assert!(!has_unresolved_future_function("MyUser(_xlfn.IFNA,A1,0)"));
    }

    #[test]
    fn converted_formula_caches_prefer_aspose_and_fall_back_without_losing_the_candidate()
    -> anyhow::Result<()> {
        use super::{recalculate_converted_formula_caches, read_formula_cache, read_part};
        use crate::conversion_engine::{TempDirGuard, unique_temp_dir};
        use rust_xlsxwriter::{Formula, Workbook};
        use std::{fs, io::Cursor};
        use zip::ZipArchive;

        let scratch = TempDirGuard(unique_temp_dir(&std::env::temp_dir().canonicalize()?)?);
        let vba = b"inert VBA part for verifying unchanged package bytes";
        let vba_path = scratch.0.join("project.bin");
        fs::write(&vba_path, vba)?;
        for (name, formula, expected_engine, expected_cache) in [
            ("aspose.xlsx", "=SUM(A1:A2)", Some("aspose-rust"), "15"),
            ("aspose.xlsm", "=SUM(A1:A2)", Some("aspose-rust"), "15"),
            ("fallback.xlsx", "=RANK(A1,A1:A2,0)", Some("betteroffice"), "2"),
            ("retain.xlsx", "=RUSTTOOLS_UNKNOWN_FUNCTION(A1)", None, "777"),
        ] {
            let path = scratch.0.join(name);
            let mut workbook = Workbook::new();
            if name.ends_with(".xlsm") {
                workbook.add_vba_project(&vba_path)?;
            }
            let sheet = workbook.add_worksheet();
            sheet.write_number(0, 0, 7)?.write_number(1, 0, 8)?;
            sheet.write_formula(0, 1, Formula::new(formula).set_result("777"))?;
            workbook.save(&path)?;
            let original = fs::read(&path)?;
            let result = recalculate_converted_formula_caches(&path);
            let output = fs::read(&path)?;
            if let Some(engine) = expected_engine {
                let report = result?;
                assert_eq!(report.engine, engine);
                assert_eq!(report.updated_caches, 1);
                assert_eq!(report.fallback_reason.is_some(), engine == "betteroffice");
            } else {
                assert!(result.is_err());
                assert_eq!(output, original);
            }
            let mut zip = ZipArchive::new(Cursor::new(output.as_slice()))?;
            if name.ends_with(".xlsm") {
                assert_eq!(read_part(&mut zip, "xl/vbaProject.bin")?, vba);
            }
            let xml = read_part(&mut zip, "xl/worksheets/sheet1.xml")?;
            assert_eq!(read_formula_cache(&xml, "B1")?.unwrap().value, expected_cache);
            assert!(std::str::from_utf8(&xml)?.contains(&format!("<f>{}</f>", &formula[1..])));
        }
        Ok(())
    }

    fn links() -> HashMap<(usize, String), CachedLinkSheet> {
        HashMap::from([(
            (1, "O'Brien data".to_owned()),
            CachedLinkSheet {
                helper_name: "__rt_ext_1_0".to_owned(),
                cells: HashMap::<String, ScratchValue>::new().into_iter().collect(),
            },
        )])
    }

    #[test]
    fn rewrites_external_scalar_formula_without_changing_its_meaning() {
        let (formula, count) =
            rewrite_external_formula("'[1]O''Brien data'!$A$1+2", (0, 0), &links()).unwrap();
        assert_eq!(formula, "__rt_ext_1_0!$A$1+2");
        assert_eq!(count, 1);
        assert!(!has_unqualified_cell_reference(&formula));
    }

    #[test]
    fn maps_implicit_intersection_to_the_formula_cell_column() {
        let (formula, count) =
            rewrite_external_formula("SUM(@'[1]O''Brien data'!$A$1:B1)", (1, 0), &links()).unwrap();
        assert_eq!(formula, "SUM(__rt_ext_1_0!A1)");
        assert_eq!(count, 1);
        assert!(!has_unqualified_cell_reference(&formula));
    }

    #[test]
    fn refuses_implicit_intersection_without_a_proven_intersection() {
        assert_eq!(implicit_intersection("A1:B1", (1, 2)), None);
        assert_eq!(parse_a1_cell("$Z$10").unwrap(), (9, 25));
    }

    #[test]
    #[ignore = "manual E02 verification: set RUSTTOOLS_XLS_E02_RECALC_INPUT to an isolated converted fixture copy"]
    fn recalculates_e02_external_formula_caches_without_rewriting_formulas() -> anyhow::Result<()> {
        let path = std::env::var_os("RUSTTOOLS_XLS_E02_RECALC_INPUT")
            .context("set RUSTTOOLS_XLS_E02_RECALC_INPUT to an isolated XLSX copy")?;
        let path = std::path::PathBuf::from(path);
        let before = std::fs::read(&path)?;
        let before_package = PackageView::parse(&before)?;
        let report = recalculate_external_formula_caches(&path)?;
        let after = std::fs::read(&path)?;
        let after_package = PackageView::parse(&after)?;
        assert_eq!(
            report.recalculated,
            ["Local!A1".to_owned(), "Local!A2".to_owned()]
        );
        assert!(report.skipped.is_empty(), "{:?}", report.skipped);
        for address in ["A1", "A2"] {
            let before_cell = formula_cell(&before_package, "Local", address)?;
            let after_cell = formula_cell(&after_package, "Local", address)?;
            assert_eq!(before_cell.0, after_cell.0, "formula text at {address}");
            assert_eq!(
                after_cell.1.value,
                if address == "A1" { "101.5" } else { "99.5" }
            );
        }
        let target_sheet = after_package
            .sheets
            .iter()
            .find(|sheet| sheet.name == "Local")
            .context("Local sheet missing")?;
        for (name, part) in &before_package.parts {
            if name != &target_sheet.part {
                assert_eq!(part, &after_package.parts[name], "package part {name}");
            }
        }
        Ok(())
    }

    fn formula_cell(
        package: &PackageView,
        sheet_name: &str,
        address: &str,
    ) -> anyhow::Result<(String, super::FormulaCache)> {
        let sheet = package
            .sheets
            .iter()
            .find(|sheet| sheet.name == sheet_name)
            .context("worksheet missing")?;
        let xml = package
            .parts
            .get(&sheet.part)
            .context("worksheet XML missing")?;
        let document = roxmltree::Document::parse(std::str::from_utf8(xml)?)?;
        let cell = document
            .descendants()
            .filter(|node| node.has_tag_name((super::MAIN_NS, "c")))
            .find(|node| node.attribute("r") == Some(address))
            .context("formula cell missing")?;
        let formula = cell
            .children()
            .find(|node| node.has_tag_name((super::MAIN_NS, "f")))
            .and_then(|node| node.text())
            .context("formula text missing")?
            .to_owned();
        let cache = read_formula_cache(xml, address)?.context("formula cache missing")?;
        Ok((formula, cache))
    }
}
