use super::package::{self, Cache, CellPatch, SHEET_NS};
use anyhow::{Context, Result};
use betteroffice_xlsx::{CalculationOptions, Workbook as BetterOffice};
use calamine::{Data, Reader, Xlsx};
use roxmltree::Document;
use rust_xlsxwriter::{CalculationMode, Format, Formula, Workbook};
use std::collections::BTreeMap;
use std::io::{Cursor, Read};
use zip::ZipArchive;

const CALC_PART: &str = "xl/worksheets/sheet1.xml";
const SUMIF: &str = "SUMIF(Data!A2:A4,\"alpha\",Data!B2:B4)";

#[test]
fn betteroffice_fills_only_missing_cache() -> Result<()> {
    let mut fixture = Workbook::new();
    fixture.set_calculation_mode(CalculationMode::Manual);
    let calc = fixture.add_worksheet().set_name("Calc")?;
    calc.merge_range(0, 0, 0, 1, "title", &Format::new())?;
    calc.write_formula(1, 1, SUMIF)?;
    calc.write_formula(2, 1, Formula::new("1+2").set_result("901"))?;
    let data = fixture.add_worksheet().set_name("Data")?;
    for (row, name, quantity) in [(1, "alpha", 2), (2, "beta", 4), (3, "alpha", 6)] {
        data.write_string(row, 0, name)?;
        data.write_number(row, 1, quantity)?;
    }
    let input = change_cache(&fixture.save_to_buffer()?, None)?;
    let before = sheet_xml(&input)?;
    let document = Document::parse(&before)?;
    let target = package::cell_nodes(&document)
        .find(|node| node.attribute("r") == Some("B2"))
        .context("missing synthetic target")?;
    assert!(target
        .children()
        .all(|node| !node.has_tag_name((SHEET_NS, "v"))));
    assert_eq!(value(&input, (2, 1))?, Data::Float(901.0));

    let options = CalculationOptions::default();
    let open_only = BetterOffice::open_recalculated(&input, options)?;
    assert_eq!(
        open_only.save()?,
        input,
        "recalculation at open does not persist"
    );

    let mut betteroffice = BetterOffice::open(&input)?;
    let result = betteroffice.recalculate_all(options);
    assert!(
        !result.budget_exhausted
            && result.cycle_cells.is_empty()
            && result.limited_cells.is_empty()
    );
    let calculated = betteroffice.save()?;
    let computed = value(&calculated, (1, 1))?;
    assert_eq!(computed, Data::Float(8.0));
    assert_eq!(
        value(&calculated, (2, 1))?,
        Data::Float(3.0),
        "scratch recalculation changes existing caches"
    );

    // Project just the requested missing value back into the source package.
    let filled = change_cache(&input, Some(Cache::from_xls(&computed)?))?;
    assert_eq!(value(&filled, (1, 1))?, Data::Float(8.0));
    assert_eq!(value(&filled, (2, 1))?, Data::Float(901.0));
    let before_parts = zip_parts(&input)?;
    let after_parts = zip_parts(&filled)?;
    assert!(before_parts.keys().eq(after_parts.keys()));
    for (name, bytes) in &before_parts {
        if name != CALC_PART {
            assert_eq!(bytes, &after_parts[name], "{name}");
        }
    }
    let expected = format!(
        "{}<v>8</v></c>",
        &before[target.range()][..target.range().len() - 4]
    );
    assert_eq!(
        sheet_xml(&filled)?,
        before.replacen(&before[target.range()], &expected, 1)
    );
    eprintln!(
        "BetterOffice SUMIF B2: missing -> 8. Existing B3 preserved: 901 (scratch value: 3)."
    );
    Ok(())
}

#[test]
#[ignore = "diagnostic: set RUSTTOOLS_XLS_E02_RUST_OUTPUT to an isolated converted XLSX"]
fn betteroffice_external_formula_cache_recalc_diagnostic() -> Result<()> {
    let path = std::env::var_os("RUSTTOOLS_XLS_E02_RUST_OUTPUT")
        .context("set RUSTTOOLS_XLS_E02_RUST_OUTPUT to an isolated converted XLSX")?;
    let source = std::fs::read(path)?;
    let before = [
        value_in_sheet(&source, "Local", (0, 0))?,
        value_in_sheet(&source, "Local", (1, 0))?,
    ];

    let mut workbook = BetterOffice::open(&source)?;
    let result = workbook.recalculate_all(CalculationOptions::default());
    let calculated = workbook.save()?;
    let after = [
        value_in_sheet(&calculated, "Local", (0, 0))?,
        value_in_sheet(&calculated, "Local", (1, 0))?,
    ];

    println!(
        "BetterOffice external formula cache diagnostic: before={before:?}; after={after:?}; changed={}; cycles={}; limited={}; budget_exhausted={}",
        result.changed.len(),
        result.cycle_cells.len(),
        result.limited_cells.len(),
        result.budget_exhausted,
    );
    assert_eq!(before.len(), after.len());
    Ok(())
}

#[test]
fn betteroffice_recalculates_materialized_external_link_cache() -> Result<()> {
    // The converter retains the external link's cached cells in OOXML. Test
    // whether feeding those values to a temporary local sheet lets the
    // existing Rust calculation engine refresh formulas without COM.
    let mut fixture = Workbook::new();
    fixture.set_calculation_mode(CalculationMode::Automatic);
    let local = fixture.add_worksheet().set_name("Local")?;
    local.write_formula(
        0,
        0,
        Formula::new("'ExternalCache'!$A$1+2").set_result("901"),
    )?;
    local.write_formula(
        1,
        0,
        Formula::new("SUM('ExternalCache'!$A$1)").set_result("902"),
    )?;
    let external = fixture.add_worksheet().set_name("ExternalCache")?;
    external.write_number(0, 0, 99.5)?;
    external.write_string(0, 1, "001")?;

    let input = fixture.save_to_buffer()?;
    let mut betteroffice = BetterOffice::open(&input)?;
    let result = betteroffice.recalculate_all(CalculationOptions::default());
    let calculated = betteroffice.save()?;
    let after = [
        value_in_sheet(&calculated, "Local", (0, 0))?,
        value_in_sheet(&calculated, "Local", (1, 0))?,
    ];
    println!(
        "BetterOffice materialized external-cache diagnostic: values={after:?}; changed={}; cycles={}; limited={}; budget_exhausted={}",
        result.changed.len(),
        result.cycle_cells.len(),
        result.limited_cells.len(),
        result.budget_exhausted,
    );
    assert_eq!(after, [Data::Float(101.5), Data::Float(99.5)]);
    Ok(())
}

fn change_cache(bytes: &[u8], cache: Option<Cache>) -> Result<Vec<u8>> {
    package::patch(
        bytes,
        BTreeMap::from([(
            CALC_PART.to_owned(),
            BTreeMap::from([(
                "B2".to_owned(),
                CellPatch::Formula {
                    text: SUMIF.to_owned(),
                    cache,
                },
            )]),
        )]),
        &[],
        &[],
        &super::ooxml_links::PackageLinks::default(),
        &[],
        false,
        None,
        &Default::default(),
        &Default::default(),
        None,
        false,
        &Default::default(),
        Default::default(),
        &mut Vec::new(),
    )
}

fn value(bytes: &[u8], position: (u32, u32)) -> Result<Data> {
    value_in_sheet(bytes, "Calc", position)
}

fn value_in_sheet(bytes: &[u8], sheet: &str, position: (u32, u32)) -> Result<Data> {
    let mut workbook = Xlsx::new(Cursor::new(bytes))?;
    workbook
        .worksheet_range(sheet)?
        .get_value(position)
        .cloned()
        .context("missing saved value")
}

fn sheet_xml(bytes: &[u8]) -> Result<String> {
    let mut zip = ZipArchive::new(Cursor::new(bytes))?;
    let mut xml = String::new();
    zip.by_name(CALC_PART)?.read_to_string(&mut xml)?;
    Ok(xml)
}

fn zip_parts(bytes: &[u8]) -> Result<BTreeMap<String, Vec<u8>>> {
    let mut zip = ZipArchive::new(Cursor::new(bytes))?;
    let mut parts = BTreeMap::new();
    for index in 0..zip.len() {
        let mut part = zip.by_index(index)?;
        let mut data = Vec::new();
        part.read_to_end(&mut data)?;
        parts.insert(part.name().to_owned(), data);
    }
    Ok(parts)
}
