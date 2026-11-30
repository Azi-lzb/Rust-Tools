use calamine::{open_workbook, CellErrorType, Data, Reader, Xls, Xlsx};
use std::path::PathBuf;

#[test]
#[ignore = "requires typed.xls and typed.xlsx from xls_simple_probe_cases.py"]
fn calamine_reads_converted_formula_caches_without_opening_excel() {
    let fixture = PathBuf::from(
        std::env::var_os("RUSTTOOLS_XLS_CACHE_CASES").expect("set the generated fixture directory"),
    );
    let mut source: Xls<_> = open_workbook(fixture.join("typed.xls")).unwrap();
    let mut output: Xlsx<_> = open_workbook(fixture.join("typed.xlsx")).unwrap();
    let source = source.worksheet_range("Typed").unwrap();
    let output = output.worksheet_range("Typed").unwrap();
    for (row, expected) in [
        (1, Data::String("001".into())),
        (2, Data::Float(901.0)),
        (3, Data::String("TRUE".into())),
        (4, Data::Bool(true)),
        (5, Data::String("#N/A".into())),
        (6, Data::Error(CellErrorType::Div0)),
        (7, Data::String(String::new())),
        (9, Data::String(" &<中文> ".into())),
        (10, Data::Float(0.0)),
        (11, Data::Error(CellErrorType::GettingData)),
    ] {
        assert_eq!(source.get_value((row, 1)), Some(&expected));
        assert_eq!(output.get_value((row, 1)), Some(&expected));
    }
    assert_eq!(source.get_value((8, 2)), output.get_value((8, 2)));
    assert_eq!(source.get_value((9, 2)), output.get_value((9, 2)));
}

#[test]
#[ignore = "requires final Rust and Excel COM outputs from the frozen E02 fixture"]
fn calamine_reads_raw_external_formula_caches_before_excel_recalculation() {
    let rust_path = std::env::var_os("RUSTTOOLS_XLS_E02_RUST_OUTPUT")
        .expect("set RUSTTOOLS_XLS_E02_RUST_OUTPUT");
    let com_path =
        std::env::var_os("RUSTTOOLS_XLS_E02_COM_OUTPUT").expect("set RUSTTOOLS_XLS_E02_COM_OUTPUT");

    let mut rust: Xlsx<_> = open_workbook(rust_path).unwrap();
    let mut com: Xlsx<_> = open_workbook(com_path).unwrap();
    let rust = rust.worksheet_range("Local").unwrap();
    let com = com.worksheet_range("Local").unwrap();
    let rust_values = [rust.get_value((0, 0)), rust.get_value((1, 0))];
    let com_values = [com.get_value((0, 0)), com.get_value((1, 0))];

    assert_eq!(
        rust_values,
        [Some(&Data::Float(901.0)), Some(&Data::Float(902.0))]
    );
    assert_eq!(
        com_values,
        [Some(&Data::Float(101.5)), Some(&Data::Float(99.5))]
    );
    println!("Calamine raw caches: Rust={rust_values:?}; Excel COM SaveAs={com_values:?}");
}
