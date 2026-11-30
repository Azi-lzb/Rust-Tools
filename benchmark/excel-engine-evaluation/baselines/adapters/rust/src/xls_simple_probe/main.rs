use std::{env, path::Path};

fn main() {
    let args = env::args_os().skip(1).collect::<Vec<_>>();
    let [command, input, output] = args.as_slice() else {
        eprintln!(
            "usage: xls_simple_probe convert|convert-extended INPUT.xls OUTPUT.xlsx|OUTPUT.xlsm"
        );
        std::process::exit(2);
    };
    let result = if command == "convert" {
        excel_xls_simple::convert_file(Path::new(input), Path::new(output))
    } else if command == "convert-extended" {
        excel_xls_simple::convert_extended_file(Path::new(input), Path::new(output))
    } else {
        eprintln!("expected convert or convert-extended command");
        std::process::exit(2);
    };
    match result {
        Ok(warnings) => {
            println!(
                "Saved {} (source caches retained)",
                Path::new(output).display()
            );
            for warning in warnings {
                eprintln!("Warning: {warning}");
            }
        }
        Err(error) => {
            eprintln!("{error:#}");
            std::process::exit(1);
        }
    }
}
