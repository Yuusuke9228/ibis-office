// SPDX-License-Identifier: AGPL-3.0-only

#[cfg(windows)]
fn main() -> Result<(), Box<dyn std::error::Error>> {
    use ibis_office_xlsx::vba_com_server::{read_active_cell, serve};
    let args: Vec<_> = std::env::args_os().skip(1).collect();
    match args.as_slice() {
        [command, path] if command == "serve" => serve(std::path::Path::new(path)),
        [command, sheet, row, column] if command == "read" => {
            let number = |value: &std::ffi::OsStr| {
                value
                    .to_str()
                    .and_then(|value| value.parse::<i32>().ok())
                    .ok_or("Expected an integer index")
            };
            let value = read_active_cell(number(sheet)?, number(row)?, number(column)?)?;
            println!("{value:?}");
            Ok(())
        }
        _ => {
            Err("Usage: ibis-office-com serve FILE | ibis-office-com read SHEET ROW COLUMN".into())
        }
    }
}

#[cfg(not(windows))]
fn main() -> std::process::ExitCode {
    eprintln!("ibis-office-com requires Windows.");
    std::process::ExitCode::FAILURE
}
