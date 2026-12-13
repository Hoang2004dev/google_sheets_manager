use calamine::{open_workbook, Reader, Sheet, SheetType, SheetVisible, Xls, Xlsx};
use std::{error::Error, io, path::Path};

fn visible_names(sheets: &[Sheet]) -> Vec<String> {
    sheets
        .iter()
        .filter(|sheet| sheet.visible == SheetVisible::Visible && sheet.typ == SheetType::WorkSheet)
        .map(|sheet| sheet.name.clone())
        .collect()
}

fn read_names(path: &Path) -> Option<Vec<String>> {
    match path.extension()?.to_str()?.to_ascii_lowercase().as_str() {
        "xls" => {
            let workbook: Xls<_> = open_workbook(path).ok()?;
            Some(visible_names(workbook.sheets_metadata()))
        }
        "xlsx" | "xlsm" => {
            let workbook: Xlsx<_> = open_workbook(path).ok()?;
            Some(visible_names(workbook.sheets_metadata()))
        }
        _ => None,
    }
}

fn main() -> Result<(), Box<dyn Error>> {
    let paths: Vec<String> = serde_json::from_reader(io::stdin().lock())?;
    let names: Vec<_> = paths
        .iter()
        .map(|path| read_names(Path::new(path)))
        .collect();
    serde_json::to_writer(io::stdout().lock(), &names)?;
    Ok(())
}
