use std::fs;
use std::path::PathBuf;

use excel_learning_agent_lib::workbook::{
    CalamineWorkbookReader, ColumnDataType, ScanOptions, WorkbookErrorCode, WorkbookFormat,
    WorkbookReader, WorkbookScanner,
};
use tempfile::tempdir;

fn samples_dir() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .expect("project root")
        .join("samples")
}

#[test]
fn reads_and_scans_sales_report_xlsx() {
    let path = samples_dir().join("sales_report.xlsx");
    let reader = CalamineWorkbookReader::new();
    let raw = reader.read(&path).expect("sales_report.xlsx should load");
    let meta = WorkbookScanner::scan(raw, &ScanOptions::default());

    assert_eq!(meta.format, WorkbookFormat::Xlsx);
    assert_eq!(meta.sheet_count, 3);
    assert!(meta.has_data);
    assert_eq!(
        meta.worksheets.iter().map(|s| s.name.as_str()).collect::<Vec<_>>(),
        vec!["Sales_Q1", "Regional_Summary", "Empty_Notes"]
    );

    // Sheet 1: Sales_Q1
    let sales = &meta.worksheets[0];
    assert!(!sales.is_empty);
    assert_eq!(sales.used_range.as_ref().unwrap().a1_notation, "A1:H8");
    assert_eq!(sales.used_row_count, 8);
    assert_eq!(sales.used_col_count, 8);
    assert!(sales.has_detected_headers);
    assert_eq!(sales.header_row_number, Some(1));
    assert_eq!(sales.columns[0].header, "Order ID");
    assert_eq!(sales.columns[1].header, "Order Date");
    assert_eq!(sales.columns[2].header, "Region");
    assert_eq!(sales.columns[6].header, "Revenue");
    assert_eq!(sales.columns[2].inferred_type, ColumnDataType::Text);
    // OOXML (.xlsx) stores all numeric cells as IEEE-754 floats, which calamine decodes as Float.
    assert_eq!(sales.columns[4].inferred_type, ColumnDataType::Number);
    assert_eq!(sales.columns[4].type_breakdown.float, 7);
    assert_eq!(sales.columns[4].type_breakdown.integer, 0);
    assert_eq!(sales.columns[5].inferred_type, ColumnDataType::Number);
    // 6 row formulas + 3 aggregate formulas
    assert_eq!(sales.formula_count, 9);
    assert!(sales.formulas.iter().all(|f| f.formula.starts_with('=')));
    assert!(sales
        .formulas
        .iter()
        .any(|f| f.cell_ref == "G8" && f.formula == "=SUM(G2:G7)" && f.cached_value.is_some()));

    // Sheet 2: Regional_Summary (cross-sheet formulas)
    let summary = &meta.worksheets[1];
    assert_eq!(summary.formula_count, 3);
    assert!(summary.formulas.iter().all(|f| f.formula.starts_with('=')));
    assert!(summary
        .formulas
        .iter()
        .any(|f| f.formula == "=Sales_Q1!G8"));

    // Sheet 3: Empty_Notes
    let empty = &meta.worksheets[2];
    assert!(empty.is_empty);
    assert!(empty.used_range.is_none());
    assert_eq!(empty.used_row_count, 0);
}

#[test]
fn reads_macro_budget_xlsm_with_warning() {
    let path = samples_dir().join("macro_budget.xlsm");
    let reader = CalamineWorkbookReader::new();
    let raw = reader.read(&path).expect("macro_budget.xlsm should load");
    let meta = WorkbookScanner::scan(raw, &ScanOptions::default());

    assert_eq!(meta.format, WorkbookFormat::Xlsm);
    assert_eq!(meta.sheet_count, 1);
    assert_eq!(meta.worksheets[0].name, "Budget_2026");
    assert_eq!(meta.worksheets[0].formula_count, 3);
    assert!(meta
        .warnings
        .iter()
        .any(|w| w.to_ascii_lowercase().contains("macro")));
}

#[test]
fn reads_legacy_binary_xls() {
    let path = samples_dir().join("legacy_inventory.xls");
    let reader = CalamineWorkbookReader::new();
    let raw = reader.read(&path).expect("legacy_inventory.xls should load");
    let meta = WorkbookScanner::scan(raw, &ScanOptions::default());

    assert_eq!(meta.format, WorkbookFormat::Xls);
    assert_eq!(meta.sheet_count, 2);
    assert_eq!(meta.worksheets[0].name, "Inventory");
    assert_eq!(meta.worksheets[1].name, "Warehouse");
    assert!(meta.worksheets[0].has_detected_headers);
    assert_eq!(meta.worksheets[0].columns[0].header, "SKU");
    assert_eq!(meta.worksheets[0].columns[4].header, "In Stock");
    assert_eq!(
        meta.worksheets[0].columns[4].inferred_type,
        ColumnDataType::Boolean
    );
}

#[test]
fn handles_empty_sheets_workbook_gracefully() {
    let path = samples_dir().join("edge_cases").join("empty_sheets.xlsx");
    let reader = CalamineWorkbookReader::new();
    let raw = reader.read(&path).expect("empty_sheets.xlsx should succeed");
    let meta = WorkbookScanner::scan(raw, &ScanOptions::default());

    assert_eq!(meta.sheet_count, 2);
    assert!(!meta.has_data);
    assert!(meta.worksheets.iter().all(|s| s.is_empty));
}

#[test]
fn rejects_empty_file() {
    let path = samples_dir().join("edge_cases").join("empty_file.xlsx");
    let err = CalamineWorkbookReader::new()
        .read(&path)
        .expect_err("0-byte file should fail");
    assert_eq!(err.code(), WorkbookErrorCode::EmptyFile);
}

#[test]
fn rejects_corrupt_invalid_workbook() {
    let path = samples_dir().join("edge_cases").join("corrupt_invalid.xlsx");
    let err = CalamineWorkbookReader::new()
        .read(&path)
        .expect_err("corrupt file should fail");
    assert_eq!(err.code(), WorkbookErrorCode::InvalidWorkbook);
}

#[test]
fn rejects_encrypted_ooxml_workbook() {
    let path = samples_dir()
        .join("edge_cases")
        .join("encrypted_sample.xlsx");
    let err = CalamineWorkbookReader::new()
        .read(&path)
        .expect_err("encrypted .xlsx should fail");
    assert_eq!(err.code(), WorkbookErrorCode::EncryptedWorkbook);
}

#[test]
fn rejects_encrypted_legacy_xls_workbook() {
    let path = samples_dir()
        .join("edge_cases")
        .join("encrypted_legacy.xls");
    let err = CalamineWorkbookReader::new()
        .read(&path)
        .expect_err("encrypted .xls should fail");
    assert_eq!(err.code(), WorkbookErrorCode::EncryptedWorkbook);
}

#[test]
fn rejects_unsupported_extension() {
    let path = samples_dir()
        .join("edge_cases")
        .join("unsupported_notes.csv");
    let err = CalamineWorkbookReader::new()
        .read(&path)
        .expect_err("csv should fail as unsupported");
    assert_eq!(err.code(), WorkbookErrorCode::UnsupportedFormat);
}

#[test]
fn rejects_missing_file() {
    let path = samples_dir().join("does_not_exist.xlsx");
    let err = CalamineWorkbookReader::new()
        .read(&path)
        .expect_err("missing file should fail");
    assert_eq!(err.code(), WorkbookErrorCode::FileNotFound);
}

#[test]
fn preserves_original_imported_file_bytes() {
    let src = samples_dir().join("sales_report.xlsx");
    let temp = tempdir().expect("create tempdir");
    let copy_path = temp.path().join("preserved_copy.xlsx");
    fs::copy(&src, &copy_path).expect("copy fixture");

    let before = fs::read(&copy_path).expect("read bytes before scan");
    let raw = CalamineWorkbookReader::new()
        .read(&copy_path)
        .expect("scan copy");
    let _meta = WorkbookScanner::scan(raw, &ScanOptions::default());
    let after = fs::read(&copy_path).expect("read bytes after scan");

    assert_eq!(before, after, "Original workbook bytes must never change");
}
