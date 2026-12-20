use std::path::Path;

use crate::workbook::{
    CalamineWorkbookReader, FormatSupportInfo, ScanOptions, WorkbookErrorResponse,
    WorkbookMetadata, WorkbookReader, WorkbookScanner,
};

/// Reads and scans a local Excel workbook without modifying the original file.
#[tauri::command]
pub fn import_workbook(
    path: String,
    max_preview_rows: Option<usize>,
    max_preview_cols: Option<usize>,
) -> Result<WorkbookMetadata, WorkbookErrorResponse> {
    let reader = CalamineWorkbookReader::new();
    let raw = reader
        .read(Path::new(&path))
        .map_err(|err| err.to_response())?;

    let defaults = ScanOptions::default();
    let options = ScanOptions {
        max_preview_rows: max_preview_rows.unwrap_or(defaults.max_preview_rows).clamp(1, 2000),
        max_preview_cols: max_preview_cols.unwrap_or(defaults.max_preview_cols).clamp(1, 200),
        max_formula_entries: defaults.max_formula_entries,
    };

    Ok(WorkbookScanner::scan(raw, &options))
}

/// Returns the Phase 1 workbook format support matrix.
#[tauri::command]
pub fn get_supported_formats() -> Vec<FormatSupportInfo> {
    CalamineWorkbookReader::supported_formats()
}
