use std::collections::BTreeSet;
use std::time::Instant;

use crate::workbook::model::{
    CellRange, CellValueType, ColumnDataType, ColumnProfile, FormulaEntry, PreviewCell, PreviewRow,
    ScanOptions, TypeBreakdown, WorkbookMetadata, WorksheetMetadata, WorksheetPreview,
};
use crate::workbook::reader::{RawCellValue, RawSheetData, RawWorkbookData};

const MAX_SAMPLE_VALUES: usize = 3;

/// Pure, deterministic metadata and preview analyzer over `RawWorkbookData`.
pub struct WorkbookScanner;

impl WorkbookScanner {
    pub fn scan(raw: RawWorkbookData, options: &ScanOptions) -> WorkbookMetadata {
        let start = Instant::now();
        let mut worksheets = Vec::with_capacity(raw.sheets.len());
        let mut total_used_cells = 0usize;
        let mut total_formulas = 0usize;
        let mut has_data = false;

        for sheet in raw.sheets {
            let meta = scan_sheet(sheet, options);
            total_used_cells += meta.non_empty_cell_count;
            total_formulas += meta.formula_count;
            if !meta.is_empty {
                has_data = true;
            }
            worksheets.push(meta);
        }

        let scan_duration_ms = start.elapsed().as_millis() as u64;
        let sheet_count = worksheets.len();

        WorkbookMetadata {
            file_name: raw.file_name,
            file_path: raw.file_path,
            format: raw.format,
            file_size_bytes: raw.file_size_bytes,
            sheet_count,
            total_used_cells,
            total_formulas,
            has_data,
            scan_duration_ms,
            worksheets,
            warnings: raw.warnings,
        }
    }
}

/// Converts a 0-based Excel column index into column letters (`0 -> A`, `26 -> AA`).
pub fn col_index_to_letter(mut col_zero_based: u32) -> String {
    let mut letters = Vec::new();
    loop {
        let rem = (col_zero_based % 26) as u8;
        letters.push((b'A' + rem) as char);
        if col_zero_based < 26 {
            break;
        }
        col_zero_based = (col_zero_based / 26) - 1;
    }
    letters.into_iter().rev().collect()
}

/// Formats a 1-based row and 0-based column into A1 cell notation.
pub fn format_cell_ref(row_1based: u32, col_0based: u32) -> String {
    format!("{}{}", col_index_to_letter(col_0based), row_1based)
}

/// Normalizes a raw formula string so it always begins with `=`.
pub fn normalize_formula(raw: &str) -> String {
    let trimmed = raw.trim();
    if trimmed.starts_with('=') {
        trimmed.to_string()
    } else {
        format!("={}", trimmed)
    }
}

fn compute_used_bounds(sheet: &RawSheetData) -> Option<(u32, u32, u32, u32)> {
    let mut min_r = u32::MAX;
    let mut min_c = u32::MAX;
    let mut max_r = 0u32;
    let mut max_c = 0u32;
    let mut found = false;

    for (&(r, c), val) in &sheet.cells {
        if !val.is_empty() {
            min_r = min_r.min(r);
            min_c = min_c.min(c);
            max_r = max_r.max(r);
            max_c = max_c.max(c);
            found = true;
        }
    }

    for (&(r, c), formula) in &sheet.formulas {
        if !formula.trim().is_empty() {
            min_r = min_r.min(r);
            min_c = min_c.min(c);
            max_r = max_r.max(r);
            max_c = max_c.max(c);
            found = true;
        }
    }

    if found {
        Some((min_r, min_c, max_r, max_c))
    } else {
        None
    }
}

fn detect_header_row(
    sheet: &RawSheetData,
    start_row: u32,
    start_col: u32,
    end_row: u32,
    end_col: u32,
) -> bool {
    let mut non_empty_count = 0usize;
    let mut text_count = 0usize;
    let mut all_short_labels = true;

    for c in start_col..=end_col {
        if sheet.formulas.contains_key(&(start_row, c)) {
            return false;
        }
        match sheet.cells.get(&(start_row, c)) {
            Some(RawCellValue::Text(s)) => {
                let trimmed = s.trim();
                if !trimmed.is_empty() {
                    non_empty_count += 1;
                    text_count += 1;
                    if trimmed.len() > 60 || trimmed.contains('\n') {
                        all_short_labels = false;
                    }
                }
            }
            Some(val) if !val.is_empty() => {
                non_empty_count += 1;
            }
            _ => {}
        }
    }

    if non_empty_count == 0 {
        return false;
    }

    let text_ratio = (text_count as f64) / (non_empty_count as f64);
    if text_ratio < 0.6 {
        return false;
    }

    if end_row == start_row {
        return all_short_labels && text_count == non_empty_count;
    }

    let next_row = start_row + 1;
    let mut next_has_non_text = false;
    let mut next_has_value = false;
    let mut next_has_formula = false;

    for c in start_col..=end_col {
        if sheet.formulas.contains_key(&(next_row, c)) {
            next_has_formula = true;
            next_has_value = true;
            continue;
        }
        match sheet.cells.get(&(next_row, c)) {
            Some(RawCellValue::Text(s)) => {
                if !s.trim().is_empty() {
                    next_has_value = true;
                }
            }
            Some(val) if !val.is_empty() => {
                next_has_value = true;
                next_has_non_text = true;
            }
            _ => {}
        }
    }

    next_has_non_text || next_has_formula || (next_has_value && all_short_labels)
}

fn infer_column_type(breakdown: &TypeBreakdown) -> ColumnDataType {
    let total_non_empty = breakdown.text
        + breakdown.integer
        + breakdown.float
        + breakdown.boolean
        + breakdown.datetime
        + breakdown.error;

    if total_non_empty == 0 {
        return ColumnDataType::Empty;
    }

    let numeric = breakdown.integer + breakdown.float;
    let present_families = (breakdown.text > 0) as u8
        + (numeric > 0) as u8
        + (breakdown.boolean > 0) as u8
        + (breakdown.datetime > 0) as u8
        + (breakdown.error > 0) as u8;

    if present_families > 1 {
        return ColumnDataType::Mixed;
    }

    if breakdown.integer == total_non_empty {
        ColumnDataType::Integer
    } else if numeric == total_non_empty {
        ColumnDataType::Number
    } else if breakdown.text == total_non_empty {
        ColumnDataType::Text
    } else if breakdown.boolean == total_non_empty {
        ColumnDataType::Boolean
    } else if breakdown.datetime == total_non_empty {
        ColumnDataType::DateTime
    } else {
        ColumnDataType::Error
    }
}

fn scan_sheet(mut sheet: RawSheetData, options: &ScanOptions) -> WorksheetMetadata {
    let bounds = compute_used_bounds(&sheet);

    let Some((start_r, start_c, end_r, end_c)) = bounds else {
        return WorksheetMetadata {
            index: sheet.index,
            name: sheet.name,
            kind: sheet.kind,
            visibility: sheet.visibility,
            is_empty: true,
            used_range: None,
            used_row_count: 0,
            used_col_count: 0,
            non_empty_row_count: 0,
            non_empty_cell_count: 0,
            data_row_count: 0,
            has_detected_headers: false,
            header_row_number: None,
            columns: Vec::new(),
            formula_count: 0,
            formulas: Vec::new(),
            formulas_truncated: false,
            preview: WorksheetPreview {
                column_letters: Vec::new(),
                rows: Vec::new(),
                truncated_rows: false,
                truncated_cols: false,
                displayed_row_count: 0,
                displayed_col_count: 0,
                max_preview_rows: options.max_preview_rows,
                max_preview_cols: options.max_preview_cols,
            },
            warnings: std::mem::take(&mut sheet.warnings),
        };
    };

    let used_row_count = (end_r - start_r + 1) as usize;
    let used_col_count = (end_c - start_c + 1) as usize;
    let used_range = CellRange {
        a1_notation: format!(
            "{}:{}",
            format_cell_ref(start_r + 1, start_c),
            format_cell_ref(end_r + 1, end_c)
        ),
        start_row: start_r + 1,
        start_col: start_c + 1,
        end_row: end_r + 1,
        end_col: end_c + 1,
    };

    let has_detected_headers = detect_header_row(&sheet, start_r, start_c, end_r, end_c);
    let mut warnings = std::mem::take(&mut sheet.warnings);
    let header_row_number = if has_detected_headers {
        Some(start_r + 1)
    } else {
        None
    };

    let data_start_row = if has_detected_headers && used_row_count > 1 {
        start_r + 1
    } else {
        start_r
    };
    let data_row_count = if has_detected_headers {
        used_row_count.saturating_sub(1)
    } else {
        used_row_count
    };

    let mut occupied_coords: BTreeSet<(u32, u32)> = BTreeSet::new();
    let mut occupied_rows: BTreeSet<u32> = BTreeSet::new();
    for (&(r, c), val) in &sheet.cells {
        if !val.is_empty() {
            occupied_coords.insert((r, c));
            occupied_rows.insert(r);
        }
    }
    for (&(r, c), f) in &sheet.formulas {
        if !f.trim().is_empty() {
            occupied_coords.insert((r, c));
            occupied_rows.insert(r);
        }
    }
    let non_empty_cell_count = occupied_coords.len();
    let non_empty_row_count = occupied_rows.len();

    let mut columns = Vec::with_capacity(used_col_count);
    for (offset, c) in (start_c..=end_c).enumerate() {
        let col_letter = col_index_to_letter(c);
        let (header, is_detected_header) = if has_detected_headers {
            match sheet.cells.get(&(start_r, c)) {
                Some(val) if !val.is_empty() => {
                    let display = val.to_display_string().trim().to_string();
                    if display.is_empty() {
                        (format!("Column {}", col_letter), false)
                    } else {
                        (display, true)
                    }
                }
                _ => (format!("Column {}", col_letter), false),
            }
        } else {
            (format!("Column {}", col_letter), false)
        };

        let mut breakdown = TypeBreakdown::default();
        let mut non_empty_count = 0usize;
        let mut empty_count = 0usize;
        let mut formula_count = 0usize;
        let mut samples = Vec::new();
        let mut seen_samples = BTreeSet::new();

        if !(has_detected_headers && data_row_count == 0) {
            for r in data_start_row..=end_r {
                if sheet.formulas.contains_key(&(r, c)) {
                    formula_count += 1;
                }
                match sheet.cells.get(&(r, c)) {
                    Some(val) if !val.is_empty() => {
                        non_empty_count += 1;
                        match val.value_type() {
                            CellValueType::Text => breakdown.text += 1,
                            CellValueType::Integer => breakdown.integer += 1,
                            CellValueType::Float => breakdown.float += 1,
                            CellValueType::Boolean => breakdown.boolean += 1,
                            CellValueType::DateTime => breakdown.datetime += 1,
                            CellValueType::Error => breakdown.error += 1,
                            CellValueType::Empty => {}
                        }
                        if samples.len() < MAX_SAMPLE_VALUES {
                            let s = val.to_display_string();
                            if !s.is_empty() && seen_samples.insert(s.clone()) {
                                samples.push(s);
                            }
                        }
                    }
                    _ => {
                        empty_count += 1;
                        breakdown.empty += 1;
                    }
                }
            }
        }

        let inferred_type = infer_column_type(&breakdown);

        columns.push(ColumnProfile {
            index: offset,
            excel_col_index: c + 1,
            column_letter: col_letter,
            header,
            is_detected_header,
            inferred_type,
            type_breakdown: breakdown,
            non_empty_count,
            empty_count,
            formula_count,
            sample_values: samples,
        });
    }

    let formula_count = sheet.formulas.len();
    let formulas_truncated = formula_count > options.max_formula_entries;
    let mut formulas = Vec::with_capacity(formula_count.min(options.max_formula_entries));
    let mut formulas_without_cached = 0usize;

    for (&(r, c), raw_formula) in &sheet.formulas {
        let cached = sheet.cells.get(&(r, c)).filter(|v| !v.is_empty());
        if cached.is_none() {
            formulas_without_cached += 1;
        }
        if formulas.len() < options.max_formula_entries {
            formulas.push(FormulaEntry {
                cell_ref: format_cell_ref(r + 1, c),
                row: r + 1,
                col: c + 1,
                column_letter: col_index_to_letter(c),
                formula: normalize_formula(raw_formula),
                cached_value: cached.map(|v| v.to_display_string()),
                cached_value_type: cached
                    .map(|v| v.value_type())
                    .unwrap_or(CellValueType::Empty),
            });
        }
    }

    if formulas_without_cached > 0 {
        warnings.push(format!(
            "{} formula cell(s) have no cached result stored in the file. Phase 1 does not recalculate formulas.",
            formulas_without_cached
        ));
    }

    let preview_row_end =
        end_r.min(start_r.saturating_add(options.max_preview_rows.saturating_sub(1) as u32));
    let preview_col_end =
        end_c.min(start_c.saturating_add(options.max_preview_cols.saturating_sub(1) as u32));
    let truncated_rows = used_row_count > options.max_preview_rows;
    let truncated_cols = used_col_count > options.max_preview_cols;

    let column_letters: Vec<String> = (start_c..=preview_col_end)
        .map(col_index_to_letter)
        .collect();
    let displayed_col_count = column_letters.len();

    let mut rows = Vec::new();
    if options.max_preview_rows > 0 && options.max_preview_cols > 0 {
        for r in start_r..=preview_row_end {
            let mut cells = Vec::with_capacity(displayed_col_count);
            for c in start_c..=preview_col_end {
                let col_letter = col_index_to_letter(c);
                let cell_ref = format!("{}{}", col_letter, r + 1);
                let val = sheet.cells.get(&(r, c));
                let formula = sheet.formulas.get(&(r, c)).map(|f| normalize_formula(f));
                let (display_value, value_type) = match val {
                    Some(v) if !v.is_empty() => (v.to_display_string(), v.value_type()),
                    _ => (String::new(), CellValueType::Empty),
                };

                cells.push(PreviewCell {
                    cell_ref,
                    col: c + 1,
                    column_letter: col_letter,
                    display_value,
                    value_type,
                    formula,
                });
            }

            rows.push(PreviewRow {
                row_number: r + 1,
                is_header_row: has_detected_headers && r == start_r,
                cells,
            });
        }
    }
    let displayed_row_count = rows.len();

    WorksheetMetadata {
        index: sheet.index,
        name: sheet.name,
        kind: sheet.kind,
        visibility: sheet.visibility,
        is_empty: false,
        used_range: Some(used_range),
        used_row_count,
        used_col_count,
        non_empty_row_count,
        non_empty_cell_count,
        data_row_count,
        has_detected_headers,
        header_row_number,
        columns,
        formula_count,
        formulas,
        formulas_truncated,
        preview: WorksheetPreview {
            column_letters,
            rows,
            truncated_rows,
            truncated_cols,
            displayed_row_count,
            displayed_col_count,
            max_preview_rows: options.max_preview_rows,
            max_preview_cols: options.max_preview_cols,
        },
        warnings,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::workbook::model::{SheetKind, SheetVisibility, WorkbookFormat};
    use std::collections::BTreeMap;

    #[test]
    fn column_letter_conversion_handles_multi_letter_indices() {
        assert_eq!(col_index_to_letter(0), "A");
        assert_eq!(col_index_to_letter(25), "Z");
        assert_eq!(col_index_to_letter(26), "AA");
        assert_eq!(col_index_to_letter(51), "AZ");
        assert_eq!(col_index_to_letter(701), "ZZ");
        assert_eq!(col_index_to_letter(702), "AAA");
    }

    #[test]
    fn detects_headers_on_table_and_not_on_numeric_matrix() {
        let mut table_cells = BTreeMap::new();
        table_cells.insert((0, 0), RawCellValue::Text("Product".into()));
        table_cells.insert((0, 1), RawCellValue::Text("Qty".into()));
        table_cells.insert((1, 0), RawCellValue::Text("Widget".into()));
        table_cells.insert((1, 1), RawCellValue::Integer(10));

        let table_sheet = RawSheetData {
            index: 0,
            name: "Table".into(),
            kind: SheetKind::Worksheet,
            visibility: SheetVisibility::Visible,
            cells: table_cells,
            formulas: BTreeMap::new(),
            warnings: Vec::new(),
        };

        let mut matrix_cells = BTreeMap::new();
        matrix_cells.insert((0, 0), RawCellValue::Integer(10));
        matrix_cells.insert((0, 1), RawCellValue::Integer(20));
        matrix_cells.insert((1, 0), RawCellValue::Integer(30));
        matrix_cells.insert((1, 1), RawCellValue::Integer(40));

        let matrix_sheet = RawSheetData {
            index: 1,
            name: "Matrix".into(),
            kind: SheetKind::Worksheet,
            visibility: SheetVisibility::Visible,
            cells: matrix_cells,
            formulas: BTreeMap::new(),
            warnings: Vec::new(),
        };

        let raw = RawWorkbookData {
            file_name: "test.xlsx".into(),
            file_path: "test.xlsx".into(),
            format: WorkbookFormat::Xlsx,
            file_size_bytes: 123,
            sheets: vec![table_sheet, matrix_sheet],
            warnings: Vec::new(),
        };

        let meta = WorkbookScanner::scan(raw, &ScanOptions::default());
        assert!(meta.worksheets[0].has_detected_headers);
        assert_eq!(meta.worksheets[0].columns[0].header, "Product");
        assert_eq!(
            meta.worksheets[0].columns[1].inferred_type,
            ColumnDataType::Integer
        );

        assert!(!meta.worksheets[1].has_detected_headers);
        assert_eq!(meta.worksheets[1].columns[0].header, "Column A");
        assert!(!meta.worksheets[1].columns[0].is_detected_header);
        assert_eq!(
            meta.worksheets[1].columns[0].inferred_type,
            ColumnDataType::Integer
        );
    }

    #[test]
    fn infers_all_column_types_accurately() {
        assert_eq!(
            infer_column_type(&TypeBreakdown::default()),
            ColumnDataType::Empty
        );
        assert_eq!(
            infer_column_type(&TypeBreakdown {
                integer: 4,
                ..Default::default()
            }),
            ColumnDataType::Integer
        );
        assert_eq!(
            infer_column_type(&TypeBreakdown {
                integer: 2,
                float: 3,
                ..Default::default()
            }),
            ColumnDataType::Number
        );
        assert_eq!(
            infer_column_type(&TypeBreakdown {
                text: 3,
                ..Default::default()
            }),
            ColumnDataType::Text
        );
        assert_eq!(
            infer_column_type(&TypeBreakdown {
                boolean: 2,
                ..Default::default()
            }),
            ColumnDataType::Boolean
        );
        assert_eq!(
            infer_column_type(&TypeBreakdown {
                datetime: 2,
                ..Default::default()
            }),
            ColumnDataType::DateTime
        );
        assert_eq!(
            infer_column_type(&TypeBreakdown {
                error: 1,
                ..Default::default()
            }),
            ColumnDataType::Error
        );
        assert_eq!(
            infer_column_type(&TypeBreakdown {
                text: 1,
                integer: 2,
                ..Default::default()
            }),
            ColumnDataType::Mixed
        );
    }

    #[test]
    fn preview_truncation_flags_activate_when_exceeding_bounds() {
        let mut cells = BTreeMap::new();
        for r in 0..5 {
            for c in 0..4 {
                cells.insert((r, c), RawCellValue::Integer((r * 10 + c) as i64));
            }
        }
        let raw = RawWorkbookData {
            file_name: "big.xlsx".into(),
            file_path: "big.xlsx".into(),
            format: WorkbookFormat::Xlsx,
            file_size_bytes: 500,
            sheets: vec![RawSheetData {
                index: 0,
                name: "Big".into(),
                kind: SheetKind::Worksheet,
                visibility: SheetVisibility::Visible,
                cells,
                formulas: BTreeMap::new(),
                warnings: Vec::new(),
            }],
            warnings: Vec::new(),
        };

        let opts = ScanOptions {
            max_preview_rows: 3,
            max_preview_cols: 2,
            max_formula_entries: 10,
        };
        let meta = WorkbookScanner::scan(raw, &opts);
        let preview = &meta.worksheets[0].preview;
        assert!(preview.truncated_rows);
        assert!(preview.truncated_cols);
        assert_eq!(preview.displayed_row_count, 3);
        assert_eq!(preview.displayed_col_count, 2);
        assert_eq!(preview.column_letters, vec!["A", "B"]);
    }
}
