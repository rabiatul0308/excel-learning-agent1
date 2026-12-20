use serde::{Deserialize, Serialize};
use thiserror::Error;

/// Supported workbook container formats in Phase 1.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum WorkbookFormat {
    Xlsx,
    Xlsm,
    Xls,
}

impl WorkbookFormat {
    pub fn extension(&self) -> &'static str {
        match self {
            WorkbookFormat::Xlsx => "xlsx",
            WorkbookFormat::Xlsm => "xlsm",
            WorkbookFormat::Xls => "xls",
        }
    }

    pub fn display_label(&self) -> &'static str {
        match self {
            WorkbookFormat::Xlsx => "Excel Workbook (.xlsx)",
            WorkbookFormat::Xlsm => "Macro-Enabled Workbook (.xlsm)",
            WorkbookFormat::Xls => "Legacy Excel 97-2003 (.xls)",
        }
    }
}

/// Kind of sheet reported by the workbook metadata.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SheetKind {
    Worksheet,
    ChartSheet,
    DialogSheet,
    MacroSheet,
    Unknown,
}

/// Visibility state of a worksheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SheetVisibility {
    Visible,
    Hidden,
    VeryHidden,
}

/// Scalar type of a single cell value.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum CellValueType {
    Empty,
    Text,
    Integer,
    Float,
    Boolean,
    DateTime,
    Error,
}

/// Inferred dominant data type for a column across its data rows.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ColumnDataType {
    Empty,
    Text,
    Integer,
    Number,
    Boolean,
    DateTime,
    Error,
    Mixed,
}

/// 1-based Excel cell range with A1 notation.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellRange {
    pub a1_notation: String,
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
}

/// Count of each cell value type within a column's data rows.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TypeBreakdown {
    pub text: usize,
    pub integer: usize,
    pub float: usize,
    pub boolean: usize,
    pub datetime: usize,
    pub error: usize,
    pub empty: usize,
}

/// Metadata profile for one column inside a worksheet's used range.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ColumnProfile {
    /// 0-based index within the worksheet's used range.
    pub index: usize,
    /// 1-based Excel column index (A = 1).
    pub excel_col_index: u32,
    pub column_letter: String,
    pub header: String,
    pub is_detected_header: bool,
    pub inferred_type: ColumnDataType,
    pub type_breakdown: TypeBreakdown,
    pub non_empty_count: usize,
    pub empty_count: usize,
    pub formula_count: usize,
    pub sample_values: Vec<String>,
}

/// One extracted formula cell with its cached value when available.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FormulaEntry {
    pub cell_ref: String,
    pub row: u32,
    pub col: u32,
    pub column_letter: String,
    pub formula: String,
    pub cached_value: Option<String>,
    pub cached_value_type: CellValueType,
}

/// A single cell in the worksheet preview matrix.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PreviewCell {
    pub cell_ref: String,
    pub col: u32,
    pub column_letter: String,
    pub display_value: String,
    pub value_type: CellValueType,
    pub formula: Option<String>,
}

/// A single row in the worksheet preview matrix.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PreviewRow {
    pub row_number: u32,
    pub is_header_row: bool,
    pub cells: Vec<PreviewCell>,
}

/// Bounded grid preview for displaying a worksheet safely in the desktop UI.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorksheetPreview {
    pub column_letters: Vec<String>,
    pub rows: Vec<PreviewRow>,
    pub truncated_rows: bool,
    pub truncated_cols: bool,
    pub displayed_row_count: usize,
    pub displayed_col_count: usize,
    pub max_preview_rows: usize,
    pub max_preview_cols: usize,
}

/// Complete scanned metadata and bounded preview for one worksheet.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorksheetMetadata {
    pub index: usize,
    pub name: String,
    pub kind: SheetKind,
    pub visibility: SheetVisibility,
    pub is_empty: bool,
    pub used_range: Option<CellRange>,
    pub used_row_count: usize,
    pub used_col_count: usize,
    pub non_empty_row_count: usize,
    pub non_empty_cell_count: usize,
    pub data_row_count: usize,
    pub has_detected_headers: bool,
    pub header_row_number: Option<u32>,
    pub columns: Vec<ColumnProfile>,
    pub formula_count: usize,
    pub formulas: Vec<FormulaEntry>,
    pub formulas_truncated: bool,
    pub preview: WorksheetPreview,
    pub warnings: Vec<String>,
}

/// Top-level workbook scan result returned to the frontend.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookMetadata {
    pub file_name: String,
    pub file_path: String,
    pub format: WorkbookFormat,
    pub file_size_bytes: u64,
    pub sheet_count: usize,
    pub total_used_cells: usize,
    pub total_formulas: usize,
    pub has_data: bool,
    pub scan_duration_ms: u64,
    pub worksheets: Vec<WorksheetMetadata>,
    pub warnings: Vec<String>,
}

/// Configurable bounds for worksheet scanning and previewing.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ScanOptions {
    pub max_preview_rows: usize,
    pub max_preview_cols: usize,
    pub max_formula_entries: usize,
}

impl Default for ScanOptions {
    fn default() -> Self {
        Self {
            max_preview_rows: 200,
            max_preview_cols: 50,
            max_formula_entries: 500,
        }
    }
}

/// Describes whether a workbook file extension is supported in Phase 1.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FormatSupportInfo {
    pub extension: String,
    pub label: String,
    pub supported: bool,
    pub notes: String,
}

/// Stable error categories surfaced to the frontend.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum WorkbookErrorCode {
    FileNotFound,
    NotAFile,
    UnsupportedFormat,
    EmptyFile,
    EncryptedWorkbook,
    InvalidWorkbook,
    EmptyWorkbook,
    IoError,
}

/// Serializable error payload returned by Tauri commands.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookErrorResponse {
    pub code: WorkbookErrorCode,
    pub title: String,
    pub message: String,
    pub details: Option<String>,
    pub file_path: Option<String>,
}

/// Internal strongly typed error returned by the workbook reader layer.
#[derive(Debug, Error)]
pub enum WorkbookError {
    #[error("File not found: {file_path}")]
    FileNotFound { file_path: String },

    #[error("Path is not a file: {file_path}")]
    NotAFile { file_path: String },

    #[error("Unsupported file format '{extension}' for {file_path}")]
    UnsupportedFormat { file_path: String, extension: String },

    #[error("File is empty (0 bytes): {file_path}")]
    EmptyFile { file_path: String },

    #[error("Workbook is password-protected or encrypted: {file_path}")]
    EncryptedWorkbook {
        file_path: String,
        details: Option<String>,
    },

    #[error("Invalid or corrupted workbook: {file_path}")]
    InvalidWorkbook {
        file_path: String,
        details: Option<String>,
    },

    #[error("Workbook contains no worksheets: {file_path}")]
    EmptyWorkbook { file_path: String },

    #[error("Unable to read file {file_path}: {details}")]
    IoError { file_path: String, details: String },
}

impl WorkbookError {
    pub fn code(&self) -> WorkbookErrorCode {
        match self {
            WorkbookError::FileNotFound { .. } => WorkbookErrorCode::FileNotFound,
            WorkbookError::NotAFile { .. } => WorkbookErrorCode::NotAFile,
            WorkbookError::UnsupportedFormat { .. } => WorkbookErrorCode::UnsupportedFormat,
            WorkbookError::EmptyFile { .. } => WorkbookErrorCode::EmptyFile,
            WorkbookError::EncryptedWorkbook { .. } => WorkbookErrorCode::EncryptedWorkbook,
            WorkbookError::InvalidWorkbook { .. } => WorkbookErrorCode::InvalidWorkbook,
            WorkbookError::EmptyWorkbook { .. } => WorkbookErrorCode::EmptyWorkbook,
            WorkbookError::IoError { .. } => WorkbookErrorCode::IoError,
        }
    }

    pub fn to_response(&self) -> WorkbookErrorResponse {
        match self {
            WorkbookError::FileNotFound { file_path } => WorkbookErrorResponse {
                code: WorkbookErrorCode::FileNotFound,
                title: "File Not Found".to_string(),
                message: "The selected workbook could not be found. It may have been moved or deleted.".to_string(),
                details: None,
                file_path: Some(file_path.clone()),
            },
            WorkbookError::NotAFile { file_path } => WorkbookErrorResponse {
                code: WorkbookErrorCode::NotAFile,
                title: "Invalid Selection".to_string(),
                message: "The selected path points to a folder or special entry rather than an Excel file.".to_string(),
                details: None,
                file_path: Some(file_path.clone()),
            },
            WorkbookError::UnsupportedFormat { file_path, extension } => {
                let ext_display = if extension.is_empty() {
                    "(no extension)".to_string()
                } else {
                    format!(".{}", extension)
                };
                WorkbookErrorResponse {
                    code: WorkbookErrorCode::UnsupportedFormat,
                    title: "Unsupported File Format".to_string(),
                    message: format!(
                        "Files with extension {} are not supported in Phase 1. Please select a .xlsx, .xlsm, or .xls workbook.",
                        ext_display
                    ),
                    details: None,
                    file_path: Some(file_path.clone()),
                }
            }
            WorkbookError::EmptyFile { file_path } => WorkbookErrorResponse {
                code: WorkbookErrorCode::EmptyFile,
                title: "Empty File".to_string(),
                message: "This file contains 0 bytes and does not hold any workbook data.".to_string(),
                details: None,
                file_path: Some(file_path.clone()),
            },
            WorkbookError::EncryptedWorkbook { file_path, details } => WorkbookErrorResponse {
                code: WorkbookErrorCode::EncryptedWorkbook,
                title: "Encrypted or Password-Protected Workbook".to_string(),
                message: "This workbook is encrypted or requires a password. Phase 1 does not support decrypting protected Excel files.".to_string(),
                details: details.clone(),
                file_path: Some(file_path.clone()),
            },
            WorkbookError::InvalidWorkbook { file_path, details } => WorkbookErrorResponse {
                code: WorkbookErrorCode::InvalidWorkbook,
                title: "Invalid or Corrupted Workbook".to_string(),
                message: "The file could not be parsed as a valid Excel workbook. It may be corrupted, truncated, or saved with an incorrect extension.".to_string(),
                details: details.clone(),
                file_path: Some(file_path.clone()),
            },
            WorkbookError::EmptyWorkbook { file_path } => WorkbookErrorResponse {
                code: WorkbookErrorCode::EmptyWorkbook,
                title: "No Worksheets Found".to_string(),
                message: "This workbook does not contain any worksheets to inspect.".to_string(),
                details: None,
                file_path: Some(file_path.clone()),
            },
            WorkbookError::IoError { file_path, details } => WorkbookErrorResponse {
                code: WorkbookErrorCode::IoError,
                title: "File Read Error".to_string(),
                message: "An operating system error occurred while reading the workbook locally.".to_string(),
                details: Some(details.clone()),
                file_path: Some(file_path.clone()),
            },
        }
    }
}
