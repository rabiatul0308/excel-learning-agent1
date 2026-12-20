use std::collections::BTreeMap;
use std::fs::File;
use std::io::{BufReader, Read};
use std::path::Path;

use calamine::{
    open_workbook, Data, Reader, SheetType, SheetVisible, Xls, XlsError, Xlsx, XlsxError,
};

use crate::workbook::model::{
    CellValueType, FormatSupportInfo, SheetKind, SheetVisibility, WorkbookError, WorkbookFormat,
};

const OLE2_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const ZIP_LOCAL_HEADER: [u8; 4] = [0x50, 0x4B, 0x03, 0x04];
const ZIP_EMPTY_ARCHIVE: [u8; 4] = [0x50, 0x4B, 0x05, 0x06];

/// Normalized scalar cell value extracted from the underlying Excel reader.
#[derive(Debug, Clone, PartialEq)]
pub enum RawCellValue {
    Empty,
    Text(String),
    Integer(i64),
    Float(f64),
    Boolean(bool),
    DateTime(String),
    Error(String),
}

impl RawCellValue {
    pub fn is_empty(&self) -> bool {
        matches!(self, RawCellValue::Empty)
    }

    pub fn value_type(&self) -> CellValueType {
        match self {
            RawCellValue::Empty => CellValueType::Empty,
            RawCellValue::Text(_) => CellValueType::Text,
            RawCellValue::Integer(_) => CellValueType::Integer,
            RawCellValue::Float(_) => CellValueType::Float,
            RawCellValue::Boolean(_) => CellValueType::Boolean,
            RawCellValue::DateTime(_) => CellValueType::DateTime,
            RawCellValue::Error(_) => CellValueType::Error,
        }
    }

    pub fn to_display_string(&self) -> String {
        match self {
            RawCellValue::Empty => String::new(),
            RawCellValue::Text(s) => s.clone(),
            RawCellValue::Integer(i) => i.to_string(),
            RawCellValue::Float(f) => format_float(*f),
            RawCellValue::Boolean(b) => {
                if *b {
                    "TRUE".to_string()
                } else {
                    "FALSE".to_string()
                }
            }
            RawCellValue::DateTime(dt) => dt.clone(),
            RawCellValue::Error(err) => err.clone(),
        }
    }
}

/// Format floats cleanly without redundant trailing zeros while preserving precision.
fn format_float(value: f64) -> String {
    if !value.is_finite() {
        return value.to_string();
    }
    if value.fract() == 0.0 && value.abs() < 1e15 {
        return format!("{:.0}", value);
    }
    let formatted = format!("{:.10}", value);
    formatted
        .trim_end_matches('0')
        .trim_end_matches('.')
        .to_string()
}

/// Raw worksheet data captured in a strictly read-only pass.
#[derive(Debug, Clone)]
pub struct RawSheetData {
    pub index: usize,
    pub name: String,
    pub kind: SheetKind,
    pub visibility: SheetVisibility,
    pub cells: BTreeMap<(u32, u32), RawCellValue>,
    pub formulas: BTreeMap<(u32, u32), String>,
    pub warnings: Vec<String>,
}

/// Raw workbook snapshot handed to `WorkbookScanner`.
#[derive(Debug, Clone)]
pub struct RawWorkbookData {
    pub file_name: String,
    pub file_path: String,
    pub format: WorkbookFormat,
    pub file_size_bytes: u64,
    pub sheets: Vec<RawSheetData>,
    pub warnings: Vec<String>,
}

/// Abstraction over workbook readers so future engines or mock fixtures can be plugged in.
pub trait WorkbookReader {
    fn read(&self, path: &Path) -> Result<RawWorkbookData, WorkbookError>;
}

/// Phase 1 local workbook reader powered by `calamine`.
#[derive(Debug, Default)]
pub struct CalamineWorkbookReader;

impl CalamineWorkbookReader {
    pub fn new() -> Self {
        Self
    }

    pub fn supported_formats() -> Vec<FormatSupportInfo> {
        vec![
            FormatSupportInfo {
                extension: "xlsx".to_string(),
                label: "Excel Workbook (.xlsx)".to_string(),
                supported: true,
                notes: "Reads worksheets, cell values, types, and formulas (cached values shown when stored).".to_string(),
            },
            FormatSupportInfo {
                extension: "xlsm".to_string(),
                label: "Macro-Enabled Workbook (.xlsm)".to_string(),
                supported: true,
                notes: "Reads worksheet data and formulas safely; VBA macros are neither parsed nor executed.".to_string(),
            },
            FormatSupportInfo {
                extension: "xls".to_string(),
                label: "Excel 97–2003 Workbook (.xls)".to_string(),
                supported: true,
                notes: "Reads legacy BIFF8 worksheets and values; some legacy formula tokens may be unavailable.".to_string(),
            },
            FormatSupportInfo {
                extension: "xlsb".to_string(),
                label: "Excel Binary Workbook (.xlsb)".to_string(),
                supported: false,
                notes: "Out of scope for Phase 1.".to_string(),
            },
            FormatSupportInfo {
                extension: "ods".to_string(),
                label: "OpenDocument Spreadsheet (.ods)".to_string(),
                supported: false,
                notes: "Out of scope for Phase 1.".to_string(),
            },
            FormatSupportInfo {
                extension: "csv".to_string(),
                label: "Comma-Separated Values (.csv)".to_string(),
                supported: false,
                notes: "Out of scope for Phase 1; use Excel workbook formats.".to_string(),
            },
        ]
    }
}

impl WorkbookReader for CalamineWorkbookReader {
    fn read(&self, path: &Path) -> Result<RawWorkbookData, WorkbookError> {
        let file_path = path.to_string_lossy().to_string();

        if !path.exists() {
            return Err(WorkbookError::FileNotFound { file_path });
        }

        let metadata = std::fs::metadata(path).map_err(|e| WorkbookError::IoError {
            file_path: file_path.clone(),
            details: e.to_string(),
        })?;

        if !metadata.is_file() {
            return Err(WorkbookError::NotAFile { file_path });
        }

        let extension = path
            .extension()
            .and_then(|e| e.to_str())
            .map(|e| e.to_ascii_lowercase())
            .unwrap_or_default();

        let format = match extension.as_str() {
            "xlsx" => WorkbookFormat::Xlsx,
            "xlsm" => WorkbookFormat::Xlsm,
            "xls" => WorkbookFormat::Xls,
            _ => {
                return Err(WorkbookError::UnsupportedFormat {
                    file_path,
                    extension,
                });
            }
        };

        let file_size_bytes = metadata.len();
        if file_size_bytes == 0 {
            return Err(WorkbookError::EmptyFile { file_path });
        }

        inspect_signature(path, format, &file_path)?;

        let file_name = path
            .file_name()
            .and_then(|n| n.to_str())
            .map(|n| n.to_string())
            .unwrap_or_else(|| file_path.clone());

        let mut warnings = Vec::new();
        if format == WorkbookFormat::Xlsm {
            warnings.push(
                "Macro-enabled workbook (.xlsm): worksheet data and formulas are read safely; VBA macros are neither parsed nor executed."
                    .to_string(),
            );
        }

        let sheets = match format {
            WorkbookFormat::Xlsx | WorkbookFormat::Xlsm => read_ooxml_sheets(path, &file_path)?,
            WorkbookFormat::Xls => read_xls_sheets(path, &file_path)?,
        };

        if sheets.is_empty() {
            return Err(WorkbookError::EmptyWorkbook { file_path });
        }

        Ok(RawWorkbookData {
            file_name,
            file_path,
            format,
            file_size_bytes,
            sheets,
            warnings,
        })
    }
}

fn inspect_signature(
    path: &Path,
    format: WorkbookFormat,
    file_path: &str,
) -> Result<(), WorkbookError> {
    let mut file = File::open(path).map_err(|e| WorkbookError::IoError {
        file_path: file_path.to_string(),
        details: e.to_string(),
    })?;

    let mut header = [0u8; 4096];
    let n = file.read(&mut header).map_err(|e| WorkbookError::IoError {
        file_path: file_path.to_string(),
        details: e.to_string(),
    })?;
    let slice = &header[..n];

    let is_ole2 = slice.len() >= OLE2_MAGIC.len() && slice[..OLE2_MAGIC.len()] == OLE2_MAGIC;
    let is_zip =
        slice.len() >= 4 && (slice[..4] == ZIP_LOCAL_HEADER || slice[..4] == ZIP_EMPTY_ARCHIVE);

    match format {
        WorkbookFormat::Xlsx | WorkbookFormat::Xlsm => {
            if is_ole2 {
                if contains_ooxml_encryption_markers(path) {
                    return Err(WorkbookError::EncryptedWorkbook {
                        file_path: file_path.to_string(),
                        details: Some(
                            "Detected OLE2 EncryptedPackage/EncryptionInfo container inside an OOXML extension."
                                .to_string(),
                        ),
                    });
                }
                return Err(WorkbookError::InvalidWorkbook {
                    file_path: file_path.to_string(),
                    details: Some(
                        "File starts with an OLE2 binary header (.xls style) instead of a ZIP OOXML container."
                            .to_string(),
                    ),
                });
            }
            if !is_zip {
                return Err(WorkbookError::InvalidWorkbook {
                    file_path: file_path.to_string(),
                    details: Some(
                        "Missing ZIP signature expected for .xlsx/.xlsm files.".to_string(),
                    ),
                });
            }
        }
        WorkbookFormat::Xls => {
            let is_legacy_biff_bof = slice.len() >= 2
                && slice[0] == 0x09
                && matches!(slice[1], 0x00 | 0x02 | 0x04 | 0x08);
            if !is_ole2 && !is_legacy_biff_bof {
                let extra = if is_zip {
                    "File appears to be a ZIP/OOXML archive (.xlsx/.xlsm) saved with a .xls extension."
                } else {
                    "Missing OLE2/BIFF header expected for .xls files."
                };
                return Err(WorkbookError::InvalidWorkbook {
                    file_path: file_path.to_string(),
                    details: Some(extra.to_string()),
                });
            }
        }
    }

    Ok(())
}

fn contains_ooxml_encryption_markers(path: &Path) -> bool {
    const ENCRYPTION_INFO_UTF16: &[u8] = b"E\0n\0c\0r\0y\0p\0t\0i\0o\0n\0I\0n\0f\0o\0";
    const ENCRYPTED_PKG_UTF16: &[u8] = b"E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0";
    const MAX_SCAN_BYTES: usize = 512 * 1024;

    let Ok(mut file) = File::open(path) else {
        return false;
    };
    let mut buf = Vec::with_capacity(8192);
    if file
        .by_ref()
        .take(MAX_SCAN_BYTES as u64)
        .read_to_end(&mut buf)
        .is_err()
    {
        return false;
    }

    contains_subslice(&buf, ENCRYPTION_INFO_UTF16) || contains_subslice(&buf, ENCRYPTED_PKG_UTF16)
}

fn contains_subslice(haystack: &[u8], needle: &[u8]) -> bool {
    haystack
        .windows(needle.len())
        .any(|window| window == needle)
}

fn read_ooxml_sheets(path: &Path, file_path: &str) -> Result<Vec<RawSheetData>, WorkbookError> {
    let mut workbook: Xlsx<BufReader<File>> =
        open_workbook(path).map_err(|err| map_xlsx_error(err, file_path))?;
    extract_sheets(&mut workbook, |err| map_xlsx_error(err, file_path))
}

fn read_xls_sheets(path: &Path, file_path: &str) -> Result<Vec<RawSheetData>, WorkbookError> {
    let mut workbook: Xls<BufReader<File>> =
        open_workbook(path).map_err(|err| map_xls_error(err, file_path))?;
    extract_sheets(&mut workbook, |err| map_xls_error(err, file_path))
}

fn extract_sheets<R, E, F>(workbook: &mut R, map_err: F) -> Result<Vec<RawSheetData>, WorkbookError>
where
    R: Reader<BufReader<File>, Error = E>,
    E: std::fmt::Display,
    F: Fn(E) -> WorkbookError,
{
    let meta_list = workbook.sheets_metadata().to_vec();
    let mut sheets = Vec::with_capacity(meta_list.len());

    for (index, meta) in meta_list.into_iter().enumerate() {
        let mut sheet_warnings = Vec::new();
        let kind = map_sheet_kind(meta.typ);
        let visibility = map_sheet_visibility(meta.visible);
        let mut cells = BTreeMap::new();
        let mut formulas = BTreeMap::new();

        match workbook.worksheet_range(&meta.name) {
            Ok(range) => {
                if let Some((start_r, start_c)) = range.start() {
                    for (rel_r, row) in range.rows().enumerate() {
                        let abs_r = start_r + rel_r as u32;
                        for (rel_c, cell) in row.iter().enumerate() {
                            let abs_c = start_c + rel_c as u32;
                            let converted = convert_calamine_cell(cell);
                            if !converted.is_empty() {
                                cells.insert((abs_r, abs_c), converted);
                            }
                        }
                    }
                }
            }
            Err(err) => {
                let err_text = err.to_string();
                let mapped = map_err(err);
                if mapped.code() == crate::workbook::model::WorkbookErrorCode::EncryptedWorkbook {
                    return Err(mapped);
                }
                if kind == SheetKind::Worksheet {
                    sheet_warnings.push(format!(
                        "Could not read cell values from this worksheet: {}",
                        err_text
                    ));
                } else {
                    sheet_warnings.push(
                        "This sheet is not a standard cell grid (for example, a chart or dialog sheet)."
                            .to_string(),
                    );
                }
            }
        }

        if kind == SheetKind::Worksheet {
            match workbook.worksheet_formula(&meta.name) {
                Ok(formula_range) => {
                    if let Some((start_r, start_c)) = formula_range.start() {
                        for (rel_r, row) in formula_range.rows().enumerate() {
                            let abs_r = start_r + rel_r as u32;
                            for (rel_c, formula) in row.iter().enumerate() {
                                let trimmed = formula.trim();
                                if !trimmed.is_empty() {
                                    let abs_c = start_c + rel_c as u32;
                                    formulas.insert((abs_r, abs_c), trimmed.to_string());
                                }
                            }
                        }
                    }
                }
                Err(err) => {
                    sheet_warnings.push(format!(
                        "Could not extract formulas from this worksheet: {}",
                        err
                    ));
                }
            }
        }

        sheets.push(RawSheetData {
            index,
            name: meta.name,
            kind,
            visibility,
            cells,
            formulas,
            warnings: sheet_warnings,
        });
    }

    Ok(sheets)
}

fn map_xlsx_error(err: XlsxError, file_path: &str) -> WorkbookError {
    let text = err.to_string();
    let lower = text.to_ascii_lowercase();
    if matches!(err, XlsxError::Password)
        || lower.contains("password")
        || lower.contains("encrypted")
    {
        WorkbookError::EncryptedWorkbook {
            file_path: file_path.to_string(),
            details: Some(text),
        }
    } else if matches!(err, XlsxError::Io(_)) && lower.contains("cannot find") {
        WorkbookError::FileNotFound {
            file_path: file_path.to_string(),
        }
    } else {
        WorkbookError::InvalidWorkbook {
            file_path: file_path.to_string(),
            details: Some(text),
        }
    }
}

fn map_xls_error(err: XlsError, file_path: &str) -> WorkbookError {
    let text = err.to_string();
    let lower = text.to_ascii_lowercase();
    if matches!(err, XlsError::Password)
        || lower.contains("password")
        || lower.contains("encrypted")
    {
        WorkbookError::EncryptedWorkbook {
            file_path: file_path.to_string(),
            details: Some(text),
        }
    } else {
        WorkbookError::InvalidWorkbook {
            file_path: file_path.to_string(),
            details: Some(text),
        }
    }
}

fn map_sheet_kind(typ: SheetType) -> SheetKind {
    match typ {
        SheetType::WorkSheet => SheetKind::Worksheet,
        SheetType::ChartSheet => SheetKind::ChartSheet,
        SheetType::DialogSheet => SheetKind::DialogSheet,
        SheetType::MacroSheet => SheetKind::MacroSheet,
        SheetType::Vba => SheetKind::Unknown,
    }
}

fn map_sheet_visibility(vis: SheetVisible) -> SheetVisibility {
    match vis {
        SheetVisible::Visible => SheetVisibility::Visible,
        SheetVisible::Hidden => SheetVisibility::Hidden,
        SheetVisible::VeryHidden => SheetVisibility::VeryHidden,
    }
}

fn convert_calamine_cell(cell: &Data) -> RawCellValue {
    match cell {
        Data::Empty => RawCellValue::Empty,
        Data::String(s) => RawCellValue::Text(s.clone()),
        Data::Int(i) => RawCellValue::Integer(*i),
        Data::Float(f) => RawCellValue::Float(*f),
        Data::Bool(b) => RawCellValue::Boolean(*b),
        Data::DateTime(excel_dt) => {
            if let Some(naive) = excel_dt.as_datetime() {
                if naive.time() == chrono::NaiveTime::MIN {
                    RawCellValue::DateTime(naive.format("%Y-%m-%d").to_string())
                } else {
                    RawCellValue::DateTime(naive.format("%Y-%m-%d %H:%M:%S").to_string())
                }
            } else {
                RawCellValue::Float(excel_dt.as_f64())
            }
        }
        Data::DateTimeIso(s) => RawCellValue::DateTime(s.clone()),
        Data::DurationIso(s) => RawCellValue::DateTime(s.clone()),
        Data::Error(e) => RawCellValue::Error(format!("{:?}", e)),
    }
}
