export type WorkbookFormat = 'xlsx' | 'xlsm' | 'xls';

export type SheetKind =
  | 'worksheet'
  | 'chartSheet'
  | 'dialogSheet'
  | 'macroSheet'
  | 'unknown';

export type SheetVisibility = 'visible' | 'hidden' | 'veryHidden';

export type CellValueType =
  | 'empty'
  | 'text'
  | 'integer'
  | 'float'
  | 'boolean'
  | 'dateTime'
  | 'error';

export type ColumnDataType =
  | 'empty'
  | 'text'
  | 'integer'
  | 'number'
  | 'boolean'
  | 'dateTime'
  | 'error'
  | 'mixed';

export interface CellRange {
  a1Notation: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface TypeBreakdown {
  text: number;
  integer: number;
  float: number;
  boolean: number;
  datetime: number;
  error: number;
  empty: number;
}

export interface ColumnProfile {
  index: number;
  excelColIndex: number;
  columnLetter: string;
  header: string;
  isDetectedHeader: boolean;
  inferredType: ColumnDataType;
  typeBreakdown: TypeBreakdown;
  nonEmptyCount: number;
  emptyCount: number;
  formulaCount: number;
  sampleValues: string[];
}

export interface FormulaEntry {
  cellRef: string;
  row: number;
  col: number;
  columnLetter: string;
  formula: string;
  cachedValue: string | null;
  cachedValueType: CellValueType;
}

export interface PreviewCell {
  cellRef: string;
  col: number;
  columnLetter: string;
  displayValue: string;
  valueType: CellValueType;
  formula: string | null;
}

export interface PreviewRow {
  rowNumber: number;
  isHeaderRow: boolean;
  cells: PreviewCell[];
}

export interface WorksheetPreview {
  columnLetters: string[];
  rows: PreviewRow[];
  truncatedRows: boolean;
  truncatedCols: boolean;
  displayedRowCount: number;
  displayedColCount: number;
  maxPreviewRows: number;
  maxPreviewCols: number;
}

export interface WorksheetMetadata {
  index: number;
  name: string;
  kind: SheetKind;
  visibility: SheetVisibility;
  isEmpty: boolean;
  usedRange: CellRange | null;
  usedRowCount: number;
  usedColCount: number;
  nonEmptyRowCount: number;
  nonEmptyCellCount: number;
  dataRowCount: number;
  hasDetectedHeaders: boolean;
  headerRowNumber: number | null;
  columns: ColumnProfile[];
  formulaCount: number;
  formulas: FormulaEntry[];
  formulasTruncated: boolean;
  preview: WorksheetPreview;
  warnings: string[];
}

export interface WorkbookMetadata {
  fileName: string;
  filePath: string;
  format: WorkbookFormat;
  fileSizeBytes: number;
  sheetCount: number;
  totalUsedCells: number;
  totalFormulas: number;
  hasData: boolean;
  scanDurationMs: number;
  worksheets: WorksheetMetadata[];
  warnings: string[];
}

export interface ScanRequestOptions {
  maxPreviewRows?: number;
  maxPreviewCols?: number;
}

export interface FormatSupportInfo {
  extension: string;
  label: string;
  supported: boolean;
  notes: string;
}

export type WorkbookErrorCode =
  | 'fileNotFound'
  | 'notAFile'
  | 'unsupportedFormat'
  | 'emptyFile'
  | 'encryptedWorkbook'
  | 'invalidWorkbook'
  | 'emptyWorkbook'
  | 'ioError';

export interface WorkbookErrorResponse {
  code: WorkbookErrorCode;
  title: string;
  message: string;
  details: string | null;
  filePath: string | null;
}

export type DetailTab = 'preview' | 'columns' | 'formulas' | 'builder';
