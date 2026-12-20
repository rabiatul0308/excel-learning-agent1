import type {
  AlternativeSuggestion,
  CompatibilityDiagnostic,
  CriteriaPairSpec,
  ExcelVersion,
  FormulaBuilderFormState,
  FormulaClause,
  FormulaGenerationRequest,
  FormulaIntent,
  FormulaTargetSpec,
  FormulaTemplateKind,
  GeneratedFormula,
  ReferenceStyle,
  StructuredTableSchema,
  SupportLevel,
  ValidationIssue,
} from '../types/formula';
import type { WorkbookMetadata, WorksheetMetadata } from '../types/workbook';

export interface IntentMeta {
  id: FormulaIntent;
  label: string;
  description: string;
}

export interface TemplateMeta {
  id: FormulaTemplateKind;
  intent: FormulaIntent;
  label: string;
  description: string;
  primaryLabel: string;
  secondaryLabel?: string;
  needsSecondary: boolean;
  needsTargetKey?: boolean;
  supportsExtraCriteria?: boolean;
  needsLookupOrCriteria: boolean;
  lookupOptional?: boolean;
  lookupLabel?: string;
  lookupPlaceholder?: string;
  needsFallbackOrDelimiter: boolean;
  fallbackLabel?: string;
  fallbackPlaceholder?: string;
  needsRowNumber: boolean;
}

export const EXCEL_VERSION_OPTIONS: ReadonlyArray<{ id: ExcelVersion; label: string }> = [
  { id: 'excel2010', label: 'Excel 2010' },
  { id: 'excel2013', label: 'Excel 2013' },
  { id: 'excel2016', label: 'Excel 2016' },
  { id: 'excel2019', label: 'Excel 2019' },
  { id: 'excel2021', label: 'Excel 2021' },
  { id: 'microsoft365', label: 'Microsoft 365' },
];

export const REFERENCE_STYLE_OPTIONS: ReadonlyArray<{ id: ReferenceStyle; label: string }> = [
  { id: 'a1', label: 'A1 Relative' },
  { id: 'absolute', label: '$A$1 Absolute' },
  { id: 'mixedCol', label: 'Mixed $A5 (Lock Col)' },
  { id: 'mixedRow', label: 'Mixed A$5 (Lock Row)' },
  { id: 'structuredTable', label: 'Structured Table' },
];

export const FORMULA_INTENTS: ReadonlyArray<IntentMeta> = [
  {
    id: 'basicCleanup',
    label: 'Basic Cleanup',
    description: 'Trim whitespace, strip control characters, normalize casing, or join text.',
  },
  {
    id: 'mathReconciliation',
    label: 'Math / Reconciliation',
    description: 'Aggregate columns, multi-criteria SUMIFS/COUNTIFS, multiply rows, or reconcile variances.',
  },
  {
    id: 'crossSheetLookup',
    label: 'Cross-Sheet Lookup',
    description: 'Match keys across any two sheets using XLOOKUP, INDEX/MATCH, or VLOOKUP.',
  },
  {
    id: 'duplicateAnomalyAudit',
    label: 'Duplicate / Anomaly Audit',
    description: 'Flag repeated values, blank cells, and Excel errors without changing source data.',
  },
  {
    id: 'dynamicArray',
    label: 'Dynamic Array',
    description: 'Build spilling FILTER, UNIQUE, or SORT expressions (Excel 2021 / 365).',
  },
];

export const FORMULA_TEMPLATES: ReadonlyArray<TemplateMeta> = [
  // Basic cleanup
  {
    id: 'trimCleanText',
    intent: 'basicCleanup',
    label: 'TRIM + CLEAN',
    description: 'Removes non-printable characters and excess spaces from a cell.',
    primaryLabel: 'Text Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: true,
  },
  {
    id: 'properCaseText',
    intent: 'basicCleanup',
    label: 'PROPER + TRIM',
    description: 'Normalizes whitespace and applies Title Case to a text cell.',
    primaryLabel: 'Text Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: true,
  },
  {
    id: 'textJoinList',
    intent: 'basicCleanup',
    label: 'TEXTJOIN List',
    description: 'Combines non-empty text values across a column using a delimiter (Excel 2019+).',
    primaryLabel: 'Source Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: true,
    fallbackLabel: 'Delimiter',
    fallbackPlaceholder: ', ',
    needsRowNumber: false,
  },
  // Math / reconciliation
  {
    id: 'sumColumn',
    intent: 'mathReconciliation',
    label: 'SUM Column',
    description: 'Adds all numeric values in the selected column.',
    primaryLabel: 'Numeric Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
  {
    id: 'averageColumn',
    intent: 'mathReconciliation',
    label: 'AVERAGE Column',
    description: 'Calculates the arithmetic mean of numeric cells.',
    primaryLabel: 'Numeric Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
  {
    id: 'countNonEmpty',
    intent: 'mathReconciliation',
    label: 'COUNTA Non-Empty',
    description: 'Counts all non-empty cells in the selected column.',
    primaryLabel: 'Target Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
  {
    id: 'sumIfEquals',
    intent: 'mathReconciliation',
    label: 'SUMIF Single Condition',
    description: 'Sums a numeric column where a criteria column matches a value.',
    primaryLabel: 'Criteria Column',
    secondaryLabel: 'Sum Column',
    needsSecondary: true,
    needsLookupOrCriteria: true,
    lookupLabel: 'Criterion',
    lookupPlaceholder: 'North',
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
  {
    id: 'sumIfsMulti',
    intent: 'mathReconciliation',
    label: 'SUMIFS Multi-Criteria',
    description: 'Sums a target column across one or more conditions (same or different sheets).',
    primaryLabel: 'Criteria Column 1',
    secondaryLabel: 'Sum Column',
    needsSecondary: true,
    supportsExtraCriteria: true,
    needsLookupOrCriteria: true,
    lookupLabel: 'Criterion 1',
    lookupPlaceholder: 'North',
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
  {
    id: 'countIfsMulti',
    intent: 'mathReconciliation',
    label: 'COUNTIFS Multi-Criteria',
    description: 'Counts rows matching one or more conditions.',
    primaryLabel: 'Criteria Column 1',
    needsSecondary: false,
    supportsExtraCriteria: true,
    needsLookupOrCriteria: true,
    lookupLabel: 'Criterion 1',
    lookupPlaceholder: 'North',
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
  {
    id: 'rowMultiply',
    intent: 'mathReconciliation',
    label: 'Row Multiply (A*B)',
    description: 'Multiplies two numeric columns for a specific row.',
    primaryLabel: 'Left Column',
    secondaryLabel: 'Right Column',
    needsSecondary: true,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: true,
  },
  {
    id: 'reconcileVariance',
    intent: 'mathReconciliation',
    label: 'Reconcile Variance',
    description: 'Computes ROUND(SUM(Primary) - SUM(Comparison), 2) across same or different sheets.',
    primaryLabel: 'Primary Column',
    secondaryLabel: 'Comparison Column',
    needsSecondary: true,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
  // Cross-sheet lookup
  {
    id: 'xLookupExact',
    intent: 'crossSheetLookup',
    label: 'XLOOKUP Exact',
    description: 'Modern exact lookup across any two sheets with optional not-found fallback (Excel 2021+).',
    primaryLabel: 'Source Key Column',
    secondaryLabel: 'Return Column',
    needsSecondary: true,
    needsTargetKey: true,
    supportsExtraCriteria: true,
    needsLookupOrCriteria: true,
    lookupOptional: true,
    lookupLabel: 'Lookup Value Override (optional)',
    lookupPlaceholder: 'Auto from source sheet header+1',
    needsFallbackOrDelimiter: true,
    fallbackLabel: 'If Not Found',
    fallbackPlaceholder: 'Not Found',
    needsRowNumber: true,
  },
  {
    id: 'indexMatchExact',
    intent: 'crossSheetLookup',
    label: 'INDEX / MATCH Exact',
    description: 'Cross-sheet exact lookup working back to Excel 2010 (any column order).',
    primaryLabel: 'Source Key Column',
    secondaryLabel: 'Return Column',
    needsSecondary: true,
    needsTargetKey: true,
    supportsExtraCriteria: true,
    needsLookupOrCriteria: true,
    lookupOptional: true,
    lookupLabel: 'Lookup Value Override (optional)',
    lookupPlaceholder: 'Auto from source sheet header+1',
    needsFallbackOrDelimiter: false,
    needsRowNumber: true,
  },
  {
    id: 'vLookupExact',
    intent: 'crossSheetLookup',
    label: 'VLOOKUP Exact',
    description: 'Classic left-column exact lookup across sheets (Target Key must be left of Return Column).',
    primaryLabel: 'Source Key Column',
    secondaryLabel: 'Return Column (right of key)',
    needsSecondary: true,
    needsTargetKey: true,
    needsLookupOrCriteria: true,
    lookupOptional: true,
    lookupLabel: 'Lookup Value Override (optional)',
    lookupPlaceholder: 'Auto from source sheet header+1',
    needsFallbackOrDelimiter: false,
    needsRowNumber: true,
  },
  // Duplicate / anomaly audit
  {
    id: 'duplicateFlag',
    intent: 'duplicateAnomalyAudit',
    label: 'Duplicate Flag',
    description: 'Flags rows whose value occurs more than once in the column.',
    primaryLabel: 'Audit Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: true,
  },
  {
    id: 'missingOrErrorAudit',
    intent: 'duplicateAnomalyAudit',
    label: 'Missing / Error Audit',
    description: 'Checks whether a row cell is blank ("Missing"), an error ("Error"), or "OK".',
    primaryLabel: 'Audit Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: true,
  },
  // Dynamic array
  {
    id: 'filterByEquality',
    intent: 'dynamicArray',
    label: 'FILTER by Value',
    description: 'Dynamically spills rows matching an equality test (Excel 2021+).',
    primaryLabel: 'Criteria Column',
    secondaryLabel: 'Return Column / Range',
    needsSecondary: true,
    needsLookupOrCriteria: true,
    lookupLabel: 'Match Expression',
    lookupPlaceholder: '"North"',
    needsFallbackOrDelimiter: true,
    fallbackLabel: 'If Empty',
    fallbackPlaceholder: 'No matches',
    needsRowNumber: false,
  },
  {
    id: 'uniqueValues',
    intent: 'dynamicArray',
    label: 'UNIQUE Values',
    description: 'Dynamically lists distinct values from the column (Excel 2021+).',
    primaryLabel: 'Source Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
  {
    id: 'sortColumn',
    intent: 'dynamicArray',
    label: 'SORT Ascending',
    description: 'Dynamically sorts values in ascending order (Excel 2021+).',
    primaryLabel: 'Source Column',
    needsSecondary: false,
    needsLookupOrCriteria: false,
    needsFallbackOrDelimiter: false,
    needsRowNumber: false,
  },
];

export function getTemplatesForIntent(intent: FormulaIntent): TemplateMeta[] {
  return FORMULA_TEMPLATES.filter((t) => t.intent === intent);
}

export function getTemplateMeta(template: FormulaTemplateKind): TemplateMeta {
  return FORMULA_TEMPLATES.find((t) => t.id === template) ?? FORMULA_TEMPLATES[0];
}

export function getDataStartRow(ws: WorksheetMetadata | undefined): number {
  if (!ws || !ws.usedRange) return 2;
  if (ws.hasDetectedHeaders && ws.dataRowCount > 0 && ws.headerRowNumber !== null) {
    return ws.headerRowNumber + 1;
  }
  return ws.usedRange.startRow;
}

export function sanitizeDefaultTableName(sheetName: string): string {
  let cleaned = '';
  for (const ch of sheetName) {
    if (/[A-Za-z0-9_]/.test(ch)) {
      cleaned += ch;
    } else if (!cleaned.endsWith('_')) {
      cleaned += '_';
    }
  }
  const trimmed = cleaned.replace(/^_+|_+$/g, '');
  if (!trimmed) return 'Sheet_Table';
  if (/^[0-9]/.test(trimmed)) return `T_${trimmed}_Table`;
  return `${trimmed}_Table`;
}

export function pickDefaultColumns(ws: WorksheetMetadata | undefined): {
  primary: string;
  secondary: string;
  targetKey: string;
  rowNumber: number;
} {
  if (!ws || ws.columns.length === 0) {
    return { primary: '', secondary: '', targetKey: '', rowNumber: 2 };
  }
  const numericCol = ws.columns.find(
    (c) => c.inferredType === 'number' || c.inferredType === 'integer',
  );
  const textCol = ws.columns.find((c) => c.inferredType === 'text');
  const primary = numericCol?.header ?? ws.columns[0].header;
  const targetKey = textCol?.header ?? ws.columns[0].header;
  const secondary =
    ws.columns.find((c) => c.header !== targetKey)?.header ??
    ws.columns.find((c) => c.header !== primary)?.header ??
    ws.columns[0].header;
  return {
    primary,
    secondary,
    targetKey,
    rowNumber: getDataStartRow(ws),
  };
}

export function createDefaultFormulaBuilderState(
  workbook: WorkbookMetadata,
  activeSheetIndex: number,
): FormulaBuilderFormState {
  const primaryWs = workbook.worksheets[activeSheetIndex] ?? workbook.worksheets[0];
  const primarySheet = primaryWs?.name ?? '';
  const primaryDefaults = pickDefaultColumns(primaryWs);

  // Pick a distinct non-empty target sheet when available to make cross-sheet flows immediate.
  const secondaryWs =
    workbook.worksheets.find((ws, idx) => idx !== activeSheetIndex && ws.columns.length > 0) ??
    workbook.worksheets.find((_, idx) => idx !== activeSheetIndex) ??
    primaryWs;
  const secondarySheet = secondaryWs?.name ?? primarySheet;
  const secondaryDefaults = pickDefaultColumns(secondaryWs);

  return {
    intent: 'mathReconciliation',
    template: 'sumColumn',
    targetVersion: 'excel2019',
    referenceStyle: 'a1',
    tableName: primarySheet ? sanitizeDefaultTableName(primarySheet) : 'Data_Table',
    primarySheet,
    primaryColumn: primaryDefaults.primary,
    secondarySheet,
    targetKeyColumn: secondaryDefaults.targetKey,
    secondaryColumn: secondaryDefaults.secondary,
    includeSheetPrefix: false,
    rowNumber: primaryDefaults.rowNumber,
    lookupOrCriteria: '',
    fallbackOrDelimiter: '',
    extraCriteriaEnabled: false,
    extraCriteriaSheet: secondarySheet,
    extraCriteriaColumn: secondaryDefaults.targetKey,
    extraCriteriaValue: '',
  };
}

export function buildGenerationRequestFromForm(
  form: FormulaBuilderFormState,
  _workbook: WorkbookMetadata,
): FormulaGenerationRequest {
  const meta = getTemplateMeta(form.template);
  const tableOverride =
    form.referenceStyle === 'structuredTable' && form.tableName.trim().length > 0
      ? form.tableName.trim()
      : null;

  const targetSheetName = form.secondarySheet || form.primarySheet;
  const crossSheet =
    targetSheetName.toLowerCase() !== form.primarySheet.toLowerCase();

  const primaryTarget: FormulaTargetSpec = {
    kind: 'worksheetColumn',
    sheetName: form.primarySheet,
    columnHeader: form.primaryColumn,
    includeSheetPrefix: form.includeSheetPrefix,
    referenceStyle: form.referenceStyle,
    tableName: tableOverride,
    rowNumber: form.rowNumber,
  };

  const secondaryTarget: FormulaTargetSpec | null = meta.needsSecondary
    ? {
        kind: 'worksheetColumn',
        sheetName: targetSheetName,
        columnHeader: form.secondaryColumn || form.primaryColumn,
        includeSheetPrefix: form.includeSheetPrefix || crossSheet,
        referenceStyle: form.referenceStyle,
        tableName: tableOverride,
        rowNumber: form.rowNumber,
      }
    : null;

  const targetKeyTarget: FormulaTargetSpec | null = meta.needsTargetKey
    ? {
        kind: 'worksheetColumn',
        sheetName: targetSheetName,
        columnHeader: form.targetKeyColumn || form.secondaryColumn || form.primaryColumn,
        includeSheetPrefix: form.includeSheetPrefix || crossSheet,
        referenceStyle: form.referenceStyle,
        tableName: tableOverride,
        rowNumber: form.rowNumber,
      }
    : null;

  const extraCriteria: CriteriaPairSpec[] = [];
  if (
    meta.supportsExtraCriteria &&
    form.extraCriteriaEnabled &&
    form.extraCriteriaColumn.trim() &&
    form.extraCriteriaValue.trim()
  ) {
    const extraSheet = form.extraCriteriaSheet || targetSheetName;
    const extraCross = extraSheet.toLowerCase() !== form.primarySheet.toLowerCase();
    extraCriteria.push({
      target: {
        kind: 'worksheetColumn',
        sheetName: extraSheet,
        columnHeader: form.extraCriteriaColumn.trim(),
        includeSheetPrefix: form.includeSheetPrefix || extraCross,
        referenceStyle: form.referenceStyle,
        tableName: tableOverride,
        rowNumber: form.rowNumber,
      },
      criteria: form.extraCriteriaValue.trim(),
    });
  }

  return {
    template: form.template,
    targetVersion: form.targetVersion,
    primaryTarget,
    secondaryTarget,
    targetKeyTarget,
    lookupOrCriteria: meta.needsLookupOrCriteria
      ? form.lookupOrCriteria.trim() || null
      : null,
    fallbackOrDelimiter: meta.needsFallbackOrDelimiter
      ? form.fallbackOrDelimiter.trim() || null
      : null,
    extraCriteria,
  };
}

// ── Offline TypeScript Fallback Engine (mirrors Rust formula module) ─────────

const VERSION_RANK: Record<ExcelVersion, number> = {
  excel2010: 0,
  excel2013: 1,
  excel2016: 2,
  excel2019: 3,
  excel2021: 4,
  microsoft365: 5,
};

const VERSION_LABELS: Record<ExcelVersion, string> = {
  excel2010: 'Excel 2010',
  excel2013: 'Excel 2013',
  excel2016: 'Excel 2016',
  excel2019: 'Excel 2019',
  excel2021: 'Excel 2021',
  microsoft365: 'Microsoft 365',
};

interface LocalFunctionRule {
  minVersion: ExcelVersion;
  requiresDynamicArrays?: boolean;
  alternatives?: AlternativeSuggestion[];
}

const LOCAL_COMPATIBILITY_RULES: Record<string, LocalFunctionRule> = {
  SUM: { minVersion: 'excel2010' },
  AVERAGE: { minVersion: 'excel2010' },
  COUNTA: { minVersion: 'excel2010' },
  ROUND: { minVersion: 'excel2010' },
  SUMIF: { minVersion: 'excel2010' },
  SUMIFS: { minVersion: 'excel2010' },
  COUNTIF: { minVersion: 'excel2010' },
  COUNTIFS: { minVersion: 'excel2010' },
  IF: { minVersion: 'excel2010' },
  ISBLANK: { minVersion: 'excel2010' },
  ISERROR: { minVersion: 'excel2010' },
  TRIM: { minVersion: 'excel2010' },
  CLEAN: { minVersion: 'excel2010' },
  PROPER: { minVersion: 'excel2010' },
  INDEX: { minVersion: 'excel2010' },
  MATCH: { minVersion: 'excel2010' },
  VLOOKUP: { minVersion: 'excel2010' },
  TEXTJOIN: {
    minVersion: 'excel2019',
    alternatives: [
      {
        functionName: 'CONCATENATE/&',
        template: '=A2&", "&A3&", "&A4',
        minVersion: 'excel2010',
        semanticDifferences:
          'Manual concatenation requires listing every cell explicitly and does not automatically ignore empty cells or omit trailing delimiters.',
      },
    ],
  },
  XLOOKUP: {
    minVersion: 'excel2021',
    alternatives: [
      {
        functionName: 'INDEX/MATCH',
        template: '=IFERROR(INDEX(return_range, MATCH(lookup_value, lookup_range, 0)), if_not_found)',
        minVersion: 'excel2010',
        semanticDifferences:
          'No native if_not_found (IFERROR masks all errors, not only #N/A), no reverse search mode, and no native wildcard/next-item match modes equivalent to XLOOKUP.',
      },
      {
        functionName: 'VLOOKUP',
        template: '=VLOOKUP(lookup_value, table_range, col_index, FALSE)',
        minVersion: 'excel2010',
        semanticDifferences:
          'Requires the lookup column to be the leftmost column of table_range, uses a brittle numeric column index, and lacks native if_not_found and reverse search.',
      },
    ],
  },
  FILTER: {
    minVersion: 'excel2021',
    requiresDynamicArrays: true,
    alternatives: [
      {
        functionName: 'INDEX/SMALL/IF',
        template: '=INDEX(array, SMALL(IF(criteria, ROW(array)-MIN(ROW(array))+1), ROWS($A$1:A1)))',
        minVersion: 'excel2010',
        semanticDifferences:
          'Requires legacy CSE array entry and manual copy-down; does not dynamically spill or natively support if_empty without wrapping in IFERROR.',
      },
    ],
  },
  UNIQUE: {
    minVersion: 'excel2021',
    requiresDynamicArrays: true,
    alternatives: [
      {
        functionName: 'INDEX/MATCH/COUNTIF',
        template: '=INDEX(range, MATCH(0, COUNTIF($B$1:B1, range), 0))',
        minVersion: 'excel2010',
        semanticDifferences:
          'Requires legacy CSE array entry, manual drag-down, and does not natively support by_col or exactly_once semantics.',
      },
    ],
  },
  SORT: {
    minVersion: 'excel2021',
    requiresDynamicArrays: true,
  },
};

function looksLikeA1Identifier(name: string): boolean {
  const m = name.match(/^([A-Za-z]{1,3})([0-9]+)$/);
  if (!m) return false;
  let idx = 0;
  for (const ch of m[1].toUpperCase()) {
    idx = idx * 26 + (ch.charCodeAt(0) - 64);
  }
  return idx >= 1 && idx <= 16384;
}

export function formatSheetPrefix(sheetName: string): string {
  const needsQuotes =
    sheetName.length === 0 ||
    /^[0-9]/.test(sheetName) ||
    !/^[A-Za-z0-9_]+$/.test(sheetName) ||
    looksLikeA1Identifier(sheetName);
  if (needsQuotes) {
    return `'${sheetName.replace(/'/g, "''")}'!`;
  }
  return `${sheetName}!`;
}

function formatCellCoords(col: string, row: number, style: ReferenceStyle): string {
  switch (style) {
    case 'absolute':
      return `$${col}$${row}`;
    case 'mixedCol':
      return `$${col}${row}`;
    case 'mixedRow':
      return `${col}$${row}`;
    default:
      return `${col}${row}`;
  }
}

function formatStructuredCol(tableName: string, columnName: string): string {
  if (/[ \[\]#]/.test(columnName)) {
    return `${tableName}[[${columnName}]]`;
  }
  return `${tableName}[${columnName}]`;
}

function formatStructuredRowCell(tableName: string, columnName: string): string {
  if (/[ \[\]#]/.test(columnName)) {
    return `${tableName}[@[${columnName}]]`;
  }
  return `${tableName}[@${columnName}]`;
}

function escapeExcelString(raw: string): string {
  return raw.replace(/"/g, '""');
}

function formatCriteriaLiteral(raw: string): string {
  const trimmed = raw.trim();
  if (trimmed.startsWith('"') && trimmed.endsWith('"') && trimmed.length >= 2) {
    return trimmed;
  }
  return `"${escapeExcelString(trimmed)}"`;
}

function isCrossSheet(a: FormulaTargetSpec, b: FormulaTargetSpec): boolean {
  if (a.kind === 'worksheetColumn' && b.kind === 'worksheetColumn') {
    return a.sheetName.toLowerCase() !== b.sheetName.toLowerCase();
  }
  return false;
}

function extractFunctionNamesLocal(formula: string): string[] {
  const seen = new Set<string>();
  const names: string[] = [];
  let i = 0;

  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      const quote = ch;
      i += 1;
      while (i < formula.length) {
        if (formula[i] === quote) {
          if (formula[i + 1] === quote) {
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        i += 1;
      }
      continue;
    }

    if (/[A-Za-z_]/.test(ch)) {
      const start = i;
      i += 1;
      while (i < formula.length && /[A-Za-z0-9_.]/.test(formula[i])) {
        i += 1;
      }
      const end = i;
      let look = end;
      while (look < formula.length && /\s/.test(formula[look])) {
        look += 1;
      }
      if (formula[look] === '(') {
        const normalized = formula
          .slice(start, end)
          .toUpperCase()
          .replace(/^_XLFN\./, '');
        if (normalized && !seen.has(normalized)) {
          seen.add(normalized);
          names.push(normalized);
        }
      }
      continue;
    }
    i += 1;
  }

  return names;
}

function severityRank(level: SupportLevel): number {
  switch (level) {
    case 'supported':
      return 0;
    case 'conditional':
      return 1;
    case 'unknown':
      return 2;
    case 'unsupported':
      return 3;
  }
}

function checkLocalCompatibility(formula: string, targetVersion: ExcelVersion) {
  const fnNames = extractFunctionNamesLocal(formula);
  const diagnostics: CompatibilityDiagnostic[] = [];
  const unknownFunctions: string[] = [];
  let overallSupport: SupportLevel = 'supported';

  for (const fn of fnNames) {
    const rule = LOCAL_COMPATIBILITY_RULES[fn];
    let diag: CompatibilityDiagnostic;
    if (!rule) {
      unknownFunctions.push(fn);
      diag = {
        functionName: fn,
        targetVersion,
        minSupportedVersion: null,
        supportLevel: 'unknown',
        message: `Function '${fn}' is not in the offline fallback catalog.`,
        requiresDynamicArrays: false,
        alternatives: [],
      };
    } else if (VERSION_RANK[targetVersion] < VERSION_RANK[rule.minVersion]) {
      diag = {
        functionName: fn,
        targetVersion,
        minSupportedVersion: rule.minVersion,
        supportLevel: 'unsupported',
        message: `${fn} requires ${VERSION_LABELS[rule.minVersion]} or newer and is not supported in ${VERSION_LABELS[targetVersion]}. No silent substitution was performed.`,
        requiresDynamicArrays: Boolean(rule.requiresDynamicArrays),
        alternatives: (rule.alternatives ?? []).filter(
          (alt) => VERSION_RANK[targetVersion] >= VERSION_RANK[alt.minVersion],
        ),
      };
    } else {
      diag = {
        functionName: fn,
        targetVersion,
        minSupportedVersion: rule.minVersion,
        supportLevel: 'supported',
        message: `${fn} is supported in ${VERSION_LABELS[targetVersion]}.`,
        requiresDynamicArrays: Boolean(rule.requiresDynamicArrays),
        alternatives: [],
      };
    }
    if (severityRank(diag.supportLevel) > severityRank(overallSupport)) {
      overallSupport = diag.supportLevel;
    }
    diagnostics.push(diag);
  }

  return { targetVersion, overallSupport, diagnostics, unknownFunctions };
}

function resolveTarget(
  spec: FormulaTargetSpec,
  workbook: WorkbookMetadata | null,
  asCell: boolean,
  forcePrefix = false,
): string {
  if (spec.kind === 'explicitRange') {
    const trimmed = spec.range.trim();
    if (asCell && trimmed.includes(':')) {
      return trimmed.split(':')[0].trim();
    }
    return trimmed;
  }

  if (spec.kind === 'structuredTableColumn') {
    return asCell
      ? formatStructuredRowCell(spec.tableName.trim(), spec.columnName.trim())
      : formatStructuredCol(spec.tableName.trim(), spec.columnName.trim());
  }

  if (!workbook) {
    throw new Error(`Worksheet '${spec.sheetName}' was not found in workbook metadata.`);
  }
  const ws = workbook.worksheets.find(
    (w) => w.name.toLowerCase() === spec.sheetName.toLowerCase(),
  );
  if (!ws) {
    throw new Error(`Worksheet '${spec.sheetName}' was not found in workbook metadata.`);
  }
  if (!ws.usedRange) {
    throw new Error(`Worksheet '${ws.name}' is empty and has no usable data range.`);
  }
  const col = ws.columns.find(
    (c) => c.header.toLowerCase() === spec.columnHeader.trim().toLowerCase(),
  );
  if (!col) {
    throw new Error(`Column '${spec.columnHeader}' was not found on worksheet '${ws.name}'.`);
  }

  const startRow = getDataStartRow(ws);
  const endRow = Math.max(ws.usedRange.endRow, startRow);
  const row = spec.rowNumber && spec.rowNumber >= 1 ? spec.rowNumber : startRow;

  if (spec.referenceStyle === 'structuredTable') {
    const tbl =
      spec.tableName && spec.tableName.trim().length > 0
        ? spec.tableName.trim()
        : sanitizeDefaultTableName(ws.name);
    return asCell
      ? formatStructuredRowCell(tbl, col.header)
      : formatStructuredCol(tbl, col.header);
  }

  const prefix = spec.includeSheetPrefix || forcePrefix ? formatSheetPrefix(ws.name) : '';
  if (asCell) {
    return `${prefix}${formatCellCoords(col.columnLetter, row, spec.referenceStyle)}`;
  }

  return `${prefix}${formatCellCoords(col.columnLetter, startRow, spec.referenceStyle)}:${formatCellCoords(col.columnLetter, endRow, spec.referenceStyle)}`;
}

function leftwardVlookupRecommendation(targetVersion: ExcelVersion): string {
  if (VERSION_RANK[targetVersion] >= VERSION_RANK.excel2021) {
    return 'Choose XLOOKUP or INDEX/MATCH instead (no silent substitution was performed).';
  }
  return 'Choose INDEX/MATCH instead (XLOOKUP requires Excel 2021 or newer; no silent substitution was performed).';
}

export function previewAutoAnchorCell(
  form: FormulaBuilderFormState,
  workbook: WorkbookMetadata | null,
): string {
  if (!workbook) return 'Auto';
  const ws = workbook.worksheets.find(
    (w) => w.name.toLowerCase() === form.primarySheet.toLowerCase(),
  );
  if (!ws) return 'Auto';
  const col = ws.columns.find(
    (c) => c.header.toLowerCase() === form.primaryColumn.toLowerCase(),
  );
  if (!col) return 'Auto';
  const row = form.rowNumber >= 1 ? form.rowNumber : getDataStartRow(ws);
  if (form.referenceStyle === 'structuredTable') {
    const tbl = form.tableName.trim() || sanitizeDefaultTableName(ws.name);
    return `Auto: ${formatStructuredRowCell(tbl, col.header)}`;
  }
  return `Auto: ${formatCellCoords(col.columnLetter, row, form.referenceStyle)} from ${ws.name} (Row ${row})`;
}

export function buildFormulaLocally(
  request: FormulaGenerationRequest,
  workbook: WorkbookMetadata | null,
  _activeSheet: string | null,
  _tables: StructuredTableSchema[] = [],
): GeneratedFormula {
  const meta = getTemplateMeta(request.template);
  const resolvedReferences: string[] = [];
  const clauses: FormulaClause[] = [];
  const notes: string[] = [];
  const issues: ValidationIssue[] = [];
  const extraCriteria = (request.extraCriteria ?? []).filter((p) => p.criteria.trim().length > 0);

  const requireSecondary = (): FormulaTargetSpec => {
    if (!request.secondaryTarget) {
      throw new Error("Template requires argument 'secondaryTarget'.");
    }
    return request.secondaryTarget;
  };
  const requireLookup = (): string => {
    const val = request.lookupOrCriteria?.trim() ?? '';
    if (!val) {
      throw new Error("Template requires argument 'lookupOrCriteria'.");
    }
    return val;
  };

  let formula = '';
  switch (request.template) {
    case 'trimCleanText': {
      const cell = resolveTarget(request.primaryTarget, workbook, true);
      resolvedReferences.push(cell);
      clauses.push(
        { label: 'Source Cell', expression: cell, explanation: 'Row-level text cell to clean and normalize.' },
        { label: 'CLEAN(...)', expression: `CLEAN(${cell})`, explanation: 'Strips non-printable ASCII control characters (codes 0-31).' },
        { label: 'TRIM(...)', expression: `TRIM(CLEAN(${cell}))`, explanation: 'Removes leading, trailing, and repeated internal ASCII spaces.' },
      );
      formula = `=TRIM(CLEAN(${cell}))`;
      break;
    }
    case 'properCaseText': {
      const cell = resolveTarget(request.primaryTarget, workbook, true);
      resolvedReferences.push(cell);
      clauses.push(
        { label: 'Source Cell', expression: cell, explanation: 'Row-level text cell to format in Title Case.' },
        { label: 'TRIM(...)', expression: `TRIM(${cell})`, explanation: 'Removes extra leading/trailing spaces before capitalizing.' },
        { label: 'PROPER(...)', expression: `PROPER(TRIM(${cell}))`, explanation: 'Capitalizes the first letter of each word.' },
      );
      formula = `=PROPER(TRIM(${cell}))`;
      break;
    }
    case 'textJoinList': {
      const range = resolveTarget(request.primaryTarget, workbook, false);
      const delim = escapeExcelString(request.fallbackOrDelimiter ?? ', ');
      resolvedReferences.push(range);
      clauses.push(
        { label: 'Delimiter', expression: `"${delim}"`, explanation: 'Separator inserted between non-empty values.' },
        { label: 'Ignore Empty', expression: 'TRUE', explanation: 'Skips blank cells so no duplicate delimiters appear.' },
        { label: 'Source Range', expression: range, explanation: 'Column or range of text items to concatenate.' },
      );
      formula = `=TEXTJOIN("${delim}", TRUE, ${range})`;
      break;
    }
    case 'sumColumn': {
      const range = resolveTarget(request.primaryTarget, workbook, false);
      resolvedReferences.push(range);
      clauses.push({ label: 'Target Range', expression: range, explanation: 'Numeric column values summed by SUM.' });
      formula = `=SUM(${range})`;
      break;
    }
    case 'averageColumn': {
      const range = resolveTarget(request.primaryTarget, workbook, false);
      resolvedReferences.push(range);
      clauses.push({ label: 'Target Range', expression: range, explanation: 'Numeric column values averaged by AVERAGE.' });
      formula = `=AVERAGE(${range})`;
      break;
    }
    case 'countNonEmpty': {
      const range = resolveTarget(request.primaryTarget, workbook, false);
      resolvedReferences.push(range);
      clauses.push({ label: 'Target Range', expression: range, explanation: 'Counts all non-empty cells (text, numbers, booleans, formulas).' });
      formula = `=COUNTA(${range})`;
      break;
    }
    case 'sumIfEquals': {
      const primary = resolveTarget(request.primaryTarget, workbook, false);
      const critExpr = formatCriteriaLiteral(requireLookup());
      const sumSpec = requireSecondary();
      const sumRange = resolveTarget(sumSpec, workbook, false, isCrossSheet(request.primaryTarget, sumSpec));
      resolvedReferences.push(primary, sumRange);
      clauses.push(
        { label: 'Criteria Range', expression: primary, explanation: 'Range tested against the criterion.' },
        { label: 'Criterion', expression: critExpr, explanation: 'Exact value or Excel condition (e.g. >100).' },
        { label: 'Sum Range', expression: sumRange, explanation: 'Corresponding numeric range summed for matching rows.' },
      );
      formula = `=SUMIF(${primary}, ${critExpr}, ${sumRange})`;
      break;
    }
    case 'sumIfsMulti': {
      const sumSpec = requireSecondary();
      const crit1Spec = request.targetKeyTarget ?? request.primaryTarget;
      const cross =
        isCrossSheet(request.primaryTarget, sumSpec) ||
        isCrossSheet(request.primaryTarget, crit1Spec);
      const sumRange = resolveTarget(sumSpec, workbook, false, cross);
      const crit1Range = resolveTarget(crit1Spec, workbook, false, cross);
      const crit1Expr = formatCriteriaLiteral(requireLookup());
      resolvedReferences.push(sumRange, crit1Range);
      clauses.push(
        { label: 'Sum Range', expression: sumRange, explanation: 'Numeric column aggregated when all criteria match.' },
        { label: 'Criteria Pair 1', expression: `${crit1Range}, ${crit1Expr}`, explanation: 'First condition range and criterion.' },
      );
      const args = [sumRange, crit1Range, crit1Expr];
      extraCriteria.forEach((pair, idx) => {
        const pairRange = resolveTarget(pair.target, workbook, false, isCrossSheet(request.primaryTarget, pair.target));
        const pairExpr = formatCriteriaLiteral(pair.criteria);
        resolvedReferences.push(pairRange);
        clauses.push({
          label: `Criteria Pair ${idx + 2}`,
          expression: `${pairRange}, ${pairExpr}`,
          explanation: 'Additional condition required for inclusion.',
        });
        args.push(pairRange, pairExpr);
      });
      formula = `=SUMIFS(${args.join(', ')})`;
      break;
    }
    case 'countIfsMulti': {
      const crit1Range = resolveTarget(request.primaryTarget, workbook, false);
      const crit1Expr = formatCriteriaLiteral(requireLookup());
      resolvedReferences.push(crit1Range);
      clauses.push({
        label: 'Criteria Pair 1',
        expression: `${crit1Range}, ${crit1Expr}`,
        explanation: 'First condition range and criterion.',
      });
      const args = [crit1Range, crit1Expr];
      extraCriteria.forEach((pair, idx) => {
        const pairRange = resolveTarget(pair.target, workbook, false, isCrossSheet(request.primaryTarget, pair.target));
        const pairExpr = formatCriteriaLiteral(pair.criteria);
        resolvedReferences.push(pairRange);
        clauses.push({
          label: `Criteria Pair ${idx + 2}`,
          expression: `${pairRange}, ${pairExpr}`,
          explanation: 'Additional condition required to count the row.',
        });
        args.push(pairRange, pairExpr);
      });
      formula = `=COUNTIFS(${args.join(', ')})`;
      break;
    }
    case 'rowMultiply': {
      const left = resolveTarget(request.primaryTarget, workbook, true);
      const right = resolveTarget(requireSecondary(), workbook, true);
      resolvedReferences.push(left, right);
      clauses.push(
        { label: 'Left Operand', expression: left, explanation: 'First row-level numeric cell.' },
        { label: 'Right Operand', expression: right, explanation: 'Second row-level numeric cell.' },
      );
      formula = `=${left}*${right}`;
      break;
    }
    case 'reconcileVariance': {
      const primary = resolveTarget(request.primaryTarget, workbook, false);
      const secSpec = requireSecondary();
      const secondary = resolveTarget(secSpec, workbook, false, isCrossSheet(request.primaryTarget, secSpec));
      resolvedReferences.push(primary, secondary);
      clauses.push(
        { label: 'Primary Total', expression: `SUM(${primary})`, explanation: 'Sums values from the primary column.' },
        { label: 'Secondary Total', expression: `SUM(${secondary})`, explanation: 'Sums values from the comparison column.' },
        { label: 'ROUND(..., 2)', expression: `ROUND(SUM(${primary})-SUM(${secondary}), 2)`, explanation: 'Rounds the net variance to 2 decimals to avoid floating-point noise.' },
      );
      formula = `=ROUND(SUM(${primary})-SUM(${secondary}), 2)`;
      break;
    }
    case 'xLookupExact': {
      const retSpec = requireSecondary();
      let lookupExpr = '';
      let keyRange = '';
      let retRange = '';
      if (request.targetKeyTarget) {
        const cross =
          isCrossSheet(request.primaryTarget, request.targetKeyTarget) ||
          isCrossSheet(request.primaryTarget, retSpec);
        const explicit = request.lookupOrCriteria?.trim() ?? '';
        if (explicit) {
          lookupExpr = explicit;
        } else {
          const anchor = resolveTarget(request.primaryTarget, workbook, true);
          resolvedReferences.push(anchor);
          lookupExpr = anchor;
        }
        keyRange = resolveTarget(request.targetKeyTarget, workbook, false, cross);
        retRange = resolveTarget(retSpec, workbook, false, cross);
      } else {
        lookupExpr = requireLookup();
        keyRange = resolveTarget(request.primaryTarget, workbook, false);
        retRange = resolveTarget(retSpec, workbook, false, isCrossSheet(request.primaryTarget, retSpec));
      }
      resolvedReferences.push(keyRange, retRange);

      let finalLookup = lookupExpr;
      let finalKeyArray = keyRange;
      if (extraCriteria.length > 0) {
        const lParts = [lookupExpr];
        const kParts = [keyRange];
        for (const pair of extraCriteria) {
          const pairRange = resolveTarget(pair.target, workbook, false, isCrossSheet(request.primaryTarget, pair.target));
          resolvedReferences.push(pairRange);
          lParts.push(pair.criteria.trim());
          kParts.push(pairRange);
        }
        finalLookup = lParts.join('&"|"&');
        finalKeyArray = kParts.join('&"|"&');
        notes.push(
          'Multi-criteria XLOOKUP concatenates keys with "|"; ensure values do not contain literal "|" characters or add a helper key column.',
        );
      }

      clauses.push(
        { label: 'Lookup Value', expression: finalLookup, explanation: 'Key value(s) searched for in the lookup array.' },
        { label: 'Lookup Array', expression: finalKeyArray, explanation: 'Target column(s) scanned for an exact match.' },
        { label: 'Return Array', expression: retRange, explanation: 'Column providing the matched result.' },
      );
      const fallback = request.fallbackOrDelimiter?.trim() ?? '';
      if (fallback) {
        const escaped = escapeExcelString(fallback);
        clauses.push(
          { label: 'If Not Found', expression: `"${escaped}"`, explanation: 'Returned natively when no exact match exists.' },
          { label: 'Match Mode', expression: '0', explanation: 'Enforces exact match.' },
        );
        formula = `=XLOOKUP(${finalLookup}, ${finalKeyArray}, ${retRange}, "${escaped}", 0)`;
      } else {
        formula = `=XLOOKUP(${finalLookup}, ${finalKeyArray}, ${retRange})`;
      }
      break;
    }
    case 'indexMatchExact': {
      const retSpec = requireSecondary();
      let lookupExpr = '';
      let keyRange = '';
      let retRange = '';
      if (request.targetKeyTarget) {
        const cross =
          isCrossSheet(request.primaryTarget, request.targetKeyTarget) ||
          isCrossSheet(request.primaryTarget, retSpec);
        const explicit = request.lookupOrCriteria?.trim() ?? '';
        if (explicit) {
          lookupExpr = explicit;
        } else {
          const anchor = resolveTarget(request.primaryTarget, workbook, true);
          resolvedReferences.push(anchor);
          lookupExpr = anchor;
        }
        keyRange = resolveTarget(request.targetKeyTarget, workbook, false, cross);
        retRange = resolveTarget(retSpec, workbook, false, cross);
      } else {
        lookupExpr = requireLookup();
        keyRange = resolveTarget(request.primaryTarget, workbook, false);
        retRange = resolveTarget(retSpec, workbook, false, isCrossSheet(request.primaryTarget, retSpec));
      }
      resolvedReferences.push(keyRange, retRange);

      if (extraCriteria.length === 0) {
        clauses.push(
          { label: 'MATCH(...)', expression: `MATCH(${lookupExpr}, ${keyRange}, 0)`, explanation: 'Finds the exact 1-based row position of the lookup value.' },
          { label: 'INDEX(...)', expression: `INDEX(${retRange}, ...)`, explanation: 'Returns the cell at that row position from the return column.' },
        );
        formula = `=INDEX(${retRange}, MATCH(${lookupExpr}, ${keyRange}, 0))`;
      } else {
        const condParts = [`(${keyRange}=${lookupExpr})`];
        for (const pair of extraCriteria) {
          const pairRange = resolveTarget(pair.target, workbook, false, isCrossSheet(request.primaryTarget, pair.target));
          resolvedReferences.push(pairRange);
          condParts.push(`(${pairRange}=${pair.criteria.trim()})`);
        }
        const condExpr = condParts.join('*');
        if (VERSION_RANK[request.targetVersion] < VERSION_RANK.excel2021) {
          notes.push(
            'Multi-criteria INDEX/MATCH(1, (cond1)*(cond2), 0) requires legacy Ctrl+Shift+Enter (CSE) array entry in Excel 2019 and earlier.',
          );
        }
        clauses.push(
          { label: 'MATCH(1, ...)', expression: `MATCH(1, ${condExpr}, 0)`, explanation: 'Multiplies boolean condition masks and finds the first matching row.' },
          { label: 'INDEX(...)', expression: `INDEX(${retRange}, ...)`, explanation: 'Returns the matched row value from the return column.' },
        );
        formula = `=INDEX(${retRange}, MATCH(1, ${condExpr}, 0))`;
      }
      break;
    }
    case 'vLookupExact': {
      let lookupExpr = '';
      const keySpec = request.targetKeyTarget ?? request.primaryTarget;
      if (request.targetKeyTarget) {
        const explicit = request.lookupOrCriteria?.trim() ?? '';
        if (explicit) {
          lookupExpr = explicit;
        } else {
          const anchor = resolveTarget(request.primaryTarget, workbook, true);
          resolvedReferences.push(anchor);
          lookupExpr = anchor;
        }
      } else {
        lookupExpr = requireLookup();
      }

      let tableRef = '';
      let colIndex = 2;
      if (
        keySpec.kind === 'worksheetColumn' &&
        request.secondaryTarget?.kind === 'worksheetColumn' &&
        workbook
      ) {
        const sSpec = request.secondaryTarget;
        if (keySpec.sheetName.toLowerCase() !== sSpec.sheetName.toLowerCase()) {
          throw new Error(
            'VLOOKUP requires the Target Key Column and Return Column to reside on the same worksheet.',
          );
        }
        const ws = workbook.worksheets.find(
          (w) => w.name.toLowerCase() === keySpec.sheetName.toLowerCase(),
        );
        if (!ws || !ws.usedRange) {
          throw new Error(`Worksheet '${keySpec.sheetName}' is missing or empty.`);
        }
        const colA = ws.columns.find(
          (c) => c.header.toLowerCase() === keySpec.columnHeader.trim().toLowerCase(),
        );
        const colB = ws.columns.find(
          (c) => c.header.toLowerCase() === sSpec.columnHeader.trim().toLowerCase(),
        );
        if (!colA || !colB) {
          throw new Error('Target Key Column or Return Column was not found on the selected worksheet.');
        }
        if (colB.excelColIndex < colA.excelColIndex) {
          throw new Error(
            `VLOOKUP cannot return column '${colB.header}' (${colB.columnLetter}) to the left of key column '${colA.header}' (${colA.columnLetter}). ${leftwardVlookupRecommendation(request.targetVersion)}`,
          );
        }
        colIndex = colB.excelColIndex - colA.excelColIndex + 1;
        const startRow = getDataStartRow(ws);
        const endRow = Math.max(ws.usedRange.endRow, startRow);
        const forcePrefix =
          Boolean(request.targetKeyTarget) && isCrossSheet(request.primaryTarget, keySpec);
        const prefix = keySpec.includeSheetPrefix || forcePrefix ? formatSheetPrefix(ws.name) : '';
        if (keySpec.referenceStyle === 'structuredTable') {
          const tbl =
            keySpec.tableName && keySpec.tableName.trim().length > 0
              ? keySpec.tableName.trim()
              : sanitizeDefaultTableName(ws.name);
          tableRef =
            colA.excelColIndex === colB.excelColIndex
              ? formatStructuredCol(tbl, colA.header)
              : `${tbl}[[${colA.header}]:[${colB.header}]]`;
        } else {
          tableRef = `${prefix}${formatCellCoords(colA.columnLetter, startRow, keySpec.referenceStyle)}:${formatCellCoords(colB.columnLetter, endRow, keySpec.referenceStyle)}`;
        }
      } else {
        tableRef = resolveTarget(keySpec, workbook, false);
        const parsed = Number.parseInt(request.fallbackOrDelimiter ?? '2', 10);
        colIndex = Number.isInteger(parsed) && parsed >= 1 ? parsed : 2;
      }
      resolvedReferences.push(tableRef);
      clauses.push(
        { label: 'Lookup Value', expression: lookupExpr, explanation: 'Value searched in the leftmost column of table_array.' },
        { label: 'Table Array', expression: tableRef, explanation: 'Contiguous table starting at the lookup key column.' },
        { label: 'Column Index', expression: String(colIndex), explanation: '1-based column offset from the leftmost column of table_array.' },
        { label: 'Exact Match', expression: 'FALSE', explanation: 'Disables approximate matching.' },
      );
      formula = `=VLOOKUP(${lookupExpr}, ${tableRef}, ${colIndex}, FALSE)`;
      break;
    }
    case 'duplicateFlag': {
      const range = resolveTarget(request.primaryTarget, workbook, false);
      const cell = resolveTarget(request.primaryTarget, workbook, true);
      resolvedReferences.push(range, cell);
      clauses.push(
        { label: 'COUNTIF(...)', expression: `COUNTIF(${range}, ${cell})>1`, explanation: 'Counts how many times the current row value appears across the column.' },
        { label: 'IF Label', expression: '"Duplicate" / "Unique"', explanation: 'Flags repeated entries without hiding or altering source data.' },
      );
      formula = `=IF(COUNTIF(${range}, ${cell})>1, "Duplicate", "Unique")`;
      break;
    }
    case 'missingOrErrorAudit': {
      const cell = resolveTarget(request.primaryTarget, workbook, true);
      resolvedReferences.push(cell);
      clauses.push(
        { label: 'Blank Check', expression: `ISBLANK(${cell})`, explanation: 'Labels completely empty cells as "Missing".' },
        { label: 'Error Check', expression: `ISERROR(${cell})`, explanation: 'Labels Excel errors (#N/A, #DIV/0!, #VALUE!, etc.) as "Error".' },
        { label: 'Valid Fallback', expression: '"OK"', explanation: 'Returns "OK" when the cell is populated and error-free.' },
      );
      formula = `=IF(ISBLANK(${cell}), "Missing", IF(ISERROR(${cell}), "Error", "OK"))`;
      break;
    }
    case 'filterByEquality': {
      const primary = resolveTarget(request.primaryTarget, workbook, false);
      const criteria = requireLookup();
      const arrSpec = requireSecondary();
      const arr = resolveTarget(arrSpec, workbook, false, isCrossSheet(request.primaryTarget, arrSpec));
      resolvedReferences.push(primary, arr);
      clauses.push(
        { label: 'Array', expression: arr, explanation: 'Rows or columns returned when the include test is TRUE.' },
        { label: 'Include Mask', expression: `${primary}=${criteria}`, explanation: 'Boolean condition selecting matching rows dynamically.' },
      );
      const ifEmpty = request.fallbackOrDelimiter?.trim() ?? '';
      if (ifEmpty) {
        const escaped = escapeExcelString(ifEmpty);
        clauses.push({ label: 'If Empty', expression: `"${escaped}"`, explanation: 'Value returned when zero rows match.' });
        formula = `=FILTER(${arr}, ${primary}=${criteria}, "${escaped}")`;
      } else {
        formula = `=FILTER(${arr}, ${primary}=${criteria})`;
      }
      break;
    }
    case 'uniqueValues': {
      const range = resolveTarget(request.primaryTarget, workbook, false);
      resolvedReferences.push(range);
      clauses.push({ label: 'Source Range', expression: range, explanation: 'Returns distinct values spilling dynamically down the column.' });
      formula = `=UNIQUE(${range})`;
      break;
    }
    case 'sortColumn': {
      const range = resolveTarget(request.primaryTarget, workbook, false);
      resolvedReferences.push(range);
      clauses.push(
        { label: 'Source Range', expression: range, explanation: 'Array or column sorted dynamically.' },
        { label: 'Sort Index / Order', expression: '1, 1', explanation: 'Sorts by the 1st column in ascending order.' },
      );
      formula = `=SORT(${range}, 1, 1)`;
      break;
    }
  }

  if (!formula.startsWith('=')) {
    issues.push({
      code: 'MISSING_LEADING_EQUALS',
      severity: 'error',
      message: "Formula must start with '='.",
      reference: null,
    });
  }

  const compatibility = checkLocalCompatibility(formula, request.targetVersion);
  if (compatibility.overallSupport === 'unsupported') {
    notes.push(
      `Requested formula was preserved as written without silent substitution, even though one or more functions are unsupported in ${VERSION_LABELS[request.targetVersion]}. Review compatibility diagnostics for non-substituting alternatives and semantic differences.`,
    );
  }

  return {
    formula,
    template: request.template,
    intent: meta.intent,
    resolvedReferences,
    clauses,
    compatibility,
    validation: {
      isValid: !issues.some((i) => i.severity === 'error'),
      issues,
      references: [],
    },
    notes,
  };
}
