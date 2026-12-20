export type ExcelVersion =
  | 'excel2010'
  | 'excel2013'
  | 'excel2016'
  | 'excel2019'
  | 'excel2021'
  | 'microsoft365';

export type SupportLevel = 'supported' | 'conditional' | 'unsupported' | 'unknown';

export type FormulaCategory =
  | 'legacy'
  | 'lookupAndReference'
  | 'logical'
  | 'mathAndStat'
  | 'textAndDate'
  | 'financialAndDatabase'
  | 'engineeringAndInfo'
  | 'compatibility'
  | 'dynamicArray';

export type FormulaIntent =
  | 'basicCleanup'
  | 'mathReconciliation'
  | 'crossSheetLookup'
  | 'duplicateAnomalyAudit'
  | 'dynamicArray';

export type ReferenceStyle =
  | 'a1'
  | 'absolute'
  | 'mixedCol'
  | 'mixedRow'
  | 'structuredTable';

export type FormulaTemplateKind =
  | 'trimCleanText'
  | 'properCaseText'
  | 'textJoinList'
  | 'sumColumn'
  | 'averageColumn'
  | 'countNonEmpty'
  | 'sumIfEquals'
  | 'sumIfsMulti'
  | 'countIfsMulti'
  | 'rowMultiply'
  | 'reconcileVariance'
  | 'xLookupExact'
  | 'indexMatchExact'
  | 'vLookupExact'
  | 'duplicateFlag'
  | 'missingOrErrorAudit'
  | 'filterByEquality'
  | 'uniqueValues'
  | 'sortColumn';

export type FormulaTargetSpec =
  | {
      kind: 'worksheetColumn';
      sheetName: string;
      columnHeader: string;
      includeSheetPrefix: boolean;
      referenceStyle: ReferenceStyle;
      tableName: string | null;
      rowNumber: number | null;
    }
  | {
      kind: 'explicitRange';
      range: string;
    }
  | {
      kind: 'structuredTableColumn';
      tableName: string;
      columnName: string;
    };

export interface CriteriaPairSpec {
  target: FormulaTargetSpec;
  criteria: string;
}

export interface FormulaGenerationRequest {
  template: FormulaTemplateKind;
  targetVersion: ExcelVersion;
  primaryTarget: FormulaTargetSpec;
  secondaryTarget: FormulaTargetSpec | null;
  targetKeyTarget?: FormulaTargetSpec | null;
  lookupOrCriteria: string | null;
  fallbackOrDelimiter: string | null;
  extraCriteria?: CriteriaPairSpec[];
}

export interface FormulaClause {
  label: string;
  expression: string;
  explanation: string;
}

export interface AlternativeSuggestion {
  functionName: string;
  template: string;
  minVersion: ExcelVersion;
  semanticDifferences: string;
}

export interface CompatibilityDiagnostic {
  functionName: string;
  targetVersion: ExcelVersion;
  minSupportedVersion: ExcelVersion | null;
  supportLevel: SupportLevel;
  message: string;
  requiresDynamicArrays: boolean;
  alternatives: AlternativeSuggestion[];
}

export interface CompatibilityReport {
  targetVersion: ExcelVersion;
  overallSupport: SupportLevel;
  diagnostics: CompatibilityDiagnostic[];
  unknownFunctions: string[];
}

export type ValidationSeverity = 'error' | 'warning';

export interface ValidationIssue {
  code: string;
  severity: ValidationSeverity;
  message: string;
  reference: string | null;
}

export type ReferenceKind =
  | {
      kind: 'cell';
      sheet: string | null;
      col: string;
      row: number;
      absCol: boolean;
      absRow: boolean;
    }
  | {
      kind: 'range';
      sheet: string | null;
      startCol: string;
      startRow: number;
      endCol: string;
      endRow: number;
    }
  | {
      kind: 'structuredTable';
      table: string;
      itemSpecifiers: string[];
      column: string | null;
      endColumn: string | null;
    };

export interface ValidationResult {
  isValid: boolean;
  issues: ValidationIssue[];
  references: ReferenceKind[];
}

export interface GeneratedFormula {
  formula: string;
  template: FormulaTemplateKind;
  intent: FormulaIntent;
  resolvedReferences: string[];
  clauses: FormulaClause[];
  compatibility: CompatibilityReport;
  validation: ValidationResult;
  notes: string[];
}

export interface ParameterSpec {
  name: string;
  description: string;
  required: boolean;
}

export interface FormulaCatalogEntry {
  name: string;
  category: FormulaCategory;
  summary: string;
  syntax: string;
  parameters: ParameterSpec[];
  minVersion: ExcelVersion;
  requiresDynamicArrays: boolean;
  caveat: string | null;
  alternatives: AlternativeSuggestion[];
}

export interface StructuredTableSchema {
  name: string;
  sheetName: string | null;
  columns: string[];
}

export interface FormulaBuilderFormState {
  intent: FormulaIntent;
  template: FormulaTemplateKind;
  targetVersion: ExcelVersion;
  referenceStyle: ReferenceStyle;
  tableName: string;
  primarySheet: string;
  primaryColumn: string;
  secondarySheet: string;
  targetKeyColumn: string;
  secondaryColumn: string;
  includeSheetPrefix: boolean;
  rowNumber: number;
  lookupOrCriteria: string;
  fallbackOrDelimiter: string;
  extraCriteriaEnabled: boolean;
  extraCriteriaSheet: string;
  extraCriteriaColumn: string;
  extraCriteriaValue: string;
}
