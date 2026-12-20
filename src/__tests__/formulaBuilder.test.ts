import { describe, expect, it } from 'vitest';

import { renderFormulaBuilder } from '../components/FormulaBuilder';
import { AppState } from '../state/appState';
import type { WorkbookMetadata } from '../types/workbook';
import {
  buildFormulaLocally,
  buildGenerationRequestFromForm,
  createDefaultFormulaBuilderState,
  formatSheetPrefix,
} from '../utils/formulaBuilder';

function makeCol(
  index: number,
  excelColIndex: number,
  columnLetter: string,
  header: string,
  inferredType: 'text' | 'number',
) {
  return {
    index,
    excelColIndex,
    columnLetter,
    header,
    isDetectedHeader: true,
    inferredType,
    typeBreakdown: {
      text: inferredType === 'text' ? 6 : 0,
      integer: 0,
      float: inferredType === 'number' ? 6 : 0,
      boolean: 0,
      datetime: 0,
      error: 0,
      empty: 0,
    },
    nonEmptyCount: 6,
    emptyCount: 0,
    formulaCount: 0,
    sampleValues: [],
  };
}

function makeWorkbook(): WorkbookMetadata {
  return {
    fileName: 'scm.xlsx',
    filePath: 'C:\\temp\\scm.xlsx',
    format: 'xlsx',
    fileSizeBytes: 2048,
    sheetCount: 2,
    totalUsedCells: 100,
    totalFormulas: 0,
    hasData: true,
    scanDurationMs: 4,
    warnings: [],
    worksheets: [
      {
        index: 0,
        name: 'SCM_TX_530',
        kind: 'worksheet',
        visibility: 'visible',
        isEmpty: false,
        usedRange: { a1Notation: 'A4:D20', startRow: 4, startCol: 1, endRow: 20, endCol: 4 },
        usedRowCount: 17,
        usedColCount: 4,
        nonEmptyRowCount: 17,
        nonEmptyCellCount: 68,
        dataRowCount: 16,
        hasDetectedHeaders: true,
        headerRowNumber: 4,
        columns: [
          makeCol(0, 1, 'A', 'DocNo', 'text'),
          makeCol(1, 2, 'B', 'PartCode', 'text'),
          makeCol(2, 3, 'C', 'Plant', 'text'),
          makeCol(3, 4, 'D', 'Qty', 'number'),
        ],
        formulaCount: 0,
        formulas: [],
        formulasTruncated: false,
        preview: {
          columnLetters: ['A', 'B', 'C', 'D'],
          rows: [],
          truncatedRows: false,
          truncatedCols: false,
          displayedRowCount: 0,
          displayedColCount: 0,
          maxPreviewRows: 200,
          maxPreviewCols: 50,
        },
        warnings: [],
      },
      {
        index: 1,
        name: '2026 Master Parts',
        kind: 'worksheet',
        visibility: 'visible',
        isEmpty: false,
        usedRange: { a1Notation: 'A1:D12', startRow: 1, startCol: 1, endRow: 12, endCol: 4 },
        usedRowCount: 12,
        usedColCount: 4,
        nonEmptyRowCount: 12,
        nonEmptyCellCount: 48,
        dataRowCount: 11,
        hasDetectedHeaders: true,
        headerRowNumber: 1,
        columns: [
          makeCol(0, 1, 'A', 'Category', 'text'),
          makeCol(1, 2, 'B', 'SKU', 'text'),
          makeCol(2, 3, 'C', 'Vendor', 'text'),
          makeCol(3, 4, 'D', 'UnitCost', 'number'),
        ],
        formulaCount: 0,
        formulas: [],
        formulasTruncated: false,
        preview: {
          columnLetters: ['A', 'B', 'C', 'D'],
          rows: [],
          truncatedRows: false,
          truncatedCols: false,
          displayedRowCount: 0,
          displayedColCount: 0,
          maxPreviewRows: 200,
          maxPreviewCols: 50,
        },
        warnings: [],
      },
    ],
  };
}

describe('Formula Builder cross-sheet, reference styles & UI', () => {
  it('resolves A1, Absolute, MixedCol ($A5), MixedRow (A$5), Structured Table & quoted sheet names', () => {
    const wb = makeWorkbook();
    const base = createDefaultFormulaBuilderState(wb, 0);

    expect(formatSheetPrefix('Q1')).toBe("'Q1'!");
    expect(formatSheetPrefix('2026 Master Parts')).toBe("'2026 Master Parts'!");
    expect(formatSheetPrefix('SCM_TX_530')).toBe('SCM_TX_530!');

    const mixedCol = buildFormulaLocally(
      buildGenerationRequestFromForm(
        { ...base, primaryColumn: 'Qty', referenceStyle: 'mixedCol', includeSheetPrefix: false },
        wb,
      ),
      wb,
      'SCM_TX_530',
    );
    expect(mixedCol.formula).toBe('=SUM($D5:$D20)');

    const mixedRow = buildFormulaLocally(
      buildGenerationRequestFromForm(
        { ...base, primaryColumn: 'Qty', referenceStyle: 'mixedRow', includeSheetPrefix: false },
        wb,
      ),
      wb,
      'SCM_TX_530',
    );
    expect(mixedRow.formula).toBe('=SUM(D$5:D$20)');

    const abs = buildFormulaLocally(
      buildGenerationRequestFromForm(
        { ...base, primaryColumn: 'Qty', referenceStyle: 'absolute', includeSheetPrefix: true },
        wb,
      ),
      wb,
      'SCM_TX_530',
    );
    expect(abs.formula).toBe('=SUM(SCM_TX_530!$D$5:$D$20)');

    const tbl = buildFormulaLocally(
      buildGenerationRequestFromForm(
        { ...base, primaryColumn: 'Qty', referenceStyle: 'structuredTable', tableName: 'TxTbl' },
        wb,
      ),
      wb,
      'SCM_TX_530',
    );
    expect(tbl.formula).toBe('=SUM(TxTbl[Qty])');
  });

  it('builds true cross-sheet lookups using each sheet header_row + 1', () => {
    const wb = makeWorkbook();
    const base = createDefaultFormulaBuilderState(wb, 0);

    expect(base.secondarySheet).toBe('2026 Master Parts');
    expect(base.rowNumber).toBe(5); // header row 4 + 1

    const xlookup = buildFormulaLocally(
      buildGenerationRequestFromForm(
        {
          ...base,
          intent: 'crossSheetLookup',
          template: 'xLookupExact',
          targetVersion: 'excel2021',
          referenceStyle: 'absolute',
          primaryColumn: 'PartCode',
          secondarySheet: '2026 Master Parts',
          targetKeyColumn: 'SKU',
          secondaryColumn: 'UnitCost',
          lookupOrCriteria: '',
          fallbackOrDelimiter: 'Missing',
        },
        wb,
      ),
      wb,
      'SCM_TX_530',
    );
    expect(xlookup.formula).toBe(
      "=XLOOKUP($B$5, '2026 Master Parts'!$B$2:$B$12, '2026 Master Parts'!$D$2:$D$12, \"Missing\", 0)",
    );

    const vlookup = buildFormulaLocally(
      buildGenerationRequestFromForm(
        {
          ...base,
          intent: 'crossSheetLookup',
          template: 'vLookupExact',
          targetVersion: 'excel2019',
          referenceStyle: 'a1',
          primaryColumn: 'PartCode',
          secondarySheet: '2026 Master Parts',
          targetKeyColumn: 'SKU',
          secondaryColumn: 'UnitCost',
          lookupOrCriteria: '',
        },
        wb,
      ),
      wb,
      'SCM_TX_530',
    );
    expect(vlookup.formula).toBe("=VLOOKUP(B5, '2026 Master Parts'!B2:D12, 3, FALSE)");
  });

  it('supports SUMIFS/COUNTIFS multi-criteria and version-aware leftward VLOOKUP errors', () => {
    const wb = makeWorkbook();
    const base = createDefaultFormulaBuilderState(wb, 0);

    const sumifs = buildFormulaLocally(
      buildGenerationRequestFromForm(
        {
          ...base,
          intent: 'mathReconciliation',
          template: 'sumIfsMulti',
          primaryColumn: 'PartCode',
          secondarySheet: 'SCM_TX_530',
          secondaryColumn: 'Qty',
          lookupOrCriteria: 'P-100',
          extraCriteriaEnabled: true,
          extraCriteriaSheet: 'SCM_TX_530',
          extraCriteriaColumn: 'Plant',
          extraCriteriaValue: 'JKT',
        },
        wb,
      ),
      wb,
      'SCM_TX_530',
    );
    expect(sumifs.formula).toBe('=SUMIFS(D5:D20, B5:B20, "P-100", C5:C20, "JKT")');

    const countifs = buildFormulaLocally(
      buildGenerationRequestFromForm(
        {
          ...base,
          intent: 'mathReconciliation',
          template: 'countIfsMulti',
          primaryColumn: 'PartCode',
          lookupOrCriteria: 'P-100',
          extraCriteriaEnabled: true,
          extraCriteriaSheet: 'SCM_TX_530',
          extraCriteriaColumn: 'Plant',
          extraCriteriaValue: 'JKT',
        },
        wb,
      ),
      wb,
      'SCM_TX_530',
    );
    expect(countifs.formula).toBe('=COUNTIFS(B5:B20, "P-100", C5:C20, "JKT")');

    expect(() =>
      buildFormulaLocally(
        buildGenerationRequestFromForm(
          {
            ...base,
            intent: 'crossSheetLookup',
            template: 'vLookupExact',
            targetVersion: 'excel2019',
            primaryColumn: 'PartCode',
            secondarySheet: '2026 Master Parts',
            targetKeyColumn: 'SKU',
            secondaryColumn: 'Category',
          },
          wb,
        ),
        wb,
        'SCM_TX_530',
      ),
    ).toThrow(/INDEX\/MATCH/);

    expect(() =>
      buildFormulaLocally(
        buildGenerationRequestFromForm(
          {
            ...base,
            intent: 'crossSheetLookup',
            template: 'vLookupExact',
            targetVersion: 'excel2021',
            primaryColumn: 'PartCode',
            secondarySheet: '2026 Master Parts',
            targetKeyColumn: 'SKU',
            secondaryColumn: 'Category',
          },
          wb,
        ),
        wb,
        'SCM_TX_530',
      ),
    ).toThrow(/XLOOKUP/);
  });

  it('renders copyable preview, clause breakdown, and XSS-safe sheet names', () => {
    const wb = makeWorkbook();
    wb.worksheets[1].name = '<script>Targets</script>';
    const state = new AppState();
    state.setWorkbook(wb);
    state.selectTab('builder');
    const snap = state.getSnapshot();

    const html = renderFormulaBuilder({
      workbook: wb,
      activeWorksheet: wb.worksheets[0],
      form: snap.formulaBuilder!,
      result: snap.generatedFormula,
      error: null,
      copyNotice: null,
    });

    expect(html).not.toContain('<script>Targets</script>');
    expect(html).toContain('&lt;script&gt;Targets&lt;/script&gt;');
    expect(html).toContain('Header row 4');
    expect(html).toContain('Data starts row 5');
    expect(html).toContain('Copy Formula');
    expect(html).toContain('Clause Breakdown');
  });
});
