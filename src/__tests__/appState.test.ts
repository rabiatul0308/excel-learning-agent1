import { describe, expect, it, vi } from 'vitest';
import { AppState } from '../state/appState';
import type { WorkbookMetadata } from '../types/workbook';

function makeWorkbook(): WorkbookMetadata {
  return {
    fileName: 'demo.xlsx',
    filePath: 'C:\\demo.xlsx',
    format: 'xlsx',
    fileSizeBytes: 1024,
    sheetCount: 2,
    totalUsedCells: 10,
    totalFormulas: 1,
    hasData: true,
    scanDurationMs: 5,
    warnings: [],
    worksheets: [
      {
        index: 0,
        name: 'First',
        kind: 'worksheet',
        visibility: 'visible',
        isEmpty: false,
        usedRange: { a1Notation: 'A1:B2', startRow: 1, startCol: 1, endRow: 2, endCol: 2 },
        usedRowCount: 2,
        usedColCount: 2,
        nonEmptyRowCount: 2,
        nonEmptyCellCount: 4,
        dataRowCount: 1,
        hasDetectedHeaders: true,
        headerRowNumber: 1,
        columns: [],
        formulaCount: 1,
        formulas: [],
        formulasTruncated: false,
        preview: {
          columnLetters: ['A', 'B'],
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
        name: 'Second',
        kind: 'worksheet',
        visibility: 'hidden',
        isEmpty: true,
        usedRange: null,
        usedRowCount: 0,
        usedColCount: 0,
        nonEmptyRowCount: 0,
        nonEmptyCellCount: 0,
        dataRowCount: 0,
        hasDetectedHeaders: false,
        headerRowNumber: null,
        columns: [],
        formulaCount: 0,
        formulas: [],
        formulasTruncated: false,
        preview: {
          columnLetters: [],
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

describe('AppState', () => {
  it('loads a workbook, switches worksheets and tabs, and clears selected cell', () => {
    const state = new AppState();
    const listener = vi.fn();
    const unsub = state.subscribe(listener);

    state.setWorkbook(makeWorkbook());
    expect(state.getActiveWorksheet()?.name).toBe('First');
    expect(state.getSnapshot().activeTab).toBe('preview');

    state.selectCell({
      cellRef: 'B2',
      col: 2,
      columnLetter: 'B',
      displayValue: '42',
      valueType: 'integer',
      formula: '=A2*2',
    });
    expect(state.getSnapshot().selectedCell?.cellRef).toBe('B2');

    state.selectWorksheet(1);
    expect(state.getActiveWorksheet()?.name).toBe('Second');
    expect(state.getSnapshot().selectedCell).toBeNull();

    state.selectTab('formulas');
    expect(state.getSnapshot().activeTab).toBe('formulas');

    // Out-of-range worksheet index is ignored
    state.selectWorksheet(99);
    expect(state.getSnapshot().activeSheetIndex).toBe(1);

    state.closeWorkbook();
    expect(state.getSnapshot().workbook).toBeNull();
    expect(state.getActiveWorksheet()).toBeNull();

    unsub();
    expect(listener).toHaveBeenCalled();
  });

  it('stores errors and clears loading indicator', () => {
    const state = new AppState();
    state.setLoading(true);
    expect(state.getSnapshot().isLoading).toBe(true);

    state.setError({
      code: 'encryptedWorkbook',
      title: 'Encrypted',
      message: 'Password required',
      details: null,
      filePath: 'C:\\secret.xlsx',
    });
    expect(state.getSnapshot().isLoading).toBe(false);
    expect(state.getSnapshot().error?.code).toBe('encryptedWorkbook');
  });
});
