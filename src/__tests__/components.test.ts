import { describe, expect, it } from 'vitest';
import { renderColumnsTable } from '../components/ColumnsTable';
import { renderErrorBanner } from '../components/ErrorBanner';
import { renderFormulasTable } from '../components/FormulasTable';
import { renderPreviewGrid } from '../components/PreviewGrid';
import { renderWorkbookSidebar } from '../components/WorkbookSidebar';
import { renderWorksheetSummary } from '../components/WorksheetSummary';
import type { WorkbookMetadata } from '../types/workbook';

function sampleWorkbook(): WorkbookMetadata {
  return {
    fileName: 'report<1>.xlsx',
    filePath: 'C:\\temp\\report<1>.xlsx',
    format: 'xlsx',
    fileSizeBytes: 4096,
    sheetCount: 1,
    totalUsedCells: 4,
    totalFormulas: 1,
    hasData: true,
    scanDurationMs: 12,
    warnings: ['Macro warning <test>'],
    worksheets: [
      {
        index: 0,
        name: '<script>Sheet</script>',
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
        columns: [
          {
            index: 0,
            excelColIndex: 1,
            columnLetter: 'A',
            header: 'Item',
            isDetectedHeader: true,
            inferredType: 'text',
            typeBreakdown: { text: 1, integer: 0, float: 0, boolean: 0, datetime: 0, error: 0, empty: 0 },
            nonEmptyCount: 1,
            emptyCount: 0,
            formulaCount: 0,
            sampleValues: ['<b>Widget</b>'],
          },
          {
            index: 1,
            excelColIndex: 2,
            columnLetter: 'B',
            header: 'Total',
            isDetectedHeader: true,
            inferredType: 'integer',
            typeBreakdown: { text: 0, integer: 1, float: 0, boolean: 0, datetime: 0, error: 0, empty: 0 },
            nonEmptyCount: 1,
            emptyCount: 0,
            formulaCount: 1,
            sampleValues: ['20'],
          },
        ],
        formulaCount: 1,
        formulas: [
          {
            cellRef: 'B2',
            row: 2,
            col: 2,
            columnLetter: 'B',
            formula: '=10*2',
            cachedValue: '20',
            cachedValueType: 'integer',
          },
        ],
        formulasTruncated: false,
        preview: {
          columnLetters: ['A', 'B'],
          rows: [
            {
              rowNumber: 1,
              isHeaderRow: true,
              cells: [
                { cellRef: 'A1', col: 1, columnLetter: 'A', displayValue: 'Item', valueType: 'text', formula: null },
                { cellRef: 'B1', col: 2, columnLetter: 'B', displayValue: 'Total', valueType: 'text', formula: null },
              ],
            },
            {
              rowNumber: 2,
              isHeaderRow: false,
              cells: [
                { cellRef: 'A2', col: 1, columnLetter: 'A', displayValue: '<b>Widget</b>', valueType: 'text', formula: null },
                { cellRef: 'B2', col: 2, columnLetter: 'B', displayValue: '20', valueType: 'integer', formula: '=10*2' },
              ],
            },
          ],
          truncatedRows: false,
          truncatedCols: false,
          displayedRowCount: 2,
          displayedColCount: 2,
          maxPreviewRows: 200,
          maxPreviewCols: 50,
        },
        warnings: [],
      },
    ],
  };
}

describe('frontend components', () => {
  it('escapes untrusted workbook text across sidebar, summary, grid, columns, and formulas', () => {
    const wb = sampleWorkbook();
    const ws = wb.worksheets[0];

    const sidebar = renderWorkbookSidebar({ workbook: wb, activeSheetIndex: 0 });
    expect(sidebar).not.toContain('<script>Sheet</script>');
    expect(sidebar).toContain('&lt;script&gt;Sheet&lt;/script&gt;');
    expect(sidebar).toContain('report&lt;1&gt;.xlsx');

    const summary = renderWorksheetSummary({ worksheet: ws, activeTab: 'preview' });
    expect(summary).toContain('A1:B2');
    expect(summary).not.toContain('<script>Sheet</script>');

    const grid = renderPreviewGrid({ worksheet: ws, selectedCell: ws.preview.rows[1].cells[1] });
    expect(grid).not.toContain('<b>Widget</b>');
    expect(grid).toContain('&lt;b&gt;Widget&lt;/b&gt;');
    expect(grid).toContain('=10*2');
    expect(grid).toContain('is-selected');

    const cols = renderColumnsTable(ws);
    expect(cols).toContain('Item');
    expect(cols).toContain('Integer');
    expect(cols).not.toContain('<b>Widget</b>');

    const formulas = renderFormulasTable(ws);
    expect(formulas).toContain('B2');
    expect(formulas).toContain('=10*2');
  });

  it('renders structured error banner with escaped technical details', () => {
    const html = renderErrorBanner({
      code: 'invalidWorkbook',
      title: 'Invalid or Corrupted Workbook',
      message: 'Could not read workbook.',
      details: '<xml>boom</xml>',
      filePath: 'C:\\bad.xlsx',
    });

    expect(html).toContain('Invalid or Corrupted Workbook');
    expect(html).toContain('invalidWorkbook');
    expect(html).not.toContain('<xml>boom</xml>');
    expect(html).toContain('&lt;xml&gt;boom&lt;/xml&gt;');
  });
});
