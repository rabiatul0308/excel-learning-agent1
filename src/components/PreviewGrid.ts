import type { PreviewCell, WorksheetMetadata } from '../types/workbook';
import {
  escapeHtml,
  formatNumber,
  getCellTypeLabel,
  getTypeBadgeClass,
} from '../utils/format';

export interface PreviewGridProps {
  worksheet: WorksheetMetadata;
  selectedCell: PreviewCell | null;
}

export function renderPreviewGrid({
  worksheet,
  selectedCell,
}: PreviewGridProps): string {
  if (worksheet.isEmpty || worksheet.preview.rows.length === 0) {
    return `
      <div class="panel-empty-state">
        <h3>This worksheet is empty</h3>
        <p>No populated cells or formulas were detected in <strong>${escapeHtml(worksheet.name)}</strong>.</p>
      </div>
    `;
  }

  const { preview } = worksheet;

  const inspectorHtml = selectedCell
    ? `
      <div class="cell-inspector" aria-label="Selected cell inspector">
        <span class="inspector-ref">${escapeHtml(selectedCell.cellRef)}</span>
        <span class="type-badge ${getTypeBadgeClass(selectedCell.valueType)}">${escapeHtml(getCellTypeLabel(selectedCell.valueType))}</span>
        <span class="inspector-expr">
          ${
            selectedCell.formula
              ? `<code class="inspector-formula">${escapeHtml(selectedCell.formula)}</code>${
                  selectedCell.displayValue
                    ? `<span class="inspector-cached">→ ${escapeHtml(selectedCell.displayValue)}</span>`
                    : `<span class="inspector-muted">(no cached value stored)</span>`
                }`
              : selectedCell.displayValue
                ? escapeHtml(selectedCell.displayValue)
                : `<span class="inspector-muted">(empty cell)</span>`
          }
        </span>
      </div>
    `
    : `
      <div class="cell-inspector is-placeholder" aria-label="Selected cell inspector">
        <span class="inspector-muted">Click any cell below to inspect its reference, data type, value, or formula.</span>
      </div>
    `;

  const truncationNotices: string[] = [];
  if (preview.truncatedRows) {
    truncationNotices.push(
      `showing first ${formatNumber(preview.displayedRowCount)} of ${formatNumber(worksheet.usedRowCount)} rows`,
    );
  }
  if (preview.truncatedCols) {
    truncationNotices.push(
      `showing first ${formatNumber(preview.displayedColCount)} of ${formatNumber(worksheet.usedColCount)} columns`,
    );
  }
  const truncationHtml =
    truncationNotices.length > 0
      ? `<div class="truncation-banner">Preview bounded for performance: ${escapeHtml(truncationNotices.join(' · '))}.</div>`
      : '';

  const colHeaders = preview.columnLetters
    .map((letter) => `<th scope="col" class="grid-col-header">${escapeHtml(letter)}</th>`)
    .join('');

  const bodyRows = preview.rows
    .map((row) => {
      const cellsHtml = row.cells
        .map((cell) => {
          const isSelected = selectedCell?.cellRef === cell.cellRef;
          const isNumeric = cell.valueType === 'integer' || cell.valueType === 'float';
          const isBool = cell.valueType === 'boolean';
          const isErr = cell.valueType === 'error';
          const classes = ['grid-cell'];
          if (isNumeric) classes.push('cell-align-right');
          if (isBool) classes.push('cell-boolean');
          if (isErr) classes.push('cell-error');
          if (cell.formula) classes.push('cell-has-formula');
          if (isSelected) classes.push('is-selected');

          let inner = '';
          if (cell.displayValue) {
            inner = `<span class="cell-text">${escapeHtml(cell.displayValue)}</span>`;
          } else if (cell.formula) {
            inner = `<span class="cell-formula-placeholder">${escapeHtml(cell.formula)}</span>`;
          }

          const fxIndicator = cell.formula ? '<span class="cell-fx-dot" title="Contains formula"></span>' : '';

          return `<td class="${classes.join(' ')}" data-action="select-cell" data-cell-ref="${escapeHtml(cell.cellRef)}" title="${escapeHtml(cell.formula ? `${cell.cellRef}: ${cell.formula}` : `${cell.cellRef}`)}">${fxIndicator}${inner}</td>`;
        })
        .join('');

      return `
        <tr class="${row.isHeaderRow ? 'is-header-row' : ''}">
          <th scope="row" class="grid-row-header">${row.rowNumber}</th>
          ${cellsHtml}
        </tr>
      `;
    })
    .join('');

  return `
    <div class="preview-panel">
      ${inspectorHtml}
      ${truncationHtml}
      <div class="grid-scroll-container">
        <table class="excel-grid">
          <thead>
            <tr>
              <th class="grid-corner" aria-label="Row number"></th>
              ${colHeaders}
            </tr>
          </thead>
          <tbody>
            ${bodyRows}
          </tbody>
        </table>
      </div>
    </div>
  `;
}
