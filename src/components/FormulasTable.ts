import type { WorksheetMetadata } from '../types/workbook';
import {
  escapeHtml,
  formatNumber,
  getCellTypeLabel,
  getTypeBadgeClass,
} from '../utils/format';

export function renderFormulasTable(worksheet: WorksheetMetadata): string {
  if (worksheet.formulaCount === 0) {
    return `
      <div class="panel-empty-state">
        <h3>No formulas detected</h3>
        <p>No formula expressions were found in <strong>${escapeHtml(worksheet.name)}</strong>.</p>
      </div>
    `;
  }

  const truncationHtml = worksheet.formulasTruncated
    ? `<div class="truncation-banner">Showing first ${formatNumber(worksheet.formulas.length)} of ${formatNumber(worksheet.formulaCount)} formula cells.</div>`
    : '';

  const rowsHtml = worksheet.formulas
    .map((entry) => {
      const cached =
        entry.cachedValue !== null
          ? escapeHtml(entry.cachedValue)
          : '<span class="muted-inline">Not cached</span>';

      return `
        <tr>
          <td class="col-letter-cell"><code>${escapeHtml(entry.cellRef)}</code></td>
          <td class="formula-expr-cell"><code>${escapeHtml(entry.formula)}</code></td>
          <td class="tabular-cell">${cached}</td>
          <td>
            <span class="type-badge ${getTypeBadgeClass(entry.cachedValueType)}">
              ${escapeHtml(getCellTypeLabel(entry.cachedValueType))}
            </span>
          </td>
        </tr>
      `;
    })
    .join('');

  return `
    <div class="data-table-panel">
      ${truncationHtml}
      <div class="table-scroll-container">
        <table class="meta-table">
          <thead>
            <tr>
              <th>Cell</th>
              <th>Formula</th>
              <th>Cached Value</th>
              <th>Value Type</th>
            </tr>
          </thead>
          <tbody>
            ${rowsHtml}
          </tbody>
        </table>
      </div>
    </div>
  `;
}
