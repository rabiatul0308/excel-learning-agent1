import type { ColumnProfile, WorksheetMetadata } from '../types/workbook';
import {
  escapeHtml,
  formatNumber,
  formatPercent,
  getColumnTypeLabel,
  getTypeBadgeClass,
} from '../utils/format';

function renderBreakdown(col: ColumnProfile): string {
  const b = col.typeBreakdown;
  const parts: string[] = [];
  if (b.text > 0) parts.push(`Text: ${formatNumber(b.text)}`);
  if (b.integer > 0) parts.push(`Int: ${formatNumber(b.integer)}`);
  if (b.float > 0) parts.push(`Float: ${formatNumber(b.float)}`);
  if (b.boolean > 0) parts.push(`Bool: ${formatNumber(b.boolean)}`);
  if (b.datetime > 0) parts.push(`Date: ${formatNumber(b.datetime)}`);
  if (b.error > 0) parts.push(`Err: ${formatNumber(b.error)}`);
  if (b.empty > 0) parts.push(`Empty: ${formatNumber(b.empty)}`);
  return parts.length > 0 ? escapeHtml(parts.join(' · ')) : '—';
}

export function renderColumnsTable(worksheet: WorksheetMetadata): string {
  if (worksheet.isEmpty || worksheet.columns.length === 0) {
    return `
      <div class="panel-empty-state">
        <h3>No columns detected</h3>
        <p>Populate cells in <strong>${escapeHtml(worksheet.name)}</strong> to inspect column headers and data types.</p>
      </div>
    `;
  }

  const rowsHtml = worksheet.columns
    .map((col) => {
      const total = col.nonEmptyCount + col.emptyCount;
      const fillText =
        total > 0
          ? `${formatPercent(col.nonEmptyCount, total)} <span class="muted-inline">(${formatNumber(col.nonEmptyCount)}/${formatNumber(total)})</span>`
          : '—';
      const headerSource = col.isDetectedHeader
        ? '<span class="header-tag is-detected">Header</span>'
        : '<span class="header-tag is-fallback">Fallback</span>';
      const samplesHtml =
        col.sampleValues.length > 0
          ? col.sampleValues
              .map((s) => `<span class="sample-chip">${escapeHtml(s)}</span>`)
              .join('')
          : '<span class="muted-inline">—</span>';

      return `
        <tr>
          <td class="col-letter-cell"><code>${escapeHtml(col.columnLetter)}</code></td>
          <td>
            <div class="col-header-cell">
              <span class="col-header-name">${escapeHtml(col.header)}</span>
              ${headerSource}
            </div>
          </td>
          <td>
            <span class="type-badge ${getTypeBadgeClass(col.inferredType)}">
              ${escapeHtml(getColumnTypeLabel(col.inferredType))}
            </span>
          </td>
          <td class="tabular-cell">${fillText}</td>
          <td class="tabular-cell">${col.formulaCount > 0 ? `<span class="fx-count-pill">${formatNumber(col.formulaCount)}</span>` : '<span class="muted-inline">0</span>'}</td>
          <td class="breakdown-cell">${renderBreakdown(col)}</td>
          <td><div class="samples-list">${samplesHtml}</div></td>
        </tr>
      `;
    })
    .join('');

  return `
    <div class="data-table-panel">
      <div class="table-scroll-container">
        <table class="meta-table">
          <thead>
            <tr>
              <th>Col</th>
              <th>Header</th>
              <th>Inferred Type</th>
              <th>Fill Rate</th>
              <th>Formulas</th>
              <th>Type Breakdown</th>
              <th>Sample Values</th>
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
