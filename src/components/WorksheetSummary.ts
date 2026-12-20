import type { DetailTab, WorksheetMetadata } from '../types/workbook';
import {
  escapeHtml,
  formatNumber,
  getSheetKindLabel,
  getVisibilityLabel,
} from '../utils/format';

export interface WorksheetSummaryProps {
  worksheet: WorksheetMetadata;
  activeTab: DetailTab;
}

export function renderWorksheetSummary({
  worksheet,
  activeTab,
}: WorksheetSummaryProps): string {
  const rangeText = worksheet.usedRange ? worksheet.usedRange.a1Notation : 'No used cells';
  const headerText = worksheet.hasDetectedHeaders && worksheet.headerRowNumber !== null
    ? `Row ${worksheet.headerRowNumber}`
    : worksheet.isEmpty
      ? '—'
      : 'None detected';

  const visTag =
    worksheet.visibility !== 'visible'
      ? `<span class="meta-pill meta-pill-warn">${escapeHtml(getVisibilityLabel(worksheet.visibility))}</span>`
      : '';

  const warningsHtml =
    worksheet.warnings.length > 0
      ? `
        <div class="sheet-warnings" role="status">
          ${worksheet.warnings.map((w) => `<div class="sheet-warning-line">${escapeHtml(w)}</div>`).join('')}
        </div>
      `
      : '';

  const tabClass = (tab: DetailTab) =>
    `detail-tab ${activeTab === tab ? 'is-active' : ''}`;

  return `
    <section class="worksheet-summary">
      <div class="worksheet-title-row">
        <div class="worksheet-title-group">
          <h1 class="worksheet-title">${escapeHtml(worksheet.name)}</h1>
          <span class="meta-pill">${escapeHtml(getSheetKindLabel(worksheet.kind))}</span>
          ${visTag}
        </div>
        <div class="range-pill" title="Detected used cell range">
          <span class="range-pill-label">Range</span>
          <code>${escapeHtml(rangeText)}</code>
        </div>
      </div>

      <div class="metrics-strip">
        <div class="metric-card">
          <span class="metric-label">Used Rows</span>
          <span class="metric-value">${formatNumber(worksheet.usedRowCount)}</span>
        </div>
        <div class="metric-card">
          <span class="metric-label">Used Columns</span>
          <span class="metric-value">${formatNumber(worksheet.usedColCount)}</span>
        </div>
        <div class="metric-card">
          <span class="metric-label">Non-Empty Cells</span>
          <span class="metric-value">${formatNumber(worksheet.nonEmptyCellCount)}</span>
        </div>
        <div class="metric-card">
          <span class="metric-label">Header Row</span>
          <span class="metric-value metric-value-sm">${escapeHtml(headerText)}</span>
        </div>
        <div class="metric-card">
          <span class="metric-label">Formulas</span>
          <span class="metric-value">${formatNumber(worksheet.formulaCount)}</span>
        </div>
      </div>

      ${warningsHtml}

      <div class="detail-tabs" role="tablist" aria-label="Worksheet inspection views">
        <button
          type="button"
          role="tab"
          aria-selected="${activeTab === 'preview'}"
          class="${tabClass('preview')}"
          data-action="select-tab"
          data-tab="preview"
        >
          Data Preview
        </button>
        <button
          type="button"
          role="tab"
          aria-selected="${activeTab === 'columns'}"
          class="${tabClass('columns')}"
          data-action="select-tab"
          data-tab="columns"
        >
          Columns &amp; Types <span class="tab-count">${formatNumber(worksheet.columns.length)}</span>
        </button>
        <button
          type="button"
          role="tab"
          aria-selected="${activeTab === 'formulas'}"
          class="${tabClass('formulas')}"
          data-action="select-tab"
          data-tab="formulas"
        >
          Formulas <span class="tab-count">${formatNumber(worksheet.formulaCount)}</span>
        </button>
        <button
          type="button"
          role="tab"
          aria-selected="${activeTab === 'builder'}"
          class="${tabClass('builder')}"
          data-action="select-tab"
          data-tab="builder"
        >
          Formula Builder
        </button>
      </div>
    </section>
  `;
}
