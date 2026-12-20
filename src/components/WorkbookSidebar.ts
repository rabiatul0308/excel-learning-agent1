import type { WorkbookMetadata } from '../types/workbook';
import {
  escapeHtml,
  formatBytes,
  formatDurationMs,
  formatNumber,
  getVisibilityLabel,
} from '../utils/format';

export interface WorkbookSidebarProps {
  workbook: WorkbookMetadata;
  activeSheetIndex: number;
}

export function renderWorkbookSidebar({
  workbook,
  activeSheetIndex,
}: WorkbookSidebarProps): string {
  const warningItems = workbook.warnings
    .map((w) => `<li class="sidebar-warning-item">${escapeHtml(w)}</li>`)
    .join('');

  const warningsSection =
    workbook.warnings.length > 0
      ? `<ul class="sidebar-warnings" aria-label="Workbook notices">${warningItems}</ul>`
      : '';

  const sheetItems = workbook.worksheets
    .map((sheet) => {
      const isActive = sheet.index === activeSheetIndex;
      const dims = sheet.isEmpty
        ? 'Empty'
        : `${formatNumber(sheet.usedRowCount)} × ${formatNumber(sheet.usedColCount)}`;
      const visibilityBadge =
        sheet.visibility !== 'visible'
          ? `<span class="sheet-vis-badge">${escapeHtml(getVisibilityLabel(sheet.visibility))}</span>`
          : '';
      const formulaBadge =
        sheet.formulaCount > 0
          ? `<span class="sheet-fx-badge" title="${formatNumber(sheet.formulaCount)} formula cell(s)">fx ${formatNumber(sheet.formulaCount)}</span>`
          : '';

      return `
        <button
          type="button"
          class="sheet-nav-item ${isActive ? 'is-active' : ''}"
          data-action="select-sheet"
          data-sheet-index="${sheet.index}"
          aria-pressed="${isActive}"
        >
          <div class="sheet-nav-top">
            <span class="sheet-nav-name" title="${escapeHtml(sheet.name)}">${escapeHtml(sheet.name)}</span>
            ${visibilityBadge}
          </div>
          <div class="sheet-nav-meta">
            <span class="sheet-dims">${dims}</span>
            ${formulaBadge}
          </div>
        </button>
      `;
    })
    .join('');

  return `
    <aside class="workbook-sidebar" aria-label="Workbook navigation">
      <div class="sidebar-section workbook-card">
        <div class="workbook-card-top">
          <span class="format-badge">.${escapeHtml(workbook.format)}</span>
          <span class="scan-time">${escapeHtml(formatDurationMs(workbook.scanDurationMs))}</span>
        </div>
        <h2 class="workbook-name" title="${escapeHtml(workbook.filePath)}">${escapeHtml(workbook.fileName)}</h2>

        <dl class="workbook-kv">
          <div>
            <dt>Size</dt>
            <dd>${escapeHtml(formatBytes(workbook.fileSizeBytes))}</dd>
          </div>
          <div>
            <dt>Sheets</dt>
            <dd>${formatNumber(workbook.sheetCount)}</dd>
          </div>
          <div>
            <dt>Cells</dt>
            <dd>${formatNumber(workbook.totalUsedCells)}</dd>
          </div>
          <div>
            <dt>Formulas</dt>
            <dd>${formatNumber(workbook.totalFormulas)}</dd>
          </div>
        </dl>

        ${warningsSection}
      </div>

      <div class="sidebar-section sheet-list-section">
        <div class="sidebar-label">Worksheets (${formatNumber(workbook.sheetCount)})</div>
        <nav class="sheet-nav-list" aria-label="Worksheets">
          ${sheetItems}
        </nav>
      </div>
    </aside>
  `;
}
