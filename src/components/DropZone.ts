import type { FormatSupportInfo } from '../types/workbook';
import { escapeHtml } from '../utils/format';

export interface DropZoneProps {
  supportedFormats: FormatSupportInfo[];
  isLoading: boolean;
}

export function renderDropZone({ supportedFormats, isLoading }: DropZoneProps): string {
  const activeFormats = supportedFormats.filter((f) => f.supported);
  const formatPills =
    activeFormats.length > 0
      ? activeFormats
          .map(
            (f) =>
              `<span class="format-pill" title="${escapeHtml(f.notes)}">.${escapeHtml(f.extension)}</span>`,
          )
          .join('')
      : '<span class="format-pill">.xlsx</span><span class="format-pill">.xlsm</span><span class="format-pill">.xls</span>';

  return `
    <section class="empty-workspace" aria-label="Import workbook">
      <div class="drop-card ${isLoading ? 'is-loading' : ''}" data-action="open-workbook" role="button" tabindex="0" aria-label="Open or drop an Excel workbook">
        <div class="drop-icon" aria-hidden="true">
          <svg width="34" height="34" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
            <polyline points="14 2 14 8 20 8"></polyline>
            <line x1="12" y1="18" x2="12" y2="12"></line>
            <polyline points="9 15 12 12 15 15"></polyline>
          </svg>
        </div>

        <h1 class="drop-title">${isLoading ? 'Scanning Workbook…' : 'Import an Excel Workbook'}</h1>
        <p class="drop-subtitle">
          ${
            isLoading
              ? 'Reading worksheets, detecting headers, column types, and existing formulas locally.'
              : 'Drag and drop a workbook onto this window, or choose a file from your computer.'
          }
        </p>

        <div class="drop-actions">
          <button type="button" class="btn btn-primary btn-lg" data-action="open-workbook" ${isLoading ? 'disabled' : ''}>
            ${isLoading ? '<span class="spinner" aria-hidden="true"></span> Reading File…' : 'Choose Excel File'}
          </button>
        </div>

        <div class="format-pill-row" aria-label="Supported formats">
          ${formatPills}
        </div>
      </div>

      <div class="capability-strip">
        <div class="capability-item">
          <span class="capability-label">Local Processing</span>
          <span class="capability-text">No cloud uploads, APIs, AI models, or telemetry.</span>
        </div>
        <div class="capability-item">
          <span class="capability-label">Original Files Preserved</span>
          <span class="capability-text">Workbooks are opened strictly read-only.</span>
        </div>
        <div class="capability-item">
          <span class="capability-label">Metadata Inspection</span>
          <span class="capability-text">Sheets, used ranges, headers, types, formulas &amp; preview.</span>
        </div>
      </div>
    </section>
  `;
}

export function renderDragOverlay(): string {
  return `
    <div class="drag-overlay" aria-live="polite">
      <div class="drag-overlay-box">
        <div class="drag-overlay-icon" aria-hidden="true">
          <svg width="36" height="36" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
            <polyline points="7 10 12 15 17 10"></polyline>
            <line x1="12" y1="15" x2="12" y2="3"></line>
          </svg>
        </div>
        <h2>Drop Excel Workbook to Inspect</h2>
        <p>Supports .xlsx, .xlsm, and .xls · Read-only local scan</p>
      </div>
    </div>
  `;
}
