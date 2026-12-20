import type { WorkbookMetadata } from '../types/workbook';
import { escapeHtml } from '../utils/format';

export interface AppHeaderProps {
  workbook: WorkbookMetadata | null;
  isLoading: boolean;
}

export function renderAppHeader({ workbook, isLoading }: AppHeaderProps): string {
  const fileInfo = workbook
    ? `
      <div class="header-file-info" title="${escapeHtml(workbook.filePath)}">
        <span class="file-dot" aria-hidden="true"></span>
        <span class="header-file-name">${escapeHtml(workbook.fileName)}</span>
        <span class="readonly-pill">Read-only</span>
      </div>
    `
    : '';

  const closeButton = workbook
    ? `<button type="button" class="btn btn-secondary" data-action="close-workbook" ${isLoading ? 'disabled' : ''}>Close</button>`
    : '';

  return `
    <header class="app-header">
      <div class="header-brand">
        <div class="brand-mark" aria-hidden="true">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
            <rect x="3" y="3" width="18" height="18" rx="3"></rect>
            <line x1="3" y1="9" x2="21" y2="9"></line>
            <line x1="3" y1="15" x2="21" y2="15"></line>
            <line x1="9" y1="3" x2="9" y2="21"></line>
            <line x1="15" y1="3" x2="15" y2="21"></line>
          </svg>
        </div>
        <div class="brand-copy">
          <span class="brand-title">Excel Learning Agent</span>
          <span class="brand-tag">Phase 1 · Local</span>
        </div>
      </div>

      ${fileInfo}

      <div class="header-actions">
        ${closeButton}
        <button type="button" class="btn btn-primary" data-action="open-workbook" ${isLoading ? 'disabled' : ''}>
          ${isLoading ? '<span class="spinner" aria-hidden="true"></span> Scanning…' : 'Open Workbook'}
        </button>
      </div>
    </header>
  `;
}
