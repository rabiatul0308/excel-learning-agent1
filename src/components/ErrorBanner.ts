import type { WorkbookErrorResponse } from '../types/workbook';
import { escapeHtml } from '../utils/format';

export function renderErrorBanner(error: WorkbookErrorResponse): string {
  const detailsBlock = error.details
    ? `
      <details class="error-details">
        <summary>Technical details</summary>
        <pre>${escapeHtml(error.details)}</pre>
      </details>
    `
    : '';

  const pathBlock = error.filePath
    ? `<div class="error-path" title="${escapeHtml(error.filePath)}">${escapeHtml(error.filePath)}</div>`
    : '';

  return `
    <div class="error-banner" role="alert">
      <div class="error-icon" aria-hidden="true">!</div>
      <div class="error-content">
        <div class="error-header">
          <span class="error-title">${escapeHtml(error.title)}</span>
          <span class="error-code-badge">${escapeHtml(error.code)}</span>
        </div>
        <p class="error-message">${escapeHtml(error.message)}</p>
        ${pathBlock}
        ${detailsBlock}
      </div>
      <button type="button" class="btn-icon" data-action="dismiss-error" aria-label="Dismiss error">
        ✕
      </button>
    </div>
  `;
}
