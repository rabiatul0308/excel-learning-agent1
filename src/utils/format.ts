import type {
  CellValueType,
  ColumnDataType,
  SheetKind,
  SheetVisibility,
} from '../types/workbook';

export function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes < 0) {
    return '0 B';
  }
  if (bytes < 1024) {
    return `${bytes} B`;
  }
  const units = ['KB', 'MB', 'GB'];
  let value = bytes / 1024;
  let unitIndex = 0;
  while (value >= 1024 && unitIndex < units.length - 1) {
    value /= 1024;
    unitIndex += 1;
  }
  return `${value >= 10 ? value.toFixed(1) : value.toFixed(2)} ${units[unitIndex]}`;
}

export function formatNumber(value: number): string {
  return value.toLocaleString('en-US');
}

export function formatPercent(numerator: number, denominator: number): string {
  if (denominator <= 0) {
    return '0%';
  }
  return `${Math.round((numerator / denominator) * 100)}%`;
}

export function formatDurationMs(ms: number): string {
  if (ms < 1000) {
    return `${ms} ms`;
  }
  return `${(ms / 1000).toFixed(2)} s`;
}

export function getColumnTypeLabel(type: ColumnDataType): string {
  switch (type) {
    case 'empty':
      return 'Empty';
    case 'text':
      return 'Text';
    case 'integer':
      return 'Integer';
    case 'number':
      return 'Number';
    case 'boolean':
      return 'Boolean';
    case 'dateTime':
      return 'Date/Time';
    case 'error':
      return 'Error';
    case 'mixed':
      return 'Mixed';
  }
}

export function getCellTypeLabel(type: CellValueType): string {
  switch (type) {
    case 'empty':
      return 'Empty';
    case 'text':
      return 'Text';
    case 'integer':
      return 'Integer';
    case 'float':
      return 'Float';
    case 'boolean':
      return 'Boolean';
    case 'dateTime':
      return 'Date/Time';
    case 'error':
      return 'Error';
  }
}

export function getTypeBadgeClass(type: ColumnDataType | CellValueType): string {
  switch (type) {
    case 'integer':
    case 'float':
    case 'number':
      return 'badge-type-number';
    case 'text':
      return 'badge-type-text';
    case 'boolean':
      return 'badge-type-boolean';
    case 'dateTime':
      return 'badge-type-date';
    case 'error':
      return 'badge-type-error';
    case 'mixed':
      return 'badge-type-mixed';
    case 'empty':
      return 'badge-type-empty';
  }
}

export function getSheetKindLabel(kind: SheetKind): string {
  switch (kind) {
    case 'worksheet':
      return 'Worksheet';
    case 'chartSheet':
      return 'Chart Sheet';
    case 'dialogSheet':
      return 'Dialog Sheet';
    case 'macroSheet':
      return 'Macro Sheet';
    case 'unknown':
      return 'Sheet';
  }
}

export function getVisibilityLabel(visibility: SheetVisibility): string {
  switch (visibility) {
    case 'visible':
      return 'Visible';
    case 'hidden':
      return 'Hidden';
    case 'veryHidden':
      return 'Very Hidden';
  }
}
