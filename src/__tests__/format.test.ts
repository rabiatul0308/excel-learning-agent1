import { describe, expect, it } from 'vitest';
import {
  escapeHtml,
  formatBytes,
  formatDurationMs,
  formatPercent,
  getColumnTypeLabel,
  getTypeBadgeClass,
} from '../utils/format';

describe('format utilities', () => {
  it('escapes HTML special characters safely', () => {
    expect(escapeHtml('<script>alert("xss" & \'1\')</script>')).toBe(
      '&lt;script&gt;alert(&quot;xss&quot; &amp; &#39;1&#39;)&lt;/script&gt;',
    );
  });

  it('formats byte sizes cleanly', () => {
    expect(formatBytes(0)).toBe('0 B');
    expect(formatBytes(512)).toBe('512 B');
    expect(formatBytes(2048)).toBe('2.00 KB');
    expect(formatBytes(15 * 1024)).toBe('15.0 KB');
    expect(formatBytes(3 * 1024 * 1024)).toBe('3.00 MB');
  });

  it('formats percentages and handles zero denominator', () => {
    expect(formatPercent(3, 4)).toBe('75%');
    expect(formatPercent(0, 0)).toBe('0%');
  });

  it('formats durations cleanly', () => {
    expect(formatDurationMs(42)).toBe('42 ms');
    expect(formatDurationMs(1250)).toBe('1.25 s');
  });

  it('maps column types to labels and CSS badge classes', () => {
    expect(getColumnTypeLabel('dateTime')).toBe('Date/Time');
    expect(getTypeBadgeClass('integer')).toBe('badge-type-number');
    expect(getTypeBadgeClass('mixed')).toBe('badge-type-mixed');
    expect(getTypeBadgeClass('error')).toBe('badge-type-error');
  });
});
