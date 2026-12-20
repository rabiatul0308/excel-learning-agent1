import { describe, expect, it } from 'vitest';
import {
  OfficeJsNotAvailableError,
  OfficeJsStubAdapter,
} from '../adapters/officeJsAdapter';

describe('OfficeJsStubAdapter', () => {
  it('exposes office-js-host mode with disabled live capabilities in Phase 1', () => {
    const adapter = new OfficeJsStubAdapter();
    expect(adapter.mode).toBe('office-js-host');
    expect(adapter.capabilities.canReadWorkbook).toBe(false);
    expect(adapter.capabilities.supportsLiveSelection).toBe(false);
    expect(adapter.capabilities.supportsWriteBack).toBe(false);
    expect(adapter.capabilities.isLocalOnly).toBe(true);
  });

  it('throws OfficeJsNotAvailableError on unimplemented live operations', async () => {
    const adapter = new OfficeJsStubAdapter();
    await expect(adapter.getHostInfo()).rejects.toBeInstanceOf(OfficeJsNotAvailableError);
    await expect(adapter.listLiveWorksheets()).rejects.toBeInstanceOf(OfficeJsNotAvailableError);
    await expect(adapter.getActiveSelectionSnapshot()).rejects.toBeInstanceOf(
      OfficeJsNotAvailableError,
    );
    await expect(adapter.scanActiveWorkbook()).rejects.toBeInstanceOf(OfficeJsNotAvailableError);
    await expect(adapter.pickWorkbookPath()).rejects.toBeInstanceOf(OfficeJsNotAvailableError);
    await expect(adapter.importWorkbook('demo.xlsx')).rejects.toBeInstanceOf(
      OfficeJsNotAvailableError,
    );
  });
});
