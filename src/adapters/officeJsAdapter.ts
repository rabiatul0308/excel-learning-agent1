import type {
  FormatSupportInfo,
  ScanRequestOptions,
  WorkbookMetadata,
} from '../types/workbook';
import type {
  FileDropHandlers,
  WorkbookSourceAdapter,
  WorkbookSourceCapabilities,
  WorkbookSourceMode,
} from './workbookAdapter';

/**
 * Metadata describing the live Microsoft Excel host when running as an Office Add-in.
 */
export interface OfficeJsHostInfo {
  host: 'Excel' | 'Unknown';
  platform: 'PC' | 'Mac' | 'OfficeOnline' | 'Unknown';
  officeVersion: string | null;
  apiSetVersion: string | null;
}

/**
 * Lightweight worksheet reference returned by a live Office.js workbook session.
 */
export interface OfficeWorksheetReference {
  id: string;
  name: string;
  position: number;
  visibility: 'Visible' | 'Hidden' | 'VeryHidden';
}

/**
 * Snapshot of a live range read from `Excel.run(...)`.
 */
export interface OfficeRangeSnapshot {
  worksheetName: string;
  address: string;
  rowCount: number;
  columnCount: number;
  values: unknown[][];
  formulas: string[][];
}

/**
 * Error thrown when Office.js integration is invoked outside a live Excel host.
 * Phase 1 defines this contract only; no live Office.js runtime is bundled.
 */
export class OfficeJsNotAvailableError extends Error {
  readonly code = 'OFFICE_JS_NOT_AVAILABLE';

  constructor(operation: string) {
    super(
      `Office.js operation "${operation}" is not implemented in Phase 1. ` +
        'Live Excel integration is planned for a future phase.',
    );
    this.name = 'OfficeJsNotAvailableError';
  }
}

/**
 * Contract for future live Excel integration through Office.js.
 */
export interface OfficeJsWorkbookAdapter extends WorkbookSourceAdapter {
  getHostInfo(): Promise<OfficeJsHostInfo>;
  listLiveWorksheets(): Promise<OfficeWorksheetReference[]>;
  getActiveSelectionSnapshot(): Promise<OfficeRangeSnapshot>;
  scanActiveWorkbook(options?: ScanRequestOptions): Promise<WorkbookMetadata>;
}

/**
 * Placeholder contract implementation kept strictly decoupled from the Phase 1 UI.
 * Never wired to any interactive button until the Office.js add-in phase begins.
 */
export class OfficeJsStubAdapter implements OfficeJsWorkbookAdapter {
  readonly mode: WorkbookSourceMode = 'office-js-host';
  readonly capabilities: WorkbookSourceCapabilities = {
    canBrowseFiles: false,
    canDragDropFiles: false,
    canReadWorkbook: false,
    supportsLiveSelection: false,
    supportsWriteBack: false,
    isLocalOnly: true,
  };

  async pickWorkbookPath(): Promise<string | null> {
    throw new OfficeJsNotAvailableError('pickWorkbookPath');
  }

  async importWorkbook(
    _path: string,
    _options?: ScanRequestOptions,
  ): Promise<WorkbookMetadata> {
    throw new OfficeJsNotAvailableError('importWorkbook');
  }

  async getSupportedFormats(): Promise<FormatSupportInfo[]> {
    return [];
  }

  async subscribeToFileDrop(_handlers: FileDropHandlers): Promise<() => void> {
    return () => {};
  }

  async getHostInfo(): Promise<OfficeJsHostInfo> {
    throw new OfficeJsNotAvailableError('getHostInfo');
  }

  async listLiveWorksheets(): Promise<OfficeWorksheetReference[]> {
    throw new OfficeJsNotAvailableError('listLiveWorksheets');
  }

  async getActiveSelectionSnapshot(): Promise<OfficeRangeSnapshot> {
    throw new OfficeJsNotAvailableError('getActiveSelectionSnapshot');
  }

  async scanActiveWorkbook(
    _options?: ScanRequestOptions,
  ): Promise<WorkbookMetadata> {
    throw new OfficeJsNotAvailableError('scanActiveWorkbook');
  }
}
