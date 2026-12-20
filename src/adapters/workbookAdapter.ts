import type {
  FormatSupportInfo,
  ScanRequestOptions,
  WorkbookMetadata,
} from '../types/workbook';

export type WorkbookSourceMode = 'local-file' | 'office-js-host';

export interface WorkbookSourceCapabilities {
  canBrowseFiles: boolean;
  canDragDropFiles: boolean;
  canReadWorkbook: boolean;
  supportsLiveSelection: boolean;
  supportsWriteBack: boolean;
  isLocalOnly: boolean;
}

export interface FileDropHandlers {
  onDragEnter: () => void;
  onDragLeave: () => void;
  onDrop: (paths: string[]) => void;
}

/**
 * Source adapter abstraction decoupling UI & state from how a workbook is acquired.
 *
 * - Phase 1 uses `TauriWorkbookAdapter` (`local-file`, strictly read-only).
 * - Future phases can add a live Excel task-pane implementation via `OfficeJsWorkbookAdapter`.
 */
export interface WorkbookSourceAdapter {
  readonly mode: WorkbookSourceMode;
  readonly capabilities: WorkbookSourceCapabilities;

  pickWorkbookPath(): Promise<string | null>;
  importWorkbook(
    path: string,
    options?: ScanRequestOptions,
  ): Promise<WorkbookMetadata>;
  getSupportedFormats(): Promise<FormatSupportInfo[]>;
  subscribeToFileDrop(handlers: FileDropHandlers): Promise<() => void>;
}
