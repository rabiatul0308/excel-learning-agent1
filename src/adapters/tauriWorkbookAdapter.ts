import { invoke } from '@tauri-apps/api/core';
import { getCurrentWebview } from '@tauri-apps/api/webview';
import { open } from '@tauri-apps/plugin-dialog';

import type {
  FormatSupportInfo,
  ScanRequestOptions,
  WorkbookErrorResponse,
  WorkbookMetadata,
} from '../types/workbook';
import type {
  FileDropHandlers,
  WorkbookSourceAdapter,
  WorkbookSourceCapabilities,
  WorkbookSourceMode,
} from './workbookAdapter';

export class TauriWorkbookAdapter implements WorkbookSourceAdapter {
  readonly mode: WorkbookSourceMode = 'local-file';
  readonly capabilities: WorkbookSourceCapabilities = {
    canBrowseFiles: true,
    canDragDropFiles: true,
    canReadWorkbook: true,
    supportsLiveSelection: false,
    supportsWriteBack: false,
    isLocalOnly: true,
  };

  async pickWorkbookPath(): Promise<string | null> {
    const selected = await open({
      multiple: false,
      directory: false,
      title: 'Open Excel Workbook',
      filters: [
        { name: 'Excel Workbooks', extensions: ['xlsx', 'xlsm', 'xls'] },
        { name: 'All Files', extensions: ['*'] },
      ],
    });

    if (typeof selected === 'string') {
      return selected;
    }
    return null;
  }

  async importWorkbook(
    path: string,
    options?: ScanRequestOptions,
  ): Promise<WorkbookMetadata> {
    return invoke<WorkbookMetadata>('import_workbook', {
      path,
      maxPreviewRows: options?.maxPreviewRows ?? null,
      maxPreviewCols: options?.maxPreviewCols ?? null,
    });
  }

  async getSupportedFormats(): Promise<FormatSupportInfo[]> {
    return invoke<FormatSupportInfo[]>('get_supported_formats');
  }

  async subscribeToFileDrop(handlers: FileDropHandlers): Promise<() => void> {
    const webview = getCurrentWebview();
    return webview.onDragDropEvent((event) => {
      const payload = event.payload;
      if (payload.type === 'enter' || payload.type === 'over') {
        handlers.onDragEnter();
      } else if (payload.type === 'leave') {
        handlers.onDragLeave();
      } else if (payload.type === 'drop') {
        handlers.onDragLeave();
        if (payload.paths.length > 0) {
          handlers.onDrop(payload.paths);
        }
      }
    });
  }
}

export function normalizeCommandError(err: unknown, filePath?: string): WorkbookErrorResponse {
  if (
    typeof err === 'object' &&
    err !== null &&
    'code' in err &&
    'title' in err &&
    'message' in err
  ) {
    return err as WorkbookErrorResponse;
  }

  const message =
    err instanceof Error
      ? err.message
      : typeof err === 'string'
        ? err
        : 'An unexpected error occurred while reading the workbook.';

  return {
    code: 'ioError',
    title: 'Unable to Open Workbook',
    message,
    details: null,
    filePath: filePath ?? null,
  };
}
