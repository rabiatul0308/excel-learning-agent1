import './styles/main.css';

import {
  TauriFormulaAdapter,
  type FormulaEngineAdapter,
} from './adapters/formulaAdapter';
import {
  normalizeCommandError,
  TauriWorkbookAdapter,
} from './adapters/tauriWorkbookAdapter';
import type { WorkbookSourceAdapter } from './adapters/workbookAdapter';
import { renderAppHeader } from './components/AppHeader';
import { renderColumnsTable } from './components/ColumnsTable';
import { renderDragOverlay, renderDropZone } from './components/DropZone';
import { renderErrorBanner } from './components/ErrorBanner';
import { renderFormulaBuilder } from './components/FormulaBuilder';
import { renderFormulasTable } from './components/FormulasTable';
import { renderPreviewGrid } from './components/PreviewGrid';
import { renderWorkbookSidebar } from './components/WorkbookSidebar';
import { renderWorksheetSummary } from './components/WorksheetSummary';
import { AppState, type AppSnapshot } from './state/appState';
import type {
  ExcelVersion,
  FormulaBuilderFormState,
  FormulaIntent,
  FormulaTemplateKind,
  ReferenceStyle,
} from './types/formula';
import type { DetailTab, PreviewCell } from './types/workbook';
import {
  buildGenerationRequestFromForm,
  getDataStartRow,
  getTemplatesForIntent,
  pickDefaultColumns,
  sanitizeDefaultTableName,
} from './utils/formulaBuilder';

const state = new AppState();
const adapter: WorkbookSourceAdapter = new TauriWorkbookAdapter();
const formulaAdapter: FormulaEngineAdapter = new TauriFormulaAdapter();

const root = document.getElementById('app');
if (!root) {
  throw new Error('Root element #app not found.');
}
const appRoot: HTMLElement = root;

let copyNoticeTimer: number | null = null;

function findCellByRef(cellRef: string): PreviewCell | null {
  const ws = state.getActiveWorksheet();
  if (!ws) return null;
  for (const row of ws.preview.rows) {
    for (const cell of row.cells) {
      if (cell.cellRef === cellRef) {
        return cell;
      }
    }
  }
  return null;
}

async function refreshGeneratedFormula(): Promise<void> {
  const snapshot = state.getSnapshot();
  if (!snapshot.workbook || !snapshot.formulaBuilder) return;

  try {
    const req = buildGenerationRequestFromForm(
      snapshot.formulaBuilder,
      snapshot.workbook,
    );
    const result = await formulaAdapter.buildFormula(
      req,
      snapshot.workbook,
      snapshot.formulaBuilder.primarySheet,
    );
    state.setGeneratedFormula(result, null);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    state.setGeneratedFormula(null, message);
  }
}

async function copyFormulaToClipboard(): Promise<void> {
  const formula = state.getSnapshot().generatedFormula?.formula;
  if (!formula) return;

  let copied = false;
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(formula);
      copied = true;
    }
  } catch {
    copied = false;
  }

  if (!copied) {
    const textarea = document.createElement('textarea');
    textarea.value = formula;
    textarea.setAttribute('readonly', 'true');
    textarea.style.position = 'fixed';
    textarea.style.opacity = '0';
    document.body.appendChild(textarea);
    textarea.select();
    try {
      copied = document.execCommand('copy');
    } catch {
      copied = false;
    }
    document.body.removeChild(textarea);
  }

  state.setFormulaCopyNotice(copied ? 'Copied!' : 'Select formula & press Ctrl+C');
  if (copyNoticeTimer !== null) {
    window.clearTimeout(copyNoticeTimer);
  }
  copyNoticeTimer = window.setTimeout(() => {
    state.setFormulaCopyNotice(null);
    copyNoticeTimer = null;
  }, 2000);
}

async function importPath(path: string): Promise<void> {
  state.setLoading(true);
  try {
    const metadata = await adapter.importWorkbook(path);
    state.setWorkbook(metadata);
    void refreshGeneratedFormula();
  } catch (err) {
    state.setError(normalizeCommandError(err, path));
  }
}

async function handleOpenDialog(): Promise<void> {
  if (state.getSnapshot().isLoading) return;
  try {
    const path = await adapter.pickWorkbookPath();
    if (path) {
      await importPath(path);
    }
  } catch (err) {
    state.setError(normalizeCommandError(err));
  }
}

function render(snapshot: AppSnapshot): void {
  const headerHtml = renderAppHeader({
    workbook: snapshot.workbook,
    isLoading: snapshot.isLoading,
  });

  const errorHtml = snapshot.error
    ? `<div class="error-slot">${renderErrorBanner(snapshot.error)}</div>`
    : '';

  let mainHtml = '';
  const activeWorksheet = state.getActiveWorksheet();

  if (!snapshot.workbook || !activeWorksheet) {
    mainHtml = renderDropZone({
      supportedFormats: snapshot.supportedFormats,
      isLoading: snapshot.isLoading,
    });
  } else {
    let tabContentHtml = '';
    if (snapshot.activeTab === 'preview') {
      tabContentHtml = renderPreviewGrid({
        worksheet: activeWorksheet,
        selectedCell: snapshot.selectedCell,
      });
    } else if (snapshot.activeTab === 'columns') {
      tabContentHtml = renderColumnsTable(activeWorksheet);
    } else if (snapshot.activeTab === 'builder' && snapshot.formulaBuilder) {
      tabContentHtml = renderFormulaBuilder({
        workbook: snapshot.workbook,
        activeWorksheet,
        form: snapshot.formulaBuilder,
        result: snapshot.generatedFormula,
        error: snapshot.formulaBuildError,
        copyNotice: snapshot.formulaCopyNotice,
      });
    } else {
      tabContentHtml = renderFormulasTable(activeWorksheet);
    }

    mainHtml = `
      <div class="workspace-layout">
        ${renderWorkbookSidebar({
          workbook: snapshot.workbook,
          activeSheetIndex: snapshot.activeSheetIndex,
        })}
        <section class="worksheet-panel" aria-label="Worksheet details">
          ${renderWorksheetSummary({
            worksheet: activeWorksheet,
            activeTab: snapshot.activeTab,
          })}
          <div class="worksheet-content">
            ${tabContentHtml}
          </div>
        </section>
      </div>
    `;
  }

  const overlayHtml = snapshot.isDragOver ? renderDragOverlay() : '';

  appRoot.innerHTML = `
    <div class="app-shell">
      ${headerHtml}
      ${errorHtml}
      <main class="app-main">
        ${mainHtml}
      </main>
      ${overlayHtml}
    </div>
  `;
}

// Delegated click handler keeps DOM wiring clean across re-renders.
appRoot.addEventListener('click', (event) => {
  const target = (event.target as HTMLElement | null)?.closest<HTMLElement>('[data-action]');
  if (!target) return;

  const action = target.dataset.action;
  switch (action) {
    case 'open-workbook':
      void handleOpenDialog();
      break;
    case 'close-workbook':
      state.closeWorkbook();
      break;
    case 'dismiss-error':
      state.setError(null);
      break;
    case 'select-sheet': {
      const idx = Number(target.dataset.sheetIndex);
      if (Number.isInteger(idx)) {
        state.selectWorksheet(idx);
        if (state.getSnapshot().activeTab === 'builder') {
          void refreshGeneratedFormula();
        }
      }
      break;
    }
    case 'select-tab': {
      const tab = target.dataset.tab as DetailTab | undefined;
      if (
        tab === 'preview' ||
        tab === 'columns' ||
        tab === 'formulas' ||
        tab === 'builder'
      ) {
        state.selectTab(tab);
        if (tab === 'builder') {
          void refreshGeneratedFormula();
        }
      }
      break;
    }
    case 'select-cell': {
      const ref = target.dataset.cellRef;
      if (ref) {
        state.selectCell(findCellByRef(ref));
      }
      break;
    }
    case 'builder-select-intent': {
      const intent = target.dataset.intent as FormulaIntent | undefined;
      if (!intent) break;
      const templates = getTemplatesForIntent(intent);
      const firstTemplate = templates[0]?.id;
      if (firstTemplate) {
        state.updateFormulaBuilder({ intent, template: firstTemplate });
        void refreshGeneratedFormula();
      }
      break;
    }
    case 'builder-pick-primary-col': {
      const colHeader = target.dataset.columnHeader;
      if (colHeader !== undefined) {
        state.updateFormulaBuilder({ primaryColumn: colHeader });
        void refreshGeneratedFormula();
      }
      break;
    }
    case 'generate-formula':
      void refreshGeneratedFormula();
      break;
    case 'copy-formula':
      void copyFormulaToClipboard();
      break;
  }
});

// Delegated change handler for Formula Builder selects & checkboxes.
appRoot.addEventListener('change', (event) => {
  const el = event.target as HTMLInputElement | HTMLSelectElement | null;
  const field = el?.dataset.builderField as keyof FormulaBuilderFormState | undefined;
  const snapshot = state.getSnapshot();
  if (!el || !field || !snapshot.workbook || !snapshot.formulaBuilder) return;

  switch (field) {
    case 'template':
      state.updateFormulaBuilder({ template: el.value as FormulaTemplateKind });
      void refreshGeneratedFormula();
      break;
    case 'targetVersion':
      state.updateFormulaBuilder({ targetVersion: el.value as ExcelVersion });
      void refreshGeneratedFormula();
      break;
    case 'referenceStyle':
      state.updateFormulaBuilder({ referenceStyle: el.value as ReferenceStyle });
      void refreshGeneratedFormula();
      break;
    case 'includeSheetPrefix':
      state.updateFormulaBuilder({
        includeSheetPrefix: (el as HTMLInputElement).checked,
      });
      void refreshGeneratedFormula();
      break;
    case 'primarySheet': {
      const ws = snapshot.workbook.worksheets.find((w) => w.name === el.value);
      const defaults = pickDefaultColumns(ws);
      state.updateFormulaBuilder({
        primarySheet: el.value,
        primaryColumn: defaults.primary,
        tableName: sanitizeDefaultTableName(el.value),
        rowNumber: getDataStartRow(ws),
      });
      void refreshGeneratedFormula();
      break;
    }
    case 'secondarySheet': {
      const ws = snapshot.workbook.worksheets.find((w) => w.name === el.value);
      const defaults = pickDefaultColumns(ws);
      state.updateFormulaBuilder({
        secondarySheet: el.value,
        targetKeyColumn: defaults.targetKey,
        secondaryColumn: defaults.secondary,
      });
      void refreshGeneratedFormula();
      break;
    }
    case 'targetKeyColumn':
      state.updateFormulaBuilder({ targetKeyColumn: el.value });
      void refreshGeneratedFormula();
      break;
    case 'primaryColumn':
      state.updateFormulaBuilder({ primaryColumn: el.value });
      void refreshGeneratedFormula();
      break;
    case 'secondaryColumn':
      state.updateFormulaBuilder({ secondaryColumn: el.value });
      void refreshGeneratedFormula();
      break;
    case 'extraCriteriaEnabled':
      state.updateFormulaBuilder({
        extraCriteriaEnabled: (el as HTMLInputElement).checked,
      });
      void refreshGeneratedFormula();
      break;
    case 'extraCriteriaSheet': {
      const ws = snapshot.workbook.worksheets.find((w) => w.name === el.value);
      const defaults = pickDefaultColumns(ws);
      state.updateFormulaBuilder({
        extraCriteriaSheet: el.value,
        extraCriteriaColumn: defaults.targetKey,
      });
      void refreshGeneratedFormula();
      break;
    }
    case 'extraCriteriaColumn':
      state.updateFormulaBuilder({ extraCriteriaColumn: el.value });
      void refreshGeneratedFormula();
      break;
    case 'extraCriteriaValue':
      state.updateFormulaBuilder({ extraCriteriaValue: el.value });
      void refreshGeneratedFormula();
      break;
    case 'tableName':
      state.updateFormulaBuilder({ tableName: el.value });
      void refreshGeneratedFormula();
      break;
    case 'lookupOrCriteria':
      state.updateFormulaBuilder({ lookupOrCriteria: el.value });
      void refreshGeneratedFormula();
      break;
    case 'fallbackOrDelimiter':
      state.updateFormulaBuilder({ fallbackOrDelimiter: el.value });
      void refreshGeneratedFormula();
      break;
    case 'rowNumber': {
      const parsed = Number.parseInt(el.value, 10);
      if (Number.isInteger(parsed) && parsed >= 1) {
        state.updateFormulaBuilder({ rowNumber: parsed });
        void refreshGeneratedFormula();
      }
      break;
    }
  }
});

// Keyboard activation for the drop-zone card.
appRoot.addEventListener('keydown', (event) => {
  if (event.key !== 'Enter' && event.key !== ' ') return;
  const target = event.target as HTMLElement | null;
  if (target?.dataset.action === 'open-workbook' && target.tagName !== 'BUTTON') {
    event.preventDefault();
    void handleOpenDialog();
  }
});

// Prevent the WebView from navigating away if a file is dropped outside Tauri's handler.
window.addEventListener('dragover', (event) => event.preventDefault());
window.addEventListener('drop', (event) => event.preventDefault());

state.subscribe(render);
render(state.getSnapshot());

async function bootstrap(): Promise<void> {
  try {
    const formats = await adapter.getSupportedFormats();
    state.setSupportedFormats(formats);
  } catch {
    // Non-fatal: fallback pills still display supported extensions.
  }

  try {
    await adapter.subscribeToFileDrop({
      onDragEnter: () => state.setDragOver(true),
      onDragLeave: () => state.setDragOver(false),
      onDrop: (paths) => {
        if (paths.length > 0 && !state.getSnapshot().isLoading) {
          void importPath(paths[0]);
        }
      },
    });
  } catch {
    // Running outside a Tauri WebView (e.g., plain browser preview).
  }
}

void bootstrap();
