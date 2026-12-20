import type {
  FormulaBuilderFormState,
  GeneratedFormula,
} from '../types/formula';
import type {
  DetailTab,
  FormatSupportInfo,
  PreviewCell,
  WorkbookErrorResponse,
  WorkbookMetadata,
  WorksheetMetadata,
} from '../types/workbook';
import {
  buildFormulaLocally,
  buildGenerationRequestFromForm,
  createDefaultFormulaBuilderState,
  pickDefaultColumns,
  sanitizeDefaultTableName,
} from '../utils/formulaBuilder';

export interface AppSnapshot {
  workbook: WorkbookMetadata | null;
  activeSheetIndex: number;
  activeTab: DetailTab;
  selectedCell: PreviewCell | null;
  isLoading: boolean;
  isDragOver: boolean;
  error: WorkbookErrorResponse | null;
  supportedFormats: FormatSupportInfo[];
  formulaBuilder: FormulaBuilderFormState | null;
  generatedFormula: GeneratedFormula | null;
  formulaBuildError: string | null;
  formulaCopyNotice: string | null;
}

export type AppStateListener = (snapshot: AppSnapshot) => void;

export class AppState {
  private state: AppSnapshot = {
    workbook: null,
    activeSheetIndex: 0,
    activeTab: 'preview',
    selectedCell: null,
    isLoading: false,
    isDragOver: false,
    error: null,
    supportedFormats: [],
    formulaBuilder: null,
    generatedFormula: null,
    formulaBuildError: null,
    formulaCopyNotice: null,
  };

  private listeners = new Set<AppStateListener>();

  getSnapshot(): AppSnapshot {
    return this.state;
  }

  getActiveWorksheet(): WorksheetMetadata | null {
    const wb = this.state.workbook;
    if (!wb || wb.worksheets.length === 0) {
      return null;
    }
    return wb.worksheets[this.state.activeSheetIndex] ?? wb.worksheets[0];
  }

  subscribe(listener: AppStateListener): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  setSupportedFormats(formats: FormatSupportInfo[]): void {
    this.update({ supportedFormats: formats });
  }

  setLoading(isLoading: boolean): void {
    this.update({ isLoading, ...(isLoading ? { error: null } : {}) });
  }

  setDragOver(isDragOver: boolean): void {
    if (this.state.isDragOver === isDragOver) {
      return;
    }
    this.update({ isDragOver });
  }

  setWorkbook(workbook: WorkbookMetadata): void {
    const formulaBuilder =
      workbook.worksheets.length > 0
        ? createDefaultFormulaBuilderState(workbook, 0)
        : null;

    let generatedFormula: GeneratedFormula | null = null;
    let formulaBuildError: string | null = null;
    if (formulaBuilder && formulaBuilder.primaryColumn) {
      try {
        const req = buildGenerationRequestFromForm(formulaBuilder, workbook);
        generatedFormula = buildFormulaLocally(
          req,
          workbook,
          formulaBuilder.primarySheet,
        );
      } catch (err) {
        formulaBuildError = err instanceof Error ? err.message : String(err);
      }
    }

    this.update({
      workbook,
      activeSheetIndex: 0,
      activeTab: 'preview',
      selectedCell: null,
      isLoading: false,
      error: null,
      formulaBuilder,
      generatedFormula,
      formulaBuildError,
      formulaCopyNotice: null,
    });
  }

  setError(error: WorkbookErrorResponse | null): void {
    this.update({ error, isLoading: false });
  }

  closeWorkbook(): void {
    this.update({
      workbook: null,
      activeSheetIndex: 0,
      activeTab: 'preview',
      selectedCell: null,
      error: null,
      isLoading: false,
      formulaBuilder: null,
      generatedFormula: null,
      formulaBuildError: null,
      formulaCopyNotice: null,
    });
  }

  selectWorksheet(index: number): void {
    const wb = this.state.workbook;
    if (!wb || index < 0 || index >= wb.worksheets.length) {
      return;
    }
    if (index === this.state.activeSheetIndex) {
      return;
    }
    const ws = wb.worksheets[index];
    const currentBuilder = this.state.formulaBuilder;
    let nextBuilder = currentBuilder;
    if (currentBuilder && ws) {
      const primaryDefaults = pickDefaultColumns(ws);
      const keepSecondary = wb.worksheets.find(
        (w) => w.name === currentBuilder.secondarySheet && w.name !== ws.name,
      );
      const fallbackSecondary =
        keepSecondary ??
        wb.worksheets.find((w, idx) => idx !== index && w.columns.length > 0) ??
        ws;
      const secondaryDefaults = pickDefaultColumns(fallbackSecondary);
      nextBuilder = {
        ...currentBuilder,
        primarySheet: ws.name,
        primaryColumn: primaryDefaults.primary,
        secondarySheet: fallbackSecondary.name,
        targetKeyColumn: keepSecondary
          ? currentBuilder.targetKeyColumn
          : secondaryDefaults.targetKey,
        secondaryColumn: keepSecondary
          ? currentBuilder.secondaryColumn
          : secondaryDefaults.secondary,
        tableName: sanitizeDefaultTableName(ws.name),
        rowNumber: primaryDefaults.rowNumber,
      };
    }

    this.update({
      activeSheetIndex: index,
      selectedCell: null,
      formulaBuilder: nextBuilder,
      formulaCopyNotice: null,
    });
  }

  selectTab(tab: DetailTab): void {
    if (tab === this.state.activeTab) {
      return;
    }
    this.update({ activeTab: tab, formulaCopyNotice: null });
  }

  selectCell(cell: PreviewCell | null): void {
    this.update({ selectedCell: cell });
  }

  updateFormulaBuilder(patch: Partial<FormulaBuilderFormState>): void {
    if (!this.state.formulaBuilder) {
      return;
    }
    this.update({
      formulaBuilder: { ...this.state.formulaBuilder, ...patch },
      formulaCopyNotice: null,
    });
  }

  setGeneratedFormula(result: GeneratedFormula | null, error: string | null): void {
    this.update({
      generatedFormula: result,
      formulaBuildError: error,
    });
  }

  setFormulaCopyNotice(notice: string | null): void {
    this.update({ formulaCopyNotice: notice });
  }

  private update(patch: Partial<AppSnapshot>): void {
    this.state = { ...this.state, ...patch };
    for (const listener of this.listeners) {
      listener(this.state);
    }
  }
}
