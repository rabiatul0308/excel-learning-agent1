import { invoke } from '@tauri-apps/api/core';

import type {
  FormulaCatalogEntry,
  FormulaGenerationRequest,
  GeneratedFormula,
  StructuredTableSchema,
} from '../types/formula';
import type { WorkbookMetadata } from '../types/workbook';
import { buildFormulaLocally } from '../utils/formulaBuilder';

export interface FormulaEngineAdapter {
  getFormulaCatalog(): Promise<FormulaCatalogEntry[]>;
  buildFormula(
    request: FormulaGenerationRequest,
    workbook: WorkbookMetadata | null,
    activeSheet: string | null,
    tables?: StructuredTableSchema[],
  ): Promise<GeneratedFormula>;
}

function isTauriRuntime(): boolean {
  return typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;
}

/**
 * Uses the authoritative Rust formula engine when running inside Tauri,
 * and falls back cleanly to the deterministic local TypeScript engine in plain browser preview/tests.
 */
export class TauriFormulaAdapter implements FormulaEngineAdapter {
  async getFormulaCatalog(): Promise<FormulaCatalogEntry[]> {
    if (!isTauriRuntime()) {
      return [];
    }
    return invoke<FormulaCatalogEntry[]>('get_formula_catalog');
  }

  async buildFormula(
    request: FormulaGenerationRequest,
    workbook: WorkbookMetadata | null,
    activeSheet: string | null,
    tables: StructuredTableSchema[] = [],
  ): Promise<GeneratedFormula> {
    if (!isTauriRuntime()) {
      return buildFormulaLocally(request, workbook, activeSheet, tables);
    }
    return invoke<GeneratedFormula>('build_formula', {
      input: {
        request,
        workbook,
        activeSheet,
        tables,
      },
    });
  }
}
