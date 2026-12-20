import type {
  FormulaBuilderFormState,
  GeneratedFormula,
  SupportLevel,
} from '../types/formula';
import type { WorkbookMetadata, WorksheetMetadata } from '../types/workbook';
import { escapeHtml, getColumnTypeLabel } from '../utils/format';
import {
  EXCEL_VERSION_OPTIONS,
  FORMULA_INTENTS,
  getDataStartRow,
  getTemplateMeta,
  getTemplatesForIntent,
  previewAutoAnchorCell,
  REFERENCE_STYLE_OPTIONS,
} from '../utils/formulaBuilder';

export interface FormulaBuilderProps {
  workbook: WorkbookMetadata;
  activeWorksheet: WorksheetMetadata;
  form: FormulaBuilderFormState;
  result: GeneratedFormula | null;
  error: string | null;
  copyNotice: string | null;
}

function supportBadgeClass(level: SupportLevel): string {
  switch (level) {
    case 'supported':
      return 'fb-badge-supported';
    case 'conditional':
      return 'fb-badge-conditional';
    case 'unsupported':
      return 'fb-badge-unsupported';
    case 'unknown':
      return 'fb-badge-unknown';
  }
}

function supportBadgeLabel(level: SupportLevel): string {
  switch (level) {
    case 'supported':
      return 'Supported';
    case 'conditional':
      return 'Conditional';
    case 'unsupported':
      return 'Unsupported in Target Version';
    case 'unknown':
      return 'Unknown Function';
  }
}

function findSheet(workbook: WorkbookMetadata, name: string): WorksheetMetadata | undefined {
  return workbook.worksheets.find((ws) => ws.name === name) ?? workbook.worksheets[0];
}

function renderColumnOptions(sheet: WorksheetMetadata | undefined, selected: string): string {
  if (!sheet || sheet.columns.length === 0) {
    return '<option value="">No columns detected</option>';
  }
  return sheet.columns
    .map((col) => {
      const isSelected = col.header === selected ? 'selected' : '';
      const label = `${col.columnLetter} · ${col.header} (${getColumnTypeLabel(col.inferredType)})`;
      return `<option value="${escapeHtml(col.header)}" ${isSelected}>${escapeHtml(label)}</option>`;
    })
    .join('');
}

function renderSheetOptions(workbook: WorkbookMetadata, selected: string): string {
  return workbook.worksheets
    .map((ws) => {
      const isSelected = ws.name === selected ? 'selected' : '';
      return `<option value="${escapeHtml(ws.name)}" ${isSelected}>${escapeHtml(ws.name)}</option>`;
    })
    .join('');
}

function headerBadgeText(sheet: WorksheetMetadata): string {
  if (sheet.hasDetectedHeaders && sheet.headerRowNumber !== null) {
    return `Header row ${sheet.headerRowNumber} · Data starts row ${getDataStartRow(sheet)}`;
  }
  if (sheet.isEmpty) return 'Empty sheet';
  return `Fallback headers · Data starts row ${getDataStartRow(sheet)}`;
}

export function renderFormulaBuilder({
  workbook,
  activeWorksheet,
  form,
  result,
  error,
  copyNotice,
}: FormulaBuilderProps): string {
  const templates = getTemplatesForIntent(form.intent);
  const templateMeta = getTemplateMeta(form.template);
  const primarySheet = findSheet(workbook, form.primarySheet) ?? activeWorksheet;
  const secondarySheet = findSheet(workbook, form.secondarySheet) ?? primarySheet;
  const extraSheet = findSheet(workbook, form.extraCriteriaSheet) ?? secondarySheet;

  const columnChipsHtml =
    primarySheet.columns.length > 0
      ? primarySheet.columns
          .map(
            (col) => `
              <button
                type="button"
                class="fb-col-chip ${col.header === form.primaryColumn ? 'is-active' : ''}"
                data-action="builder-pick-primary-col"
                data-column-header="${escapeHtml(col.header)}"
                title="Use column ${escapeHtml(col.columnLetter)} (${escapeHtml(col.header)}) as primary/source column"
              >
                <span class="fb-col-letter">${escapeHtml(col.columnLetter)}</span>
                <span class="fb-col-name">${escapeHtml(col.header)}</span>
                <span class="fb-col-type">${escapeHtml(getColumnTypeLabel(col.inferredType))}</span>
              </button>
            `,
          )
          .join('')
      : '<span class="muted-inline">No detected columns on this worksheet.</span>';

  const intentButtonsHtml = FORMULA_INTENTS.map(
    (intent) => `
      <button
        type="button"
        class="fb-intent-btn ${form.intent === intent.id ? 'is-active' : ''}"
        data-action="builder-select-intent"
        data-intent="${escapeHtml(intent.id)}"
        title="${escapeHtml(intent.description)}"
      >
        ${escapeHtml(intent.label)}
      </button>
    `,
  ).join('');

  const templateOptionsHtml = templates
    .map(
      (t) =>
        `<option value="${escapeHtml(t.id)}" ${t.id === form.template ? 'selected' : ''}>${escapeHtml(t.label)}</option>`,
    )
    .join('');

  const versionOptionsHtml = EXCEL_VERSION_OPTIONS.map(
    (v) =>
      `<option value="${escapeHtml(v.id)}" ${v.id === form.targetVersion ? 'selected' : ''}>${escapeHtml(v.label)}</option>`,
  ).join('');

  const styleOptionsHtml = REFERENCE_STYLE_OPTIONS.map(
    (s) =>
      `<option value="${escapeHtml(s.id)}" ${s.id === form.referenceStyle ? 'selected' : ''}>${escapeHtml(s.label)}</option>`,
  ).join('');

  const tableNameFieldHtml =
    form.referenceStyle === 'structuredTable'
      ? `
        <label class="fb-field">
          <span class="fb-label">Table Name</span>
          <input
            type="text"
            class="fb-input"
            data-builder-field="tableName"
            value="${escapeHtml(form.tableName)}"
            placeholder="Sales_Table"
          />
        </label>
      `
      : '';

  const targetSectionHtml = templateMeta.needsSecondary
    ? `
      <div class="fb-group-box">
        <div class="fb-group-head">
          <span class="fb-group-title">Target / Secondary Sheet</span>
          <span class="meta-pill">${escapeHtml(headerBadgeText(secondarySheet))}</span>
        </div>
        <div class="fb-grid-2">
          <label class="fb-field">
            <span class="fb-label">Target Sheet</span>
            <select class="fb-select" data-builder-field="secondarySheet">
              ${renderSheetOptions(workbook, secondarySheet.name)}
            </select>
          </label>
          ${
            templateMeta.needsTargetKey
              ? `
                <label class="fb-field">
                  <span class="fb-label">Target Key Column</span>
                  <select class="fb-select" data-builder-field="targetKeyColumn">
                    ${renderColumnOptions(secondarySheet, form.targetKeyColumn)}
                  </select>
                </label>
              `
              : `
                <label class="fb-field">
                  <span class="fb-label">${escapeHtml(templateMeta.secondaryLabel ?? 'Target Column')}</span>
                  <select class="fb-select" data-builder-field="secondaryColumn">
                    ${renderColumnOptions(secondarySheet, form.secondaryColumn)}
                  </select>
                </label>
              `
          }
        </div>
        ${
          templateMeta.needsTargetKey
            ? `
              <label class="fb-field">
                <span class="fb-label">${escapeHtml(templateMeta.secondaryLabel ?? 'Return Column')}</span>
                <select class="fb-select" data-builder-field="secondaryColumn">
                  ${renderColumnOptions(secondarySheet, form.secondaryColumn)}
                </select>
              </label>
            `
            : ''
        }
      </div>
    `
    : '';

  const extraCriteriaHtml = templateMeta.supportsExtraCriteria
    ? `
      <div class="fb-group-box">
        <label class="fb-checkbox-inline">
          <input
            type="checkbox"
            data-builder-field="extraCriteriaEnabled"
            ${form.extraCriteriaEnabled ? 'checked' : ''}
          />
          <span>Add 2nd condition (multi-criteria)</span>
        </label>
        ${
          form.extraCriteriaEnabled
            ? `
              <div class="fb-grid-2">
                <label class="fb-field">
                  <span class="fb-label">Condition 2 Sheet</span>
                  <select class="fb-select" data-builder-field="extraCriteriaSheet">
                    ${renderSheetOptions(workbook, extraSheet.name)}
                  </select>
                </label>
                <label class="fb-field">
                  <span class="fb-label">Condition 2 Column</span>
                  <select class="fb-select" data-builder-field="extraCriteriaColumn">
                    ${renderColumnOptions(extraSheet, form.extraCriteriaColumn)}
                  </select>
                </label>
              </div>
              <label class="fb-field">
                <span class="fb-label">Condition 2 Value / Cell</span>
                <input
                  type="text"
                  class="fb-input"
                  data-builder-field="extraCriteriaValue"
                  value="${escapeHtml(form.extraCriteriaValue)}"
                  placeholder="${templateMeta.needsTargetKey ? 'C5 (matching anchor cell)' : 'Active'}"
                />
              </label>
            `
            : ''
        }
      </div>
    `
    : '';

  const rowNumberFieldHtml =
    templateMeta.needsRowNumber && form.referenceStyle !== 'structuredTable'
      ? `
        <label class="fb-field">
          <span class="fb-label">Anchor / Target Row Number</span>
          <input
            type="number"
            min="1"
            max="1048576"
            class="fb-input"
            data-builder-field="rowNumber"
            value="${escapeHtml(String(form.rowNumber))}"
          />
        </label>
      `
      : '';

  const lookupPlaceholder = templateMeta.lookupOptional
    ? previewAutoAnchorCell(form, workbook)
    : (templateMeta.lookupPlaceholder ?? 'A2');

  const lookupFieldHtml = templateMeta.needsLookupOrCriteria
    ? `
      <label class="fb-field">
        <span class="fb-label">${escapeHtml(templateMeta.lookupLabel ?? 'Lookup / Criteria')}</span>
        <input
          type="text"
          class="fb-input"
          data-builder-field="lookupOrCriteria"
          value="${escapeHtml(form.lookupOrCriteria)}"
          placeholder="${escapeHtml(lookupPlaceholder)}"
        />
      </label>
    `
    : '';

  const fallbackFieldHtml = templateMeta.needsFallbackOrDelimiter
    ? `
      <label class="fb-field">
        <span class="fb-label">${escapeHtml(templateMeta.fallbackLabel ?? 'Fallback / Delimiter')}</span>
        <input
          type="text"
          class="fb-input"
          data-builder-field="fallbackOrDelimiter"
          value="${escapeHtml(form.fallbackOrDelimiter)}"
          placeholder="${escapeHtml(templateMeta.fallbackPlaceholder ?? '')}"
        />
      </label>
    `
    : '';

  let outputHtml = '';
  if (error) {
    outputHtml = `
      <div class="fb-error-box" role="alert">
        <strong>Unable to generate formula:</strong> ${escapeHtml(error)}
      </div>
    `;
  } else if (result) {
    const compat = result.compatibility;
    const notesHtml =
      result.notes.length > 0
        ? `
          <div class="fb-notes-box" role="note">
            ${result.notes.map((n) => `<div>${escapeHtml(n)}</div>`).join('')}
          </div>
        `
        : '';

    const diagnosticsHtml = compat.diagnostics
      .filter((d) => d.supportLevel !== 'supported')
      .map((diag) => {
        const altsHtml =
          diag.alternatives.length > 0
            ? `
              <div class="fb-alt-list">
                ${diag.alternatives
                  .map(
                    (alt) => `
                      <div class="fb-alt-card">
                        <div class="fb-alt-head">
                          <strong>${escapeHtml(alt.functionName)}</strong>
                          <span class="meta-pill">Min: ${escapeHtml(alt.minVersion)}</span>
                        </div>
                        <code class="fb-alt-code">${escapeHtml(alt.template)}</code>
                        <p class="fb-alt-diff">${escapeHtml(alt.semanticDifferences)}</p>
                      </div>
                    `,
                  )
                  .join('')}
              </div>
            `
            : '';

        return `
          <div class="fb-diag-card fb-diag-${escapeHtml(diag.supportLevel)}">
            <div class="fb-diag-head">
              <strong>${escapeHtml(diag.functionName)}</strong>
              <span class="fb-badge ${supportBadgeClass(diag.supportLevel)}">${escapeHtml(supportBadgeLabel(diag.supportLevel))}</span>
            </div>
            <p class="fb-diag-msg">${escapeHtml(diag.message)}</p>
            ${altsHtml}
          </div>
        `;
      })
      .join('');

    const validationIssuesHtml =
      result.validation.issues.length > 0
        ? `
          <div class="fb-validation-list">
            ${result.validation.issues
              .map(
                (issue) => `
                  <div class="fb-issue fb-issue-${escapeHtml(issue.severity)}">
                    <strong>${escapeHtml(issue.code)}:</strong> ${escapeHtml(issue.message)}
                  </div>
                `,
              )
              .join('')}
          </div>
        `
        : `<div class="fb-issue fb-issue-ok">Reference and syntax checks passed offline.</div>`;

    const clausesRowsHtml = result.clauses
      .map(
        (c) => `
          <tr>
            <td class="fb-clause-label">${escapeHtml(c.label)}</td>
            <td class="formula-expr-cell"><code>${escapeHtml(c.expression)}</code></td>
            <td>${escapeHtml(c.explanation)}</td>
          </tr>
        `,
      )
      .join('');

    const refsHtml = result.resolvedReferences
      .map((r) => `<code class="fb-ref-pill">${escapeHtml(r)}</code>`)
      .join('');

    const copyBtnLabel = copyNotice ? escapeHtml(copyNotice) : 'Copy Formula';

    outputHtml = `
      <div class="fb-preview-card">
        <div class="fb-preview-head">
          <div class="fb-preview-title">
            <span>Generated Formula</span>
            <span class="fb-badge ${supportBadgeClass(compat.overallSupport)}">
              ${escapeHtml(supportBadgeLabel(compat.overallSupport))}
            </span>
          </div>
          <button
            type="button"
            class="fb-copy-btn"
            data-action="copy-formula"
          >
            ${copyBtnLabel}
          </button>
        </div>
        <pre class="fb-formula-code"><code>${escapeHtml(result.formula)}</code></pre>
        <div class="fb-refs-row">
          <span class="fb-label-inline">Resolved Refs:</span>
          ${refsHtml}
        </div>
      </div>

      ${notesHtml}
      ${diagnosticsHtml}

      <div class="fb-section">
        <h3 class="fb-section-title">Clause Breakdown</h3>
        <div class="table-scroll-container">
          <table class="meta-table fb-clause-table">
            <thead>
              <tr>
                <th>Clause</th>
                <th>Expression</th>
                <th>Explanation</th>
              </tr>
            </thead>
            <tbody>
              ${clausesRowsHtml}
            </tbody>
          </table>
        </div>
      </div>

      <div class="fb-section">
        <h3 class="fb-section-title">Validation</h3>
        ${validationIssuesHtml}
      </div>
    `;
  } else {
    outputHtml = `
      <div class="panel-empty-state">
        <h3>Ready to build a formula</h3>
        <p>Select a worksheet column and click <strong>Generate Formula</strong>.</p>
      </div>
    `;
  }

  return `
    <div class="fb-layout">
      <div class="fb-safety-banner">
        <strong>Read-only offline builder:</strong> Formulas are generated locally from scanned metadata for inspection and copy/paste. Original workbooks are never modified, and no functions are silently substituted.
      </div>

      <div class="fb-metadata-strip">
        <div class="fb-metadata-head">
          <strong>${escapeHtml(primarySheet.name)}</strong>
          <span class="meta-pill">${escapeHtml(headerBadgeText(primarySheet))}</span>
          <span class="meta-pill">${primarySheet.columns.length} columns</span>
        </div>
        <div class="fb-col-chips">
          ${columnChipsHtml}
        </div>
      </div>

      <div class="fb-columns">
        <div class="fb-controls-card">
          <div class="fb-field">
            <span class="fb-label">Intent</span>
            <div class="fb-intent-group">
              ${intentButtonsHtml}
            </div>
          </div>

          <div class="fb-grid-2">
            <label class="fb-field">
              <span class="fb-label">Template</span>
              <select class="fb-select" data-builder-field="template">
                ${templateOptionsHtml}
              </select>
            </label>
            <label class="fb-field">
              <span class="fb-label">Target Excel Version</span>
              <select class="fb-select" data-builder-field="targetVersion">
                ${versionOptionsHtml}
              </select>
            </label>
          </div>
          <p class="fb-template-desc">${escapeHtml(templateMeta.description)}</p>

          <div class="fb-grid-2">
            <label class="fb-field">
              <span class="fb-label">Reference Style</span>
              <select class="fb-select" data-builder-field="referenceStyle">
                ${styleOptionsHtml}
              </select>
            </label>
            <label class="fb-field fb-checkbox-field">
              <input
                type="checkbox"
                data-builder-field="includeSheetPrefix"
                ${form.includeSheetPrefix ? 'checked' : ''}
              />
              <span>Prefix primary sheet (e.g. <code>Sheet1!</code>)</span>
            </label>
          </div>

          ${tableNameFieldHtml}

          <div class="fb-group-box">
            <div class="fb-group-head">
              <span class="fb-group-title">Source / Anchor Sheet</span>
              <span class="meta-pill">${escapeHtml(headerBadgeText(primarySheet))}</span>
            </div>
            <div class="fb-grid-2">
              <label class="fb-field">
                <span class="fb-label">Primary Sheet</span>
                <select class="fb-select" data-builder-field="primarySheet">
                  ${renderSheetOptions(workbook, primarySheet.name)}
                </select>
              </label>
              <label class="fb-field">
                <span class="fb-label">${escapeHtml(templateMeta.primaryLabel)}</span>
                <select class="fb-select" data-builder-field="primaryColumn">
                  ${renderColumnOptions(primarySheet, form.primaryColumn)}
                </select>
              </label>
            </div>
          </div>

          ${targetSectionHtml}
          ${rowNumberFieldHtml}
          ${lookupFieldHtml}
          ${extraCriteriaHtml}
          ${fallbackFieldHtml}

          <div class="fb-actions">
            <button type="button" class="btn btn-primary" data-action="generate-formula">
              Generate Formula
            </button>
          </div>
        </div>

        <div class="fb-output-card">
          ${outputHtml}
        </div>
      </div>
    </div>
  `;
}
