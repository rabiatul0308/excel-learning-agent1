use serde::{Deserialize, Serialize};

use crate::workbook::formula::{
    analyze_formula_compatibility, generate_formula, validate_formula, CompatibilityReport,
    ExcelVersion, FormulaCatalog, FormulaCatalogEntry, FormulaGenerationRequest, GeneratedFormula,
    StructuredTableSchema, ValidationContext, ValidationResult,
};
use crate::workbook::model::WorkbookMetadata;

/// Input payload for `build_formula`.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct BuildFormulaInput {
    pub request: FormulaGenerationRequest,
    pub workbook: Option<WorkbookMetadata>,
    pub active_sheet: Option<String>,
    #[serde(default)]
    pub tables: Vec<StructuredTableSchema>,
}

/// Input payload for `validate_formula_expression`.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ValidateFormulaInput {
    pub formula: String,
    pub target_version: ExcelVersion,
    pub workbook: Option<WorkbookMetadata>,
    pub active_sheet: Option<String>,
    #[serde(default)]
    pub tables: Vec<StructuredTableSchema>,
}

/// Combined validation and compatibility payload returned by `validate_formula_expression`.
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ValidateFormulaResponse {
    pub validation: ValidationResult,
    pub compatibility: CompatibilityReport,
}

/// Returns the built-in offline formula catalog metadata across all 9 categories.
#[tauri::command]
pub fn get_formula_catalog() -> Vec<FormulaCatalogEntry> {
    FormulaCatalog::builtin()
        .all()
        .into_iter()
        .cloned()
        .collect()
}

/// Generates a formula strictly matching the requested template and metadata without silent substitution.
#[tauri::command]
pub fn build_formula(input: BuildFormulaInput) -> Result<GeneratedFormula, String> {
    let catalog = FormulaCatalog::builtin();
    let ctx = ValidationContext {
        workbook: input.workbook.as_ref(),
        active_sheet: input.active_sheet.as_deref(),
        tables: input.tables,
    };

    generate_formula(&input.request, &ctx, &catalog).map_err(|err| err.to_string())
}

/// Validates a formula expression and evaluates target-Excel version compatibility offline.
#[tauri::command]
pub fn validate_formula_expression(input: ValidateFormulaInput) -> ValidateFormulaResponse {
    let catalog = FormulaCatalog::builtin();
    let ctx = ValidationContext {
        workbook: input.workbook.as_ref(),
        active_sheet: input.active_sheet.as_deref(),
        tables: input.tables,
    };

    ValidateFormulaResponse {
        validation: validate_formula(&input.formula, &ctx),
        compatibility: analyze_formula_compatibility(&input.formula, input.target_version, &catalog),
    }
}
