pub mod catalog;
pub mod compatibility;
pub mod generator;
pub mod validator;

pub use catalog::{FormulaCatalog, FormulaCatalogEntry, FormulaCategory, ParameterSpec};
pub use compatibility::{
    analyze_formula_compatibility, check_function_compatibility, extract_function_names,
    normalize_function_name, AlternativeSuggestion, CompatibilityDiagnostic, CompatibilityReport,
    ExcelVersion, SupportLevel,
};
pub use generator::{
    format_sheet_prefix, generate_formula, resolve_column_cell_with_style, resolve_column_range,
    resolve_column_range_with_style, CriteriaPairSpec, FormulaClause, FormulaGenerationError,
    FormulaGenerationRequest, FormulaIntent, FormulaTargetSpec, FormulaTemplateKind,
    GeneratedFormula, ReferenceStyle,
};
pub use validator::{
    col_letters_to_index, validate_a1_cell_ref, validate_a1_range_ref, validate_formula,
    validate_structured_ref, ReferenceKind, StructuredTableSchema, ValidationContext,
    ValidationIssue, ValidationResult, ValidationSeverity,
};
