use serde::{Deserialize, Serialize};
use thiserror::Error;

use crate::workbook::formula::catalog::FormulaCatalog;
use crate::workbook::formula::compatibility::{
    analyze_formula_compatibility, CompatibilityReport, ExcelVersion, SupportLevel,
};
use crate::workbook::formula::validator::{
    col_letters_to_index, validate_formula, ValidationContext, ValidationResult,
};
use crate::workbook::model::{ColumnProfile, WorksheetMetadata};

/// Reference formatting style emitted by the metadata-driven formula builder.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ReferenceStyle {
    #[default]
    A1,
    Absolute,
    MixedCol,
    MixedRow,
    StructuredTable,
}

/// High-level user intent organizing formula templates.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum FormulaIntent {
    BasicCleanup,
    MathReconciliation,
    CrossSheetLookup,
    DuplicateAnomalyAudit,
    DynamicArray,
}

/// One readable step explaining how a generated formula works.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FormulaClause {
    pub label: String,
    pub expression: String,
    pub explanation: String,
}

/// Supported metadata-driven formula generation templates.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum FormulaTemplateKind {
    // Basic cleanup
    TrimCleanText,
    ProperCaseText,
    TextJoinList,
    // Math / reconciliation
    SumColumn,
    AverageColumn,
    CountNonEmpty,
    SumIfEquals,
    SumIfsMulti,
    CountIfsMulti,
    RowMultiply,
    ReconcileVariance,
    // Cross-sheet lookup
    XLookupExact,
    IndexMatchExact,
    VLookupExact,
    // Duplicate / anomaly audit
    DuplicateFlag,
    MissingOrErrorAudit,
    // Dynamic array
    FilterByEquality,
    UniqueValues,
    SortColumn,
}

impl FormulaTemplateKind {
    pub fn intent(&self) -> FormulaIntent {
        match self {
            FormulaTemplateKind::TrimCleanText
            | FormulaTemplateKind::ProperCaseText
            | FormulaTemplateKind::TextJoinList => FormulaIntent::BasicCleanup,
            FormulaTemplateKind::SumColumn
            | FormulaTemplateKind::AverageColumn
            | FormulaTemplateKind::CountNonEmpty
            | FormulaTemplateKind::SumIfEquals
            | FormulaTemplateKind::SumIfsMulti
            | FormulaTemplateKind::CountIfsMulti
            | FormulaTemplateKind::RowMultiply
            | FormulaTemplateKind::ReconcileVariance => FormulaIntent::MathReconciliation,
            FormulaTemplateKind::XLookupExact
            | FormulaTemplateKind::IndexMatchExact
            | FormulaTemplateKind::VLookupExact => FormulaIntent::CrossSheetLookup,
            FormulaTemplateKind::DuplicateFlag | FormulaTemplateKind::MissingOrErrorAudit => {
                FormulaIntent::DuplicateAnomalyAudit
            }
            FormulaTemplateKind::FilterByEquality
            | FormulaTemplateKind::UniqueValues
            | FormulaTemplateKind::SortColumn => FormulaIntent::DynamicArray,
        }
    }
}

/// Target column or range specification resolved into an Excel reference.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", tag = "kind")]
pub enum FormulaTargetSpec {
    #[serde(rename_all = "camelCase")]
    WorksheetColumn {
        sheet_name: String,
        column_header: String,
        include_sheet_prefix: bool,
        #[serde(default)]
        reference_style: ReferenceStyle,
        #[serde(default)]
        table_name: Option<String>,
        #[serde(default)]
        row_number: Option<u32>,
    },
    #[serde(rename_all = "camelCase")]
    ExplicitRange {
        range: String,
    },
    #[serde(rename_all = "camelCase")]
    StructuredTableColumn {
        table_name: String,
        column_name: String,
    },
}

/// Additional criteria column + value pair for multi-criteria formulas (`SUMIFS`, `COUNTIFS`,
/// multi-criteria `XLOOKUP`, and multi-criteria `INDEX/MATCH`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CriteriaPairSpec {
    pub target: FormulaTargetSpec,
    pub criteria: String,
}

/// Request payload for metadata-driven, non-substituting formula generation.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FormulaGenerationRequest {
    pub template: FormulaTemplateKind,
    pub target_version: ExcelVersion,
    pub primary_target: FormulaTargetSpec,
    pub secondary_target: Option<FormulaTargetSpec>,
    #[serde(default)]
    pub target_key_target: Option<FormulaTargetSpec>,
    pub lookup_or_criteria: Option<String>,
    pub fallback_or_delimiter: Option<String>,
    #[serde(default)]
    pub extra_criteria: Vec<CriteriaPairSpec>,
}

/// Generated formula alongside clause breakdown, compatibility, and reference diagnostics.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GeneratedFormula {
    pub formula: String,
    pub template: FormulaTemplateKind,
    pub intent: FormulaIntent,
    pub resolved_references: Vec<String>,
    pub clauses: Vec<FormulaClause>,
    pub compatibility: CompatibilityReport,
    pub validation: ValidationResult,
    pub notes: Vec<String>,
}

/// Errors produced when resolving targets or validating required template arguments.
#[derive(Debug, Error, PartialEq, Eq)]
pub enum FormulaGenerationError {
    #[error("Worksheet '{sheet_name}' was not found in workbook metadata.")]
    WorksheetNotFound { sheet_name: String },

    #[error("Column '{column_header}' was not found on worksheet '{sheet_name}'.")]
    ColumnNotFound {
        sheet_name: String,
        column_header: String,
    },

    #[error("Worksheet '{sheet_name}' is empty and has no usable data range.")]
    WorksheetEmpty { sheet_name: String },

    #[error("Template requires argument '{argument}'.")]
    MissingRequiredArgument { argument: &'static str },

    #[error("{message}")]
    InvalidTargetOrder { message: String },
}

fn looks_like_a1_identifier(name: &str) -> bool {
    let col_len = name
        .find(|c: char| !c.is_ascii_alphabetic())
        .unwrap_or(name.len());
    if col_len == 0 || col_len == name.len() || col_len > 3 {
        return false;
    }
    let letters = &name[..col_len];
    let digits = &name[col_len..];
    digits.chars().all(|c| c.is_ascii_digit()) && col_letters_to_index(letters).is_some()
}

/// Format an Excel sheet prefix (`Sheet1!` or `'Q1 Sales'!`), escaping single quotes as `''`.
/// Also quotes sheet names starting with a digit or matching an A1-style cell identifier (`Q1`, `FY2026`).
pub fn format_sheet_prefix(sheet_name: &str) -> String {
    let starts_with_digit = sheet_name
        .chars()
        .next()
        .is_some_and(|c| c.is_ascii_digit());
    let has_special_chars = !sheet_name
        .chars()
        .all(|c| c.is_ascii_alphanumeric() || c == '_');
    let needs_quotes = sheet_name.is_empty()
        || starts_with_digit
        || has_special_chars
        || looks_like_a1_identifier(sheet_name);
    if needs_quotes {
        let escaped = sheet_name.replace('\'', "''");
        format!("'{}'!", escaped)
    } else {
        format!("{}!", sheet_name)
    }
}

fn sanitize_default_table_name(sheet_name: &str) -> String {
    let mut cleaned = String::new();
    for ch in sheet_name.chars() {
        if ch.is_ascii_alphanumeric() || ch == '_' {
            cleaned.push(ch);
        } else if !cleaned.ends_with('_') {
            cleaned.push('_');
        }
    }
    let trimmed = cleaned.trim_matches('_');
    if trimmed.is_empty() {
        "Sheet_Table".to_string()
    } else if trimmed
        .chars()
        .next()
        .is_some_and(|c| c.is_ascii_digit())
    {
        format!("T_{}_Table", trimmed)
    } else {
        format!("{}_Table", trimmed)
    }
}

fn effective_table_name(worksheet_name: &str, override_name: Option<&str>) -> String {
    override_name
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .map(ToString::to_string)
        .unwrap_or_else(|| sanitize_default_table_name(worksheet_name))
}

fn format_structured_col(table_name: &str, column_name: &str) -> String {
    if column_name.contains(' ')
        || column_name.contains('[')
        || column_name.contains(']')
        || column_name.contains('#')
    {
        format!("{}[[{}]]", table_name, column_name)
    } else {
        format!("{}[{}]", table_name, column_name)
    }
}

fn format_structured_row_cell(table_name: &str, column_name: &str) -> String {
    if column_name.contains(' ')
        || column_name.contains('[')
        || column_name.contains(']')
        || column_name.contains('#')
    {
        format!("{}[@[{}]]", table_name, column_name)
    } else {
        format!("{}[@{}]", table_name, column_name)
    }
}

fn format_cell_coords(col: &str, row: u32, style: ReferenceStyle) -> String {
    match style {
        ReferenceStyle::A1 | ReferenceStyle::StructuredTable => format!("{}{}", col, row),
        ReferenceStyle::Absolute => format!("${}${}", col, row),
        ReferenceStyle::MixedCol => format!("${}{}", col, row),
        ReferenceStyle::MixedRow => format!("{}${}", col, row),
    }
}

fn format_range_coords(
    start_col: &str,
    start_row: u32,
    end_col: &str,
    end_row: u32,
    style: ReferenceStyle,
) -> String {
    format!(
        "{}:{}",
        format_cell_coords(start_col, start_row, style),
        format_cell_coords(end_col, end_row, style)
    )
}

fn find_column<'a>(
    worksheet: &'a WorksheetMetadata,
    column_header: &str,
) -> Result<(&'a ColumnProfile, u32, u32), FormulaGenerationError> {
    let Some(used_range) = &worksheet.used_range else {
        return Err(FormulaGenerationError::WorksheetEmpty {
            sheet_name: worksheet.name.clone(),
        });
    };

    let Some(col) = worksheet
        .columns
        .iter()
        .find(|c| c.header.eq_ignore_ascii_case(column_header.trim()))
    else {
        return Err(FormulaGenerationError::ColumnNotFound {
            sheet_name: worksheet.name.clone(),
            column_header: column_header.to_string(),
        });
    };

    let start_row = if worksheet.has_detected_headers && worksheet.data_row_count > 0 {
        worksheet
            .header_row_number
            .unwrap_or(used_range.start_row)
            .saturating_add(1)
    } else {
        used_range.start_row
    };
    let end_row = used_range.end_row.max(start_row);

    Ok((col, start_row, end_row))
}

/// Resolve a worksheet column header (case-insensitive) to its A1 data range.
pub fn resolve_column_range(
    worksheet: &WorksheetMetadata,
    column_header: &str,
    include_sheet_prefix: bool,
) -> Result<String, FormulaGenerationError> {
    resolve_column_range_with_style(
        worksheet,
        column_header,
        include_sheet_prefix,
        ReferenceStyle::A1,
        None,
    )
}

/// Resolve a worksheet column header to an `A1`, `Absolute`, `MixedCol`, `MixedRow`, or `StructuredTable` range.
pub fn resolve_column_range_with_style(
    worksheet: &WorksheetMetadata,
    column_header: &str,
    include_sheet_prefix: bool,
    reference_style: ReferenceStyle,
    table_name: Option<&str>,
) -> Result<String, FormulaGenerationError> {
    let (col, start_row, end_row) = find_column(worksheet, column_header)?;

    match reference_style {
        ReferenceStyle::StructuredTable => {
            let tbl = effective_table_name(&worksheet.name, table_name);
            Ok(format_structured_col(&tbl, &col.header))
        }
        style => {
            let prefix = if include_sheet_prefix {
                format_sheet_prefix(&worksheet.name)
            } else {
                String::new()
            };
            Ok(format!(
                "{}{}",
                prefix,
                format_range_coords(&col.column_letter, start_row, &col.column_letter, end_row, style)
            ))
        }
    }
}

/// Resolve a worksheet column header to a single row-level reference (`E5`, `$E$5`, `$E5`, `E$5`, or `Tbl[@Col]`).
pub fn resolve_column_cell_with_style(
    worksheet: &WorksheetMetadata,
    column_header: &str,
    include_sheet_prefix: bool,
    reference_style: ReferenceStyle,
    table_name: Option<&str>,
    row_number: Option<u32>,
) -> Result<String, FormulaGenerationError> {
    let (col, start_row, _end_row) = find_column(worksheet, column_header)?;
    let row = row_number.filter(|r| *r >= 1).unwrap_or(start_row);

    match reference_style {
        ReferenceStyle::StructuredTable => {
            let tbl = effective_table_name(&worksheet.name, table_name);
            Ok(format_structured_row_cell(&tbl, &col.header))
        }
        style => {
            let prefix = if include_sheet_prefix {
                format_sheet_prefix(&worksheet.name)
            } else {
                String::new()
            };
            Ok(format!(
                "{}{}",
                prefix,
                format_cell_coords(&col.column_letter, row, style)
            ))
        }
    }
}

fn find_worksheet<'a>(
    ctx: &'a ValidationContext<'_>,
    sheet_name: &str,
) -> Result<&'a WorksheetMetadata, FormulaGenerationError> {
    let Some(workbook) = ctx.workbook else {
        return Err(FormulaGenerationError::WorksheetNotFound {
            sheet_name: sheet_name.to_string(),
        });
    };
    workbook
        .worksheets
        .iter()
        .find(|w| w.name.eq_ignore_ascii_case(sheet_name))
        .ok_or_else(|| FormulaGenerationError::WorksheetNotFound {
            sheet_name: sheet_name.to_string(),
        })
}

fn spec_sheet_name(spec: &FormulaTargetSpec) -> Option<&str> {
    match spec {
        FormulaTargetSpec::WorksheetColumn { sheet_name, .. } => Some(sheet_name.as_str()),
        _ => None,
    }
}

fn resolve_target_range(
    spec: &FormulaTargetSpec,
    ctx: &ValidationContext<'_>,
) -> Result<String, FormulaGenerationError> {
    resolve_target_range_force_prefix(spec, ctx, false)
}

fn resolve_target_range_force_prefix(
    spec: &FormulaTargetSpec,
    ctx: &ValidationContext<'_>,
    force_sheet_prefix: bool,
) -> Result<String, FormulaGenerationError> {
    match spec {
        FormulaTargetSpec::WorksheetColumn {
            sheet_name,
            column_header,
            include_sheet_prefix,
            reference_style,
            table_name,
            ..
        } => {
            let ws = find_worksheet(ctx, sheet_name)?;
            resolve_column_range_with_style(
                ws,
                column_header,
                *include_sheet_prefix || force_sheet_prefix,
                *reference_style,
                table_name.as_deref(),
            )
        }
        FormulaTargetSpec::ExplicitRange { range } => Ok(range.trim().to_string()),
        FormulaTargetSpec::StructuredTableColumn {
            table_name,
            column_name,
        } => Ok(format_structured_col(table_name.trim(), column_name.trim())),
    }
}

fn resolve_target_cell(
    spec: &FormulaTargetSpec,
    ctx: &ValidationContext<'_>,
) -> Result<String, FormulaGenerationError> {
    match spec {
        FormulaTargetSpec::WorksheetColumn {
            sheet_name,
            column_header,
            include_sheet_prefix,
            reference_style,
            table_name,
            row_number,
        } => {
            let ws = find_worksheet(ctx, sheet_name)?;
            resolve_column_cell_with_style(
                ws,
                column_header,
                *include_sheet_prefix,
                *reference_style,
                table_name.as_deref(),
                *row_number,
            )
        }
        FormulaTargetSpec::ExplicitRange { range } => {
            let trimmed = range.trim();
            if let Some((start, _)) = trimmed.split_once(':') {
                Ok(start.trim().to_string())
            } else {
                Ok(trimmed.to_string())
            }
        }
        FormulaTargetSpec::StructuredTableColumn {
            table_name,
            column_name,
        } => Ok(format_structured_row_cell(
            table_name.trim(),
            column_name.trim(),
        )),
    }
}

fn require_secondary<'a>(
    request: &'a FormulaGenerationRequest,
) -> Result<&'a FormulaTargetSpec, FormulaGenerationError> {
    request
        .secondary_target
        .as_ref()
        .ok_or(FormulaGenerationError::MissingRequiredArgument {
            argument: "secondaryTarget",
        })
}

fn require_arg<'a>(
    value: &'a Option<String>,
    argument: &'static str,
) -> Result<&'a str, FormulaGenerationError> {
    value
        .as_deref()
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .ok_or(FormulaGenerationError::MissingRequiredArgument { argument })
}

fn is_cross_sheet(a: &FormulaTargetSpec, b: &FormulaTargetSpec) -> bool {
    match (spec_sheet_name(a), spec_sheet_name(b)) {
        (Some(sa), Some(sb)) => !sa.eq_ignore_ascii_case(sb),
        _ => false,
    }
}

fn escape_excel_string(raw: &str) -> String {
    raw.replace('"', "\"\"")
}

fn format_criteria_literal(raw: &str) -> String {
    let trimmed = raw.trim();
    if trimmed.starts_with('"') && trimmed.ends_with('"') && trimmed.len() >= 2 {
        trimmed.to_string()
    } else {
        format!("\"{}\"", escape_excel_string(trimmed))
    }
}

fn clause(label: &str, expression: impl Into<String>, explanation: impl Into<String>) -> FormulaClause {
    FormulaClause {
        label: label.to_string(),
        expression: expression.into(),
        explanation: explanation.into(),
    }
}

fn leftward_vlookup_recommendation(target_version: ExcelVersion) -> &'static str {
    if target_version.is_at_least(ExcelVersion::Excel2021) {
        "Choose XLOOKUP or INDEX/MATCH instead (no silent substitution was performed)."
    } else {
        "Choose INDEX/MATCH instead (XLOOKUP requires Excel 2021 or newer; no silent substitution was performed)."
    }
}

/// Generate a formula strictly matching the requested template without silently substituting
/// functions when unsupported in `request.target_version`.
pub fn generate_formula(
    request: &FormulaGenerationRequest,
    ctx: &ValidationContext<'_>,
    catalog: &FormulaCatalog,
) -> Result<GeneratedFormula, FormulaGenerationError> {
    let mut resolved_references = Vec::new();
    let mut clauses = Vec::new();
    let mut notes = Vec::new();

    let formula = match request.template {
        FormulaTemplateKind::TrimCleanText => {
            let cell = resolve_target_cell(&request.primary_target, ctx)?;
            resolved_references.push(cell.clone());
            clauses.push(clause(
                "Source Cell",
                &cell,
                "Row-level text cell to clean and normalize.",
            ));
            clauses.push(clause(
                "CLEAN(...)",
                format!("CLEAN({})", cell),
                "Strips non-printable ASCII control characters (codes 0-31).",
            ));
            clauses.push(clause(
                "TRIM(...)",
                format!("TRIM(CLEAN({}))", cell),
                "Removes leading, trailing, and repeated internal ASCII spaces.",
            ));
            format!("=TRIM(CLEAN({}))", cell)
        }
        FormulaTemplateKind::ProperCaseText => {
            let cell = resolve_target_cell(&request.primary_target, ctx)?;
            resolved_references.push(cell.clone());
            clauses.push(clause(
                "Source Cell",
                &cell,
                "Row-level text cell to format in Title Case.",
            ));
            clauses.push(clause(
                "TRIM(...)",
                format!("TRIM({})", cell),
                "Removes extra leading/trailing spaces before capitalizing.",
            ));
            clauses.push(clause(
                "PROPER(...)",
                format!("PROPER(TRIM({}))", cell),
                "Capitalizes the first letter of each word.",
            ));
            format!("=PROPER(TRIM({}))", cell)
        }
        FormulaTemplateKind::TextJoinList => {
            let range = resolve_target_range(&request.primary_target, ctx)?;
            let delimiter = request
                .fallback_or_delimiter
                .as_deref()
                .unwrap_or(", ");
            let escaped = escape_excel_string(delimiter);
            resolved_references.push(range.clone());
            clauses.push(clause(
                "Delimiter",
                format!("\"{}\"", escaped),
                "Separator inserted between non-empty values.",
            ));
            clauses.push(clause(
                "Ignore Empty",
                "TRUE",
                "Skips blank cells so no duplicate delimiters appear.",
            ));
            clauses.push(clause(
                "Source Range",
                &range,
                "Column or range of text items to concatenate.",
            ));
            format!("=TEXTJOIN(\"{}\", TRUE, {})", escaped, range)
        }
        FormulaTemplateKind::SumColumn => {
            let primary = resolve_target_range(&request.primary_target, ctx)?;
            resolved_references.push(primary.clone());
            clauses.push(clause(
                "Target Range",
                &primary,
                "Numeric column values summed by SUM.",
            ));
            format!("=SUM({})", primary)
        }
        FormulaTemplateKind::AverageColumn => {
            let primary = resolve_target_range(&request.primary_target, ctx)?;
            resolved_references.push(primary.clone());
            clauses.push(clause(
                "Target Range",
                &primary,
                "Numeric column values averaged by AVERAGE.",
            ));
            format!("=AVERAGE({})", primary)
        }
        FormulaTemplateKind::CountNonEmpty => {
            let primary = resolve_target_range(&request.primary_target, ctx)?;
            resolved_references.push(primary.clone());
            clauses.push(clause(
                "Target Range",
                &primary,
                "Counts all non-empty cells (text, numbers, booleans, formulas).",
            ));
            format!("=COUNTA({})", primary)
        }
        FormulaTemplateKind::SumIfEquals => {
            let primary = resolve_target_range(&request.primary_target, ctx)?;
            let criteria = require_arg(&request.lookup_or_criteria, "lookupOrCriteria")?;
            let sum_spec = require_secondary(request)?;
            let cross = is_cross_sheet(&request.primary_target, sum_spec);
            let sum_range = resolve_target_range_force_prefix(sum_spec, ctx, cross)?;
            let crit_expr = format_criteria_literal(criteria);
            resolved_references.push(primary.clone());
            resolved_references.push(sum_range.clone());
            clauses.push(clause(
                "Criteria Range",
                &primary,
                "Range tested against the criterion.",
            ));
            clauses.push(clause(
                "Criterion",
                &crit_expr,
                "Exact value or Excel condition (e.g. >100).",
            ));
            clauses.push(clause(
                "Sum Range",
                &sum_range,
                "Corresponding numeric range summed for matching rows.",
            ));
            format!("=SUMIF({}, {}, {})", primary, crit_expr, sum_range)
        }
        FormulaTemplateKind::SumIfsMulti => {
            let sum_spec = require_secondary(request)?;
            let crit1_spec = request
                .target_key_target
                .as_ref()
                .unwrap_or(&request.primary_target);
            let cross = is_cross_sheet(&request.primary_target, sum_spec)
                || is_cross_sheet(&request.primary_target, crit1_spec);
            let sum_range = resolve_target_range_force_prefix(sum_spec, ctx, cross)?;
            let crit1_range = resolve_target_range_force_prefix(crit1_spec, ctx, cross)?;
            let crit1_raw = require_arg(&request.lookup_or_criteria, "lookupOrCriteria")?;
            let crit1_expr = format_criteria_literal(crit1_raw);

            resolved_references.push(sum_range.clone());
            resolved_references.push(crit1_range.clone());
            clauses.push(clause(
                "Sum Range",
                &sum_range,
                "Numeric column aggregated when all criteria match.",
            ));
            clauses.push(clause(
                "Criteria Pair 1",
                format!("{}, {}", crit1_range, crit1_expr),
                "First condition range and criterion.",
            ));

            let mut args = vec![sum_range, crit1_range, crit1_expr];
            for (idx, pair) in request.extra_criteria.iter().enumerate() {
                let crit_trimmed = pair.criteria.trim();
                if crit_trimmed.is_empty() {
                    continue;
                }
                let pair_cross = is_cross_sheet(&request.primary_target, &pair.target);
                let pair_range = resolve_target_range_force_prefix(&pair.target, ctx, pair_cross)?;
                let pair_expr = format_criteria_literal(crit_trimmed);
                resolved_references.push(pair_range.clone());
                clauses.push(clause(
                    &format!("Criteria Pair {}", idx + 2),
                    format!("{}, {}", pair_range, pair_expr),
                    "Additional condition required for inclusion.",
                ));
                args.push(pair_range);
                args.push(pair_expr);
            }
            format!("=SUMIFS({})", args.join(", "))
        }
        FormulaTemplateKind::CountIfsMulti => {
            let crit1_range = resolve_target_range(&request.primary_target, ctx)?;
            let crit1_raw = require_arg(&request.lookup_or_criteria, "lookupOrCriteria")?;
            let crit1_expr = format_criteria_literal(crit1_raw);

            resolved_references.push(crit1_range.clone());
            clauses.push(clause(
                "Criteria Pair 1",
                format!("{}, {}", crit1_range, crit1_expr),
                "First condition range and criterion.",
            ));

            let mut args = vec![crit1_range, crit1_expr];
            for (idx, pair) in request.extra_criteria.iter().enumerate() {
                let crit_trimmed = pair.criteria.trim();
                if crit_trimmed.is_empty() {
                    continue;
                }
                let pair_cross = is_cross_sheet(&request.primary_target, &pair.target);
                let pair_range = resolve_target_range_force_prefix(&pair.target, ctx, pair_cross)?;
                let pair_expr = format_criteria_literal(crit_trimmed);
                resolved_references.push(pair_range.clone());
                clauses.push(clause(
                    &format!("Criteria Pair {}", idx + 2),
                    format!("{}, {}", pair_range, pair_expr),
                    "Additional condition required to count the row.",
                ));
                args.push(pair_range);
                args.push(pair_expr);
            }
            format!("=COUNTIFS({})", args.join(", "))
        }
        FormulaTemplateKind::RowMultiply => {
            let left = resolve_target_cell(&request.primary_target, ctx)?;
            let right_spec = require_secondary(request)?;
            let right = resolve_target_cell(right_spec, ctx)?;
            resolved_references.push(left.clone());
            resolved_references.push(right.clone());
            clauses.push(clause("Left Operand", &left, "First row-level numeric cell."));
            clauses.push(clause("Right Operand", &right, "Second row-level numeric cell."));
            format!("={}*{}", left, right)
        }
        FormulaTemplateKind::ReconcileVariance => {
            let primary = resolve_target_range(&request.primary_target, ctx)?;
            let secondary_spec = require_secondary(request)?;
            let cross = is_cross_sheet(&request.primary_target, secondary_spec);
            let secondary = resolve_target_range_force_prefix(secondary_spec, ctx, cross)?;
            resolved_references.push(primary.clone());
            resolved_references.push(secondary.clone());
            clauses.push(clause(
                "Primary Total",
                format!("SUM({})", primary),
                "Sums values from the primary column.",
            ));
            clauses.push(clause(
                "Secondary Total",
                format!("SUM({})", secondary),
                "Sums values from the comparison column.",
            ));
            clauses.push(clause(
                "ROUND(..., 2)",
                format!("ROUND(SUM({})-SUM({}), 2)", primary, secondary),
                "Rounds the net variance to 2 decimals to avoid floating-point noise.",
            ));
            format!("=ROUND(SUM({})-SUM({}), 2)", primary, secondary)
        }
        FormulaTemplateKind::XLookupExact => {
            let return_spec = require_secondary(request)?;
            let (lookup_expr, key_range, return_range) =
                if let Some(target_key_spec) = &request.target_key_target {
                    let cross = is_cross_sheet(&request.primary_target, target_key_spec)
                        || is_cross_sheet(&request.primary_target, return_spec);
                    let lookup = match request
                        .lookup_or_criteria
                        .as_deref()
                        .map(str::trim)
                        .filter(|s| !s.is_empty())
                    {
                        Some(explicit) => explicit.to_string(),
                        None => {
                            let anchor = resolve_target_cell(&request.primary_target, ctx)?;
                            resolved_references.push(anchor.clone());
                            anchor
                        }
                    };
                    let key_r = resolve_target_range_force_prefix(target_key_spec, ctx, cross)?;
                    let ret_r = resolve_target_range_force_prefix(return_spec, ctx, cross)?;
                    (lookup, key_r, ret_r)
                } else {
                    let lookup = require_arg(&request.lookup_or_criteria, "lookupOrCriteria")?;
                    let key_r = resolve_target_range(&request.primary_target, ctx)?;
                    let cross = is_cross_sheet(&request.primary_target, return_spec);
                    let ret_r = resolve_target_range_force_prefix(return_spec, ctx, cross)?;
                    (lookup.to_string(), key_r, ret_r)
                };

            let active_extra: Vec<&CriteriaPairSpec> = request
                .extra_criteria
                .iter()
                .filter(|p| !p.criteria.trim().is_empty())
                .collect();

            resolved_references.push(key_range.clone());
            resolved_references.push(return_range.clone());

            let (final_lookup, final_key_array) = if active_extra.is_empty() {
                (lookup_expr, key_range)
            } else {
                let mut l_parts = vec![lookup_expr];
                let mut k_parts = vec![key_range];
                for pair in active_extra {
                    let pair_cross = is_cross_sheet(&request.primary_target, &pair.target);
                    let pair_range =
                        resolve_target_range_force_prefix(&pair.target, ctx, pair_cross)?;
                    resolved_references.push(pair_range.clone());
                    l_parts.push(pair.criteria.trim().to_string());
                    k_parts.push(pair_range);
                }
                notes.push(
                    "Multi-criteria XLOOKUP concatenates keys with \"|\"; ensure values do not contain literal \"|\" characters or add a helper key column."
                        .to_string(),
                );
                (l_parts.join("&\"|\"&"), k_parts.join("&\"|\"&"))
            };

            clauses.push(clause(
                "Lookup Value",
                &final_lookup,
                "Key value(s) searched for in the lookup array.",
            ));
            clauses.push(clause(
                "Lookup Array",
                &final_key_array,
                "Target column(s) scanned for an exact match.",
            ));
            clauses.push(clause(
                "Return Array",
                &return_range,
                "Column providing the matched result.",
            ));
            if let Some(fallback) = request
                .fallback_or_delimiter
                .as_deref()
                .map(str::trim)
                .filter(|s| !s.is_empty())
            {
                let escaped = escape_excel_string(fallback);
                clauses.push(clause(
                    "If Not Found",
                    format!("\"{}\"", escaped),
                    "Returned natively when no exact match exists.",
                ));
                clauses.push(clause("Match Mode", "0", "Enforces exact match."));
                format!(
                    "=XLOOKUP({}, {}, {}, \"{}\", 0)",
                    final_lookup, final_key_array, return_range, escaped
                )
            } else {
                format!("=XLOOKUP({}, {}, {})", final_lookup, final_key_array, return_range)
            }
        }
        FormulaTemplateKind::IndexMatchExact => {
            let return_spec = require_secondary(request)?;
            let (lookup_expr, key_range, return_range) =
                if let Some(target_key_spec) = &request.target_key_target {
                    let cross = is_cross_sheet(&request.primary_target, target_key_spec)
                        || is_cross_sheet(&request.primary_target, return_spec);
                    let lookup = match request
                        .lookup_or_criteria
                        .as_deref()
                        .map(str::trim)
                        .filter(|s| !s.is_empty())
                    {
                        Some(explicit) => explicit.to_string(),
                        None => {
                            let anchor = resolve_target_cell(&request.primary_target, ctx)?;
                            resolved_references.push(anchor.clone());
                            anchor
                        }
                    };
                    let key_r = resolve_target_range_force_prefix(target_key_spec, ctx, cross)?;
                    let ret_r = resolve_target_range_force_prefix(return_spec, ctx, cross)?;
                    (lookup, key_r, ret_r)
                } else {
                    let lookup = require_arg(&request.lookup_or_criteria, "lookupOrCriteria")?;
                    let key_r = resolve_target_range(&request.primary_target, ctx)?;
                    let cross = is_cross_sheet(&request.primary_target, return_spec);
                    let ret_r = resolve_target_range_force_prefix(return_spec, ctx, cross)?;
                    (lookup.to_string(), key_r, ret_r)
                };

            let active_extra: Vec<&CriteriaPairSpec> = request
                .extra_criteria
                .iter()
                .filter(|p| !p.criteria.trim().is_empty())
                .collect();

            resolved_references.push(key_range.clone());
            resolved_references.push(return_range.clone());

            if active_extra.is_empty() {
                clauses.push(clause(
                    "MATCH(...)",
                    format!("MATCH({}, {}, 0)", lookup_expr, key_range),
                    "Finds the exact 1-based row position of the lookup value.",
                ));
                clauses.push(clause(
                    "INDEX(...)",
                    format!("INDEX({}, ...)", return_range),
                    "Returns the cell at that row position from the return column.",
                ));
                format!(
                    "=INDEX({}, MATCH({}, {}, 0))",
                    return_range, lookup_expr, key_range
                )
            } else {
                let mut cond_parts = vec![format!("({}={})", key_range, lookup_expr)];
                for pair in active_extra {
                    let pair_cross = is_cross_sheet(&request.primary_target, &pair.target);
                    let pair_range =
                        resolve_target_range_force_prefix(&pair.target, ctx, pair_cross)?;
                    resolved_references.push(pair_range.clone());
                    cond_parts.push(format!("({}={})", pair_range, pair.criteria.trim()));
                }
                let cond_expr = cond_parts.join("*");
                if request.target_version < ExcelVersion::Excel2021 {
                    notes.push(
                        "Multi-criteria INDEX/MATCH(1, (cond1)*(cond2), 0) requires legacy Ctrl+Shift+Enter (CSE) array entry in Excel 2019 and earlier."
                            .to_string(),
                    );
                }
                clauses.push(clause(
                    "MATCH(1, ...)",
                    format!("MATCH(1, {}, 0)", cond_expr),
                    "Multiplies boolean condition masks and finds the first matching row.",
                ));
                clauses.push(clause(
                    "INDEX(...)",
                    format!("INDEX({}, ...)", return_range),
                    "Returns the matched row value from the return column.",
                ));
                format!("=INDEX({}, MATCH(1, {}, 0))", return_range, cond_expr)
            }
        }
        FormulaTemplateKind::VLookupExact => {
            let (lookup_expr, key_spec, ret_spec_opt) =
                if let Some(target_key_spec) = &request.target_key_target {
                    let lookup = match request
                        .lookup_or_criteria
                        .as_deref()
                        .map(str::trim)
                        .filter(|s| !s.is_empty())
                    {
                        Some(explicit) => explicit.to_string(),
                        None => {
                            let anchor = resolve_target_cell(&request.primary_target, ctx)?;
                            resolved_references.push(anchor.clone());
                            anchor
                        }
                    };
                    (lookup, target_key_spec, request.secondary_target.as_ref())
                } else {
                    let lookup = require_arg(&request.lookup_or_criteria, "lookupOrCriteria")?;
                    (
                        lookup.to_string(),
                        &request.primary_target,
                        request.secondary_target.as_ref(),
                    )
                };

            let (table_ref, col_index) = match (key_spec, ret_spec_opt) {
                (
                    FormulaTargetSpec::WorksheetColumn {
                        sheet_name: sheet_a,
                        column_header: header_a,
                        include_sheet_prefix,
                        reference_style,
                        table_name,
                        ..
                    },
                    Some(FormulaTargetSpec::WorksheetColumn {
                        sheet_name: sheet_b,
                        column_header: header_b,
                        ..
                    }),
                ) => {
                    if !sheet_a.eq_ignore_ascii_case(sheet_b) {
                        return Err(FormulaGenerationError::InvalidTargetOrder {
                            message: "VLOOKUP requires the Target Key Column and Return Column to reside on the same worksheet.".to_string(),
                        });
                    }
                    let ws = find_worksheet(ctx, sheet_a)?;
                    let (col_a, start_row, end_row) = find_column(ws, header_a)?;
                    let (col_b, _, _) = find_column(ws, header_b)?;
                    if col_b.excel_col_index < col_a.excel_col_index {
                        return Err(FormulaGenerationError::InvalidTargetOrder {
                            message: format!(
                                "VLOOKUP cannot return column '{}' ({}) to the left of key column '{}' ({}). {}",
                                col_b.header,
                                col_b.column_letter,
                                col_a.header,
                                col_a.column_letter,
                                leftward_vlookup_recommendation(request.target_version)
                            ),
                        });
                    }
                    let col_idx = col_b.excel_col_index - col_a.excel_col_index + 1;
                    let force_prefix = request.target_key_target.is_some()
                        && is_cross_sheet(&request.primary_target, key_spec);
                    let prefix = if *include_sheet_prefix || force_prefix {
                        format_sheet_prefix(&ws.name)
                    } else {
                        String::new()
                    };
                    let tbl_range = match reference_style {
                        ReferenceStyle::StructuredTable => {
                            let tbl = effective_table_name(&ws.name, table_name.as_deref());
                            if col_a.excel_col_index == col_b.excel_col_index {
                                format_structured_col(&tbl, &col_a.header)
                            } else {
                                format!("{}[[{}]:[{}]]", tbl, col_a.header, col_b.header)
                            }
                        }
                        style => format!(
                            "{}{}",
                            prefix,
                            format_range_coords(
                                &col_a.column_letter,
                                start_row,
                                &col_b.column_letter,
                                end_row,
                                *style
                            )
                        ),
                    };
                    (tbl_range, col_idx)
                }
                _ => {
                    let primary = resolve_target_range(key_spec, ctx)?;
                    let parsed_idx = request
                        .fallback_or_delimiter
                        .as_deref()
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .filter(|n| *n >= 1)
                        .unwrap_or(2);
                    (primary, parsed_idx)
                }
            };
            resolved_references.push(table_ref.clone());
            clauses.push(clause(
                "Lookup Value",
                &lookup_expr,
                "Value searched in the leftmost column of table_array.",
            ));
            clauses.push(clause(
                "Table Array",
                &table_ref,
                "Contiguous table starting at the lookup key column.",
            ));
            clauses.push(clause(
                "Column Index",
                col_index.to_string(),
                "1-based column offset from the leftmost column of table_array.",
            ));
            clauses.push(clause("Exact Match", "FALSE", "Disables approximate matching."));
            format!("=VLOOKUP({}, {}, {}, FALSE)", lookup_expr, table_ref, col_index)
        }
        FormulaTemplateKind::DuplicateFlag => {
            let range = resolve_target_range(&request.primary_target, ctx)?;
            let row_cell = resolve_target_cell(&request.primary_target, ctx)?;
            resolved_references.push(range.clone());
            resolved_references.push(row_cell.clone());
            clauses.push(clause(
                "COUNTIF(...)",
                format!("COUNTIF({}, {})>1", range, row_cell),
                "Counts how many times the current row value appears across the column.",
            ));
            clauses.push(clause(
                "IF Label",
                "\"Duplicate\" / \"Unique\"",
                "Flags repeated entries without hiding or altering source data.",
            ));
            format!(
                "=IF(COUNTIF({}, {})>1, \"Duplicate\", \"Unique\")",
                range, row_cell
            )
        }
        FormulaTemplateKind::MissingOrErrorAudit => {
            let row_cell = resolve_target_cell(&request.primary_target, ctx)?;
            resolved_references.push(row_cell.clone());
            clauses.push(clause(
                "Blank Check",
                format!("ISBLANK({})", row_cell),
                "Labels completely empty cells as \"Missing\".",
            ));
            clauses.push(clause(
                "Error Check",
                format!("ISERROR({})", row_cell),
                "Labels Excel errors (#N/A, #DIV/0!, #VALUE!, etc.) as \"Error\".",
            ));
            clauses.push(clause(
                "Valid Fallback",
                "\"OK\"",
                "Returns \"OK\" when the cell is populated and error-free.",
            ));
            format!(
                "=IF(ISBLANK({}), \"Missing\", IF(ISERROR({}), \"Error\", \"OK\"))",
                row_cell, row_cell
            )
        }
        FormulaTemplateKind::FilterByEquality => {
            let primary = resolve_target_range(&request.primary_target, ctx)?;
            let criteria = require_arg(&request.lookup_or_criteria, "lookupOrCriteria")?;
            let array_spec = require_secondary(request)?;
            let cross = is_cross_sheet(&request.primary_target, array_spec);
            let array_range = resolve_target_range_force_prefix(array_spec, ctx, cross)?;
            resolved_references.push(primary.clone());
            resolved_references.push(array_range.clone());
            clauses.push(clause(
                "Array",
                &array_range,
                "Rows or columns returned when the include test is TRUE.",
            ));
            clauses.push(clause(
                "Include Mask",
                format!("{}={}", primary, criteria),
                "Boolean condition selecting matching rows dynamically.",
            ));
            if let Some(if_empty) = request
                .fallback_or_delimiter
                .as_deref()
                .map(str::trim)
                .filter(|s| !s.is_empty())
            {
                let escaped = escape_excel_string(if_empty);
                clauses.push(clause(
                    "If Empty",
                    format!("\"{}\"", escaped),
                    "Value returned when zero rows match.",
                ));
                format!(
                    "=FILTER({}, {}={}, \"{}\")",
                    array_range, primary, criteria, escaped
                )
            } else {
                format!("=FILTER({}, {}={})", array_range, primary, criteria)
            }
        }
        FormulaTemplateKind::UniqueValues => {
            let primary = resolve_target_range(&request.primary_target, ctx)?;
            resolved_references.push(primary.clone());
            clauses.push(clause(
                "Source Range",
                &primary,
                "Returns distinct values spilling dynamically down the column.",
            ));
            format!("=UNIQUE({})", primary)
        }
        FormulaTemplateKind::SortColumn => {
            let primary = resolve_target_range(&request.primary_target, ctx)?;
            resolved_references.push(primary.clone());
            clauses.push(clause(
                "Source Range",
                &primary,
                "Array or column sorted dynamically.",
            ));
            clauses.push(clause(
                "Sort Index / Order",
                "1, 1",
                "Sorts by the 1st column in ascending order.",
            ));
            format!("=SORT({}, 1, 1)", primary)
        }
    };

    let compatibility = analyze_formula_compatibility(&formula, request.target_version, catalog);
    let validation = validate_formula(&formula, ctx);

    if compatibility.overall_support == SupportLevel::Unsupported {
        notes.push(format!(
            "Requested formula was preserved as written without silent substitution, even though one or more functions are unsupported in {}. Review compatibility diagnostics for non-substituting alternatives and semantic differences.",
            request.target_version.display_name()
        ));
    }

    Ok(GeneratedFormula {
        formula,
        template: request.template,
        intent: request.template.intent(),
        resolved_references,
        clauses,
        compatibility,
        validation,
        notes,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::workbook::formula::validator::StructuredTableSchema;
    use crate::workbook::model::{
        CellRange, ColumnDataType, ColumnProfile, SheetKind, SheetVisibility, TypeBreakdown,
        WorkbookFormat, WorkbookMetadata, WorksheetPreview,
    };

    fn make_col(index: usize, excel_col: u32, letter: &str, header: &str, typ: ColumnDataType) -> ColumnProfile {
        ColumnProfile {
            index,
            excel_col_index: excel_col,
            column_letter: letter.to_string(),
            header: header.to_string(),
            is_detected_header: true,
            inferred_type: typ,
            type_breakdown: TypeBreakdown::default(),
            non_empty_count: 6,
            empty_count: 0,
            formula_count: 0,
            sample_values: Vec::new(),
        }
    }

    fn make_sheet(index: usize, name: &str, header_row: u32, end_row: u32, cols: Vec<ColumnProfile>) -> WorksheetMetadata {
        let end_col = cols.len() as u32;
        WorksheetMetadata {
            index,
            name: name.to_string(),
            kind: SheetKind::Worksheet,
            visibility: SheetVisibility::Visible,
            is_empty: false,
            used_range: Some(CellRange {
                a1_notation: format!("A{}:{} {}", header_row, 'D', end_row),
                start_row: header_row,
                start_col: 1,
                end_row,
                end_col,
            }),
            used_row_count: (end_row - header_row + 1) as usize,
            used_col_count: cols.len(),
            non_empty_row_count: (end_row - header_row + 1) as usize,
            non_empty_cell_count: (end_row - header_row + 1) as usize * cols.len(),
            data_row_count: (end_row - header_row) as usize,
            has_detected_headers: true,
            header_row_number: Some(header_row),
            columns: cols,
            formula_count: 0,
            formulas: Vec::new(),
            formulas_truncated: false,
            preview: WorksheetPreview {
                column_letters: Vec::new(),
                rows: Vec::new(),
                truncated_rows: false,
                truncated_cols: false,
                displayed_row_count: 0,
                displayed_col_count: 0,
                max_preview_rows: 200,
                max_preview_cols: 50,
            },
            warnings: Vec::new(),
        }
    }

    fn make_workbook(sheet_name: &str) -> WorkbookMetadata {
        let ws = make_sheet(
            0,
            sheet_name,
            1,
            7,
            vec![
                make_col(0, 1, "A", "Region", ColumnDataType::Text),
                make_col(1, 2, "B", "Units Sold", ColumnDataType::Number),
                make_col(2, 3, "C", "Revenue", ColumnDataType::Number),
            ],
        );

        WorkbookMetadata {
            file_name: "test.xlsx".to_string(),
            file_path: "test.xlsx".to_string(),
            format: WorkbookFormat::Xlsx,
            file_size_bytes: 512,
            sheet_count: 1,
            total_used_cells: 21,
            total_formulas: 0,
            has_data: true,
            scan_duration_ms: 1,
            worksheets: vec![ws],
            warnings: Vec::new(),
        }
    }

    fn make_cross_sheet_workbook() -> WorkbookMetadata {
        let tx = make_sheet(
            0,
            "SCM_TX_530",
            4,
            20,
            vec![
                make_col(0, 1, "A", "DocNo", ColumnDataType::Text),
                make_col(1, 2, "B", "PartCode", ColumnDataType::Text),
                make_col(2, 3, "C", "Plant", ColumnDataType::Text),
                make_col(3, 4, "D", "Qty", ColumnDataType::Number),
            ],
        );
        let master = make_sheet(
            1,
            "2026 Master Parts",
            1,
            12,
            vec![
                make_col(0, 1, "A", "Category", ColumnDataType::Text),
                make_col(1, 2, "B", "SKU", ColumnDataType::Text),
                make_col(2, 3, "C", "Vendor", ColumnDataType::Text),
                make_col(3, 4, "D", "UnitCost", ColumnDataType::Number),
            ],
        );
        WorkbookMetadata {
            file_name: "scm.xlsx".to_string(),
            file_path: "scm.xlsx".to_string(),
            format: WorkbookFormat::Xlsx,
            file_size_bytes: 2048,
            sheet_count: 2,
            total_used_cells: 100,
            total_formulas: 0,
            has_data: true,
            scan_duration_ms: 2,
            worksheets: vec![tx, master],
            warnings: Vec::new(),
        }
    }

    #[test]
    fn resolves_all_reference_styles_and_quoting() {
        let wb = make_workbook("Q1 Sales");
        let ws = &wb.worksheets[0];

        assert_eq!(format_sheet_prefix("Q1"), "'Q1'!");
        assert_eq!(format_sheet_prefix("2026_Master"), "'2026_Master'!");
        assert_eq!(format_sheet_prefix("SCM_TX_530"), "SCM_TX_530!");

        assert_eq!(
            resolve_column_range_with_style(ws, "Units Sold", false, ReferenceStyle::A1, None)
                .unwrap(),
            "B2:B7"
        );
        assert_eq!(
            resolve_column_range_with_style(
                ws,
                "Units Sold",
                true,
                ReferenceStyle::Absolute,
                None
            )
            .unwrap(),
            "'Q1 Sales'!$B$2:$B$7"
        );
        assert_eq!(
            resolve_column_range_with_style(
                ws,
                "Units Sold",
                false,
                ReferenceStyle::MixedCol,
                None
            )
            .unwrap(),
            "$B2:$B7"
        );
        assert_eq!(
            resolve_column_range_with_style(
                ws,
                "Units Sold",
                false,
                ReferenceStyle::MixedRow,
                None
            )
            .unwrap(),
            "B$2:B$7"
        );
        assert_eq!(
            resolve_column_cell_with_style(
                ws,
                "Units Sold",
                false,
                ReferenceStyle::MixedCol,
                None,
                Some(5)
            )
            .unwrap(),
            "$B5"
        );
        assert_eq!(
            resolve_column_cell_with_style(
                ws,
                "Units Sold",
                false,
                ReferenceStyle::MixedRow,
                None,
                Some(5)
            )
            .unwrap(),
            "B$5"
        );
        assert_eq!(
            resolve_column_range_with_style(
                ws,
                "Units Sold",
                false,
                ReferenceStyle::StructuredTable,
                Some("SalesData")
            )
            .unwrap(),
            "SalesData[[Units Sold]]"
        );
    }

    #[test]
    fn cross_sheet_lookup_uses_detected_header_rows_and_exact_vlookup_offset() {
        let catalog = FormulaCatalog::builtin();
        let wb = make_cross_sheet_workbook();
        let ctx = ValidationContext {
            workbook: Some(&wb),
            active_sheet: Some("SCM_TX_530"),
            tables: Vec::new(),
        };

        let base_primary = FormulaTargetSpec::WorksheetColumn {
            sheet_name: "SCM_TX_530".to_string(),
            column_header: "PartCode".to_string(),
            include_sheet_prefix: false,
            reference_style: ReferenceStyle::A1,
            table_name: None,
            row_number: None, // should auto-resolve to header_row(4) + 1 = 5
        };
        let target_key = FormulaTargetSpec::WorksheetColumn {
            sheet_name: "2026 Master Parts".to_string(),
            column_header: "SKU".to_string(),
            include_sheet_prefix: false,
            reference_style: ReferenceStyle::Absolute,
            table_name: None,
            row_number: None,
        };
        let target_ret = FormulaTargetSpec::WorksheetColumn {
            sheet_name: "2026 Master Parts".to_string(),
            column_header: "UnitCost".to_string(),
            include_sheet_prefix: false,
            reference_style: ReferenceStyle::Absolute,
            table_name: None,
            row_number: None,
        };

        let xlookup = generate_formula(
            &FormulaGenerationRequest {
                template: FormulaTemplateKind::XLookupExact,
                target_version: ExcelVersion::Excel2021,
                primary_target: base_primary.clone(),
                secondary_target: Some(target_ret.clone()),
                target_key_target: Some(target_key.clone()),
                lookup_or_criteria: None,
                fallback_or_delimiter: Some("Missing".to_string()),
                extra_criteria: Vec::new(),
            },
            &ctx,
            &catalog,
        )
        .unwrap();
        assert_eq!(
            xlookup.formula,
            "=XLOOKUP(B5, '2026 Master Parts'!$B$2:$B$12, '2026 Master Parts'!$D$2:$D$12, \"Missing\", 0)"
        );

        let idx_match = generate_formula(
            &FormulaGenerationRequest {
                template: FormulaTemplateKind::IndexMatchExact,
                target_version: ExcelVersion::Excel2019,
                primary_target: base_primary.clone(),
                secondary_target: Some(target_ret.clone()),
                target_key_target: Some(target_key.clone()),
                lookup_or_criteria: None,
                fallback_or_delimiter: None,
                extra_criteria: Vec::new(),
            },
            &ctx,
            &catalog,
        )
        .unwrap();
        assert_eq!(
            idx_match.formula,
            "=INDEX('2026 Master Parts'!$D$2:$D$12, MATCH(B5, '2026 Master Parts'!$B$2:$B$12, 0))"
        );

        let vlookup = generate_formula(
            &FormulaGenerationRequest {
                template: FormulaTemplateKind::VLookupExact,
                target_version: ExcelVersion::Excel2019,
                primary_target: base_primary,
                secondary_target: Some(target_ret),
                target_key_target: Some(target_key),
                lookup_or_criteria: None,
                fallback_or_delimiter: None,
                extra_criteria: Vec::new(),
            },
            &ctx,
            &catalog,
        )
        .unwrap();
        assert_eq!(
            vlookup.formula,
            "=VLOOKUP(B5, '2026 Master Parts'!$B$2:$D$12, 3, FALSE)"
        );
    }

    #[test]
    fn vlookup_leftward_column_suggests_version_appropriate_alternative() {
        let catalog = FormulaCatalog::builtin();
        let wb = make_cross_sheet_workbook();
        let ctx = ValidationContext {
            workbook: Some(&wb),
            active_sheet: Some("SCM_TX_530"),
            tables: Vec::new(),
        };

        let make_req = |version: ExcelVersion| FormulaGenerationRequest {
            template: FormulaTemplateKind::VLookupExact,
            target_version: version,
            primary_target: FormulaTargetSpec::WorksheetColumn {
                sheet_name: "SCM_TX_530".to_string(),
                column_header: "PartCode".to_string(),
                include_sheet_prefix: false,
                reference_style: ReferenceStyle::A1,
                table_name: None,
                row_number: None,
            },
            target_key_target: Some(FormulaTargetSpec::WorksheetColumn {
                sheet_name: "2026 Master Parts".to_string(),
                column_header: "SKU".to_string(), // col B
                include_sheet_prefix: false,
                reference_style: ReferenceStyle::Absolute,
                table_name: None,
                row_number: None,
            }),
            secondary_target: Some(FormulaTargetSpec::WorksheetColumn {
                sheet_name: "2026 Master Parts".to_string(),
                column_header: "Category".to_string(), // col A (left of B)
                include_sheet_prefix: false,
                reference_style: ReferenceStyle::Absolute,
                table_name: None,
                row_number: None,
            }),
            lookup_or_criteria: None,
            fallback_or_delimiter: None,
            extra_criteria: Vec::new(),
        };

        let err_2019 = generate_formula(&make_req(ExcelVersion::Excel2019), &ctx, &catalog)
            .unwrap_err()
            .to_string();
        assert!(err_2019.contains("INDEX/MATCH"));
        assert!(err_2019.contains("Excel 2021"));

        let err_2021 = generate_formula(&make_req(ExcelVersion::Excel2021), &ctx, &catalog)
            .unwrap_err()
            .to_string();
        assert!(err_2021.contains("XLOOKUP"));
    }

    #[test]
    fn generates_sumifs_countifs_and_multi_criteria_lookups() {
        let catalog = FormulaCatalog::builtin();
        let wb = make_cross_sheet_workbook();
        let ctx = ValidationContext {
            workbook: Some(&wb),
            active_sheet: Some("SCM_TX_530"),
            tables: Vec::new(),
        };

        let sumifs = generate_formula(
            &FormulaGenerationRequest {
                template: FormulaTemplateKind::SumIfsMulti,
                target_version: ExcelVersion::Excel2019,
                primary_target: FormulaTargetSpec::WorksheetColumn {
                    sheet_name: "SCM_TX_530".to_string(),
                    column_header: "PartCode".to_string(),
                    include_sheet_prefix: false,
                    reference_style: ReferenceStyle::A1,
                    table_name: None,
                    row_number: None,
                },
                secondary_target: Some(FormulaTargetSpec::WorksheetColumn {
                    sheet_name: "SCM_TX_530".to_string(),
                    column_header: "Qty".to_string(),
                    include_sheet_prefix: false,
                    reference_style: ReferenceStyle::A1,
                    table_name: None,
                    row_number: None,
                }),
                target_key_target: None,
                lookup_or_criteria: Some("P-100".to_string()),
                fallback_or_delimiter: None,
                extra_criteria: vec![CriteriaPairSpec {
                    target: FormulaTargetSpec::WorksheetColumn {
                        sheet_name: "SCM_TX_530".to_string(),
                        column_header: "Plant".to_string(),
                        include_sheet_prefix: false,
                        reference_style: ReferenceStyle::A1,
                        table_name: None,
                        row_number: None,
                    },
                    criteria: "JKT".to_string(),
                }],
            },
            &ctx,
            &catalog,
        )
        .unwrap();
        assert_eq!(
            sumifs.formula,
            "=SUMIFS(D5:D20, B5:B20, \"P-100\", C5:C20, \"JKT\")"
        );

        let countifs = generate_formula(
            &FormulaGenerationRequest {
                template: FormulaTemplateKind::CountIfsMulti,
                target_version: ExcelVersion::Excel2019,
                primary_target: FormulaTargetSpec::WorksheetColumn {
                    sheet_name: "SCM_TX_530".to_string(),
                    column_header: "PartCode".to_string(),
                    include_sheet_prefix: false,
                    reference_style: ReferenceStyle::A1,
                    table_name: None,
                    row_number: None,
                },
                secondary_target: None,
                target_key_target: None,
                lookup_or_criteria: Some("P-100".to_string()),
                fallback_or_delimiter: None,
                extra_criteria: vec![CriteriaPairSpec {
                    target: FormulaTargetSpec::WorksheetColumn {
                        sheet_name: "SCM_TX_530".to_string(),
                        column_header: "Plant".to_string(),
                        include_sheet_prefix: false,
                        reference_style: ReferenceStyle::A1,
                        table_name: None,
                        row_number: None,
                    },
                    criteria: "JKT".to_string(),
                }],
            },
            &ctx,
            &catalog,
        )
        .unwrap();
        assert_eq!(
            countifs.formula,
            "=COUNTIFS(B5:B20, \"P-100\", C5:C20, \"JKT\")"
        );

        let multi_idx = generate_formula(
            &FormulaGenerationRequest {
                template: FormulaTemplateKind::IndexMatchExact,
                target_version: ExcelVersion::Excel2019,
                primary_target: FormulaTargetSpec::WorksheetColumn {
                    sheet_name: "SCM_TX_530".to_string(),
                    column_header: "PartCode".to_string(),
                    include_sheet_prefix: false,
                    reference_style: ReferenceStyle::A1,
                    table_name: None,
                    row_number: None,
                },
                target_key_target: Some(FormulaTargetSpec::WorksheetColumn {
                    sheet_name: "2026 Master Parts".to_string(),
                    column_header: "SKU".to_string(),
                    include_sheet_prefix: false,
                    reference_style: ReferenceStyle::Absolute,
                    table_name: None,
                    row_number: None,
                }),
                secondary_target: Some(FormulaTargetSpec::WorksheetColumn {
                    sheet_name: "2026 Master Parts".to_string(),
                    column_header: "UnitCost".to_string(),
                    include_sheet_prefix: false,
                    reference_style: ReferenceStyle::Absolute,
                    table_name: None,
                    row_number: None,
                }),
                lookup_or_criteria: None,
                fallback_or_delimiter: None,
                extra_criteria: vec![CriteriaPairSpec {
                    target: FormulaTargetSpec::WorksheetColumn {
                        sheet_name: "2026 Master Parts".to_string(),
                        column_header: "Vendor".to_string(),
                        include_sheet_prefix: false,
                        reference_style: ReferenceStyle::Absolute,
                        table_name: None,
                        row_number: None,
                    },
                    criteria: "C5".to_string(),
                }],
            },
            &ctx,
            &catalog,
        )
        .unwrap();
        assert_eq!(
            multi_idx.formula,
            "=INDEX('2026 Master Parts'!$D$2:$D$12, MATCH(1, ('2026 Master Parts'!$B$2:$B$12=B5)*('2026 Master Parts'!$C$2:$C$12=C5), 0))"
        );
        assert!(multi_idx.notes.iter().any(|n| n.contains("Ctrl+Shift+Enter")));
    }

    #[test]
    fn xlookup_does_not_silently_substitute_on_excel_2019() {
        let catalog = FormulaCatalog::builtin();
        let ctx = ValidationContext {
            workbook: None,
            active_sheet: None,
            tables: vec![StructuredTableSchema {
                name: "Sales".to_string(),
                sheet_name: None,
                columns: vec!["Region".to_string(), "Revenue".to_string()],
            }],
        };

        let req_2019 = FormulaGenerationRequest {
            template: FormulaTemplateKind::XLookupExact,
            target_version: ExcelVersion::Excel2019,
            primary_target: FormulaTargetSpec::StructuredTableColumn {
                table_name: "Sales".to_string(),
                column_name: "Region".to_string(),
            },
            secondary_target: Some(FormulaTargetSpec::StructuredTableColumn {
                table_name: "Sales".to_string(),
                column_name: "Revenue".to_string(),
            }),
            target_key_target: None,
            lookup_or_criteria: Some("A2".to_string()),
            fallback_or_delimiter: Some("Not Found".to_string()),
            extra_criteria: Vec::new(),
        };

        let gen_2019 = generate_formula(&req_2019, &ctx, &catalog).unwrap();
        assert!(gen_2019.formula.starts_with("=XLOOKUP("));
        assert_eq!(
            gen_2019.compatibility.overall_support,
            SupportLevel::Unsupported
        );
        assert!(gen_2019.validation.is_valid);
        assert!(gen_2019
            .notes
            .iter()
            .any(|n| n.contains("without silent substitution")));
    }
}
