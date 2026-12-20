use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};

use crate::workbook::formula::catalog::FormulaCatalog;

/// Target Excel release used for formula compatibility diagnostics.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ExcelVersion {
    Excel2010,
    Excel2013,
    Excel2016,
    Excel2019,
    Excel2021,
    Microsoft365,
}

impl ExcelVersion {
    pub fn display_name(&self) -> &'static str {
        match self {
            ExcelVersion::Excel2010 => "Excel 2010",
            ExcelVersion::Excel2013 => "Excel 2013",
            ExcelVersion::Excel2016 => "Excel 2016",
            ExcelVersion::Excel2019 => "Excel 2019",
            ExcelVersion::Excel2021 => "Excel 2021",
            ExcelVersion::Microsoft365 => "Microsoft 365",
        }
    }

    pub fn is_at_least(&self, required: ExcelVersion) -> bool {
        *self >= required
    }
}

/// Explicit compatibility status reported for a formula or function.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SupportLevel {
    Supported,
    Conditional,
    Unsupported,
    Unknown,
}

/// Non-substituting alternative suggestion showing explicit semantic differences.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AlternativeSuggestion {
    pub function_name: String,
    pub template: String,
    pub min_version: ExcelVersion,
    pub semantic_differences: String,
}

/// Compatibility diagnostic for a single extracted function.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CompatibilityDiagnostic {
    pub function_name: String,
    pub target_version: ExcelVersion,
    pub min_supported_version: Option<ExcelVersion>,
    pub support_level: SupportLevel,
    pub message: String,
    pub requires_dynamic_arrays: bool,
    pub alternatives: Vec<AlternativeSuggestion>,
}

/// Aggregate compatibility report across all functions in a formula expression.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CompatibilityReport {
    pub target_version: ExcelVersion,
    pub overall_support: SupportLevel,
    pub diagnostics: Vec<CompatibilityDiagnostic>,
    pub unknown_functions: Vec<String>,
}

/// Strip an optional OOXML `_xlfn.` prefix (case-insensitive) and uppercase the name.
pub fn normalize_function_name(raw: &str) -> String {
    let trimmed = raw.trim().to_ascii_uppercase();
    trimmed
        .strip_prefix("_XLFN.")
        .unwrap_or(&trimmed)
        .to_string()
}

/// Extract deduplicated Excel function names from a formula string in first-seen order.
///
/// Ignores double-quoted string literals (`"..."` with `""` escapes) and single-quoted
/// worksheet names (`'...'` with `''` escapes).
pub fn extract_function_names(formula: &str) -> Vec<String> {
    let chars: Vec<char> = formula.chars().collect();
    let mut i = 0usize;
    let mut seen = BTreeSet::new();
    let mut result = Vec::new();

    while i < chars.len() {
        let ch = chars[i];

        // Skip double-quoted string literals ("..." with "" escaping).
        if ch == '"' {
            i += 1;
            while i < chars.len() {
                if chars[i] == '"' {
                    if i + 1 < chars.len() && chars[i + 1] == '"' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            continue;
        }

        // Skip single-quoted sheet names ('...' with '' escaping).
        if ch == '\'' {
            i += 1;
            while i < chars.len() {
                if chars[i] == '\'' {
                    if i + 1 < chars.len() && chars[i + 1] == '\'' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            continue;
        }

        if ch.is_ascii_alphabetic() || ch == '_' {
            let start = i;
            i += 1;
            while i < chars.len()
                && (chars[i].is_ascii_alphanumeric() || chars[i] == '_' || chars[i] == '.')
            {
                i += 1;
            }
            let end = i;

            // Skip optional horizontal whitespace before `(`.
            let mut look = end;
            while look < chars.len() && chars[look].is_ascii_whitespace() {
                look += 1;
            }

            if look < chars.len() && chars[look] == '(' {
                let raw_ident: String = chars[start..end].iter().collect();
                let normalized = normalize_function_name(&raw_ident);
                if !normalized.is_empty() && seen.insert(normalized.clone()) {
                    result.push(normalized);
                }
            }
            continue;
        }

        i += 1;
    }

    result
}

/// Evaluate compatibility of a single function against a target Excel release.
pub fn check_function_compatibility(
    function_name: &str,
    target: ExcelVersion,
    catalog: &FormulaCatalog,
) -> CompatibilityDiagnostic {
    let normalized = normalize_function_name(function_name);

    let Some(entry) = catalog.get(&normalized) else {
        return CompatibilityDiagnostic {
            function_name: normalized.clone(),
            target_version: target,
            min_supported_version: None,
            support_level: SupportLevel::Unknown,
            message: format!(
                "Function '{}' is not present in the offline catalog; compatibility with {} cannot be confirmed.",
                normalized,
                target.display_name()
            ),
            requires_dynamic_arrays: false,
            alternatives: Vec::new(),
        };
    };

    if !target.is_at_least(entry.min_version) {
        let alternatives = entry
            .alternatives
            .iter()
            .filter(|alt| target.is_at_least(alt.min_version))
            .cloned()
            .collect();

        return CompatibilityDiagnostic {
            function_name: entry.name.clone(),
            target_version: target,
            min_supported_version: Some(entry.min_version),
            support_level: SupportLevel::Unsupported,
            message: format!(
                "{} requires {} or newer and is not supported in {}. No silent substitution was performed.",
                entry.name,
                entry.min_version.display_name(),
                target.display_name()
            ),
            requires_dynamic_arrays: entry.requires_dynamic_arrays,
            alternatives,
        };
    }

    if entry.requires_dynamic_arrays && target < ExcelVersion::Excel2021 {
        let detail = entry
            .caveat
            .clone()
            .unwrap_or_else(|| "Dynamic array spilling requires Excel 2021 or Microsoft 365.".to_string());
        return CompatibilityDiagnostic {
            function_name: entry.name.clone(),
            target_version: target,
            min_supported_version: Some(entry.min_version),
            support_level: SupportLevel::Conditional,
            message: format!(
                "{} is conditionally supported in {}: {}",
                entry.name,
                target.display_name(),
                detail
            ),
            requires_dynamic_arrays: true,
            alternatives: entry
                .alternatives
                .iter()
                .filter(|alt| target.is_at_least(alt.min_version))
                .cloned()
                .collect(),
        };
    }

    if let Some(caveat) = &entry.caveat {
        return CompatibilityDiagnostic {
            function_name: entry.name.clone(),
            target_version: target,
            min_supported_version: Some(entry.min_version),
            support_level: SupportLevel::Conditional,
            message: format!(
                "{} is available in {} with caveats: {}",
                entry.name,
                target.display_name(),
                caveat
            ),
            requires_dynamic_arrays: entry.requires_dynamic_arrays,
            alternatives: entry
                .alternatives
                .iter()
                .filter(|alt| target.is_at_least(alt.min_version))
                .cloned()
                .collect(),
        };
    }

    CompatibilityDiagnostic {
        function_name: entry.name.clone(),
        target_version: target,
        min_supported_version: Some(entry.min_version),
        support_level: SupportLevel::Supported,
        message: format!(
            "{} is supported in {}.",
            entry.name,
            target.display_name()
        ),
        requires_dynamic_arrays: entry.requires_dynamic_arrays,
        alternatives: Vec::new(),
    }
}

fn severity_rank(level: SupportLevel) -> u8 {
    match level {
        SupportLevel::Supported => 0,
        SupportLevel::Conditional => 1,
        SupportLevel::Unknown => 2,
        SupportLevel::Unsupported => 3,
    }
}

/// Analyze all functions used inside a formula string against a target Excel release.
pub fn analyze_formula_compatibility(
    formula: &str,
    target: ExcelVersion,
    catalog: &FormulaCatalog,
) -> CompatibilityReport {
    let function_names = extract_function_names(formula);
    let mut diagnostics = Vec::with_capacity(function_names.len());
    let mut unknown_functions = Vec::new();
    let mut overall_support = SupportLevel::Supported;

    for name in function_names {
        let diag = check_function_compatibility(&name, target, catalog);
        if diag.support_level == SupportLevel::Unknown {
            unknown_functions.push(diag.function_name.clone());
        }
        if severity_rank(diag.support_level) > severity_rank(overall_support) {
            overall_support = diag.support_level;
        }
        diagnostics.push(diag);
    }

    CompatibilityReport {
        target_version: target,
        overall_support,
        diagnostics,
        unknown_functions,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn xlookup_compatibility_reports_non_substituting_alternatives() {
        let catalog = FormulaCatalog::builtin();

        let diag_2021 = check_function_compatibility("XLOOKUP", ExcelVersion::Excel2021, &catalog);
        assert_eq!(diag_2021.support_level, SupportLevel::Supported);

        let diag_365 =
            check_function_compatibility("XLOOKUP", ExcelVersion::Microsoft365, &catalog);
        assert_eq!(diag_365.support_level, SupportLevel::Supported);

        let diag_2019 = check_function_compatibility("XLOOKUP", ExcelVersion::Excel2019, &catalog);
        assert_eq!(diag_2019.support_level, SupportLevel::Unsupported);
        assert_eq!(diag_2019.min_supported_version, Some(ExcelVersion::Excel2021));
        assert!(diag_2019
            .alternatives
            .iter()
            .any(|a| a.function_name == "INDEX/MATCH" && !a.semantic_differences.is_empty()));
        assert!(diag_2019
            .alternatives
            .iter()
            .any(|a| a.function_name == "VLOOKUP" && !a.semantic_differences.is_empty()));
    }

    #[test]
    fn textjoin_version_boundary() {
        let catalog = FormulaCatalog::builtin();

        let diag_2016 = check_function_compatibility("TEXTJOIN", ExcelVersion::Excel2016, &catalog);
        assert_eq!(diag_2016.support_level, SupportLevel::Unsupported);

        let diag_2019 = check_function_compatibility("TEXTJOIN", ExcelVersion::Excel2019, &catalog);
        assert_eq!(diag_2019.support_level, SupportLevel::Supported);
    }

    #[test]
    fn extracts_functions_ignoring_literals_and_stripping_xlfn() {
        let formula = r#"=IF('SUM(A1)'!B2="XLOOKUP(fake)", _xlfn.TEXTJOIN(", ", TRUE, C2:C5), SUM(D2:D5))"#;
        let names = extract_function_names(formula);
        assert_eq!(names, vec!["IF", "TEXTJOIN", "SUM"]);
    }

    #[test]
    fn unknown_function_is_reported_explicitly() {
        let catalog = FormulaCatalog::builtin();
        let report =
            analyze_formula_compatibility("=MY_CUSTOM_UDF(A1, SUM(B1:B3))", ExcelVersion::Microsoft365, &catalog);
        assert_eq!(report.overall_support, SupportLevel::Unknown);
        assert_eq!(report.unknown_functions, vec!["MY_CUSTOM_UDF"]);
    }
}
