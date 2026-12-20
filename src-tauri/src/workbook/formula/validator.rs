use serde::{Deserialize, Serialize};

use crate::workbook::model::WorkbookMetadata;

const MAX_EXCEL_COL_INDEX: u32 = 16_384; // XFD
const MAX_EXCEL_ROW_INDEX: u32 = 1_048_576;

const KNOWN_ITEM_SPECIFIERS: &[&str] = &["#all", "#data", "#headers", "#totals", "#this row"];

/// Severity of a formula validation diagnostic.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ValidationSeverity {
    Error,
    Warning,
}

/// Structured diagnostic returned by reference and formula validation.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ValidationIssue {
    pub code: String,
    pub severity: ValidationSeverity,
    pub message: String,
    pub reference: Option<String>,
}

impl ValidationIssue {
    fn error(code: &str, message: impl Into<String>, reference: Option<String>) -> Self {
        Self {
            code: code.to_string(),
            severity: ValidationSeverity::Error,
            message: message.into(),
            reference,
        }
    }

    fn warning(code: &str, message: impl Into<String>, reference: Option<String>) -> Self {
        Self {
            code: code.to_string(),
            severity: ValidationSeverity::Warning,
            message: message.into(),
            reference,
        }
    }
}

/// Optional schema for validating Excel structured table references (`Table[Column]`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct StructuredTableSchema {
    pub name: String,
    pub sheet_name: Option<String>,
    pub columns: Vec<String>,
}

/// Context supplied to `validate_formula` for workbook- and table-aware checks.
#[derive(Debug, Clone, Default)]
pub struct ValidationContext<'a> {
    pub workbook: Option<&'a WorkbookMetadata>,
    pub active_sheet: Option<&'a str>,
    pub tables: Vec<StructuredTableSchema>,
}

/// Parsed reference extracted from a formula expression.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", tag = "kind")]
pub enum ReferenceKind {
    Cell {
        sheet: Option<String>,
        col: String,
        row: u32,
        abs_col: bool,
        abs_row: bool,
    },
    Range {
        sheet: Option<String>,
        start_col: String,
        start_row: u32,
        end_col: String,
        end_row: u32,
    },
    StructuredTable {
        table: String,
        item_specifiers: Vec<String>,
        column: Option<String>,
        end_column: Option<String>,
    },
}

/// Result of validating a formula expression.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ValidationResult {
    pub is_valid: bool,
    pub issues: Vec<ValidationIssue>,
    pub references: Vec<ReferenceKind>,
}

/// Convert Excel column letters (e.g. `"A"`, `"Z"`, `"AA"`, `"XFD"`) to a 1-based column index.
/// Returns `None` if empty, non-ASCII alphabetic, or beyond column `XFD` (16,384).
pub fn col_letters_to_index(letters: &str) -> Option<u32> {
    if letters.is_empty() {
        return None;
    }
    let mut index: u32 = 0;
    for ch in letters.chars() {
        if !ch.is_ascii_alphabetic() {
            return None;
        }
        let digit = (ch.to_ascii_uppercase() as u8 - b'A' + 1) as u32;
        index = index.checked_mul(26)?.checked_add(digit)?;
        if index > MAX_EXCEL_COL_INDEX {
            return None;
        }
    }
    Some(index)
}

/// Split an optional `Sheet!` or `'Sheet Name'!` prefix from a reference token.
fn split_sheet_prefix(token: &str) -> Result<(Option<String>, &str), ValidationIssue> {
    let trimmed = token.trim();
    if let Some(rest) = trimmed.strip_prefix('\'') {
        let mut chars = rest.char_indices();
        let mut sheet = String::new();
        while let Some((idx, ch)) = chars.next() {
            if ch == '\'' {
                if let Some((_, next_ch)) = chars.clone().next() {
                    if next_ch == '\'' {
                        sheet.push('\'');
                        let _ = chars.next();
                        continue;
                    }
                }
                let after_quote = &rest[idx + ch.len_utf8()..];
                if let Some(ref_part) = after_quote.strip_prefix('!') {
                    if sheet.is_empty() {
                        return Err(ValidationIssue::error(
                            "EMPTY_SHEET_NAME",
                            "Quoted sheet name cannot be empty.",
                            Some(trimmed.to_string()),
                        ));
                    }
                    return Ok((Some(sheet), ref_part));
                }
                return Err(ValidationIssue::error(
                    "MISSING_SHEET_SEPARATOR",
                    "Expected '!' after quoted sheet name.",
                    Some(trimmed.to_string()),
                ));
            }
            sheet.push(ch);
        }
        return Err(ValidationIssue::error(
            "UNTERMINATED_SHEET_QUOTE",
            "Unterminated single quote in sheet name.",
            Some(trimmed.to_string()),
        ));
    }

    if let Some(bang_idx) = trimmed.find('!') {
        let sheet = &trimmed[..bang_idx];
        let ref_part = &trimmed[bang_idx + 1..];
        if sheet.is_empty() {
            return Err(ValidationIssue::error(
                "EMPTY_SHEET_NAME",
                "Sheet name before '!' cannot be empty.",
                Some(trimmed.to_string()),
            ));
        }
        return Ok((Some(sheet.to_string()), ref_part));
    }

    Ok((None, trimmed))
}

fn parse_a1_coords(part: &str, full_token: &str) -> Result<(String, u32, bool, bool), ValidationIssue> {
    let mut s = part.trim();
    let abs_col = if let Some(rest) = s.strip_prefix('$') {
        s = rest;
        true
    } else {
        false
    };

    let col_end = s
        .find(|c: char| !c.is_ascii_alphabetic())
        .unwrap_or(s.len());
    let col = &s[..col_end];
    if col.is_empty() {
        return Err(ValidationIssue::error(
            "INVALID_CELL_REF",
            format!("Missing column letters in cell reference '{}'.", part),
            Some(full_token.to_string()),
        ));
    }
    let col_upper = col.to_ascii_uppercase();
    if col_letters_to_index(&col_upper).is_none() {
        return Err(ValidationIssue::error(
            "COLUMN_OUT_OF_BOUNDS",
            format!(
                "Column '{}' exceeds Excel's maximum column (XFD / 16,384).",
                col_upper
            ),
            Some(full_token.to_string()),
        ));
    }

    let mut rest = &s[col_end..];
    let abs_row = if let Some(after_dollar) = rest.strip_prefix('$') {
        rest = after_dollar;
        true
    } else {
        false
    };

    if rest.is_empty() || !rest.chars().all(|c| c.is_ascii_digit()) {
        return Err(ValidationIssue::error(
            "INVALID_CELL_REF",
            format!("Invalid or missing row number in cell reference '{}'.", part),
            Some(full_token.to_string()),
        ));
    }

    let row: u32 = rest.parse().map_err(|_| {
        ValidationIssue::error(
            "ROW_OUT_OF_BOUNDS",
            format!(
                "Row number '{}' exceeds Excel's maximum row ({}).",
                rest, MAX_EXCEL_ROW_INDEX
            ),
            Some(full_token.to_string()),
        )
    })?;

    if row == 0 || row > MAX_EXCEL_ROW_INDEX {
        return Err(ValidationIssue::error(
            "ROW_OUT_OF_BOUNDS",
            format!(
                "Row {} is out of bounds; Excel rows must be between 1 and {}.",
                row, MAX_EXCEL_ROW_INDEX
            ),
            Some(full_token.to_string()),
        ));
    }

    Ok((col_upper, row, abs_col, abs_row))
}

/// Validate a single A1 cell reference such as `G8`, `$B$12`, `Sales_Q1!G8`, or `'My Sheet'!$A$2`.
pub fn validate_a1_cell_ref(token: &str) -> Result<ReferenceKind, ValidationIssue> {
    let trimmed = token.trim();
    let (sheet, ref_part) = split_sheet_prefix(trimmed)?;
    if ref_part.contains(':') {
        return Err(ValidationIssue::error(
            "EXPECTED_CELL_REF",
            "Expected a single cell reference, found a range containing ':'.",
            Some(trimmed.to_string()),
        ));
    }
    let (col, row, abs_col, abs_row) = parse_a1_coords(ref_part, trimmed)?;
    Ok(ReferenceKind::Cell {
        sheet,
        col,
        row,
        abs_col,
        abs_row,
    })
}

/// Validate an A1 range reference such as `A1:H8`, `Sales_Q1!E2:E7`, or `'My Sheet'!$A$2:$H$8`.
pub fn validate_a1_range_ref(token: &str) -> Result<ReferenceKind, ValidationIssue> {
    let trimmed = token.trim();
    let (sheet, ref_part) = split_sheet_prefix(trimmed)?;
    let Some((start_raw, end_raw)) = ref_part.split_once(':') else {
        return Err(ValidationIssue::error(
            "EXPECTED_RANGE_REF",
            "Expected an A1 range reference containing ':'.",
            Some(trimmed.to_string()),
        ));
    };
    if end_raw.contains(':') {
        return Err(ValidationIssue::error(
            "INVALID_RANGE_REF",
            "Range reference contains multiple ':' separators.",
            Some(trimmed.to_string()),
        ));
    }
    let (start_col, start_row, _, _) = parse_a1_coords(start_raw, trimmed)?;
    let (end_col, end_row, _, _) = parse_a1_coords(end_raw, trimmed)?;

    let start_col_idx = col_letters_to_index(&start_col).unwrap_or(0);
    let end_col_idx = col_letters_to_index(&end_col).unwrap_or(0);

    if start_row > end_row || start_col_idx > end_col_idx {
        return Err(ValidationIssue::error(
            "REVERSED_RANGE",
            format!(
                "Range '{}:{}' has start coordinates after end coordinates.",
                format!("{}{}", start_col, start_row),
                format!("{}{}", end_col, end_row)
            ),
            Some(trimmed.to_string()),
        ));
    }

    Ok(ReferenceKind::Range {
        sheet,
        start_col,
        start_row,
        end_col,
        end_row,
    })
}

fn split_top_level_commas(input: &str) -> Result<Vec<&str>, ValidationIssue> {
    let mut parts = Vec::new();
    let mut depth = 0usize;
    let mut start = 0usize;
    for (idx, ch) in input.char_indices() {
        match ch {
            '[' => depth += 1,
            ']' => {
                if depth == 0 {
                    return Err(ValidationIssue::error(
                        "UNBALANCED_BRACKETS",
                        "Unexpected closing ']' in structured reference.",
                        Some(input.to_string()),
                    ));
                }
                depth -= 1;
            }
            ',' if depth == 0 => {
                parts.push(input[start..idx].trim());
                start = idx + 1;
            }
            _ => {}
        }
    }
    if depth != 0 {
        return Err(ValidationIssue::error(
            "UNBALANCED_BRACKETS",
            "Unclosed '[' in structured reference.",
            Some(input.to_string()),
        ));
    }
    parts.push(input[start..].trim());
    Ok(parts)
}

fn strip_outer_brackets(token: &str) -> &str {
    let t = token.trim();
    if let Some(inner) = t.strip_prefix('[').and_then(|s| s.strip_suffix(']')) {
        inner
    } else {
        t
    }
}

fn split_top_level_colon(input: &str) -> Option<(&str, &str)> {
    let mut depth = 0usize;
    for (idx, ch) in input.char_indices() {
        match ch {
            '[' => depth += 1,
            ']' => depth = depth.saturating_sub(1),
            ':' if depth == 0 => {
                return Some((input[..idx].trim(), input[idx + 1..].trim()));
            }
            _ => {}
        }
    }
    None
}

/// Validate an Excel structured table reference such as `Table[Col]`, `Table[@[Col Name]]`,
/// `Table[[#Data],[Col]]`, `Table[[#Headers],[ColA]:[ColB]]`, or `Table[#All]`.
///
/// When `tables` is non-empty, verifies table and column names case-insensitively.
pub fn validate_structured_ref(
    token: &str,
    tables: &[StructuredTableSchema],
) -> Result<ReferenceKind, ValidationIssue> {
    let trimmed = token.trim();
    let Some(open_idx) = trimmed.find('[') else {
        return Err(ValidationIssue::error(
            "INVALID_STRUCTURED_REF",
            "Structured table reference must contain '[' and ']'.",
            Some(trimmed.to_string()),
        ));
    };
    if !trimmed.ends_with(']') {
        return Err(ValidationIssue::error(
            "UNBALANCED_BRACKETS",
            "Structured table reference must end with ']'.",
            Some(trimmed.to_string()),
        ));
    }

    let table_name = trimmed[..open_idx].trim();
    if table_name.is_empty()
        || !table_name
            .chars()
            .next()
            .is_some_and(|c| c.is_ascii_alphabetic() || c == '_' || c == '\\')
        || !table_name
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || c == '_' || c == '.' || c == '\\')
    {
        return Err(ValidationIssue::error(
            "INVALID_TABLE_NAME",
            format!("Invalid structured table name '{}'.", table_name),
            Some(trimmed.to_string()),
        ));
    }

    let inner = &trimmed[open_idx + 1..trimmed.len() - 1];
    if inner.trim().is_empty() {
        return Err(ValidationIssue::error(
            "EMPTY_STRUCTURED_REF",
            "Structured table reference body cannot be empty.",
            Some(trimmed.to_string()),
        ));
    }

    let parts = split_top_level_commas(inner)?;
    let mut item_specifiers = Vec::new();
    let mut column: Option<String> = None;
    let mut end_column: Option<String> = None;

    for raw_part in parts {
        let mut part = raw_part.trim();
        if part.is_empty() {
            return Err(ValidationIssue::error(
                "EMPTY_STRUCTURED_REF",
                "Structured table reference contains an empty segment.",
                Some(trimmed.to_string()),
            ));
        }

        // Handle @ shorthand (e.g. Table[@Col] or Table[@[Col Name]]).
        if let Some(after_at) = part.strip_prefix('@') {
            item_specifiers.push("#This Row".to_string());
            part = after_at.trim();
            if part.is_empty() {
                continue;
            }
        }

        if let Some((start_c, end_c)) = split_top_level_colon(part) {
            let col_a = strip_outer_brackets(start_c).trim();
            let col_b = strip_outer_brackets(end_c).trim();
            if col_a.is_empty() || col_b.is_empty() {
                return Err(ValidationIssue::error(
                    "INVALID_STRUCTURED_COLUMN",
                    "Column range in structured reference has an empty endpoint.",
                    Some(trimmed.to_string()),
                ));
            }
            column = Some(col_a.to_string());
            end_column = Some(col_b.to_string());
            continue;
        }

        let unbracketed = strip_outer_brackets(part).trim();
        if unbracketed.starts_with('#') {
            let lower = unbracketed.to_ascii_lowercase();
            if !KNOWN_ITEM_SPECIFIERS.contains(&lower.as_str()) {
                return Err(ValidationIssue::error(
                    "UNKNOWN_ITEM_SPECIFIER",
                    format!("Unknown structured reference item specifier '{}'.", unbracketed),
                    Some(trimmed.to_string()),
                ));
            }
            item_specifiers.push(unbracketed.to_string());
        } else if !unbracketed.is_empty() {
            if column.is_none() {
                column = Some(unbracketed.to_string());
            } else {
                return Err(ValidationIssue::error(
                    "INVALID_STRUCTURED_REF",
                    "Structured reference specifies more than one column selector.",
                    Some(trimmed.to_string()),
                ));
            }
        }
    }

    if !tables.is_empty() {
        let Some(schema) = tables
            .iter()
            .find(|t| t.name.eq_ignore_ascii_case(table_name))
        else {
            return Err(ValidationIssue::error(
                "UNKNOWN_TABLE",
                format!("Structured table '{}' was not found in context.", table_name),
                Some(trimmed.to_string()),
            ));
        };

        for col_opt in [&column, &end_column] {
            if let Some(col_name) = col_opt {
                if !schema
                    .columns
                    .iter()
                    .any(|c| c.eq_ignore_ascii_case(col_name))
                {
                    return Err(ValidationIssue::error(
                        "UNKNOWN_TABLE_COLUMN",
                        format!(
                            "Column '{}' does not exist in table '{}'.",
                            col_name, schema.name
                        ),
                        Some(trimmed.to_string()),
                    ));
                }
            }
        }
    }

    Ok(ReferenceKind::StructuredTable {
        table: table_name.to_string(),
        item_specifiers,
        column,
        end_column,
    })
}

fn check_delimiters_and_quotes(formula: &str, issues: &mut Vec<ValidationIssue>) {
    let chars: Vec<char> = formula.chars().collect();
    let mut i = 0usize;
    let mut paren_depth: i32 = 0;
    let mut bracket_depth: i32 = 0;

    while i < chars.len() {
        let ch = chars[i];
        if ch == '"' {
            i += 1;
            let mut closed = false;
            while i < chars.len() {
                if chars[i] == '"' {
                    if i + 1 < chars.len() && chars[i + 1] == '"' {
                        i += 2;
                        continue;
                    }
                    closed = true;
                    i += 1;
                    break;
                }
                i += 1;
            }
            if !closed {
                issues.push(ValidationIssue::error(
                    "UNTERMINATED_STRING",
                    "Unterminated double-quoted string literal.",
                    None,
                ));
            }
            continue;
        }

        if ch == '\'' {
            i += 1;
            let mut closed = false;
            while i < chars.len() {
                if chars[i] == '\'' {
                    if i + 1 < chars.len() && chars[i + 1] == '\'' {
                        i += 2;
                        continue;
                    }
                    closed = true;
                    i += 1;
                    break;
                }
                i += 1;
            }
            if !closed {
                issues.push(ValidationIssue::error(
                    "UNTERMINATED_QUOTE",
                    "Unterminated single-quoted sheet name.",
                    None,
                ));
            }
            continue;
        }

        match ch {
            '(' => paren_depth += 1,
            ')' => {
                paren_depth -= 1;
                if paren_depth < 0 {
                    issues.push(ValidationIssue::error(
                        "UNBALANCED_PARENS",
                        "Unexpected closing parenthesis ')'.",
                        None,
                    ));
                    paren_depth = 0;
                }
            }
            '[' => bracket_depth += 1,
            ']' => {
                bracket_depth -= 1;
                if bracket_depth < 0 {
                    issues.push(ValidationIssue::error(
                        "UNBALANCED_BRACKETS",
                        "Unexpected closing bracket ']'.",
                        None,
                    ));
                    bracket_depth = 0;
                }
            }
            _ => {}
        }

        i += 1;
    }

    if paren_depth > 0 {
        issues.push(ValidationIssue::error(
            "UNBALANCED_PARENS",
            format!("{} unclosed opening parenthesis/parentheses.", paren_depth),
            None,
        ));
    }
    if bracket_depth > 0 {
        issues.push(ValidationIssue::error(
            "UNBALANCED_BRACKETS",
            format!("{} unclosed opening bracket(s).", bracket_depth),
            None,
        ));
    }
}

fn is_a1_coord_prefix(s: &str) -> bool {
    let mut t = s;
    if let Some(rest) = t.strip_prefix('$') {
        t = rest;
    }
    let col_len = t.find(|c: char| !c.is_ascii_alphabetic()).unwrap_or(t.len());
    if col_len == 0 || col_len > 3 {
        return false;
    }
    let mut rest = &t[col_len..];
    if let Some(after_dollar) = rest.strip_prefix('$') {
        rest = after_dollar;
    }
    !rest.is_empty() && rest.chars().all(|c| c.is_ascii_digit())
}

fn check_workbook_bounds(
    reference: &ReferenceKind,
    raw_token: &str,
    ctx: &ValidationContext<'_>,
    issues: &mut Vec<ValidationIssue>,
) {
    let Some(workbook) = ctx.workbook else {
        return;
    };

    let (sheet_opt, start_col_str, start_row, end_col_str, end_row) = match reference {
        ReferenceKind::Cell {
            sheet, col, row, ..
        } => (sheet.as_deref(), col.as_str(), *row, col.as_str(), *row),
        ReferenceKind::Range {
            sheet,
            start_col,
            start_row,
            end_col,
            end_row,
        } => (
            sheet.as_deref(),
            start_col.as_str(),
            *start_row,
            end_col.as_str(),
            *end_row,
        ),
        ReferenceKind::StructuredTable { .. } => return,
    };

    let target_sheet_name = sheet_opt.or(ctx.active_sheet);
    let Some(sheet_name) = target_sheet_name else {
        return;
    };

    let Some(ws) = workbook
        .worksheets
        .iter()
        .find(|w| w.name.eq_ignore_ascii_case(sheet_name))
    else {
        if sheet_opt.is_some() {
            issues.push(ValidationIssue::error(
                "UNKNOWN_SHEET",
                format!("Referenced worksheet '{}' does not exist in workbook.", sheet_name),
                Some(raw_token.to_string()),
            ));
        }
        return;
    };

    let Some(used) = &ws.used_range else {
        issues.push(ValidationIssue::warning(
            "OUTSIDE_USED_RANGE",
            format!(
                "Reference '{}' targets empty worksheet '{}'.",
                raw_token, ws.name
            ),
            Some(raw_token.to_string()),
        ));
        return;
    };

    let start_col = col_letters_to_index(start_col_str).unwrap_or(0);
    let end_col = col_letters_to_index(end_col_str).unwrap_or(0);

    if start_row < used.start_row
        || end_row > used.end_row
        || start_col < used.start_col
        || end_col > used.end_col
    {
        issues.push(ValidationIssue::warning(
            "OUTSIDE_USED_RANGE",
            format!(
                "Reference '{}' extends outside '{}' used range ({}).",
                raw_token, ws.name, used.a1_notation
            ),
            Some(raw_token.to_string()),
        ));
    }
}

fn is_ref_char(ch: char) -> bool {
    ch.is_ascii_alphanumeric() || ch == '_' || ch == '$' || ch == '.'
}

/// Validate formula syntax, A1 cell/range references, structured table references, and
/// optional workbook sheet/used-range bounds.
pub fn validate_formula(formula: &str, ctx: &ValidationContext<'_>) -> ValidationResult {
    let mut issues = Vec::new();
    let mut references = Vec::new();

    let trimmed = formula.trim();
    if trimmed.is_empty() {
        issues.push(ValidationIssue::error(
            "EMPTY_FORMULA",
            "Formula cannot be empty.",
            None,
        ));
        return ValidationResult {
            is_valid: false,
            issues,
            references,
        };
    }

    if !trimmed.starts_with('=') {
        issues.push(ValidationIssue::error(
            "MISSING_LEADING_EQUALS",
            "Formula must start with '='.",
            None,
        ));
    }

    let body = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
    if body.is_empty() {
        issues.push(ValidationIssue::error(
            "EMPTY_FORMULA_BODY",
            "Formula contains '=' with no expression.",
            None,
        ));
        return ValidationResult {
            is_valid: false,
            issues,
            references,
        };
    }

    check_delimiters_and_quotes(body, &mut issues);

    let chars: Vec<char> = body.chars().collect();
    let mut i = 0usize;

    while i < chars.len() {
        let ch = chars[i];

        // Skip double-quoted string literals so "A1" is never treated as a reference.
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

        // Handle quoted sheet-qualified reference: 'Sheet Name'!A1 or 'Sheet Name'!A1:B2
        if ch == '\'' {
            let start = i;
            i += 1;
            let mut closed = false;
            while i < chars.len() {
                if chars[i] == '\'' {
                    if i + 1 < chars.len() && chars[i + 1] == '\'' {
                        i += 2;
                        continue;
                    }
                    closed = true;
                    i += 1;
                    break;
                }
                i += 1;
            }
            if !closed {
                break;
            }
            if i < chars.len() && chars[i] == '!' {
                i += 1;
                while i < chars.len() && (is_ref_char(chars[i]) || chars[i] == ':') {
                    i += 1;
                }
                let raw_token: String = chars[start..i].iter().collect();
                let res = if raw_token.contains(':') {
                    validate_a1_range_ref(&raw_token)
                } else {
                    validate_a1_cell_ref(&raw_token)
                };
                match res {
                    Ok(reference) => {
                        check_workbook_bounds(&reference, &raw_token, ctx, &mut issues);
                        references.push(reference);
                    }
                    Err(issue) => issues.push(issue),
                }
            }
            continue;
        }

        // Avoid misparsing scientific notation like 1e5 or 2.5E-3 as cell refs.
        if ch.is_ascii_digit() {
            while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                i += 1;
            }
            if i < chars.len() && (chars[i] == 'e' || chars[i] == 'E') {
                i += 1;
                if i < chars.len() && (chars[i] == '+' || chars[i] == '-') {
                    i += 1;
                }
                while i < chars.len() && chars[i].is_ascii_digit() {
                    i += 1;
                }
            }
            continue;
        }

        if ch.is_ascii_alphabetic() || ch == '_' || ch == '$' {
            let start = i;
            while i < chars.len() && is_ref_char(chars[i]) {
                i += 1;
            }

            // Structured table reference: Table[...]
            if i < chars.len() && chars[i] == '[' {
                let mut depth = 0usize;
                while i < chars.len() {
                    match chars[i] {
                        '[' => depth += 1,
                        ']' => {
                            depth = depth.saturating_sub(1);
                            if depth == 0 {
                                i += 1;
                                break;
                            }
                        }
                        _ => {}
                    }
                    i += 1;
                }
                if depth == 0 {
                    let raw_token: String = chars[start..i].iter().collect();
                    match validate_structured_ref(&raw_token, &ctx.tables) {
                        Ok(reference) => references.push(reference),
                        Err(issue) => issues.push(issue),
                    }
                }
                continue;
            }

            // Sheet-qualified unquoted reference: Sheet1!A1:B2 or Sheet1!A1
            if i < chars.len() && chars[i] == '!' {
                i += 1;
                while i < chars.len() && (is_ref_char(chars[i]) || chars[i] == ':') {
                    i += 1;
                }
                let raw_token: String = chars[start..i].iter().collect();
                let res = if raw_token.contains(':') {
                    validate_a1_range_ref(&raw_token)
                } else {
                    validate_a1_cell_ref(&raw_token)
                };
                match res {
                    Ok(reference) => {
                        check_workbook_bounds(&reference, &raw_token, ctx, &mut issues);
                        references.push(reference);
                    }
                    Err(issue) => issues.push(issue),
                }
                continue;
            }

            // Skip function calls: IDENT(...)
            let mut look = i;
            while look < chars.len() && chars[look].is_ascii_whitespace() {
                look += 1;
            }
            if look < chars.len() && chars[look] == '(' {
                continue;
            }

            // Unqualified range reference: A1:B2
            if i < chars.len() && chars[i] == ':' {
                i += 1;
                while i < chars.len() && is_ref_char(chars[i]) {
                    i += 1;
                }
                let raw_token: String = chars[start..i].iter().collect();
                match validate_a1_range_ref(&raw_token) {
                    Ok(reference) => {
                        check_workbook_bounds(&reference, &raw_token, ctx, &mut issues);
                        references.push(reference);
                    }
                    Err(issue) => issues.push(issue),
                }
                continue;
            }

            let ident: String = chars[start..i].iter().collect();
            if ident.eq_ignore_ascii_case("TRUE") || ident.eq_ignore_ascii_case("FALSE") {
                continue;
            }

            if is_a1_coord_prefix(&ident) {
                match validate_a1_cell_ref(&ident) {
                    Ok(reference) => {
                        check_workbook_bounds(&reference, &ident, ctx, &mut issues);
                        references.push(reference);
                    }
                    Err(issue) => issues.push(issue),
                }
            }
            continue;
        }

        i += 1;
    }

    let is_valid = !issues.iter().any(|i| i.severity == ValidationSeverity::Error);
    ValidationResult {
        is_valid,
        issues,
        references,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::workbook::model::{
        CellRange, SheetKind, SheetVisibility, WorkbookFormat, WorksheetMetadata, WorksheetPreview,
    };

    fn sample_workbook() -> WorkbookMetadata {
        WorkbookMetadata {
            file_name: "sales.xlsx".to_string(),
            file_path: "sales.xlsx".to_string(),
            format: WorkbookFormat::Xlsx,
            file_size_bytes: 1024,
            sheet_count: 1,
            total_used_cells: 64,
            total_formulas: 0,
            has_data: true,
            scan_duration_ms: 1,
            worksheets: vec![WorksheetMetadata {
                index: 0,
                name: "Sales_Q1".to_string(),
                kind: SheetKind::Worksheet,
                visibility: SheetVisibility::Visible,
                is_empty: false,
                used_range: Some(CellRange {
                    a1_notation: "A1:H8".to_string(),
                    start_row: 1,
                    start_col: 1,
                    end_row: 8,
                    end_col: 8,
                }),
                used_row_count: 8,
                used_col_count: 8,
                non_empty_row_count: 8,
                non_empty_cell_count: 64,
                data_row_count: 7,
                has_detected_headers: true,
                header_row_number: Some(1),
                columns: Vec::new(),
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
            }],
            warnings: Vec::new(),
        }
    }

    #[test]
    fn validates_a1_cells_and_ranges() {
        assert!(validate_a1_cell_ref("$B$12").is_ok());
        assert!(validate_a1_cell_ref("Sales_Q1!G8").is_ok());
        assert!(validate_a1_range_ref("'My Sheet'!$A$2:$H$8").is_ok());

        assert!(validate_a1_cell_ref("A0").is_err());
        assert!(validate_a1_cell_ref("A1048577").is_err());
        assert!(validate_a1_cell_ref("XFE1").is_err());
        assert!(validate_a1_range_ref("C5:A1").is_err());
    }

    #[test]
    fn validates_syntax_and_skips_literals_and_scientific_notation() {
        let ctx = ValidationContext::default();

        assert!(!validate_formula("SUM(A1:A5)", &ctx).is_valid);
        assert!(!validate_formula("=SUM(A1:A5", &ctx).is_valid);
        assert!(!validate_formula("=IF(A1=\"open, 1, 2)", &ctx).is_valid);

        let sci = validate_formula("=A1*1e5+IF(TRUE,\"B99\",C2)", &ctx);
        assert!(sci.is_valid);
        assert_eq!(sci.references.len(), 2);
        assert!(matches!(
            &sci.references[0],
            ReferenceKind::Cell { col, row: 1, .. } if col == "A"
        ));
        assert!(matches!(
            &sci.references[1],
            ReferenceKind::Cell { col, row: 2, .. } if col == "C"
        ));
    }

    #[test]
    fn validates_structured_table_references_with_schema() {
        let tables = vec![StructuredTableSchema {
            name: "Sales".to_string(),
            sheet_name: Some("Sales_Q1".to_string()),
            columns: vec!["Order ID".to_string(), "Revenue".to_string(), "Region".to_string()],
        }];

        assert!(validate_structured_ref("Sales[Revenue]", &tables).is_ok());
        assert!(validate_structured_ref("Sales[@[Order ID]]", &tables).is_ok());
        assert!(validate_structured_ref("Sales[[#Data],[Revenue]]", &tables).is_ok());
        assert!(validate_structured_ref("Sales[[#Headers],[Order ID]:[Revenue]]", &tables).is_ok());
        assert!(validate_structured_ref("Sales[#All]", &tables).is_ok());

        assert!(validate_structured_ref("Sales[#Bogus]", &tables).is_err());
        assert!(validate_structured_ref("Sales[MissingCol]", &tables).is_err());
        assert!(validate_structured_ref("UnknownTable[Revenue]", &tables).is_err());
    }

    #[test]
    fn checks_workbook_sheet_names_and_used_range_bounds() {
        let wb = sample_workbook();
        let ctx = ValidationContext {
            workbook: Some(&wb),
            active_sheet: Some("Sales_Q1"),
            tables: Vec::new(),
        };

        let missing_sheet = validate_formula("=MissingSheet!A1", &ctx);
        assert!(!missing_sheet.is_valid);
        assert!(missing_sheet.issues.iter().any(|i| i.code == "UNKNOWN_SHEET"));

        let out_of_range = validate_formula("=SUM(Sales_Q1!E2:E20)", &ctx);
        assert!(out_of_range.is_valid);
        assert!(out_of_range
            .issues
            .iter()
            .any(|i| i.code == "OUTSIDE_USED_RANGE" && i.severity == ValidationSeverity::Warning));
    }
}
