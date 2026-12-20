use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

use crate::workbook::formula::compatibility::{
    normalize_function_name, AlternativeSuggestion, ExcelVersion,
};

/// Logical category used to organize formula catalog metadata.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum FormulaCategory {
    Legacy,
    LookupAndReference,
    Logical,
    MathAndStat,
    TextAndDate,
    FinancialAndDatabase,
    EngineeringAndInfo,
    Compatibility,
    DynamicArray,
}

/// Metadata describing one parameter of a formula function.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ParameterSpec {
    pub name: String,
    pub description: String,
    pub required: bool,
}

impl ParameterSpec {
    fn required(name: &str, description: &str) -> Self {
        Self {
            name: name.to_string(),
            description: description.to_string(),
            required: true,
        }
    }

    fn optional(name: &str, description: &str) -> Self {
        Self {
            name: name.to_string(),
            description: description.to_string(),
            required: false,
        }
    }
}

/// Offline catalog record describing an Excel worksheet function.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FormulaCatalogEntry {
    pub name: String,
    pub category: FormulaCategory,
    pub summary: String,
    pub syntax: String,
    pub parameters: Vec<ParameterSpec>,
    pub min_version: ExcelVersion,
    pub requires_dynamic_arrays: bool,
    pub caveat: Option<String>,
    pub alternatives: Vec<AlternativeSuggestion>,
}

/// Offline, metadata-driven catalog of Excel functions and compatibility rules.
#[derive(Debug, Clone, Default)]
pub struct FormulaCatalog {
    entries: BTreeMap<String, FormulaCatalogEntry>,
}

impl FormulaCatalog {
    pub fn new() -> Self {
        Self {
            entries: BTreeMap::new(),
        }
    }

    /// Build the curated built-in offline catalog across all 9 function categories.
    pub fn builtin() -> Self {
        let mut catalog = Self::new();

        // ── Legacy ────────────────────────────────────────────────────────────────
        catalog.register(entry(
            "LOOKUP",
            FormulaCategory::Legacy,
            "Legacy vector/array lookup retained for backward compatibility.",
            "LOOKUP(lookup_value, lookup_vector, [result_vector])",
            vec![
                ParameterSpec::required("lookup_value", "Value to search for."),
                ParameterSpec::required("lookup_vector", "Single-row or single-column sorted range."),
                ParameterSpec::optional("result_vector", "Corresponding result range."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Requires lookup_vector to be sorted ascending; unsorted data yields silent incorrect matches.".to_string()),
            vec![alt(
                "INDEX/MATCH",
                "=INDEX(result_range, MATCH(lookup_value, lookup_range, 0))",
                ExcelVersion::Excel2010,
                "Performs exact match on unsorted data; LOOKUP always performs approximate match on sorted vectors.",
            )],
        ));
        catalog.register(entry(
            "CONCATENATE",
            FormulaCategory::Legacy,
            "Joins several text strings into one text string.",
            "CONCATENATE(text1, [text2], ...)",
            vec![
                ParameterSpec::required("text1", "First text item to join."),
                ParameterSpec::optional("text2", "Additional text items."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Legacy function; does not accept multi-cell range arguments directly.".to_string()),
            vec![alt(
                "CONCAT",
                "=CONCAT(text1, [text2], ...)",
                ExcelVersion::Excel2019,
                "CONCAT accepts range references directly; CONCATENATE requires individual cell arguments.",
            )],
        ));

        // ── Compatibility ─────────────────────────────────────────────────────────
        catalog.register(entry(
            "STDEV",
            FormulaCategory::Compatibility,
            "Estimates sample standard deviation (Excel 2007 compatibility name).",
            "STDEV(number1, [number2], ...)",
            vec![
                ParameterSpec::required("number1", "First numeric value or sample range."),
                ParameterSpec::optional("number2", "Additional numeric values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Compatibility function retained for older workbooks; prefer STDEV.S for clarity in Excel 2010+.".to_string()),
            vec![alt(
                "STDEV.S",
                "=STDEV.S(number1, [number2], ...)",
                ExcelVersion::Excel2010,
                "Same sample standard deviation calculation with updated naming convention.",
            )],
        ));
        catalog.register(entry(
            "VAR",
            FormulaCategory::Compatibility,
            "Estimates sample variance (Excel 2007 compatibility name).",
            "VAR(number1, [number2], ...)",
            vec![
                ParameterSpec::required("number1", "First numeric value or sample range."),
                ParameterSpec::optional("number2", "Additional numeric values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Compatibility function retained for older workbooks; prefer VAR.S for clarity in Excel 2010+.".to_string()),
            vec![alt(
                "VAR.S",
                "=VAR.S(number1, [number2], ...)",
                ExcelVersion::Excel2010,
                "Same sample variance calculation with updated naming convention.",
            )],
        ));
        catalog.register(entry(
            "RANK",
            FormulaCategory::Compatibility,
            "Returns the rank of a number in a list of numbers (compatibility name).",
            "RANK(number, ref, [order])",
            vec![
                ParameterSpec::required("number", "Number whose rank to find."),
                ParameterSpec::required("ref", "Numeric range of comparison values."),
                ParameterSpec::optional("order", "0/omitted descending, non-zero ascending."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Compatibility function; ties receive the top rank. Consider RANK.EQ or RANK.AVG in Excel 2010+.".to_string()),
            vec![alt(
                "RANK.EQ",
                "=RANK.EQ(number, ref, [order])",
                ExcelVersion::Excel2010,
                "Matches RANK tie behavior (top rank); RANK.AVG averages tied ranks instead.",
            )],
        ));
        catalog.register(entry(
            "PERCENTILE",
            FormulaCategory::Compatibility,
            "Returns the k-th percentile of values in a range (inclusive compatibility name).",
            "PERCENTILE(array, k)",
            vec![
                ParameterSpec::required("array", "Range of numeric values."),
                ParameterSpec::required("k", "Percentile value in [0, 1]."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Compatibility function; prefer PERCENTILE.INC for explicit inclusive semantics.".to_string()),
            vec![alt(
                "PERCENTILE.INC",
                "=PERCENTILE.INC(array, k)",
                ExcelVersion::Excel2010,
                "Same inclusive [0, 1] interpolation; PERCENTILE.EXC uses exclusive (0, 1) bounds.",
            )],
        ));
        catalog.register(entry(
            "QUARTILE",
            FormulaCategory::Compatibility,
            "Returns the quartile of a dataset (inclusive compatibility name).",
            "QUARTILE(array, quart)",
            vec![
                ParameterSpec::required("array", "Range of numeric values."),
                ParameterSpec::required("quart", "Quartile number 0..4."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Compatibility function; prefer QUARTILE.INC for explicit inclusive semantics.".to_string()),
            vec![alt(
                "QUARTILE.INC",
                "=QUARTILE.INC(array, quart)",
                ExcelVersion::Excel2010,
                "Same inclusive quartile definition; QUARTILE.EXC excludes endpoints 0 and 4.",
            )],
        ));
        catalog.register(entry(
            "CEILING",
            FormulaCategory::Compatibility,
            "Rounds a number up, away from zero, to the nearest multiple of significance.",
            "CEILING(number, significance)",
            vec![
                ParameterSpec::required("number", "Value to round."),
                ParameterSpec::required("significance", "Multiple to round up to."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Negative-number rounding differs from CEILING.MATH default mode.".to_string()),
            vec![alt(
                "CEILING.MATH",
                "=CEILING.MATH(number, [significance], [mode])",
                ExcelVersion::Excel2013,
                "Rounds negative numbers toward zero by default unless mode=-1 is supplied.",
            )],
        ));
        catalog.register(entry(
            "FLOOR",
            FormulaCategory::Compatibility,
            "Rounds a number down, toward zero, to the nearest multiple of significance.",
            "FLOOR(number, significance)",
            vec![
                ParameterSpec::required("number", "Value to round."),
                ParameterSpec::required("significance", "Multiple to round down to."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Negative-number rounding differs from FLOOR.MATH default mode.".to_string()),
            vec![alt(
                "FLOOR.MATH",
                "=FLOOR.MATH(number, [significance], [mode])",
                ExcelVersion::Excel2013,
                "Rounds negative numbers away from zero by default unless mode=1 is supplied.",
            )],
        ));

        // ── Lookup & Reference ────────────────────────────────────────────────────
        catalog.register(entry(
            "VLOOKUP",
            FormulaCategory::LookupAndReference,
            "Searches the first column of a table and returns a value from a specified column offset.",
            "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])",
            vec![
                ParameterSpec::required("lookup_value", "Value to search for in first column."),
                ParameterSpec::required("table_array", "Lookup table range."),
                ParameterSpec::required("col_index_num", "1-based column index to return."),
                ParameterSpec::optional("range_lookup", "FALSE for exact match, TRUE for approximate."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "HLOOKUP",
            FormulaCategory::LookupAndReference,
            "Searches the top row of a table and returns a value from a specified row offset.",
            "HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])",
            vec![
                ParameterSpec::required("lookup_value", "Value to search for in top row."),
                ParameterSpec::required("table_array", "Lookup table range."),
                ParameterSpec::required("row_index_num", "1-based row index to return."),
                ParameterSpec::optional("range_lookup", "FALSE for exact match, TRUE for approximate."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "INDEX",
            FormulaCategory::LookupAndReference,
            "Returns the value at a given row and column position inside a range.",
            "INDEX(array, row_num, [column_num])",
            vec![
                ParameterSpec::required("array", "Range or array of cells."),
                ParameterSpec::required("row_num", "1-based row position."),
                ParameterSpec::optional("column_num", "1-based column position."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "MATCH",
            FormulaCategory::LookupAndReference,
            "Searches for an item in a range and returns its relative position.",
            "MATCH(lookup_value, lookup_array, [match_type])",
            vec![
                ParameterSpec::required("lookup_value", "Value to search for."),
                ParameterSpec::required("lookup_array", "1D range to search."),
                ParameterSpec::optional("match_type", "0 exact, 1 less than, -1 greater than."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "XLOOKUP",
            FormulaCategory::LookupAndReference,
            "Searches a lookup array and returns the corresponding item from a return array.",
            "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])",
            vec![
                ParameterSpec::required("lookup_value", "Value to search for."),
                ParameterSpec::required("lookup_array", "Range or array to search."),
                ParameterSpec::required("return_array", "Range or array to return from."),
                ParameterSpec::optional("if_not_found", "Value returned when no match is found."),
                ParameterSpec::optional("match_mode", "0 exact, -1 exact/next smaller, 1 exact/next larger, 2 wildcard."),
                ParameterSpec::optional("search_mode", "1 first-to-last, -1 last-to-first, 2/-2 binary search."),
            ],
            ExcelVersion::Excel2021,
            false,
            None,
            vec![
                alt(
                    "INDEX/MATCH",
                    "=IFERROR(INDEX(return_range, MATCH(lookup_value, lookup_range, 0)), if_not_found)",
                    ExcelVersion::Excel2010,
                    "No native if_not_found (IFERROR masks all errors, not only #N/A), no reverse search mode, and no native wildcard/next-item match modes equivalent to XLOOKUP.",
                ),
                alt(
                    "VLOOKUP",
                    "=VLOOKUP(lookup_value, table_range, col_index, FALSE)",
                    ExcelVersion::Excel2010,
                    "Requires the lookup column to be the leftmost column of table_range, uses a brittle numeric column index, and lacks native if_not_found and reverse search.",
                ),
            ],
        ));
        catalog.register(entry(
            "XMATCH",
            FormulaCategory::LookupAndReference,
            "Searches for an item and returns its relative position with flexible match and search modes.",
            "XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])",
            vec![
                ParameterSpec::required("lookup_value", "Value to search for."),
                ParameterSpec::required("lookup_array", "1D range or array to search."),
                ParameterSpec::optional("match_mode", "0 exact, -1/1 approximate, 2 wildcard."),
                ParameterSpec::optional("search_mode", "1 first-to-last, -1 last-to-first, 2/-2 binary."),
            ],
            ExcelVersion::Excel2021,
            false,
            None,
            vec![alt(
                "MATCH",
                "=MATCH(lookup_value, lookup_array, 0)",
                ExcelVersion::Excel2010,
                "MATCH does not support reverse search mode (-1), exact-match-default behavior, or separate wildcard vs approximate modes.",
            )],
        ));
        catalog.register(entry(
            "INDIRECT",
            FormulaCategory::LookupAndReference,
            "Returns the reference specified by a text string.",
            "INDIRECT(ref_text, [a1])",
            vec![
                ParameterSpec::required("ref_text", "Text string containing a valid reference."),
                ParameterSpec::optional("a1", "TRUE for A1 style (default), FALSE for R1C1."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Volatile function: recalculates on every workbook change and returns #REF! on closed external workbooks.".to_string()),
            vec![],
        ));
        catalog.register(entry(
            "OFFSET",
            FormulaCategory::LookupAndReference,
            "Returns a reference offset from a starting cell or range by rows and columns.",
            "OFFSET(reference, rows, cols, [height], [width])",
            vec![
                ParameterSpec::required("reference", "Starting cell or range."),
                ParameterSpec::required("rows", "Row offset."),
                ParameterSpec::required("cols", "Column offset."),
                ParameterSpec::optional("height", "Height of returned range."),
                ParameterSpec::optional("width", "Width of returned range."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Volatile function; prefer INDEX-based dynamic ranges when avoiding recalculation overhead.".to_string()),
            vec![],
        ));
        catalog.register(entry(
            "CHOOSE",
            FormulaCategory::LookupAndReference,
            "Uses an index number to return a value from a list of value arguments.",
            "CHOOSE(index_num, value1, [value2], ...)",
            vec![
                ParameterSpec::required("index_num", "1-based index selecting an argument."),
                ParameterSpec::required("value1", "First candidate value."),
                ParameterSpec::optional("value2", "Additional candidate values."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));

        // ── Logical ───────────────────────────────────────────────────────────────
        catalog.register(entry(
            "IF",
            FormulaCategory::Logical,
            "Returns one value if a logical test evaluates to TRUE and another if FALSE.",
            "IF(logical_test, value_if_true, [value_if_false])",
            vec![
                ParameterSpec::required("logical_test", "Condition to evaluate."),
                ParameterSpec::required("value_if_true", "Result when condition is TRUE."),
                ParameterSpec::optional("value_if_false", "Result when condition is FALSE."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "AND",
            FormulaCategory::Logical,
            "Returns TRUE only if all logical arguments evaluate to TRUE.",
            "AND(logical1, [logical2], ...)",
            vec![
                ParameterSpec::required("logical1", "First condition."),
                ParameterSpec::optional("logical2", "Additional conditions."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "OR",
            FormulaCategory::Logical,
            "Returns TRUE if any logical argument evaluates to TRUE.",
            "OR(logical1, [logical2], ...)",
            vec![
                ParameterSpec::required("logical1", "First condition."),
                ParameterSpec::optional("logical2", "Additional conditions."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "NOT",
            FormulaCategory::Logical,
            "Reverses the logical value of its argument.",
            "NOT(logical)",
            vec![ParameterSpec::required("logical", "Boolean value or expression.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "IFERROR",
            FormulaCategory::Logical,
            "Returns a fallback value when an expression evaluates to any Excel error.",
            "IFERROR(value, value_if_error)",
            vec![
                ParameterSpec::required("value", "Expression to evaluate."),
                ParameterSpec::required("value_if_error", "Value returned if an error occurs."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "IFNA",
            FormulaCategory::Logical,
            "Returns a fallback value only when an expression evaluates to #N/A.",
            "IFNA(value, value_if_na)",
            vec![
                ParameterSpec::required("value", "Expression to evaluate."),
                ParameterSpec::required("value_if_na", "Fallback value on #N/A."),
            ],
            ExcelVersion::Excel2013,
            false,
            None,
            vec![alt(
                "IFERROR",
                "=IFERROR(value, value_if_na)",
                ExcelVersion::Excel2010,
                "Catches ALL errors (#DIV/0!, #VALUE!, #REF!, etc.), not just #N/A, which can mask real bugs.",
            )],
        ));
        catalog.register(entry(
            "IFS",
            FormulaCategory::Logical,
            "Checks multiple conditions in order and returns the value for the first TRUE condition.",
            "IFS(logical_test1, value_if_true1, ...)",
            vec![
                ParameterSpec::required("logical_test1", "First condition."),
                ParameterSpec::required("value_if_true1", "Result when first condition is TRUE."),
            ],
            ExcelVersion::Excel2019,
            false,
            None,
            vec![alt(
                "IF",
                "=IF(test1, val1, IF(test2, val2, fallback))",
                ExcelVersion::Excel2010,
                "Nested IF supports up to 64 levels and explicitly handles a final FALSE branch; IFS returns #N/A if no condition matches.",
            )],
        ));
        catalog.register(entry(
            "SWITCH",
            FormulaCategory::Logical,
            "Matches an expression against a list of exact values and returns the corresponding result.",
            "SWITCH(expression, value1, result1, [default])",
            vec![
                ParameterSpec::required("expression", "Expression to match."),
                ParameterSpec::required("value1", "First match candidate."),
                ParameterSpec::required("result1", "Result for first match."),
            ],
            ExcelVersion::Excel2019,
            false,
            None,
            vec![alt(
                "IF",
                "=IF(expr=val1, res1, IF(expr=val2, res2, default))",
                ExcelVersion::Excel2010,
                "Re-evaluates the expression in each branch unless placed in a helper cell; SWITCH evaluates the expression once.",
            )],
        ));
        catalog.register(entry(
            "LET",
            FormulaCategory::Logical,
            "Assigns names to intermediate calculation results within a formula.",
            "LET(name1, name_value1, calculation_or_name2, ...)",
            vec![
                ParameterSpec::required("name1", "Identifier name."),
                ParameterSpec::required("name_value1", "Expression assigned to name1."),
                ParameterSpec::required("calculation_or_name2", "Final calculation or next binding."),
            ],
            ExcelVersion::Excel2021,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "LAMBDA",
            FormulaCategory::Logical,
            "Defines a custom reusable function using Excel formula syntax.",
            "LAMBDA([parameter1, ...], calculation)",
            vec![ParameterSpec::required("calculation", "Formula body to execute.")],
            ExcelVersion::Microsoft365,
            false,
            None,
            vec![],
        ));

        // ── Math & Stat ───────────────────────────────────────────────────────────
        catalog.register(entry(
            "SUM",
            FormulaCategory::MathAndStat,
            "Adds all numbers in the supplied values or ranges.",
            "SUM(number1, [number2], ...)",
            vec![
                ParameterSpec::required("number1", "First numeric value or range to add."),
                ParameterSpec::optional("number2", "Additional numeric values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "AVERAGE",
            FormulaCategory::MathAndStat,
            "Returns the arithmetic mean of numeric arguments.",
            "AVERAGE(number1, [number2], ...)",
            vec![
                ParameterSpec::required("number1", "First numeric value or range."),
                ParameterSpec::optional("number2", "Additional numeric values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "COUNT",
            FormulaCategory::MathAndStat,
            "Counts cells containing numbers.",
            "COUNT(value1, [value2], ...)",
            vec![
                ParameterSpec::required("value1", "First value or range to inspect."),
                ParameterSpec::optional("value2", "Additional values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "COUNTA",
            FormulaCategory::MathAndStat,
            "Counts non-empty cells in a range.",
            "COUNTA(value1, [value2], ...)",
            vec![
                ParameterSpec::required("value1", "First value or range to count."),
                ParameterSpec::optional("value2", "Additional values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "COUNTBLANK",
            FormulaCategory::MathAndStat,
            "Counts empty cells (including formulas returning empty strings) in a range.",
            "COUNTBLANK(range)",
            vec![ParameterSpec::required("range", "Range to inspect for blanks.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "MIN",
            FormulaCategory::MathAndStat,
            "Returns the smallest numeric value in a set of values.",
            "MIN(number1, [number2], ...)",
            vec![
                ParameterSpec::required("number1", "First numeric value or range."),
                ParameterSpec::optional("number2", "Additional numeric values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "MAX",
            FormulaCategory::MathAndStat,
            "Returns the largest numeric value in a set of values.",
            "MAX(number1, [number2], ...)",
            vec![
                ParameterSpec::required("number1", "First numeric value or range."),
                ParameterSpec::optional("number2", "Additional numeric values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ROUND",
            FormulaCategory::MathAndStat,
            "Rounds a number to a specified number of digits.",
            "ROUND(number, num_digits)",
            vec![
                ParameterSpec::required("number", "The number to round."),
                ParameterSpec::required("num_digits", "Number of decimal places."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ABS",
            FormulaCategory::MathAndStat,
            "Returns the absolute value of a number.",
            "ABS(number)",
            vec![ParameterSpec::required("number", "Numeric value.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "SUMPRODUCT",
            FormulaCategory::MathAndStat,
            "Multiplies corresponding components in arrays and returns the sum of those products.",
            "SUMPRODUCT(array1, [array2], ...)",
            vec![
                ParameterSpec::required("array1", "First numeric array or range."),
                ParameterSpec::optional("array2", "Additional arrays of equal dimensions."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "SUMIF",
            FormulaCategory::MathAndStat,
            "Sums cells that meet a single criterion.",
            "SUMIF(range, criteria, [sum_range])",
            vec![
                ParameterSpec::required("range", "Cells evaluated against criteria."),
                ParameterSpec::required("criteria", "Condition defining which cells to sum."),
                ParameterSpec::optional("sum_range", "Cells to sum if different from range."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "SUMIFS",
            FormulaCategory::MathAndStat,
            "Sums cells that satisfy multiple criteria.",
            "SUMIFS(sum_range, criteria_range1, criteria1, ...)",
            vec![
                ParameterSpec::required("sum_range", "Range of cells to sum."),
                ParameterSpec::required("criteria_range1", "First range to evaluate."),
                ParameterSpec::required("criteria1", "First criterion."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "COUNTIF",
            FormulaCategory::MathAndStat,
            "Counts cells within a range that meet a single criterion.",
            "COUNTIF(range, criteria)",
            vec![
                ParameterSpec::required("range", "Range to inspect."),
                ParameterSpec::required("criteria", "Condition to match."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "COUNTIFS",
            FormulaCategory::MathAndStat,
            "Counts cells across ranges that satisfy all given criteria.",
            "COUNTIFS(criteria_range1, criteria1, ...)",
            vec![
                ParameterSpec::required("criteria_range1", "First range to inspect."),
                ParameterSpec::required("criteria1", "First criterion."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "AVERAGEIF",
            FormulaCategory::MathAndStat,
            "Averages cells that meet a single criterion.",
            "AVERAGEIF(range, criteria, [average_range])",
            vec![
                ParameterSpec::required("range", "Range evaluated against criteria."),
                ParameterSpec::required("criteria", "Condition to match."),
                ParameterSpec::optional("average_range", "Cells to average if different."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "AVERAGEIFS",
            FormulaCategory::MathAndStat,
            "Averages cells that satisfy multiple criteria.",
            "AVERAGEIFS(average_range, criteria_range1, criteria1, ...)",
            vec![
                ParameterSpec::required("average_range", "Cells to average."),
                ParameterSpec::required("criteria_range1", "First range to evaluate."),
                ParameterSpec::required("criteria1", "First criterion."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "MEDIAN",
            FormulaCategory::MathAndStat,
            "Returns the median of the given numbers.",
            "MEDIAN(number1, [number2], ...)",
            vec![
                ParameterSpec::required("number1", "First numeric value or range."),
                ParameterSpec::optional("number2", "Additional numeric values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "STDEV.S",
            FormulaCategory::MathAndStat,
            "Estimates standard deviation based on a sample.",
            "STDEV.S(number1, [number2], ...)",
            vec![
                ParameterSpec::required("number1", "First numeric value or range."),
                ParameterSpec::optional("number2", "Additional numeric values or ranges."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "MAXIFS",
            FormulaCategory::MathAndStat,
            "Returns the maximum value among cells specified by one or more conditions.",
            "MAXIFS(max_range, criteria_range1, criteria1, ...)",
            vec![
                ParameterSpec::required("max_range", "Range to evaluate for maximum."),
                ParameterSpec::required("criteria_range1", "First criteria range."),
                ParameterSpec::required("criteria1", "First criterion."),
            ],
            ExcelVersion::Excel2019,
            false,
            None,
            vec![alt(
                "AGGREGATE/MAX(IF)",
                "=MAX(IF(criteria_range=criteria, max_range))",
                ExcelVersion::Excel2010,
                "MAX(IF(...)) requires legacy CSE (Ctrl+Shift+Enter) array entry in Excel 2019 and earlier and can treat errors differently than MAXIFS.",
            )],
        ));
        catalog.register(entry(
            "MINIFS",
            FormulaCategory::MathAndStat,
            "Returns the minimum value among cells specified by one or more conditions.",
            "MINIFS(min_range, criteria_range1, criteria1, ...)",
            vec![
                ParameterSpec::required("min_range", "Range to evaluate for minimum."),
                ParameterSpec::required("criteria_range1", "First criteria range."),
                ParameterSpec::required("criteria1", "First criterion."),
            ],
            ExcelVersion::Excel2019,
            false,
            None,
            vec![alt(
                "MIN(IF)",
                "=MIN(IF(criteria_range=criteria, min_range))",
                ExcelVersion::Excel2010,
                "MIN(IF(...)) requires legacy CSE (Ctrl+Shift+Enter) array entry in Excel 2019 and earlier and handles blank/non-matching results differently than MINIFS.",
            )],
        ));

        // ── Text & Date ───────────────────────────────────────────────────────────
        catalog.register(entry(
            "TRIM",
            FormulaCategory::TextAndDate,
            "Removes leading, trailing, and repeated internal ASCII spaces.",
            "TRIM(text)",
            vec![ParameterSpec::required("text", "Text to normalize.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "CLEAN",
            FormulaCategory::TextAndDate,
            "Removes non-printable ASCII control characters (codes 0-31) from text.",
            "CLEAN(text)",
            vec![ParameterSpec::required("text", "Text to clean.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "UPPER",
            FormulaCategory::TextAndDate,
            "Converts text to uppercase.",
            "UPPER(text)",
            vec![ParameterSpec::required("text", "Text to convert.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "LOWER",
            FormulaCategory::TextAndDate,
            "Converts text to lowercase.",
            "LOWER(text)",
            vec![ParameterSpec::required("text", "Text to convert.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "PROPER",
            FormulaCategory::TextAndDate,
            "Capitalizes the first letter of each word in a text string.",
            "PROPER(text)",
            vec![ParameterSpec::required("text", "Text to format.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "LEFT",
            FormulaCategory::TextAndDate,
            "Returns the first character or characters in a text string.",
            "LEFT(text, [num_chars])",
            vec![
                ParameterSpec::required("text", "Source text string."),
                ParameterSpec::optional("num_chars", "Number of characters to extract."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "RIGHT",
            FormulaCategory::TextAndDate,
            "Returns the last character or characters in a text string.",
            "RIGHT(text, [num_chars])",
            vec![
                ParameterSpec::required("text", "Source text string."),
                ParameterSpec::optional("num_chars", "Number of characters to extract."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "MID",
            FormulaCategory::TextAndDate,
            "Returns a substring starting at a specified character position.",
            "MID(text, start_num, num_chars)",
            vec![
                ParameterSpec::required("text", "Source text string."),
                ParameterSpec::required("start_num", "1-based starting character position."),
                ParameterSpec::required("num_chars", "Number of characters to extract."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "LEN",
            FormulaCategory::TextAndDate,
            "Returns the number of characters in a text string.",
            "LEN(text)",
            vec![ParameterSpec::required("text", "Text whose length to return.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "SUBSTITUTE",
            FormulaCategory::TextAndDate,
            "Replaces occurrences of old text with new text inside a string.",
            "SUBSTITUTE(text, old_text, new_text, [instance_num])",
            vec![
                ParameterSpec::required("text", "Source text."),
                ParameterSpec::required("old_text", "Substring to replace."),
                ParameterSpec::required("new_text", "Replacement text."),
                ParameterSpec::optional("instance_num", "Specific occurrence to replace."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "TEXT",
            FormulaCategory::TextAndDate,
            "Formats a number or date as text using a format code.",
            "TEXT(value, format_text)",
            vec![
                ParameterSpec::required("value", "Numeric or date value."),
                ParameterSpec::required("format_text", "Excel number format code."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "CONCAT",
            FormulaCategory::TextAndDate,
            "Combines text from multiple strings or ranges without a delimiter.",
            "CONCAT(text1, [text2], ...)",
            vec![
                ParameterSpec::required("text1", "First text item or range."),
                ParameterSpec::optional("text2", "Additional text items or ranges."),
            ],
            ExcelVersion::Excel2019,
            false,
            None,
            vec![alt(
                "CONCATENATE",
                "=CONCATENATE(cell1, cell2, ...)",
                ExcelVersion::Excel2010,
                "CONCATENATE does not accept multi-cell ranges directly; each cell must be listed individually.",
            )],
        ));
        catalog.register(entry(
            "TEXTJOIN",
            FormulaCategory::TextAndDate,
            "Combines text from multiple ranges using a delimiter, optionally skipping empty cells.",
            "TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...)",
            vec![
                ParameterSpec::required("delimiter", "Separator placed between values."),
                ParameterSpec::required("ignore_empty", "TRUE to skip empty cells."),
                ParameterSpec::required("text1", "First text value or range."),
            ],
            ExcelVersion::Excel2019,
            false,
            None,
            vec![alt(
                "CONCATENATE/&",
                "=A2&\", \"&A3&\", \"&A4",
                ExcelVersion::Excel2010,
                "Manual concatenation requires listing every cell explicitly and does not automatically ignore empty cells or omit trailing delimiters.",
            )],
        ));
        catalog.register(entry(
            "TEXTSPLIT",
            FormulaCategory::TextAndDate,
            "Splits a text string into rows and/or columns using delimiters.",
            "TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty])",
            vec![
                ParameterSpec::required("text", "Text to split."),
                ParameterSpec::required("col_delimiter", "Delimiter separating columns."),
                ParameterSpec::optional("row_delimiter", "Delimiter separating rows."),
                ParameterSpec::optional("ignore_empty", "TRUE to skip empty tokens."),
            ],
            ExcelVersion::Microsoft365,
            true,
            None,
            vec![],
        ));
        catalog.register(entry(
            "TODAY",
            FormulaCategory::TextAndDate,
            "Returns the current local date serial number.",
            "TODAY()",
            vec![],
            ExcelVersion::Excel2010,
            false,
            Some("Volatile function; recalculates whenever the workbook opens or changes.".to_string()),
            vec![],
        ));
        catalog.register(entry(
            "DATE",
            FormulaCategory::TextAndDate,
            "Creates an Excel date serial number from year, month, and day values.",
            "DATE(year, month, day)",
            vec![
                ParameterSpec::required("year", "Year component."),
                ParameterSpec::required("month", "Month component."),
                ParameterSpec::required("day", "Day component."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "EOMONTH",
            FormulaCategory::TextAndDate,
            "Returns the last day of the month before or after a specified number of months.",
            "EOMONTH(start_date, months)",
            vec![
                ParameterSpec::required("start_date", "Starting date."),
                ParameterSpec::required("months", "Number of months offset."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "DATEDIF",
            FormulaCategory::TextAndDate,
            "Calculates the number of days, months, or years between two dates.",
            "DATEDIF(start_date, end_date, unit)",
            vec![
                ParameterSpec::required("start_date", "Start date."),
                ParameterSpec::required("end_date", "End date."),
                ParameterSpec::required("unit", "Unit string such as \"D\", \"M\", or \"Y\"."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Undocumented compatibility function with known edge-case quirks on month-end \"MD\" calculations.".to_string()),
            vec![],
        ));
        catalog.register(entry(
            "NETWORKDAYS",
            FormulaCategory::TextAndDate,
            "Returns the number of whole working days between two dates.",
            "NETWORKDAYS(start_date, end_date, [holidays])",
            vec![
                ParameterSpec::required("start_date", "Start date."),
                ParameterSpec::required("end_date", "End date."),
                ParameterSpec::optional("holidays", "Optional holiday date range."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "YEAR",
            FormulaCategory::TextAndDate,
            "Extracts the 4-digit year from a date serial number.",
            "YEAR(serial_number)",
            vec![ParameterSpec::required("serial_number", "Date value.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "MONTH",
            FormulaCategory::TextAndDate,
            "Extracts the month (1-12) from a date serial number.",
            "MONTH(serial_number)",
            vec![ParameterSpec::required("serial_number", "Date value.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "DAY",
            FormulaCategory::TextAndDate,
            "Extracts the day of the month (1-31) from a date serial number.",
            "DAY(serial_number)",
            vec![ParameterSpec::required("serial_number", "Date value.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));

        // ── Financial & Database ──────────────────────────────────────────────────
        catalog.register(entry(
            "NPV",
            FormulaCategory::FinancialAndDatabase,
            "Calculates net present value using a discount rate and equally spaced future cash flows.",
            "NPV(rate, value1, [value2], ...)",
            vec![
                ParameterSpec::required("rate", "Discount rate per period."),
                ParameterSpec::required("value1", "Cash flows starting at period 1."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("NPV assumes value1 occurs at period 1; add an initial period-0 cash flow outside NPV.".to_string()),
            vec![],
        ));
        catalog.register(entry(
            "IRR",
            FormulaCategory::FinancialAndDatabase,
            "Returns the internal rate of return for equally spaced cash flows.",
            "IRR(values, [guess])",
            vec![
                ParameterSpec::required("values", "Cash flow range including at least one positive and negative value."),
                ParameterSpec::optional("guess", "Optional starting estimate (defaults to 0.1)."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "PMT",
            FormulaCategory::FinancialAndDatabase,
            "Calculates the periodic payment for a loan with constant payments and interest rate.",
            "PMT(rate, nper, pv, [fv], [type])",
            vec![
                ParameterSpec::required("rate", "Interest rate per period."),
                ParameterSpec::required("nper", "Total number of payment periods."),
                ParameterSpec::required("pv", "Present value (loan principal)."),
                ParameterSpec::optional("fv", "Future value after last payment."),
                ParameterSpec::optional("type", "0 end of period, 1 beginning."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "FV",
            FormulaCategory::FinancialAndDatabase,
            "Calculates the future value of an investment with constant periodic payments.",
            "FV(rate, nper, pmt, [pv], [type])",
            vec![
                ParameterSpec::required("rate", "Interest rate per period."),
                ParameterSpec::required("nper", "Total number of periods."),
                ParameterSpec::required("pmt", "Payment made each period."),
                ParameterSpec::optional("pv", "Present value."),
                ParameterSpec::optional("type", "0 end of period, 1 beginning."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "PV",
            FormulaCategory::FinancialAndDatabase,
            "Calculates the present value of a loan or investment based on constant interest.",
            "PV(rate, nper, pmt, [fv], [type])",
            vec![
                ParameterSpec::required("rate", "Interest rate per period."),
                ParameterSpec::required("nper", "Total number of periods."),
                ParameterSpec::required("pmt", "Payment made each period."),
                ParameterSpec::optional("fv", "Future value."),
                ParameterSpec::optional("type", "0 end of period, 1 beginning."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "XNPV",
            FormulaCategory::FinancialAndDatabase,
            "Calculates net present value for a schedule of cash flows that are not necessarily periodic.",
            "XNPV(rate, values, dates)",
            vec![
                ParameterSpec::required("rate", "Annual discount rate."),
                ParameterSpec::required("values", "Cash flow series."),
                ParameterSpec::required("dates", "Corresponding payment dates."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "XIRR",
            FormulaCategory::FinancialAndDatabase,
            "Calculates internal rate of return for irregular dated cash flows.",
            "XIRR(values, dates, [guess])",
            vec![
                ParameterSpec::required("values", "Cash flow series."),
                ParameterSpec::required("dates", "Corresponding payment dates."),
                ParameterSpec::optional("guess", "Optional starting estimate."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "DSUM",
            FormulaCategory::FinancialAndDatabase,
            "Sums numbers in a database column that match specified criteria rows.",
            "DSUM(database, field, criteria)",
            vec![
                ParameterSpec::required("database", "Range including header row."),
                ParameterSpec::required("field", "Column header label or 1-based index."),
                ParameterSpec::required("criteria", "Criteria range with matching headers."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "DAVERAGE",
            FormulaCategory::FinancialAndDatabase,
            "Averages values in a database column matching criteria rows.",
            "DAVERAGE(database, field, criteria)",
            vec![
                ParameterSpec::required("database", "Range including header row."),
                ParameterSpec::required("field", "Column header label or 1-based index."),
                ParameterSpec::required("criteria", "Criteria range with matching headers."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "DCOUNT",
            FormulaCategory::FinancialAndDatabase,
            "Counts numeric entries in a database column matching criteria rows.",
            "DCOUNT(database, [field], criteria)",
            vec![
                ParameterSpec::required("database", "Range including header row."),
                ParameterSpec::optional("field", "Column header label or 1-based index."),
                ParameterSpec::required("criteria", "Criteria range with matching headers."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "DGET",
            FormulaCategory::FinancialAndDatabase,
            "Extracts a single record from a database column matching criteria rows.",
            "DGET(database, field, criteria)",
            vec![
                ParameterSpec::required("database", "Range including header row."),
                ParameterSpec::required("field", "Column header label or 1-based index."),
                ParameterSpec::required("criteria", "Criteria range matching exactly one record."),
            ],
            ExcelVersion::Excel2010,
            false,
            Some("Returns #NUM! if multiple records match and #VALUE! if none match.".to_string()),
            vec![],
        ));

        // ── Engineering & Info ────────────────────────────────────────────────────
        catalog.register(entry(
            "CONVERT",
            FormulaCategory::EngineeringAndInfo,
            "Converts a number from one measurement unit to another.",
            "CONVERT(number, from_unit, to_unit)",
            vec![
                ParameterSpec::required("number", "Value to convert."),
                ParameterSpec::required("from_unit", "Source unit code."),
                ParameterSpec::required("to_unit", "Target unit code."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "DELTA",
            FormulaCategory::EngineeringAndInfo,
            "Tests whether two numbers are equal (returns 1 if equal, else 0).",
            "DELTA(number1, [number2])",
            vec![
                ParameterSpec::required("number1", "First number."),
                ParameterSpec::optional("number2", "Second number (defaults to 0)."),
            ],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "BIN2DEC",
            FormulaCategory::EngineeringAndInfo,
            "Converts a binary number text string to decimal.",
            "BIN2DEC(number)",
            vec![ParameterSpec::required("number", "Binary string (up to 10 characters).")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "HEX2DEC",
            FormulaCategory::EngineeringAndInfo,
            "Converts a hexadecimal number text string to decimal.",
            "HEX2DEC(number)",
            vec![ParameterSpec::required("number", "Hex string (up to 10 characters).")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ISBLANK",
            FormulaCategory::EngineeringAndInfo,
            "Returns TRUE if the referenced cell is completely empty.",
            "ISBLANK(value)",
            vec![ParameterSpec::required("value", "Cell reference to test.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ISNUMBER",
            FormulaCategory::EngineeringAndInfo,
            "Returns TRUE if the value is a number.",
            "ISNUMBER(value)",
            vec![ParameterSpec::required("value", "Value or reference to test.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ISTEXT",
            FormulaCategory::EngineeringAndInfo,
            "Returns TRUE if the value is text.",
            "ISTEXT(value)",
            vec![ParameterSpec::required("value", "Value or reference to test.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ISERROR",
            FormulaCategory::EngineeringAndInfo,
            "Returns TRUE if the value is any Excel error value.",
            "ISERROR(value)",
            vec![ParameterSpec::required("value", "Value or reference to test.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ISNA",
            FormulaCategory::EngineeringAndInfo,
            "Returns TRUE only if the value is the #N/A error.",
            "ISNA(value)",
            vec![ParameterSpec::required("value", "Value or reference to test.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ISFORMULA",
            FormulaCategory::EngineeringAndInfo,
            "Returns TRUE if a referenced cell contains a formula.",
            "ISFORMULA(reference)",
            vec![ParameterSpec::required("reference", "Cell reference to check.")],
            ExcelVersion::Excel2013,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "ERROR.TYPE",
            FormulaCategory::EngineeringAndInfo,
            "Returns a numeric code identifying an Excel error value.",
            "ERROR.TYPE(error_val)",
            vec![ParameterSpec::required("error_val", "Error cell or expression.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));
        catalog.register(entry(
            "TYPE",
            FormulaCategory::EngineeringAndInfo,
            "Returns a number indicating the data type of a value.",
            "TYPE(value)",
            vec![ParameterSpec::required("value", "Value to inspect.")],
            ExcelVersion::Excel2010,
            false,
            None,
            vec![],
        ));

        // ── Dynamic Array ─────────────────────────────────────────────────────────
        catalog.register(entry(
            "FILTER",
            FormulaCategory::DynamicArray,
            "Filters a range or array based on Boolean criteria and spills matching rows.",
            "FILTER(array, include, [if_empty])",
            vec![
                ParameterSpec::required("array", "Range or array to filter."),
                ParameterSpec::required("include", "Boolean array of same height/width."),
                ParameterSpec::optional("if_empty", "Value returned when no rows match."),
            ],
            ExcelVersion::Excel2021,
            true,
            None,
            vec![alt(
                "INDEX/SMALL/IF",
                "=INDEX(array, SMALL(IF(criteria, ROW(array)-MIN(ROW(array))+1), ROWS($A$1:A1)))",
                ExcelVersion::Excel2010,
                "Requires legacy CSE array entry and manual copy-down; does not dynamically spill or natively support if_empty without wrapping in IFERROR.",
            )],
        ));
        catalog.register(entry(
            "SORT",
            FormulaCategory::DynamicArray,
            "Sorts the contents of a range or array dynamically.",
            "SORT(array, [sort_index], [sort_order], [by_col])",
            vec![
                ParameterSpec::required("array", "Range or array to sort."),
                ParameterSpec::optional("sort_index", "Row/column index to sort by."),
                ParameterSpec::optional("sort_order", "1 ascending, -1 descending."),
                ParameterSpec::optional("by_col", "FALSE sorts rows, TRUE sorts columns."),
            ],
            ExcelVersion::Excel2021,
            true,
            None,
            vec![],
        ));
        catalog.register(entry(
            "SORTBY",
            FormulaCategory::DynamicArray,
            "Sorts a range or array based on the values in one or more corresponding ranges.",
            "SORTBY(array, by_array1, [sort_order1], ...)",
            vec![
                ParameterSpec::required("array", "Range or array to sort."),
                ParameterSpec::required("by_array1", "Range or array supplying sort keys."),
                ParameterSpec::optional("sort_order1", "1 ascending, -1 descending."),
            ],
            ExcelVersion::Excel2021,
            true,
            None,
            vec![],
        ));
        catalog.register(entry(
            "UNIQUE",
            FormulaCategory::DynamicArray,
            "Returns a dynamic list of unique values or rows from a range or array.",
            "UNIQUE(array, [by_col], [exactly_once])",
            vec![
                ParameterSpec::required("array", "Source range or array."),
                ParameterSpec::optional("by_col", "TRUE compares columns, FALSE compares rows."),
                ParameterSpec::optional("exactly_once", "TRUE returns items appearing only once."),
            ],
            ExcelVersion::Excel2021,
            true,
            None,
            vec![alt(
                "INDEX/MATCH/COUNTIF",
                "=INDEX(range, MATCH(0, COUNTIF($B$1:B1, range), 0))",
                ExcelVersion::Excel2010,
                "Requires legacy CSE array entry, manual drag-down, and does not natively support by_col or exactly_once semantics.",
            )],
        ));
        catalog.register(entry(
            "SEQUENCE",
            FormulaCategory::DynamicArray,
            "Generates a dynamic array of sequential numbers.",
            "SEQUENCE(rows, [columns], [start], [step])",
            vec![
                ParameterSpec::required("rows", "Number of rows to generate."),
                ParameterSpec::optional("columns", "Number of columns to generate."),
                ParameterSpec::optional("start", "Starting number."),
                ParameterSpec::optional("step", "Increment between numbers."),
            ],
            ExcelVersion::Excel2021,
            true,
            None,
            vec![],
        ));
        catalog.register(entry(
            "VSTACK",
            FormulaCategory::DynamicArray,
            "Appends arrays vertically into a single spilled array.",
            "VSTACK(array1, [array2], ...)",
            vec![
                ParameterSpec::required("array1", "First array."),
                ParameterSpec::optional("array2", "Additional arrays to stack."),
            ],
            ExcelVersion::Microsoft365,
            true,
            None,
            vec![],
        ));
        catalog.register(entry(
            "HSTACK",
            FormulaCategory::DynamicArray,
            "Appends arrays horizontally into a single spilled array.",
            "HSTACK(array1, [array2], ...)",
            vec![
                ParameterSpec::required("array1", "First array."),
                ParameterSpec::optional("array2", "Additional arrays to stack."),
            ],
            ExcelVersion::Microsoft365,
            true,
            None,
            vec![],
        ));
        catalog.register(entry(
            "TOCOL",
            FormulaCategory::DynamicArray,
            "Transforms a 2D array into a single vertical column.",
            "TOCOL(array, [ignore], [scan_by_column])",
            vec![
                ParameterSpec::required("array", "Source 2D array or range."),
                ParameterSpec::optional("ignore", "0 keep all, 1 ignore blanks, 2 errors, 3 both."),
                ParameterSpec::optional("scan_by_column", "FALSE row-wise, TRUE column-wise."),
            ],
            ExcelVersion::Microsoft365,
            true,
            None,
            vec![],
        ));
        catalog.register(entry(
            "GROUPBY",
            FormulaCategory::DynamicArray,
            "Groups and aggregates data along rows using a supplied summary function.",
            "GROUPBY(row_fields, values, function, ...)",
            vec![
                ParameterSpec::required("row_fields", "Grouping field(s)."),
                ParameterSpec::required("values", "Values to aggregate."),
                ParameterSpec::required("function", "Aggregation lambda or function."),
            ],
            ExcelVersion::Microsoft365,
            true,
            Some("Requires recent Microsoft 365 channel builds; unavailable in perpetual Excel 2021.".to_string()),
            vec![],
        ));

        catalog
    }

    pub fn register(&mut self, entry: FormulaCatalogEntry) {
        let key = normalize_function_name(&entry.name);
        let mut normalized = entry;
        normalized.name = key.clone();
        self.entries.insert(key, normalized);
    }

    pub fn get(&self, name: &str) -> Option<&FormulaCatalogEntry> {
        let key = normalize_function_name(name);
        self.entries.get(&key)
    }

    pub fn all(&self) -> Vec<&FormulaCatalogEntry> {
        self.entries.values().collect()
    }

    pub fn by_category(&self, category: FormulaCategory) -> Vec<&FormulaCatalogEntry> {
        self.entries
            .values()
            .filter(|e| e.category == category)
            .collect()
    }

    pub fn supported_in(&self, version: ExcelVersion) -> Vec<&FormulaCatalogEntry> {
        self.entries
            .values()
            .filter(|e| version.is_at_least(e.min_version))
            .collect()
    }

    pub fn search(&self, query: &str) -> Vec<&FormulaCatalogEntry> {
        let q = query.trim().to_ascii_lowercase();
        if q.is_empty() {
            return self.entries.values().collect();
        }
        self.entries
            .values()
            .filter(|e| {
                e.name.to_ascii_lowercase().contains(&q)
                    || e.summary.to_ascii_lowercase().contains(&q)
                    || e.syntax.to_ascii_lowercase().contains(&q)
            })
            .collect()
    }

    pub fn len(&self) -> usize {
        self.entries.len()
    }

    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }
}

#[allow(clippy::too_many_arguments)]
fn entry(
    name: &str,
    category: FormulaCategory,
    summary: &str,
    syntax: &str,
    parameters: Vec<ParameterSpec>,
    min_version: ExcelVersion,
    requires_dynamic_arrays: bool,
    caveat: Option<String>,
    alternatives: Vec<AlternativeSuggestion>,
) -> FormulaCatalogEntry {
    FormulaCatalogEntry {
        name: name.to_string(),
        category,
        summary: summary.to_string(),
        syntax: syntax.to_string(),
        parameters,
        min_version,
        requires_dynamic_arrays,
        caveat,
        alternatives,
    }
}

fn alt(
    function_name: &str,
    template: &str,
    min_version: ExcelVersion,
    semantic_differences: &str,
) -> AlternativeSuggestion {
    AlternativeSuggestion {
        function_name: function_name.to_string(),
        template: template.to_string(),
        min_version,
        semantic_differences: semantic_differences.to_string(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn case_insensitive_and_xlfn_lookup() {
        let catalog = FormulaCatalog::builtin();
        assert!(!catalog.is_empty());
        assert_eq!(catalog.get("xlookup").unwrap().name, "XLOOKUP");
        assert_eq!(catalog.get("_xlfn.TEXTJOIN").unwrap().name, "TEXTJOIN");
        assert_eq!(catalog.get("stdev").unwrap().category, FormulaCategory::Compatibility);
        assert!(catalog.get("DOES_NOT_EXIST").is_none());
    }

    #[test]
    fn all_nine_categories_are_populated() {
        let catalog = FormulaCatalog::builtin();
        let categories = [
            FormulaCategory::Legacy,
            FormulaCategory::LookupAndReference,
            FormulaCategory::Logical,
            FormulaCategory::MathAndStat,
            FormulaCategory::TextAndDate,
            FormulaCategory::FinancialAndDatabase,
            FormulaCategory::EngineeringAndInfo,
            FormulaCategory::Compatibility,
            FormulaCategory::DynamicArray,
        ];
        for category in categories {
            assert!(
                !catalog.by_category(category).is_empty(),
                "Expected catalog entries for {:?}",
                category
            );
        }
        assert_eq!(catalog.all().len(), catalog.len());
    }

    #[test]
    fn category_version_and_search_queries() {
        let catalog = FormulaCatalog::builtin();

        let lookups = catalog.by_category(FormulaCategory::LookupAndReference);
        assert!(lookups.iter().any(|e| e.name == "XLOOKUP"));
        assert!(lookups.iter().any(|e| e.name == "INDEX"));

        let in_2010 = catalog.supported_in(ExcelVersion::Excel2010);
        assert!(in_2010.iter().any(|e| e.name == "SUM"));
        assert!(!in_2010.iter().any(|e| e.name == "XLOOKUP"));

        let matches = catalog.search("delimiter");
        assert!(matches.iter().any(|e| e.name == "TEXTJOIN"));
        assert!(matches.iter().any(|e| e.name == "TEXTSPLIT"));
    }

    #[test]
    fn custom_register_adds_entry() {
        let mut catalog = FormulaCatalog::builtin();
        let before = catalog.len();
        catalog.register(entry(
            "custom_fn",
            FormulaCategory::MathAndStat,
            "Custom test entry.",
            "CUSTOM_FN(x)",
            vec![ParameterSpec::required("x", "Input value.")],
            ExcelVersion::Excel2021,
            false,
            None,
            vec![],
        ));
        assert_eq!(catalog.len(), before + 1);
        assert_eq!(catalog.get("CUSTOM_FN").unwrap().name, "CUSTOM_FN");
    }
}
