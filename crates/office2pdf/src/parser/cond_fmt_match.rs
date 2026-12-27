//! Which cells a conditional format matches.
//!
//! The rules follow what Excel for Mac 16.118 prints for a table of values —
//! numbers, texts, booleans, errors, empty texts and blank cells — under each
//! kind of rule.

use std::cell::{Cell, RefCell};
use std::cmp::Ordering;
use std::collections::HashMap;
use std::rc::Rc;

use super::CondFmtRule;
use crate::parser::xlsx::CellRange;
use crate::parser::xlsx_formula::{
    self, Area, AreaValues, CellSource, EvalContext, Value, compare, order_numbers,
};

/// How many cells the areas of a sheet's rules may read in all. A running sum
/// over a column of 10,000 rows reads 50 million; past the limit a formula
/// answers nothing, as one that is not modelled does.
const MAX_AREA_READS: u64 = 100_000_000;

/// The cells of the workbook as a rule's formulas read them.
pub(super) struct SheetCells<'a> {
    book: &'a umya_spreadsheet::Spreadsheet,
    sheet: &'a umya_spreadsheet::Worksheet,
    /// The areas every cell of a rule reads alike.
    kept: RefCell<HashMap<Area, Rc<AreaValues>>>,
    reads: Cell<u64>,
}

impl<'a> SheetCells<'a> {
    pub(super) fn new(
        book: &'a umya_spreadsheet::Spreadsheet,
        sheet: &'a umya_spreadsheet::Worksheet,
    ) -> Self {
        Self {
            book,
            sheet,
            kept: RefCell::default(),
            reads: Cell::new(0),
        }
    }

    fn sheet_named(&self, name: Option<&str>) -> Option<&'a umya_spreadsheet::Worksheet> {
        let Some(name) = name else {
            return Some(self.sheet);
        };
        self.book
            .get_sheet_collection()
            .iter()
            .find(|sheet| sheet.get_name().to_lowercase() == name.to_lowercase())
    }

    /// The values of `ranges`, or `None` when that takes too many reads.
    ///
    /// Only the part of a range that holds cells is visited: a rule often
    /// covers whole columns.
    fn values_of(
        &self,
        sheet: &umya_spreadsheet::Worksheet,
        ranges: &[CellRange],
    ) -> Option<AreaValues> {
        let (last_col, last_row) = sheet.get_highest_column_and_row();
        let mut values: Vec<Value> = Vec::new();
        let mut cell_count: u64 = 0;
        for range in ranges {
            let count = |start: u32, end: u32| u64::from((end + 1).saturating_sub(start));
            cell_count +=
                count(range.start_col, range.end_col) * count(range.start_row, range.end_row);
            let (end_col, end_row) = (range.end_col.min(last_col), range.end_row.min(last_row));
            let reads: u64 = self.reads.get()
                + count(range.start_col, end_col) * count(range.start_row, end_row);
            if reads > MAX_AREA_READS {
                tracing::warn!(
                    sheet = sheet.get_name(),
                    "conditional formats read too many cells; the rest is left out"
                );
                return None;
            }
            self.reads.set(reads);
            for row in range.start_row..=end_row {
                for col in range.start_col..=end_col {
                    values.extend(
                        sheet
                            .get_cell((col, row))
                            .map(cell_value)
                            .filter(|value| *value != Value::Blank),
                    );
                }
            }
        }
        let blanks: u64 = cell_count - values.len() as u64;
        Some(AreaValues::new(values, blanks))
    }

    /// The values a rule judges each of its cells against.
    pub(super) fn values_of_rule(&self, rule: &CondFmtRule) -> Option<AreaValues> {
        self.values_of(self.sheet, &rule.ranges)
    }

    pub(super) fn value_at(&self, col: u32, row: u32) -> Value {
        self.sheet
            .get_cell((col, row))
            .map_or(Value::Blank, cell_value)
    }
}

impl CellSource for SheetCells<'_> {
    fn value(&self, sheet: Option<&str>, column: u32, row: u32) -> Option<Value> {
        let sheet = self.sheet_named(sheet)?;
        Some(
            sheet
                .get_cell((column, row))
                .map_or(Value::Blank, cell_value),
        )
    }

    fn area(&self, area: &Area, is_fixed: bool) -> Option<Rc<AreaValues>> {
        if let Some(kept) = self.kept.borrow().get(area) {
            return Some(Rc::clone(kept));
        }
        let range = CellRange {
            start_col: area.start.0,
            start_row: area.start.1,
            end_col: area.end.0,
            end_row: area.end.1,
        };
        let sheet = self.sheet_named(area.sheet.as_deref())?;
        let values: Rc<AreaValues> = Rc::new(self.values_of(sheet, &[range])?);
        if is_fixed {
            self.kept
                .borrow_mut()
                .insert(area.clone(), Rc::clone(&values));
        }
        Some(values)
    }

    fn table_column(&self, table: &str, column: &str) -> Option<Area> {
        let is_same = |left: &str, right: &str| left.to_lowercase() == right.to_lowercase();
        self.book.get_sheet_collection().iter().find_map(|sheet| {
            let table = sheet
                .get_tables()
                .iter()
                .find(|found| is_same(found.get_display_name(), table))?;
            let index: usize = table
                .get_columns()
                .iter()
                .position(|found| is_same(found.get_name(), column))?;
            let (start, end) = table.get_area();
            let col: u32 = start.get_col_num() + u32::try_from(index).ok()?;
            let first: u32 = *start.get_row_num();
            // A header row shows the names of the columns. The library does
            // not say whether there is one.
            let header_rows = u32::from(matches!(
                self.value(Some(sheet.get_name()), col, first),
                Some(Value::Text(text)) if is_same(&text, column)
            ));
            let (first, last) = (
                first + header_rows,
                end.get_row_num()
                    .checked_sub(*table.get_totals_row_count())?,
            );
            (first <= last).then(|| Area {
                sheet: Some(sheet.get_name().to_string()),
                start: (col, first),
                end: (col, last),
            })
        })
    }
}

/// The value of a cell. A formula whose result is empty is an empty text, not
/// a blank cell.
fn cell_value(cell: &umya_spreadsheet::Cell) -> Value {
    use umya_spreadsheet::CellRawValue;
    match cell.get_raw_value() {
        CellRawValue::Numeric(number) => Value::Number(*number),
        CellRawValue::Bool(flag) => Value::Bool(*flag),
        CellRawValue::String(text) | CellRawValue::Lazy(text) => Value::Text(text.to_string()),
        CellRawValue::RichText(text) => Value::Text(text.get_text().into_owned()),
        CellRawValue::Error(code) => Value::Error(code.to_string()),
        CellRawValue::Empty if cell.is_formula() => Value::Text(String::new()),
        CellRawValue::Empty => Value::Blank,
    }
}

/// What a rule asks of each cell, with everything it needs from the whole
/// range worked out once.
pub(super) enum Test<'r> {
    /// `cellIs`: the value beside one or two operands.
    Comparison {
        operator: &'r str,
        operands: &'r [String],
    },
    /// `expression` and the text rules, which state their question as a
    /// formula as well. Excel paints by the formula: a `text` attribute that
    /// says something else changes nothing, and without the formula nothing
    /// is painted.
    Formula(&'r str),
    /// `containsBlanks` and its opposite.
    Blank(bool),
    /// `containsErrors` and its opposite.
    Error(bool),
    /// `top10`: the last value that still belongs to the top or bottom.
    Rank { bound: f64, is_bottom: bool },
    /// `aboveAverage`.
    Average {
        bound: f64,
        is_below: bool,
        is_equal: bool,
    },
    /// `duplicateValues` and `uniqueValues`.
    Occurrence { values: AreaValues, is_unique: bool },
}

impl<'r> Test<'r> {
    /// `None` for a rule that matches no cell and for the kinds that paint
    /// every number of their range instead.
    pub(super) fn of(rule: &'r CondFmtRule, cells: &SheetCells<'_>) -> Option<Self> {
        Some(match rule.kind.as_str() {
            "cellIs" => Self::Comparison {
                operator: &rule.operator,
                operands: &rule.formulas,
            },
            "expression" | "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
                Self::Formula(rule.formulas.first()?)
            }
            "containsBlanks" => Self::Blank(true),
            "notContainsBlanks" => Self::Blank(false),
            "containsErrors" => Self::Error(true),
            "notContainsErrors" => Self::Error(false),
            "top10" => Self::Rank {
                bound: rank_bound(rule, cells.values_of_rule(rule)?.numbers())?,
                is_bottom: rule.is_bottom,
            },
            "aboveAverage" => Self::Average {
                bound: average_bound(rule, &cells.values_of_rule(rule)?.numbers())?,
                is_below: rule.is_below_average,
                is_equal: rule.is_equal_average,
            },
            "duplicateValues" | "uniqueValues" => Self::Occurrence {
                values: cells.values_of_rule(rule)?,
                is_unique: rule.kind == "uniqueValues",
            },
            // TODO(day of the print): `timePeriod` compares dates with it.
            _ => return None,
        })
    }

    pub(super) fn matches(&self, value: &Value, ctx: &EvalContext<'_>) -> bool {
        match self {
            Self::Comparison { operator, operands } => {
                compares(value, operator, operands, ctx).unwrap_or(false)
            }
            Self::Formula(formula) => {
                xlsx_formula::evaluate(formula, ctx).is_some_and(|value| value.is_truthy())
            }
            Self::Blank(is_blank) => {
                let looks_blank: bool = match value {
                    Value::Blank => true,
                    Value::Text(text) => text.bytes().all(|byte| byte == b' '),
                    _ => false,
                };
                looks_blank == *is_blank
            }
            Self::Error(is_error) => matches!(value, Value::Error(_)) == *is_error,
            Self::Rank { bound, is_bottom } => match value {
                Value::Number(number) if *is_bottom => number <= bound,
                Value::Number(number) => number >= bound,
                _ => false,
            },
            Self::Average {
                bound,
                is_below,
                is_equal,
            } => match value {
                Value::Number(number) => match order_numbers(*number, *bound) {
                    Ordering::Equal => *is_equal,
                    Ordering::Less => *is_below,
                    Ordering::Greater => !is_below,
                },
                _ => false,
            },
            Self::Occurrence { values, is_unique } => {
                *value != Value::Blank && (values.occurrences_of(value) == 1) == *is_unique
            }
        }
    }
}

/// Judge `value operator operand` as the comparison formula it stands for: a
/// text is greater than any number, and a blank cell is 0 beside a number and
/// empty beside a text. `None` when an operand is not modelled.
fn compares(
    value: &Value,
    operator: &str,
    operands: &[String],
    ctx: &EvalContext<'_>,
) -> Option<bool> {
    let first: Value = xlsx_formula::evaluate(operands.first()?, ctx)?;
    let holds = |operator: &str, operand: &Value| match compare(value, operand, operator) {
        Value::Bool(flag) => Some(flag),
        _ => None,
    };
    match operator {
        "between" | "notBetween" => {
            let second: Value = xlsx_formula::evaluate(operands.get(1)?, ctx)?;
            // The bounds count in either order.
            let is_reversed: bool = compare(&first, &second, ">") == Value::Bool(true);
            let (low, high) = if is_reversed {
                (second, first)
            } else {
                (first, second)
            };
            let is_between: bool = holds(">=", &low)? && holds("<=", &high)?;
            Some(is_between == (operator == "between"))
        }
        "equal" => holds("=", &first),
        "notEqual" => holds("<>", &first),
        "greaterThan" => holds(">", &first),
        "greaterThanOrEqual" => holds(">=", &first),
        "lessThan" => holds("<", &first),
        "lessThanOrEqual" => holds("<=", &first),
        _ => None,
    }
}

/// The smallest number that still belongs to the top of a range, or the
/// largest that belongs to its bottom. Values equal to it all count, so more
/// cells than the rank may match. A percentage is rounded down to whole cells
/// but never to none.
fn rank_bound(rule: &CondFmtRule, mut numbers: Vec<f64>) -> Option<f64> {
    let rank: usize = rule.rank.unwrap_or(10) as usize;
    let count: usize = if rule.is_percent {
        (numbers.len() * rank / 100).max(1)
    } else {
        rank
    };
    numbers.sort_by(f64::total_cmp);
    if !rule.is_bottom {
        numbers.reverse();
    }
    let last: usize = count.min(numbers.len()).checked_sub(1)?;
    Some(numbers[last])
}

/// The average of the range, moved away by the standard deviations the rule
/// states. Excel takes the deviation of the range itself, not that of a
/// sample.
fn average_bound(rule: &CondFmtRule, numbers: &[f64]) -> Option<f64> {
    if numbers.is_empty() {
        return None;
    }
    let count: f64 = numbers.len() as f64;
    let mean: f64 = numbers.iter().sum::<f64>() / count;
    let variance: f64 = numbers
        .iter()
        .map(|number| (number - mean).powi(2))
        .sum::<f64>()
        / count;
    let distance: f64 = f64::from(rule.standard_deviations) * variance.sqrt();
    Some(if rule.is_below_average {
        mean - distance
    } else {
        mean + distance
    })
}
