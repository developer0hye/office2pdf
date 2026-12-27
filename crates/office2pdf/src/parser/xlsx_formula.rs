//! A small spreadsheet-formula evaluator for the formulas of conditional formats.
//!
//! Conditional-format expressions are the one place a workbook's *formulas*
//! decide what is drawn: a Gantt template paints its whole bar area with them
//! and ships no chart part at all (issue #852). Evaluating them needs four
//! things beyond a calculator — relative references that rebase per cell,
//! defined names that expand to more formula text, references to other cells
//! and sheets, and Excel's coercions between numbers, texts, booleans and
//! blank cells.
//!
//! This is deliberately not a general engine. It covers the operators and the
//! handful of functions those rules use, and answers `None` for anything else
//! so an unknown formula draws nothing rather than something wrong. An error
//! that Excel itself would show is a value ([`Value::Error`]), because
//! `ISERROR(SEARCH(…))` asks for it.

use std::cell::OnceCell;
use std::cmp::Ordering;
use std::collections::HashMap;
use std::rc::Rc;

/// How many name expansions deep to go before giving up, so a name that
/// references itself cannot loop.
const MAX_NAME_DEPTH: usize = 8;

/// The last column (`XFD`) and row of a worksheet.
const LAST_COLUMN: u32 = 16_384;
const LAST_ROW: u32 = 1_048_576;

/// A value a formula can carry.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum Value {
    Number(f64),
    Bool(bool),
    Text(String),
    /// An empty cell. Excel reads it as 0 beside a number and as `""` beside a
    /// text, which is why it is not simply `Number(0.0)`.
    Blank,
    /// `#N/A`, `#VALUE!` and their relatives.
    Error(String),
}

impl Value {
    fn error(code: &str) -> Self {
        Self::Error(code.to_string())
    }

    /// The number an arithmetic operator reads, or the error it answers.
    fn as_number(&self) -> Result<f64, Self> {
        match self {
            Self::Number(number) => Ok(*number),
            Self::Bool(flag) => Ok(f64::from(u8::from(*flag))),
            Self::Blank => Ok(0.0),
            Self::Text(text) => numeric_text(text.trim()).ok_or_else(|| Self::error("#VALUE!")),
            Self::Error(_) => Err(self.clone()),
        }
    }

    /// The text a text function reads, or the error it answers.
    fn as_text(&self) -> Result<String, Self> {
        match self {
            Self::Error(_) => Err(self.clone()),
            other => Ok(display(other)),
        }
    }

    /// Whether a rule whose formula answers this paints its cell: a non-zero
    /// number, or `TRUE`. A text never does, whatever it says.
    pub(super) fn is_truthy(&self) -> bool {
        match self {
            Self::Bool(flag) => *flag,
            Self::Number(number) => *number != 0.0,
            Self::Blank | Self::Text(_) | Self::Error(_) => false,
        }
    }
}

/// Take the value out of a `Result` whose error is a value as well.
fn settled(result: Result<Value, Value>) -> Value {
    result.unwrap_or_else(|error| error)
}

/// A rectangle of cells, 1-indexed and inclusive, on the sheet a reference
/// names; `None` is the sheet the formula belongs to.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(super) struct Area {
    pub(super) sheet: Option<String>,
    pub(super) start: (u32, u32),
    pub(super) end: (u32, u32),
}

impl Area {
    fn single_cell(&self) -> Option<(u32, u32)> {
        (self.start == self.end).then_some(self.start)
    }
}

/// What an area holds: its non-blank values in reading order, and how many of
/// its cells are blank.
#[derive(Debug, Default)]
pub(super) struct AreaValues {
    pub(super) values: Vec<Value>,
    pub(super) blanks: u64,
    /// How often each value occurs, so that counting every cell of a range
    /// against the range stays linear.
    occurrences: OnceCell<HashMap<ValueKey, u64>>,
}

/// What makes two values the same to `COUNTIF` and to the duplicate rules:
/// case does not count, and a text that spells a number is that number.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum ValueKey {
    Number(u64),
    Bool(bool),
    Text(String),
    Error(String),
}

impl ValueKey {
    fn of(value: &Value) -> Self {
        let number = |number: f64| Self::Number(if number == 0.0 { 0 } else { number.to_bits() });
        match value {
            Value::Number(value) => number(*value),
            Value::Bool(flag) => Self::Bool(*flag),
            Value::Text(text) => match numeric_text(text) {
                Some(value) => number(value),
                None => Self::Text(text.to_lowercase()),
            },
            Value::Blank => Self::Text(String::new()),
            Value::Error(code) => Self::Error(code.clone()),
        }
    }
}

/// The number a text spells, without the names of non-numbers Rust also reads.
fn numeric_text(text: &str) -> Option<f64> {
    text.parse::<f64>().ok().filter(|number| number.is_finite())
}

impl AreaValues {
    pub(super) fn new(values: Vec<Value>, blanks: u64) -> Self {
        Self {
            values,
            blanks,
            occurrences: OnceCell::new(),
        }
    }

    /// The numbers of the area; texts, booleans and errors are not numbers.
    pub(super) fn numbers(&self) -> Vec<f64> {
        self.values
            .iter()
            .filter_map(|value| match value {
                Value::Number(number) => Some(*number),
                _ => None,
            })
            .collect()
    }

    fn first_error(&self) -> Option<&Value> {
        self.values
            .iter()
            .find(|value| matches!(value, Value::Error(_)))
    }

    /// How many cells of the area hold what `value` holds. An empty text is
    /// the same as a blank cell here.
    pub(super) fn occurrences_of(&self, value: &Value) -> u64 {
        let key = ValueKey::of(value);
        let counted = self
            .occurrences
            .get_or_init(|| {
                let mut counts: HashMap<ValueKey, u64> = HashMap::new();
                for value in &self.values {
                    *counts.entry(ValueKey::of(value)).or_default() += 1;
                }
                counts
            })
            .get(&key)
            .copied()
            .unwrap_or(0);
        if key == ValueKey::Text(String::new()) {
            counted + self.blanks
        } else {
            counted
        }
    }
}

/// The cells a formula can read.
pub(super) trait CellSource {
    /// One cell, or `None` when the reference names a sheet that is not there.
    fn value(&self, sheet: Option<&str>, column: u32, row: u32) -> Option<Value>;

    /// Every cell of an area, or `None` when it cannot be read. `is_fixed`
    /// says that the area is the same for every cell of the rule, which makes
    /// it worth keeping.
    fn area(&self, area: &Area, is_fixed: bool) -> Option<Rc<AreaValues>>;

    /// The cells between the header and the totals of a table's column.
    fn table_column(&self, table: &str, column: &str) -> Option<Area>;
}

/// A row or column number with its `$` anchoring, so that a relative one can
/// be rebased onto another cell.
#[derive(Debug, Clone, Copy, PartialEq)]
struct Index {
    at: u32,
    is_absolute: bool,
}

impl Index {
    /// This index as seen from `cell`, given the cell the formula's relative
    /// parts were written against.
    ///
    /// A defined name's relative references are stored against the cell that
    /// was active when the name was defined; for the templates this serves
    /// that is `A1`, so a relative `A` means "the using cell's own column"
    /// and a relative `1` means "its own row".
    fn rebase(self, cell: u32, base: u32, last: u32) -> Option<u32> {
        if self.is_absolute {
            return Some(self.at);
        }
        let at: i64 = i64::from(self.at) + i64::from(cell) - i64::from(base);
        (at >= 1 && at <= i64::from(last)).then_some(at as u32)
    }
}

/// One corner of a reference. A whole-column reference states no row and a
/// whole-row reference no column.
#[derive(Debug, Clone, Copy, PartialEq)]
struct Corner {
    column: Option<Index>,
    row: Option<Index>,
}

#[derive(Debug, Clone, PartialEq)]
struct Reference {
    sheet: Option<String>,
    start: Corner,
    end: Corner,
}

impl Reference {
    fn resolve(&self, ctx: &EvalContext<'_>) -> Option<Area> {
        let column = |corner: Corner, whole: u32| match corner.column {
            Some(index) => index.rebase(ctx.cell.0, ctx.base.0, LAST_COLUMN),
            None => Some(whole),
        };
        let row = |corner: Corner, whole: u32| match corner.row {
            Some(index) => index.rebase(ctx.cell.1, ctx.base.1, LAST_ROW),
            None => Some(whole),
        };
        let (first, last) = (
            (column(self.start, 1)?, row(self.start, 1)?),
            (column(self.end, LAST_COLUMN)?, row(self.end, LAST_ROW)?),
        );
        Some(Area {
            sheet: self.sheet.clone(),
            start: (first.0.min(last.0), first.1.min(last.1)),
            end: (first.0.max(last.0), first.1.max(last.1)),
        })
    }

    fn is_fixed(&self) -> bool {
        [
            self.start.column,
            self.start.row,
            self.end.column,
            self.end.row,
        ]
        .into_iter()
        .flatten()
        .all(|index| index.is_absolute)
    }
}

/// What a formula needs from the sheet around it.
pub(super) struct EvalContext<'a> {
    /// The cell the expression is being evaluated for, 1-indexed.
    pub(super) cell: (u32, u32),
    /// The cell a relative reference is written against. `A1` for a defined
    /// name; the top-left of the `sqref` for a rule's own formula.
    pub(super) base: (u32, u32),
    /// Workbook and sheet defined names, keyed by upper-case name.
    pub(super) names: &'a HashMap<String, String>,
    pub(super) cells: &'a dyn CellSource,
}

/// Evaluate `formula` for the context's cell. `None` when it uses anything
/// this evaluator does not model, so the caller can leave the cell alone.
///
/// A formula that only names a blank cell answers 0, as a worksheet formula
/// does.
pub(super) fn evaluate(formula: &str, ctx: &EvalContext<'_>) -> Option<Value> {
    let tokens: Vec<Token> = tokenize(formula.trim().trim_start_matches('='))?;
    let mut parser = Parser {
        tokens: &tokens,
        position: 0,
        ctx,
        depth: 0,
    };
    let operand: Operand = parser.parse_comparison()?;
    if !parser.at_end() {
        return None;
    }
    Some(match operand.scalar(ctx)? {
        Value::Blank => Value::Number(0.0),
        value => value,
    })
}

// ── Tokens ─────────────────────────────────────────────────────────────

#[derive(Debug, Clone, PartialEq)]
enum Token {
    Number(f64),
    Text(String),
    /// A bare word: a function name, a defined name, `TRUE` or `FALSE`.
    Word(String),
    Reference(Reference),
    /// `Table[Column]`. The other forms of a structured reference, such as
    /// `Table[[#Totals],[Column]]`, are not modelled.
    TableColumn {
        table: String,
        column: String,
    },
    Operator(&'static str),
    Percent,
    Comma,
    Open,
    Close,
}

fn tokenize(text: &str) -> Option<Vec<Token>> {
    let chars: Vec<char> = text.chars().collect();
    let mut tokens: Vec<Token> = Vec::new();
    let mut index: usize = 0;
    while index < chars.len() {
        let ch: char = chars[index];
        let next: Option<char> = chars.get(index + 1).copied();
        let (token, width) = match ch {
            ' ' | '\t' | '\n' | '\r' => {
                index += 1;
                continue;
            }
            '(' => (Token::Open, 1),
            ')' => (Token::Close, 1),
            ',' | ';' => (Token::Comma, 1),
            '%' => (Token::Percent, 1),
            '+' => (Token::Operator("+"), 1),
            '-' => (Token::Operator("-"), 1),
            '*' => (Token::Operator("*"), 1),
            '/' => (Token::Operator("/"), 1),
            '&' => (Token::Operator("&"), 1),
            '=' => (Token::Operator("="), 1),
            '<' if next == Some('=') => (Token::Operator("<="), 2),
            '<' if next == Some('>') => (Token::Operator("<>"), 2),
            '<' => (Token::Operator("<"), 1),
            '>' if next == Some('=') => (Token::Operator(">="), 2),
            '>' => (Token::Operator(">"), 1),
            '"' => {
                let (literal, width) = quoted(&chars[index..], '"')?;
                (Token::Text(literal), width)
            }
            _ => word_token(&chars[index..])?,
        };
        tokens.push(token);
        index += width;
    }
    Some(tokens)
}

/// A string between two `quote`s, whose doubled quotes stand for one, and the
/// number of characters it takes.
fn quoted(chars: &[char], quote: char) -> Option<(String, usize)> {
    let mut text = String::new();
    let mut index: usize = 1;
    loop {
        match *chars.get(index)? {
            ch if ch != quote => text.push(ch),
            _ if chars.get(index + 1) == Some(&quote) => {
                text.push(quote);
                index += 1;
            }
            _ => return Some((text, index + 1)),
        }
        index += 1;
    }
}

/// The characters from the start of `chars` that belong to one word.
fn word_at(chars: &[char]) -> String {
    chars
        .iter()
        .take_while(|c| c.is_alphanumeric() || matches!(c, '$' | '_' | '.'))
        .collect()
}

/// A number, a reference with the sheet it names, or a bare word.
fn word_token(chars: &[char]) -> Option<(Token, usize)> {
    let (sheet, start): (Option<String>, usize) = if chars[0] == '\'' {
        let (name, width) = quoted(chars, '\'')?;
        if chars.get(width) != Some(&'!') {
            return None;
        }
        (Some(name), width + 1)
    } else {
        let word: String = word_at(chars);
        let width: usize = word.chars().count();
        if width > 0 && chars.get(width) == Some(&'!') {
            (Some(word), width + 1)
        } else {
            (None, 0)
        }
    };

    let word: String = word_at(&chars[start..]);
    let mut end: usize = start + word.chars().count();
    if end == start {
        return None;
    }
    if chars.get(end) == Some(&'(') {
        return sheet.is_none().then_some((Token::Word(word), end));
    }
    if chars.get(end) == Some(&':') {
        let second: String = word_at(&chars[end + 1..]);
        let (start_corner, end_corner) = (parse_corner(&word)?, parse_corner(&second)?);
        // `A:B1` names no area.
        if start_corner.column.is_some() != end_corner.column.is_some()
            || start_corner.row.is_some() != end_corner.row.is_some()
        {
            return None;
        }
        end += 1 + second.chars().count();
        let reference = Reference {
            sheet,
            start: start_corner,
            end: end_corner,
        };
        return Some((Token::Reference(reference), end));
    }
    if let Some(corner) = parse_corner(&word)
        && corner.column.is_some()
        && corner.row.is_some()
    {
        let reference = Reference {
            sheet,
            start: corner,
            end: corner,
        };
        return Some((Token::Reference(reference), end));
    }
    if sheet.is_some() {
        // A name scoped to a sheet.
        return Some((Token::Word(word), end));
    }
    if chars.get(end) == Some(&'[') {
        let column: String = chars[end + 1..].iter().take_while(|c| **c != ']').collect();
        // `'` escapes a character, and a bracket or `#` opens another form.
        if column.is_empty() || column.contains(['[', '#', '\'', '@']) {
            return None;
        }
        end += column.chars().count() + 2;
        let token = Token::TableColumn {
            table: word,
            column,
        };
        return (end <= chars.len()).then_some((token, end));
    }
    if word.starts_with(|c: char| c.is_ascii_digit() || c == '.') {
        return number_token(chars);
    }
    Some((Token::Word(word), end))
}

fn number_token(chars: &[char]) -> Option<(Token, usize)> {
    let digits = |from: usize| {
        chars[from..]
            .iter()
            .take_while(|c| c.is_ascii_digit() || **c == '.')
            .count()
    };
    let mut width: usize = digits(0);
    if matches!(chars.get(width), Some('E' | 'e')) {
        let sign: usize = usize::from(matches!(chars.get(width + 1), Some('+' | '-')));
        let exponent: usize = digits(width + 1 + sign);
        if exponent > 0 {
            width += 1 + sign + exponent;
        }
    }
    let number: f64 = chars[..width].iter().collect::<String>().parse().ok()?;
    Some((Token::Number(number), width))
}

/// Parse `A1`, `$C1`, `A$4`, `$H$2`, a bare column `$A` or a bare row `$1`.
/// `None` for a word that is not one, which is how a defined name is told
/// apart from a reference.
fn parse_corner(word: &str) -> Option<Corner> {
    let split = |text: &str, belongs: fn(&char) -> bool| -> (bool, String) {
        let is_absolute: bool = text.starts_with('$');
        let body: String = text
            .chars()
            .skip(usize::from(is_absolute))
            .take_while(belongs)
            .collect();
        (is_absolute, body)
    };
    let (column_absolute, letters) = split(word, char::is_ascii_alphabetic);
    let rest: &str = if letters.is_empty() {
        word
    } else {
        &word[letters.len() + usize::from(column_absolute)..]
    };
    let (row_absolute, digits) = split(rest, char::is_ascii_digit);
    if digits.len() + usize::from(row_absolute) != rest.len() || (row_absolute && digits.is_empty())
    {
        return None;
    }
    let index = |at: Option<u32>, last: u32, is_absolute: bool| -> Option<Index> {
        at.filter(|at| (1..=last).contains(at))
            .map(|at| Index { at, is_absolute })
    };
    let corner = Corner {
        column: if letters.is_empty() {
            None
        } else {
            Some(index(
                column_number(&letters),
                LAST_COLUMN,
                column_absolute,
            )?)
        },
        row: if digits.is_empty() {
            None
        } else {
            Some(index(digits.parse().ok(), LAST_ROW, row_absolute)?)
        },
    };
    (corner.column.is_some() || corner.row.is_some()).then_some(corner)
}

fn column_number(letters: &str) -> Option<u32> {
    (letters.len() <= 3).then(|| {
        letters.bytes().fold(0, |column, letter| {
            column * 26 + u32::from(letter.to_ascii_uppercase() - b'A') + 1
        })
    })
}

// ── Parser / evaluator ─────────────────────────────────────────────────

/// What a part of a formula stands for. A reference stays one until something
/// reads it: `SUM` ignores the texts of an area, and `ISBLANK` and `ROW` ask
/// about the cell rather than about its value.
#[derive(Debug, Clone)]
enum Operand {
    Value(Value),
    Area { area: Area, is_fixed: bool },
}

impl Operand {
    /// The one value this stands for. An area of several cells has none: the
    /// formulas that need one are array formulas, which are not modelled.
    fn scalar(&self, ctx: &EvalContext<'_>) -> Option<Value> {
        match self {
            Self::Value(value) => Some(value.clone()),
            Self::Area { area, .. } => {
                let (column, row) = area.single_cell()?;
                ctx.cells.value(area.sheet.as_deref(), column, row)
            }
        }
    }
}

struct Parser<'a> {
    tokens: &'a [Token],
    position: usize,
    ctx: &'a EvalContext<'a>,
    depth: usize,
}

impl Parser<'_> {
    fn at_end(&self) -> bool {
        self.position >= self.tokens.len()
    }

    fn peek(&self) -> Option<&Token> {
        self.tokens.get(self.position)
    }

    fn take_operator(&mut self, wanted: &[&str]) -> Option<&'static str> {
        match self.peek() {
            Some(Token::Operator(operator)) if wanted.contains(operator) => {
                let operator = *operator;
                self.position += 1;
                Some(operator)
            }
            _ => None,
        }
    }

    /// `=`, `<>`, `<`, `<=`, `>`, `>=` — lowest precedence, left to right.
    fn parse_comparison(&mut self) -> Option<Operand> {
        let mut left: Operand = self.parse_concatenation()?;
        while let Some(operator) = self.take_operator(&["=", "<>", "<", "<=", ">", ">="]) {
            let right: Operand = self.parse_concatenation()?;
            left = Operand::Value(compare(
                &left.scalar(self.ctx)?,
                &right.scalar(self.ctx)?,
                operator,
            ));
        }
        Some(left)
    }

    fn parse_concatenation(&mut self) -> Option<Operand> {
        let mut left: Operand = self.parse_sum()?;
        while self.take_operator(&["&"]).is_some() {
            let right: Operand = self.parse_sum()?;
            let (left_value, right_value) = (left.scalar(self.ctx)?, right.scalar(self.ctx)?);
            left = Operand::Value(settled(left_value.as_text().and_then(|mut text| {
                text.push_str(&right_value.as_text()?);
                Ok(Value::Text(text))
            })));
        }
        Some(left)
    }

    fn parse_sum(&mut self) -> Option<Operand> {
        let mut left: Operand = self.parse_product()?;
        while let Some(operator) = self.take_operator(&["+", "-"]) {
            let right: Operand = self.parse_product()?;
            left = self.arithmetic(&left, &right, operator)?;
        }
        Some(left)
    }

    fn parse_product(&mut self) -> Option<Operand> {
        let mut left: Operand = self.parse_unary()?;
        while let Some(operator) = self.take_operator(&["*", "/"]) {
            let right: Operand = self.parse_unary()?;
            left = self.arithmetic(&left, &right, operator)?;
        }
        Some(left)
    }

    fn arithmetic(&self, left: &Operand, right: &Operand, operator: &str) -> Option<Operand> {
        let (left, right) = (left.scalar(self.ctx)?, right.scalar(self.ctx)?);
        let result = left.as_number().and_then(|left| {
            let right: f64 = right.as_number()?;
            Ok(Value::Number(match operator {
                "+" => left + right,
                "-" => left - right,
                "*" => left * right,
                _ if right == 0.0 => return Err(Value::error("#DIV/0!")),
                _ => left / right,
            }))
        });
        Some(Operand::Value(settled(result)))
    }

    fn parse_unary(&mut self) -> Option<Operand> {
        if let Some(operator) = self.take_operator(&["-", "+"]) {
            let operand: Operand = self.parse_unary()?;
            if operator == "+" {
                return Some(operand);
            }
            let value: Value = operand.scalar(self.ctx)?;
            return Some(Operand::Value(settled(
                value.as_number().map(|number| Value::Number(-number)),
            )));
        }
        let mut operand: Operand = self.parse_atom()?;
        while matches!(self.peek(), Some(Token::Percent)) {
            self.position += 1;
            let value: Value = operand.scalar(self.ctx)?;
            operand = Operand::Value(settled(
                value
                    .as_number()
                    .map(|number| Value::Number(number / 100.0)),
            ));
        }
        Some(operand)
    }

    fn parse_atom(&mut self) -> Option<Operand> {
        let token: Token = self.tokens.get(self.position)?.clone();
        self.position += 1;
        match token {
            Token::Number(number) => Some(Operand::Value(Value::Number(number))),
            Token::Text(text) => Some(Operand::Value(Value::Text(text))),
            Token::Reference(reference) => Some(Operand::Area {
                area: reference.resolve(self.ctx)?,
                is_fixed: reference.is_fixed(),
            }),
            Token::TableColumn { table, column } => Some(Operand::Area {
                area: self.ctx.cells.table_column(&table, &column)?,
                is_fixed: true,
            }),
            Token::Open => {
                let operand: Operand = self.parse_comparison()?;
                matches!(self.peek(), Some(Token::Close)).then(|| self.position += 1)?;
                Some(operand)
            }
            Token::Word(word) => {
                if matches!(self.peek(), Some(Token::Open)) {
                    self.position += 1;
                    let arguments: Vec<Operand> = self.parse_arguments()?;
                    return call(&word, &arguments, self.ctx);
                }
                self.resolve_word(&word)
            }
            _ => None,
        }
    }

    fn parse_arguments(&mut self) -> Option<Vec<Operand>> {
        let mut arguments: Vec<Operand> = Vec::new();
        if matches!(self.peek(), Some(Token::Close)) {
            self.position += 1;
            return Some(arguments);
        }
        loop {
            arguments.push(self.parse_comparison()?);
            match self.peek() {
                Some(Token::Comma) => self.position += 1,
                Some(Token::Close) => {
                    self.position += 1;
                    return Some(arguments);
                }
                _ => return None,
            }
        }
    }

    /// A bare word is a boolean literal or a defined name.
    fn resolve_word(&mut self, word: &str) -> Option<Operand> {
        if word.eq_ignore_ascii_case("TRUE") {
            return Some(Operand::Value(Value::Bool(true)));
        }
        if word.eq_ignore_ascii_case("FALSE") {
            return Some(Operand::Value(Value::Bool(false)));
        }
        if self.depth >= MAX_NAME_DEPTH {
            return None;
        }
        let definition: &String = self.ctx.names.get(&word.to_ascii_uppercase())?;
        // A name's own relative references are written against A1, whatever
        // base the formula using it has.
        let inner_ctx = EvalContext {
            cell: self.ctx.cell,
            base: (1, 1),
            names: self.ctx.names,
            cells: self.ctx.cells,
        };
        let tokens: Vec<Token> = tokenize(definition.trim().trim_start_matches('='))?;
        let mut parser = Parser {
            tokens: &tokens,
            position: 0,
            ctx: &inner_ctx,
            depth: self.depth + 1,
        };
        let operand: Operand = parser.parse_comparison()?;
        parser.at_end().then_some(operand)
    }
}

/// A value as a text function reads it, with the 15 digits Excel keeps.
fn display(value: &Value) -> String {
    match value {
        Value::Number(number) => {
            let rounded: f64 = format!("{number:.14e}").parse().unwrap_or(*number);
            // A negative zero shows no sign.
            format!("{}", if rounded == 0.0 { 0.0 } else { rounded })
        }
        Value::Bool(flag) => if *flag { "TRUE" } else { "FALSE" }.to_string(),
        Value::Text(text) | Value::Error(text) => text.clone(),
        Value::Blank => String::new(),
    }
}

/// Compare two values as Excel's operators do, and answer the error if either
/// is one.
pub(super) fn compare(left: &Value, right: &Value, operator: &str) -> Value {
    if let Some(error) = [left, right]
        .into_iter()
        .find(|value| matches!(value, Value::Error(_)))
    {
        return error.clone();
    }
    let ordering: Ordering = order(left, right);
    Value::Bool(match operator {
        "=" => ordering.is_eq(),
        "<>" => !ordering.is_eq(),
        "<" => ordering.is_lt(),
        "<=" => ordering.is_le(),
        ">" => ordering.is_gt(),
        _ => ordering.is_ge(),
    })
}

/// Excel's order of values: numbers before texts before booleans, texts
/// without regard to case, and a blank cell as the zero of the other side.
fn order(left: &Value, right: &Value) -> Ordering {
    let blank_beside = |other: &Value| match other {
        Value::Text(_) => Value::Text(String::new()),
        Value::Bool(_) => Value::Bool(false),
        _ => Value::Number(0.0),
    };
    let rank = |value: &Value| match value {
        Value::Number(_) | Value::Blank => 0,
        Value::Text(_) => 1,
        Value::Bool(_) => 2,
        Value::Error(_) => 3,
    };
    match (left, right) {
        (Value::Blank, Value::Blank) => Ordering::Equal,
        (Value::Blank, other) => order(&blank_beside(other), other),
        (other, Value::Blank) => order(other, &blank_beside(other)),
        (Value::Number(a), Value::Number(b)) => order_numbers(*a, *b),
        (Value::Text(a), Value::Text(b)) => a.to_lowercase().cmp(&b.to_lowercase()),
        (Value::Bool(a), Value::Bool(b)) => a.cmp(b),
        _ => rank(left).cmp(&rank(right)),
    }
}

/// Order two numbers, taking those apart only by the last bits of a sum or an
/// average for equal, as Excel does.
pub(super) fn order_numbers(left: f64, right: f64) -> Ordering {
    if (left - right).abs() <= 4.0 * f64::EPSILON * left.abs().max(right.abs()) {
        Ordering::Equal
    } else {
        left.total_cmp(&right)
    }
}

// ── Functions ──────────────────────────────────────────────────────────

fn call(name: &str, arguments: &[Operand], ctx: &EvalContext<'_>) -> Option<Operand> {
    let scalar = |index: usize| -> Option<Value> { arguments.get(index)?.scalar(ctx) };
    let result: Result<Value, Value> = match name.to_ascii_uppercase().as_str() {
        "IF" => {
            return match scalar(0)? {
                error @ Value::Error(_) => Some(Operand::Value(error)),
                condition => {
                    let flag: bool = condition.is_truthy();
                    Some(
                        arguments
                            .get(if flag { 1 } else { 2 })
                            .cloned()
                            .unwrap_or(Operand::Value(Value::Bool(flag))),
                    )
                }
            };
        }
        "COLUMN" => Ok(Value::Number(f64::from(match arguments.first() {
            Some(Operand::Area { area, .. }) => area.start.0,
            Some(Operand::Value(_)) => return None,
            None => ctx.cell.0,
        }))),
        "ROW" => Ok(Value::Number(f64::from(match arguments.first() {
            Some(Operand::Area { area, .. }) => area.start.1,
            Some(Operand::Value(_)) => return None,
            None => ctx.cell.1,
        }))),
        "MOD" => {
            let (dividend, divisor) = (scalar(0)?, scalar(1)?);
            dividend.as_number().and_then(|dividend| {
                let divisor: f64 = divisor.as_number()?;
                if divisor == 0.0 {
                    return Err(Value::error("#DIV/0!"));
                }
                Ok(Value::Number(
                    dividend - divisor * (dividend / divisor).floor(),
                ))
            })
        }
        "INT" => scalar(0)?.as_number().map(|n| Value::Number(n.floor())),
        "ABS" => scalar(0)?.as_number().map(|n| Value::Number(n.abs())),
        "ISEVEN" | "ISODD" => match scalar(0)? {
            Value::Bool(_) => Err(Value::error("#VALUE!")),
            value => value.as_number().map(|number| {
                let is_even: bool = number.trunc() % 2.0 == 0.0;
                Value::Bool(is_even == name.eq_ignore_ascii_case("ISEVEN"))
            }),
        },
        "ISBLANK" => Ok(Value::Bool(scalar(0)? == Value::Blank)),
        "ISERROR" => Ok(Value::Bool(matches!(scalar(0)?, Value::Error(_)))),
        "ISNUMBER" => Ok(Value::Bool(matches!(scalar(0)?, Value::Number(_)))),
        "ISTEXT" => Ok(Value::Bool(matches!(scalar(0)?, Value::Text(_)))),
        "NOT" => logical(&scalar(0)?).map(|flag| Value::Bool(!flag)),
        "AND" | "OR" => {
            let flags: Result<Vec<bool>, Value> = logicals(arguments, ctx)?;
            flags.and_then(|flags| {
                if flags.is_empty() {
                    return Err(Value::error("#VALUE!"));
                }
                Ok(Value::Bool(if name.eq_ignore_ascii_case("AND") {
                    flags.into_iter().all(|flag| flag)
                } else {
                    flags.into_iter().any(|flag| flag)
                }))
            })
        }
        "SUM" | "AVERAGE" | "MIN" | "MAX" | "MEDIAN" => {
            let numbers: Result<Vec<f64>, Value> = numbers(arguments, ctx)?;
            numbers.and_then(|numbers| aggregate(&name.to_ascii_uppercase(), numbers))
        }
        "COUNT" | "COUNTA" | "COUNTBLANK" => {
            return count(&name.to_ascii_uppercase(), arguments, ctx)
                .map(|count| Operand::Value(Value::Number(count as f64)));
        }
        "COUNTIF" => {
            let Some(Operand::Area { area, is_fixed }) = arguments.first() else {
                return None;
            };
            let values: Rc<AreaValues> = ctx.cells.area(area, *is_fixed)?;
            Ok(Value::Number(count_if(&values, &scalar(1)?) as f64))
        }
        "LEN" => scalar(0)?
            .as_text()
            .map(|text| Value::Number(text.encode_utf16().count() as f64)),
        "TRIM" => scalar(0)?.as_text().map(|text| {
            let words: Vec<&str> = text.split(' ').filter(|word| !word.is_empty()).collect();
            Value::Text(words.join(" "))
        }),
        "LEFT" | "RIGHT" => {
            let count: Value = match arguments.get(1) {
                Some(argument) => argument.scalar(ctx)?,
                None => Value::Number(1.0),
            };
            scalar(0)?.as_text().and_then(|text| {
                let count: f64 = count.as_number()?;
                if count < 0.0 {
                    return Err(Value::error("#VALUE!"));
                }
                let chars: Vec<char> = text.chars().collect();
                let taken: usize = (count as usize).min(chars.len());
                Ok(Value::Text(if name.eq_ignore_ascii_case("LEFT") {
                    chars[..taken].iter().collect()
                } else {
                    chars[chars.len() - taken..].iter().collect()
                }))
            })
        }
        "SEARCH" | "FIND" => {
            let start: Value = match arguments.get(2) {
                Some(argument) => argument.scalar(ctx)?,
                None => Value::Number(1.0),
            };
            let (needle, text) = (scalar(0)?, scalar(1)?);
            needle.as_text().and_then(|needle| {
                let is_search: bool = name.eq_ignore_ascii_case("SEARCH");
                position_of(&needle, &text.as_text()?, start.as_number()?, is_search)
                    .map(|at| Value::Number(at as f64))
                    .ok_or_else(|| Value::error("#VALUE!"))
            })
        }
        _ => return None,
    };
    Some(Operand::Value(settled(result)))
}

/// The truth of a value given to a logical function directly.
fn logical(value: &Value) -> Result<bool, Value> {
    match value {
        Value::Text(text) if text.eq_ignore_ascii_case("true") => Ok(true),
        Value::Text(text) if text.eq_ignore_ascii_case("false") => Ok(false),
        Value::Text(_) => Err(Value::error("#VALUE!")),
        other => other.as_number().map(|number| number != 0.0),
    }
}

/// The arguments of `AND` and `OR`. A reference contributes only the numbers
/// and booleans of its cells.
fn logicals(arguments: &[Operand], ctx: &EvalContext<'_>) -> Option<Result<Vec<bool>, Value>> {
    let mut flags: Vec<bool> = Vec::new();
    for argument in arguments {
        match argument {
            Operand::Value(value) => match logical(value) {
                Ok(flag) => flags.push(flag),
                Err(error) => return Some(Err(error)),
            },
            Operand::Area { area, is_fixed } => {
                let values: Rc<AreaValues> = ctx.cells.area(area, *is_fixed)?;
                if let Some(error) = values.first_error() {
                    return Some(Err(error.clone()));
                }
                flags.extend(values.values.iter().filter_map(|value| match value {
                    Value::Bool(flag) => Some(*flag),
                    Value::Number(number) => Some(*number != 0.0),
                    _ => None,
                }));
            }
        }
    }
    Some(Ok(flags))
}

/// The numbers an aggregate reads. A reference contributes only the numbers of
/// its cells, while a value given directly is coerced.
fn numbers(arguments: &[Operand], ctx: &EvalContext<'_>) -> Option<Result<Vec<f64>, Value>> {
    let mut numbers: Vec<f64> = Vec::new();
    for argument in arguments {
        match argument {
            Operand::Value(value) => match value.as_number() {
                Ok(number) => numbers.push(number),
                Err(error) => return Some(Err(error)),
            },
            Operand::Area { area, is_fixed } => {
                let values: Rc<AreaValues> = ctx.cells.area(area, *is_fixed)?;
                if let Some(error) = values.first_error() {
                    return Some(Err(error.clone()));
                }
                numbers.extend(values.numbers());
            }
        }
    }
    Some(Ok(numbers))
}

fn aggregate(name: &str, mut numbers: Vec<f64>) -> Result<Value, Value> {
    Ok(Value::Number(match name {
        "SUM" => numbers.iter().sum(),
        "AVERAGE" if numbers.is_empty() => return Err(Value::error("#DIV/0!")),
        "AVERAGE" => numbers.iter().sum::<f64>() / numbers.len() as f64,
        "MEDIAN" if numbers.is_empty() => return Err(Value::error("#NUM!")),
        "MEDIAN" => {
            numbers.sort_by(f64::total_cmp);
            let middle: usize = numbers.len() / 2;
            if numbers.len().is_multiple_of(2) {
                (numbers[middle - 1] + numbers[middle]) / 2.0
            } else {
                numbers[middle]
            }
        }
        // The least and the greatest of no numbers are both 0.
        "MIN" => numbers.into_iter().reduce(f64::min).unwrap_or(0.0),
        _ => numbers.into_iter().reduce(f64::max).unwrap_or(0.0),
    }))
}

fn count(name: &str, arguments: &[Operand], ctx: &EvalContext<'_>) -> Option<u64> {
    let mut total: u64 = 0;
    for argument in arguments {
        let values: Rc<AreaValues> = match argument {
            Operand::Value(value) => Rc::new(AreaValues::new(vec![value.clone()], 0)),
            Operand::Area { area, is_fixed } => ctx.cells.area(area, *is_fixed)?,
        };
        total += match name {
            "COUNT" => values.numbers().len() as u64,
            "COUNTA" => values.values.len() as u64,
            _ => values.occurrences_of(&Value::Blank),
        };
    }
    Some(total)
}

/// `COUNTIF`: a value, or a text such as `">2"` or `"a*"`.
fn count_if(values: &AreaValues, criterion: &Value) -> u64 {
    let text: &str = match criterion {
        Value::Text(text) => text,
        // A blank cell as the criterion asks for 0.
        Value::Blank => return values.occurrences_of(&Value::Number(0.0)),
        other => return values.occurrences_of(other),
    };
    let (operator, operand) = ["<>", "<=", ">=", "<", ">", "="]
        .into_iter()
        .find_map(|operator| Some((operator, text.strip_prefix(operator)?)))
        .unwrap_or(("", text));
    let has_wildcard: bool = operand.contains(['*', '?', '~']);
    if operator.is_empty() && !has_wildcard {
        return values.occurrences_of(criterion);
    }
    let number: Option<f64> = numeric_text(operand);
    let pattern: Vec<Wildcard> = wildcards(operand);
    let matches = |value: &Value| -> bool {
        match operator {
            "" | "=" | "<>" => {
                let is_equal: bool = match (value, number) {
                    // `"="` asks for blank cells, `""` for empty texts as well.
                    (Value::Blank, _) => operand.is_empty(),
                    (Value::Text(text), None) => wildcard_matches(&pattern, &lower(text)),
                    _ => ValueKey::of(value) == ValueKey::of(&Value::Text(operand.to_string())),
                };
                is_equal != (operator == "<>")
            }
            _ => {
                let bound: Value = number.map_or(Value::Text(operand.to_string()), Value::Number);
                std::mem::discriminant(value) == std::mem::discriminant(&bound)
                    && compare(value, &bound, operator) == Value::Bool(true)
            }
        }
    };
    let filled = values.values.iter().filter(|value| matches(value)).count() as u64;
    filled
        + if matches(&Value::Blank) {
            values.blanks
        } else {
            0
        }
}

fn lower(text: &str) -> Vec<char> {
    text.to_lowercase().chars().collect()
}

/// Where `needle` first occurs in `text` at or after the 1-based `start`.
/// `SEARCH` ignores case and reads wildcards, `FIND` does neither.
fn position_of(needle: &str, text: &str, start: f64, is_search: bool) -> Option<usize> {
    let first: usize = (start >= 1.0).then_some(start as usize - 1)?;
    if is_search {
        let text: Vec<char> = lower(text);
        let mut pattern: Vec<Wildcard> = wildcards(needle);
        pattern.push(Wildcard::Any);
        (first..=text.len()).find(|&at| wildcard_matches(&pattern, &text[at..]))
    } else {
        let (needle, text): (Vec<char>, Vec<char>) =
            (needle.chars().collect(), text.chars().collect());
        (first..=text.len()).find(|&at| text[at..].starts_with(&needle))
    }
    .map(|at| at + 1)
}

/// One element of a pattern: `*`, `?`, or a character that stands for itself,
/// which `~` makes of either.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Wildcard {
    Any,
    One,
    Literal(char),
}

fn wildcards(pattern: &str) -> Vec<Wildcard> {
    let mut chars = pattern.chars().flat_map(char::to_lowercase).peekable();
    let mut wildcards: Vec<Wildcard> = Vec::new();
    while let Some(ch) = chars.next() {
        wildcards.push(match ch {
            '*' => Wildcard::Any,
            '?' => Wildcard::One,
            '~' => Wildcard::Literal(chars.next_if(|next| "*?~".contains(*next)).unwrap_or('~')),
            literal => Wildcard::Literal(literal),
        });
    }
    wildcards
}

/// Whether all of `text`, in lower case, fits `pattern`.
fn wildcard_matches(pattern: &[Wildcard], text: &[char]) -> bool {
    let (mut at_pattern, mut at_text): (usize, usize) = (0, 0);
    // Where to go on when the characters after the last `*` do not fit: the
    // `*` then takes one character more.
    let mut retry: Option<(usize, usize)> = None;
    while at_text < text.len() {
        let is_fitting: bool = match pattern.get(at_pattern) {
            Some(Wildcard::Any) => {
                retry = Some((at_pattern, at_text));
                at_pattern += 1;
                continue;
            }
            Some(Wildcard::One) => true,
            Some(Wildcard::Literal(literal)) => *literal == text[at_text],
            None => false,
        };
        if is_fitting {
            at_pattern += 1;
            at_text += 1;
        } else if let Some((star, taken)) = retry {
            retry = Some((star, taken + 1));
            at_pattern = star + 1;
            at_text = taken + 1;
        } else {
            return false;
        }
    }
    pattern[at_pattern..]
        .iter()
        .all(|rest| *rest == Wildcard::Any)
}

#[cfg(test)]
#[path = "xlsx_formula_tests.rs"]
mod tests;
