//! Excel's number formats: a value and a format code give the text of a cell.
//!
//! A code is read once into sections and tokens ([`FormatCode`]) and kept for
//! the workbook ([`NumberFormats`]), since a sheet uses a handful of codes for
//! all of its cells. The rules are those that Excel 16.118 for Mac prints;
//! `number_format_excel.tsv` holds the codes, values and texts they were read
//! from, and the tests hold this module to that table.
//!
//! The text of a cell depends on its column in two ways that a string cannot
//! say: `*x` repeats a character over the free width, and `_x` keeps the width
//! of a character without printing it. [`Formatted`] returns both beside the
//! text.

use std::cell::RefCell;
use std::collections::HashMap;
use std::rc::Rc;

#[path = "number_format_dates.rs"]
mod dates;
#[path = "number_format_names.rs"]
mod names;
#[path = "number_format_numbers.rs"]
mod numbers;
#[path = "number_format_numerals.rs"]
mod numerals;
#[cfg(test)]
#[path = "number_format_tests.rs"]
mod tests;

use dates::{Calendar, DatePattern};
use numbers::{Fraction, General, NumberPattern, Scientific};
use numerals::Numerals;

/// The characters Excel gives a `General` number in a column wide enough for
/// it, without its minus sign: `0.333333333`, `1.23457E+11`.
pub(crate) const GENERAL_CHARACTERS: usize = 11;

/// The format codes of one workbook, each read once, and its date system.
pub(crate) struct NumberFormats {
    date_1904: bool,
    codes: RefCell<HashMap<String, Rc<FormatCode>>>,
}

impl NumberFormats {
    pub(crate) fn new(date_1904: bool) -> Self {
        Self {
            date_1904,
            codes: RefCell::new(HashMap::new()),
        }
    }

    /// The text of a number under `code`.
    pub(crate) fn number(&self, code: &str, value: f64) -> Formatted {
        self.number_in(code, value, GENERAL_CHARACTERS)
    }

    /// The same with at most `characters` for the digits, the point, and the
    /// exponent of a `General` number. Where not even its shortest form has
    /// room, only what stands around the number is left.
    pub(crate) fn number_in(&self, code: &str, value: f64, characters: usize) -> Formatted {
        self.code(code).number(value, self.date_1904, characters)
    }

    /// Whether `code` formats text only, so that a number under it is text too.
    pub(crate) fn is_for_text(&self, code: &str) -> bool {
        self.code(code).numbers.is_empty()
    }

    /// The text of a string, or of a boolean's `TRUE` or `FALSE`, under `code`.
    pub(crate) fn text(&self, code: &str, text: &str) -> Formatted {
        self.code(code).text(text)
    }

    fn code(&self, code: &str) -> Rc<FormatCode> {
        if let Some(parsed) = self.codes.borrow().get(code) {
            return Rc::clone(parsed);
        }
        let parsed: Rc<FormatCode> = Rc::new(FormatCode::parse(code));
        self.codes
            .borrow_mut()
            .insert(code.to_string(), Rc::clone(&parsed));
        parsed
    }
}

/// The label a chart gives a number under `code`. A chart has no column, so
/// what a format fills or keeps empty there is left out.
///
/// TODO(1904): a chart of a workbook on the 1904 date system states so in its
/// own part (`c:date1904`), which is not read.
pub(crate) fn chart_label(code: &str, value: f64) -> String {
    NumberFormats::new(false).number(code, value).text
}

/// The same for a category that is a string.
pub(crate) fn chart_text_label(code: &str, text: &str) -> String {
    NumberFormats::new(false).text(code, text).text
}

/// What a cell prints for its value.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Formatted {
    pub(crate) text: String,
    /// The colour that the section names, which wins over the cell's font.
    pub(crate) ink: Option<SectionInk>,
    /// The characters before the text whose width the section keeps empty.
    pub(crate) leading_reserve: String,
    /// The same behind the text: the `)` of `#,##0_)`.
    pub(crate) trailing_reserve: String,
    /// Where in `text` the section repeats a character over the free width.
    pub(crate) fill: Option<RepeatFill>,
    pub(crate) fit: Fit,
}

impl Formatted {
    /// Text that no format changes: an error value, or a string under a code
    /// without a section for text.
    pub(crate) fn verbatim(text: String) -> Self {
        Self {
            text,
            ink: None,
            leading_reserve: String::new(),
            trailing_reserve: String::new(),
            fill: None,
            fit: Fit::Text,
        }
    }

    fn new(glyphs: Vec<Glyph>, ink: Option<SectionInk>, numerals: Numerals, fit: Fit) -> Self {
        let mut formatted = Self {
            ink,
            fit,
            ..Self::verbatim(String::with_capacity(glyphs.len()))
        };
        for glyph in glyphs {
            if !matches!(glyph, Glyph::Skip(_)) {
                // What was kept empty so far stands inside the text, where a
                // string has only a space for it.
                for _ in formatted.trailing_reserve.drain(..) {
                    formatted.text.push(' ');
                }
            }
            match glyph {
                Glyph::Digit(digit) => formatted.text.push(numerals.digit(digit)),
                Glyph::Char(character) => formatted.text.push(character),
                Glyph::Skip(character) if formatted.text.is_empty() && formatted.fill.is_none() => {
                    formatted.leading_reserve.push(character);
                }
                Glyph::Skip(character) => formatted.trailing_reserve.push(character),
                Glyph::Fill(character) => {
                    formatted.fill.get_or_insert(RepeatFill {
                        offset: formatted.text.len(),
                        character,
                    });
                }
            }
        }
        formatted
    }

    /// What Excel's `TEXT` function returns: a space for each empty width and
    /// no repeated character.
    #[cfg(test)]
    fn plain(&self) -> String {
        format!(
            "{}{}{}",
            " ".repeat(self.leading_reserve.chars().count()),
            self.text,
            " ".repeat(self.trailing_reserve.chars().count()),
        )
    }
}

/// A `*x` of the section: `character` repeats at `offset`, a byte offset into
/// the text, until the column is full.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct RepeatFill {
    pub(crate) offset: usize,
    pub(crate) character: char,
}

/// The colour control of a section.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SectionInk {
    /// `[Red]` and the seven other names, as red, green and blue.
    Named(u8, u8, u8),
    /// `[Color N]`, an entry of the workbook's palette counted from 1.
    Palette(usize),
}

/// What a column too narrow for the text does with it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Fit {
    /// A `General` number loses digits.
    General,
    /// Every other number and date turns into `#`.
    Fixed,
    /// Text reaches into the free cells beside it or is cut.
    Text,
    /// The value has no text under this format, a date before the first day of
    /// the calendar for example. Excel fills the cell with `#` at any width.
    Unprintable,
}

/// One character of a rendered section, before the digits take their shapes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Glyph {
    Digit(u8),
    Char(char),
    Skip(char),
    Fill(char),
}

/// A piece of a section that prints the same for every value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Literal {
    Char(char),
    Skip(char),
    Fill(char),
}

impl From<Literal> for Glyph {
    fn from(literal: Literal) -> Self {
        match literal {
            Literal::Char(character) => Self::Char(character),
            Literal::Skip(character) => Self::Skip(character),
            Literal::Fill(character) => Self::Fill(character),
        }
    }
}

/// A character of a section with the marks of the grammar taken off.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Lexeme {
    /// Quoted, escaped, or a control whose character is an argument.
    Literal(Literal),
    /// A character with its own meaning, `0` or `m` for example.
    Code(char),
    /// `[h]`, `[mm]`, `[sss]`: the unit in lower case and its digits.
    Elapsed(char, usize),
}

/// A format code that Excel does not accept. Its cells print as `General`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Refused;

/// A format code read into its sections.
#[derive(Debug, Clone, PartialEq)]
struct FormatCode {
    /// The sections for numbers, one to three.
    numbers: Vec<Section>,
    text: Option<Section>,
}

#[derive(Debug, Clone, PartialEq)]
struct Section {
    condition: Option<Condition>,
    ink: Option<SectionInk>,
    numerals: Numerals,
    body: Body,
}

#[derive(Debug, Clone, PartialEq)]
enum Body {
    /// Literals only, or nothing at all: the third section of `0;-0;;@`.
    Literal(Vec<Literal>),
    General(General),
    Number(NumberPattern),
    Scientific(Scientific),
    Fraction(Fraction),
    Date(DatePattern),
    /// Literals around the places of `@`, which are `None`.
    Text(Vec<Option<Literal>>),
}

#[derive(Debug, Clone, Copy, PartialEq)]
struct Condition {
    comparison: Comparison,
    limit: f64,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Comparison {
    Less,
    LessOrEqual,
    Greater,
    GreaterOrEqual,
    Equal,
    NotEqual,
}

impl Condition {
    const POSITIVE: Self = Self::new(Comparison::Greater, 0.0);
    const NEGATIVE: Self = Self::new(Comparison::Less, 0.0);
    const NOT_NEGATIVE: Self = Self::new(Comparison::GreaterOrEqual, 0.0);

    const fn new(comparison: Comparison, limit: f64) -> Self {
        Self { comparison, limit }
    }

    /// The text between the brackets of `[>=100]`, or `None` for another
    /// control.
    fn parse(control: &str) -> Option<Self> {
        const FORMS: [(&str, Comparison); 6] = [
            ("<=", Comparison::LessOrEqual),
            (">=", Comparison::GreaterOrEqual),
            ("<>", Comparison::NotEqual),
            ("<", Comparison::Less),
            (">", Comparison::Greater),
            ("=", Comparison::Equal),
        ];
        let (rest, comparison) = FORMS.iter().find_map(|(sign, comparison)| {
            control.strip_prefix(sign).map(|rest| (rest, *comparison))
        })?;
        let limit: f64 = rest.trim().parse().ok()?;
        Some(Self { comparison, limit })
    }

    fn holds(self, value: f64) -> bool {
        match self.comparison {
            Comparison::Less => value < self.limit,
            Comparison::LessOrEqual => value <= self.limit,
            Comparison::Greater => value > self.limit,
            Comparison::GreaterOrEqual => value >= self.limit,
            Comparison::Equal => value == self.limit,
            Comparison::NotEqual => value != self.limit,
        }
    }

    /// Whether every value that meets the condition is below zero. The section
    /// then says for itself how a negative number looks, and Excel leaves the
    /// minus sign to it.
    fn admits_only_negatives(self) -> bool {
        match self.comparison {
            Comparison::Less => self.limit <= 0.0,
            Comparison::LessOrEqual | Comparison::Equal => self.limit < 0.0,
            _ => false,
        }
    }

    /// Whether the section after this one stands for the negative numbers, so
    /// that its minus sign is dropped. Excel looks at the comparison only: a
    /// first section for the values above a positive limit leaves small
    /// positive numbers to the second one too, whose minus sign it keeps.
    fn leaves_negatives(self) -> bool {
        self.comparison != Comparison::Equal && self.limit <= 0.0
    }
}

impl FormatCode {
    fn parse(code: &str) -> Self {
        Self::try_parse(code).unwrap_or_else(|Refused| Self {
            numbers: vec![Section::general()],
            text: None,
        })
    }

    fn try_parse(code: &str) -> Result<Self, Refused> {
        // An absent code is General, not a section that prints nothing.
        if code.is_empty() {
            return Err(Refused);
        }
        let mut numbers: Vec<Section> = split_sections(code)?
            .into_iter()
            .map(Section::parse)
            .collect::<Result<_, _>>()?;
        let text_index: Option<usize> = numbers
            .iter()
            .rposition(|section| matches!(section.body, Body::Text(_)))
            .or_else(|| (numbers.len() == 4).then_some(3));
        let text: Option<Section> = text_index.map(|index| numbers.remove(index));
        if numbers
            .iter()
            .any(|section| matches!(section.body, Body::Text(_)))
        {
            return Err(Refused);
        }
        Ok(Self { numbers, text })
    }

    fn number(&self, value: f64, date_1904: bool, general_characters: usize) -> Formatted {
        // No cell of Excel holds such a number, but a file can state it.
        if !value.is_finite() {
            return Formatted::verbatim(value.to_string());
        }
        // A sum such as 0.1+0.2-0.3 can leave a number that no cell shows.
        let value: f64 = if value.is_subnormal() { 0.0 } else { value };
        if self.numbers.is_empty() {
            // `@` alone shows a number as the text that General gives it, and
            // leaves out the literals and the colour of the text section.
            let glyphs: Vec<Glyph> = General::plain().render(value, true, general_characters);
            return Formatted::new(glyphs, None, Numerals::default(), Fit::General);
        }
        let Some((section, shows_sign)) = self.select(value) else {
            return Formatted::new(Vec::new(), None, Numerals::default(), Fit::Unprintable);
        };
        section.render(value, shows_sign, date_1904, general_characters)
    }

    /// The section for `value`, and whether a minus sign goes in front of it.
    fn select(&self, value: f64) -> Option<(&Section, bool)> {
        let sections: &[Section] = &self.numbers;
        let has_condition: bool = sections.iter().any(|section| section.condition.is_some());
        let last: usize = sections.len() - 1;
        let condition = |index: usize| -> Option<Condition> {
            sections[index].condition.or(match (index, last) {
                (0, 0) => None,
                (0, 1) if !has_condition => Some(Condition::NOT_NEGATIVE),
                (0, _) => Some(Condition::POSITIVE),
                (1, 2) => Some(Condition::NEGATIVE),
                _ => None,
            })
        };
        let index: usize = (0..sections.len())
            .find(|index| condition(*index).is_none_or(|own| own.holds(value)))
            // One section with a condition leaves the other values to General,
            // as a second section would hold them. Two sections with
            // conditions leave them without a text.
            .or((last == 0).then_some(1))?;
        let own: Option<Condition> = if index > last { None } else { condition(index) };
        let drops_sign: bool = match own {
            Some(own) => own.admits_only_negatives(),
            None => index == 1 && condition(0).is_some_and(Condition::leaves_negatives),
        };
        const GENERAL: &Section = &Section::general();
        Some((sections.get(index).unwrap_or(GENERAL), !drops_sign))
    }

    fn text(&self, text: &str) -> Formatted {
        let Some(section) = &self.text else {
            return Formatted::verbatim(text.to_string());
        };
        let mut glyphs: Vec<Glyph> = Vec::new();
        match &section.body {
            Body::Text(tokens) => {
                for token in tokens {
                    match token {
                        Some(literal) => glyphs.push((*literal).into()),
                        None => glyphs.extend(text.chars().map(Glyph::Char)),
                    }
                }
            }
            Body::Literal(literals) => {
                glyphs.extend(literals.iter().copied().map(Glyph::from));
            }
            // A fourth section with digits or dates has no place for the text.
            _ => glyphs.extend(text.chars().map(Glyph::Char)),
        }
        Formatted::new(glyphs, section.ink, Numerals::default(), Fit::Text)
    }
}

impl Section {
    const fn general() -> Self {
        Self {
            condition: None,
            ink: None,
            numerals: Numerals::ASCII,
            body: Body::General(General::plain()),
        }
    }

    fn parse(section: &str) -> Result<Self, Refused> {
        let mut condition: Option<Condition> = None;
        let mut ink: Option<SectionInk> = None;
        let mut locale: Option<u32> = None;
        let mut counting: u8 = 0;
        let mut lexemes: Vec<Lexeme> = Vec::with_capacity(section.len());
        let mut chars: std::str::Chars<'_> = section.chars();
        while let Some(character) = chars.next() {
            match character {
                '"' => {
                    let quoted: &str = chars.as_str();
                    let end: usize = quoted.find('"').ok_or(Refused)?;
                    lexemes.extend(
                        quoted[..end]
                            .chars()
                            .map(|quoted| Lexeme::Literal(Literal::Char(quoted))),
                    );
                    chars = quoted[end + 1..].chars();
                }
                '\\' | '!' => {
                    lexemes.push(Lexeme::Literal(Literal::Char(chars.next().ok_or(Refused)?)))
                }
                '_' => lexemes.push(Lexeme::Literal(Literal::Skip(chars.next().ok_or(Refused)?))),
                '*' => lexemes.push(Lexeme::Literal(Literal::Fill(chars.next().ok_or(Refused)?))),
                '[' => {
                    let rest: &str = chars.as_str();
                    let end: usize = rest.find(']').ok_or(Refused)?;
                    let control: &str = &rest[..end];
                    chars = rest[end + 1..].chars();
                    if let Some((unit, digits)) = elapsed_unit(control) {
                        lexemes.push(Lexeme::Elapsed(unit, digits));
                    } else if let Some(own) = Condition::parse(control) {
                        condition = Some(own);
                    } else if let Some(own) = SectionInk::parse(control) {
                        ink = ink.or(Some(own));
                    } else if let Some(currency) = control.strip_prefix('$') {
                        let (symbol, tag) = currency.split_once('-').unwrap_or((currency, ""));
                        lexemes.extend(
                            symbol
                                .chars()
                                .map(|symbol| Lexeme::Literal(Literal::Char(symbol))),
                        );
                        locale = names::identifier(tag).or(locale);
                    } else if let Some(form) = control
                        .get(..5)
                        .filter(|name| name.eq_ignore_ascii_case("dbnum"))
                        .and_then(|_| control[5..].parse::<u8>().ok())
                    {
                        counting = form;
                    }
                    // `[B1]`, `[ENG]` and other controls change nothing here.
                }
                _ => lexemes.push(Lexeme::Code(character)),
            }
        }
        let numerals: Numerals = Numerals::new(locale, counting);
        let calendar: Calendar = Calendar::take(&mut lexemes, locale);
        let body: Body = match dates::system_pattern(locale) {
            // The system's long date or time replaces what the code spells out.
            Some(code) => {
                return Self::parse(code).map(|own| Self {
                    condition,
                    ink,
                    ..own
                });
            }
            None => Body::parse(&lexemes, locale, calendar)?,
        };
        Ok(Self {
            condition,
            ink,
            numerals,
            body,
        })
    }

    fn render(
        &self,
        value: f64,
        shows_sign: bool,
        date_1904: bool,
        general_characters: usize,
    ) -> Formatted {
        let magnitude: f64 = value.abs();
        let is_negative: bool = value < 0.0 && shows_sign;
        let mut fit: Fit = Fit::Fixed;
        let glyphs: Vec<Glyph> = match &self.body {
            Body::Literal(literals) => {
                let sign: Option<Glyph> = is_negative.then_some(Glyph::Char('-'));
                sign.into_iter()
                    .chain(literals.iter().copied().map(Glyph::from))
                    .collect()
            }
            Body::General(general) => {
                let value: f64 = if is_negative { value } else { magnitude };
                if self.numerals.counts() {
                    let glyphs: Vec<Glyph> = general.render_counted(value, &self.numerals);
                    return Formatted::new(glyphs, self.ink, Numerals::default(), fit);
                }
                fit = Fit::General;
                general.render(value, true, general_characters)
            }
            Body::Number(pattern) => pattern.render(magnitude, is_negative),
            Body::Scientific(pattern) => pattern.render(magnitude, is_negative),
            Body::Fraction(pattern) => pattern.render(magnitude, is_negative),
            Body::Date(pattern) => {
                let value: f64 = if shows_sign { value } else { magnitude };
                match pattern.render(value, date_1904, &self.numerals) {
                    // Numerals in dates are counted, not set digit by digit.
                    Some(glyphs) => {
                        return Formatted::new(glyphs, self.ink, self.numerals, fit);
                    }
                    None => {
                        fit = Fit::Unprintable;
                        Vec::new()
                    }
                }
            }
            Body::Text(_) => Vec::new(),
        };
        Formatted::new(glyphs, self.ink, self.numerals, fit)
    }
}

impl Body {
    fn parse(lexemes: &[Lexeme], locale: Option<u32>, calendar: Calendar) -> Result<Self, Refused> {
        let is_code = |wanted: &[char]| {
            lexemes
                .iter()
                .any(|lexeme| matches!(lexeme, Lexeme::Code(code) if wanted.contains(code)))
        };
        if let Some(general) = General::parse(lexemes) {
            return Ok(Self::General(general));
        }
        if is_code(&['@']) {
            if is_code(&['0', '#', '?']) {
                return Err(Refused);
            }
            return Ok(Self::Text(
                lexemes
                    .iter()
                    .map(|lexeme| match lexeme {
                        Lexeme::Code('@') => None,
                        Lexeme::Code(character) => Some(Literal::Char(*character)),
                        Lexeme::Literal(literal) => Some(*literal),
                        Lexeme::Elapsed(unit, _) => Some(Literal::Char(*unit)),
                    })
                    .collect(),
            ));
        }
        if dates::has_date_code(lexemes) {
            return DatePattern::parse(lexemes, locale, calendar).map(Self::Date);
        }
        if is_code(&['0', '#', '?', '.', '%']) {
            return numbers::parse(lexemes);
        }
        Ok(Self::Literal(
            lexemes
                .iter()
                .map(|lexeme| match lexeme {
                    Lexeme::Literal(literal) => *literal,
                    Lexeme::Code(character) | Lexeme::Elapsed(character, _) => {
                        Literal::Char(*character)
                    }
                })
                .collect(),
        ))
    }
}

impl SectionInk {
    /// The colour a bracketed control names. The names print as full
    /// primaries, not as tints of the palette (issue #1776).
    fn parse(control: &str) -> Option<Self> {
        let control: String = control.trim().to_ascii_lowercase();
        if let Some(number) = control.strip_prefix("color") {
            return number
                .trim()
                .parse()
                .ok()
                .filter(|number| (1..=56).contains(number))
                .map(Self::Palette);
        }
        let (red, green, blue) = match control.as_str() {
            "black" => (0, 0, 0),
            "blue" => (0, 0, 255),
            "cyan" => (0, 255, 255),
            "green" => (0, 255, 0),
            "magenta" => (255, 0, 255),
            "red" => (255, 0, 0),
            "white" => (255, 255, 255),
            "yellow" => (255, 255, 0),
            _ => return None,
        };
        Some(Self::Named(red, green, blue))
    }
}

/// The unit and the digits of `[h]`, `[mm]` or `[SSS]`.
fn elapsed_unit(control: &str) -> Option<(char, usize)> {
    let unit: char = control.chars().next()?.to_ascii_lowercase();
    (matches!(unit, 'h' | 'm' | 's')
        && control
            .chars()
            .all(|character| character.to_ascii_lowercase() == unit))
    .then_some((unit, control.len()))
}

/// Split a code at the semicolons that are neither quoted, escaped, nor part
/// of a bracketed control.
fn split_sections(code: &str) -> Result<Vec<&str>, Refused> {
    let mut sections: Vec<&str> = Vec::with_capacity(4);
    let mut start: usize = 0;
    let mut closing: Option<char> = None;
    let mut is_argument: bool = false;
    for (index, character) in code.char_indices() {
        if is_argument {
            is_argument = false;
            continue;
        }
        match (closing, character) {
            (Some(end), _) => {
                if character == end {
                    closing = None;
                }
            }
            (None, '"') => closing = Some('"'),
            (None, '[') => closing = Some(']'),
            (None, '\\' | '!' | '_' | '*') => is_argument = true,
            (None, ';') => {
                sections.push(&code[start..index]);
                start = index + 1;
            }
            _ => {}
        }
    }
    sections.push(&code[start..]);
    (closing.is_none() && !is_argument && sections.len() <= 4)
        .then_some(sections)
        .ok_or(Refused)
}
