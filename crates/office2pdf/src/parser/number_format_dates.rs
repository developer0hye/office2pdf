//! Dates, times, and elapsed times.
//!
//! A date is a number of days. Excel rounds it to the smallest unit that the
//! section prints, a second at the coarsest, before it takes any part from it,
//! so a value a moment before midnight prints the next day under `m/d h:mm`.

use super::names::{self, LocaleNames};
use super::numerals::{Numerals, digits_of};
use super::{Glyph, Lexeme, Literal, Refused};

const SECONDS_PER_DAY: u64 = 86_400;

/// Days from the first day of the 1900 calendar to the first of the 1904 one.
const DAYS_TO_1904: u64 = 1_462;

/// The day after 31 December 9999 in the 1900 calendar.
const END_OF_CALENDAR: u64 = 2_958_466;

/// The most digits of a second that Excel prints.
const MAX_FRACTION_DIGITS: usize = 3;

const JAPANESE: u32 = 0x0411;
const ENGLISH: u32 = 0x0409;

const BUDDHIST_YEARS: u32 = 543;

/// The first day of the Islamic calendar, counted from 1 March of the year 0.
const HIJRI_EPOCH: u64 = 227_319;

/// The first days of the Japanese eras with their year and names.
const ERAS: [(u64, u32, [&str; 3]); 5] = [
    (43_586, 2019, ["R", "令", "令和"]),
    (32_516, 1989, ["H", "平", "平成"]),
    (9_856, 1926, ["S", "昭", "昭和"]),
    (4_595, 1912, ["T", "大", "大正"]),
    (0, 1868, ["M", "明", "明治"]),
];

/// The code that stands in for a section tagged with the system's long date
/// or time. The output must not depend on the machine it is made on, so these
/// are the forms of an English (United States) system.
pub(super) fn system_pattern(locale: Option<u32>) -> Option<&'static str> {
    match locale? {
        0xf800 => Some("dddd, mmmm d, yyyy"),
        0xf400 => Some("h:mm:ss AM/PM"),
        _ => None,
    }
}

/// The calendar that the days, months, and years of a section belong to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Calendar {
    Gregorian,
    /// The Gregorian calendar with the years of the Buddha.
    Buddhist,
    /// The arithmetic Islamic calendar.
    Hijri,
}

impl Calendar {
    /// The calendar of the locale tag, or that of a leading `B1` or `B2`,
    /// which is taken out of the section.
    pub(super) fn take(lexemes: &mut Vec<Lexeme>, locale: Option<u32>) -> Self {
        let own: Option<Self> = match lexemes.as_slice() {
            [Lexeme::Code('B' | 'b'), Lexeme::Code('1'), ..] => Some(Self::Gregorian),
            [Lexeme::Code('B' | 'b'), Lexeme::Code('2'), ..] => Some(Self::Hijri),
            _ => None,
        };
        if let Some(calendar) = own {
            lexemes.drain(..2);
            return calendar;
        }
        match locale.unwrap_or_default() >> 16 & 0xff {
            0x06 => Self::Hijri,
            0x07 => Self::Buddhist,
            _ => Self::Gregorian,
        }
    }
}

/// A section of date codes.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct DatePattern {
    tokens: Vec<Token>,
    names: &'static LocaleNames,
    calendar: Calendar,
    is_japanese: bool,
    /// Years that `b` adds to the Gregorian ones.
    buddhist_offset: u32,
    has_twelve_hours: bool,
    /// Digits of a second that the section prints at most.
    fraction_digits: usize,
    /// Whether nothing but an elapsed time prints. Only then has a negative
    /// number a text.
    is_duration: bool,
}

/// A date code with its number of letters.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Token {
    Literal(Literal),
    Day(usize),
    /// `ddd` or `aaa`; `true` for the full name.
    Weekday(bool),
    Month(usize),
    Year(usize),
    BuddhistYear(usize),
    EraYear(usize),
    Era(usize),
    Hour(usize),
    Minute(usize),
    Second(usize),
    Fraction(usize),
    HalfDay {
        am: String,
        pm: String,
    },
    Elapsed(char, usize),
    /// The same after another date code. See [`find_misread_elapsed_times`].
    MisreadElapsed {
        unit: char,
        length: usize,
        /// Digits of the fraction before it, 0 for none.
        fraction: usize,
    },
}

/// Whether a section holds a letter that Excel reads as part of a date.
pub(super) fn has_date_code(lexemes: &[Lexeme]) -> bool {
    lexemes
        .iter()
        .enumerate()
        .any(|(index, lexeme)| match lexeme {
            Lexeme::Elapsed(..) => true,
            // `E+` and `E-` belong to a number.
            Lexeme::Code('E') => !matches!(lexemes.get(index + 1), Some(Lexeme::Code('+' | '-'))),
            Lexeme::Code(code) => {
                matches!(
                    code.to_ascii_lowercase(),
                    'd' | 'm' | 'y' | 'h' | 's' | 'e' | 'g' | 'b'
                ) || half_day(&lexemes[index..]).is_some()
                    || run_length(&lexemes[index..], 'a') >= 3
            }
            Lexeme::Literal(_) => false,
        })
}

/// How often `letter` stands at the start of `lexemes`, in either case.
fn run_length(lexemes: &[Lexeme], letter: char) -> usize {
    lexemes
        .iter()
        .take_while(
            |lexeme| matches!(lexeme, Lexeme::Code(code) if code.eq_ignore_ascii_case(&letter)),
        )
        .count()
}

/// `AM/PM` or `A/P` at the start of `lexemes`, as typed.
fn half_day(lexemes: &[Lexeme]) -> Option<(String, String)> {
    ["am/pm", "a/p"].iter().find_map(|form| {
        let typed: String = lexemes
            .iter()
            .take(form.len())
            .map_while(|lexeme| match lexeme {
                Lexeme::Code(code) => Some(*code),
                _ => None,
            })
            .collect();
        if !typed.eq_ignore_ascii_case(form) {
            return None;
        }
        typed
            .split_once('/')
            .map(|(am, pm)| (am.to_string(), pm.to_string()))
    })
}

impl DatePattern {
    pub(super) fn parse(
        lexemes: &[Lexeme],
        locale: Option<u32>,
        calendar: Calendar,
    ) -> Result<Self, Refused> {
        let names: &'static LocaleNames = names::find(locale);
        let mut tokens: Vec<Token> = Vec::with_capacity(lexemes.len());
        let mut index: usize = 0;
        while let Some(lexeme) = lexemes.get(index) {
            let rest: &[Lexeme] = &lexemes[index..];
            let code: char = match *lexeme {
                Lexeme::Literal(literal) => {
                    tokens.push(Token::Literal(literal));
                    index += 1;
                    continue;
                }
                Lexeme::Elapsed(unit, digits) => {
                    tokens.push(Token::Elapsed(unit, digits));
                    index += 1;
                    continue;
                }
                Lexeme::Code(code) => code,
            };
            if let Some((am, pm)) = half_day(rest) {
                index += am.len() + pm.len() + 1;
                tokens.push(match locale {
                    // A language prints its own words, however they are typed.
                    Some(_) => Token::HalfDay {
                        am: names.am.to_string(),
                        pm: names.pm.to_string(),
                    },
                    None => Token::HalfDay { am, pm },
                });
                continue;
            }
            let length: usize = run_length(rest, code);
            index += length;
            let token: Token = match code.to_ascii_lowercase() {
                'd' if length > 2 => Token::Weekday(length > 3),
                'd' => Token::Day(length),
                'm' => Token::Month(length),
                'y' => Token::Year(length),
                'b' => Token::BuddhistYear(length),
                'e' => Token::EraYear(length),
                'g' => Token::Era(length),
                'h' => Token::Hour(length),
                's' => Token::Second(length),
                'a' if length > 2 => Token::Weekday(length > 3),
                '.' if length == 1 => match run_length(&lexemes[index..], '0') {
                    0 => Token::Literal(Literal::Char('.')),
                    digits if digits <= MAX_FRACTION_DIGITS => {
                        index += digits;
                        Token::Fraction(digits)
                    }
                    _ => return Err(Refused),
                },
                '0'..='9' | '#' | '?' | '%' => return Err(Refused),
                _ => {
                    tokens.extend(std::iter::repeat_n(
                        Token::Literal(Literal::Char(code)),
                        length - 1,
                    ));
                    Token::Literal(Literal::Char(code))
                }
            };
            tokens.push(token);
        }
        find_minutes(&mut tokens);
        find_misread_elapsed_times(&mut tokens);
        repeat_elapsed_times(&mut tokens);

        let language: Option<u32> = locale.map(|tag| tag & 0xffff);
        Ok(Self {
            names,
            calendar,
            is_japanese: language == Some(JAPANESE),
            buddhist_offset: if language == Some(ENGLISH) {
                0
            } else {
                BUDDHIST_YEARS
            },
            has_twelve_hours: tokens
                .iter()
                .any(|token| matches!(token, Token::HalfDay { .. })),
            fraction_digits: tokens
                .iter()
                .map(|token| match token {
                    Token::Fraction(digits) => *digits,
                    _ => 0,
                })
                .max()
                .unwrap_or(0),
            is_duration: tokens
                .iter()
                .all(|token| matches!(token, Token::Literal(_) | Token::Elapsed(..))),
            tokens,
        })
    }

    /// The text of `value` days, or `None` for a day outside of the calendar.
    pub(super) fn render(
        &self,
        value: f64,
        date_1904: bool,
        numerals: &Numerals,
    ) -> Option<Vec<Glyph>> {
        // The 1904 calendar prints a day before its first one as the day as
        // far behind it with a minus sign. The 1900 calendar has none.
        if value < 0.0 && !date_1904 && !self.is_duration {
            return None;
        }
        let units_per_second: u64 = 10u64.pow(self.fraction_digits as u32);
        let units_per_day: f64 = (SECONDS_PER_DAY * units_per_second) as f64;
        let units: f64 = (value.abs() * units_per_day + 0.5).floor();
        let first_day: u64 = if date_1904 { DAYS_TO_1904 } else { 0 };
        let end: f64 = (END_OF_CALENDAR - first_day) as f64 * units_per_day;
        if units >= end && !self.is_duration {
            return None;
        }
        let seconds: u64 = units as u64 / units_per_second;
        let moment = Moment {
            day: seconds / SECONDS_PER_DAY + first_day,
            second: (seconds % SECONDS_PER_DAY) as u32,
            fraction: (units as u64 % units_per_second) as u32,
            seconds,
            exact_second: value.abs() * SECONDS_PER_DAY as f64 % 60.0,
        };
        let mut glyphs: Vec<Glyph> = Vec::with_capacity(self.tokens.len() + 8);
        if value < 0.0 {
            glyphs.push(Glyph::Char('-'));
        }
        let (year, month, day) = match self.calendar {
            Calendar::Gregorian => calendar_date(moment.day),
            Calendar::Buddhist => {
                let (year, month, day) = calendar_date(moment.day);
                (year + BUDDHIST_YEARS, month, day)
            }
            Calendar::Hijri => hijri_date(moment.day)?,
        };
        for token in &self.tokens {
            self.push(&mut glyphs, token, &moment, (year, month, day), numerals);
        }
        Some(glyphs)
    }

    fn push(
        &self,
        glyphs: &mut Vec<Glyph>,
        token: &Token,
        moment: &Moment,
        (year, month, day): (u32, u32, u32),
        numerals: &Numerals,
    ) {
        let push_text = |glyphs: &mut Vec<Glyph>, text: &str| {
            glyphs.extend(text.chars().map(Glyph::Char));
        };
        let hour: u32 = moment.second / 3600;
        match token {
            Token::Literal(literal) => glyphs.push((*literal).into()),
            Token::Day(length) => glyphs.extend(numerals.date_number(day, *length)),
            Token::Weekday(is_full) => {
                // Day 1 of the 1900 calendar prints as a Sunday.
                let weekday: u32 = ((moment.day + 6) % 7) as u32;
                push_text(
                    glyphs,
                    if *is_full {
                        self.names.day(weekday)
                    } else {
                        self.names.day_short(weekday)
                    },
                );
            }
            Token::Month(length @ (1 | 2)) => {
                glyphs.extend(numerals.date_number(month, *length));
            }
            Token::Month(3) => push_text(glyphs, self.names.month_short(month)),
            Token::Month(5) => {
                glyphs.extend(self.names.month(month).chars().next().map(Glyph::Char));
            }
            Token::Month(_) => push_text(glyphs, self.names.month(month)),
            Token::Year(length) => {
                push_year(glyphs, year, *length, numerals);
            }
            Token::BuddhistYear(length) => {
                push_year(glyphs, year + self.buddhist_offset, *length, numerals);
            }
            Token::EraYear(length) => {
                if self.is_japanese {
                    let (_, first_year, _) = era(moment.day);
                    glyphs.extend(numerals.date_number(year - first_year + 1, (*length).min(2)));
                } else {
                    push_year(glyphs, year, 4, numerals);
                }
            }
            Token::Era(length) => {
                // Other languages leave the era out.
                if self.is_japanese {
                    let (_, _, forms) = era(moment.day);
                    push_text(glyphs, forms[(*length).min(3) - 1]);
                }
            }
            Token::Hour(length) => {
                let hour: u32 = match hour % 12 {
                    _ if !self.has_twelve_hours => hour,
                    0 => 12,
                    hour => hour,
                };
                glyphs.extend(numerals.date_number(hour, (*length).min(2)));
            }
            Token::Minute(length) => {
                glyphs.extend(numerals.date_number(moment.second / 60 % 60, *length));
            }
            Token::Second(length) => {
                glyphs.extend(numerals.date_number(moment.second % 60, (*length).min(2)));
            }
            Token::Fraction(length) => {
                let dropped: usize = self.fraction_digits - length;
                glyphs.push(Glyph::Char('.'));
                glyphs.extend(digits_of(
                    moment.fraction / 10u32.pow(dropped as u32),
                    *length,
                ));
            }
            Token::HalfDay { am, pm } => push_text(glyphs, if hour < 12 { am } else { pm }),
            Token::Elapsed(unit, length) => {
                push_elapsed(glyphs, moment.seconds, *unit, *length);
            }
            Token::MisreadElapsed {
                unit,
                length,
                fraction,
            } => {
                let days: f64 = match fraction {
                    0 => moment.exact_second,
                    digits => moment.exact_second.fract() * 10f64.powi(*digits as i32),
                } + 0.5;
                let seconds: u64 = (days * SECONDS_PER_DAY as f64 + 0.5) as u64;
                push_elapsed(glyphs, seconds, *unit, *length);
            }
        }
    }
}

fn push_elapsed(glyphs: &mut Vec<Glyph>, seconds: u64, unit: char, length: usize) {
    let elapsed: u64 = match unit {
        'h' => seconds / 3600,
        'm' => seconds / 60,
        _ => seconds,
    };
    let digits: String = format!("{elapsed:0length$}");
    glyphs.extend(digits.bytes().map(|byte| Glyph::Digit(byte - b'0')));
}

/// A point in time, rounded to what the section prints.
struct Moment {
    /// The day of the 1900 calendar.
    day: u64,
    second: u32,
    /// The part of a second in the unit of the section's longest fraction.
    fraction: u32,
    /// All seconds since the first day of the workbook's calendar.
    seconds: u64,
    /// The second of the minute before rounding.
    exact_second: f64,
}

fn push_year(glyphs: &mut Vec<Glyph>, year: u32, length: usize, numerals: &Numerals) {
    if length > 2 {
        // A full year is read digit by digit in every script.
        glyphs.extend(digits_of(year, 4));
    } else {
        glyphs.extend(numerals.date_number(year % 100, 2));
    }
}

fn era(day: u64) -> (u64, u32, [&'static str; 3]) {
    ERAS.into_iter()
        .find(|(first_day, ..)| day >= *first_day)
        .unwrap_or(ERAS[ERAS.len() - 1])
}

/// Turn the `m` and `mm` that stand for minutes into them.
///
/// The letter is shared with the month. It means minutes right before a second,
/// and otherwise once after an hour or a second, whatever stands between them.
fn find_minutes(tokens: &mut [Token]) {
    let mut follows_time: bool = false;
    let mut has_minute: bool = false;
    for index in 0..tokens.len() {
        match tokens[index] {
            Token::Hour(_) | Token::Elapsed('h', _) => {
                follows_time = true;
                has_minute = false;
            }
            Token::Second(_) => follows_time = true,
            Token::Elapsed('m', _) => has_minute = true,
            Token::Month(length @ (1 | 2)) => {
                let next: Option<&Token> = tokens[index + 1..]
                    .iter()
                    .find(|token| !matches!(token, Token::Literal(_) | Token::HalfDay { .. }));
                let is_before_second: bool = matches!(next, Some(Token::Second(_)));
                let is_in_time: bool = follows_time || matches!(next, Some(Token::Fraction(_)));
                if is_before_second || (is_in_time && !has_minute) {
                    tokens[index] = Token::Minute(length);
                    has_minute = true;
                }
            }
            _ => {}
        }
    }
}

/// The days from 1 March of the year 0 to a real day of the 1900 calendar.
/// Counted from there, a leap day ends its year.
fn days_since_year_0(day: u64) -> u64 {
    const DAYS_TO_1900: u64 = 693_899;
    day + DAYS_TO_1900 + u64::from(day < 60)
}

/// Mark every elapsed time behind another date code.
///
/// Excel does not print the elapsed time there. It takes the second of the
/// minute, or the digits of the fraction it printed last, for a number of days
/// and counts from noon of that day: 2:03:07.2 under `s:[h]` is `7:184`, the
/// hours in 7.7 days. The code is of no use to anybody, but Excel for Windows
/// and for Mac agree on it.
fn find_misread_elapsed_times(tokens: &mut [Token]) {
    let mut before: Option<usize> = None;
    for token in tokens {
        match token {
            Token::Elapsed(unit, length) => {
                if let Some(fraction) = before {
                    *token = Token::MisreadElapsed {
                        unit: *unit,
                        length: *length,
                        fraction,
                    };
                }
            }
            Token::Fraction(digits) => before = Some(*digits),
            Token::Literal(_) => {}
            _ => before = Some(0),
        }
    }
}

/// A plain hour or second behind the elapsed one repeats it: 3.14 days are
/// `75 (75)` under `[h] (h)`.
fn repeat_elapsed_times(tokens: &mut [Token]) {
    let mut hours: bool = false;
    let mut seconds: bool = false;
    for token in tokens {
        match token {
            Token::Elapsed('h', _) => hours = true,
            Token::Elapsed('s', _) => seconds = true,
            Token::Hour(length) if hours => *token = Token::Elapsed('h', *length),
            Token::Second(length) if seconds => *token = Token::Elapsed('s', *length),
            _ => {}
        }
    }
}

/// Year, month, and day of the Islamic calendar, whose leap years follow a
/// cycle of thirty. Excel starts it after the 1900 calendar's false leap day.
fn hijri_date(day: u64) -> Option<(u32, u32, u32)> {
    if day <= 60 {
        return None;
    }
    let days: u64 = days_since_year_0(day) - HIJRI_EPOCH;
    let year: u64 = (30 * days + 10_646) / 10_631;
    let first_day: u64 = (year - 1) * 354 + (3 + 11 * year) / 30;
    let day_of_year: u64 = days - first_day;
    let month: u64 = (2 * day_of_year / 59).min(11);
    let day_of_month: u64 = day_of_year - (59 * month).div_ceil(2) + 1;
    Some((year as u32, month as u32 + 1, day_of_month as u32))
}

/// Year, month and day of a day in the 1900 calendar.
///
/// That calendar has a day 0, printed as 0 January 1900, and a 29 February
/// 1900 that never was.
fn calendar_date(day: u64) -> (u32, u32, u32) {
    match day {
        0 => return (1900, 1, 0),
        60 => return (1900, 2, 29),
        _ => {}
    }
    let days: u64 = days_since_year_0(day);
    let era: u64 = days / 146_097;
    let day_of_era: u64 = days % 146_097;
    let year_of_era: u64 =
        (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year: u64 = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month: u64 = (5 * day_of_year + 2) / 153;
    let day_of_month: u64 = day_of_year - (153 * month + 2) / 5 + 1;
    let month: u64 = if month < 10 { month + 3 } else { month - 9 };
    let year: u64 = year_of_era + era * 400 + u64::from(month <= 2);
    (year as u32, month as u32, day_of_month as u32)
}
