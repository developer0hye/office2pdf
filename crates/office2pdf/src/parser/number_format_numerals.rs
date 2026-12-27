//! The digits of other scripts: `[DBNum1]` and the first byte of a locale tag.
//!
//! Two controls change digits. The highest byte of `[$-3000401]` names a
//! script whose ten digits replace `0` to `9` one by one. `[DBNum1]` to
//! `[DBNum4]` select one of the East Asian forms of the tag's language; a
//! `General` number and the numbers of a date are then counted (`二十四`),
//! while digit placeholders still print one digit each (`二四`).
//!
//! Excel takes the language from the system when the code has no tag. The
//! output here must not depend on the machine, so an untagged `[DBNum1]`
//! changes nothing, as it does in an English Excel.

use super::Glyph;

const FULL_WIDTH: &str = "０１２３４５６７８９";

/// How the digits of one section print.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(super) struct Numerals {
    digits: Digits,
    counting: Option<&'static Counting>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
enum Digits {
    #[default]
    Ascii,
    /// Ten consecutive characters from this zero.
    From(char),
    /// The same for a script that has no zero of its own in use.
    FromExceptZero(char),
    Listed(&'static str),
}

/// One East Asian form: its digits and the names of the powers of ten.
#[derive(Debug, PartialEq, Eq)]
struct Counting {
    /// The digits in `General` and in dates.
    digits: &'static str,
    /// Ten, a hundred, a thousand.
    tens: [char; 3],
    /// Ten thousand and its next two powers.
    groups: [char; 3],
    /// Whether a one is spoken before ten, a hundred, and a thousand.
    counts_one: bool,
    /// Whether a gap between two digits is spoken as a zero.
    marks_gaps: bool,
    /// How the numbers of a date print.
    dates: DateNumbers,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum DateNumbers {
    /// `十五`
    Counted,
    /// `壹拾伍`
    CountedWithOne,
    /// `１５`
    DigitByDigit,
}

impl Numerals {
    pub(super) const ASCII: Self = Self {
        digits: Digits::Ascii,
        counting: None,
    };

    pub(super) fn new(locale: Option<u32>, form: u8) -> Self {
        let Some(tag) = locale else {
            return Self::ASCII;
        };
        let counting: Option<&Counting> = match tag >> 24 {
            // The scripts of the tag that count are the forms of `DBNum`.
            shape @ 0x1b..=0x1d => JAPANESE.get(shape as usize - 0x1b),
            shape @ 0x1e..=0x20 => SIMPLIFIED.get(shape as usize - 0x1e),
            shape @ 0x21..=0x23 => TRADITIONAL.get(shape as usize - 0x21),
            _ => Counting::find(tag & 0xffff, form),
        };
        if let Some(counting) = counting {
            return Self {
                digits: Digits::Listed(counting.digits),
                counting: Some(counting),
            };
        }
        let digits: Digits = match (tag >> 24) as u8 {
            0x02 => Digits::From('\u{0660}'),
            0x03 => Digits::From('\u{06f0}'),
            0x04 => Digits::From('\u{0966}'),
            0x05 => Digits::From('\u{09e6}'),
            0x06 => Digits::From('\u{0a66}'),
            0x07 => Digits::From('\u{0ae6}'),
            0x08 => Digits::From('\u{0b66}'),
            0x09 => Digits::FromExceptZero('\u{0be6}'),
            0x0a => Digits::From('\u{0c66}'),
            0x0b => Digits::From('\u{0ce6}'),
            0x0c => Digits::From('\u{0d66}'),
            0x0d => Digits::From('\u{0e50}'),
            0x0e => Digits::From('\u{0ed0}'),
            0x0f => Digits::From('\u{0f20}'),
            0x10 => Digits::From('\u{1040}'),
            // Ethiopic starts at its one; the character before it is a mark.
            0x11 => Digits::FromExceptZero('\u{1368}'),
            0x12 => Digits::From('\u{17e0}'),
            0x13 => Digits::From('\u{1810}'),
            _ => Digits::Ascii,
        };
        Self {
            digits,
            counting: None,
        }
    }

    /// Whether a `General` number is counted and not set in digits.
    pub(super) fn counts(self) -> bool {
        self.counting.is_some()
    }

    pub(super) fn digit(self, digit: u8) -> char {
        let shifted = |zero: char| {
            char::from_u32(u32::from(zero) + u32::from(digit)).unwrap_or(ascii_digit(digit))
        };
        match self.digits {
            Digits::Ascii => ascii_digit(digit),
            Digits::From(zero) => shifted(zero),
            Digits::FromExceptZero(_) if digit == 0 => '0',
            Digits::FromExceptZero(zero) => shifted(zero),
            Digits::Listed(digits) => digits
                .chars()
                .nth(usize::from(digit))
                .unwrap_or(ascii_digit(digit)),
        }
    }

    /// A number of a date, `width` digits wide at least.
    pub(super) fn date_number(self, number: u32, width: usize) -> Vec<Glyph> {
        let counting: Option<&Counting> = self
            .counting
            .filter(|counting| counting.dates != DateNumbers::DigitByDigit);
        let Some(counting) = counting else {
            return digits_of(number, width);
        };
        let zero = Glyph::Char(counting.digit(0));
        if number == 0 {
            return vec![zero; width.max(1)];
        }
        let ones: bool = counting.dates == DateNumbers::CountedWithOne;
        let mut glyphs: Vec<Glyph> = Vec::new();
        if width == 2 && number < 10 {
            glyphs.push(zero);
        }
        let digits: Vec<u8> = decimal_digits(number);
        glyphs.extend(
            counting
                .group(&digits, ones, false)
                .chars()
                .map(Glyph::Char),
        );
        glyphs
    }

    /// The digits of a whole number and its decimals as `General` counts them.
    pub(super) fn count(self, integer: &[u8], decimals: &[u8]) -> Vec<Glyph> {
        let Some(counting) = self.counting else {
            return Vec::new();
        };
        let mut glyphs: Vec<Glyph> = counting.count(integer).chars().map(Glyph::Char).collect();
        if !decimals.is_empty() {
            glyphs.push(Glyph::Char('.'));
            glyphs.extend(
                decimals
                    .iter()
                    .map(|digit| Glyph::Char(counting.digit(*digit))),
            );
        }
        glyphs
    }
}

/// `number` in digits, filled with zeros up to `width`.
pub(super) fn digits_of(number: u32, width: usize) -> Vec<Glyph> {
    let digits: Vec<u8> = decimal_digits(number);
    std::iter::repeat_n(0, width.saturating_sub(digits.len()))
        .chain(digits.iter().copied())
        .map(Glyph::Digit)
        .collect()
}

fn decimal_digits(number: u32) -> Vec<u8> {
    number.to_string().bytes().map(|byte| byte - b'0').collect()
}

fn ascii_digit(digit: u8) -> char {
    char::from(b'0' + digit)
}

impl Counting {
    /// The form of `[DBNum<form>]` in the language of a locale identifier.
    fn find(locale: u32, form: u8) -> Option<&'static Self> {
        let forms: &'static [Self] = match locale {
            0x0404 | 0x0c04 | 0x1404 => &TRADITIONAL,
            0x0411 | 0x0011 => &JAPANESE,
            0x0412 | 0x0012 => &KOREAN,
            _ if locale & 0x03ff == 0x04 => &SIMPLIFIED,
            _ => return None,
        };
        forms.get(usize::from(form).checked_sub(1)?)
    }

    fn digit(&self, digit: u8) -> char {
        self.digits
            .chars()
            .nth(usize::from(digit))
            .unwrap_or(ascii_digit(digit))
    }

    fn count(&self, integer: &[u8]) -> String {
        let significant: &[u8] = &integer[integer
            .iter()
            .position(|digit| *digit != 0)
            .unwrap_or(integer.len())..];
        if significant.is_empty() {
            return self.digit(0).to_string();
        }
        let mut text: String = String::new();
        let mut index: usize = 0;
        // The last power that has a name counts everything above it, and its
        // number is too long to be counted itself.
        if significant.len() > 16 {
            index = significant.len() - 12;
            text.extend(significant[..index].iter().map(|digit| self.digit(*digit)));
            text.push(self.groups[2]);
        }
        while index < significant.len() {
            let rest: usize = significant.len() - index;
            let power: usize = (rest - 1) / 4;
            let group: &[u8] = &significant[index..index + (rest - 1) % 4 + 1];
            index += group.len();
            if group.iter().all(|digit| *digit == 0) {
                continue;
            }
            if self.marks_gaps && !text.is_empty() && group[0] == 0 {
                text.push(self.digit(0));
            }
            text.push_str(&self.group(group, self.counts_one, self.marks_gaps));
            if let Some(name) = power.checked_sub(1) {
                text.push(self.groups[name]);
            }
        }
        text
    }

    /// One group of up to four digits.
    fn group(&self, digits: &[u8], counts_one: bool, marks_gaps: bool) -> String {
        let mut text: String = String::new();
        let mut is_after_gap: bool = false;
        for (index, digit) in digits.iter().enumerate() {
            if *digit == 0 {
                is_after_gap = !text.is_empty();
                continue;
            }
            if is_after_gap && marks_gaps {
                text.push(self.digit(0));
            }
            is_after_gap = false;
            let power: usize = digits.len() - 1 - index;
            if *digit != 1 || counts_one || power == 0 {
                text.push(self.digit(*digit));
            }
            if let Some(name) = power.checked_sub(1) {
                text.push(self.tens[name]);
            }
        }
        text
    }
}

static SIMPLIFIED: [Counting; 3] = [
    Counting {
        digits: "○一二三四五六七八九",
        tens: ['十', '百', '千'],
        groups: ['万', '亿', '兆'],
        counts_one: true,
        marks_gaps: true,
        dates: DateNumbers::Counted,
    },
    Counting {
        digits: "零壹贰叁肆伍陆柒捌玖",
        tens: ['拾', '佰', '仟'],
        groups: ['万', '亿', '兆'],
        counts_one: true,
        marks_gaps: true,
        dates: DateNumbers::CountedWithOne,
    },
    Counting {
        digits: FULL_WIDTH,
        tens: ['十', '百', '千'],
        groups: ['万', '亿', '兆'],
        counts_one: true,
        marks_gaps: true,
        dates: DateNumbers::DigitByDigit,
    },
];

static TRADITIONAL: [Counting; 3] = [
    Counting {
        digits: "○一二三四五六七八九",
        tens: ['十', '百', '千'],
        groups: ['萬', '億', '兆'],
        counts_one: true,
        marks_gaps: true,
        dates: DateNumbers::Counted,
    },
    Counting {
        digits: "零壹貳參肆伍陸柒捌玖",
        tens: ['拾', '佰', '仟'],
        groups: ['萬', '億', '兆'],
        counts_one: true,
        marks_gaps: true,
        dates: DateNumbers::CountedWithOne,
    },
    Counting {
        digits: FULL_WIDTH,
        tens: ['十', '百', '千'],
        groups: ['萬', '億', '兆'],
        counts_one: true,
        marks_gaps: true,
        dates: DateNumbers::DigitByDigit,
    },
];

static JAPANESE: [Counting; 3] = [
    Counting {
        digits: "〇一二三四五六七八九",
        tens: ['十', '百', '千'],
        groups: ['万', '億', '兆'],
        counts_one: false,
        marks_gaps: false,
        dates: DateNumbers::Counted,
    },
    Counting {
        digits: "〇壱弐参四伍六七八九",
        tens: ['拾', '百', '阡'],
        groups: ['萬', '億', '兆'],
        counts_one: true,
        marks_gaps: false,
        dates: DateNumbers::CountedWithOne,
    },
    Counting {
        digits: FULL_WIDTH,
        tens: ['十', '百', '千'],
        groups: ['万', '億', '兆'],
        counts_one: false,
        marks_gaps: false,
        dates: DateNumbers::DigitByDigit,
    },
];

static KOREAN: [Counting; 4] = [
    Counting {
        digits: "０一二三四五六七八九",
        tens: ['十', '百', '千'],
        groups: ['万', '億', '兆'],
        counts_one: true,
        marks_gaps: false,
        dates: DateNumbers::Counted,
    },
    Counting {
        digits: "零壹貳參四伍六七八九",
        tens: ['拾', '百', '阡'],
        groups: ['萬', '億', '兆'],
        counts_one: true,
        marks_gaps: false,
        dates: DateNumbers::CountedWithOne,
    },
    Counting {
        digits: FULL_WIDTH,
        tens: ['十', '百', '千'],
        groups: ['万', '億', '兆'],
        counts_one: false,
        marks_gaps: false,
        dates: DateNumbers::DigitByDigit,
    },
    Counting {
        digits: "영일이삼사오육칠팔구",
        tens: ['십', '백', '천'],
        groups: ['만', '억', '조'],
        counts_one: true,
        marks_gaps: false,
        dates: DateNumbers::Counted,
    },
];
