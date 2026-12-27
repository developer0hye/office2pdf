//! Digit placeholders, fractions, exponents, and `General`.
//!
//! Excel keeps fifteen significant digits of a number and rounds on them, half
//! away from zero: `1.005` under `0.00` is `1.01` although the binary number
//! lies below the tie. So the digits are taken in decimal once, and nothing
//! after that goes back to binary arithmetic.

use super::numerals::Numerals;
use super::{Body, Glyph, Lexeme, Literal, Refused};

/// Significant digits that Excel keeps of a number.
const SIGNIFICANT_DIGITS: usize = 15;

/// Decimals of a mantissa under `General`.
const GENERAL_MANTISSA_DECIMALS: usize = 5;

/// A number of at least zero in decimal digits: `0.` followed by `digits`,
/// times ten to the power of `point`. No digits stand for zero.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Decimal {
    digits: Vec<u8>,
    point: i32,
}

impl Decimal {
    fn new(magnitude: f64) -> Self {
        let text: String = format!("{magnitude:.*e}", SIGNIFICANT_DIGITS - 1);
        let (mantissa, exponent) = text.split_once('e').unwrap_or((&text, "0"));
        let mut decimal = Self {
            digits: mantissa
                .bytes()
                .filter(u8::is_ascii_digit)
                .map(|byte| byte - b'0')
                .collect(),
            point: exponent.parse::<i32>().unwrap_or_default() + 1,
        };
        decimal.trim();
        decimal
    }

    fn trim(&mut self) {
        while self.digits.last() == Some(&0) {
            self.digits.pop();
        }
        if self.digits.is_empty() {
            self.point = 0;
        }
    }

    fn is_zero(&self) -> bool {
        self.digits.is_empty()
    }

    fn times_power_of_ten(mut self, power: i32) -> Self {
        if !self.is_zero() {
            self.point += power;
        }
        self
    }

    /// Round half up to `decimals` digits behind the point.
    fn rounded(mut self, decimals: usize) -> Self {
        let kept: i32 = self.point + decimals as i32;
        if kept < 0 {
            self.digits.clear();
        } else if (kept as usize) < self.digits.len() {
            let carries: bool = self.digits[kept as usize] >= 5;
            self.digits.truncate(kept as usize);
            if carries {
                match self.digits.iter().rposition(|digit| *digit != 9) {
                    Some(index) => {
                        self.digits.truncate(index + 1);
                        self.digits[index] += 1;
                    }
                    None => {
                        self.digits = vec![1];
                        self.point += 1;
                    }
                }
            }
        }
        self.trim();
        self
    }

    /// Digits before the point.
    fn integer_digits(&self) -> usize {
        self.point.max(0) as usize
    }

    /// Digits behind the point.
    fn decimal_digits(&self) -> usize {
        (self.digits.len() as i32 - self.point).max(0) as usize
    }

    /// The digit of ten to the power of `place`.
    fn digit(&self, place: i32) -> u8 {
        usize::try_from(self.point - 1 - place)
            .ok()
            .and_then(|index| self.digits.get(index))
            .copied()
            .unwrap_or(0)
    }

    fn integer(&self) -> Vec<u8> {
        (0..self.integer_digits())
            .rev()
            .map(|place| self.digit(place as i32))
            .collect()
    }

    fn decimals(&self) -> Vec<u8> {
        (1..=self.decimal_digits())
            .map(|place| self.digit(-(place as i32)))
            .collect()
    }

    fn whole(&self) -> Self {
        let mut whole: Self = self.clone();
        whole.digits.truncate(self.integer_digits());
        whole.trim();
        whole
    }

    fn plus_one(self) -> Self {
        let mut digits: Vec<u8> = self.integer();
        match digits.iter().rposition(|digit| *digit != 9) {
            Some(index) => {
                digits[index] += 1;
                digits[index + 1..].fill(0);
            }
            None => {
                digits.fill(0);
                digits.insert(0, 1);
            }
        }
        let mut sum = Self {
            point: digits.len() as i32,
            digits,
        };
        sum.trim();
        sum
    }
}

/// What a digit placeholder prints where the number has no digit.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Slot {
    /// `0`
    Zero,
    /// `?`
    Space,
    /// `#`
    Nothing,
}

impl Slot {
    /// A `?` without a digit keeps the width of one.
    const BLANK: Glyph = Glyph::Skip('0');

    fn new(code: char) -> Option<Self> {
        match code {
            '0' => Some(Self::Zero),
            '?' => Some(Self::Space),
            '#' => Some(Self::Nothing),
            _ => None,
        }
    }

    fn empty(self) -> Option<Glyph> {
        match self {
            Self::Zero => Some(Glyph::Digit(0)),
            Self::Space => Some(Self::BLANK),
            Self::Nothing => None,
        }
    }
}

/// A placeholder or something that prints as it is.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Item {
    Slot(Slot),
    Literal(Literal),
}

fn count_slots(items: &[Item]) -> usize {
    items
        .iter()
        .filter(|item| matches!(item, Item::Slot(_)))
        .count()
}

/// `#,##0.00`: a number without an exponent or a fraction bar.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct NumberPattern {
    integer: Vec<Item>,
    /// What follows the decimal point, or `None` without one.
    decimals: Option<Vec<Item>>,
    groups: bool,
    /// The power of ten that `%` and the commas behind the digits stand for.
    power: i32,
}

impl NumberPattern {
    fn parse(lexemes: &[Lexeme]) -> Result<Self, Refused> {
        let mut pattern = Self {
            integer: Vec::with_capacity(lexemes.len()),
            decimals: None,
            groups: false,
            power: 0,
        };
        let is_slot = |lexeme: &Lexeme| matches!(lexeme, Lexeme::Code('0' | '#' | '?'));
        // A comma belongs to the digits only when it touches them.
        let mut touches_digits: bool = false;
        for (index, lexeme) in lexemes.iter().enumerate() {
            let rest: &[Lexeme] = &lexemes[index + 1..];
            let item: Item = match *lexeme {
                Lexeme::Code('.') if pattern.decimals.is_none() => {
                    pattern.decimals = Some(Vec::new());
                    touches_digits = true;
                    continue;
                }
                Lexeme::Code(',') if touches_digits => {
                    let part: &[Lexeme] = match pattern.decimals {
                        Some(_) => rest,
                        None => {
                            let end: usize = rest
                                .iter()
                                .position(|next| *next == Lexeme::Code('.'))
                                .unwrap_or(rest.len());
                            &rest[..end]
                        }
                    };
                    if !part.iter().any(is_slot) {
                        pattern.power -= 3;
                    } else if pattern.decimals.is_none() && rest.first().is_some_and(is_slot) {
                        pattern.groups = true;
                    }
                    continue;
                }
                Lexeme::Code(code) => {
                    let slot: Option<Slot> = Slot::new(code);
                    touches_digits = slot.is_some();
                    if code == '%' {
                        pattern.power += 2;
                    }
                    slot.map_or(Item::Literal(Literal::Char(code)), Item::Slot)
                }
                Lexeme::Literal(literal) => {
                    touches_digits = false;
                    Item::Literal(literal)
                }
                Lexeme::Elapsed(..) => return Err(Refused),
            };
            pattern
                .decimals
                .as_mut()
                .unwrap_or(&mut pattern.integer)
                .push(item);
        }
        Ok(pattern)
    }

    pub(super) fn render(&self, magnitude: f64, is_negative: bool) -> Vec<Glyph> {
        let places: usize = self.decimals.as_deref().map_or(0, count_slots);
        let number: Decimal = Decimal::new(magnitude)
            .times_power_of_ten(self.power)
            .rounded(places);
        self.render_digits(&number, is_negative && !number.is_zero())
    }

    fn render_digits(&self, number: &Decimal, is_negative: bool) -> Vec<Glyph> {
        let mut glyphs: Vec<Glyph> = Vec::with_capacity(self.integer.len() + 8);
        if is_negative {
            glyphs.push(Glyph::Char('-'));
        }
        push_integer(
            &mut glyphs,
            &self.integer,
            number,
            self.groups,
            self.decimals.is_some(),
        );
        if let Some(decimals) = &self.decimals {
            glyphs.push(Glyph::Char('.'));
            push_decimals(&mut glyphs, decimals, number);
        }
        glyphs
    }
}

/// Print the digits before the point from the right, so that each placeholder
/// takes one and the leftmost takes all that are left.
fn push_integer(
    glyphs: &mut Vec<Glyph>,
    items: &[Item],
    number: &Decimal,
    groups: bool,
    has_point: bool,
) {
    let length: usize = number.integer_digits();
    let mut remaining: usize = count_slots(items);
    let mut place: usize = 0;
    let mut reversed: Vec<Glyph> = Vec::with_capacity(items.len() + length);
    let push_digit = |reversed: &mut Vec<Glyph>, place: usize, slot: Slot| {
        let own: Option<Glyph> = if place < length {
            Some(Glyph::Digit(number.digit(place as i32)))
        } else {
            slot.empty()
        };
        let Some(own) = own else {
            return;
        };
        if groups && place > 0 && place.is_multiple_of(3) {
            // A comma without a digit before it is as empty as that digit.
            reversed.push(match own {
                Glyph::Digit(_) => Glyph::Char(','),
                _ => Glyph::Skip(','),
            });
        }
        reversed.push(own);
    };
    // `.00` has no place for the digits before the point and prints them.
    if remaining == 0 && has_point {
        for place in 0..length {
            push_digit(&mut reversed, place, Slot::Nothing);
        }
    }
    for item in items.iter().rev() {
        match item {
            Item::Literal(literal) => reversed.push((*literal).into()),
            Item::Slot(slot) => {
                remaining -= 1;
                push_digit(&mut reversed, place, *slot);
                place += 1;
                if remaining == 0 {
                    for place in place..length {
                        push_digit(&mut reversed, place, *slot);
                    }
                }
            }
        }
    }
    glyphs.extend(reversed.into_iter().rev());
}

fn push_decimals(glyphs: &mut Vec<Glyph>, items: &[Item], number: &Decimal) {
    let length: usize = number.decimal_digits();
    let mut place: usize = 0;
    for item in items {
        match item {
            Item::Literal(literal) => glyphs.push((*literal).into()),
            Item::Slot(slot) => {
                place += 1;
                if place <= length {
                    glyphs.push(Glyph::Digit(number.digit(-(place as i32))));
                } else {
                    glyphs.extend(slot.empty());
                }
            }
        }
    }
}

/// `0.00E+00`: a mantissa and an exponent that steps by as many powers of ten
/// as the mantissa has places before its point.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Scientific {
    mantissa: NumberPattern,
    /// `E+` prints the sign of every exponent, `E-` only a minus.
    shows_plus: bool,
    /// What stands before the sign of the exponent.
    exponent_prefix: Vec<Literal>,
    exponent: Vec<Item>,
}

impl Scientific {
    pub(super) fn render(&self, magnitude: f64, is_negative: bool) -> Vec<Glyph> {
        let number: Decimal = Decimal::new(magnitude).times_power_of_ten(self.mantissa.power);
        let places: i32 = count_slots(&self.mantissa.integer) as i32;
        let period: i32 = places.max(1);
        // Without a place before the point the mantissa starts behind it.
        let shift: i32 = i32::from(places > 0);
        let decimals: usize = self.mantissa.decimals.as_deref().map_or(0, count_slots);
        let mut exponent: i32 = 0;
        let mut mantissa: Decimal = number.clone();
        if !number.is_zero() {
            exponent = (number.point - shift).div_euclid(period) * period;
            mantissa = number
                .clone()
                .times_power_of_ten(-exponent)
                .rounded(decimals);
            // 999.96 rounds up to 1000.0, which has a digit too many.
            if mantissa.point > places.max(1) - 1 + shift {
                exponent += period;
                mantissa = number.times_power_of_ten(-exponent).rounded(decimals);
            }
        }
        let is_negative: bool = is_negative && !mantissa.is_zero();
        let mut glyphs: Vec<Glyph> = if mantissa.is_zero() {
            // Zero fills every place before the point.
            let mut filled: NumberPattern = self.mantissa.clone();
            for item in &mut filled.integer {
                if let Item::Slot(slot) = item {
                    *slot = Slot::Zero;
                }
            }
            filled.render_digits(&mantissa, is_negative)
        } else {
            self.mantissa.render_digits(&mantissa, is_negative)
        };
        glyphs.push(Glyph::Char('E'));
        glyphs.extend(self.exponent_prefix.iter().copied().map(Glyph::from));
        if exponent < 0 {
            glyphs.push(Glyph::Char('-'));
        } else if self.shows_plus {
            glyphs.push(Glyph::Char('+'));
        }
        let power: Decimal = Decimal::new(f64::from(exponent.abs()));
        if power.is_zero() {
            glyphs.extend(self.exponent.iter().map(|item| match item {
                Item::Slot(_) => Glyph::Digit(0),
                Item::Literal(literal) => (*literal).into(),
            }));
        } else {
            push_integer(&mut glyphs, &self.exponent, &power, false, false);
        }
        glyphs
    }
}

/// `# ?/?`: a whole number and the nearest fraction with a short denominator.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Fraction {
    /// The whole number, or `None` when the fraction holds all of the value.
    whole: Option<NumberPattern>,
    /// What stands between the whole number and the numerator.
    gap: Vec<Literal>,
    numerator: Vec<Slot>,
    /// The bar with the literals around it: ` / ` in `# ? / ?`.
    bar: Vec<Literal>,
    denominator: Denominator,
    trailing: Vec<Literal>,
    power: i32,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum Denominator {
    /// Placeholders: the best denominator with as many digits.
    Slots(Vec<Slot>),
    /// `?/16`
    Fixed(u32),
}

impl Fraction {
    fn parse(lexemes: &[Lexeme], bar: usize) -> Result<Self, Refused> {
        let literal = |lexeme: &Lexeme| match *lexeme {
            Lexeme::Code('0' | '#' | '?' | '.') | Lexeme::Elapsed(..) => Err(Refused),
            Lexeme::Code(code) => Ok(Literal::Char(code)),
            Lexeme::Literal(literal) => Ok(literal),
        };
        let power: i32 = 2 * lexemes
            .iter()
            .filter(|lexeme| **lexeme == Lexeme::Code('%'))
            .count() as i32;

        let slot = |lexeme: &Lexeme| match lexeme {
            Lexeme::Code(code) => Slot::new(*code),
            _ => None,
        };
        // From the right: the numerator, the gap, and the whole number.
        let numerator_end: usize = lexemes[..bar]
            .iter()
            .rposition(|lexeme| slot(lexeme).is_some())
            .map_or(bar, |index| index + 1);
        let denominator_start: usize = lexemes[bar + 1..]
            .iter()
            .position(|lexeme| matches!(lexeme, Lexeme::Code('0'..='9' | '#' | '?')))
            .ok_or(Refused)?
            + bar
            + 1;
        let before: &[Lexeme] = &lexemes[..numerator_end];
        let after: &[Lexeme] = &lexemes[denominator_start..];
        let bar: Vec<Literal> = lexemes[numerator_end..denominator_start]
            .iter()
            .map(literal)
            .collect::<Result<_, _>>()?;
        let numerator_start: usize = before
            .iter()
            .rposition(|lexeme| slot(lexeme).is_none())
            .map_or(0, |index| index + 1);
        let numerator: Vec<Slot> = before[numerator_start..].iter().filter_map(slot).collect();
        let gap_start: Option<usize> = before[..numerator_start]
            .iter()
            .rposition(|lexeme| slot(lexeme).is_some())
            .map(|index| index + 1);
        let gap: Vec<Literal> = before[gap_start.unwrap_or(0)..numerator_start]
            .iter()
            .map(literal)
            .collect::<Result<_, _>>()?;
        let whole: Option<NumberPattern> = gap_start
            .map(|end| NumberPattern::parse(&before[..end]))
            .transpose()?;
        if whole.as_ref().is_some_and(|whole| whole.decimals.is_some()) {
            return Err(Refused);
        }

        let codes: Vec<char> = after
            .iter()
            .map_while(|lexeme| match lexeme {
                Lexeme::Code(code @ ('0'..='9' | '#' | '?')) => Some(*code),
                _ => None,
            })
            .collect();
        let length: usize = codes.len();
        let denominator: Denominator = if codes.iter().any(|code| matches!(code, '1'..='9')) {
            let digits: String = codes.iter().collect();
            Denominator::Fixed(digits.parse().map_err(|_| Refused)?)
        } else if codes.is_empty() {
            return Err(Refused);
        } else {
            Denominator::Slots(codes.into_iter().filter_map(Slot::new).collect())
        };
        let trailing: Vec<Literal> = after[length..]
            .iter()
            .map(literal)
            .collect::<Result<_, _>>()?;
        Ok(Self {
            whole,
            gap,
            numerator,
            bar,
            denominator,
            trailing,
            power,
        })
    }

    pub(super) fn render(&self, magnitude: f64, is_negative: bool) -> Vec<Glyph> {
        let number: Decimal = Decimal::new(magnitude).times_power_of_ten(self.power);
        let mut whole: Decimal = number.whole();
        // Excel divides the binary number, whose rounding error shows: 0.3 of
        // 1234.3 is a little less than 0.3.
        let scaled: f64 = magnitude * 10f64.powi(self.power);
        let part: f64 = match self.whole {
            Some(_) => scaled - scaled.floor(),
            None => scaled,
        };
        let (mut numerator, denominator) = match &self.denominator {
            Denominator::Fixed(denominator) => (
                (part * f64::from(*denominator) + 0.5).floor() as u64,
                u64::from(*denominator),
            ),
            Denominator::Slots(slots) => {
                let limit: u64 = 10u64.saturating_pow(slots.len().min(18) as u32) - 1;
                nearest_fraction(part, limit)
            }
        };
        if self.whole.is_some() && numerator == denominator {
            whole = whole.plus_one();
            numerator = 0;
        }

        let mut glyphs: Vec<Glyph> = Vec::new();
        let is_nothing: bool = numerator == 0 && self.whole.is_none();
        if is_negative && !is_nothing {
            glyphs.push(Glyph::Char('-'));
        }
        if let Some(pattern) = &self.whole {
            let has_fraction: bool = numerator != 0 || self.numerator.contains(&Slot::Zero);
            let start: usize = glyphs.len();
            let mut items: Vec<Item> = pattern.integer.clone();
            // The cell of a zero is never empty, not even under `#`, unless
            // the fraction shows the zero.
            if whole.is_zero()
                && numerator == 0
                && (!has_fraction || last_slot(&items) == Some(Slot::Space))
            {
                fill_last_slot(&mut items);
            }
            push_integer(&mut glyphs, &items, &whole, pattern.groups, false);
            if !has_fraction {
                self.push_empty_fraction(&mut glyphs, &pattern.integer);
                glyphs.extend(self.trailing.iter().copied().map(Glyph::from));
                return glyphs;
            }
            // Without a whole number the gap goes too, or stays empty where
            // the numbers of a column are lined up.
            let has_whole: bool = glyphs[start..]
                .iter()
                .any(|glyph| matches!(glyph, Glyph::Digit(_)));
            if has_whole {
                glyphs.extend(self.gap.iter().copied().map(Glyph::from));
            } else if self.numerator.contains(&Slot::Space)
                || pattern.integer.contains(&Item::Slot(Slot::Space))
            {
                glyphs.extend(self.gap.iter().map(blank));
            }
        } else {
            glyphs.extend(self.gap.iter().copied().map(Glyph::from));
        }

        let mut numerator_items: Vec<Item> =
            self.numerator.iter().copied().map(Item::Slot).collect();
        if numerator == 0 {
            fill_last_slot(&mut numerator_items);
        }
        push_whole_number(&mut glyphs, &numerator_items, numerator);
        glyphs.extend(self.bar.iter().copied().map(Glyph::from));
        match &self.denominator {
            Denominator::Fixed(denominator) => {
                push_whole_number(
                    &mut glyphs,
                    &[Item::Slot(Slot::Zero)],
                    (*denominator).into(),
                );
            }
            Denominator::Slots(slots) => {
                let length: usize = denominator.to_string().len();
                let empty: usize = slots.len().saturating_sub(length);
                let zeros: usize = slots[..empty]
                    .iter()
                    .filter(|slot| **slot == Slot::Zero)
                    .count();
                glyphs.extend(std::iter::repeat_n(Glyph::Digit(0), zeros));
                push_whole_number(&mut glyphs, &[Item::Slot(Slot::Zero)], denominator);
                let spaces: usize = slots[..empty]
                    .iter()
                    .filter(|slot| **slot == Slot::Space)
                    .count();
                glyphs.extend(std::iter::repeat_n(Slot::BLANK, spaces));
            }
        }
        glyphs.extend(self.trailing.iter().copied().map(Glyph::from));
        glyphs
    }

    /// Keep the width of the fraction that a whole number has not, if a `?`
    /// asks to line the numbers of a column up.
    fn push_empty_fraction(&self, glyphs: &mut Vec<Glyph>, whole: &[Item]) {
        let (denominator, is_lined_up): (usize, bool) = match &self.denominator {
            Denominator::Slots(slots) => (slots.len(), slots.contains(&Slot::Space)),
            Denominator::Fixed(denominator) => (denominator.to_string().len(), false),
        };
        if !is_lined_up
            && !self.numerator.contains(&Slot::Space)
            && !whole.contains(&Item::Slot(Slot::Space))
        {
            return;
        }
        glyphs.extend(self.gap.iter().map(blank));
        glyphs.extend(std::iter::repeat_n(Slot::BLANK, self.numerator.len()));
        glyphs.extend(self.bar.iter().map(blank));
        glyphs.extend(std::iter::repeat_n(Slot::BLANK, denominator));
    }
}

/// The width of a literal without its character.
fn blank(literal: &Literal) -> Glyph {
    match *literal {
        Literal::Char(character) => Glyph::Skip(character),
        other => other.into(),
    }
}

fn last_slot(items: &[Item]) -> Option<Slot> {
    items.iter().rev().find_map(|item| match item {
        Item::Slot(slot) => Some(*slot),
        Item::Literal(_) => None,
    })
}

/// Let the units of a number print a zero whatever their placeholder is.
fn fill_last_slot(items: &mut [Item]) {
    if let Some(last) = items.iter_mut().rfind(|item| matches!(item, Item::Slot(_))) {
        *last = Item::Slot(Slot::Zero);
    }
}

fn push_whole_number(glyphs: &mut Vec<Glyph>, items: &[Item], number: u64) {
    let mut decimal = Decimal {
        digits: number.to_string().bytes().map(|byte| byte - b'0').collect(),
        point: 0,
    };
    decimal.point = decimal.digits.len() as i32;
    if number == 0 {
        decimal.digits.clear();
    }
    decimal.trim();
    push_integer(glyphs, items, &decimal, false, false);
}

/// The last convergent of the continued fraction of `value` whose denominator
/// does not pass `limit`.
///
/// This is not always the nearest fraction. Excel prints 2/7 for 0.3 under
/// `?/?`, where 1/3 is as short and 2/7 comes out of the rounding error of the
/// binary number, so the steps have to be taken in binary as Excel does.
fn nearest_fraction(value: f64, limit: u64) -> (u64, u64) {
    let (mut numerator, mut denominator) = (1u64, 0u64);
    let (mut last_numerator, mut last_denominator) = (0u64, 1u64);
    let mut rest: f64 = value;
    loop {
        let whole: f64 = rest.floor();
        let step = |current: u64, last: u64| (whole as u64).checked_mul(current)?.checked_add(last);
        let (Some(next_numerator), Some(next_denominator)) = (
            step(numerator, last_numerator),
            step(denominator, last_denominator),
        ) else {
            break;
        };
        if next_denominator > limit {
            break;
        }
        (last_numerator, last_denominator) = (numerator, denominator);
        (numerator, denominator) = (next_numerator, next_denominator);
        let remainder: f64 = rest - whole;
        // A percentage of the largest numbers overflows to a remainder that is
        // no number and never comes to an end.
        if remainder == 0.0 || remainder.is_nan() {
            break;
        }
        rest = 1.0 / remainder;
    }
    (numerator, denominator.max(1))
}

/// Read a section with digit placeholders, `.` or `%`.
pub(super) fn parse(lexemes: &[Lexeme]) -> Result<Body, Refused> {
    let is_slot = |lexeme: &Lexeme| matches!(lexeme, Lexeme::Code('0' | '#' | '?'));
    let exponent: Option<usize> = lexemes
        .iter()
        .position(|lexeme| *lexeme == Lexeme::Code('E'));
    if let Some(mark) = exponent {
        let shows_plus: bool = match lexemes.get(mark + 1) {
            Some(Lexeme::Code('+')) => true,
            Some(Lexeme::Code('-')) => false,
            _ => return Err(Refused),
        };
        let exponent: &[Lexeme] = &lexemes[mark + 2..];
        let first_slot: usize = exponent.iter().position(is_slot).ok_or(Refused)?;
        let exponent_prefix: Vec<Literal> = exponent[..first_slot]
            .iter()
            .map(|lexeme| match lexeme {
                Lexeme::Literal(literal) => Ok(*literal),
                Lexeme::Code('.' | '%' | 'E') | Lexeme::Elapsed(..) => Err(Refused),
                Lexeme::Code(code) => Ok(Literal::Char(*code)),
            })
            .collect::<Result<_, _>>()?;
        let exponent: Vec<Item> = exponent[first_slot..]
            .iter()
            .map(|lexeme| match *lexeme {
                Lexeme::Code(code) => Slot::new(code)
                    .map(Item::Slot)
                    .or((!matches!(code, '.' | '%' | 'E'))
                        .then_some(Item::Literal(Literal::Char(code))))
                    .ok_or(Refused),
                Lexeme::Literal(literal) => Ok(Item::Literal(literal)),
                Lexeme::Elapsed(..) => Err(Refused),
            })
            .collect::<Result<_, _>>()?;
        let mantissa: &[Lexeme] = &lexemes[..mark];
        if !mantissa.iter().any(is_slot) || mantissa.contains(&Lexeme::Code('%')) {
            return Err(Refused);
        }
        return Ok(Body::Scientific(Scientific {
            mantissa: NumberPattern::parse(mantissa)?,
            shows_plus,
            exponent_prefix,
            exponent,
        }));
    }
    let bar: Option<usize> = lexemes
        .iter()
        .position(|lexeme| *lexeme == Lexeme::Code('/'));
    if let Some(bar) = bar
        && lexemes[..bar].iter().any(is_slot)
        && let Ok(fraction) = Fraction::parse(lexemes, bar)
    {
        return Ok(Body::Fraction(fraction));
    }
    NumberPattern::parse(lexemes).map(Body::Number)
}

/// `General`, alone or between literals.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct General {
    leading: Vec<Literal>,
    trailing: Vec<Literal>,
}

impl General {
    pub(super) const fn plain() -> Self {
        Self {
            leading: Vec::new(),
            trailing: Vec::new(),
        }
    }

    /// Whether nothing but the number prints.
    pub(super) fn is_plain(&self) -> bool {
        self.leading.is_empty() && self.trailing.is_empty()
    }

    /// Read a section that holds the word `General`, in any case.
    pub(super) fn parse(lexemes: &[Lexeme]) -> Option<Self> {
        const NAME: &str = "general";
        let start: usize = lexemes.windows(NAME.len()).position(|window| {
            window.iter().zip(NAME.chars()).all(|(lexeme, name)| {
                matches!(lexeme, Lexeme::Code(code) if code.eq_ignore_ascii_case(&name))
            })
        })?;
        let literals = |lexemes: &[Lexeme]| -> Vec<Literal> {
            lexemes
                .iter()
                .map(|lexeme| match lexeme {
                    Lexeme::Literal(literal) => *literal,
                    Lexeme::Code(code) | Lexeme::Elapsed(code, _) => Literal::Char(*code),
                })
                .collect()
        };
        Some(Self {
            leading: literals(&lexemes[..start]),
            trailing: literals(&lexemes[start + NAME.len()..]),
        })
    }

    /// The number in at most `characters` characters beside its minus sign.
    pub(super) fn render(&self, value: f64, shows_sign: bool, characters: usize) -> Vec<Glyph> {
        let digits: Vec<Glyph> =
            general_digits(&Decimal::new(value.abs()), characters).unwrap_or_default();
        self.around(value < 0.0 && shows_sign, digits)
    }

    /// The number counted in the numerals of `[DBNum1]`. All of its digits
    /// print, whatever their number.
    pub(super) fn render_counted(&self, value: f64, numerals: &Numerals) -> Vec<Glyph> {
        let number: Decimal = Decimal::new(value.abs());
        self.around(
            value < 0.0,
            numerals.count(&number.integer(), &number.decimals()),
        )
    }

    fn around(&self, is_negative: bool, digits: Vec<Glyph>) -> Vec<Glyph> {
        is_negative
            .then_some(Glyph::Char('-'))
            .into_iter()
            .chain(self.leading.iter().copied().map(Glyph::from))
            .chain(digits)
            .chain(self.trailing.iter().copied().map(Glyph::from))
            .collect()
    }
}

/// The digits of a `General` number that fit into `characters`, or `None` when
/// not even its shortest form does.
///
/// A number keeps its whole part and gives up decimals. When the whole part
/// has no room it turns to an exponent, and so does a number below one whose
/// exponent form shows more of its digits.
fn general_digits(number: &Decimal, characters: usize) -> Option<Vec<Glyph>> {
    let whole: usize = number.integer_digits().max(1);
    let fixed: Option<Decimal> = characters.checked_sub(whole).map(|room| {
        // One character goes to the point.
        number.clone().rounded(room.saturating_sub(1))
    });
    // Rounding can add a digit: 99.5 in two characters.
    let fixed: Option<Decimal> = fixed.filter(|fixed| fixed.integer_digits().max(1) <= characters);
    let exponent: Option<(Decimal, i32)> = exponent_form(number, characters);
    let takes_exponent: bool = match &fixed {
        None => true,
        Some(fixed) => {
            number.point <= 0
                && characters >= EXPONENT_CHARACTERS
                && exponent
                    .as_ref()
                    .is_none_or(|(mantissa, _)| mantissa.digits.len() > fixed.digits.len())
                && !number.is_zero()
        }
    };
    if !takes_exponent {
        return fixed.map(|fixed| fixed_glyphs(&fixed));
    }
    let (mantissa, exponent) = exponent?;
    let mut glyphs: Vec<Glyph> = fixed_glyphs(&mantissa);
    glyphs.push(Glyph::Char('E'));
    glyphs.push(Glyph::Char(if exponent < 0 { '-' } else { '+' }));
    glyphs.extend(super::numerals::digits_of(exponent.unsigned_abs(), 2));
    Some(glyphs)
}

/// The characters of `1E+05`.
const EXPONENT_CHARACTERS: usize = 5;

/// The mantissa and the exponent that fit into `characters`.
fn exponent_form(number: &Decimal, characters: usize) -> Option<(Decimal, i32)> {
    let mut exponent: i32 = number.point - 1;
    let mut mantissa: Decimal = number.clone();
    // Twice, for a mantissa that rounds up to ten.
    for _ in 0..2 {
        let shortest: usize = if exponent.abs() < 100 {
            EXPONENT_CHARACTERS
        } else {
            EXPONENT_CHARACTERS + 1
        };
        let room: usize = characters.checked_sub(shortest)?;
        mantissa = number
            .clone()
            .times_power_of_ten(-exponent)
            .rounded(room.saturating_sub(1).min(GENERAL_MANTISSA_DECIMALS));
        if mantissa.point <= 1 {
            break;
        }
        exponent += 1;
    }
    Some((mantissa, exponent))
}

fn fixed_glyphs(number: &Decimal) -> Vec<Glyph> {
    let mut glyphs: Vec<Glyph> = number.integer().into_iter().map(Glyph::Digit).collect();
    if glyphs.is_empty() {
        glyphs.push(Glyph::Digit(0));
    }
    let decimals: Vec<u8> = number.decimals();
    if !decimals.is_empty() {
        glyphs.push(Glyph::Char('.'));
        glyphs.extend(decimals.into_iter().map(Glyph::Digit));
    }
    glyphs
}
