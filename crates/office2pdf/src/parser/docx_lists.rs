use std::cell::{Cell, RefCell};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::rc::Rc;

use crate::ir::{
    Block, List, ListItem, ListKind, ListLevelStyle, ListMarkerSuffix, NumberingPattern, Paragraph,
    ParagraphStyle, Run, TabAlignment, TabLeader, TabStop, TextStyle,
};

/// Numbering info extracted from a paragraph's numPr.
#[derive(Debug, Clone)]
pub(super) struct NumInfo {
    pub(super) num_id: usize,
    pub(super) level: u32,
    /// Under a direct `w:numPr`, which indents the paragraph's style chain
    /// supplies where its own `w:ind` is silent.
    pub(super) style_supplied_indents: StyleSuppliedIndents,
}

/// Indents a numbered paragraph takes from its style chain rather than from
/// its own `w:ind`.
#[derive(Debug, Clone, Copy, Default)]
pub(super) struct StyleSuppliedIndents {
    pub(super) left: bool,
    pub(super) first_line: bool,
}

/// The start of a level with a `w:startOverride`.
#[derive(Debug, Clone, Copy)]
struct StartOverride {
    start: u32,
    /// Whether the `w:numId` also has a definition of its own for the level, whose
    /// `w:start`, if any, Word takes then. It does not restart the level by itself.
    has_own_level: bool,
}

#[derive(Debug, Clone)]
struct ResolvedListLevel {
    style: ListLevelStyle,
    paragraph_style: ParagraphStyle,
    /// The start of the abstract definition.
    start: u32,
    /// The start that the `w:numId` states instead.
    start_override: Option<StartOverride>,
    restart_trigger: Option<u32>,
    /// Raw Word `lvlText` (e.g. "제%1조") for inline-numbered paragraphs.
    level_text: String,
    number_format: String,
    uses_legal_numbering: bool,
}

#[derive(Debug, Clone)]
pub(super) struct ResolvedNumbering {
    abstract_num_id: usize,
    levels: BTreeMap<u32, ResolvedListLevel>,
}

#[derive(Debug, Clone)]
struct RawListLevel {
    start: u32,
    number_format: String,
    level_text: String,
    paragraph_style: ParagraphStyle,
    marker_style: Option<TextStyle>,
    start_override: Option<StartOverride>,
    uses_legal_numbering: bool,
    restart_trigger: Option<u32>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
enum NumberingSeries {
    Abstract(usize),
    Numbering(usize),
}

#[derive(Clone, Copy)]
struct NumberingCounter {
    value: u32,
    is_implicit: bool,
    /// Whether the first item of the series, a descendant, counted it implicitly.
    opens_series: bool,
    /// Whether it is the number of a hidden paragraph, which no list block holds.
    is_hidden: bool,
}

pub(super) type NumberingMap = HashMap<usize, ResolvedNumbering>;

/// What the counters of one story's lists have reached.
#[derive(Default)]
struct StoryCounters {
    counters: HashMap<NumberingSeries, BTreeMap<u32, NumberingCounter>>,
    /// Each `w:numId` that has had an item, by series.
    used_num_ids: HashMap<NumberingSeries, HashSet<usize>>,
    /// The levels of each `w:numId` that have had an item, whose start override is spent.
    used_levels: HashSet<(usize, u32)>,
}

/// The number Word gives a list paragraph.
#[derive(Debug, Clone)]
pub(super) struct ListNumber {
    /// Its level's counter; `None` at a bulleted level.
    value: Option<u32>,
    /// Whether the counter did more than continue from the item before.
    starts_run: bool,
    /// Whether it is below the number of a hidden paragraph.
    has_hidden_parent: bool,
    /// The label of a numbered level, with the counters of the levels it names.
    label: String,
}

/// The document's list definitions and the counters of the story being converted.
///
/// Word counts a story's list paragraphs in document order, through the cells of its
/// tables and across its sections. It counts the document's text boxes together, apart
/// from the text around them (measured in Word for Mac 16.118).
#[derive(Default)]
pub(super) struct NumberingContext {
    numberings: Rc<NumberingMap>,
    /// The `w:numId` and `w:ilvl` of each paragraph style that states them.
    styles: Rc<HashMap<String, (usize, u32)>>,
    text: RefCell<StoryCounters>,
    text_boxes: RefCell<StoryCounters>,
    text_box_depth: Cell<usize>,
}

/// Counts list paragraphs as a text box's until it is dropped.
pub(super) struct TextBoxNumbering<'a>(&'a Cell<usize>);

impl Drop for TextBoxNumbering<'_> {
    fn drop(&mut self) {
        self.0.set(self.0.get() - 1);
    }
}

impl NumberingContext {
    pub(super) fn new(numberings: NumberingMap, styles: &docx_rs::Styles) -> Self {
        let mut levels: HashMap<String, (usize, u32)> = HashMap::new();
        // The first of several styles with one ID is the one the style lookups take.
        for style in styles.styles.iter().rev() {
            let property = style.paragraph_property.numbering_property.as_ref();
            match property.and_then(numbered_level) {
                Some(level) => levels.insert(style.style_id.clone(), level),
                None => levels.remove(&style.style_id),
            };
        }
        Self {
            numberings: Rc::new(numberings),
            styles: Rc::new(levels),
            ..Self::default()
        }
    }

    /// The same definitions for a header or footer, whose lists count from the start.
    pub(super) fn for_new_story(&self) -> Self {
        Self {
            numberings: Rc::clone(&self.numberings),
            styles: Rc::clone(&self.styles),
            ..Self::default()
        }
    }

    pub(super) fn numberings(&self) -> &NumberingMap {
        &self.numberings
    }

    pub(super) fn enter_text_box(&self) -> TextBoxNumbering<'_> {
        self.text_box_depth.set(self.text_box_depth.get() + 1);
        TextBoxNumbering(&self.text_box_depth)
    }

    /// The list level of a paragraph: its own `w:numPr`, or its style's, as Word's
    /// built-in "List Bullet" and "List Number" have it. `w:numId="0"` takes it out.
    pub(super) fn num_info(&self, para: &docx_rs::Paragraph) -> Option<NumInfo> {
        let (num_id, level) = if para.has_numbering {
            numbered_level(para.property.numbering_property.as_ref()?)?
        } else {
            *self.styles.get(&para.property.style.as_ref()?.val)?
        };
        Some(NumInfo {
            num_id,
            level,
            style_supplied_indents: StyleSuppliedIndents::default(),
        })
    }

    /// Counts the story's next list paragraph.
    pub(super) fn count(&self, info: &NumInfo) -> ListNumber {
        self.story().borrow_mut().count(info, &self.numberings)
    }

    /// Counts the story's next list paragraph, of which nothing shows.
    pub(super) fn count_hidden(&self, info: &NumInfo) {
        self.story()
            .borrow_mut()
            .count_hidden(info, &self.numberings);
    }

    fn story(&self) -> &RefCell<StoryCounters> {
        if self.text_box_depth.get() == 0 {
            &self.text
        } else {
            &self.text_boxes
        }
    }
}

fn numbered_level(property: &docx_rs::NumberingProperty) -> Option<(usize, u32)> {
    let num_id = property.id.as_ref()?.id;
    let level = property.level.as_ref().map_or(0, |level| level.val as u32);
    (num_id != 0).then_some((num_id, level))
}

fn serialize_string<T: serde::Serialize>(value: &T) -> Option<String> {
    serde_json::to_value(value)
        .ok()?
        .as_str()
        .map(|text| text.to_string())
}

fn serialize_u32<T: serde::Serialize>(value: &T) -> Option<u32> {
    serde_json::to_value(value)
        .ok()?
        .as_u64()
        .and_then(|value| u32::try_from(value).ok())
}

fn level_kind(number_format: &str) -> ListKind {
    if number_format == "bullet" {
        ListKind::Unordered
    } else {
        ListKind::Ordered
    }
}

fn counter_symbol(number_format: &str) -> Option<char> {
    match number_format {
        "decimal" | "decimalZero" => Some('1'),
        "lowerLetter" => Some('a'),
        "upperLetter" => Some('A'),
        "lowerRoman" => Some('i'),
        "upperRoman" => Some('I'),
        _ => None,
    }
}

/// Keeps lvlText's literal text apart from its counters; the renderer
/// decides whether Typst can read them back from one pattern string.
fn build_numbering_pattern(
    level_text: &str,
    current_level: u32,
    levels: &BTreeMap<u32, RawListLevel>,
) -> Option<(NumberingPattern, bool)> {
    let mut pieces: Vec<(String, char)> = Vec::new();
    let mut literal: String = String::new();
    let mut chars = level_text.chars().peekable();
    let mut saw_current_level: bool = false;
    let mut saw_parent_level: bool = false;

    while let Some(ch) = chars.next() {
        if ch == '%' {
            let mut digits: String = String::new();
            while let Some(next) = chars.peek().copied() {
                if next.is_ascii_digit() {
                    digits.push(next);
                    chars.next();
                } else {
                    break;
                }
            }

            if digits.is_empty() {
                literal.push(ch);
                continue;
            }

            let referenced_level: u32 = digits.parse::<u32>().ok()?.checked_sub(1)?;
            let referenced = levels.get(&referenced_level)?;
            let symbol = if levels.get(&current_level)?.uses_legal_numbering {
                '1'
            } else {
                counter_symbol(&referenced.number_format)?
            };
            pieces.push((std::mem::take(&mut literal), symbol));
            if referenced_level == current_level {
                saw_current_level = true;
            } else if referenced_level < current_level {
                saw_parent_level = true;
            }
            continue;
        }

        literal.push(ch);
    }

    // A lvlText without placeholders is static text on every item, as
    // `format_inline_number` prints it; only a label of other levels gains
    // the current counter.
    if !saw_current_level && !pieces.is_empty() {
        let current = levels.get(&current_level)?;
        let symbol = if current.uses_legal_numbering {
            '1'
        } else {
            counter_symbol(&current.number_format)?
        };
        pieces.insert(0, (String::new(), symbol));
    }

    Some((
        NumberingPattern {
            pieces,
            suffix: literal,
        },
        saw_parent_level,
    ))
}

fn extract_raw_level(
    level: &docx_rs::Level,
    style_map: &super::StyleMap,
    theme_fonts: &super::ThemeFonts,
) -> RawListLevel {
    // Word allows restart thresholds 0..=7. Native probes above that range
    // retain child markers and count physical items only, as a zero does.
    let restart_trigger: Option<u32> =
        level
            .level_restart
            .as_ref()
            .and_then(serialize_u32)
            .map(|trigger| {
                if level.level > 0 && trigger > 7 {
                    tracing::debug!(
                        level = level.level,
                        restart_trigger = trigger,
                        normalized_restart_trigger = 0,
                        "Normalized out-of-range DOCX child restart threshold"
                    );
                    0
                } else {
                    trigger
                }
            });
    let mut paragraph_style = super::text::extract_paragraph_style(&level.paragraph_property);
    paragraph_style.numbering_suffix = Some(match level.suffix {
        docx_rs::LevelSuffixType::Tab => ListMarkerSuffix::Tab,
        docx_rs::LevelSuffixType::Space => ListMarkerSuffix::Space,
        docx_rs::LevelSuffixType::Nothing => ListMarkerSuffix::Nothing,
    });
    // Level run properties format the generated marker, not the body runs.
    // Resolve its character style/theme like ordinary text; unspecified
    // properties inherit surrounding list text at render time.
    let marker_style =
        super::resolve_run_style(&level.run_property, false, None, style_map, theme_fonts);
    RawListLevel {
        start: serialize_u32(&level.start).unwrap_or(1),
        number_format: level.format.val.clone(),
        level_text: serialize_string(&level.text).unwrap_or_default(),
        paragraph_style,
        marker_style: (marker_style != TextStyle::default()).then_some(marker_style),
        start_override: None,
        uses_legal_numbering: level.is_lgl.is_some(),
        restart_trigger,
    }
}

fn resolve_numbering(
    num: &docx_rs::Numbering,
    numberings: &docx_rs::Numberings,
    style_map: &super::StyleMap,
    theme_fonts: &super::ThemeFonts,
) -> ResolvedNumbering {
    let abstract_num = numberings
        .abstract_nums
        .iter()
        .find(|abstract_num| abstract_num.id == num.abstract_num_id);

    let mut raw_levels: BTreeMap<u32, RawListLevel> = abstract_num
        .map(|abstract_num| {
            abstract_num
                .levels
                .iter()
                .map(|level| {
                    (
                        level.level as u32,
                        extract_raw_level(level, style_map, theme_fonts),
                    )
                })
                .collect()
        })
        .unwrap_or_default();

    for override_level in &num.level_overrides {
        let level_index = override_level.level as u32;
        let mut own_start: Option<u32> = None;
        if let Some(level) = &override_level.override_level {
            let abstract_level = raw_levels.get(&level_index);
            let abstract_restart_trigger = abstract_level.and_then(|level| level.restart_trigger);
            let abstract_start = abstract_level.map(|level| level.start);
            let mut raw_level = extract_raw_level(level, style_map, theme_fonts);
            own_start = Some(raw_level.start);
            raw_level.start = abstract_start.unwrap_or(raw_level.start);
            // Word ignores lvlRestart in complete level overrides (MS-OI29500
            // 2.1.282); the abstract policy remains in force.
            raw_level.restart_trigger = abstract_restart_trigger;
            raw_levels.insert(level_index, raw_level);
        }
        if let Some(start) = override_level.override_start {
            let start_override = StartOverride {
                // The library reads a missing `w:start` as 0; Word then takes the
                // `w:startOverride`. TODO(explicit zero start): a stated 0 is read as
                // missing too, but Word starts at 0.
                start: own_start.filter(|own| *own > 0).unwrap_or(start as u32),
                has_own_level: own_start.is_some(),
            };
            raw_levels
                .entry(level_index)
                .or_insert_with(|| RawListLevel {
                    start: start as u32,
                    number_format: "decimal".to_string(),
                    level_text: format!("%{}.", level_index + 1),
                    paragraph_style: ParagraphStyle::default(),
                    marker_style: None,
                    start_override: None,
                    uses_legal_numbering: false,
                    restart_trigger: None,
                })
                .start_override = Some(start_override);
        }
    }

    let levels: BTreeMap<u32, ResolvedListLevel> = raw_levels
        .iter()
        .map(|(level_index, level)| {
            let kind = level_kind(&level.number_format);
            let (numbering_pattern, full_numbering) = if kind == ListKind::Ordered {
                build_numbering_pattern(&level.level_text, *level_index, &raw_levels)
                    .map(|(pattern, full)| (Some(pattern), full))
                    .unwrap_or((None, false))
            } else {
                (None, false)
            };

            (
                *level_index,
                ResolvedListLevel {
                    level_text: level.level_text.clone(),
                    number_format: level.number_format.clone(),
                    uses_legal_numbering: level.uses_legal_numbering,
                    style: ListLevelStyle {
                        kind,
                        numbering_pattern,
                        full_numbering,
                        // Word renders the numbering definition's lvlText
                        // glyph per level (•, ○, ▪ …); dropping it made
                        // every level reuse the level-1 disc (issue #356).
                        marker_text: (kind == ListKind::Unordered)
                            .then(|| level.level_text.clone())
                            .filter(|text| !text.is_empty()),
                        marker_style: level.marker_style.clone(),
                    },
                    paragraph_style: level.paragraph_style.clone(),
                    start: level.start,
                    start_override: level.start_override,
                    restart_trigger: level.restart_trigger,
                },
            )
        })
        .collect();

    ResolvedNumbering {
        abstract_num_id: num.abstract_num_id,
        levels,
    }
}

pub(super) fn build_numbering_map(
    numberings: &docx_rs::Numberings,
    style_map: &super::StyleMap,
    theme_fonts: &super::ThemeFonts,
) -> NumberingMap {
    numberings
        .numberings
        .iter()
        .map(|numbering| {
            (
                numbering.id,
                resolve_numbering(numbering, numberings, style_map, theme_fonts),
            )
        })
        .collect()
}

/// An intermediate element that carries optional numbering info alongside blocks.
pub(super) enum TaggedElement {
    /// A regular block (non-list paragraph, table, image, page break, etc.)
    Plain(Vec<Block>),
    /// A list paragraph with its numbering info, its number and the paragraph IR.
    ///
    /// Boxed because a `Paragraph` is an order of magnitude larger than the
    /// `Plain` variant's vector, and every element of the stream would
    /// otherwise be sized for the larger one.
    ListParagraph {
        info: NumInfo,
        number: ListNumber,
        paragraph: Box<Paragraph>,
    },
}

/// A list item paired with the `numId` of the paragraph it came from, so a
/// merged list can resolve per-item numbering across differing `numId`s.
struct NumberedItem {
    num_id: usize,
    series: NumberingSeries,
    item: ListItem,
}

/// Format each Word placeholder from its referenced counter and declared format.
/// A legal label decimalizes all its references, independently of their own flags.
fn format_inline_number(
    current_level: u32,
    numbering: &ResolvedNumbering,
    counters: &BTreeMap<u32, NumberingCounter>,
) -> String {
    let level = &numbering.levels[&current_level];
    let mut label: String = String::new();
    let mut characters = level.level_text.chars().peekable();
    while let Some(character) = characters.next() {
        if character != '%' {
            label.push(character);
            continue;
        }
        let mut digits: String = String::new();
        while let Some(digit) = characters.peek().copied().filter(char::is_ascii_digit) {
            digits.push(digit);
            characters.next();
        }
        let referenced_level = digits
            .parse::<u32>()
            .ok()
            .and_then(|index| index.checked_sub(1));
        let referenced = referenced_level
            .and_then(|index| numbering.levels.get(&index).map(|level| (index, level)));
        if let Some((index, referenced)) = referenced {
            let value: u32 = counters.get(&index).map_or(0, |counter| counter.value);
            let number_format: &str = if level.uses_legal_numbering {
                "decimal"
            } else {
                &referenced.number_format
            };
            label.push_str(&format_inline_counter(value, number_format));
        } else {
            // An invalid or undefined reference does not authorize replacing
            // another level's counter or swallowing literal source text.
            label.push('%');
            label.push_str(&digits);
        }
    }
    label
}

fn format_inline_counter(value: u32, number_format: &str) -> String {
    match number_format {
        "decimalZero" => format!("{value:02}"),
        "lowerLetter" => crate::numbering::format_word_alphabetic_counter(value, false),
        "upperLetter" => crate::numbering::format_word_alphabetic_counter(value, true),
        "lowerRoman" => crate::numbering::format_roman_counter(value, false),
        "upperRoman" => crate::numbering::format_roman_counter(value, true),
        _ => value.to_string(),
    }
}

fn numbering_series(num_id: usize, numberings: &NumberingMap) -> NumberingSeries {
    numberings
        .get(&num_id)
        .map(|numbering| NumberingSeries::Abstract(numbering.abstract_num_id))
        .unwrap_or(NumberingSeries::Numbering(num_id))
}

/// A one-based trigger resets the child when its named ancestor or an earlier
/// ancestor is used; zero never resets.
fn reset_deeper_numbering_counters(
    counters: &mut BTreeMap<u32, NumberingCounter>,
    used_level: u32,
    numbering: Option<&ResolvedNumbering>,
) {
    counters.retain(|counter_level, _| {
        if *counter_level <= used_level {
            return true;
        }
        let restart_trigger: Option<u32> = numbering
            .and_then(|numbering| numbering.levels.get(counter_level))
            .and_then(|level| level.restart_trigger);
        let should_reset: bool = match restart_trigger {
            Some(0) => false,
            Some(trigger) => used_level < trigger,
            None => true,
        };
        tracing::trace!(
            used_level,
            counter_level = *counter_level,
            restart_trigger = ?restart_trigger,
            should_reset,
            "Resolved DOCX child-level numbering restart"
        );
        !should_reset
    });
}

// Word counts a missing resettable ancestor before its descendant. Never-
// restarting ancestors initialize only on physical items, as native probes show.
// The start is the list's override of it, except at the list's first item.
fn initialize_implicit_numbering_ancestors(
    counters: &mut BTreeMap<u32, NumberingCounter>,
    used_level: u32,
    numbering: &ResolvedNumbering,
    opens_list: bool,
    opens_series: bool,
) {
    for (ancestor_level, level) in numbering.levels.range(..used_level) {
        if level.style.kind != ListKind::Ordered || level.restart_trigger == Some(0) {
            continue;
        }
        counters.entry(*ancestor_level).or_insert_with(|| {
            let start: u32 = level
                .start_override
                .filter(|_| !opens_list)
                .map_or(level.start, |start_override| start_override.start);
            tracing::trace!(
                used_level,
                ancestor_level,
                start,
                "Initialized implicit DOCX numbering ancestor"
            );
            NumberingCounter {
                value: start,
                is_implicit: true,
                opens_series,
                is_hidden: false,
            }
        });
    }
}

fn apply_numbering_level_indentation(
    paragraph: &mut Paragraph,
    level_style: Option<&ParagraphStyle>,
) {
    let Some(level_style) = level_style else {
        return;
    };

    let style = &mut paragraph.style;
    style.numbering_suffix = level_style.numbering_suffix;
    style.indent_left = style.indent_left.or(level_style.indent_left);
    style.indent_right = style.indent_right.or(level_style.indent_right);
    style.indent_first_line = style.indent_first_line.or(level_style.indent_first_line);
    if style.tab_stops.is_none() {
        style.tab_stops = level_style.tab_stops.clone();
    }
}

/// Whether a style-chain indent stands in for one the paragraph's direct
/// numbering level declares. Word uses the level's there; the parser keeps
/// the style's (#2383).
fn style_indent_masks_level(
    supplied: StyleSuppliedIndents,
    level_style: Option<&ParagraphStyle>,
) -> bool {
    level_style.is_some_and(|level| {
        (supplied.left && level.indent_left.is_some())
            || (supplied.first_line && level.indent_first_line.is_some())
    })
}

/// Clamps a list paragraph's left indent and marker origin at the margin, the
/// geometry the renderer drew for every list before list indents kept their
/// sign (issue #2233).
fn clamp_list_indent_at_margin(style: &mut ParagraphStyle) {
    let Some(left) = style.indent_left.map(|left| left.max(0.0)) else {
        return;
    };
    style.indent_left = Some(left);
    if let Some(first_line) = style
        .indent_first_line
        .filter(|first_line| *first_line < 0.0)
    {
        style.indent_first_line = Some((left + first_line).max(0.0) - left);
    }
}

fn finalize_list(numbered_items: Vec<NumberedItem>, numberings: &NumberingMap) -> List {
    // Build merged per-level styles from every numId present. The first item
    // encountered at a given level establishes that level's style — adjacent
    // list paragraphs authored with different numIds (common in pandoc/
    // LibreOffice output, issue #176) thus share one coherent style map.
    let mut level_styles: BTreeMap<u32, ListLevelStyle> = BTreeMap::new();
    for numbered in &numbered_items {
        if let Some(resolved) = numberings.get(&numbered.num_id)
            && let Some(resolved_level) = resolved.levels.get(&numbered.item.level)
        {
            level_styles
                .entry(numbered.item.level)
                .or_insert_with(|| resolved_level.style.clone());
        }
    }

    // The overall list kind follows level 0 (or the shallowest level present).
    let kind = level_styles
        .get(&0)
        .map(|style| style.kind)
        .or_else(|| level_styles.values().next().map(|style| style.kind))
        .unwrap_or(ListKind::Unordered);

    let items: Vec<ListItem> = numbered_items
        .into_iter()
        .map(|numbered| numbered.item)
        .collect();

    List {
        kind,
        items,
        level_styles,
    }
}

impl StoryCounters {
    fn count(&mut self, info: &NumInfo, numberings: &NumberingMap) -> ListNumber {
        let series = numbering_series(info.num_id, numberings);
        let used_num_ids = self.used_num_ids.entry(series).or_default();
        let opens_series: bool = used_num_ids.is_empty();
        let opens_list: bool = used_num_ids.insert(info.num_id);
        let is_only_list: bool = used_num_ids.len() == 1;
        let numbering = numberings.get(&info.num_id);
        if let Some(counters) = self.counters.get_mut(&series) {
            reset_deeper_numbering_counters(counters, info.level, numbering);
        }
        let ordered = numbering.and_then(|numbering| {
            let level = numbering.levels.get(&info.level)?;
            (level.style.kind == ListKind::Ordered).then_some((numbering, level))
        });
        let Some((numbering, level)) = ordered else {
            return ListNumber {
                value: None,
                starts_run: false,
                has_hidden_parent: false,
                label: String::new(),
            };
        };
        let counters = self.counters.entry(series).or_default();
        initialize_implicit_numbering_ancestors(
            counters,
            info.level,
            numbering,
            opens_list,
            opens_series,
        );
        let is_first_use: bool = self.used_levels.insert((info.num_id, info.level));
        let previous: Option<NumberingCounter> = counters.get(&info.level).copied();
        // Word starts a level again at its override once, at the first item of the
        // `w:numId` there. That item takes the override's second number if the series
        // opened with a descendant of the same `w:numId` and has no other list, unless
        // the `w:numId` defines the level itself (measured in Word for Mac 16.118).
        let first_use: Option<StartOverride> = level.start_override.filter(|_| is_first_use);
        let restart: Option<u32> = first_use.map(|start_override| {
            let takes_second: bool = is_only_list
                && !start_override.has_own_level
                && previous.is_some_and(|counter| counter.is_implicit && counter.opens_series);
            start_override.start.saturating_add(u32::from(takes_second))
        });
        let has_hidden_parent: bool = counters
            .range(..info.level)
            .any(|(_, counter)| counter.is_hidden);
        let value: u32 = restart.unwrap_or_else(|| match previous {
            Some(counter) => counter.value.saturating_add(1),
            None => level
                .start_override
                .map_or(level.start, |start_override| start_override.start),
        });
        counters.insert(
            info.level,
            NumberingCounter {
                value,
                is_implicit: false,
                opens_series: false,
                is_hidden: false,
            },
        );
        ListNumber {
            value: Some(value),
            starts_run: level.restart_trigger.is_some()
                || restart.is_some()
                || previous.is_none_or(|counter| counter.is_implicit || counter.is_hidden),
            has_hidden_parent,
            label: format_inline_number(info.level, numbering, counters),
        }
    }

    fn count_hidden(&mut self, info: &NumInfo, numberings: &NumberingMap) {
        let number: ListNumber = self.count(info, numberings);
        if number.value.is_some()
            && let Some(counter) = self
                .counters
                .get_mut(&numbering_series(info.num_id, numberings))
                .and_then(|counters| counters.get_mut(&info.level))
        {
            counter.is_hidden = true;
        }
    }
}

/// Whether Word leaves out a level's label and indent. Within its documented 0..=7
/// range, a `w:lvlRestart` of the level itself or a later one does so at a child
/// level; the root's is ignored. The paragraph keeps the formatting it states.
fn level_is_unlabelled(level: u32, resolved: Option<&ResolvedListLevel>) -> bool {
    let trigger: Option<u32> = resolved.and_then(|resolved| resolved.restart_trigger);
    let is_unlabelled: bool =
        level > 0 && trigger.is_some_and(|trigger| (1..=7).contains(&trigger) && trigger >= level);
    if is_unlabelled {
        tracing::trace!(
            level,
            restart_trigger = ?trigger,
            "Suppressed DOCX numbering marker and level indentation"
        );
    }
    is_unlabelled
}

/// Draws a list paragraph's label as text at the start of its first line, before the
/// level's separator. The paragraph stays one, with its own frame, alignment and gaps.
/// `replaces_symbol_font` is [`crate::numbering::displayable_bullet`]'s.
fn put_label_in_line(
    paragraph: &mut Paragraph,
    label: String,
    replaces_symbol_font: bool,
    level: &ResolvedListLevel,
) {
    let suffix: ListMarkerSuffix = level
        .paragraph_style
        .numbering_suffix
        .unwrap_or(ListMarkerSuffix::Tab);
    // The tab after an empty label ends at the indent of the paragraph, where Word starts
    // the line if the first line has no indent of its own.
    if label.is_empty()
        && suffix == ListMarkerSuffix::Tab
        && paragraph.style.indent_first_line.unwrap_or(0.0) == 0.0
    {
        return;
    }
    paragraph.style.has_inline_list_number = true;
    paragraph.style.numbering_suffix = level.paragraph_style.numbering_suffix;
    // The paragraph mark formats the label, not the first run (issue #2337).
    let mut label_style: TextStyle = paragraph
        .style
        .numbering_label_style
        .as_deref()
        .or_else(|| paragraph.runs.first().map(|run| &run.style))
        .cloned()
        .unwrap_or_default();
    if let Some(marker_style) = &level.style.marker_style {
        let text_family: Option<String> = label_style.font_family.clone();
        label_style.merge_from(marker_style);
        if replaces_symbol_font {
            label_style.font_family = text_family;
        }
    }
    let label_run = |text: String, style: TextStyle| Run {
        text,
        style,
        href: None,
        footnote: None,
        inline_box: None,
    };
    if suffix == ListMarkerSuffix::Space {
        // Word's generated separator uses Arial at the marker's size,
        // independently of its label family.
        let separator_style = TextStyle {
            font_family: Some("Arial".to_string()),
            font_size: label_style.font_size,
            ..TextStyle::default()
        };
        paragraph
            .runs
            .insert(0, label_run(" ".to_string(), separator_style));
    }
    let text: String = if suffix == ListMarkerSuffix::Tab {
        format!("{label}\t")
    } else {
        label
    };
    paragraph.runs.insert(0, label_run(text, label_style));
    tracing::trace!(?suffix, "Rendered DOCX inline numbering separator");
}

/// Draws the label of a list paragraph that stays a paragraph, in a table cell or a
/// text box, and gives it the indents of its level.
pub(super) fn label_paragraph(
    paragraph: &mut Paragraph,
    info: &NumInfo,
    number: ListNumber,
    numberings: &NumberingMap,
) {
    let Some(level) = numberings
        .get(&info.num_id)
        .and_then(|numbering| numbering.levels.get(&info.level))
        .filter(|level| !level_is_unlabelled(info.level, Some(level)))
    else {
        return;
    };
    // Under a direct `w:numPr` the level's indents outrank the style's.
    if info.style_supplied_indents.left && level.paragraph_style.indent_left.is_some() {
        paragraph.style.indent_left = None;
    }
    if info.style_supplied_indents.first_line && level.paragraph_style.indent_first_line.is_some() {
        paragraph.style.indent_first_line = None;
    }
    apply_numbering_level_indentation(paragraph, Some(&level.paragraph_style));
    let (label, replaces_symbol_font) = label_in_line(number, level);
    if !label.is_empty() {
        put_label_in_line(paragraph, label, replaces_symbol_font, level);
    }
}

/// The label of a paragraph of `level` as text of its first line, and whether it stands
/// for a character of a symbol font, which that font cannot draw.
fn label_in_line(number: ListNumber, level: &ResolvedListLevel) -> (String, bool) {
    match level.style.kind {
        ListKind::Ordered => (number.label, false),
        ListKind::Unordered => crate::numbering::displayable_bullet(
            level.style.marker_text.as_deref().unwrap_or_default(),
            level
                .style
                .marker_style
                .as_ref()
                .and_then(|style| style.font_family.as_deref()),
        ),
    }
}

/// Group consecutive list paragraphs into List blocks. Compatible adjacent list
/// paragraphs are merged even when their `numId` differs, so ordered numbering
/// continues and `ilvl` nesting is preserved (issue #176). A top-level change
/// between ordered and unordered numbering starts a new list, as does any
/// non-list element.
pub(super) fn group_into_lists(
    elements: Vec<TaggedElement>,
    numberings: &NumberingMap,
) -> Vec<Block> {
    let mut result: Vec<Block> = Vec::new();
    let mut current_list: Vec<NumberedItem> = Vec::new();

    for element in elements {
        match element {
            TaggedElement::ListParagraph {
                info,
                number,
                mut paragraph,
            } => {
                let series = numbering_series(info.num_id, numberings);
                let resolved_level = numberings
                    .get(&info.num_id)
                    .and_then(|numbering| numbering.levels.get(&info.level));
                let changes_series = current_list
                    .last()
                    .is_some_and(|numbered| numbered.series != series);
                let current_root = current_list
                    .iter()
                    .filter_map(|numbered| {
                        numberings
                            .get(&numbered.num_id)
                            .and_then(|numbering| numbering.levels.get(&numbered.item.level))
                            .map(|level| (numbered.item.level, level.style.kind))
                    })
                    .min_by_key(|(level, _)| *level);
                let starts_new_list = changes_series
                    && current_root.is_some_and(|(root_level, root_kind)| {
                        info.level <= root_level
                            && resolved_level.is_some_and(|level| level.style.kind != root_kind)
                    });
                // A continuation can start at a child after a plain paragraph.
                // A later shallower item needs its own root style and indent.
                let returns_to_shallower_root: bool = current_list
                    .first()
                    .is_some_and(|numbered| info.level < numbered.item.level);
                // A list has one label per level, so items with a label and items of a
                // definition that gives them none cannot share it.
                let changes_label: bool = changes_series
                    && current_list
                        .iter()
                        .find(|numbered| numbered.item.level == info.level)
                        .and_then(|numbered| {
                            numberings.get(&numbered.num_id)?.levels.get(&info.level)
                        })
                        .zip(resolved_level)
                        .is_some_and(|(shared, own)| {
                            shared.level_text.is_empty() != own.level_text.is_empty()
                        });
                if starts_new_list || returns_to_shallower_root || changes_label {
                    result.push(Block::List(finalize_list(
                        std::mem::take(&mut current_list),
                        numberings,
                    )));
                }
                let is_first_in_block = current_list.is_empty();

                if level_is_unlabelled(info.level, resolved_level) {
                    if !current_list.is_empty() {
                        result.push(Block::List(finalize_list(
                            std::mem::take(&mut current_list),
                            numberings,
                        )));
                    }
                    result.push(Block::Paragraph(*paragraph));
                    continue;
                }

                // Word puts numbers with `w:ind left=0 hanging=0` inline:
                // number, source separator, first-line text, and continuation
                // lines wrap back to the margin. A hanging-indent list would
                // indent every continuation line instead (issue #357).
                let is_flush_numbered = resolved_level.is_some_and(|level| {
                    level.paragraph_style.indent_left == Some(0.0)
                        && level.paragraph_style.indent_first_line == Some(0.0)
                }) && paragraph.style.indent_left.unwrap_or(0.0) == 0.0
                    && paragraph.style.indent_first_line.unwrap_or(0.0) == 0.0;
                let has_paragraph_frame: bool =
                    paragraph.style.background.is_some() || paragraph.style.border.is_some();
                let is_numbered: bool = number.value.is_some();
                // A list block takes the numbers above a label from the items it holds.
                let needs_own_label: bool =
                    is_numbered && (is_flush_numbered || number.has_hidden_parent);
                if (has_paragraph_frame || needs_own_label)
                    && let Some(level) = resolved_level
                {
                    if !is_flush_numbered {
                        // The list renderer emits item runs without their paragraph frame.
                        // An inline label lets normal paragraph codegen keep shading and borders.
                        apply_numbering_level_indentation(
                            &mut paragraph,
                            Some(&level.paragraph_style),
                        );
                    }
                    let number_tab_position: f64 = paragraph.style.indent_left.unwrap_or(0.0);
                    if number_tab_position > 0.0 {
                        let mut tab_stops: Vec<TabStop> =
                            paragraph.style.tab_stops.take().unwrap_or_default();
                        tab_stops.insert(
                            0,
                            TabStop {
                                position: number_tab_position,
                                alignment: TabAlignment::Left,
                                leader: TabLeader::None,
                            },
                        );
                        paragraph.style.tab_stops = Some(tab_stops);
                    }
                    if !current_list.is_empty() {
                        result.push(Block::List(finalize_list(
                            std::mem::take(&mut current_list),
                            numberings,
                        )));
                    }
                    let (label, replaces_symbol_font) = label_in_line(number, level);
                    put_label_in_line(&mut paragraph, label, replaces_symbol_font, level);
                    result.push(Block::Paragraph(*paragraph));
                    continue;
                }

                apply_numbering_level_indentation(
                    &mut paragraph,
                    resolved_level.map(|level| &level.paragraph_style),
                );
                // TODO(#2383): Word lays such a paragraph out at its level's
                // indent. Until the parser does, keep it at the margin as
                // before: hanging the style-chain indent into the margin would
                // move it further from Word (issue #2233).
                if style_indent_masks_level(
                    info.style_supplied_indents,
                    resolved_level.map(|level| &level.paragraph_style),
                ) {
                    clamp_list_indent_at_margin(&mut paragraph.style);
                }
                let starts_run: bool = number.starts_run || is_first_in_block || changes_series;
                current_list.push(NumberedItem {
                    num_id: info.num_id,
                    series,
                    item: ListItem {
                        content: vec![*paragraph],
                        level: info.level,
                        start_at: number.value.filter(|_| starts_run),
                    },
                });
            }
            TaggedElement::Plain(blocks) => {
                if !current_list.is_empty() {
                    result.push(Block::List(finalize_list(
                        std::mem::take(&mut current_list),
                        numberings,
                    )));
                }
                result.extend(blocks);
            }
        }
    }

    if !current_list.is_empty() {
        result.push(Block::List(finalize_list(current_list, numberings)));
    }

    result
}
