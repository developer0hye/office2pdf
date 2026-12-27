//! The conditional formats of a workbook as its parts state them.
//!
//! The workbook library keeps one formula per rule, cannot tell an
//! `aboveAverage` that is stated from one that is absent, and reads neither the
//! number format of a differential format nor any rule in the Excel 2010
//! extension of a worksheet, where Excel writes the rules that refer to another
//! sheet. The rules are therefore read from the parts themselves.

use std::collections::HashMap;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use umya_spreadsheet::structs::drawing::Theme;

use super::bars::{BarStyle, join_extension_bars};
use crate::ir::Color;
use crate::parser::xlsx::cond_fmt_raw::{read_zip_text, worksheets_map};
use crate::parser::xlsx::xlsx_style::resolve_style_color;
use crate::parser::xlsx::{CellRange, parse_cell_ref};
use crate::parser::xml_util::{get_attr_str, skip_element};

/// One `<cfRule>`, from the worksheet itself or from its extension.
#[derive(Debug, Clone, Default)]
pub(super) struct CondFmtRule {
    /// The `type` attribute: `cellIs`, `top10`, `dataBar`, …
    pub(super) kind: String,
    /// Every range the rule covers, from the `sqref` of its block.
    pub(super) ranges: Vec<CellRange>,
    /// The rule with the lowest number wins, whichever block it stands in.
    pub(super) priority: i32,
    pub(super) stop_if_true: bool,
    pub(super) operator: String,
    pub(super) formulas: Vec<String>,
    pub(super) rank: Option<u32>,
    pub(super) is_percent: bool,
    pub(super) is_bottom: bool,
    pub(super) is_below_average: bool,
    pub(super) is_equal_average: bool,
    pub(super) standard_deviations: u32,
    pub(super) format: DifferentialFormat,
    /// The thresholds and colours of a colour scale, a data bar or an icon
    /// set.
    pub(super) thresholds: Vec<Threshold>,
    pub(super) colors: Vec<RawColor>,
    pub(super) min_length: Option<u32>,
    pub(super) max_length: Option<u32>,
    /// What joins a data bar to its part in the extension.
    pub(super) id: String,
    pub(super) bar: Option<BarStyle>,
    /// Whether a bar or an icon stands in the cell without its value.
    pub(super) hides_value: bool,
    pub(super) icon_set: String,
    /// Whether the highest numbers take the first icon of the set.
    pub(super) is_reversed: bool,
    /// The set and the place of each icon, for a rule that picks its own.
    pub(super) custom_icons: Vec<(String, usize)>,
}

/// A `<cfvo>`: what a colour, a bar end or an icon starts at.
#[derive(Debug, Clone, Default, PartialEq)]
pub(super) struct Threshold {
    pub(super) kind: String,
    pub(super) value: String,
    /// Whether an icon starts above the value and not at it.
    pub(super) is_open: bool,
}

/// A `CT_Color` as written, resolved against the theme of the workbook.
#[derive(Debug, Clone, Default, PartialEq)]
pub(super) struct RawColor {
    /// The colour the system has for the purpose: black for a text or a line,
    /// and no colour at all for a fill.
    pub(super) is_automatic: bool,
    rgb: Option<String>,
    indexed: Option<u32>,
    theme: Option<u32>,
    tint: f64,
}

impl RawColor {
    pub(super) fn read(element: &BytesStart<'_>) -> Self {
        let number = |name: &[u8]| get_attr_str(element, name).and_then(|value| value.parse().ok());
        Self {
            is_automatic: get_attr_str(element, b"auto").is_some_and(|value| is_true(&value)),
            rgb: get_attr_str(element, b"rgb"),
            indexed: number(b"indexed"),
            theme: number(b"theme"),
            tint: get_attr_str(element, b"tint")
                .and_then(|value| value.parse().ok())
                .unwrap_or(0.0),
        }
    }

    /// `None` for `auto` and for a colour the workbook does not define.
    pub(super) fn resolve(&self, theme: Option<&Theme>) -> Option<Color> {
        let mut color = umya_spreadsheet::Color::default();
        if let Some(rgb) = &self.rgb {
            color.set_argb(rgb.to_uppercase());
        } else if let Some(theme) = self.theme {
            color.set_theme_index(theme);
        } else {
            color.set_indexed(self.indexed?);
        }
        if self.tint != 0.0 {
            color.set_tint(self.tint);
        }
        resolve_style_color(&color, theme)
    }
}

/// A `<dxf>`: the properties a rule gives the cells it matches.
///
/// `None` is a property the format does not state. A stated one can also take
/// something away: `<b val="0"/>` prints a bold cell in regular weight, and an
/// empty `<left/>` erases the left border of the cell.
#[derive(Debug, Clone, Default)]
pub(super) struct DifferentialFormat {
    pub(super) bold: Option<bool>,
    pub(super) italic: Option<bool>,
    pub(super) underline: Option<bool>,
    pub(super) strikethrough: Option<bool>,
    pub(super) font_color: Option<RawColor>,
    /// Excel offers neither the face nor the size for a rule, but prints both
    /// where another program has written them.
    pub(super) font_name: Option<String>,
    pub(super) font_size: Option<f64>,
    pub(super) fill: Option<PatternFill>,
    pub(super) number_format: Option<String>,
    /// The stated sides, each with the name of its element.
    pub(super) sides: Vec<(Vec<u8>, RawBorderSide)>,
}

#[derive(Debug, Clone, Default)]
pub(super) struct PatternFill {
    pub(super) pattern: Option<String>,
    pub(super) foreground: Option<RawColor>,
    pub(super) background: Option<RawColor>,
}

#[derive(Debug, Clone, Default)]
pub(super) struct RawBorderSide {
    /// `None` for a side that is stated to have no line.
    pub(super) style: Option<String>,
    pub(super) color: Option<RawColor>,
}

/// A stated `CT_Boolean`: present means true unless `val` says otherwise.
fn is_on(element: &BytesStart<'_>) -> bool {
    get_attr_str(element, b"val").is_none_or(|value| is_true(&value))
}

pub(super) fn is_true(value: &str) -> bool {
    matches!(value, "1" | "true")
}

impl DifferentialFormat {
    /// Read a `<dxf>` whose start tag has just been read, up to its end tag.
    fn read(reader: &mut Reader<&[u8]>) -> Self {
        let mut format = Self::default();
        let mut section: Vec<u8> = Vec::new();
        loop {
            match reader.read_event() {
                Ok(Event::Start(element)) => {
                    let name = element.local_name().as_ref().to_vec();
                    if section.is_empty() {
                        format.read_property(b"dxf", &element);
                        section = name;
                    } else {
                        format.read_property(&section, &element);
                    }
                }
                Ok(Event::Empty(element)) => {
                    let parent: &[u8] = if section.is_empty() { b"dxf" } else { &section };
                    format.read_property(parent, &element);
                }
                Ok(Event::End(element)) => match element.local_name().as_ref() {
                    b"dxf" => return format,
                    name if name == section => section.clear(),
                    _ => {}
                },
                Ok(Event::Eof) | Err(_) => return format,
                _ => {}
            }
        }
    }

    fn read_property(&mut self, section: &[u8], element: &BytesStart<'_>) {
        let value = || get_attr_str(element, b"val");
        match (section, element.local_name().as_ref()) {
            (b"dxf", b"numFmt") => self.number_format = get_attr_str(element, b"formatCode"),
            (b"font", b"b") => self.bold = Some(is_on(element)),
            (b"font", b"i") => self.italic = Some(is_on(element)),
            (b"font", b"strike") => self.strikethrough = Some(is_on(element)),
            (b"font", b"u") => self.underline = Some(value().as_deref() != Some("none")),
            (b"font", b"color") => self.font_color = Some(RawColor::read(element)),
            (b"font", b"name") => self.font_name = value(),
            (b"font", b"sz") => self.font_size = value().and_then(|size| size.parse().ok()),
            // The theme decides about the face, as it does for the cell.
            (b"font", b"scheme") => self.font_name = None,
            (b"fill", b"patternFill") => {
                self.fill.get_or_insert_default().pattern = get_attr_str(element, b"patternType");
            }
            (b"fill", b"fgColor") => {
                self.fill.get_or_insert_default().foreground = Some(RawColor::read(element));
            }
            (b"fill", b"bgColor") => {
                self.fill.get_or_insert_default().background = Some(RawColor::read(element));
            }
            (b"border", b"color") => {
                if let Some((_, side)) = self.sides.last_mut() {
                    side.color = Some(RawColor::read(element));
                }
            }
            (b"border", side) => self.sides.push((
                side.to_vec(),
                RawBorderSide {
                    style: get_attr_str(element, b"style").filter(|style| style != "none"),
                    color: None,
                },
            )),
            _ => {}
        }
    }
}

/// The `<dxfs>` of a stylesheet, in the order `dxfId` counts them.
fn read_differential_formats(styles_xml: &str) -> Vec<DifferentialFormat> {
    let mut formats: Vec<DifferentialFormat> = Vec::new();
    let mut reader = Reader::from_str(styles_xml);
    let mut is_inside: bool = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"dxfs" => is_inside = true,
                b"dxf" if is_inside => formats.push(DifferentialFormat::read(&mut reader)),
                _ => {}
            },
            // An empty format still takes its number.
            Ok(Event::Empty(element)) if is_inside && element.local_name().as_ref() == b"dxf" => {
                formats.push(DifferentialFormat::default());
            }
            Ok(Event::End(element)) if element.local_name().as_ref() == b"dxfs" => return formats,
            Ok(Event::Eof) | Err(_) => return formats,
            _ => {}
        }
    }
}

/// Parse an sqref string (e.g., "A1:C10 E1") into a list of ranges.
pub(super) fn parse_sqref(sqref: &str) -> Vec<CellRange> {
    sqref
        .split_whitespace()
        .filter_map(|part| {
            let (start, end) = part.split_once(':').unwrap_or((part, part));
            let ((start_col, start_row), (end_col, end_row)) =
                (parse_cell_ref(start)?, parse_cell_ref(end)?);
            Some(CellRange {
                start_col,
                start_row,
                end_col,
                end_row,
            })
        })
        .collect()
}

/// Read every rule of a worksheet part, in document order.
///
/// `<conditionalFormatting>` states its `sqref` as an attribute, and
/// `<x14:conditionalFormatting>` as an `<xm:sqref>` behind its rules.
fn read_rules(worksheet_xml: &str, formats: &[DifferentialFormat]) -> Vec<CondFmtRule> {
    let mut rules: Vec<CondFmtRule> = Vec::new();
    let mut extension: Vec<CondFmtRule> = Vec::new();
    let mut is_extension: bool = false;
    let mut block: Vec<CondFmtRule> = Vec::new();
    let mut ranges: Vec<CellRange> = Vec::new();
    let mut reader = Reader::from_str(worksheet_xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                // A workbook of a hundred thousand rows states its rules
                // behind all of them.
                b"sheetData" => skip_element(&mut reader, b"sheetData"),
                b"conditionalFormatting" => {
                    block.clear();
                    // Only the main part states the ranges here.
                    let sqref: Option<String> = get_attr_str(&element, b"sqref");
                    is_extension = sqref.is_none();
                    ranges = sqref.map(|sqref| parse_sqref(&sqref)).unwrap_or_default();
                }
                b"cfRule" => {
                    let mut rule: CondFmtRule = rule_attributes(&element, formats);
                    read_rule_content(&mut reader, &mut rule);
                    if !is_extension {
                        rule.bar = None;
                    }
                    block.push(rule);
                }
                b"sqref" => {
                    if let Some(sqref) = element_text(&mut reader, &element) {
                        ranges = parse_sqref(&sqref);
                    }
                }
                _ => {}
            },
            Ok(Event::Empty(element)) if element.local_name().as_ref() == b"cfRule" => {
                block.push(rule_attributes(&element, formats));
            }
            Ok(Event::End(element))
                if element.local_name().as_ref() == b"conditionalFormatting" =>
            {
                let part = if is_extension {
                    &mut extension
                } else {
                    &mut rules
                };
                part.extend(block.drain(..).map(|rule| CondFmtRule {
                    ranges: ranges.clone(),
                    ..rule
                }));
            }
            Ok(Event::Eof) | Err(_) => return join_extension_bars(rules, extension),
            _ => {}
        }
    }
}

fn rule_attributes(element: &BytesStart<'_>, formats: &[DifferentialFormat]) -> CondFmtRule {
    let flag = |name: &[u8]| get_attr_str(element, name).is_some_and(|value| is_true(&value));
    CondFmtRule {
        kind: get_attr_str(element, b"type").unwrap_or_default(),
        id: get_attr_str(element, b"id").unwrap_or_default(),
        // A rule without a priority comes after all others.
        priority: get_attr_str(element, b"priority")
            .and_then(|value| value.parse().ok())
            .unwrap_or(i32::MAX),
        stop_if_true: flag(b"stopIfTrue"),
        operator: get_attr_str(element, b"operator").unwrap_or_default(),
        rank: get_attr_str(element, b"rank").and_then(|value| value.parse().ok()),
        is_percent: flag(b"percent"),
        is_bottom: flag(b"bottom"),
        is_below_average: get_attr_str(element, b"aboveAverage")
            .is_some_and(|value| !is_true(&value)),
        is_equal_average: flag(b"equalAverage"),
        standard_deviations: get_attr_str(element, b"stdDev")
            .and_then(|value| value.parse().ok())
            .unwrap_or(0),
        format: get_attr_str(element, b"dxfId")
            .and_then(|id| formats.get(id.parse::<usize>().ok()?).cloned())
            .unwrap_or_default(),
        ..CondFmtRule::default()
    }
}

/// Read what stands between the tags of a `<cfRule>`.
///
/// The main part and the extension differ in two ways: the extension states
/// its formulas and thresholds as `<xm:f>` children and its format inline.
fn read_rule_content(reader: &mut Reader<&[u8]>, rule: &mut CondFmtRule) {
    let mut is_in_threshold: bool = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"formula" | b"f" => {
                    let Some(text) = element_text(reader, &element) else {
                        continue;
                    };
                    match rule.thresholds.last_mut() {
                        Some(threshold) if is_in_threshold => threshold.value = text,
                        _ => rule.formulas.push(text),
                    }
                }
                b"id" => rule.id = element_text(reader, &element).unwrap_or_default(),
                b"dxf" => rule.format = DifferentialFormat::read(reader),
                name => {
                    is_in_threshold = name == b"cfvo";
                    read_rule_element(&element, rule);
                }
            },
            Ok(Event::Empty(element)) => read_rule_element(&element, rule),
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"cfRule" => return,
                b"cfvo" => is_in_threshold = false,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => return,
            _ => {}
        }
    }
}

fn read_rule_element(element: &BytesStart<'_>, rule: &mut CondFmtRule) {
    match element.local_name().as_ref() {
        b"cfvo" => rule.thresholds.push(Threshold {
            kind: get_attr_str(element, b"type").unwrap_or_default(),
            value: get_attr_str(element, b"val").unwrap_or_default(),
            is_open: get_attr_str(element, b"gte").is_some_and(|value| !is_true(&value)),
        }),
        b"color" => rule.colors.push(RawColor::read(element)),
        b"dataBar" => {
            let length = |name: &[u8]| get_attr_str(element, name)?.parse().ok();
            rule.min_length = length(b"minLength");
            rule.max_length = length(b"maxLength");
            rule.hides_value = hides_value(element);
            rule.bar = Some(BarStyle::read(element));
        }
        b"iconSet" => {
            rule.icon_set = get_attr_str(element, b"iconSet").unwrap_or_default();
            rule.is_reversed =
                get_attr_str(element, b"reverse").is_some_and(|value| is_true(&value));
            rule.hides_value = hides_value(element);
        }
        b"cfIcon" => rule.custom_icons.push((
            get_attr_str(element, b"iconSet").unwrap_or_default(),
            get_attr_str(element, b"iconId")
                .and_then(|value| value.parse().ok())
                .unwrap_or(0),
        )),
        _ => {
            if let Some(bar) = &mut rule.bar {
                bar.read_color(element);
            }
        }
    }
}

fn hides_value(element: &BytesStart<'_>) -> bool {
    get_attr_str(element, b"showValue").is_some_and(|value| !is_true(&value))
}

/// The text of an element whose start tag has just been read, with its entity
/// references resolved.
fn element_text(reader: &mut Reader<&[u8]>, element: &BytesStart<'_>) -> Option<String> {
    let name = element.name().to_owned();
    let raw = reader.read_text(name).ok()?;
    let raw = raw.decode().ok()?;
    Some(quick_xml::escape::unescape(&raw).ok()?.into_owned())
}

/// The rules of one worksheet, and the workbook whose cells they refer to.
pub(crate) struct SheetCondFmts<'a> {
    pub(super) book: &'a umya_spreadsheet::Spreadsheet,
    /// In the order they apply, the one that wins first.
    pub(super) rules: Vec<CondFmtRule>,
}

/// Read the conditional formats of every worksheet, keyed by its name.
pub(crate) fn read_cond_fmts<'a>(
    data: &[u8],
    book: &'a umya_spreadsheet::Spreadsheet,
) -> HashMap<String, SheetCondFmts<'a>> {
    let formats: Vec<DifferentialFormat> = crate::parser::open_zip(data)
        .ok()
        .and_then(|mut archive| read_zip_text(&mut archive, "xl/styles.xml"))
        .map(|styles_xml| read_differential_formats(&styles_xml))
        .unwrap_or_default();
    worksheets_map(data, |worksheet_xml| {
        let mut rules: Vec<CondFmtRule> = read_rules(worksheet_xml, &formats);
        // Of two rules with one priority the first in the part wins.
        rules.sort_by_key(|rule| rule.priority);
        (!rules.is_empty()).then_some(SheetCondFmts { book, rules })
    })
}
