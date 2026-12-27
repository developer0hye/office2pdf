//! Automatic paragraph spacing: `w:beforeAutospacing` and `w:afterAutospacing`.
//!
//! Word gives a paragraph with the flag the margins of an HTML paragraph, whatever
//! `w:before` and `w:after` stand beside it, and the margins depend on where it stands
//! (see [`Flow::margins`]). docx-rs does not read the flags, so the paragraphs that have
//! one are given the resulting `w:before` and `w:after` before anything reads the package.

use std::collections::{HashMap, HashSet};
use std::ops::Range;

use super::xml_util::get_attr_str;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

/// The margin of an HTML paragraph in twentieths of a point: 14pt, for text of any size.
const AUTO_SPACING: u32 = 280;

/// The automatic spacing in the parts of a package.
pub(super) struct AutoSpacing {
    /// `None` where Word takes `w:before` and `w:after` as they stand.
    sheet: Option<StyleSheet>,
}

impl AutoSpacing {
    /// `styles` is `word/styles.xml` and `settings` is `word/settings.xml`.
    pub(super) fn new(styles: &str, settings: &str) -> Self {
        let is_off: bool = setting_is_on(settings, b"doNotUseHTMLParagraphAutoSpacing");
        Self {
            sheet: (!is_off).then(|| StyleSheet::scan(styles)),
        }
    }

    /// The part `xml` with the automatic spacing of its paragraphs stated, or `None`
    /// where nothing changes.
    pub(super) fn state_in(&self, xml: &str) -> Option<String> {
        self.sheet
            .as_ref()
            .filter(|sheet| sheet.states_auto_spacing || xml.contains("Autospacing"))
            .and_then(|sheet| state_in_part(xml, sheet))
    }
}

fn is_on(value: &str) -> bool {
    !matches!(value, "0" | "false" | "off")
}

fn setting_is_on(settings: &str, name: &[u8]) -> bool {
    let mut reader = Reader::from_str(settings);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element))
                if element.local_name().as_ref() == name =>
            {
                return get_attr_str(&element, b"val").is_none_or(|value| is_on(&value));
            }
            Ok(Event::Eof) | Err(_) => return false,
            Ok(_) => {}
        }
    }
}

/// What a `w:pPr` states of a paragraph, itself or in a style.
#[derive(Clone, Default)]
struct Properties {
    before: Option<bool>,
    after: Option<bool>,
    /// The list the paragraph is an item of. `0` takes it out of the list of its style.
    list: Option<String>,
    page_break_before: Option<bool>,
}

impl Properties {
    fn read(&mut self, element: &BytesStart<'_>) {
        match element.local_name().as_ref() {
            b"spacing" => {
                let flag = |name: &[u8]| get_attr_str(element, name).map(|value| is_on(&value));
                self.before = flag(b"beforeAutospacing").or(self.before);
                self.after = flag(b"afterAutospacing").or(self.after);
            }
            b"numId" => self.list = get_attr_str(element, b"val"),
            b"pageBreakBefore" => {
                self.page_break_before =
                    Some(get_attr_str(element, b"val").is_none_or(|value| is_on(&value)));
            }
            _ => {}
        }
    }

    /// These properties, and those of `below` where they state nothing.
    fn over(self, below: &Properties) -> Properties {
        Properties {
            before: self.before.or(below.before),
            after: self.after.or(below.after),
            list: self.list.or_else(|| below.list.clone()),
            page_break_before: self.page_break_before.or(below.page_break_before),
        }
    }
}

#[derive(Default)]
struct Style {
    based_on: Option<String>,
    properties: Properties,
}

#[derive(Default)]
struct StyleSheet {
    /// The styles by identifier. Those of paragraphs and tables are looked up here.
    styles: HashMap<String, Style>,
    default_paragraph_style: Option<String>,
    defaults: Properties,
    states_auto_spacing: bool,
}

impl StyleSheet {
    fn scan(xml: &str) -> Self {
        let mut sheet = StyleSheet {
            states_auto_spacing: xml.contains("Autospacing"),
            ..StyleSheet::default()
        };
        let mut reader = Reader::from_str(xml);
        let mut open: Option<(String, Style)> = None;
        let mut in_defaults = false;
        // Inside a `w:tblStylePr`, whose `w:pPr` is not the style's own.
        let mut in_conditional = false;
        loop {
            let event = reader.read_event();
            let is_start: bool = matches!(event, Ok(Event::Start(_)));
            match event {
                Ok(Event::Start(element) | Event::Empty(element)) => {
                    match element.local_name().as_ref() {
                        b"style" => {
                            let id: String = get_attr_str(&element, b"styleId").unwrap_or_default();
                            if get_attr_str(&element, b"type").as_deref() == Some("paragraph")
                                && get_attr_str(&element, b"default").is_some_and(|on| is_on(&on))
                                && sheet.default_paragraph_style.is_none()
                            {
                                sheet.default_paragraph_style = Some(id.clone());
                            }
                            open = Some((id, Style::default()));
                        }
                        b"tblStylePr" => in_conditional = is_start,
                        b"pPrDefault" => in_defaults = is_start,
                        b"basedOn" => {
                            if let Some((_, style)) = &mut open {
                                style.based_on = get_attr_str(&element, b"val");
                            }
                        }
                        _ => {
                            if let Some((_, style)) = open.as_mut().filter(|_| !in_conditional) {
                                style.properties.read(&element);
                            } else if in_defaults {
                                sheet.defaults.read(&element);
                            }
                        }
                    }
                }
                Ok(Event::End(element)) => match element.local_name().as_ref() {
                    b"style" => sheet.styles.extend(open.take()),
                    b"tblStylePr" => in_conditional = false,
                    b"pPrDefault" => in_defaults = false,
                    _ => {}
                },
                Ok(Event::Eof) | Err(_) => return sheet,
                Ok(_) => {}
            }
        }
    }

    /// What the style `id` and those it is based on state.
    fn style_properties(&self, id: Option<&str>) -> Properties {
        let mut properties = Properties::default();
        let mut seen: HashSet<&str> = HashSet::new();
        let mut next: Option<&str> = id;
        while let Some(style) = next
            .filter(|id| seen.insert(id))
            .and_then(|id| self.styles.get(id))
        {
            properties = properties.over(&style.properties);
            next = style.based_on.as_deref();
        }
        properties
    }

    /// The properties of a paragraph with its styles, in the order Word looks for them.
    fn resolve(&self, paragraph: &Paragraph) -> Properties {
        let style: Option<&str> = paragraph
            .style
            .as_deref()
            .filter(|id| self.styles.contains_key(*id))
            .or(self.default_paragraph_style.as_deref());
        paragraph
            .stated
            .clone()
            .over(&self.style_properties(style))
            .over(&self.style_properties(paragraph.table_style.as_deref()))
            .over(&self.defaults)
    }
}

/// A `w:p` of a part, and where its `w:spacing` stands or has to be put.
#[derive(Default)]
struct Paragraph {
    style: Option<String>,
    table_style: Option<String>,
    stated: Properties,
    /// A page break or a section break to a new page stands in the paragraph above.
    starts_page: bool,
    /// The last thing in the paragraph is a page break.
    ends_page: bool,
    /// The number of the section that ends with this paragraph.
    ends_section: Option<usize>,
    spacing: Option<Range<usize>>,
    /// The end of the start tag of `w:pPr`.
    in_properties: Option<usize>,
    /// The start tag of `w:p`.
    tag: Range<usize>,
    /// The namespace prefix with the colon.
    prefix: String,
}

/// The paragraphs and tables of a story, a cell or a text box, in their order.
#[derive(Default)]
struct Flow {
    is_cell: bool,
    /// The number of a paragraph, or `None` for a table.
    items: Vec<Option<usize>>,
}

/// The two margins of a paragraph that are automatic.
struct Margins {
    before: Option<u32>,
    after: Option<u32>,
}

impl Flow {
    /// The automatic margins of the paragraph at `index`, measured in Word for Mac 16.118.
    ///
    /// Items of the same list have none between them, also where the neighbour is not
    /// automatic. The first paragraph of a story, a cell or a page has none above it, and
    /// the last one of a cell none below it unless it is a list item.
    fn margins(&self, index: usize, paragraphs: &[Paragraph], of: &[Properties]) -> Margins {
        let list = |item: Option<&Option<usize>>| {
            item.copied()
                .flatten()
                .and_then(|number| of[number].list.as_deref())
                .filter(|list| *list != "0")
        };
        let number: Option<usize> = self.items[index];
        let own: Option<&str> = list(self.items.get(index));
        let above = index.checked_sub(1).and_then(|index| self.items.get(index));
        let below = self.items.get(index + 1);
        let starts: bool = above.is_none()
            || number.is_some_and(|number| {
                paragraphs[number].starts_page || of[number].page_break_before == Some(true)
            });
        let ends: bool = self.is_cell && below.is_none() && own.is_none();
        let margin = |none: bool| if none { 0 } else { AUTO_SPACING };
        let is_auto = |side: fn(&Properties) -> Option<bool>| {
            number.is_some_and(|number| side(&of[number]) == Some(true))
        };
        Margins {
            before: is_auto(|own| own.before)
                .then(|| margin(starts || own.is_some() && own == list(above))),
            after: is_auto(|own| own.after)
                .then(|| margin(ends || own.is_some() && own == list(below))),
        }
    }
}

/// `xml` with the automatic spacing of its paragraphs stated, or `None` where there is
/// none or the part is not well-formed, which is left for docx-rs to report.
fn state_in_part(xml: &str, sheet: &StyleSheet) -> Option<String> {
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let (paragraphs, flows) = scan_part(xml)?;
    let resolved: Vec<Properties> = paragraphs
        .iter()
        .map(|paragraph| sheet.resolve(paragraph))
        .collect();
    let mut edits: Vec<(Range<usize>, String)> = Vec::new();
    for flow in &flows {
        for (index, item) in flow.items.iter().enumerate() {
            let margins: Margins = flow.margins(index, &paragraphs, &resolved);
            if let Some(number) = item
                && (margins.before.is_some() || margins.after.is_some())
            {
                edits.push(paragraphs[*number].with_margins(xml, &margins)?);
            }
        }
    }
    if edits.is_empty() {
        return None;
    }
    edits.sort_by_key(|(range, _)| range.start);
    let mut stated = String::with_capacity(byte_order_mark.len() + xml.len() + edits.len() * 48);
    stated.push_str(byte_order_mark);
    let mut copied: usize = 0;
    for (range, text) in edits {
        stated.push_str(xml.get(copied..range.start)?);
        stated.push_str(&text);
        copied = range.end;
    }
    stated.push_str(xml.get(copied..)?);
    Some(stated)
}

impl Paragraph {
    /// The part of the paragraph to replace so that it states `margins`.
    fn with_margins(&self, xml: &str, margins: &Margins) -> Option<(Range<usize>, String)> {
        let prefix: &str = &self.prefix;
        let mut spacing: String = format!("<{prefix}spacing");
        for (name, margin) in [("before", margins.before), ("after", margins.after)] {
            if let Some(margin) = margin {
                spacing.push_str(&format!(" {prefix}{name}=\"{margin}\""));
            }
        }
        if let Some(range) = &self.spacing {
            let mut reader = Reader::from_str(xml.get(range.clone())?);
            let (Event::Start(element) | Event::Empty(element)) = reader.read_event().ok()? else {
                return None;
            };
            for attribute in element.attributes().flatten() {
                let name = attribute.key.local_name();
                let is_replaced = |side: &[u8], margin: Option<u32>| {
                    margin.is_some() && name.as_ref().starts_with(side)
                };
                if !is_replaced(b"before", margins.before) && !is_replaced(b"after", margins.after)
                {
                    let name = std::str::from_utf8(attribute.key.as_ref()).ok()?;
                    let value = std::str::from_utf8(&attribute.value).ok()?;
                    spacing.push_str(&format!(" {name}=\"{value}\""));
                }
            }
            let is_empty: bool = xml.get(range.clone())?.ends_with("/>");
            spacing.push_str(if is_empty { "/>" } else { ">" });
            return Some((range.clone(), spacing));
        }
        spacing.push_str("/>");
        if let Some(position) = self.in_properties {
            return Some((position..position, spacing));
        }
        let properties: String = format!("<{prefix}pPr>{spacing}</{prefix}pPr>");
        let tag: &str = xml.get(self.tag.clone())?;
        Some((
            self.tag.clone(),
            match tag.strip_suffix("/>") {
                Some(start) => format!("{start}>{properties}</{prefix}p>"),
                None => format!("{tag}{properties}"),
            },
        ))
    }
}

/// An element that is open where [`scan_part`] reads.
enum Open {
    Flow(usize),
    Paragraph(usize),
    Table(Option<String>),
}

fn scan_part(xml: &str) -> Option<(Vec<Paragraph>, Vec<Flow>)> {
    let mut reader = Reader::from_str(xml);
    let mut paragraphs: Vec<Paragraph> = Vec::new();
    let mut flows: Vec<Flow> = Vec::new();
    let mut open: Vec<Open> = Vec::new();
    // Whether each section starts on the page the one before it ends on.
    let mut sections: Vec<bool> = Vec::new();
    let mut skipped: usize = 0;
    let mut in_properties = false;
    let mut in_section = false;
    loop {
        let start: usize = reader.buffer_position() as usize;
        let event = reader.read_event().ok()?;
        let end: usize = reader.buffer_position() as usize;
        let (element, is_empty) = match event {
            Event::Start(element) => (element, false),
            Event::Empty(element) => (element, true),
            Event::End(element) => {
                match element.local_name().as_ref() {
                    name if is_skipped(name) => skipped -= 1,
                    _ if skipped > 0 => {}
                    b"pPr" => in_properties = false,
                    b"sectPr" => in_section = false,
                    b"p" | b"tbl" => drop(open.pop()),
                    name if is_flow(name) => drop(open.pop()),
                    _ => {}
                }
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let name = element.local_name();
        if is_skipped(name.as_ref()) {
            skipped += usize::from(!is_empty);
            continue;
        }
        if skipped > 0 {
            continue;
        }
        match name.as_ref() {
            b"p" | b"tbl" => {
                let is_paragraph: bool = name.as_ref() == b"p";
                let item: Option<usize> = is_paragraph.then_some(paragraphs.len());
                if let Some(Open::Flow(flow)) = open.last() {
                    flows[*flow].items.push(item);
                }
                if is_paragraph {
                    let prefix_len: usize = element.name().as_ref().len() - name.as_ref().len();
                    let tag: usize = xml.get(start..end)?.find('<')? + start;
                    paragraphs.push(Paragraph {
                        table_style: open
                            .iter()
                            .rev()
                            .find_map(|open| match open {
                                Open::Table(style) => Some(style.clone()),
                                _ => None,
                            })
                            .flatten(),
                        tag: tag..end,
                        prefix: xml.get(tag + 1..tag + 1 + prefix_len)?.to_string(),
                        ..Paragraph::default()
                    });
                }
                if !is_empty {
                    open.push(item.map_or(Open::Table(None), Open::Paragraph));
                }
            }
            name if is_flow(name) && !is_empty => {
                open.push(Open::Flow(flows.len()));
                flows.push(Flow {
                    is_cell: name == b"tc",
                    items: Vec::new(),
                });
            }
            b"tblStyle" => {
                if let Some(Open::Table(style)) = open.last_mut() {
                    *style = get_attr_str(&element, b"val");
                }
            }
            b"sectPr" => {
                if let Some(Open::Paragraph(number)) = open.last() {
                    paragraphs[*number].ends_section = Some(sections.len());
                }
                sections.push(false);
                in_section = !is_empty;
            }
            b"type" if in_section => {
                if let Some(is_continuous) = sections.last_mut() {
                    *is_continuous =
                        get_attr_str(&element, b"val").as_deref() == Some("continuous");
                }
            }
            other => {
                let Some(Open::Paragraph(number)) = open.last() else {
                    continue;
                };
                let paragraph: &mut Paragraph = &mut paragraphs[*number];
                match other {
                    b"pPr" if !is_empty => {
                        in_properties = true;
                        paragraph.in_properties = Some(end);
                    }
                    b"pStyle" => paragraph.style = get_attr_str(&element, b"val"),
                    b"br" => {
                        paragraph.ends_page =
                            get_attr_str(&element, b"type").as_deref() == Some("page");
                    }
                    b"t" | b"drawing" | b"tab" if !in_properties => paragraph.ends_page = false,
                    b"spacing" if in_properties => {
                        let tag: usize = xml.get(start..end)?.find('<')? + start;
                        paragraph.stated.read(&element);
                        paragraph.spacing = Some(tag..end);
                    }
                    _ if in_properties => paragraph.stated.read(&element),
                    _ => {}
                }
            }
        }
    }
    for flow in &flows {
        for items in flow.items.windows(2) {
            if let [Some(above), Some(below)] = *items {
                let next_page: bool = paragraphs[above].ends_section.is_some_and(|section| {
                    sections
                        .get(section + 1)
                        .is_some_and(|is_continuous| !is_continuous)
                });
                paragraphs[below].starts_page |= next_page || paragraphs[above].ends_page;
            }
        }
    }
    Some((paragraphs, flows))
}

/// Properties of a run or its mark, whose `w:spacing` is that of the letters, and those
/// from before a tracked change.
fn is_skipped(name: &[u8]) -> bool {
    matches!(
        name,
        b"rPr" | b"pPrChange" | b"sectPrChange" | b"tblPrChange"
    )
}

fn is_flow(name: &[u8]) -> bool {
    matches!(
        name,
        b"body" | b"tc" | b"hdr" | b"ftr" | b"footnote" | b"endnote" | b"txbxContent"
    )
}

#[cfg(test)]
#[path = "docx_auto_spacing_tests.rs"]
mod tests;
