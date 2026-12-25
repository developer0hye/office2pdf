//! Keep each equation of a DOCX package at its place in the text.
//!
//! docx-rs skips `m:oMath`, so a paragraph it reads does not show where its
//! equations stand (issue #2859). [`mark_equations`] therefore replaces every
//! equation of the package with a run that holds a mark, before docx-rs and the
//! raw-XML scans read it. [`Equations::set_in`] puts the equations in place of
//! their marks once the document is converted.

use std::borrow::Cow;
use std::collections::HashMap;
use std::io::{Cursor, Read};

use quick_xml::Reader;
use quick_xml::events::Event;
use zip::ZipArchive;

use super::omml::{ARRAY_LINE_STYLE, omml_to_typst};
use super::xml_util::get_attr_str;
use crate::error::ConvertError;
use crate::ir::{
    Alignment, Block, FixedElementKind, HFInline, HeaderFooter, HeaderFooterShapeContent,
    InlineTextBox, Insets, MathEquation, Page, Paragraph, ParagraphStyle, Run, Table,
};

/// The characters around the number of an equation in its mark. Unicode keeps
/// both for the internal use of a program, so document text does not hold them.
const MARK_OPEN: char = '\u{FDD0}';
const MARK_CLOSE: char = '\u{FDD1}';

/// The equations of a package, in the order of the numbers in their marks.
#[derive(Default)]
pub(super) struct Equations(Vec<MathEquation>);

/// Replace every equation of the package `data` with a mark.
pub(super) fn mark_equations(data: &[u8]) -> Result<(Cow<'_, [u8]>, Equations), ConvertError> {
    let mut equations = Equations::default();
    let Ok(mut archive) = super::open_zip(data) else {
        return Ok((Cow::Borrowed(data), equations));
    };
    let mut parts: HashMap<String, Vec<u8>> = HashMap::new();
    let names: Vec<String> = (0..archive.len())
        .filter_map(|index| Some(archive.by_index_raw(index).ok()?.name().ok()?.into_owned()))
        .filter(|name| holds_story_text(name))
        .collect();
    for name in names {
        if let Some(marked) = read_part(&mut archive, &name)
            .filter(|xml| xml.contains("oMath"))
            .and_then(|xml| equations.mark_part(&xml))
        {
            parts.insert(name, marked.into_bytes());
        }
    }
    if parts.is_empty() {
        return Ok((Cow::Borrowed(data), equations));
    }
    let default_alignment: Option<Alignment> = read_part(&mut archive, "word/settings.xml")
        .and_then(|settings| equation_alignment(&settings, b"defJc"));
    for equation in &mut equations.0 {
        equation.alignment = equation
            .alignment
            .or(default_alignment)
            .or(Some(Alignment::Center));
    }
    tracing::debug!(
        format = "DOCX",
        equations = equations.0.len(),
        parts = parts.len(),
        "Marked the equations of the package"
    );
    let marked: Vec<u8> = super::replace_zip_parts(&mut archive, &parts)?;
    Ok((Cow::Owned(marked), equations))
}

fn read_part(archive: &mut ZipArchive<Cursor<&[u8]>>, name: &str) -> Option<String> {
    let mut xml = String::new();
    archive.by_name(name).ok()?.read_to_string(&mut xml).ok()?;
    Some(xml)
}

/// Whether the part `name` holds paragraphs that this converter reads.
fn holds_story_text(name: &str) -> bool {
    name.strip_prefix("word/")
        .and_then(|name| name.strip_suffix(".xml"))
        .is_some_and(|part| {
            matches!(part, "document" | "footnotes" | "endnotes")
                || part.starts_with("header")
                || part.starts_with("footer")
        })
}

impl Equations {
    /// `xml` with its equations replaced by marks, or `None` for a part that is
    /// not well-formed, which is left for docx-rs to report.
    fn mark_part(&mut self, xml: &str) -> Option<String> {
        // The reader does not count a byte order mark in its positions.
        let (byte_order_mark, xml) =
            xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
        let mut reader = Reader::from_str(xml);
        let mut marked = String::with_capacity(byte_order_mark.len() + xml.len());
        marked.push_str(byte_order_mark);
        let mut copied: usize = 0;
        // The open paragraphs and elements that hold paragraphs: whether each
        // is a paragraph, and its namespace prefix with the colon.
        let mut open: Vec<(bool, &str)> = Vec::new();
        loop {
            let start: usize = reader.buffer_position() as usize;
            match reader.read_event().ok()? {
                Event::Start(element) => match element.local_name().as_ref() {
                    name @ (b"oMathPara" | b"oMath") => {
                        let is_para: bool = name == b"oMathPara";
                        let inner = reader.read_text(element.name()).ok()?;
                        marked.push_str(xml.get(copied..start)?);
                        copied = reader.buffer_position() as usize;
                        let (in_paragraph, prefix) = open.last().copied().unwrap_or_default();
                        let runs: String =
                            self.mark_equation(&inner.decode().ok()?, is_para, prefix);
                        if in_paragraph || runs.is_empty() {
                            marked.push_str(&runs);
                        } else {
                            // An equation may stand beside the paragraphs.
                            marked.push_str(&format!("<{prefix}p>{runs}</{prefix}p>"));
                        }
                    }
                    name if holds_paragraph_content(name) => {
                        let tag: usize = xml.get(start..)?.find('<')? + start + 1;
                        let prefix_len: usize = element.name().as_ref().len() - name.len();
                        open.push((name == b"p", xml.get(tag..tag + prefix_len)?));
                    }
                    _ => {}
                },
                Event::End(element) if holds_paragraph_content(element.local_name().as_ref()) => {
                    open.pop();
                }
                Event::Eof => break,
                _ => {}
            }
        }
        marked.push_str(xml.get(copied..)?);
        Some(marked)
    }

    /// The runs that stand for the content of an `m:oMathPara` or an `m:oMath`.
    fn mark_equation(&mut self, inner: &str, is_para: bool, prefix: &str) -> String {
        let (properties, inner) = lift_run_properties(inner);
        let inner: &str = &inner;
        let properties: String = if properties.is_empty() {
            properties
        } else {
            format!("<{prefix}rPr>{properties}</{prefix}rPr>")
        };
        let alignment: Option<Alignment> =
            is_para.then(|| equation_alignment(inner, b"jc")).flatten();
        let lines: Vec<String> = if is_para {
            equation_para_lines(inner)
        } else {
            equation_lines(inner)
        };
        if lines.iter().all(String::is_empty) {
            return String::new();
        }
        let mut runs = String::new();
        for (index, content) in lines.into_iter().enumerate() {
            if index > 0 {
                runs.push_str(&format!("<{prefix}r><{prefix}br/></{prefix}r>"));
            }
            if !content.is_empty() {
                runs.push_str(&format!(
                    "<{prefix}r>{properties}<{prefix}t>{MARK_OPEN}{}{MARK_CLOSE}</{prefix}t></{prefix}r>",
                    self.0.len()
                ));
                self.0.push(MathEquation {
                    content,
                    display: false,
                    alignment,
                });
            }
        }
        runs
    }

    /// Put the equations in place of their marks.
    pub(super) fn set_in(&self, pages: &mut [Page]) {
        if self.0.is_empty() {
            return;
        }
        for page in pages {
            let (Page::Flow(flow) | Page::FlowContinuous(flow)) = page else {
                continue;
            };
            self.set_in_blocks(&mut flow.content);
            for story in [
                &mut flow.header,
                &mut flow.footer,
                &mut flow.first_header,
                &mut flow.first_footer,
            ]
            .into_iter()
            .flatten()
            {
                self.set_in_story(story);
            }
        }
    }

    fn set_in_story(&self, story: &mut HeaderFooter) {
        for paragraph in &mut story.paragraphs {
            // A page number or a tab is text beside the equations around it.
            let holds_only_runs: bool = paragraph
                .elements
                .iter()
                .all(|element| matches!(element, HFInline::Run(_)));
            let mut elements: Vec<HFInline> = Vec::new();
            let mut runs: Vec<Run> = Vec::new();
            for element in std::mem::take(&mut paragraph.elements) {
                match element {
                    HFInline::Run(run) => runs.push(run),
                    other => {
                        self.set_in_runs(&mut runs);
                        set_equation_style(&mut runs);
                        elements.extend(runs.drain(..).map(HFInline::Run));
                        elements.push(other);
                    }
                }
            }
            self.set_in_runs(&mut runs);
            if holds_only_runs && !paragraph.style.has_inline_list_number {
                display_equations_alone_on_a_line(&mut runs, &mut paragraph.style);
            }
            set_equation_style(&mut runs);
            elements.extend(runs.into_iter().map(HFInline::Run));
            paragraph.elements = elements;
        }
        for shape in &mut story.shapes {
            if let HeaderFooterShapeContent::Table(table) = &mut shape.content {
                self.set_in_table(table);
            }
        }
    }

    fn set_in_blocks(&self, blocks: &mut [Block]) {
        for block in blocks {
            match block {
                Block::Paragraph(paragraph) => self.set_in_paragraph(paragraph),
                Block::Caption(caption) => {
                    self.set_in_paragraph(&mut caption.paragraph);
                    caption.entry_text = without_marks(&caption.entry_text);
                }
                Block::Table(table) => self.set_in_table(table),
                Block::FloatingTable(table) => self.set_in_table(&mut table.table),
                Block::FloatingTextBox(text_box) => self.set_in_blocks(&mut text_box.content),
                Block::TextFrame(frame) => self.set_in_blocks(&mut frame.content),
                Block::List(list) => {
                    for item in &mut list.items {
                        for paragraph in &mut item.content {
                            self.set_in_runs(&mut paragraph.runs);
                            set_equation_style(&mut paragraph.runs);
                        }
                    }
                }
                Block::DrawingGroup(group) => {
                    for element in &mut group.elements {
                        match &mut element.kind {
                            FixedElementKind::TextBox(text_box) => {
                                self.set_in_blocks(&mut text_box.content);
                            }
                            FixedElementKind::Table(table) => self.set_in_table(table),
                            FixedElementKind::Image(_)
                            | FixedElementKind::Shape(_)
                            | FixedElementKind::SmartArt(_)
                            | FixedElementKind::Chart(_) => {}
                        }
                    }
                }
                Block::Image(_)
                | Block::InlineImages(_)
                | Block::FloatingImage(_)
                | Block::FloatingShape(_)
                | Block::MathEquation(_)
                | Block::Chart(_)
                | Block::TableOfContents(_)
                | Block::PageBreak
                | Block::ColumnBreak => {}
            }
        }
    }

    fn set_in_table(&self, table: &mut Table) {
        for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
            self.set_in_blocks(&mut cell.content);
        }
    }

    fn set_in_paragraph(&self, paragraph: &mut Paragraph) {
        self.set_in_runs(&mut paragraph.runs);
        // The number of a list paragraph is text on its line.
        if !paragraph.style.has_inline_list_number {
            display_equations_alone_on_a_line(&mut paragraph.runs, &mut paragraph.style);
        }
        set_equation_style(&mut paragraph.runs);
    }

    /// Put the equations in place of their marks in `runs`, in the line.
    fn set_in_runs(&self, runs: &mut Vec<Run>) {
        for run in runs.iter_mut() {
            if let Some(note) = &mut run.footnote {
                self.set_in_runs(note);
                set_equation_style(note);
            }
            if let Some(inline_box) = &mut run.inline_box {
                self.set_in_blocks(&mut inline_box.content);
            }
        }
        if runs.iter().any(|run| run.text.contains(MARK_OPEN)) {
            *runs = std::mem::take(runs)
                .into_iter()
                .flat_map(|run| self.split_at_marks(run))
                .collect();
        }
    }

    /// `run` with a run of its own for each equation marked in its text.
    fn split_at_marks(&self, run: Run) -> Vec<Run> {
        let mut split: Vec<Run> = Vec::new();
        let mut text = String::new();
        let mut rest: &str = &run.text;
        while let Some((before, number, after)) = split_at_mark(rest) {
            text.push_str(before);
            rest = after;
            let Some(equation) = self.0.get(number) else {
                continue;
            };
            if !text.is_empty() {
                split.push(Run {
                    text: std::mem::take(&mut text),
                    ..run.clone()
                });
            }
            split.push(Run {
                text: String::new(),
                inline_box: Some(Box::new(InlineTextBox {
                    content: vec![Block::MathEquation(equation.clone())],
                    width: 0.0,
                    height: 0.0,
                    padding: Insets::default(),
                    stroke: None,
                    fill: None,
                })),
                ..run.clone()
            });
        }
        text.push_str(rest);
        if !text.is_empty() || split.is_empty() {
            split.push(Run { text, ..run });
        }
        split
    }
}

/// The colour and the size that everything in an equation states, as they stand in the
/// `w:rPr`, and the equation without them. The run that takes the place of the equation
/// gets them, so that they reach its bars and brackets and the height of its line. The
/// first part is empty where they differ: then each run of the equation keeps its own.
///
/// `m:ctrlPr` states them for the bar of a fraction, a bracket, a root or a large
/// operator. A structure without it has those of the paragraph.
fn lift_run_properties(inner: &str) -> (String, Cow<'_, str>) {
    let mut reader = Reader::from_str(inner);
    let mut stated: Vec<(&str, &str)> = Vec::new();
    let mut open: Option<(&str, &str)> = None;
    let mut ranges: Vec<std::ops::Range<usize>> = Vec::new();
    let mut structures: usize = 0;
    let mut controls: usize = 0;
    loop {
        let start: usize = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"r" => open = Some(("", "")),
                b"ctrlPr" => {
                    controls += 1;
                    open = Some(("", ""));
                }
                name if STRUCTURES.contains(&name) => structures += 1,
                _ => {}
            },
            Ok(Event::End(element))
                if matches!(element.local_name().as_ref(), b"r" | b"ctrlPr") =>
            {
                stated.extend(open.take());
            }
            Ok(Event::Empty(element)) => {
                let Some((color, size)) = open.as_mut() else {
                    continue;
                };
                let range = start..reader.buffer_position() as usize;
                match element.local_name().as_ref() {
                    b"color" => *color = &inner[range.clone()],
                    b"sz" => *size = &inner[range.clone()],
                    _ => continue,
                }
                ranges.push(range);
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(_) => {}
        }
    }
    let agreed: Option<(&str, &str)> = stated
        .first()
        .copied()
        .filter(|first| controls >= structures && stated.iter().all(|other| other == first));
    let Some((color, size)) = agreed.filter(|_| !ranges.is_empty()) else {
        return (String::new(), Cow::Borrowed(inner));
    };
    let mut rest = String::with_capacity(inner.len());
    let mut copied: usize = 0;
    for range in ranges {
        rest.push_str(&inner[copied..range.start]);
        copied = range.end;
    }
    rest.push_str(&inner[copied..]);
    (format!("{color}{size}"), Cow::Owned(rest))
}

/// The elements of an equation that draw a sign of their own or place their parts, and
/// so have an `m:ctrlPr`.
const STRUCTURES: [&[u8]; 19] = [
    b"acc",
    b"bar",
    b"borderBox",
    b"box",
    b"d",
    b"eqArr",
    b"f",
    b"func",
    b"groupChr",
    b"limLow",
    b"limUpp",
    b"m",
    b"nary",
    b"phant",
    b"rad",
    b"sPre",
    b"sSub",
    b"sSubSup",
    b"sSup",
];

/// Whether paragraphs stand directly in an element, or runs in the paragraph.
fn holds_paragraph_content(local_name: &[u8]) -> bool {
    matches!(
        local_name,
        b"p" | b"body" | b"tc" | b"txbxContent" | b"hdr" | b"ftr" | b"footnote" | b"endnote"
    )
}

/// `text` split at its first mark: before it, its number, and after it.
fn split_at_mark(text: &str) -> Option<(&str, usize, &str)> {
    let (before, rest) = text.split_once(MARK_OPEN)?;
    let (number, after) = rest.split_once(MARK_CLOSE)?;
    Some((before, number.parse().unwrap_or(usize::MAX), after))
}

fn without_marks(text: &str) -> String {
    let mut kept = String::new();
    let mut rest: &str = text;
    while let Some((before, _, after)) = split_at_mark(rest) {
        kept.push_str(before);
        rest = after;
    }
    kept + rest
}

fn run_equation(run: &Run) -> Option<&MathEquation> {
    match run.inline_box.as_deref()?.content.as_slice() {
        [Block::MathEquation(equation)] => Some(equation),
        _ => None,
    }
}

fn run_equation_mut(run: &mut Run) -> Option<&mut MathEquation> {
    match run.inline_box.as_deref_mut()?.content.as_mut_slice() {
        [Block::MathEquation(equation)] => Some(equation),
        _ => None,
    }
}

/// Make the equations of each line that holds nothing else one displayed
/// equation, as Word does. It does not matter whether the file has them in an
/// `m:oMathPara`: with text beside it, that is set in the line too.
fn display_equations_alone_on_a_line(runs: &mut Vec<Run>, style: &mut ParagraphStyle) {
    let mut lines: Vec<(Vec<usize>, bool)> = vec![(Vec::new(), true)];
    for (index, run) in runs.iter().enumerate() {
        let is_equation: bool = run_equation(run).is_some();
        let is_object: bool = run.footnote.is_some() || run.inline_box.is_some();
        for (part, text) in run.text.split('\n').enumerate() {
            if part > 0 {
                lines.push((Vec::new(), true));
            }
            if let Some((equations, is_alone)) = lines.last_mut() {
                if is_equation {
                    equations.push(index);
                } else {
                    *is_alone &= text.is_empty() && !is_object;
                }
            }
        }
    }
    let mut displayed: usize = 0;
    let mut joined: Vec<usize> = Vec::new();
    for (equations, is_alone) in &lines {
        let Some((&first, others)) = equations.split_first().filter(|_| *is_alone) else {
            continue;
        };
        let content: Vec<String> = equations
            .iter()
            .filter_map(|&index| run_equation(&runs[index]))
            .map(|equation| equation.content.clone())
            .collect();
        if let Some(equation) = run_equation_mut(&mut runs[first]) {
            equation.content = content.join(" ");
            equation.display = true;
            displayed += 1;
        }
        joined.extend(others);
    }
    if displayed == 0 {
        return;
    }
    let mut index: usize = 0;
    runs.retain(|_| {
        index += 1;
        !joined.contains(&(index - 1))
    });
    // Word starts a displayed equation at the paragraph's indent, also on the
    // first line.
    if lines[0].1 && !lines[0].0.is_empty() {
        style.indent_first_line = None;
    }
    // An equation that is the whole paragraph can break across lines, which the
    // alignment of the paragraph then seats.
    if let [run] = runs.as_mut_slice()
        && let Some(equation) = run_equation_mut(run)
    {
        style.alignment = equation.alignment.take();
    }
}

/// Replace [`ARRAY_LINE_STYLE`] in the equations of `runs` with the style each is set in.
fn set_equation_style(runs: &mut [Run]) {
    for equation in runs.iter_mut().filter_map(run_equation_mut) {
        let style: &str = if equation.display {
            "display"
        } else {
            "inline"
        };
        equation.content = equation.content.replace(ARRAY_LINE_STYLE, style);
    }
}

/// The justification an `m:jc` or `m:defJc` named `element` states in `xml`.
///
/// TODO(#2865): `centerGroup` centres the widest line and starts the others
/// where it starts; the lines are centred one by one instead.
fn equation_alignment(xml: &str, element: &[u8]) -> Option<Alignment> {
    let mut reader = Reader::from_str(xml);
    loop {
        match reader.read_event().ok()? {
            Event::Start(found) | Event::Empty(found) if found.local_name().as_ref() == element => {
                return match get_attr_str(&found, b"val")?.as_str() {
                    "left" => Some(Alignment::Left),
                    "right" => Some(Alignment::Right),
                    _ => Some(Alignment::Center),
                };
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// The lines of an `m:oMathPara`, in Typst math. Equations beside each other
/// share a line.
fn equation_para_lines(inner: &str) -> Vec<String> {
    let mut lines: Vec<String> = Vec::new();
    let mut reader = Reader::from_str(inner);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) if element.local_name().as_ref() == b"oMath" => {
                let Some(equation) = reader
                    .read_text(element.name())
                    .ok()
                    .and_then(|equation| Some(equation.decode().ok()?.into_owned()))
                else {
                    break;
                };
                let mut added = equation_lines(&equation).into_iter();
                if let Some(last) = lines.last_mut() {
                    let first: String = added.next().unwrap_or_default();
                    if !last.is_empty() && !first.is_empty() {
                        last.push(' ');
                    }
                    last.push_str(&first);
                }
                lines.extend(added);
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(_) => {}
        }
    }
    lines
}

/// The content of an `m:oMath` in Typst math, split after each run that holds
/// a line break and stands directly in the equation.
fn equation_lines(inner: &str) -> Vec<String> {
    let mut reader = Reader::from_str(inner);
    let mut lines: Vec<String> = Vec::new();
    let mut line_start: usize = 0;
    let mut depth: usize = 0;
    let mut breaks_after_run = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(_)) => depth += 1,
            Ok(Event::Empty(element)) if element.local_name().as_ref() == b"br" && depth == 1 => {
                breaks_after_run = true;
            }
            Ok(Event::End(_)) => {
                depth = depth.saturating_sub(1);
                if depth == 0 && std::mem::take(&mut breaks_after_run) {
                    let end: usize = reader.buffer_position() as usize;
                    lines.push(omml_to_typst(&inner[line_start..end]));
                    line_start = end;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(_) => {}
        }
    }
    lines.push(omml_to_typst(&inner[line_start..]));
    lines
}

#[cfg(test)]
#[path = "docx_math_tests.rs"]
mod tests;
