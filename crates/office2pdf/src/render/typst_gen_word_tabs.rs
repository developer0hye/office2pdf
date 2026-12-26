//! Where the tabs of a Word paragraph land, and how far their text may reach.
//!
//! Measured in Word 16.118.1 for Mac (issues #2341 and #2944):
//!
//! - A tab advances from where its line really ends, also when the text before
//!   it fills several lines.
//! - A stop between the paragraph's right indent and the margin holds, and the
//!   text at it may reach the margin. From compatibility mode 15, an aligned
//!   stop past the margin acts as one at the line's end.
//! - Text at a centre or decimal stop moves left where it would pass that
//!   reach.
//! - A tab whose first word does not fit moves to the next line with that word.
//! - Below compatibility mode 15, the text at a stop on or past the line's end
//!   runs on without a limit, also at a default stop that a tab at the line's
//!   end leads to.
//!
//! TODO(partial fields): text at an aligned stop that fits only in part starts
//! right after the text before the tab. Word aligns the words that do fit.

use super::*;

/// The Typst function that [`write_word_tabs`] calls.
const WORD_TABS_FUNCTION: &str = "word-tabs";

/// The reach of a stop that has none, far wider than any page.
const UNLIMITED_REACH_PT: f64 = 100_000.0;

/// Write the function that lays out the tabs of a Word paragraph, before the
/// text of a document that has one.
///
/// All positions count from the edge that the stops count from. `first` and
/// `next` are where the first and the later lines start, `end` where each one
/// ends.
///
/// Everything is measured before the paragraph is laid out. A position read
/// from the layout would take one more pass of Typst for every tab after a line
/// that broke by itself, and Typst gives up after five passes.
pub(in super::super) fn write_word_tabs_preamble(out: &mut String) {
    let _ = writeln!(out, "#let {WORD_TABS_FUNCTION}{WORD_TABS_BODY}");
}

const WORD_TABS_BODY: &str = r#"(first, next, end, margin, default, stops, mark, head, fields) = context {
  let slack = 0.01pt
  // `measure` leaves out a space that ends its content.
  let extent(body) = measure([#body#box(width: 0pt)]).width
  // Where the last line of `body` ends, when the first one starts at `start`.
  // A row of boxes after the text, each of its own height, shows by the height
  // of the whole how many of them that line still holds. Each round splits the
  // next box into smaller ones.
  let line-end(start, body) = {
    let stop = start + extent(body)
    if stop <= end + slack { return (pen: stop, wraps: false) }
    let split = 32
    let unit = 100000pt
    let used = 0pt
    let step = (end - next) * 0.9999 / split
    let boxes = split
    for _ in range(3) {
      let rows = calc.floor(measure(width: end - next)[
        #set par(linebreaks: "simple")
        #h(start - next)#body#box(width: used)#for i in range(boxes) { box(width: step, height: (boxes - i) * unit) }
      ].height / unit)
      if rows > boxes { used += (2 * boxes - rows) * step }
      step /= split
      boxes = split + 1
    }
    // A pen a little too far right cannot push the text after it off the line.
    (pen: end - used, wraps: true)
  }
  let place(pen, field) = {
    let width = measure(field.text).width
    let stop = stops.find(stop => pen + slack < stop.at)
    if stop == none {
      let start = pen + default.width - calc.rem-euclid((pen + slack).pt(), default.width.pt()) * 1pt + slack
      let is-past = pen >= end - slack
      return (start: start, width: width, reach: if is-past { default.reach-past-end } else { end }, leader: none)
    }
    let start = if stop.align == "left" { stop.target } else {
      let before = if stop.align == "right" { width } else if stop.align == "center" { width / 2 } else {
        measure(field.at("anchor", default: field.text)).width
      }
      calc.min(stop.target - before, stop.reach - width)
    }
    (start: calc.max(pen, start), width: width, reach: stop.reach, leader: stop.leader)
  }
  let tab(pen, field, opens, is-last) = {
    let spot = place(pen, field)
    let breaks = not opens and spot.start + measure(field.lead).width > spot.reach + slack
    if breaks {
      pen = next
      spot = place(pen, field)
    }
    let gap = spot.start - pen
    let fill = if spot.leader == none { h(gap) } else { box(width: gap, repeat(field.leaders.at(spot.leader))) }
    let stop = spot.start + spot.width
    let text = [#fill#field.text]
    let overhangs = stop > end + slack and stop <= spot.reach + slack
    if overhangs {
      // The line must not see the part past its end, or it would break there.
      let past = calc.max(0pt, pen - end)
      text = box(width: calc.max(0pt, end - pen - slack), box(width: past + gap + spot.width + slack, [#h(past)#text]))
    } else if spot.start > end {
      // Only the first words fit. TODO(partial fields): all go to the next line.
      text = [#box(width: calc.max(0pt, end - pen - slack), box(width: gap, fill))#field.text]
    }
    let wraps = stop > end + slack and not overhangs
    let spaces = field.at("spaces", default: none)
    if spaces != none {
      stop += extent([#box(width: 0pt)#spaces])
      // Spaces at the end of a line do not move the text before them.
      if wraps or stop <= end { text = [#text#spaces] }
    }
    let line = if is-last { (pen: end, wraps: false) } else if "tail" in field { line-end(next, field.tail) } else if wraps {
      line-end(calc.min(spot.start, end), [#field.text#spaces])
    } else { (pen: stop, wraps: false) }
    (body: [#text#field.at("rest", default: none)], breaks: breaks, ..line)
  }
  let line = if "tail" in head { line-end(next, head.tail) } else { line-end(first, head.text) }
  let wraps = line.wraps
  let body = none
  // A line that holds only tabs is as tall as their runs, the last one as tall
  // as the paragraph mark.
  let struts = none
  let starts-line = head.empty
  let only-tabs = starts-line
  for (index, field) in fields.enumerate() {
    line = tab(line.pen, field, starts-line, index == fields.len() - 1)
    wraps = wraps or line.wraps
    body = if line.breaks { [#body#if only-tabs { struts }#linebreak()#line.body] } else { [#body#line.body] }
    struts = if line.breaks { field.at("strut", default: none) } else { [#struts#field.at("strut", default: none)] }
    starts-line = "tail" in field and field.empty
    only-tabs = starts-line or ((only-tabs or line.breaks) and field.empty)
  }
  body = [#head.text#body#if only-tabs { if mark == none { struts } else { mark } }]
  // The lines that were measured have to break at the same places.
  if wraps { [#set par(linebreaks: "simple"); #body] } else { body }
}
"#;

/// A tab stop as the lines of one paragraph see it.
struct LineStop {
    /// The stop serves a pen before this position.
    at_pt: f64,
    /// What its text is aligned to.
    target_pt: f64,
    /// Where text at the stop has to end.
    reach_pt: f64,
}

impl LineStop {
    fn new(stop: &TabStop, end_pt: f64, margin_pt: f64, is_legacy: bool) -> Self {
        let at_pt: f64 = stop.position;
        let is_past = |edge_pt: f64| at_pt > edge_pt + 0.01;
        let (target_pt, reach_pt): (f64, f64) = if is_legacy && at_pt >= end_pt - 0.01 {
            (at_pt, UNLIMITED_REACH_PT)
        } else if !is_past(end_pt) {
            (at_pt, end_pt)
        } else if !is_past(margin_pt) {
            (at_pt, margin_pt)
        } else if stop.alignment == TabAlignment::Left {
            (at_pt, end_pt)
        } else {
            (end_pt, end_pt)
        };
        Self {
            at_pt,
            target_pt,
            reach_pt,
        }
    }
}

/// Write `runs`, which hold tabs, as a call of the function of
/// [`write_word_tabs_preamble`]. The `empty` of a part says whether its last
/// line holds nothing yet.
///
/// `end_pt` is where the paragraph's lines end. `mark_strut` gives the height
/// of a last line that holds only tabs. `write_runs` writes runs as the
/// paragraph's text.
#[allow(clippy::too_many_arguments)]
pub(super) fn write_word_tabs(
    out: &mut String,
    runs: &[Run],
    tab_stops: Option<&[TabStop]>,
    default_tab_width_pt: f64,
    lines: WordTabLines,
    end_pt: f64,
    mark_strut: Option<&str>,
    eojeol_wrap: EojeolWrap,
    mut write_runs: impl FnMut(&mut String, &[Run], EojeolWrap) -> Result<(), ConvertError>,
) -> Result<(), ConvertError> {
    let margin_pt: f64 = lines.margin_pt.unwrap_or(end_pt).max(end_pt);
    let is_legacy: bool = legacy_word_justification_is_active();
    let segments: Vec<Vec<Run>> = split_runs_on_tabs(runs);
    let tab_styles: Vec<&TextStyle> = tab_run_styles(runs);
    let struts: Vec<Run> = tab_strut_runs(&tab_styles);
    let mut write_entry = |out: &mut String, name: &str, runs: &[Run], eojeol_wrap: EojeolWrap| {
        let _ = write!(out, "{name}: [");
        write_runs(out, runs, eojeol_wrap)?;
        out.push_str("], ");
        Ok::<(), ConvertError>(())
    };

    let _ = write!(
        out,
        "#{WORD_TABS_FUNCTION}({}pt, {}pt, {}pt, {}pt, (width: {}pt, reach-past-end: {}pt), (",
        format_f64(lines.first_origin_pt),
        format_f64(lines.continuation_origin_pt),
        format_f64(end_pt),
        format_f64(margin_pt),
        format_f64(default_tab_width_pt),
        format_f64(if is_legacy {
            UNLIMITED_REACH_PT
        } else {
            end_pt
        }),
    );
    for stop in tab_stops.unwrap_or_default() {
        let line_stop = LineStop::new(stop, end_pt, margin_pt, is_legacy);
        let leader: String = tab_leader_text(stop.leader)
            .map_or_else(|| "none".to_string(), |text| format!("\"{text}\""));
        let _ = write!(
            out,
            "(at: {}pt, target: {}pt, reach: {}pt, align: \"{}\", leader: {leader}), ",
            format_f64(line_stop.at_pt),
            format_f64(line_stop.target_pt),
            format_f64(line_stop.reach_pt),
            match stop.alignment {
                TabAlignment::Left => "left",
                TabAlignment::Center => "center",
                TabAlignment::Right => "right",
                TabAlignment::Decimal => "decimal",
            },
        );
    }

    let head: &[Run] = &segments[0];
    match mark_strut {
        Some(strut) => {
            let _ = write!(out, "), [{strut}], ");
        }
        None => out.push_str("), none, "),
    }
    let head_tail: Option<Vec<Run>> = runs_after_last_break(head);
    let _ = write!(
        out,
        "(empty: {}, ",
        is_blank(head_tail.as_deref().unwrap_or(head))
    );
    let head_wrap: EojeolWrap = eojeol_wrap
        .for_start_of_first_line(head, lines.continuation_origin_pt - lines.first_origin_pt);
    write_entry(out, "text", head, head_wrap)?;
    if let Some(tail) = head_tail {
        write_entry(out, "tail", &tail, eojeol_wrap)?;
    }
    out.push_str("), (");
    for (index, segment) in segments[1..].iter().enumerate() {
        let TabField { text, spaces, rest } = TabField::of(segment);
        let tail: Option<Vec<Run>> = runs_after_last_break(&rest);
        let _ = write!(
            out,
            "(empty: {}, ",
            is_blank(tail.as_deref().unwrap_or(segment))
        );
        write_entry(out, "text", &text, eojeol_wrap)?;
        for (name, runs) in [("spaces", &spaces), ("rest", &rest)] {
            if !runs.is_empty() {
                write_entry(out, name, runs, eojeol_wrap)?;
            }
        }
        if let Some(tail) = tail {
            write_entry(out, "tail", &tail, eojeol_wrap)?;
        }
        write_entry(out, "lead", &tab_segment_lead_runs(&text), eojeol_wrap)?;
        if let Some(anchor) = extract_decimal_anchor_runs(&text, tab_stops) {
            // Measured for its width only, which a frame does not change.
            write_entry(out, "anchor", &anchor, EojeolWrap::Syllable)?;
        }
        if let Some(strut) = struts.get(index) {
            write_entry(out, "strut", std::slice::from_ref(strut), eojeol_wrap)?;
        }
        out.push_str("leaders: (:");
        let leaders = tab_leader_runs(tab_stops, tab_styles.get(index).copied());
        if !leaders.is_empty() {
            out.pop();
        }
        for (_, run) in leaders {
            write_entry(
                out,
                &format!("\"{}\"", run.text),
                std::slice::from_ref(&run),
                eojeol_wrap,
            )?;
        }
        out.push_str(")), ");
    }
    out.push_str("))");
    Ok(())
}

/// Whether `runs` add nothing to be seen to their line.
fn is_blank(runs: &[Run]) -> bool {
    runs.iter().all(|run| {
        run.footnote.is_none() && run.inline_box.is_none() && run.text.trim_matches(' ').is_empty()
    })
}

/// The text after a tab, up to the next one.
struct TabField {
    /// What the stop aligns.
    text: Vec<Run>,
    /// The spaces that end that text. A stop does not count them.
    spaces: Vec<Run>,
    /// What a line break moves to another line, with the break.
    rest: Vec<Run>,
}

impl TabField {
    fn of(segment: &[Run]) -> Self {
        let is_text = |run: &Run| run.footnote.is_none() && run.inline_box.is_none();
        let (index, offset): (usize, usize) = segment
            .iter()
            .enumerate()
            .filter(|(_, run)| is_text(run))
            .find_map(|(index, run)| Some((index, run.text.find('\n')?)))
            .unwrap_or((segment.len(), 0));
        let (line, rest): (Vec<Run>, Vec<Run>) = split_runs_at(segment, index, offset);

        let (mut index, mut offset): (usize, usize) = (line.len(), 0);
        while offset == 0 && index > 0 && is_text(&line[index - 1]) {
            index -= 1;
            offset = line[index].text.trim_end_matches(' ').len();
        }
        let (text, spaces): (Vec<Run>, Vec<Run>) = split_runs_at(&line, index, offset);
        Self { text, spaces, rest }
    }
}

/// Split `runs` before the byte `offset` of the run at `index`.
fn split_runs_at(runs: &[Run], index: usize, offset: usize) -> (Vec<Run>, Vec<Run>) {
    let mut before: Vec<Run> = runs[..index].to_vec();
    let mut after: Vec<Run> = runs[index..].to_vec();
    if offset > 0 {
        let head: Run = Run {
            text: after[0].text[..offset].to_string(),
            ..after[0].clone()
        };
        after[0].text.drain(..offset);
        if after[0].text.is_empty() {
            after.remove(0);
        }
        before.push(head);
    }
    (before, after)
}

/// What `runs` hold after their last line break, or `None` without one.
fn runs_after_last_break(runs: &[Run]) -> Option<Vec<Run>> {
    let (index, offset): (usize, usize) = runs
        .iter()
        .enumerate()
        .rev()
        .filter(|(_, run)| run.footnote.is_none() && run.inline_box.is_none())
        .find_map(|(index, run)| Some((index, run.text.rfind('\n')? + 1)))?;
    Some(split_runs_at(runs, index, offset).1)
}
