//! The columns of a DOCX section that differ in width (issue #2273).
//!
//! Measured in Word 16.118 for Mac:
//!
//! - Text runs on from column to column and from page to page. The lines of a
//!   paragraph that crosses into another column break again at that column's
//!   width, and no single line of a paragraph stays alone on either side.
//! - Where a continuous section follows, the last page's columns are as short as
//!   the text allows, unless a column break stands on that page. The heights that
//!   are tried are multiples of the lowest line; where the first line is taller,
//!   it takes steps of 12pt from the lowest one until that line fits.
//! - A column break moves on from the column it stands in, wherever the text
//!   before it ended. At the start of a paragraph it takes a line there.
//! - A table without a width of its own is made as wide as its column (the parser does
//!   that). Another one that is wider runs into the next column. A picture ends in the
//!   middle of the gap.
//! - The section is as tall as its tallest column, with the space after that
//!   column's last paragraph. A `w:sep` rule stands in the middle of each gap
//!   between two columns that hold something, over that height.
//! - Of the space before the first paragraph of a column, the part shows that is
//!   larger than the space after the paragraph before it, and none at the top of a
//!   page. Where Word looks for the height of the last page's columns, it counts all
//!   of that space.
//!
//! The regions of Typst's own `columns` all have one width, so a function of the
//! markup measures what fits into each column and writes one grid for each page.
//!
//! TODO(#1874): a paragraph with tabs, an item of a list and a table row move to the
//! next column as a whole, and the notes of a page stand below all its columns at
//! full width. Word splits the first three and sets the notes in columns as well.

use std::collections::VecDeque;

use super::*;

/// The Typst function that [`write_unequal_columns`] calls.
const UNEQUAL_COLUMNS_FUNCTION: &str = "unequal-columns";

/// Which column the block being written goes into, as far as the breaks before it
/// tell: it decides where its tabs and shapes end.
pub(super) struct UnequalColumns {
    widths_pt: Vec<f64>,
    current: usize,
    /// The line that each column break to come takes, if it takes one.
    break_lines: VecDeque<Option<Paragraph>>,
}

/// How a section's columns stand on the page they start on.
pub(super) struct ColumnPlacement {
    /// Whether the section starts below other text of its first page.
    pub(super) continues_page: bool,
    /// How far right of the page's text area the section starts.
    pub(super) offset_pt: f64,
    /// The width of the page's text area, which its notes fill.
    pub(super) page_text_width_pt: f64,
}

/// Write the function that sets text in columns of several widths, before the text
/// of a document that has some.
///
/// `opens`, a parameter of that function, says that the first column starts at the
/// top of a page. Only where it does not is a position read from the layout: each
/// one costs a pass of Typst, which gives up after five.
pub(super) fn write_unequal_columns_preamble(out: &mut String) {
    let _ = writeln!(out, "#let {UNEQUAL_COLUMNS_FUNCTION}{UNEQUAL_COLUMNS_BODY}");
}

const UNEQUAL_COLUMNS_BODY: &str = r#"(top, height, opens, offset, note-width, widths, gaps, rule, balances, body) = {
  let slack = 0.00005pt
  let sequence-of = [*a* b].func()
  let styled-of = [#set par(leading: 0pt); a].func()
  let space-of = [ ].func()
  let wrappers = (block, par, align, pad, move, link, strong, emph, underline, overline, strike, highlight, super, sub, smallcaps)
  let unseen = (metadata, place, h, v, parbreak, state("a").update(0).func(), counter("a").update(0).func())
  let whole = "\u{FFFC}"

  // The rows of a table: its cells with the row each one starts in, and the
  // numbers of rows that no cell spans past.
  let rows-of(it) = {
    let free = (0,) * if type(it.columns) == array { it.columns.len() } else { it.columns }
    let (cells, lines, header) = ((), (), none)
    let (row, column, header-rows) = (0, 0, 0)
    for child in it.children {
      let is-header = child.func() == table.header
      if child.func() in (table.hline, table.vline) { lines.push(child) }
      let children = if is-header { child.children } else { (child,) }
      for cell in children.filter(child => child.func() == table.cell) {
        while free.at(column) > row {
          column += 1
          if column == free.len() { (row, column) = (row + 1, 0) }
        }
        let end = row + cell.at("rowspan", default: 1)
        for spanned in range(cell.at("colspan", default: 1)) { free.at(column + spanned) = end }
        cells.push((body: cell, start: row, end: end, is-header: is-header))
      }
      if is-header { (header, header-rows) = (child, calc.max(..free)) }
    }
    let count = calc.max(..free)
    let ends = range(calc.max(header-rows, 1), count).filter(end => cells.all(cell => cell.start >= end or cell.end <= end))
    (cells: cells, lines: lines, header: header, header-rows: header-rows, count: count, ends: ends)
  }

  // The text of `it`, with a stand-in for what stays whole. A cut is a position
  // in this text.
  let plain(it) = {
    let func = it.func()
    if func == text { it.text } else if func == space-of { " " } else if func == linebreak { "\n" }
    else if func == sequence-of { it.children.map(plain).join(default: "") }
    else if func == styled-of { plain(it.child) }
    else if func == block { plain(it.body) + "\n" }
    else if func in wrappers { plain(it.body) }
    else if func in unseen { "" }
    else if func in (list, enum) { range(it.children.len()).map(_ => whole).join("\n") }
    else if func == table {
      let rows = rows-of(it)
      range(1, rows.count + 1).map(end => if end in rows.ends { whole + "\n" } else { whole }).join(default: "")
    } else { whole }
  }

  let again(it, ..arguments) = {
    let fields = it.fields()
    for name in ("body", "children", "label") { let _ = fields.remove(name, default: none) }
    let first = if it.func() == align { (fields.remove("alignment"),) } else if it.func() == link { (fields.remove("dest"),) } else { () }
    let made = (it.func())(..first, ..fields, ..arguments)
    let label = it.at("label", default: none)
    if label == none { made } else { [#made#label] }
  }

  // The rows of a table before and after the row `end`; a repeated header opens
  // both parts.
  let cut-table(it, end) = {
    let rows = rows-of(it)
    let kept = if rows.header != none and rows.header.at("repeat", default: true) { rows.header-rows } else { 0 }
    let part(shown, map) = {
      let lines = rows.lines.map(line => {
        let fields = line.fields()
        if line.func() == table.vline {
          let (from, to) = (map(fields.at("start", default: 0)), map(if fields.at("end", default: none) == none { rows.count } else { fields.end }))
          if to > from { table.vline(..fields, start: from, end: to) }
        } else if shown(fields.y) or fields.y == end { table.hline(..fields, y: map(fields.y)) }
      })
      let heights = it.at("rows", default: ())
      let size = if type(heights) == array and heights.len() == rows.count {
        (rows: heights.enumerate().filter(((row, _)) => shown(row)).map(((_, height)) => height))
      }
      let cells = rows.cells.filter(cell => not cell.is-header and shown(cell.start)).map(cell => cell.body)
      let header = if rows.header != none and shown(0) { (rows.header,) }
      again(it, ..size, ..header, ..cells, ..lines.filter(line => line != none))
    }
    (
      part(row => row < end, row => calc.min(row, end)),
      part(row => row >= end or row < kept, row => if row >= end { row - end + kept } else { calc.min(row, kept) }),
    )
  }

  // `it` before and after the position `at`.
  let cut(it, at) = {
    if at <= 0 { return (none, it) }
    if at >= plain(it).len() { return (it, none) }
    let func = it.func()
    if func == sequence-of {
      let (head, tail) = (none, none)
      for child in it.children {
        let (before, after) = cut(child, at)
        if at > 0 and plain(child) == "" { (before, after) = (child, none) }
        head += before
        tail += after
        at -= plain(child).len()
      }
      return (head, tail)
    }
    if func == text { return (it.text.slice(0, at), it.text.slice(at)).map(part => [#part]) }
    let count = plain(it).slice(0, at).matches(whole).len()
    if func == table { return cut-table(it, count) }
    if func == list { return (again(it, ..it.children.slice(0, count)), again(it, ..it.children.slice(count))) }
    if func == enum {
      let start = it.at("start", default: 1)
      let rest = enum(..again(it, ..it.children.slice(count)).fields().pairs().filter(((name, _)) => name not in ("children", "start")).to-dict(), start: if type(start) == int { start + count } else { count + 1 }, ..it.children.slice(count))
      return (again(it, ..it.children.slice(0, count)), rest)
    }
    if func == styled-of { return cut(it.child, at).map(part => if part != none { styled-of(part, it.styles) }) }
    cut(it.body, at).map(part => if part != none { again(it, part) })
  }

  // The last line of a paragraph that goes on in the next column is no last line. The
  // white space of the cut would be stretched along with the line.
  let fill-last-line(it) = {
    if it.func() == sequence-of {
      it.children.slice(0, -1).join()
      fill-last-line(it.children.last())
    } else if it.func() == styled-of { styled-of(fill-last-line(it.child), it.styles) }
    else if it.func() in wrappers { again(it, fill-last-line(it.body)) }
    else {
      if it.func() == text { it.text.trim(at: end) } else if it.func() != space-of { it }
      linebreak(justify: true)
    }
  }

  // Where a line of `it` can end: after white space, a dash or an East Asian character,
  // but not before one that closes something and not where a word joiner stands.
  let ends-of(it) = {
    let text = plain(it)
    text.matches(regex("\\s+|[-\u{2010}\u{2013}\u{2014}]|[\\p{Han}\\p{Hiragana}\\p{Katakana}\\p{Hangul}][\u{2060}\\p{Pe}\\p{Pf}、。，．！？：；ー]*"))
      .filter(found => found.start > 0 and found.end < text.len() and not found.text.ends-with("\u{2060}"))
      .map(found => found.end)
  }

  let blocks-of(it) = {
    if it.func() == sequence-of { it.children.map(blocks-of).flatten() }
    else if it.func() == styled-of { blocks-of(it.child).map(part => styled-of(part, it.styles)) }
    else if it.func() in (parbreak, space-of) { () }
    else { (it,) }
  }
  let bare(it) = if it.func() == styled-of { bare(it.child) } else { it }
  let holds-picture(it) = {
    if it.func() == image { true }
    else if it.func() == sequence-of { it.children.any(holds-picture) }
    else if it.func() == styled-of { holds-picture(it.child) }
    else if it.func() in (..wrappers, box, place) and it.at("body", default: none) != none { holds-picture(it.body) }
    else { false }
  }
  let notes-of(it) = {
    if type(it) != content { () }
    else if it.func() == footnote { if type(it.body) == content { (it.body,) } else { () } }
    else if it.func() == styled-of { notes-of(it.child).map(note => styled-of(note, it.styles)) }
    else if it.has("children") { it.children.map(notes-of).flatten() }
    else { notes-of(it.at("body", default: none)) }
  }

  // Where the text above ends. The columns themselves cannot tell: a first guess that is
  // too tall for the rest of the page would move them to the next one, for good.
  if not opens { block(above: 0pt, below: 0pt, height: 0pt)[#metadata(none)<unequal-columns-top>] }
  context {
    let queue = ()
    let about = none
    for block in blocks-of(body) {
      let it = bare(block)
      if it.func() == metadata and type(it.value) == dictionary and "column-part" in it.value { about = it.value.column-part } else {
        queue.push((body: block, continuation: none, justifies: false, is-break: false, starts: true, ends: true, ..about))
        about = none
      }
    }

    let height-of(parts, width) = if parts.len() == 0 { 0pt } else { measure(width: width, parts.map(part => part.body).join()).height }
    // The place that the notes of some columns take at the bottom of the page.
    let height-of-notes(columns) = {
      let notes = columns.flatten().map(part => notes-of(part.body)).flatten()
      if notes.len() == 0 { return 0pt }
      let entries = notes.map(note => 0.5em.to-absolute() + measure(width: note-width, {
        set text(size: 0.85em)
        set par(leading: 0.5em)
        show <o2p-note-number>: [1]
        note
      }).height)
      1em.to-absolute() + 0.5pt + entries.sum()
    }
    let space-at(part, edge) = {
      let it = bare(part.body)
      let space = if it.func() == block { it.at(edge, default: 0pt) }
      if type(space) == length { space.to-absolute() } else { 0pt }
    }
    let space-before(column) = if column.len() > 0 and column.first().starts { space-at(column.first(), "above") } else { 0pt }
    let space-after(column) = if column.len() > 0 and column.last().ends { space-at(column.last(), "below") } else { 0pt }
    // The largest number up to `count` that `fits`, or 0.
    let largest(count, fits) = {
      let (low, high) = (0, 1)
      while high <= count and fits(high) { (low, high) = (high, high * 2) }
      high = calc.min(high, count + 1)
      while high - low > 1 {
        let middle = calc.quo(low + high, 2)
        if fits(middle) { low = middle } else { high = middle }
      }
      low
    }

    // The next one of the queue in two parts, the first of which ends the column
    // that holds `before`; none where no part of it fits.
    let split(next, before, width, room) = {
      let it = bare(next.body)
      if it.func() != block or not it.at("breakable", default: true) { return none }
      let is-rows = plain(next.body).contains(whole + "\n")
      let ends = ends-of(next.body)
      let head(count) = (body: cut(next.body, ends.at(count - 1)).first())
      let alone(count) = height-of((head(count),), width)
      let below(limit) = largest(ends.len(), count => alone(count) < limit - 0.1pt)
      let count = largest(ends.len(), count => height-of(before + (head(count),), width) <= room + slack)
      if count > 0 and not is-rows {
        let all-but-one-line = below(height-of((next,), width))
        if all-but-one-line == 0 { return none }
        if alone(count) > alone(all-but-one-line) - 0.1pt { count = below(alone(all-but-one-line)) }
        if count > 0 and alone(count) < alone(1) + 0.1pt { return none }
      }
      if count == 0 { return none }
      let first = head(count).body
      // Both ways to write the paragraph hold the same words, but not the same spaces
      // before the first one.
      let rest = if next.continuation == none { next.body } else { next.continuation }
      let rest-ends = ends-of(rest)
      let rest = cut(rest, rest-ends.at(rest-ends.len() - ends.len() + count - 1)).last()
      (
        (..next, body: if next.justifies { fill-last-line(first) } else { first }, ends: false),
        (..next, body: rest, continuation: none, starts: false),
      )
    }

    // Take one column of `width` off the queue. `is-page` says that it is as tall
    // as a page, so that what does not fit there fits nowhere.
    let take(queue, width, room, is-page) = {
      let stop = queue.position(part => bare(part.body).func() == colbreak)
      let has-break = stop != none
      if not has-break { stop = queue.len() }
      let count = largest(stop, count => height-of(queue.slice(0, count), width) <= room + slack)
      if count == stop { return (column: queue.slice(0, stop), rest: queue.slice(stop + if has-break { 1 } else { 0 }), has-break: has-break) }
      let column = queue.slice(0, count)
      let parts = split(queue.at(count), column, width, room)
      if parts != none { return (column: column + (parts.first(),), rest: (parts.last(),) + queue.slice(count + 1), has-break: false) }
      // The space before a paragraph goes with it.
      while count > 0 and bare(queue.at(count - 1).body).func() == v { count -= 1 }
      if count == 0 and is-page { count = calc.min(stop, column.len() + 1) }
      (column: queue.slice(0, count), rest: queue.slice(count), has-break: false)
    }
    // The height of the first line of a paragraph, or of the first row of a table: on
    // so wide a line, what stays whole takes one line as well.
    let first-line(part) = {
      if bare(part.body).func() in (v, ..unseen) { return 0pt }
      let ends = ends-of(part.body)
      height-of((if ends.len() == 0 { part } else { (body: cut(part.body, ends.first()).first()) },), 10000pt)
    }
    // Fill the columns of a page. `at-top` says that they start at its top, and
    // `counts` that the space before them counts in full.
    let fill(queue, room, is-page, at-top, counts) = {
      let (columns, has-break, above) = ((), false, 0pt)
      for (index, width) in widths.enumerate() {
        if queue.len() == 0 { break }
        let before = if index == 0 { 0pt } else { space-before(queue) }
        let shown = if at-top { 0pt } else { calc.max(0pt, before - above) }
        let taken = take(queue, width, room - if counts { before } else { shown }, is-page)
        above = space-after(taken.column.filter(part => not part.is-break))
        if shown > 0pt { taken.column.insert(0, (body: v(shown), is-break: false, starts: true, ends: true)) }
        columns.push(taken.column)
        queue = taken.rest
        has-break = has-break or taken.has-break
      }
      (columns: columns, rest: queue, has-break: has-break)
    }

    // A picture ends in the middle of the gap after its column.
    let shown(part, index) = {
      let it = bare(part.body)
      if index + 1 == widths.len() or it.func() != block or not holds-picture(it) { return part.body }
      let limit = widths.at(index) + gaps.at(index) / 2
      if measure(it.body).width <= limit { part.body } else { again(it, block(width: limit, clip: true, it.body)) }
    }

    let (room, at-top) = (height, opens)
    let starts = if opens { () } else { query(selector(<unequal-columns-top>).before(here())) }
    if starts.len() > 0 { room = calc.min(height, top + height - starts.last().location().position().y) }
    while queue.len() > 0 {
      let is-page = room == height
      let page = fill(queue, room, is-page, at-top, false)
      let notes = height-of-notes(page.columns)
      while notes > 0pt {
        page = fill(queue, room - notes, is-page, at-top, false)
        let needed = height-of-notes(page.columns)
        if needed <= notes { break }
        notes = needed
      }
      room -= notes
      if balances and page.rest.len() == 0 and not page.has-break {
        let lines = queue.map(first-line).filter(height => height > 0pt)
        let step = calc.max(1pt, calc.min(room, ..lines))
        let start = step
        while start < calc.min(room, ..lines.slice(0, 1)) { start += 12pt }
        let trial(count) = fill(queue, calc.min(room, start + count * step), false, at-top, true)
        let last = calc.max(0, calc.ceil((room - start) / step))
        page = trial(largest(last, count => trial(count - 1).rest.len() > 0))
      }
      let tracks = ()
      for (index, width) in widths.enumerate() {
        if index > 0 { tracks += (gaps.at(index - 1) / 2,) * 2 }
        tracks.push(width)
      }
      let closing = page.columns.enumerate().map(((index, column)) => {
        let height = height-of(column, widths.at(index))
        (height, calc.min(calc.max(0pt, room - height), space-after(column)))
      })
      let cells = page.columns.enumerate().map(((index, column)) => {
        grid.cell(x: 3 * index)[#column.map(part => shown(part, index)).join()#v(closing.at(index).last())]
      })
      if rule != none {
        // A line of the grid itself would stand out by half its stroke at both ends.
        let height = calc.max(0pt, ..closing.map(array.sum))
        cells += range(1, cells.len()).map(index => grid.cell(x: 3 * index - 1, place(line(end: (0pt, height), stroke: rule))))
      }
      block(above: 0pt, below: 0pt, pad(left: offset, grid(columns: tracks, ..cells)))
      queue = page.rest
      if queue.len() > 0 { colbreak() }
      (room, at-top) = (height, true)
    }
  }
}
"#;

/// Whether `cols` need this module: not where Typst's own columns stand in the same places
/// on a text area of `text_width_pt`.
pub(super) fn are_unequal(cols: &ColumnLayout, text_width_pt: Option<f64>) -> bool {
    let Some(widths_pt) = &cols.column_widths else {
        return false;
    };
    let stated_pt: f64 =
        widths_pt.iter().sum::<f64>() + column_gaps_pt(cols, widths_pt.len()).iter().sum::<f64>();
    let fills_text_area: bool = text_width_pt.is_none_or(|text_width_pt| {
        (stated_pt - text_width_pt).abs() < ColumnLayout::WIDTH_TOLERANCE_PT
    });
    cols.columns_differ() || !fills_text_area
}

/// The gap after each of `count` columns but the last.
pub(super) fn column_gaps_pt(cols: &ColumnLayout, count: usize) -> Vec<f64> {
    let own: &[f64] = cols.column_gaps.as_deref().unwrap_or_default();
    (0..count.saturating_sub(1))
        .map(|index| own.get(index).copied().unwrap_or(cols.spacing))
        .collect()
}

/// Write `content`, one page break's worth of a section, in columns that [`are_unequal`].
/// `layout_space_before` is the space above one of the blocks, with its index.
pub(super) fn write_unequal_columns(
    out: &mut String,
    content: &[Block],
    cols: &ColumnLayout,
    placement: ColumnPlacement,
    layout_space_before: Option<(usize, f64)>,
    boundaries: PageSegmentBoundaries,
    ctx: &mut GenCtx,
) -> Result<(), ConvertError> {
    let widths_pt: &[f64] = cols.column_widths.as_deref().unwrap_or_default();
    ctx.sets_unequal_columns = true;
    let text_width_pt: Option<f64> = ctx.available_measure_pt;
    let top_pt: f64 = ctx.active_body_top.map_or(0.0, |top| top.margin_pt);
    let bottom_pt: f64 = ctx.active_body_bottom_pt.unwrap_or(top_pt);
    let lengths = |values: &[f64]| -> String {
        values
            .iter()
            .map(|value| format!("{}pt, ", format_f64(*value)))
            .collect()
    };
    let _ = writeln!(
        out,
        "#{UNEQUAL_COLUMNS_FUNCTION}({}pt, {}pt, {}, {}pt, {}pt, ({}), ({}), {}, {})[",
        format_f64(top_pt),
        format_f64(bottom_pt - top_pt),
        !placement.continues_page,
        format_f64(placement.offset_pt),
        format_f64(placement.page_text_width_pt),
        lengths(widths_pt),
        lengths(&column_gaps_pt(cols, widths_pt.len())),
        if cols.has_separator {
            format!("{}pt", format_f64(DOCX_COLUMN_SEPARATOR_STROKE_PT))
        } else {
            "none".to_string()
        },
        boundaries.balance_at_section_end,
    );
    let break_lines: VecDeque<Option<Paragraph>> = break_lines(content);
    let mut content: Vec<Block> = content.to_vec();
    for block in &mut content {
        state_paragraph_spacing(block);
    }
    ctx.available_measure_pt = widths_pt.first().copied();
    ctx.unequal_columns = Some(UnequalColumns {
        widths_pt: widths_pt.to_vec(),
        current: 0,
        break_lines,
    });
    let result = generate_blocks_with_layout_space_before(
        out,
        &content,
        ctx,
        layout_space_before,
        boundaries.joins_previous_at_page_boundary,
        boundaries.joins_next_at_page_boundary,
        boundaries.ends_with_page_break,
    );
    ctx.unequal_columns = None;
    ctx.available_measure_pt = text_width_pt;
    out.push_str("\n]\n");
    result
}

/// Write a column break, with its line where it takes one, and go on to the next column.
pub(super) fn write_column_break(out: &mut String, ctx: &mut GenCtx) -> Result<(), ConvertError> {
    let line: Option<Paragraph> = ctx
        .unequal_columns
        .as_mut()
        .and_then(|columns| columns.break_lines.pop_front())
        .flatten();
    if let Some(line) = line {
        out.push_str("#metadata((column-part: (is-break: true)))\n");
        generate_paragraph(out, &line, ctx)?;
    }
    if let Some(columns) = &mut ctx.unequal_columns {
        columns.current = (columns.current + 1) % columns.widths_pt.len();
        ctx.available_measure_pt = Some(columns.widths_pt[columns.current]);
    }
    out.push_str("#colbreak()\n");
    Ok(())
}

/// Write how a paragraph goes on in the next column, before the paragraph itself, where
/// that differs: without its first line's indent, and with the line before the cut filled
/// where the paragraph is justified.
pub(super) fn write_paragraph_continuation(
    out: &mut String,
    paragraph: &Paragraph,
    ctx: &mut GenCtx,
) -> Result<(), ConvertError> {
    let style: &ParagraphStyle = &paragraph.style;
    let has_own_first_line: bool = style
        .indent_first_line
        .is_some_and(|indent| indent.abs() > 0.0001);
    let is_justified: bool = style.alignment == Some(Alignment::Justify);
    if ctx.unequal_columns.is_none()
        || ctx.block_depth > 1
        || paragraph.runs.is_empty()
        || !(has_own_first_line || is_justified)
    {
        return Ok(());
    }
    let mut rest: Paragraph = paragraph.clone();
    rest.style.frame_hanging = text::paragraph_frame_hanging_pt(style);
    rest.style.indent_first_line = None;
    // Without a width, no line gets the narrower spaces that fit another word into it:
    // which word starts the rest is not known here.
    // TODO(#1874): Word narrows the spaces of these lines as well.
    let width_pt: Option<f64> = ctx.available_measure_pt.take();
    out.push_str("#metadata((column-part: (continuation: [\n");
    let result = generate_paragraph(out, &rest, ctx);
    let _ = writeln!(out, "], justifies: {is_justified})))");
    ctx.available_measure_pt = width_pt;
    result
}

/// Write out that a paragraph has no space around it where it states none, which gives it a
/// block of its own: the columns are filled block by block.
fn state_paragraph_spacing(block: &mut Block) {
    if let Block::Paragraph(_) | Block::Caption(_) = block
        && let Some(style) = first_paragraph_style_mut(block)
    {
        style.space_before.get_or_insert(0.0);
        style.space_after.get_or_insert(0.0);
    }
}

/// The first paragraph of a block; a list's is its first item's.
fn first_paragraph(block: &Block) -> Option<&Paragraph> {
    match block {
        Block::Paragraph(paragraph) => Some(paragraph),
        Block::Caption(caption) => Some(&caption.paragraph),
        Block::List(list) => list.items.first()?.content.first(),
        _ => None,
    }
}

/// The line of each column break of `content`: only one that starts a paragraph takes one.
fn break_lines(content: &[Block]) -> VecDeque<Option<Paragraph>> {
    content
        .iter()
        .enumerate()
        .filter(|(_, block)| matches!(block, Block::ColumnBreak))
        .map(|(index, _)| {
            content
                .get(index + 1)
                .and_then(first_paragraph)
                // The parser writes the line of a shaded paragraph.
                .filter(|paragraph| {
                    paragraph.style.starts_after_layout_break
                        && paragraph.style.background.is_none()
                })
                .map(break_line)
        })
        .collect()
}

/// The line of a break that starts `paragraph`.
fn break_line(paragraph: &Paragraph) -> Paragraph {
    let style: &ParagraphStyle = &paragraph.style;
    Paragraph {
        style: ParagraphStyle {
            line_spacing: style.line_spacing,
            space_before: Some(0.0),
            space_after: Some(0.0),
            paragraph_mark_text_style: paragraph
                .runs
                .first()
                .map(|run| Box::new(run.style.clone()))
                .or_else(|| style.paragraph_mark_text_style.clone()),
            ..ParagraphStyle::default()
        },
        runs: Vec::new(),
    }
}

/// The space after a section's last paragraph.
pub(super) fn closing_space_pt(content: &[Block]) -> f64 {
    match content.last() {
        Some(Block::List(list)) => list
            .items
            .last()
            .and_then(|item| item.content.last())
            .and_then(|paragraph| paragraph.style.space_after),
        Some(block) => first_paragraph(block).and_then(|paragraph| paragraph.style.space_after),
        None => None,
    }
    .unwrap_or(0.0)
}

/// Take the space before a section's first paragraph, less the `closing_space_pt` that the
/// section before it left, with the paragraph's index. It goes into the first column as
/// fixed space: a gap that opens a column would not show.
pub(super) fn take_opening_space(
    content: &mut [Block],
    closing_space_pt: f64,
) -> Option<(usize, f64)> {
    let index: usize = content
        .iter()
        .position(|block| first_paragraph(block).is_some() || is_layout_break(block))?;
    let style: &mut ParagraphStyle = first_paragraph_style_mut(&mut content[index])?;
    let space_pt: f64 = style.space_before.take()? - closing_space_pt;
    style.space_before = Some(0.0);
    (space_pt > 0.0).then_some((index, space_pt))
}

/// Take the space after the last paragraph of the columns above, which they hold, off the
/// space before the first paragraph below them: Word leaves the larger of the two.
pub(super) fn collapse_opening_space(content: &mut [Block], closing_space_pt: f64) {
    if let Some(style) = content.first_mut().and_then(first_paragraph_style_mut)
        && let Some(space_pt) = &mut style.space_before
    {
        *space_pt = (*space_pt - closing_space_pt).max(0.0);
    }
}

#[cfg(all(test, not(target_arch = "wasm32")))]
#[path = "typst_gen_unequal_columns_tests.rs"]
mod tests;
