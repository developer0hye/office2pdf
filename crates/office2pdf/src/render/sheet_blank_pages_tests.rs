use super::*;

/// Pages of `bodies`, each on its own page, with a marked header reading
/// `header` (none when it is empty) when `marked`.
fn source(bodies: &[&str], marked: bool, header: &str) -> String {
    let mut out = String::from("#set page(width: 200pt, height: 200pt, margin: 40pt");
    if marked {
        if !header.is_empty() {
            out.push_str(&format!(
                ", header: [{MARGINAL_START_MARKUP}#([{header}]){MARGINAL_END_MARKUP}]"
            ));
        }
        out.push_str(&format!(", foreground: [{SHEET_PAGE_MARKUP}]"));
    }
    out.push_str(")\n");
    for (index, body) in bodies.iter().enumerate() {
        if index > 0 {
            out.push_str("#pagebreak()\n");
        }
        out.push_str(body);
        out.push('\n');
    }
    out
}

fn page_count(source: &str) -> u32 {
    crate::render::pdf::compile_to_pdf_with_fonts_counted(
        source,
        &[],
        None,
        &[],
        &[],
        false,
        false,
        None,
    )
    .unwrap()
    .1
}

#[test]
fn a_marked_page_with_nothing_on_it_is_dropped() {
    assert_eq!(page_count(&source(&["Left", "", "Far"], true, "")), 2);
}

#[test]
fn a_page_whose_only_ink_is_its_header_is_dropped() {
    assert_eq!(page_count(&source(&["Left", "", "Far"], true, "Report")), 2);
}

#[test]
fn a_page_whose_only_ink_is_a_fill_is_kept() {
    let fill = "#rect(width: 20pt, height: 10pt, fill: yellow)";
    assert_eq!(page_count(&source(&["Left", fill, "Far"], true, "")), 3);
}

#[test]
fn a_page_whose_only_ink_is_a_border_is_kept() {
    let border = "#rect(width: 20pt, height: 10pt, stroke: 0.5pt)";
    assert_eq!(page_count(&source(&["Left", border, "Far"], true, "")), 3);
}

#[test]
fn unmarked_pages_are_never_dropped() {
    assert_eq!(page_count(&source(&["Left", "", "Far"], false, "")), 3);
}

#[test]
fn the_first_page_stays_when_every_page_is_blank() {
    assert_eq!(page_count(&source(&["", "", ""], true, "Report")), 1);
}

#[test]
fn whitespace_alone_is_not_ink() {
    assert_eq!(
        page_count(&source(&["Left", "#h(1pt) #h(1pt)", "Far"], true, "")),
        2
    );
}
