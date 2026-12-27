use quick_xml::Reader;

use super::*;

fn read(xml: &str) -> DrawingDescription {
    let mut description = DrawingDescription::default();
    let mut reader = Reader::from_str(xml);
    loop {
        match reader.read_event().unwrap() {
            Event::Start(element) | Event::Empty(element) => {
                read_property(&mut description, &element);
            }
            Event::Eof => return description,
            _ => {}
        }
    }
}

fn described(alt_text: Option<&str>, name: Option<&str>) -> DrawingDescription {
    DrawingDescription {
        alt_text: alt_text.map(str::to_string),
        name: name.map(str::to_string),
        is_decorative: false,
    }
}

#[test]
fn the_description_comes_before_the_title_and_blanks_count_as_missing() {
    for (attributes, expected) in [
        (
            r#"name="P" descr="D" title="T""#,
            described(Some("D"), Some("P")),
        ),
        (r#"name="P" title="T""#, described(Some("T"), Some("P"))),
        (r#"name=" " descr=" " title="""#, described(None, None)),
        (
            r#"descr=" a &amp; b&#10;c ""#,
            described(Some("a & b\nc"), None),
        ),
    ] {
        assert_eq!(
            read(&format!("<wp:docPr id=\"1\" {attributes}/>")),
            expected
        );
        assert_eq!(
            read(&format!("<p:cNvPr id=\"1\" {attributes}></p:cNvPr>")),
            expected
        );
    }
}

#[test]
fn a_drawing_is_decorative_when_the_mark_is_on() {
    for (value, is_decorative) in [("1", true), ("true", true), ("0", false), ("false", false)] {
        let description = read(&format!(
            "<p:cNvPr id=\"1\" name=\"P\"><a:extLst><a:ext><adec:decorative val=\"{value}\"/></a:ext></a:extLst></p:cNvPr>"
        ));
        assert_eq!(description.is_decorative, is_decorative, "{value}");
    }
}

fn anchored(properties: &'static [&'static [u8]], xml: &str) -> DrawingDescription {
    let mut description = AnchoredDescription::of(properties);
    let mut reader = Reader::from_str(xml);
    loop {
        match reader.read_event().unwrap() {
            Event::Eof => return description.get(),
            event => description.observe(&event),
        }
    }
}

/// An anchor of a worksheet can hold a group, and each anchor starts anew.
#[test]
fn an_anchored_drawing_speaks_for_itself_before_its_group() {
    let picture = |attributes: &str| {
        format!("<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"3\" {attributes}/></xdr:nvPicPr></xdr:pic>")
    };
    let group = |attributes: &str, content: &str| {
        format!(
            "<xdr:twoCellAnchor><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"2\" {attributes}/></xdr:nvGrpSpPr>{content}</xdr:grpSp></xdr:twoCellAnchor>"
        )
    };
    let shape: &str = "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"4\" name=\"S\" descr=\"Shape\"/></xdr:nvSpPr></xdr:sp>";
    let whole: &str = r#"name="G" descr="Group""#;
    for (xml, expected) in [
        (
            group(whole, &picture(r#"name="P" descr="Picture""#)),
            described(Some("Picture"), Some("P")),
        ),
        (
            group(whole, &(picture(r#"name="P""#) + shape)),
            described(Some("Group"), Some("P")),
        ),
        (
            group(whole, shape)
                + "<xdr:twoCellAnchor>"
                + &picture(r#"name="P""#)
                + "</xdr:twoCellAnchor>",
            described(None, Some("P")),
        ),
    ] {
        assert_eq!(anchored(&[b"nvPicPr"], &xml), expected, "{xml}");
    }
}
