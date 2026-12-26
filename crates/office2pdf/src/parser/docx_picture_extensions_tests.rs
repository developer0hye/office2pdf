use super::without_later_extensions;

const SIZE: &str = r#"<a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm>"#;
const LIST: &str =
    r#"<a:extLst><a:ext uri="{1}"><a14:shadowObscured/></a:ext><a:ext uri="{2}"/></a:extLst>"#;

/// `{size}` and `{list}` in `markup` as elements, in a document with a line of text.
fn part(markup: &str) -> String {
    let markup: String = markup.replace("{size}", SIZE).replace("{list}", LIST);
    format!("<w:document><w:t>\u{ac00}</w:t>{markup}<w:t>end</w:t></w:document>")
}

#[test]
fn an_extension_list_after_the_size_of_a_picture_is_left_out() {
    for (markup, expected) in [
        (
            "<pic:pic><pic:spPr>{size}{list}</pic:spPr></pic:pic>",
            "<pic:pic><pic:spPr>{size}</pic:spPr></pic:pic>",
        ),
        // One in the outline, and one of the picture itself.
        (
            "<pic:pic><pic:spPr>{size}<a:ln>{list}</a:ln></pic:spPr>{list}</pic:pic>",
            "<pic:pic><pic:spPr>{size}<a:ln></a:ln></pic:spPr></pic:pic>",
        ),
        // The size takes the place of what comes before it.
        (
            "<pic:pic><a:blip>{list}</a:blip>{size}{list}</pic:pic>",
            "<pic:pic><a:blip>{list}</a:blip>{size}</pic:pic>",
        ),
        // A picture without a size of its own gets none from an extension.
        (
            "<pic:pic><a:blip>{list}</a:blip></pic:pic><pic:pic>{size}{list}</pic:pic>",
            "<pic:pic><a:blip></a:blip></pic:pic><pic:pic>{size}</pic:pic>",
        ),
    ] {
        assert_eq!(
            without_later_extensions(&part(markup)),
            Some(part(expected)),
            "{markup}"
        );
        assert_eq!(
            without_later_extensions(&format!("\u{feff}{}", part(markup))),
            Some(format!("\u{feff}{}", part(expected))),
            "{markup} after a byte order mark"
        );
    }
}

#[test]
fn a_part_with_nothing_to_leave_out_is_not_rewritten() {
    for markup in [
        "<pic:pic><a:blip>{list}</a:blip>{size}</pic:pic>",
        "<wps:wsp><wps:spPr>{size}{list}</wps:spPr></wps:wsp>",
        "<pic:pic>{size}</pic:pic>{list}",
        "<pic:pic>{size}<a:extLst/></pic:pic>",
        "<pic:pic>{size}{list}</pic:spPr>",
    ] {
        assert_eq!(without_later_extensions(&part(markup)), None, "{markup}");
    }
}
