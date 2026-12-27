use super::*;

fn codes(formats: &str, style_xfs: &str, cell_xfs: &str) -> Vec<Option<String>> {
    let styles = format!(
        r#"<styleSheet xmlns="main"><numFmts>{formats}</numFmts><cellStyleXfs>{style_xfs}</cellStyleXfs><cellXfs>{cell_xfs}</cellXfs><cellStyles/></styleSheet>"#
    );
    left_out_codes(&styles)
        .into_iter()
        .map(|code| code.map(|code| code.to_string()))
        .collect()
}

#[test]
fn an_entry_that_does_not_apply_its_format_keeps_it() {
    let formats = r#"<numFmt numFmtId="164" formatCode="0.0&quot;x&quot;"/>"#;
    let cell_xfs = concat!(
        r#"<xf numFmtId="1" xfId="0" applyNumberFormat="0"/>"#,
        r#"<xf numFmtId="164" xfId="0" applyNumberFormat="false"/>"#,
        r#"<xf numFmtId="1" xfId="0" applyNumberFormat="1"/>"#,
        r#"<xf numFmtId="1" xfId="0"/>"#,
        r#"<xf numFmtId="0" xfId="0" applyNumberFormat="0"/>"#,
        r#"<xf numFmtId="999" xfId="0" applyNumberFormat="0"/>"#,
    );
    assert_eq!(
        codes(formats, r#"<xf numFmtId="0"/>"#, cell_xfs),
        [
            Some("0".to_string()),
            Some(r#"0.0"x""#.to_string()),
            None,
            None,
            None,
            None
        ]
    );
}

#[test]
fn a_cell_style_that_does_not_apply_its_format_changes_nothing() {
    let style_xfs = r#"<xf numFmtId="0" applyNumberFormat="0"/><xf numFmtId="9"/>"#;
    let cell_xfs = concat!(
        r#"<xf numFmtId="9" xfId="0"/>"#,
        r#"<xf numFmtId="9" xfId="0" applyNumberFormat="1"/>"#,
        r#"<xf numFmtId="9" xfId="1"/>"#,
    );
    assert_eq!(
        codes("", style_xfs, cell_xfs),
        [Some("0%".to_string()), None, None]
    );
}

#[test]
fn a_built_in_number_that_the_library_does_not_know_has_its_code() {
    let cell_xfs = r#"<xf numFmtId="7"/><xf numFmtId="43"/><xf numFmtId="4"/>"#;
    let codes: Vec<Option<String>> = codes("", "", cell_xfs);
    assert!(codes[0].as_deref().is_some_and(|code| code.contains('$')));
    assert!(
        codes[1]
            .as_deref()
            .is_some_and(|code| code.contains("_(@_)"))
    );
    assert_eq!(codes[2], None);
    // A file can give the number a code of its own, which the library reads.
    let own = r#"<numFmt numFmtId="7" formatCode="0"/>"#;
    assert_eq!(self::codes(own, "", r#"<xf numFmtId="7"/>"#), [None]);
}
