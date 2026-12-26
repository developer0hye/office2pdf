use super::{FontTable, parse_font_table};
use crate::ir::DeclaredFontClass::{self, Monospace, SansSerif, Serif};

fn table(entries: &str) -> FontTable {
    parse_font_table(&format!(
        r#"<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{entries}</w:fonts>"#
    ))
}

fn class_of(properties: &str) -> Option<DeclaredFontClass> {
    let font = format!(r#"<w:font w:name="Some Face">{properties}</w:font>"#);
    table(&font).classes.get("some face").copied()
}

#[test]
fn roman_is_the_only_serif_family() {
    let of = |family: &str| class_of(&format!(r#"<w:family w:val="{family}"/>"#));
    assert_eq!(of("roman"), Some(Serif));
    for family in ["swiss", "modern", "script", "decorative", "auto"] {
        assert_eq!(of(family), Some(SansSerif), "{family}");
    }
    assert_eq!(class_of(r#"<w:charset w:val="00"/>"#), None);
}

/// Measured in Word for Mac 16.118 with the PANOSE of Times New Roman and of Arial.
#[test]
fn panose_does_not_outrank_the_family() {
    assert_eq!(
        class_of(r#"<w:panose1 w:val="02020603050405020304"/><w:family w:val="swiss"/>"#),
        Some(SansSerif)
    );
    assert_eq!(
        class_of(r#"<w:panose1 w:val="020B0604020202020204"/><w:family w:val="roman"/>"#),
        Some(Serif)
    );
}

#[test]
fn a_fixed_pitch_stays_fixed_but_for_east_asian_fonts() {
    let modern = r#"<w:family w:val="modern"/><w:pitch w:val="fixed"/>"#;
    assert_eq!(class_of(modern), Some(Monospace));
    assert_eq!(
        class_of(&format!(r#"<w:charset w:val="80"/>{modern}"#)),
        Some(SansSerif)
    );
}

#[test]
fn an_alternate_name_is_kept_unless_it_says_nothing() {
    let table = table(concat!(
        r#"<w:font w:name="MinionPro-Regular"><w:altName w:val="Times New Roman"/></w:font>"#,
        r#"<w:font w:name="Arial"><w:altName w:val="ARIAL"/></w:font>"#,
        r#"<w:font w:name="Empty"><w:altName w:val=""/></w:font>"#,
        r#"<w:font w:name="Webdings"><w:altName w:val="Arial"/><w:charset w:val="02"/><w:family w:val="roman"/></w:font>"#,
        r#"<w:font w:name="Last"><w:altName w:val="Georgia"></w:altName></w:font>"#,
    ));
    let mut names: Vec<(&str, &str)> = table
        .alternate_names
        .iter()
        .map(|(family, name)| (family.as_str(), name.as_str()))
        .collect();
    names.sort_unstable();
    assert_eq!(
        names,
        [
            ("last", "Georgia"),
            ("minionpro-regular", "Times New Roman")
        ]
    );
    assert!(table.classes.is_empty());
}
