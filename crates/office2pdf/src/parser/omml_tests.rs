use super::*;

/// The text of a run without properties.
fn map_math_text(input: &str) -> String {
    super::map_math_text(input, LetterStyle::default())
}

#[test]
fn test_simple_fraction() {
    let xml =
        "<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>";
    assert_eq!(omml_to_typst(xml), "frac(a, b)");
}

#[test]
fn test_superscript() {
    let xml =
        "<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>";
    assert_eq!(omml_to_typst(xml), "x^2");
}

#[test]
fn test_subscript() {
    let xml =
        "<m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>1</m:t></m:r></m:sub></m:sSub>";
    assert_eq!(omml_to_typst(xml), "x_1");
}

#[test]
fn test_sub_superscript() {
    let xml = "<m:sSubSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSubSup>";
    assert_eq!(omml_to_typst(xml), "x_i^2");
}

#[test]
fn test_square_root() {
    let xml = r#"<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>"#;
    assert_eq!(omml_to_typst(xml), "sqrt(x)");
}

#[test]
fn test_nth_root() {
    let xml = r#"<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>"#;
    assert_eq!(omml_to_typst(xml), "root(3, x)");
}

#[test]
fn test_parentheses() {
    let xml = r#"<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr><m:e><m:r><m:t>x+y</m:t></m:r></m:e></m:d>"#;
    assert_eq!(omml_to_typst(xml), r"lr(size: #(82.2% + 0.1em), \(x+y\))");
}

#[test]
fn test_complex_equation() {
    let xml = "<m:f><m:num><m:sSup><m:e><m:r><m:t>a</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:num><m:den><m:d><m:e><m:r><m:t>b</m:t></m:r><m:r><m:t>+</m:t></m:r><m:r><m:t>c</m:t></m:r></m:e></m:d></m:den></m:f>";
    assert_eq!(
        omml_to_typst(xml),
        r"frac(a^2, lr(size: #(82.2% + 0.1em), \(b+c\)))"
    );
}

#[test]
fn test_sum_with_limits() {
    let xml = r#"<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>i</m:t></m:r></m:e></m:nary>"#;
    assert_eq!(omml_to_typst(xml), "sum_(i=1)^n i");
}

#[test]
fn test_emc2() {
    let xml = "<m:r><m:t>E</m:t></m:r><m:r><m:t>=</m:t></m:r><m:r><m:t>m</m:t></m:r><m:sSup><m:e><m:r><m:t>c</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>";
    // Space before sSup separates run "m" from base "c" (both valid in Typst math)
    assert_eq!(omml_to_typst(xml), "E=m c^2");
}

#[test]
fn test_quadratic_formula() {
    let xml = r#"<m:r><m:t>x</m:t></m:r><m:r><m:t>=</m:t></m:r><m:f><m:num><m:r><m:t>-b±</m:t></m:r><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:sSup><m:e><m:r><m:t>b</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup><m:r><m:t>-4ac</m:t></m:r></m:e></m:rad></m:num><m:den><m:r><m:t>2a</m:t></m:r></m:den></m:f>"#;
    // ± → plus.minus; -4ac → -4a c (letters split for implicit multiplication)
    assert_eq!(
        omml_to_typst(xml),
        "x=frac(-b plus.minus sqrt(b^2-4a c), 2a)"
    );
}

// --- map_math_text tests ---

#[test]
fn test_map_math_text_pi() {
    assert_eq!(map_math_text("π"), "pi");
}

#[test]
fn test_map_math_text_pi_r() {
    // π followed by r should insert space for implicit multiplication
    assert_eq!(map_math_text("πr"), "pi r");
}

#[test]
fn test_map_math_text_multiple_greek() {
    assert_eq!(map_math_text("αβ"), "alpha beta");
}

#[test]
fn test_map_math_text_greek_with_operator() {
    // Operators separate naturally, no extra spaces needed
    assert_eq!(map_math_text("α+β"), "alpha+beta");
}

#[test]
fn test_map_math_text_digit_before_greek() {
    assert_eq!(map_math_text("2π"), "2 pi");
}

#[test]
fn test_map_math_text_letter_before_greek() {
    assert_eq!(map_math_text("rπ"), "r pi");
}

#[test]
fn test_map_math_text_ascii_passthrough() {
    // Plain ASCII letters and digits pass through unchanged
    assert_eq!(map_math_text("x+y=5"), "x+y=5");
}

#[test]
fn test_map_math_text_uppercase_greek() {
    assert_eq!(map_math_text("Ω"), "italic(Omega)");
    assert_eq!(map_math_text("Δ"), "italic(Delta)");
    assert_eq!(map_math_text("Σ"), "italic(Sigma)");
}

#[test]
fn test_map_math_text_math_symbols() {
    assert_eq!(map_math_text("∞"), "infinity");
    assert_eq!(map_math_text("∂"), "partial");
    assert_eq!(map_math_text("∇"), "italic(nabla)");
    assert_eq!(map_math_text("∅"), "emptyset");
}

#[test]
fn test_map_math_text_operator_symbols() {
    assert_eq!(map_math_text("±"), "plus.minus");
    assert_eq!(map_math_text("×"), "times");
    assert_eq!(map_math_text("÷"), "div");
    assert_eq!(map_math_text("≤"), "lt.eq");
    assert_eq!(map_math_text("≥"), "gt.eq");
    assert_eq!(map_math_text("≠"), "eq.not");
    assert_eq!(map_math_text("≈"), "approx");
}

#[test]
fn test_map_math_text_set_symbols() {
    assert_eq!(map_math_text("∈"), "in");
    assert_eq!(map_math_text("∉"), "in.not");
    assert_eq!(map_math_text("⊂"), "subset");
    assert_eq!(map_math_text("⊃"), "supset");
    assert_eq!(map_math_text("∪"), "union");
    assert_eq!(map_math_text("∩"), "inter");
}

#[test]
fn test_map_math_text_empty() {
    assert_eq!(map_math_text(""), "");
}

#[test]
fn test_map_math_text_unknown_unicode_passthrough() {
    // Unknown Unicode characters pass through unchanged
    assert_eq!(map_math_text("★"), "★");
}

#[test]
fn test_map_math_text_complex_expression() {
    // Mixed Greek and ASCII with operators
    assert_eq!(map_math_text("θ=2πr"), "theta=2 pi r");
}

#[test]
fn test_map_math_text_splits_multi_letter() {
    // Every multi-letter sequence splits into individual variables
    assert_eq!(map_math_text("ka"), "k a");
    assert_eq!(map_math_text("abc"), "a b c");
}

#[test]
fn test_map_math_text_split_with_digits() {
    // Letters after digits are split
    assert_eq!(map_math_text("-4ac"), "-4a c");
    // Single letter after digit is fine
    assert_eq!(map_math_text("2a"), "2a");
}

// --- parse_math_run with Greek letters via omml_to_typst ---

#[test]
fn test_omml_pi_mapped() {
    let xml = "<m:r><m:t>π</m:t></m:r>";
    assert_eq!(omml_to_typst(xml), "pi");
}

#[test]
fn test_omml_pi_r_spaced() {
    let xml = "<m:r><m:t>πr</m:t></m:r>";
    assert_eq!(omml_to_typst(xml), "pi r");
}

#[test]
fn test_omml_alpha_plus_beta() {
    let xml = "<m:r><m:t>α+β</m:t></m:r>";
    assert_eq!(omml_to_typst(xml), "alpha+beta");
}

// --- US-310: groupChr (overbrace/underbrace) tests ---

#[test]
fn test_group_chr_overbrace() {
    let xml = r#"<m:groupChr><m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/></m:groupChrPr><m:e><m:r><m:t>a+b</m:t></m:r></m:e></m:groupChr>"#;
    assert_eq!(omml_to_typst(xml), "overbrace(a+b)");
}

#[test]
fn test_group_chr_underbrace() {
    let xml = r#"<m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/></m:groupChrPr><m:e><m:r><m:t>x+y</m:t></m:r></m:e></m:groupChr>"#;
    assert_eq!(omml_to_typst(xml), "underbrace(x+y)");
}

#[test]
fn test_group_chr_default_underbrace() {
    // Default groupChr without explicit chr attr should use underbrace
    let xml = r#"<m:groupChr><m:groupChrPr><m:pos m:val="bot"/></m:groupChrPr><m:e><m:r><m:t>z</m:t></m:r></m:e></m:groupChr>"#;
    assert_eq!(omml_to_typst(xml), "underbrace(z)");
}

#[test]
fn test_lim_low_under_a_brace_becomes_the_brace_annotation() {
    // Word centres a lower limit under the brace it sits beneath; Typst draws
    // that as the brace's annotation. Attached as `_k`, the limit hangs off
    // the brace's corner in typst 0.14 and off the body's last glyph in 0.15.
    let xml = r#"<m:limLow><m:e><m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/></m:groupChrPr><m:e><m:r><m:t>a+b+c</m:t></m:r></m:e></m:groupChr></m:e><m:lim><m:r><m:t>k</m:t></m:r></m:lim></m:limLow>"#;
    assert_eq!(omml_to_typst(xml), "underbrace(a+b+c, k)");
}

#[test]
fn test_lim_upp_over_a_brace_becomes_the_brace_annotation() {
    let xml = r#"<m:limUpp><m:e><m:groupChr><m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/></m:groupChrPr><m:e><m:r><m:t>x+y</m:t></m:r></m:e></m:groupChr></m:e><m:lim><m:r><m:t>2</m:t></m:r></m:lim></m:limUpp>"#;
    assert_eq!(omml_to_typst(xml), "overbrace(x+y, 2)");
}

#[test]
fn test_brace_annotation_escapes_a_comma_in_the_limit() {
    // A bare comma would end the annotation argument and pass a third one.
    let xml = r#"<m:limLow><m:e><m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/></m:groupChrPr><m:e><m:r><m:t>a+b</m:t></m:r></m:e></m:groupChr></m:e><m:lim><m:r><m:t>i,j</m:t></m:r></m:lim></m:limLow>"#;
    assert_eq!(omml_to_typst(xml), "underbrace(a+b, i\\,j)");
}

#[test]
fn test_limit_on_the_far_side_of_a_brace_stays_an_attachment() {
    // An annotation is drawn on the brace's own side, so a limit below an
    // overbrace cannot become one.
    let xml = r#"<m:limLow><m:e><m:groupChr><m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/></m:groupChrPr><m:e><m:r><m:t>x+y</m:t></m:r></m:e></m:groupChr></m:e><m:lim><m:r><m:t>k</m:t></m:r></m:lim></m:limLow>"#;
    assert_eq!(omml_to_typst(xml), "attach(limits(overbrace(x+y)), b: k)");
}

// --- US-311: subscript/superscript parentheses tests ---

#[test]
fn test_superscript_multi_token_parens() {
    let xml = "<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>n+1</m:t></m:r></m:sup></m:sSup>";
    assert_eq!(omml_to_typst(xml), "x^(n+1)");
}

#[test]
fn test_subscript_multi_token_parens() {
    let xml = "<m:sSub><m:e><m:r><m:t>a</m:t></m:r></m:e><m:sub><m:r><m:t>i+1</m:t></m:r></m:sub></m:sSub>";
    assert_eq!(omml_to_typst(xml), "a_(i+1)");
}

// --- US-312: empty radicand tests ---

#[test]
fn test_radical_empty_radicand() {
    let xml = r#"<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e></m:e></m:rad>"#;
    let result = omml_to_typst(xml);
    assert!(
        result.contains("sqrt(") && result.ends_with(')'),
        "Empty radicand should produce valid sqrt(): got '{result}'"
    );
    // Should not be "sqrt()" — needs a placeholder
    assert_ne!(result, "sqrt()", "Empty radicand should have a placeholder");
}

#[test]
fn test_root_empty_radicand_with_degree() {
    let xml = r#"<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e></m:e></m:rad>"#;
    let result = omml_to_typst(xml);
    assert!(
        result.starts_with("root(3,") && result.ends_with(')'),
        "Empty radicand with degree should produce valid root(): got '{result}'"
    );
}

// --- US-313: delimiter balancing tests ---

#[test]
fn test_delimiter_empty_begin_chr() {
    // When begChr is empty, should not produce unbalanced `)` alone
    let xml = r#"<m:d><m:dPr><m:begChr m:val=""/><m:endChr m:val=")"/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>"#;
    let result = omml_to_typst(xml);
    // Must not end with bare `)` without matching `(`
    assert!(
        !result.ends_with(')') || result.contains('('),
        "Empty begChr should not produce unmatched ')': got '{result}'"
    );
}

#[test]
fn test_delimiter_empty_end_chr() {
    // When endChr is empty, should not produce unbalanced `(`
    let xml = r#"<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=""/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>"#;
    let result = omml_to_typst(xml);
    // Must not have bare `(` without matching `)`
    assert!(
        !result.starts_with('(') || result.contains(')'),
        "Empty endChr should not produce unmatched '(': got '{result}'"
    );
}

#[test]
fn test_delimiter_both_empty() {
    // When both begChr and endChr are empty, should just emit content
    let xml = r#"<m:d><m:dPr><m:begChr m:val=""/><m:endChr m:val=""/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>"#;
    let result = omml_to_typst(xml);
    assert_eq!(
        result, "x",
        "Both empty delimiters should emit bare content: got '{result}'"
    );
}

// --- US-314: non-ASCII text in math context ---

#[test]
fn test_non_ascii_cyrillic_in_math() {
    let xml = r#"<m:r><m:t>если</m:t></m:r>"#;
    let result = omml_to_typst(xml);
    // Cyrillic text in math should be wrapped in upright() to avoid "unknown variable"
    assert!(
        result.contains("upright("),
        "Cyrillic text in math should be wrapped in upright(): got '{result}'"
    );
}

#[test]
fn test_non_ascii_single_char_passthrough() {
    // Single non-ASCII char that maps to a Typst symbol should pass through
    let xml = r#"<m:r><m:t>α</m:t></m:r>"#;
    assert_eq!(omml_to_typst(xml), "alpha");
}

// --- US-380: subscript/superscript with empty base ---

#[test]
fn test_subscript_empty_base() {
    // When base is empty (e.g., <m:e/> or <m:e></m:e>), the output must
    // not start with bare `_` which is invalid in Typst math.
    let xml = r#"<m:sSub><m:e></m:e><m:sub><m:r><m:t>2</m:t></m:r></m:sub></m:sSub>"#;
    let result = omml_to_typst(xml);
    assert!(
        !result.starts_with('_'),
        "Empty base subscript must not start with bare '_': got '{result}'"
    );
    assert!(
        result.contains("_2"),
        "Should still contain subscript: got '{result}'"
    );
}

#[test]
fn test_superscript_empty_base() {
    let xml = r#"<m:sSup><m:e></m:e><m:sup><m:r><m:t>1</m:t></m:r></m:sup></m:sSup>"#;
    let result = omml_to_typst(xml);
    assert!(
        !result.starts_with('^'),
        "Empty base superscript must not start with bare '^': got '{result}'"
    );
    assert!(
        result.contains("^1"),
        "Should still contain superscript: got '{result}'"
    );
}

#[test]
fn test_sub_superscript_empty_base() {
    let xml = r#"<m:sSubSup><m:e></m:e><m:sub><m:r><m:t>2</m:t></m:r></m:sub><m:sup><m:r><m:t>1</m:t></m:r></m:sup></m:sSubSup>"#;
    let result = omml_to_typst(xml);
    assert!(
        !result.starts_with('_'),
        "Empty base sub-superscript must not start with bare '_': got '{result}'"
    );
}

// --- US-381: literal parens in math run text ---

#[test]
fn test_math_text_literal_parens() {
    // Literal ( and ) in <m:t> should not break Typst math function calls
    let xml = r#"<m:rad><m:radPr><m:degHide m:val="on"/></m:radPr><m:deg/><m:e><m:r><m:t>)2(</m:t></m:r></m:e></m:rad>"#;
    let result = omml_to_typst(xml);
    // Must produce valid Typst: sqrt() must have its radicand argument
    // The result must not be "sqrt()2()" which would fail compilation
    assert!(
        !result.contains("sqrt()"),
        "Literal parens in radicand must not produce empty sqrt(): got '{result}'"
    );
}

// --- Blackboard bold letter mappings ---

#[test]
fn test_blackboard_bold_letters() {
    assert_eq!(unicode_to_typst('ℂ'), Some("CC"));
    assert_eq!(unicode_to_typst('ℍ'), Some("HH"));
    assert_eq!(unicode_to_typst('ℕ'), Some("NN"));
    assert_eq!(unicode_to_typst('ℙ'), Some("PP"));
    assert_eq!(unicode_to_typst('ℚ'), Some("QQ"));
    assert_eq!(unicode_to_typst('ℝ'), Some("RR"));
    assert_eq!(unicode_to_typst('ℤ'), Some("ZZ"));
}

#[test]
fn test_blackboard_bold_in_math_text() {
    // Blackboard bold letters should map to Typst symbols, not be wrapped in upright()
    assert_eq!(map_math_text("ℝ"), "RR");
    assert_eq!(map_math_text("x∈ℝ"), "x in RR");
}

#[test]
fn test_blackboard_bold_via_omml() {
    let xml = r#"<m:r><m:t>ℝ</m:t></m:r>"#;
    assert_eq!(omml_to_typst(xml), "RR");
}

// --- Extended relation symbol mappings ---

#[test]
fn test_extended_relations() {
    assert_eq!(unicode_to_typst('≡'), Some("equiv"));
    assert_eq!(unicode_to_typst('∼'), Some("tilde.op"));
    assert_eq!(unicode_to_typst('≅'), Some("tilde.eq"));
    assert_eq!(unicode_to_typst('≪'), Some("lt.double"));
    assert_eq!(unicode_to_typst('≫'), Some("gt.double"));
    assert_eq!(unicode_to_typst('⊆'), Some("subset.eq"));
    assert_eq!(unicode_to_typst('⊇'), Some("supset.eq"));
    assert_eq!(unicode_to_typst('∝'), Some("prop"));
    assert_eq!(unicode_to_typst('∴'), Some("therefore"));
    assert_eq!(unicode_to_typst('∵'), Some("because"));
}

#[test]
fn test_extended_relations_in_math_text() {
    assert_eq!(map_math_text("a≡b"), "a equiv b");
    assert_eq!(map_math_text("A⊆B"), "A subset.eq B");
}

// --- Arrow symbol mappings ---

#[test]
fn test_arrow_symbols() {
    assert_eq!(unicode_to_typst('←'), Some("arrow.l"));
    assert_eq!(unicode_to_typst('↑'), Some("arrow.t"));
    assert_eq!(unicode_to_typst('→'), Some("arrow.r"));
    assert_eq!(unicode_to_typst('↓'), Some("arrow.b"));
    assert_eq!(unicode_to_typst('↔'), Some("arrow.l.r"));
    assert_eq!(unicode_to_typst('↦'), Some("arrow.r.bar"));
    assert_eq!(unicode_to_typst('↪'), Some("arrow.r.hook"));
    assert_eq!(unicode_to_typst('↼'), Some("harpoon.lt"));
    assert_eq!(unicode_to_typst('⇀'), Some("harpoon.rt"));
    assert_eq!(unicode_to_typst('⇐'), Some("arrow.l.double"));
    assert_eq!(unicode_to_typst('⇒'), Some("arrow.r.double"));
    assert_eq!(unicode_to_typst('⇔'), Some("arrow.l.r.double"));
}

#[test]
fn test_arrow_in_math_text() {
    assert_eq!(map_math_text("x→y"), "x arrow.r y");
    assert_eq!(map_math_text("A⇒B"), "A arrow.r.double B");
}

// --- Additional operator mappings ---

#[test]
fn test_additional_operators() {
    assert_eq!(unicode_to_typst('∠'), Some("angle"));
    assert_eq!(unicode_to_typst('∧'), Some("and"));
    assert_eq!(unicode_to_typst('∨'), Some("or"));
    assert_eq!(unicode_to_typst('∘'), Some("compose"));
    assert_eq!(unicode_to_typst('⋅'), Some("dot.op"));
    assert_eq!(unicode_to_typst('∓'), Some("minus.plus"));
    assert_eq!(unicode_to_typst('¬'), Some("not"));
    assert_eq!(unicode_to_typst('⊕'), Some("plus.o"));
    assert_eq!(unicode_to_typst('⊗'), Some("times.o"));
    assert_eq!(unicode_to_typst('⊙'), Some("dot.o"));
    assert_eq!(unicode_to_typst('⊢'), Some("tack.r"));
    assert_eq!(unicode_to_typst('⊣'), Some("tack.l"));
    assert_eq!(unicode_to_typst('⊤'), Some("top"));
    assert_eq!(unicode_to_typst('⊥'), Some("perp"));
}

#[test]
fn test_operators_in_math_text() {
    assert_eq!(map_math_text("a∧b"), "a and b");
    assert_eq!(map_math_text("¬p"), "not p");
    assert_eq!(map_math_text("f∘g"), "f compose g");
}

// --- Floor/ceiling delimiter tests ---

#[test]
fn test_floor_ceiling_delimiters() {
    assert_eq!(map_delimiter("⌈"), r"\⌈");
    assert_eq!(map_delimiter("⌉"), r"\⌉");
    assert_eq!(map_delimiter("⌊"), r"\⌊");
    assert_eq!(map_delimiter("⌋"), r"\⌋");
}

#[test]
fn test_floor_delimiter_via_omml() {
    let xml = r#"<m:d><m:dPr><m:begChr m:val="⌊"/><m:endChr m:val="⌋"/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>"#;
    assert_eq!(omml_to_typst(xml), r"lr(size: #(82.2% + 0.1em), \⌊x\⌋)");
}

#[test]
fn test_ceiling_delimiter_via_omml() {
    let xml = r#"<m:d><m:dPr><m:begChr m:val="⌈"/><m:endChr m:val="⌉"/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>"#;
    assert_eq!(omml_to_typst(xml), r"lr(size: #(82.2% + 0.1em), \⌈x\⌉)");
}

// --- Extended accent mappings ---

#[test]
fn test_extended_accents() {
    assert_eq!(map_accent("\u{0301}"), "acute");
    assert_eq!(map_accent("\u{0300}"), "grave");
    assert_eq!(map_accent("\u{0305}"), "macron");
    assert_eq!(map_accent("\u{030A}"), "circle");
}

#[test]
fn test_acute_accent_via_omml() {
    let xml =
        r#"<m:acc><m:accPr><m:chr m:val="́"/></m:accPr><m:e><m:r><m:t>a</m:t></m:r></m:e></m:acc>"#;
    assert_eq!(omml_to_typst(xml), "acute(a)");
}

#[test]
fn test_grave_accent_via_omml() {
    let xml =
        r#"<m:acc><m:accPr><m:chr m:val="̀"/></m:accPr><m:e><m:r><m:t>a</m:t></m:r></m:e></m:acc>"#;
    assert_eq!(omml_to_typst(xml), "grave(a)");
}

// --- Additional n-ary operator mappings ---

#[test]
fn test_additional_nary_operators() {
    assert_eq!(map_nary_operator("\u{2210}"), "product.co");
    assert_eq!(map_nary_operator("\u{22C0}"), "and.big");
    assert_eq!(map_nary_operator("\u{22C1}"), "or.big");
    assert_eq!(map_nary_operator("\u{22C2}"), "inter.big");
}

#[test]
fn test_coproduct_via_omml() {
    let xml = r#"<m:nary><m:naryPr><m:chr m:val="∐"/></m:naryPr><m:sub><m:r><m:t>i</m:t></m:r></m:sub><m:sup/><m:e><m:r><m:t>A</m:t></m:r></m:e></m:nary>"#;
    assert_eq!(omml_to_typst(xml), "product.co_i A");
}

#[test]
fn test_big_and_via_omml() {
    let xml = r#"<m:nary><m:naryPr><m:chr m:val="⋀"/></m:naryPr><m:sub><m:r><m:t>i</m:t></m:r></m:sub><m:sup/><m:e><m:r><m:t>p</m:t></m:r></m:e></m:nary>"#;
    assert_eq!(omml_to_typst(xml), "and.big_i p");
}

// --- Issue #2154: empty operands ---

/// Each structure with an operand slot per `{}`, and the number of slots.
#[cfg(not(target_arch = "wasm32"))]
const STRUCTURES: [(&str, usize); 35] = [
    ("<m:sSup><m:e>{}</m:e><m:sup>{}</m:sup></m:sSup>", 2),
    ("<m:sSub><m:e>{}</m:e><m:sub>{}</m:sub></m:sSub>", 2),
    (
        "<m:sSubSup><m:e>{}</m:e><m:sub>{}</m:sub><m:sup>{}</m:sup></m:sSubSup>",
        3,
    ),
    ("<m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>", 2),
    (
        r#"<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f>"#,
        2,
    ),
    (
        r#"<m:f><m:fPr><m:type m:val="lin"/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f>"#,
        2,
    ),
    (
        r#"<m:f><m:fPr><m:type m:val="skw"/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f>"#,
        2,
    ),
    (
        "<m:sSup><m:e><m:limLow><m:e>{}</m:e><m:lim>{}</m:lim></m:limLow></m:e><m:sup>{}</m:sup></m:sSup>",
        3,
    ),
    ("<m:rad><m:deg>{}</m:deg><m:e>{}</m:e></m:rad>", 2),
    (
        "<m:nary><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:nary>",
        3,
    ),
    (
        r#"<m:nary><m:naryPr><m:chr m:val="+"/><m:limLoc m:val="undOvr"/></m:naryPr><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:nary>"#,
        3,
    ),
    ("<m:func><m:fName>{}</m:fName><m:e>{}</m:e></m:func>", 2),
    ("<m:limLow><m:e>{}</m:e><m:lim>{}</m:lim></m:limLow>", 2),
    ("<m:limUpp><m:e>{}</m:e><m:lim>{}</m:lim></m:limUpp>", 2),
    (
        "<m:limLow><m:e><m:groupChr><m:e>{}</m:e></m:groupChr></m:e><m:lim>{}</m:lim></m:limLow>",
        2,
    ),
    (
        r#"<m:limUpp><m:e><m:groupChr><m:groupChrPr><m:chr m:val="⏞"/></m:groupChrPr><m:e>{}</m:e></m:groupChr></m:e><m:lim>{}</m:lim></m:limUpp>"#,
        2,
    ),
    ("<m:acc><m:e>{}</m:e></m:acc>", 1),
    ("<m:bar><m:e>{}</m:e></m:bar>", 1),
    (
        r#"<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>{}</m:e></m:bar>"#,
        1,
    ),
    ("<m:groupChr><m:e>{}</m:e></m:groupChr>", 1),
    (
        "<m:sPre><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:sPre>",
        3,
    ),
    ("<m:box><m:e>{}</m:e></m:box>", 1),
    ("<m:borderBox><m:e>{}</m:e></m:borderBox>", 1),
    (
        r#"<m:borderBox><m:borderBoxPr><m:hideTop/><m:strikeH/><m:strikeV/></m:borderBoxPr><m:e>{}</m:e></m:borderBox>"#,
        1,
    ),
    (
        r#"<m:borderBox><m:borderBoxPr><m:hideTop/><m:hideBot/><m:hideLeft/><m:hideRight/><m:strikeBLTR/><m:strikeTLBR/></m:borderBoxPr><m:e>{}</m:e></m:borderBox>"#,
        1,
    ),
    ("<m:phant><m:e>{}</m:e></m:phant>", 1),
    (
        r#"<m:phant><m:phantPr><m:show m:val="0"/><m:zeroWid/></m:phantPr><m:e>{}</m:e></m:phant>"#,
        1,
    ),
    ("<m:d><m:e>{}</m:e></m:d>", 1),
    (
        r#"<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e>{}</m:e></m:d>"#,
        1,
    ),
    (
        r#"<m:d><m:dPr><m:begChr m:val=""/><m:endChr m:val="|"/></m:dPr><m:e>{}</m:e><m:e>{}</m:e></m:d>"#,
        2,
    ),
    ("<m:d><m:e>{}</m:e><m:e>{}</m:e></m:d>", 2),
    (
        r#"<m:d><m:dPr><m:begChr m:val=""/><m:endChr m:val=""/></m:dPr><m:e>{}</m:e></m:d>"#,
        1,
    ),
    ("<m:m><m:mr><m:e>{}</m:e><m:e>{}</m:e></m:mr></m:m>", 2),
    ("<m:eqArr><m:e>{}</m:e><m:e>{}</m:e></m:eqArr>", 2),
    (
        "<m:f><m:num><m:eqArr><m:e>{}</m:e><m:e>{}</m:e></m:eqArr></m:num><m:den>{}</m:den></m:f>",
        3,
    ),
];

/// Every structure with `x` or `empty` in each of its slots, as OMML.
#[cfg(not(target_arch = "wasm32"))]
fn structures_with_empty_operands(empty: &str) -> Vec<String> {
    let mut equations: Vec<String> = Vec::new();
    for (structure, slots) in STRUCTURES {
        for mask in 0..1_u32 << slots {
            let mut equation: String = structure.to_string();
            for slot in 0..slots {
                let operand: &str = match mask >> slot & 1 {
                    0 => "<m:r><m:t>x</m:t></m:r>",
                    _ => empty,
                };
                equation = equation.replacen("{}", operand, 1);
            }
            equations.push(equation);
        }
    }
    equations
}

/// An equation that is not valid Typst fails the whole document, so no
/// structure may produce one, whichever of its operands are empty and however
/// the package writes that.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_operand_leaves_every_structure_valid() {
    for empty in [
        "",
        "<m:r/>",
        "<m:r><m:t/></m:r>",
        "<m:r><m:t></m:t></m:r>",
        r#"<m:r><m:t xml:space="preserve"> </m:t></m:r>"#,
    ] {
        for equation in structures_with_empty_operands(empty) {
            for omml in [
                equation.clone(),
                equation.replace("<m:e></m:e>", "<m:e/>"),
                equation.replace("<m:e></m:e>", ""),
            ] {
                // A delimiter right after the operand must not join it.
                let typst: String = omml_to_typst(&format!("{omml}{omml}<m:d><m:e/></m:d>"));
                let source: String = format!("before ${typst}$ after");
                if let Err(error) = crate::render::pdf::compiled_text_runs(&source, 0) {
                    panic!("{omml} became `{typst}`: {error}");
                }
            }
        }
    }
}

/// Word leaves an empty operand blank, the size of the dotted square it shows
/// on screen.
#[test]
fn an_empty_operand_keeps_the_size_word_gives_it() {
    let blank: &str = "upright(#box(width: 0.919em, height: 0.778em))";
    let x: &str = "<m:r><m:t>x</m:t></m:r>";
    for (omml, expected) in [
        (
            format!("<m:sSup><m:e>{x}</m:e><m:sup><m:r/></m:sup></m:sSup>"),
            format!("x^({blank})"),
        ),
        (
            format!("<m:sSub><m:e/><m:sub>{x}</m:sub></m:sSub>"),
            format!("{blank}_x"),
        ),
        (
            format!("<m:f><m:num>{x}</m:num><m:den/></m:f>"),
            format!("frac(x, {blank})"),
        ),
        ("<m:acc><m:e/></m:acc>".to_string(), format!("hat({blank})")),
        (
            format!("<m:m><m:mr><m:e/><m:e>{x}</m:e></m:mr></m:m>"),
            matrix(&[vec![blank, "x"]]),
        ),
        (
            format!("<m:eqArr><m:e>{x}</m:e><m:e/></m:eqArr>"),
            equation_array(&["x", blank]),
        ),
    ] {
        assert_eq!(omml_to_typst(&omml), expected, "{omml}");
    }
}

/// A space typed into an operand is content: Word draws the space and no blank.
#[test]
fn an_operand_holding_a_space_is_not_empty() {
    let omml = r#"<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t xml:space="preserve"> </m:t></m:r></m:sup></m:sSup>"#;
    assert_eq!(omml_to_typst(omml), "x^(\" \")");
}

/// Six display equations, each missing an operand, between lines of text. Any
/// one of them used to fail the conversion of the whole document.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_document_with_empty_operands_converts() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2154-empty-equation-operands.docx");
    let (document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the fixture parses");
    let output = crate::render::typst_gen::generate_typst(&document).expect("it generates");
    let text: String = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .expect("it compiles")
        .into_iter()
        .map(|run| run.text)
        .collect();
    assert!(text.starts_with("Before the equations."), "{text}");
    assert!(text.ends_with("After the equations."), "{text}");
    assert_eq!(text.matches('𝑥').count(), 5, "{text}");
}

// --- Issue #2858: characters that mean something to Typst ---

/// The characters of `$typst$` as set on the page, with the math letters and
/// signs back in the form a document writes them.
#[cfg(not(target_arch = "wasm32"))]
fn set_characters(typst: &str) -> String {
    let source: String = format!("${typst}$");
    let runs = crate::render::pdf::compiled_text_runs(&source, 0)
        .unwrap_or_else(|error| panic!("`{typst}`: {error}"));
    let text: String = runs.iter().map(|run| run.text.as_str()).collect();
    // Two primes in a row are one glyph.
    text.replace('″', "′′")
        .chars()
        .map(|character| match character {
            '𝐴'..='𝑍' => char::from(b'A' + (character as u32 - '𝐴' as u32) as u8),
            '𝑎'..='𝑧' => char::from(b'a' + (character as u32 - '𝑎' as u32) as u8),
            'ℎ' => 'h',
            '−' => '-',
            '∗' => '*',
            '′' => '\'',
            '∼' => '~',
            other => other,
        })
        .collect()
}

fn printable_ascii() -> impl Iterator<Item = char> {
    ('!'..='~').chain(['√', '∛', '∜'])
}

/// `<m:t>` is text. Whatever stands in it is set, and nothing else.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn every_character_of_an_equation_is_set_as_it_is() {
    for character in printable_ascii() {
        for text in [
            format!("{character}"),
            format!("x{character}"),
            format!("{character}x"),
            format!("x{character}x"),
            format!("2{character}2"),
            format!("{character}{character}"),
        ] {
            let typst: String = map_math_text(&text);
            assert_eq!(set_characters(&typst), text, "{text} became `{typst}`");
        }
    }
}

/// Typst reads these as one sign, a comment, a spread, a name, a call or code.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn characters_of_an_equation_do_not_join() {
    for text in [
        "->", "<-", "<->", "=>", "<=", ">=", "!=", ":=", "<<", ">>", "||", "[|", "|]", "~>", "...",
        "..x", "//x", "/*x", "x*/", "x1", "x1y2", "sin2", "a.b", "f(x)", "]0,1[", "$5$",
        "#let x=1",
    ] {
        let typst: String = map_math_text(text);
        assert_eq!(set_characters(&typst), text, "{text} became `{typst}`");
    }
}

/// A character must not end the argument or the call that holds it.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn every_character_stays_in_its_operand() {
    for character in printable_ascii() {
        let text: String = character.to_string();
        let run: String = format!(
            "<m:r><m:t>x{}y</m:t></m:r>",
            quick_xml::escape::escape(&text)
        );
        for omml in [
            format!("<m:f><m:num>{run}</m:num><m:den>{run}</m:den></m:f>"),
            format!("<m:sSup><m:e>{run}</m:e><m:sup>{run}</m:sup></m:sSup>"),
            format!("<m:m><m:mr><m:e>{run}</m:e><m:e>{run}</m:e></m:mr></m:m>"),
            format!("<m:sPre><m:sub>{run}</m:sub><m:sup/><m:e>{run}</m:e></m:sPre>"),
            format!("<m:borderBox><m:e>{run}</m:e></m:borderBox><m:box><m:e>{run}</m:e></m:box>"),
            format!(
                "<m:limLow><m:e><m:groupChr><m:e>{run}</m:e></m:groupChr></m:e><m:lim>{run}</m:lim></m:limLow>"
            ),
        ] {
            let typst: String = omml_to_typst(&omml);
            let set: String = set_characters(&typst);
            let operand: String = format!("x{character}y");
            assert_eq!(set.matches(&operand).count(), 2, "{text} gave `{typst}`");
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn any_character_can_be_a_bracket() {
    for character in printable_ascii() {
        let chr: String = quick_xml::escape::escape(character.to_string()).into_owned();
        for (begin, end) in [(chr.as_str(), ")"), ("(", chr.as_str()), (&chr, &chr)] {
            let typst: String = omml_to_typst(&format!(
                r#"<m:d><m:dPr><m:begChr m:val="{begin}"/><m:endChr m:val="{end}"/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>"#
            ));
            assert!(
                set_characters(&typst).contains('x'),
                "{begin}{end} gave `{typst}`"
            );
        }
    }
}

/// The brackets a document can pair in any way, `[a;b[` for one.
#[cfg(not(target_arch = "wasm32"))]
const BRACKETS: &str = "()[]{}|‖∥<>⟨⟩〈〉⌈⌉⌊⌋⟦⟧⟪⟫⟮⟯⎰⎱⦃⦄⦅⦆/";

/// A part of an equation can stand in a function call, as a displayed equation
/// does as a whole, so a bracket or a comma that Typst takes for its own ends
/// the call or adds an argument.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn any_two_brackets_can_stand_around_the_content() {
    let run = |text: char| format!("<m:r><m:t>{text}</m:t></m:r>");
    let delimited = |begin: char, end: char| -> String {
        let [begin, end] = [begin, end]
            .map(|character| quick_xml::escape::escape(character.to_string()).into_owned());
        format!(
            r#"<m:d><m:dPr><m:begChr m:val="{begin}"/><m:endChr m:val="{end}"/></m:dPr><m:e>{}</m:e><m:e>{}</m:e></m:d>"#,
            run('a'),
            run('b')
        )
    };
    for wrap in [
        "{}".to_string(),
        format!("<m:f><m:num>{{}}</m:num><m:den>{}</m:den></m:f>", run('2')),
        format!(
            "<m:sSup><m:e>{}</m:e><m:sup>{{}}</m:sup></m:sSup>",
            run('x')
        ),
        format!(
            "<m:m><m:mr><m:e>{{}}</m:e><m:e>{}</m:e></m:mr></m:m>",
            run('c')
        ),
        r#"<m:d><m:dPr><m:begChr m:val="]"/><m:endChr m:val="("/></m:dPr><m:e>{}</m:e></m:d>"#
            .to_string(),
    ] {
        let source: String = BRACKETS
            .chars()
            .flat_map(|begin| BRACKETS.chars().map(move |end| (begin, end)))
            .map(|(begin, end)| {
                let omml: String = wrap.replace("{}", &delimited(begin, end));
                format!("$inline({})$ ", omml_to_typst(&omml))
            })
            .collect();
        let text: String = crate::render::pdf::compiled_text_runs(&source, 0)
            .unwrap_or_else(|error| panic!("{wrap}: {error}"))
            .into_iter()
            .map(|run| run.text)
            .collect();
        assert!(text.contains('𝑎'), "{wrap}: {text}");
    }
}

/// The same for brackets written as text of a run, where nothing pairs them.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_bracket_in_the_text_of_an_equation_needs_no_partner() {
    for bracket in BRACKETS.chars() {
        for text in [
            format!("{bracket}a"),
            format!("a{bracket}"),
            bracket.to_string(),
        ] {
            let typst: String = map_math_text(&text);
            for source in [
                format!("$inline({typst})$"),
                format!("$frac({typst}, 2)$"),
                format!("$x^({typst})$"),
            ] {
                let set: String = crate::render::pdf::compiled_text_runs(&source, 0)
                    .unwrap_or_else(|error| panic!("`{source}`: {error}"))
                    .into_iter()
                    .map(|run| run.text)
                    .collect();
                assert!(set.contains(bracket), "`{source}` set {set}");
            }
        }
    }
}

/// Word grows both brackets with their content, whichever way they face.
#[test]
fn brackets_grow_with_their_content_whichever_way_they_face() {
    let fraction =
        "<m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f>";
    for (begin, end, expected) in [
        ("[", "[", r"lr(size: #(82.2% + 0.1em), \[frac(x, y)\[)"),
        ("]", "[", r"lr(size: #(82.2% + 0.1em), \]frac(x, y)\[)"),
        ("|", "|", r"lr(size: #(82.2% + 0.1em), \|frac(x, y)\|)"),
        ("∥", "∥", "lr(size: #(82.2% + 0.1em), ‖frac(x, y)‖)"),
        ("〈", "〉", r"lr(size: #(82.2% + 0.1em), \⟨frac(x, y)\⟩)"),
        ("a", "a", "lr(size: #(82.2% + 0.1em), a frac(x, y)a)"),
    ] {
        assert_eq!(
            omml_to_typst(&format!(
                r#"<m:d><m:dPr><m:begChr m:val="{begin}"/><m:endChr m:val="{end}"/></m:dPr><m:e>{fraction}</m:e></m:d>"#
            )),
            expected
        );
    }
}

/// Word sets a typed space on top of the space around an operator. It absorbs
/// one after a comma and nearly so after a colon, where Typst leaves a space of
/// its own. After a full stop Word leaves a space and Typst does not, so the
/// typed one is set.
#[test]
fn typed_spaces_of_an_equation_are_set() {
    for (text, typst) in [
        ("a = b", r#"a" "=" "b"#),
        ("  [2]  ", r#""  "\[2\]"  ""#),
        ("a\n b", r#"a"  "b"#),
        ("a\u{2003}b", "a\"\u{2003}\"b"),
        ("a, b", r"a\, b"),
        ("a,  b", r#"a\," "b"#),
        ("가 나", r#"upright("가")" "upright("나")"#),
        ("a: b", r"a\: b"),
        ("a. b", r#"a\." "b"#),
        ("sin x", r#"s i n" "x"#),
        ("sin (x)", r#"s i n" "\(x\)"#),
    ] {
        assert_eq!(map_math_text(text), typst, "{text}");
    }
    // Where one run ends makes no difference. The separator written after `pi`
    // must not add a space to the typed one.
    for (first, second, typst) in [
        ("π", " x", r#"pi" "x"#),
        ("a,", " b", r"a\, b"),
        ("a,", "  b", r#"a\," "b"#),
        ("a, ", "b", r"a\, b"),
        ("a, ", " b", r#"a\," "b"#),
        ("sin ", " x", r#"s i n" "" "x"#),
    ] {
        let runs = format!("<m:r><m:t>{first}</m:t></m:r><m:r><m:t>{second}</m:t></m:r>");
        assert_eq!(omml_to_typst(&runs), typst, "{first}|{second}");
    }
}

/// The Typst math for an equation array with these lines.
fn equation_array(lines: &[&str]) -> String {
    let rows: Vec<Vec<&str>> = lines.iter().map(|line| vec![*line]).collect();
    format!("mat(delim: #none, row-gap: #0pt, {})", stacked_rows(&rows))
}

/// The Typst math for a matrix with these cells.
fn matrix(rows: &[Vec<&str>]) -> String {
    format!(
        "mat(delim: #none, column-gap: #1em, row-gap: #0pt, {})",
        stacked_rows(rows)
    )
}

/// The rows of an array or a matrix, at the size of the line around it. The boxes
/// keep two rows as far apart as two lines of Cambria.
fn stacked_rows(rows: &[Vec<&str>]) -> String {
    let rows: Vec<String> = rows
        .iter()
        .enumerate()
        .map(|(index, cells)| {
            let strut: &str = match (index == 0, index + 1 == rows.len()) {
                (true, true) => "",
                (true, false) => " class(\"closing\", #box(height: 0.2222em, baseline: 0.2222em))",
                (false, false) => " class(\"closing\", #box(height: 1.1724em, baseline: 0.2222em))",
                (false, true) => " class(\"closing\", #box(height: 0.9502em, baseline: 0em))",
            };
            let cells: Vec<String> = cells
                .iter()
                .enumerate()
                .map(|(column, cell)| {
                    let strut: &str = if column == 0 { strut } else { "" };
                    format!("{ARRAY_LINE_STYLE}({cell}{strut})")
                })
                .collect();
            cells.join(", ")
        })
        .collect();
    rows.join("; ")
}

/// In an array `&` aligns the lines and `#` starts the equation's number. In a
/// structure inside a line, and anywhere else, both are characters.
#[test]
fn alignment_marks_of_an_equation_array_are_not_set() {
    let run = |text: &str| format!("<m:r><m:t>{text}</m:t></m:r>");
    let marked: String = run("x&amp;=5#1");
    let plain = r"x\&=5\#1";
    for (omml, typst) in [
        (
            format!("<m:eqArr><m:e>{marked}</m:e><m:e>{marked}</m:e></m:eqArr>"),
            equation_array(&["x&=51", "x&=51"]),
        ),
        (
            format!(
                "<m:eqArr><m:e><m:f><m:num>{marked}</m:num><m:den>{marked}</m:den></m:f></m:e></m:eqArr>"
            ),
            equation_array(&[&format!("frac({plain}, {plain})")]),
        ),
        (marked.clone(), plain.to_string()),
    ] {
        assert_eq!(omml_to_typst(&omml), typst);
    }
}

/// Seven display equations, four of which each used to fail the conversion of the
/// whole document.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_document_with_literal_equation_text_converts() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2858-equation-literal-text.docx");
    let (document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the fixture parses");
    let output = crate::render::typst_gen::generate_typst(&document).expect("it generates");
    let text: String = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .expect("it compiles")
        .into_iter()
        .map(|run| run.text)
        .collect();
    for equation in ["𝑥1+𝑥2=5", "𝑥<5&𝑦>1", "$5 #1 \"𝑎\"", "𝑎/𝑏+𝑐\\𝑑+𝑒_1"]
    {
        assert!(text.contains(equation), "no {equation} in {text}");
    }
}

// --- Issue #2861: structures that lost their content or their brackets ---

fn run(text: &str) -> String {
    format!("<m:r><m:t>{text}</m:t></m:r>")
}

/// An `m:d` around `parts` with the given `m:dPr` children.
fn delimited(properties: &str, parts: &[String]) -> String {
    let parts: String = parts
        .iter()
        .map(|part| format!("<m:e>{part}</m:e>"))
        .collect();
    format!("<m:d><m:dPr>{properties}</m:dPr>{parts}</m:d>")
}

/// The runs of an equation on the page, set in the style of a line of text.
#[cfg(not(target_arch = "wasm32"))]
fn set_runs(omml: &str) -> Vec<crate::render::pdf::PlacedTextRun> {
    let typst: String = omml_to_typst(omml).replace(ARRAY_LINE_STYLE, "inline");
    crate::render::pdf::compiled_text_runs(&format!("${typst}$"), 0)
        .unwrap_or_else(|error| panic!("`{typst}`: {error}"))
}

/// Where the text `text` of an equation starts, from the left and from the top.
#[cfg(not(target_arch = "wasm32"))]
fn place_of(omml: &str, text: &str) -> (f64, f64) {
    let runs = set_runs(omml);
    let found = runs
        .iter()
        .find(|run| run.text == text)
        .unwrap_or_else(|| panic!("no {text} in {omml}"));
    (found.left_pt, found.baseline_pt)
}

#[cfg(not(target_arch = "wasm32"))]
fn characters_of(omml: &str) -> String {
    set_characters(&omml_to_typst(omml).replace(ARRAY_LINE_STYLE, "inline"))
}

/// `⁷₃X`: both scripts stand to the left of the letter.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn scripts_before_the_base_stand_to_its_left() {
    let omml: String = format!(
        "<m:sPre><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:sPre>{}",
        run("3"),
        run("7"),
        run("X"),
        run("+y")
    );
    let (base_left, base_line) = place_of(&omml, "𝑋");
    let (sub_left, sub_line) = place_of(&omml, "3");
    let (sup_left, sup_line) = place_of(&omml, "7");
    assert!(sub_left < base_left && sup_left < base_left);
    assert!(sup_line < base_line && base_line < sub_line);
    assert!(characters_of(&omml).ends_with("+y"));
}

/// Boxes, frames, phantoms that are shown and marks of inserted text leave their
/// content in the equation.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_structure_around_a_part_of_an_equation_keeps_it() {
    let part: String = run("abc");
    for structure in [
        format!("<m:box><m:boxPr><m:opEmu/></m:boxPr><m:e>{part}</m:e></m:box>"),
        format!("<m:borderBox><m:e>{part}</m:e></m:borderBox>"),
        format!(
            "<m:borderBox><m:borderBoxPr><m:strikeH/></m:borderBoxPr><m:e>{part}</m:e></m:borderBox>"
        ),
        format!("<m:phant><m:e>{part}</m:e></m:phant>"),
        format!(
            r#"<m:phant><m:phantPr><m:show m:val="1"/></m:phantPr><m:e>{part}</m:e></m:phant>"#
        ),
        format!(r#"<w:ins w:id="1">{part}</w:ins>"#),
        format!("<w:sdt><w:sdtPr><w:id/></w:sdtPr><w:sdtContent>{part}</w:sdtContent></w:sdt>"),
    ] {
        let omml: String = format!("{}{structure}{}", run("x+"), run("+y"));
        assert_eq!(characters_of(&omml), "x+abc+y", "{structure}");
    }
    let deleted: String = format!(r#"{}<w:del w:id="1">{part}</w:del>{}"#, run("x+"), run("y"));
    assert_eq!(characters_of(&deleted), "x+y");
}

/// A hidden phantom leaves the place of its content blank, or none with
/// `m:zeroWid`.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_hidden_phantom_only_keeps_its_place() {
    let with = |properties: &str| -> String {
        format!(
            "{}<m:phant><m:phantPr>{properties}</m:phantPr><m:e>{}</m:e></m:phant>{}",
            run("x"),
            run("abc"),
            run("y")
        )
    };
    let shown: String = with("");
    let hidden: String = with(r#"<m:show m:val="0"/>"#);
    let without_width: String = with(r#"<m:show m:val="0"/><m:zeroWid m:val="1"/>"#);
    assert_eq!(characters_of(&hidden), "xy");
    let left_of_y = |omml: &str| {
        let runs = set_runs(omml);
        let last = runs.last().unwrap();
        assert!(last.text.ends_with('𝑦'), "{omml}");
        last.left_pt
    };
    let shown_left: f64 = place_of(&(shown + &run("=2")), "2").0;
    let hidden_left: f64 = place_of(&(hidden.clone() + &run("=2")), "2").0;
    assert!((shown_left - hidden_left).abs() < 0.01);
    assert!(left_of_y(&hidden) - left_of_y(&without_width) > 10.0);
}

/// Word draws a line on every side of a frame that is not hidden, and leaves
/// room for it there.
#[test]
fn a_frame_has_lines_and_room_on_the_sides_it_shows() {
    let frame = |properties: &str| -> String {
        omml_to_typst(&format!(
            "<m:borderBox><m:borderBoxPr>{properties}</m:borderBoxPr><m:e>{}</m:e></m:borderBox>",
            run("x")
        ))
    };
    let all: String = frame("");
    assert!(all.contains("stroke: (top: 0.065em, bottom: 0.065em, left: 0.065em, right: 0.065em)"));
    assert!(all.contains("inset: (top: 0.2em, bottom: 0.2em, left: 0.2em, right: 0.2em)"));
    assert!(!all.contains("line("));

    let two: String = frame(r#"<m:hideTop m:val="1"/><m:hideLeft/><m:hideRight m:val="0"/>"#);
    assert!(two.contains("stroke: (bottom: 0.065em, right: 0.065em)"));
    assert!(two.contains("inset: (bottom: 0.2em, right: 0.2em)"));

    let struck: String =
        frame("<m:hideTop/><m:hideBot/><m:hideLeft/><m:hideRight/><m:strikeBLTR/>");
    assert!(struck.contains("stroke: (:)") && struck.contains("inset: (:)"));
    assert_eq!(struck.matches("place(line(").count(), 1);
    assert!(struck.contains("start: (0pt, height), end: (width, 0pt)"));
}

/// Word draws the one bracket there is, as high as the content, and leaves the
/// brackets of the content alone.
#[test]
fn a_bracket_without_a_partner_is_drawn() {
    let fraction: String = format!(
        "<m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>",
        run("x"),
        run("y")
    );
    for (begin, end, expected) in [
        (
            "{",
            "",
            r#"lr(size: #(82.2% + 0.1em), \{frac(x, y)class("closing", #box()))"#,
        ),
        (
            "",
            "|",
            r#"lr(size: #(82.2% + 0.1em), class("opening", #box())frac(x, y)\|)"#,
        ),
        ("", "", "frac(x, y)"),
    ] {
        let properties: String = format!(r#"<m:begChr m:val="{begin}"/><m:endChr m:val="{end}"/>"#);
        assert_eq!(
            omml_to_typst(&delimited(&properties, std::slice::from_ref(&fraction))),
            expected
        );
    }
}

/// Word separates the parts with a bar unless the equation names another sign.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_parts_between_brackets_keep_their_separator() {
    let parts: [String; 3] = ["A", "B", "C"].map(run);
    for (properties, expected) in [
        ("", "(A|B|C)"),
        (r#"<m:sepChr m:val=";"/>"#, "(A;B;C)"),
        (r#"<m:sepChr m:val=","/>"#, "(A,B,C)"),
        (r#"<m:sepChr m:val=""/>"#, "(ABC)"),
        (r#"<m:begChr m:val=""/><m:endChr m:val=""/>"#, "A|B|C"),
    ] {
        assert_eq!(characters_of(&delimited(properties, &parts)), expected);
    }
}

/// A matrix has the brackets of the `m:d` around it and none of its own.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_matrix_has_no_brackets_of_its_own() {
    let matrix: String = format!(
        "<m:m><m:mr><m:e>{}</m:e><m:e>{}</m:e></m:mr></m:m>",
        run("a"),
        run("b")
    );
    assert_eq!(characters_of(&matrix), "ab");
    let square: &str = r#"<m:begChr m:val="["/><m:endChr m:val="]"/>"#;
    assert_eq!(
        characters_of(&delimited(square, std::slice::from_ref(&matrix))),
        "[ab]"
    );
    // Its cells are as large as the text of the line.
    let size = |omml: &str| set_runs(omml).last().unwrap().font_size_pt;
    assert_eq!(size(&matrix), size(&run("b")));
}

/// The number a Typst document prints.
#[cfg(not(target_arch = "wasm32"))]
fn printed_number(source: &str) -> f64 {
    let runs = crate::render::pdf::compiled_text_runs(source, 0)
        .unwrap_or_else(|error| panic!("`{source}`: {error}"));
    let text: String = runs.iter().map(|run| run.text.as_str()).collect();
    text.parse()
        .unwrap_or_else(|error| panic!("{text}: {error}"))
}

/// Two rows of letters are as far apart as two lines of Cambria, whichever letters
/// they are, and the array ends at its first and last characters: Word gives it no room above or
/// below them.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn rows_are_a_line_apart_and_the_array_as_high_as_its_characters() {
    let array = |rows: &[&str]| -> String {
        let rows: String = rows
            .iter()
            .map(|text| format!("<m:mr><m:e>{}</m:e></m:mr>", run(text)))
            .collect();
        format!("<m:m>{rows}</m:m>")
    };
    let line_pt: f64 = 1.1724 * 11.0;
    let baselines: Vec<f64> = set_runs(&array(&["a", "b", "y", "c"]))
        .iter()
        .map(|run| run.baseline_pt)
        .collect();
    for pair in baselines.windows(2) {
        assert!((pair[1] - pair[0] - line_pt).abs() < 0.05, "{baselines:?}");
    }

    let height = |rows: &[&str]| -> f64 {
        let typst: String = omml_to_typst(&array(rows)).replace(ARRAY_LINE_STYLE, "inline");
        printed_number(&format!(
            "#set text(top-edge: \"bounds\", bottom-edge: \"bounds\")\n\
             #context {{ let size = measure($inline({typst})$); str(size.height.pt()) }}"
        ))
    };
    let one: f64 = height(&["b"]);
    let two: f64 = height(&["b", "b"]);
    assert!(one < 10.0, "{one}pt");
    assert!((two - one - line_pt).abs() < 0.05, "{one}pt and {two}pt");
}

/// Word makes a bracket as high as its content. The next larger one of the font
/// is not taken where a smaller one covers most of it.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_bracket_is_not_much_higher_than_its_content() {
    let fraction: String = format!(
        "<m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>",
        run("p"),
        run("q")
    );
    let height = |omml: &str| -> f64 {
        let source: String = format!(
            "#context {{ let height = measure($display({})$).height; str(height.pt()) }}",
            omml_to_typst(omml)
        );
        printed_number(&source)
    };
    let bare: f64 = height(&fraction);
    let bracketed: f64 = height(&delimited("", &[fraction]));
    assert!(bracketed - bare < 3.0, "{bare}pt and {bracketed}pt");
}

/// The text of the first page of a DOCX file, without spaces.
#[cfg(not(target_arch = "wasm32"))]
fn converted_text(docx: &[u8]) -> String {
    let (document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        docx,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the fixture parses");
    let output = crate::render::typst_gen::generate_typst(&document).expect("it generates");
    let text: String = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .expect("it compiles")
        .into_iter()
        .map(|run| run.text)
        .collect();
    text.split_whitespace().collect()
}

/// Ten lines with a structure each. All but the hidden part used to lose
/// something or to get a sign that Word does not draw.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_document_with_every_equation_structure_keeps_its_text() {
    let text: String = converted_text(include_bytes!(
        "../../../../tests/fixtures/docx/issue-2861-equation-structures.docx"
    ));
    for part in [
        "𝐶146→𝑁147+𝑒−",
        "{𝑥,𝑥≥0",
        "𝐺(𝑥)|=2",
        "𝐴=[1001]",
        "brackets:𝑎𝑐𝑏𝑑in",
        "𝑃(𝐴|𝐵)=0.5,𝑄(𝑎;𝑏)",
        "𝑎=𝑏+𝐸=𝑚𝑐2",
        "𝑥+𝑦=𝑥",
        "1+3",
        "𝑝+𝑞=1",
    ] {
        assert!(text.contains(part), "no {part} in {text}");
    }
}

// --- Issue #2878: large operators that were printed as sums ---

/// An `m:nary` with a lower limit `3`, an upper one `7` and the letter `f`.
fn nary(properties: &str) -> String {
    format!(
        "<m:nary><m:naryPr>{properties}</m:naryPr><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:nary>",
        run("3"),
        run("7"),
        run("f")
    )
}

/// Word writes no sign for an integral, the default of `m:chr`.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_operator_without_a_sign_is_an_integral() {
    let without_properties: String = nary("").replace("<m:naryPr></m:naryPr>", "");
    for omml in [
        nary(""),
        nary(r#"<m:limLoc m:val="subSup"/>"#),
        nary(r#"<m:limLoc m:val="undOvr"/><m:ctrlPr/>"#),
        without_properties,
    ] {
        let text: String = characters_of(&omml);
        assert!(text.contains('∫') && !text.contains('∑'), "{omml}: {text}");
    }
    for unsigned in ["<m:chr/>", r#"<m:chr m:val=""/>"#] {
        let text: String = characters_of(&nary(unsigned));
        assert!(!text.contains(['∫', '∑']), "{unsigned}: {text}");
    }
}

/// Signs of large operators, and `+`, which is none: each is printed as itself.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_large_operator_keeps_its_sign() {
    for sign in "∑∏∐∫∬∭∮∯∰∱∲∳⋀⋁⋂⋃⨀⨁⨂⨄⨆⨿+".chars() {
        let omml: String = nary(&format!(r#"<m:chr m:val="{sign}"/>"#));
        let text: String = characters_of(&omml);
        assert!(text.contains(sign), "{sign} became {text}");
        assert_eq!(text.contains('∑'), sign == '∑', "{sign} became {text}");
    }
}

/// `m:limLoc` moves the limits in a displayed equation. In a line of text Word sets
/// them at the side of the sign, whatever it says.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_limits_of_an_operator_stand_where_the_equation_puts_them() {
    // At the side of the sign the lower limit starts where the sign ends, below it
    // well before that. The signs are wide, but an integral is not.
    let is_above_and_below = |properties: &str, style: &str| -> bool {
        let typst: String = omml_to_typst(&nary(properties));
        let runs =
            crate::render::pdf::compiled_text_runs(&format!("${style}({typst})$"), 0).unwrap();
        let sign = &runs
            .iter()
            .find(|run| run.text.contains(['∑', '∫', '⨁']))
            .unwrap_or_else(|| panic!("no sign in `{typst}`"));
        let limit = runs.iter().find(|run| run.text == "3").unwrap();
        let reach_pt: f64 = if sign.text.contains('∫') { 3.0 } else { 9.0 };
        limit.left_pt < sign.left_pt + reach_pt
    };
    let integral = "";
    let sum = r#"<m:chr m:val="∑"/>"#;
    let direct_sum = r#"<m:chr m:val="⨁"/>"#;
    let above_and_below = r#"<m:limLoc m:val="undOvr"/>"#;
    let at_the_side = r#"<m:limLoc m:val="subSup"/>"#;
    for (sign, location, expected) in [
        (integral, "", false),
        (integral, at_the_side, false),
        (integral, above_and_below, true),
        (sum, "", true),
        (sum, at_the_side, false),
        (sum, above_and_below, true),
        (direct_sum, "", true),
        (direct_sum, at_the_side, false),
    ] {
        let properties: String = format!("{sign}{location}");
        assert_eq!(
            is_above_and_below(&properties, "display"),
            expected,
            "{properties}"
        );
        assert!(!is_above_and_below(&properties, "inline"), "{properties}");
    }
}

/// Six of the eight signs used to be sums as the other two are.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_document_keeps_the_signs_of_its_large_operators() {
    let text: String = converted_text(include_bytes!(
        "../../../../tests/fixtures/docx/issue-2878-large-operators.docx"
    ));
    let signs: String = text
        .chars()
        .filter(|character| "∑∫∯⨁⨂".contains(*character))
        .collect();
    assert_eq!(signs, "∫∯⨁∫∫∑∑⨂", "{text}");
}

/// Word sets a limit below or above a letter in a line of text too.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_limit_stands_below_or_above_its_base() {
    let limited = |structure: &str, base: &str, limit: &str| {
        format!("<m:{structure}><m:e>{base}</m:e><m:lim>{limit}</m:lim></m:{structure}>")
    };
    for base in [run("A"), run("W")] {
        let letter: &str = if base == run("A") { "𝐴" } else { "𝑊" };
        for structure in ["limLow", "limUpp"] {
            let omml: String = limited(structure, &base, &run("7"));
            let runs = set_runs(&omml);
            let place = |text: &str| runs.iter().find(|run| run.text == text).unwrap();
            let (base, limit) = (place(letter), place("7"));
            let is_below: bool = limit.baseline_pt > base.baseline_pt;
            assert_eq!(is_below, structure == "limLow", "{omml}");
            // Centred: both start within the width of the letter.
            assert!(limit.left_pt > base.left_pt, "{omml}");
            assert!(limit.left_pt < base.left_pt + 8.0, "{omml}");
        }
    }

    // An exponent of the whole stands at its side and does not become a limit.
    let base: String = limited("limLow", &run("A"), &run("7"));
    let squared: String = format!(
        "<m:sSup><m:e>{base}</m:e><m:sup>{}</m:sup></m:sSup>",
        run("2")
    );
    let (letter_left, letter_line) = place_of(&squared, "𝐴");
    let (exponent_left, exponent_line) = place_of(&squared, "2");
    assert!(exponent_left > letter_left + 7.0 && exponent_line < letter_line);
}

/// `m:type` of a fraction: `lin` and `skw` have a slash, `noBar` has nothing between
/// its parts.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_fraction_is_set_in_the_way_its_type_says() {
    let fraction = |kind: &str| {
        format!(
            r#"<m:f><m:fPr><m:type m:val="{kind}"/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f>"#,
            run("3"),
            run("7")
        )
    };
    // How far the second part stands below the first and to the right of it.
    let offset = |kind: &str| {
        let omml: String = fraction(kind);
        let (numerator, denominator) = (place_of(&omml, "3"), place_of(&omml, "7"));
        (denominator.0 - numerator.0, denominator.1 - numerator.1)
    };
    let (right, below) = offset("lin");
    assert!(right > 5.0 && below.abs() < 0.01, "{right} {below}");
    let (right, below) = offset("skw");
    assert!(right > 5.0 && below > 3.0, "{right} {below}");
    for kind in ["bar", "noBar"] {
        let (right, below) = offset(kind);
        assert!(right.abs() < 0.1 && below > 7.0, "{kind} {right} {below}");
    }
    let text = |kind: &str| -> String {
        set_runs(&fraction(kind))
            .into_iter()
            .map(|run| run.text)
            .collect()
    };
    for (kind, has_slash) in [
        ("bar", false),
        ("noBar", false),
        ("lin", true),
        ("skw", true),
    ] {
        assert_eq!(text(kind).contains(['/', '\u{2044}']), has_slash, "{kind}");
    }
    assert!(!omml_to_typst(&fraction("noBar")).contains("frac("));
}

/// A binomial coefficient is a fraction without a bar in round brackets. Word puts
/// its parts 15.84pt apart in a displayed equation and 9.12pt in a line at 11pt. The
/// gaps are chosen for Cambria Math; the font of this test sets them up to 0.8pt
/// further apart.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_parts_of_a_binomial_are_as_far_apart_as_in_word() {
    let binomial: String = delimited(
        "",
        &[format!(
            r#"<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f>"#,
            run("3"),
            run("7")
        )],
    );
    for (style, expected) in [("display", 15.84), ("inline", 9.12)] {
        let typst: String = omml_to_typst(&binomial).replace(ARRAY_LINE_STYLE, style);
        let runs =
            crate::render::pdf::compiled_text_runs(&format!("${style}({typst})$"), 0).unwrap();
        let line = |text: &str| {
            let run = runs.iter().find(|run| run.text == text);
            run.unwrap().baseline_pt
        };
        let distance: f64 = line("7") - line("3");
        assert!((distance - expected).abs() < 0.9, "{style}: {distance}pt");
    }
}

/// Two linear fractions and a skewed one have a slash. All used to have a bar instead.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_document_keeps_the_types_of_its_fractions() {
    let text: String = converted_text(include_bytes!(
        "../../../../tests/fixtures/docx/issue-2861-limits-and-fractions.docx"
    ));
    assert_eq!(text.matches(['/', '\u{2044}']).count(), 3, "{text}");
}

// --- Issue #2879: the style of the letters ---

/// A run with the given children of `m:rPr`.
fn styled_run(properties: &str, text: &str) -> String {
    format!(r#"<m:r><m:rPr>{properties}</m:rPr><m:t xml:space="preserve">{text}</m:t></m:r>"#)
}

/// The characters an equation is set in. Script letters come with a selector of
/// their variant, which is left out.
#[cfg(not(target_arch = "wasm32"))]
fn styled_characters(omml: &str) -> String {
    set_runs(omml)
        .into_iter()
        .map(|run| run.text)
        .collect::<String>()
        .replace(['\u{FE00}', '\u{FE01}'], "")
}

/// As Word sets them. Bold reaches letters and digits, not signs, and digits are
/// never in italics.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_letters_of_a_run_have_the_style_it_names() {
    let sty = |style: &str| format!(r#"<m:sty m:val="{style}"/>"#);
    let scr = |alphabet: &str| format!(r#"<m:scr m:val="{alphabet}"/>"#);
    for (properties, text, expected) in [
        (String::new(), "Ax1", "𝐴𝑥1"),
        (sty("i"), "Ax1", "𝐴𝑥1"),
        (sty("p"), "Ax1", "Ax1"),
        (sty("b"), "Ax1", "𝐀𝐱𝟏"),
        (sty("bi"), "Ax1", "𝑨𝒙𝟏"),
        (scr("roman"), "Ax1", "𝐴𝑥1"),
        (scr("double-struck"), "Rb1", "ℝ𝕓𝟙"),
        (scr("double-struck") + &sty("p"), "Rb1", "ℝ𝕓𝟙"),
        (scr("script"), "LA", "ℒ𝒜"),
        (scr("script") + &sty("b"), "LA", "𝓛𝓐"),
        (scr("fraktur"), "gA", "𝔤𝔄"),
        (scr("sans-serif"), "Ax1", "𝘈𝘹𝟣"),
        (scr("sans-serif") + &sty("p"), "Ax1", "𝖠𝗑𝟣"),
        (scr("sans-serif") + &sty("b"), "Ax1", "𝗔𝘅𝟭"),
        (scr("monospace"), "Ax1", "𝙰𝚡𝟷"),
        // Greek capitals and ∇ lean as well, unlike in Typst.
        (String::new(), "αΓΩ∂∇ϑϕ", "𝛼𝛤𝛺𝜕𝛻𝜗𝜙"),
        (sty("p"), "αΓΩ∂∇ϑϕ", "αΓΩ∂∇ϑϕ"),
        (sty("b"), "αΓΩ∂∇ϑϕ", "𝛂𝚪𝛀𝛛𝛁𝛝𝛟"),
        (sty("bi"), "αΓΩ∂∇ϑϕ", "𝜶𝜞𝜴𝝏𝜵𝝑𝝓"),
        // The name of a function is like any other letters.
        (String::new(), "sin", "𝑠𝑖𝑛"),
        (sty("p"), "sin", "sin"),
        (sty("p"), "argmax", "argmax"),
        // Signs stay as they are, and nothing of a run is lost between its letters.
        (sty("b"), "a+b=c,(d)", "𝐚+𝐛=𝐜,(𝐝)"),
        (sty("p"), "2x3α4y", "2x3α4y"),
        (sty("p"), "αβxy", "αβxy"),
    ] {
        let omml: String = styled_run(&properties, text);
        let typst: String = omml_to_typst(&omml);
        assert_eq!(styled_characters(&omml), expected, "{properties} {typst}");
        // A letter before the run does not join the name of a Typst function.
        let after_letter: String = run("z") + &omml;
        let expected: String = format!("𝑧{expected}");
        assert_eq!(styled_characters(&after_letter), expected, "{properties}");
    }
}

/// `m:nor`: the characters as typed, with the spaces between and around them.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn ordinary_text_in_an_equation_is_set_as_typed() {
    for text in ["if", "a", "if x-1, y; \"2\" + 3", r"\alpha #x $y$ // _^"] {
        let omml: String = styled_run("<m:nor/>", text);
        assert_eq!(
            styled_characters(&omml).replace(' ', ""),
            text.replace(' ', ""),
            "{}",
            omml_to_typst(&omml)
        );
    }
    // The space on both sides of the text is that of the characters typed.
    let gap = |typed: &str| {
        let omml: String =
            run("x") + &styled_run("<m:nor/>", &format!("{typed}or{typed}")) + &run("y");
        place_of(&omml, "𝑦").0 - place_of(&omml, "𝑥").0
    };
    let (none, one, two) = (gap(""), gap(" "), gap("  "));
    assert!(one > none + 4.0, "{none} {one}");
    assert!(
        (two - one - (one - none)).abs() < 0.01,
        "{none} {one} {two}"
    );

    // `w:b` and `w:i` are for ordinary text only.
    let word = r#"<w:rPr xmlns:w="w"><w:b/><w:i/></w:rPr>"#;
    let with_word =
        |properties: &str| format!("<m:r><m:rPr>{properties}</m:rPr>{word}<m:t>Ax</m:t></m:r>");
    assert_eq!(styled_characters(&with_word("<m:nor/>")), "𝑨𝒙");
    assert_eq!(styled_characters(&with_word("")), "𝐴𝑥");
    assert_eq!(styled_characters(&with_word(r#"<m:nor m:val="0"/>"#)), "𝐴𝑥");
}

/// Word leaves 0.167em after the name of a function, whatever the name, and none
/// before a bracket.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_name_of_a_function_stands_apart_from_its_argument() {
    let function = |name: &str| {
        format!(
            "<m:func><m:fName>{name}</m:fName><m:e>{}</m:e></m:func>",
            run("x")
        )
    };
    let upright = |name: &str| styled_run(r#"<m:sty m:val="p"/>"#, name);
    for name in ["sin", "argmax"] {
        let apart: f64 = place_of(&function(&upright(name)), "𝑥").0;
        let joined: f64 = place_of(&(upright(name) + &run("x")), "𝑥").0;
        assert!(
            (apart - joined - 11.0 / 6.0).abs() < 0.01,
            "{name}: {apart} {joined}"
        );
    }
}

/// All its letters but those of `sin` and `max` used to be plain math italics.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_document_keeps_the_styles_of_its_letters() {
    let text: String = converted_text(include_bytes!(
        "../../../../tests/fixtures/docx/issue-2879-letter-styles.docx"
    ))
    .replace(['\u{FE00}', '\u{FE01}'], "");
    for part in [
        "𝑥∈ℝ,𝑛∈ℕℤℚ",
        "ℒℱℋ",
        "𝔤𝔄𝔅",
        "𝐀𝐯=𝝀𝒗",
        "d𝑥=sin2x",
        "𝑠𝑖𝑛𝑥+𝑚𝑎𝑥𝑦",
        "𝑥=1ifyisodd",
        "𝘈𝘉𝘹+𝙰𝙱𝚡",
    ] {
        assert!(text.contains(part), "no {part} in {text}");
    }
}
