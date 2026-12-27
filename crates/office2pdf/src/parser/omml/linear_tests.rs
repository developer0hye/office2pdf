use super::*;

fn run(text: &str) -> String {
    format!("<m:r><w:rPr><w:rFonts w:ascii=\"Cambria Math\"/></w:rPr><m:t>{text}</m:t></m:r>")
}

/// An operand of a structure.
fn part(name: &str, content: &str) -> String {
    format!("<m:{name}>{content}</m:{name}>")
}

#[test]
fn a_line_of_runs_is_its_text() {
    let xml: String = run("E=m") + &run(" &lt; ") + &run("c&#x3B1;");
    assert_eq!(omml_to_text(&xml), "E=m < c\u{3B1}");
    assert_eq!(omml_to_text(""), "");
    assert_eq!(omml_to_text("<m:r><m:t> </m:t></m:r>"), "");
}

#[test]
fn structures_are_written_in_one_line() {
    let e = |text: &str| part("e", &run(text));
    let cases: [(String, &str); 24] = [
        (
            part(
                "f",
                &(part("num", &run("a+b")) + &part("den", &run("2"))),
            ),
            "(a+b)/2",
        ),
        (
            part(
                "f",
                &("<m:fPr><m:type m:val=\"noBar\"/></m:fPr>".to_string()
                    + &part("num", &run("n"))
                    + &part("den", &run("k"))),
            ),
            "n\u{A6}k",
        ),
        (
            part(
                "rad",
                &("<m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/>".to_string() + &e("x+1")),
            ),
            "\u{221A}(x+1)",
        ),
        (
            part("rad", &(part("deg", &run("3")) + &e("x"))),
            "\u{221B}x",
        ),
        (
            part("rad", &(part("deg", &run("n")) + &e("x"))),
            "\u{221A}(n&x)",
        ),
        (
            part("sSup", &(e("x") + &part("sup", &run("2")))),
            "x^2",
        ),
        (
            part("sSub", &(e("x") + &part("sub", &run("i+1")))),
            "x_(i+1)",
        ),
        (
            part(
                "sSubSup",
                &(e("x") + &part("sub", &run("i")) + &part("sup", &run("2"))),
            ),
            "x_i^2",
        ),
        (
            part(
                "sPre",
                &(part("sub", &run("6")) + &part("sup", &run("14")) + &e("C")),
            ),
            "(_6^14)C",
        ),
        (
            part(
                "nary",
                &("<m:naryPr><m:chr m:val=\"\u{2211}\"/></m:naryPr>".to_string()
                    + &part("sub", &run("i=1"))
                    + &part("sup", &run("n"))
                    + &e("i")),
            ),
            "\u{2211}_(i=1)^n i",
        ),
        (
            part("nary", &("<m:sub/><m:sup/>".to_string() + &e("x dx"))),
            "\u{222B} x dx",
        ),
        (
            run("a") + &part("func", &(part("fName", &run("sin")) + &e("x"))),
            "a sin x",
        ),
        (
            part(
                "func",
                &(part(
                    "fName",
                    &part("limLow", &(e("lim") + &part("lim", &run("n\u{2192}\u{221E}")))),
                ) + &e("x")),
            ),
            "lim_(n\u{2192}\u{221E}) x",
        ),
        (
            part("limUpp", &(e("x") + &part("lim", &run("def")))),
            "x^def",
        ),
        (part("acc", &e("x")), "x\u{302}"),
        (
            part(
                "acc",
                &("<m:accPr><m:chr m:val=\"\u{20D7}\"/></m:accPr>".to_string() + &e("v")),
            ),
            "v\u{20D7}",
        ),
        (
            part(
                "bar",
                &("<m:barPr><m:pos m:val=\"top\"/></m:barPr>".to_string() + &e("x")),
            ),
            "\u{AF}x",
        ),
        (
            part("groupChr", &e("a+b")),
            "\u{23DF}(a+b)",
        ),
        (part("d", &(e("a") + &e("b"))), "(a|b)"),
        (
            part(
                "d",
                &("<m:dPr><m:begChr m:val=\"[\"/><m:sepChr m:val=\";\"/><m:endChr m:val=\"\"/></m:dPr>"
                    .to_string()
                    + &e("a")
                    + &e("b")),
            ),
            "[a;b",
        ),
        (
            part(
                "d",
                &part(
                    "e",
                    &part(
                        "m",
                        &(part("mr", &(e("a") + &e("b"))) + &part("mr", &(e("c") + "<m:e/>"))),
                    ),
                ),
            ),
            "(a, b; c,)",
        ),
        (
            part("eqArr", &(e("x&amp;=1") + &e("y&amp;=2"))),
            "x=1; y=2",
        ),
        (
            part("borderBox", &e("x")) + &part("box", &e("+")),
            "x+",
        ),
        (
            run("a")
                + &part(
                    "phant",
                    &("<m:phantPr><m:show m:val=\"0\"/></m:phantPr>".to_string() + &e("hidden")),
                )
                + &run("b"),
            "ab",
        ),
    ];
    for (xml, text) in cases {
        assert_eq!(omml_to_text(&xml), text, "{xml}");
    }
}

#[test]
fn an_operand_is_grouped_once() {
    let grouped_sum: String = part("e", &part("d", &part("e", &run("a+b"))));
    let xml: String = part("sSup", &(grouped_sum + &part("sup", &run("2"))));
    assert_eq!(omml_to_text(&xml), "(a+b)^2");
    // The parentheses of a product belong to its factors.
    let factors: String = part(
        "e",
        &(part("d", &part("e", &run("a"))) + &part("d", &part("e", &run("b")))),
    );
    let xml: String = part("sSup", &(factors + &part("sup", &run("2"))));
    assert_eq!(omml_to_text(&xml), "((a)(b))^2");
}

#[test]
fn deleted_text_is_not_read_and_inserted_text_is() {
    let xml: String = format!(
        "<w:del>{}</w:del><w:ins>{}</w:ins><w:moveFrom>{}</w:moveFrom>",
        run("a"),
        run("b"),
        run("c")
    );
    assert_eq!(omml_to_text(&xml), "b");
}
