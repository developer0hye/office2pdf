use super::*;

/// A closure over `(column, row)` is a workbook whose sheets are all alike,
/// but for the one called `Missing`.
impl<F: Fn(u32, u32) -> Value> CellSource for F {
    fn value(&self, sheet: Option<&str>, column: u32, row: u32) -> Option<Value> {
        (sheet != Some("Missing")).then(|| self(column, row))
    }

    fn area(&self, area: &Area, _is_fixed: bool) -> Option<Rc<AreaValues>> {
        let cells: Vec<Value> = (area.start.1..=area.end.1)
            .flat_map(|row| (area.start.0..=area.end.0).map(move |column| self(column, row)))
            .collect();
        let count: usize = cells.len();
        let values: Vec<Value> = cells
            .into_iter()
            .filter(|value| *value != Value::Blank)
            .collect();
        let blanks: u64 = (count - values.len()) as u64;
        Some(Rc::new(AreaValues::new(values, blanks)))
    }

    /// One table, whose column `Net amount` fills `B2:B4`.
    fn table_column(&self, table: &str, column: &str) -> Option<Area> {
        ((table, column) == ("Sales", "Net amount")).then_some(Area {
            sheet: None,
            start: (2, 2),
            end: (2, 4),
        })
    }
}

fn context<'a>(
    cell: (u32, u32),
    names: &'a HashMap<String, String>,
    cells: &'a dyn CellSource,
) -> EvalContext<'a> {
    EvalContext {
        cell,
        base: (1, 1),
        names,
        cells,
    }
}

fn empty_names() -> HashMap<String, String> {
    HashMap::new()
}

fn blank(_column: u32, _row: u32) -> Value {
    Value::Blank
}

#[test]
fn arithmetic_and_precedence() {
    let names = empty_names();
    let ctx = context((1, 1), &names, &blank);
    assert_eq!(evaluate("1+2*3", &ctx), Some(Value::Number(7.0)));
    assert_eq!(evaluate("(1+2)*3", &ctx), Some(Value::Number(9.0)));
    assert_eq!(evaluate("-2+5", &ctx), Some(Value::Number(3.0)));
    assert_eq!(evaluate("10/4", &ctx), Some(Value::Number(2.5)));
    assert_eq!(evaluate("50%*2", &ctx), Some(Value::Number(1.0)));
    assert_eq!(evaluate("1.5E+2", &ctx), Some(Value::Number(150.0)));
    // An error is an answer, but not one that paints a cell.
    assert_eq!(evaluate("1/0", &ctx), Some(Value::error("#DIV/0!")));
    assert!(!evaluate("1/0", &ctx).is_some_and(|value| value.is_truthy()));
}

/// Excel scores a comparison as TRUE/FALSE and multiplies it as 1/0, which is
/// how every one of the Gantt template's bar rules is written (issue #852).
#[test]
fn comparisons_coerce_to_one_and_zero() {
    let names = empty_names();
    let ctx = context((1, 1), &names, &blank);
    assert_eq!(evaluate("3>2", &ctx), Some(Value::Bool(true)));
    assert_eq!(evaluate("(3>2)*(1>2)", &ctx), Some(Value::Number(0.0)));
    assert_eq!(evaluate("(3>2)*(2>1)", &ctx), Some(Value::Number(1.0)));
    assert_eq!(evaluate("2<>2", &ctx), Some(Value::Bool(false)));
    assert!(evaluate("TRUE", &ctx).is_some_and(|value| value.is_truthy()));
}

/// `MOD(COLUMN(),2)` is the zebra banding of the sheet's period columns —
/// tier one of issue #852, with no cell references at all.
#[test]
fn column_parity_alternates_across_columns() {
    let names = empty_names();
    for (column, expected) in [(8_u32, true), (9, false), (10, true)] {
        let ctx = context((column, 5), &names, &blank);
        assert_eq!(
            evaluate("MOD(COLUMN(),2)=0", &ctx)
                .expect("the parity rule evaluates")
                .is_truthy(),
            expected,
            "column {column}"
        );
    }
}

#[test]
fn functions_cover_what_the_rules_use() {
    let names = empty_names();
    let ctx = context((3, 7), &names, &blank);
    assert_eq!(evaluate("COLUMN()", &ctx), Some(Value::Number(3.0)));
    assert_eq!(evaluate("ROW()", &ctx), Some(Value::Number(7.0)));
    assert_eq!(evaluate("INT(3.9)", &ctx), Some(Value::Number(3.0)));
    assert_eq!(evaluate("INT(-3.1)", &ctx), Some(Value::Number(-4.0)));
    assert_eq!(evaluate("MOD(7,3)", &ctx), Some(Value::Number(1.0)));
    assert_eq!(evaluate("MEDIAN(5,1,9)", &ctx), Some(Value::Number(5.0)));
    assert_eq!(evaluate("MEDIAN(1,2,3,4)", &ctx), Some(Value::Number(2.5)));
    assert_eq!(evaluate("ABS(0-4)", &ctx), Some(Value::Number(4.0)));
}

/// A relative reference is rebased onto the evaluated cell: `A$4` means "my
/// own column, row 4" and `$C1` means "column C, my own row".
#[test]
fn relative_references_rebase_onto_the_cell() {
    let names = empty_names();
    let sheet = |column: u32, row: u32| Value::Number(f64::from(column * 100 + row));
    let ctx = context((11, 9), &names, &sheet);
    assert_eq!(evaluate("A$4", &ctx), Some(Value::Number(1104.0)));
    assert_eq!(evaluate("$C1", &ctx), Some(Value::Number(309.0)));
    assert_eq!(evaluate("$H$2", &ctx), Some(Value::Number(802.0)));
}

/// A defined name expands to its own formula, and its relative references are
/// written against A1 whatever base the using formula has (issue #852).
#[test]
fn a_defined_name_expands_and_rebases_against_a1() {
    let mut names = empty_names();
    names.insert(
        "PERIODINPLAN".to_string(),
        "Sheet!A$4=MEDIAN(Sheet!A$4,Sheet!$C1,Sheet!$C1+Sheet!$D1-1)".to_string(),
    );
    // Row 5 is a task starting at period 2 for 4 periods, so periods 2..5 are
    // in plan. Column H is period 1, I is 2, and so on.
    let sheet = |column: u32, row: u32| -> Value {
        match (column, row) {
            (3, 5) => Value::Number(2.0),                     // $C5 start
            (4, 5) => Value::Number(4.0),                     // $D5 duration
            (_, 4) => Value::Number(f64::from(column) - 7.0), // row 4 period numbers
            _ => Value::Blank,
        }
    };
    let in_plan = |column: u32| -> bool {
        let ctx = context((column, 5), &names, &sheet);
        evaluate("PeriodInPlan", &ctx)
            .expect("the name resolves")
            .is_truthy()
    };
    assert!(!in_plan(8), "period 1 is before the start");
    for column in 9..=12 {
        assert!(in_plan(column), "period {} is in plan", column - 7);
    }
    assert!(!in_plan(13), "period 6 is past the end");
}

/// A name that references itself stops rather than looping.
#[test]
fn a_self_referential_name_terminates() {
    let mut names = empty_names();
    names.insert("LOOP".to_string(), "Loop".to_string());
    let ctx = context((1, 1), &names, &blank);
    assert_eq!(evaluate("Loop", &ctx), None);
}

/// Anything the evaluator does not model answers `None`, so the caller leaves
/// the cell alone instead of painting it on a guess.
#[test]
fn an_unmodelled_formula_answers_none() {
    let names = empty_names();
    let ctx = context((1, 1), &names, &blank);
    assert_eq!(evaluate("VLOOKUP(A1,B:C,2,FALSE)", &ctx), None);
    assert_eq!(evaluate("1+", &ctx), None);
    assert_eq!(evaluate("Missing!A1=0", &ctx), None);
    assert_eq!(
        evaluate("A1:A9=1", &ctx),
        None,
        "an area is no single value"
    );
}

/// A blank cell is zero in arithmetic, which is what makes a task row with no
/// start date score as "not in plan" rather than as an error.
#[test]
fn a_blank_cell_reads_as_zero() {
    let names = empty_names();
    let ctx = context((8, 5), &names, &blank);
    assert_eq!(evaluate("$C1+0", &ctx), Some(Value::Number(0.0)));
    assert_eq!(evaluate("$C1>0", &ctx), Some(Value::Bool(false)));
}

/// The Gantt template's own names and sheet, verbatim from
/// `004_Gantt-prosjektplanlegger1.xlsx` (issue #852). Row 5 is `Aktivitet 01`:
/// planned start 1 for 5 periods, actual start 1 for 4, 25% complete.
fn gantt_names() -> HashMap<String, String> {
    [
        ("PERIODINPLAN", "Prosjektplanlegging!A$4=MEDIAN(Prosjektplanlegging!A$4,Prosjektplanlegging!$C1,Prosjektplanlegging!$C1+Prosjektplanlegging!$D1-1)"),
        ("PERIODINACTUAL", "Prosjektplanlegging!A$4=MEDIAN(Prosjektplanlegging!A$4,Prosjektplanlegging!$E1,Prosjektplanlegging!$E1+Prosjektplanlegging!$F1-1)"),
        ("PLAN", "PeriodInPlan*(Prosjektplanlegging!$C1>0)"),
        ("FAKTISK", "(PeriodInActual*(Prosjektplanlegging!$E1>0))*PeriodInPlan"),
        ("ACTUALBEYOND", "PeriodInActual*(Prosjektplanlegging!$E1>0)"),
        ("PERCENTCOMPLETEBEYOND", "(Prosjektplanlegging!A$4=MEDIAN(Prosjektplanlegging!A$4,Prosjektplanlegging!$E1,Prosjektplanlegging!$E1+Prosjektplanlegging!$F1)*(Prosjektplanlegging!$E1>0))*((Prosjektplanlegging!A$4<(INT(Prosjektplanlegging!$E1+Prosjektplanlegging!$F1*Prosjektplanlegging!$G1)))+(Prosjektplanlegging!A$4=Prosjektplanlegging!$E1))*(Prosjektplanlegging!$G1>0)"),
        ("PERCENTCOMPLETE", "PercentCompleteBeyond*PeriodInPlan"),
        ("PERIOD_SELECTED", "Prosjektplanlegging!$H$2"),
    ]
    .into_iter()
    .map(|(name, formula)| (name.to_string(), formula.to_string()))
    .collect()
}

/// `Aktivitet 01`: C5=1 D5=5 E5=1 F5=4 G5=0.25, period numbers on row 4 from
/// column H (period 1) rightwards, and H2 the selected period.
fn gantt_sheet(column: u32, row: u32) -> Value {
    match (column, row) {
        (8, 2) => Value::Number(1.0),  // H2, period_selected
        (3, 5) => Value::Number(1.0),  // C5 planned start
        (4, 5) => Value::Number(5.0),  // D5 planned duration
        (5, 5) => Value::Number(1.0),  // E5 actual start
        (6, 5) => Value::Number(4.0),  // F5 actual duration
        (7, 5) => Value::Number(0.25), // G5 percent complete
        (_, 4) => Value::Number(f64::from(column) - 7.0),
        _ => Value::Blank,
    }
}

/// The bar rules paint the periods each task actually spans — the whole chart
/// of the Gantt template, which ships no chart part at all (issue #852).
#[test]
fn the_gantt_bar_rules_paint_the_task_span() {
    let names = gantt_names();
    let truth = |formula: &str, column: u32| -> bool {
        let ctx = EvalContext {
            cell: (column, 5),
            base: (8, 5), // the sqref H5:BO30
            names: &names,
            cells: &gantt_sheet,
        };
        evaluate(formula, &ctx)
            .unwrap_or_else(|| panic!("{formula} evaluates at column {column}"))
            .is_truthy()
    };

    // Planned: periods 1..5, i.e. columns H..L (8..12).
    for column in 8..=12 {
        assert!(truth("Plan", column), "planned period {}", column - 7);
    }
    assert!(!truth("Plan", 13), "period 6 is past the plan");

    // Actual: periods 1..4, and inside the plan, so `Faktisk` covers H..K.
    for column in 8..=11 {
        assert!(truth("Faktisk", column), "actual period {}", column - 7);
    }
    assert!(!truth("Faktisk", 12), "period 5 is past the actual");

    // 25% of a 4-period actual is one period, so only period 1 is complete.
    assert!(truth("PercentComplete", 8), "period 1 is complete");
    assert!(!truth("PercentComplete", 10), "period 3 is not");

    // The selected period highlight, written directly on the rule rather than
    // as a name, so its relative `H` rebases from the sqref's own corner.
    assert!(truth("H$4=period_selected", 8), "column H is period 1");
    assert!(!truth("H$4=period_selected", 9), "column I is period 2");
}

/// A column of values for the rules that read other cells: numbers, a text, a
/// text that spells a number, a boolean, an error and an empty text.
fn column_of_values(column: u32, row: u32) -> Value {
    match (column, row) {
        (1, 1) => Value::Number(4.0),
        (1, 2) => Value::Number(-2.0),
        (1, 3) => Value::Text("Apple pie".to_string()),
        (1, 4) => Value::Text("4".to_string()),
        (1, 5) => Value::Bool(true),
        (1, 6) => Value::error("#N/A"),
        (1, 7) => Value::Text(String::new()),
        (2, 1..=3) => Value::Number(f64::from(row)),
        _ => Value::Blank,
    }
}

#[test]
fn values_compare_by_kind_before_they_compare_by_size() {
    let names = empty_names();
    let ctx = context((1, 1), &names, &column_of_values);
    for formula in [
        "A3>A1",            // any text is greater than any number
        "A5>A3",            // and any boolean greater than any text
        "A3=\"APPLE PIE\"", // case does not count
        "A8=0",             // a blank cell is 0 beside a number
        "A8=\"\"",          // and empty beside a text
        "A7<>0",            // an empty text is no blank cell
        "0.1+0.2=0.3",      // the last bits of a sum do not count
    ] {
        assert_eq!(
            evaluate(formula, &ctx),
            Some(Value::Bool(true)),
            "{formula}"
        );
    }
    assert_eq!(evaluate("A6=A6", &ctx), Some(Value::error("#N/A")));
}

#[test]
fn a_formula_can_ask_what_a_cell_holds() {
    let names = empty_names();
    let ctx = context((1, 1), &names, &column_of_values);
    for (formula, expected) in [
        ("ISBLANK(A8)", true),
        ("ISBLANK(A7)", false),
        ("ISERROR(A6)", true),
        ("ISERROR(1/0)", true),
        ("ISERROR(A1)", false),
        ("ISNUMBER(A1)", true),
        ("ISNUMBER(A4)", false),
        ("ISTEXT(A4)", true),
        ("ISEVEN(A8)", true),
        ("ISODD(3)", true),
        ("NOT(ISERROR(SEARCH(\"PIE\",A3)))", true),
        ("ISERROR(SEARCH(\"cake\",A3))", true),
        ("ISERROR(FIND(\"PIE\",A3))", true),
        ("SEARCH(\"p?e\",A3)=3", true),
        ("LEFT(A3,3)=\"app\"", true),
        ("RIGHT(A3)=\"e\"", true),
        ("LEN(TRIM(A7))=0", true),
        ("LEN(TRIM(\"  a  b \"))=3", true),
        ("A1&\"x\"=\"4x\"", true),
    ] {
        assert_eq!(
            evaluate(formula, &ctx),
            Some(Value::Bool(expected)),
            "{formula}"
        );
    }
}

#[test]
fn aggregates_read_the_numbers_of_an_area() {
    let names = empty_names();
    let ctx = context((1, 1), &names, &column_of_values);
    for (formula, expected) in [
        ("SUM($B$1:$B$9)", 6.0),
        ("AVERAGE('Other sheet'!B1:B9)", 2.0),
        ("MAX(B:B)", 3.0),
        ("MIN(A1:A5)", -2.0),
        ("COUNT(A1:A9)", 2.0),
        ("COUNTA(A1:A9)", 7.0),
        ("COUNTBLANK(A1:A9)", 3.0),
        ("COUNTIF(A1:A9,4)", 2.0),
        ("COUNTIF(A1:A9,\"<0\")", 1.0),
        ("COUNTIF(A1:A9,\"app*\")", 1.0),
        ("COUNTIF(A1:A9,\"apple pie\")", 1.0),
        ("COUNTIF(B1:B9,\"<>2\")", 8.0),
    ] {
        assert_eq!(
            evaluate(formula, &ctx),
            Some(Value::Number(expected)),
            "{formula}"
        );
    }
    assert_eq!(
        evaluate("SUM(A1:A9)", &ctx),
        Some(Value::error("#N/A")),
        "an error in the area is the answer"
    );
}

/// `$A$1:A3` is a running range: its end moves with the cell.
#[test]
fn each_corner_of_an_area_rebases_on_its_own() {
    let names = empty_names();
    let ctx = context((2, 3), &names, &column_of_values);
    assert_eq!(evaluate("SUM(B$1:A1)", &ctx), Some(Value::Number(6.0)));
}

#[test]
fn a_pattern_with_many_stars_ends() {
    let names = empty_names();
    let ctx = context((1, 1), &names, &blank);
    let formula: String = format!("SEARCH(\"{}b\",\"{}\")", "a*".repeat(40), "a".repeat(400));
    assert_eq!(evaluate(&formula, &ctx), Some(Value::error("#VALUE!")));
}

#[test]
fn a_column_of_a_table_is_an_area() {
    let names: HashMap<String, String> =
        HashMap::from([("TOTAL".to_string(), "SUM(Sales[Net amount])".to_string())]);
    let cells = |_column: u32, row: u32| Value::Number(f64::from(row));
    let ctx = context((1, 1), &names, &cells);
    assert_eq!(evaluate("Total", &ctx), Some(Value::Number(9.0)));
    assert_eq!(
        evaluate("MAX(Sales[Net amount])*2", &ctx),
        Some(Value::Number(8.0))
    );
    for unknown in [
        "SUM(Sales[Gross])",
        "SUM(Sales[Net amount)",
        "SUM(Sales[[#Totals],[Net amount]])",
        "SUM(Sales[@Net])",
        "SUM(Sales[])",
    ] {
        assert_eq!(evaluate(unknown, &ctx), None, "{unknown}");
    }
}
