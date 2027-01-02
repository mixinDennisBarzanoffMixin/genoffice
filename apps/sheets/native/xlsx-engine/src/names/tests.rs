use ironcalc::base::types::DefinedName;
use ironcalc::base::Model;
use ironcalc::export::save_to_xlsx;

use crate::recalc::{recalc_cells, RecalcCache, RecalcEdit, RecalcRead, RecalcValue};
use crate::CellRange;

/// What a file with 1, 2 and 3 in A1:A3 gives for these formulas in B1 and down, once A1 is 100.
/// Nothing for a formula whose value in the file stays.
fn after_an_edit(names: &[(&str, &str)], formulas: &[&str]) -> Vec<Option<f64>> {
    let mut model = Model::new_empty("names", "en", "UTC", "en").unwrap();
    for row in 1..=3 {
        model.set_user_input(0, row, 1, row.to_string()).unwrap();
    }
    for (name, formula) in names {
        // `new_defined_name` refuses the ones this is about.
        model.workbook.defined_names.push(DefinedName {
            name: (*name).into(),
            formula: (*formula).into(),
            sheet_id: None,
        });
    }
    for (row, formula) in (1..).zip(formulas) {
        model
            .set_user_input(0, row, 2, (*formula).to_string())
            .unwrap();
    }
    model.evaluate();
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("names.xlsx");
    save_to_xlsx(&model, path.to_str().unwrap()).unwrap();
    let edit = RecalcEdit {
        sheet: "Sheet1".into(),
        row: 0,
        column: 0,
        input: "100".into(),
    };
    let read = RecalcRead {
        sheet: "Sheet1".into(),
        range: CellRange {
            start_row: 0,
            end_row: formulas.len() - 1,
            start_column: 1,
            end_column: 1,
        },
    };
    recalc_cells(&mut RecalcCache::new(), &path, &[edit], &[read])
        .unwrap()
        .cells
        .into_iter()
        .map(|cell| match cell.value {
            Some(RecalcValue::Number(value)) => Some(value),
            _ => None,
        })
        .collect()
}

#[test]
fn a_name_that_is_a_formula_has_its_new_value() {
    let names = [
        ("Total", "Sheet1!$A$1+Sheet1!$A$2"),
        ("Twice", "Total*2"),
        ("Costs", "Sheet1!$A$1:$A$3"),
        ("Summed", "SUM(Costs)"),
        ("Rate", "0.2"),
    ];
    let formulas = [
        "=2*Total",
        "=-Total-Total",
        "=Twice",
        "=Summed",
        "=SUM(Costs)*Rate",
        "=SUM(Total,Twice)",
        "=IF(Total>50,Rate,0)",
    ];
    assert_eq!(
        after_an_edit(&names, &formulas),
        [204.0, -204.0, 204.0, 105.0, 21.0, 306.0, 0.2].map(Some)
    );
}

#[test]
fn a_name_in_terms_of_itself_is_left_alone() {
    let names = [("Left", "Right+1"), ("Right", "Left+1")];
    assert_eq!(
        after_an_edit(&names, &["=Left", "=A1*2"]),
        [None, Some(200.0)]
    );
}

#[test]
fn a_name_that_grows_without_end_is_left_alone() {
    let names: Vec<(String, String)> = (0..40)
        .map(|at| match at {
            0 => ("Step0".into(), "Sheet1!$A$1+1".into()),
            _ => (format!("Step{at}"), format!("Step{0}+Step{0}", at - 1)),
        })
        .collect();
    let names: Vec<(&str, &str)> = names
        .iter()
        .map(|(name, formula)| (name.as_str(), formula.as_str()))
        .collect();
    assert_eq!(
        after_an_edit(&names, &["=Step39", "=Step1", "=A1*2"])[2],
        Some(200.0)
    );
}

#[test]
fn a_name_that_is_an_array_or_binds_its_own_names() {
    let names = [
        ("Doubles", "Sheet1!$A$1:$A$3*2"),
        ("Bound", "LET(x,Sheet1!$A$1,x+1)"),
    ];
    let found = after_an_edit(&names, &["=SUM(Doubles)", "=Bound", "=Doubles+1"]);
    assert_eq!(found, [Some(210.0), None, None]);
}

#[test]
fn a_formula_that_spills_by_a_name() {
    let names = [("Total", "Sheet1!$A$1+Sheet1!$A$2")];
    let formulas = [
        "=FILTER(A1:A3,A1:A3<Total)",
        "",
        "",
        "=SUM(B1:B3)",
        "=Total",
    ];
    let found = after_an_edit(&names, &formulas);
    assert_eq!(found[3..], [Some(105.0), Some(102.0)]);
}
