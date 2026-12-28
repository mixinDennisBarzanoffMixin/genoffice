use super::*;

#[test]
fn a_wrong_array_takes_what_reads_its_spill_and_nothing_else() {
    let mut model = Model::new_empty("book", "en", "UTC", "en").unwrap();
    let cells = [
        (1, 1, "1"),
        (2, 1, "2"),
        (3, 1, "3"),
        (1, 4, "=UNIQUE(A1:A3)"),
        (1, 5, "=COUNTIF(A1:A3,D1#)"),
        (2, 6, "=E2*2"),
        (3, 6, "=SUM(E2:E3)"),
        (4, 1, "=COUNT(INDEX(SORT(A1:A3),0,1))"),
        (8, 2, "=A1*2"),
    ];
    for (row, column, input) in cells {
        model.set_user_input(0, row, column, input.into()).unwrap();
    }
    model.evaluate();
    let wrong = find(&model);
    let held = |row, column| wrong.contains(&(0, row, column));
    assert!(held(1, 5) && held(2, 6) && held(3, 6) && held(4, 1));
    assert!(!held(1, 4) && !held(8, 2));
}
