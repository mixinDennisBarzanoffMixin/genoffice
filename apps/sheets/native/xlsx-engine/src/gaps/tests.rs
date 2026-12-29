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

#[test]
fn refuses_array_returns_scalar_ranges_lookup_keys_and_zero_index_cells() {
    let mut model = Model::new_empty("book", "en", "UTC", "en").unwrap();
    let cells = [
        (1, 1, "1"),
        (2, 1, "2"),
        (3, 1, "3"),
        (1, 2, "2"),
        (2, 2, "0"),
        (1, 3, "10"),
        (2, 3, "20"),
        (3, 3, "30"),
        (1, 4, "100"),
        (2, 4, "200"),
        (3, 4, "300"),
        // refused: silent wrong numbers in IronCalc
        (1, 6, "=COUNT(TRANSPOSE(A1:A3))"),
        (2, 6, "=SUMPRODUCT(--ISNUMBER(A1:A3))"),
        (3, 6, "=COUNT(MATCH(C1:C3,C1:C3,0))"),
        (4, 6, "=COUNT(LOOKUP(C1:C3,C1:C3,D1:D3))"),
        (5, 6, "=COUNT(INDEX(C1:D3,A1:A3,2))"),
        (6, 6, "=COUNT(INDEX(C1:D3,B2,2)*1)"),
        // kept: ordinary formulas the engine answers rightly
        (7, 6, "=SUM(TRANSPOSE(A1:A3))"),
        (8, 6, "=COUNT(INDEX(C1:D3,B1,2)*1)"),
        (9, 6, "=SUM(INDEX(C1:D3,B2,2))"),
        (10, 6, "=SUMPRODUCT(--(A1:A3>0))"),
        // wrong-arity fixed-signature call must not panic static analysis
        (11, 6, "=LARGE(A1:A3,1,2)"),
    ];
    for (row, column, input) in cells {
        model.set_user_input(0, row, column, input.into()).unwrap();
    }
    model.evaluate();
    let wrong = find(&model);
    let held = |row| wrong.contains(&(0, row, 6));
    assert!((1..=6).all(held));
    assert!((7..=11).all(|row| !held(row)));
}

#[test]
fn keeps_scalar_cell_implicit_intersection_and_refuses_array_context_intersection() {
    let mut model = Model::new_empty("book", "en", "UTC", "en").unwrap();
    let cells = [
        (1, 1, "-1"),
        (2, 1, "-2.345"),
        (3, 1, "-3"),
        (1, 3, "10"),
        (2, 3, "20"),
        (3, 3, "30"),
        (1, 4, "-1"),
        (2, 4, "-2.345"),
        (3, 4, "-3"),
        (1, 5, "100"),
        (2, 5, "200"),
        (3, 5, "300"),
        // kept: plain scalar cell implicit intersection (@)
        (2, 7, "=ABS(@A:A)"),
        (2, 8, "=@A1:A10*2"),
        (2, 9, "=IF(ISNUMBER(@A:A),1,0)"),
        (2, 10, "=ROUND(@A:A,2)"),
        (2, 11, "=VLOOKUP(@A:A,D:E,2,FALSE)"),
        (2, 12, "=INDEX(E:E,MATCH(@A:A,D:D,0))"),
        // refused: importer's @ inside an array-taking argument
        (2, 13, "=SUMPRODUCT(--ISNUMBER(@A1:A3))"),
        (2, 14, "=COUNT(INDEX(C1:D3,@A1:A3,2))"),
    ];
    for (row, column, input) in cells {
        model.set_user_input(0, row, column, input.into()).unwrap();
    }
    model.evaluate();
    let wrong = find(&model);
    let held = |col| wrong.contains(&(0, 2, col));
    assert!((7..=12).all(|col| !held(col)));
    assert!(held(13) && held(14));
}
