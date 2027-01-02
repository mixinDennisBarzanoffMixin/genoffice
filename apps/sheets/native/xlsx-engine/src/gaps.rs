//! Formulas over arrays that IronCalc answers with a wrong number: `COUNT(SORT(A1:A3))`
//! and `SUM(IF(A1:A3>1,A1:A3))` both give 0. A recalculation reports such a cell, and
//! whatever reads it, as unsupported, so the value the file has stays.

use std::collections::{BTreeMap, BTreeSet, HashSet};

use ironcalc::base::Model;
use ironcalc::base::expressions::parser::Node;
use ironcalc::base::types::Cell;

use walk::{Kind, Shape, Walk};

mod walk;

/// Sheet, row and column as the engine counts them.
pub(crate) type Key = (u32, i32, i32);

struct Formula {
    key: Key,
    shape: Shape,
    spills: bool,
}

/// The cells whose values cannot be used, indexed by what a read asks.
#[derive(Default)]
struct Wrong {
    cells: BTreeMap<(u32, i32), BTreeSet<i32>>,
    /// Where a wrong spill starts: it may reach anything below and right.
    corners: Vec<Key>,
    found: HashSet<Key>,
}

impl Wrong {
    fn add(&mut self, formula: &Formula) {
        let (sheet, row, column) = formula.key;
        self.found.insert(formula.key);
        self.cells.entry((sheet, column)).or_default().insert(row);
        let covered = self
            .corners
            .iter()
            .any(|&(on, r, c)| on == sheet && r <= row && c <= column);
        if formula.spills && !covered {
            self.corners.push(formula.key);
        }
    }

    fn reaches(&self, shape: &Shape) -> bool {
        if shape.anywhere {
            return !self.found.is_empty();
        }
        shape.reads.iter().any(|area| {
            let spilled = self.corners.iter().any(|&(sheet, row, column)| {
                sheet == area.sheet && area.bottom >= row && area.right >= column
            });
            spilled
                || self
                    .cells
                    .range((area.sheet, area.left)..=(area.sheet, area.right))
                    .any(|(_, rows)| rows.range(area.top..=area.bottom).next().is_some())
        })
    }
}

fn read(model: &Model, at: (i32, i32), node: &Node) -> (Shape, Kind) {
    let mut walk = Walk {
        model,
        at,
        array: false,
        shape: Shape::default(),
    };
    let mut kind = walk.node(node);
    // a name may be used before the walk learns that it holds several values
    if walk.shape.bound {
        walk.shape.reads.clear();
        kind = walk.node(node);
    }
    (walk.shape, kind)
}

/// Whether the formula comes to one value.
pub(crate) fn single(model: &Model, node: &Node) -> bool {
    read(model, (1, 1), node).1 == Kind::One
}

fn formulas(model: &Model) -> Vec<Formula> {
    let mut formulas = Vec::new();
    for (sheet, worksheet) in model.workbook.worksheets.iter().enumerate() {
        let Some(parsed) = model.parsed_formulas.get(sheet) else {
            continue;
        };
        for (row, column, cell) in worksheet.sheet_data.cells() {
            let Some((node, _)) = cell.get_formula().and_then(|at| parsed.get(at as usize)) else {
                continue;
            };
            let (shape, kind) = read(model, (row, column), node);
            let filled = matches!(*cell, Cell::ArrayFormula { r, .. } if r != (1, 1));
            formulas.push(Formula {
                key: (sheet as u32, row, column),
                shape,
                spills: filled || kind != Kind::One,
            });
        }
    }
    formulas
}

/// The formula cells whose computed value must not be used.
pub(crate) fn find(model: &Model) -> HashSet<Key> {
    let formulas = formulas(model);
    let mut wrong = Wrong::default();
    let mut rest = Vec::new();
    for formula in &formulas {
        if formula.shape.refused {
            wrong.add(formula);
        } else {
            rest.push(formula);
        }
    }
    let mut before = 0;
    while wrong.found.len() > before {
        before = wrong.found.len();
        rest.retain(|formula| {
            let reached = wrong.reaches(&formula.shape);
            if reached {
                wrong.add(formula);
            }
            !reached
        });
        // chains run up as often as down, so read the next pass the other way
        rest.reverse();
    }
    wrong.found
}

#[cfg(test)]
mod tests;
