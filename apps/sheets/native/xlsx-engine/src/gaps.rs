//! Formulas over arrays that IronCalc answers with a wrong number: `COUNT(SORT(A1:A3))`
//! and `SUM(IF(A1:A3>1,A1:A3))` both give 0. A recalculation reports such a cell, and
//! whatever reads it, as unsupported, so the value the file has stays.

use std::collections::{BTreeMap, BTreeSet, HashSet};

use ironcalc::base::Model;
use ironcalc::base::expressions::parser::Node;
use ironcalc::base::types::{Cell, Worksheet};

use crate::refs::parse_range_reference;

/// Sheet, row and column as the engine counts them.
pub(crate) type Key = (u32, i32, i32);

/// The functions checked to give Excel's answer for an array made inside the formula.
/// `MATCH` takes one too, as the list it searches.
const TAKES: [&str; 10] = [
    "SUM",
    "AVERAGE",
    "MAX",
    "MIN",
    "SUMPRODUCT",
    "INDEX",
    "ROWS",
    "COLUMNS",
    "LET",
    "IFERROR",
];

/// The functions that come to one value whatever array they are handed.
const REDUCES: [&str; 12] = [
    "SUM",
    "AVERAGE",
    "MAX",
    "MIN",
    "SUMPRODUCT",
    "ROWS",
    "COLUMNS",
    "COUNT",
    "COUNTA",
    "TEXTJOIN",
    "AND",
    "OR",
];

/// The functions whose result is an array.
const MAKES: [&str; 24] = [
    "BYCOL",
    "BYROW",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "DROP",
    "EXPAND",
    "FILTER",
    "HSTACK",
    "LAMBDA",
    "MAKEARRAY",
    "MAP",
    "RANDARRAY",
    "SCAN",
    "SEQUENCE",
    "SORT",
    "SORTBY",
    "TAKE",
    "TEXTSPLIT",
    "TOCOL",
    "TOROW",
    "UNIQUE",
    "VSTACK",
    "WRAPCOLS",
    "WRAPROWS",
];

/// What a part of a formula comes to.
#[derive(Clone, Copy, Default, PartialEq, Eq, PartialOrd, Ord)]
enum Kind {
    #[default]
    One,
    Range,
    Array,
}

/// Sheet, then the first and last row and column.
#[derive(Clone, Copy)]
struct Area {
    sheet: u32,
    top: i32,
    bottom: i32,
    left: i32,
    right: i32,
}

#[derive(Default)]
struct Shape {
    /// A call is handed an array it is not known to take.
    refused: bool,
    /// What it reads cannot be told from its text.
    anywhere: bool,
    /// A name inside the formula holds several values.
    bound: bool,
    reads: Vec<Area>,
}

struct Walk<'a> {
    sheets: &'a [Worksheet],
    at: (i32, i32),
    shape: Shape,
}

impl Walk<'_> {
    fn read(&mut self, sheet: u32, rows: (i32, i32), columns: (i32, i32)) {
        self.shape.reads.push(Area {
            sheet,
            top: rows.0.min(rows.1),
            bottom: rows.0.max(rows.1),
            left: columns.0.min(columns.1),
            right: columns.0.max(columns.1),
        });
    }

    /// Where a reference points from this cell.
    fn place(&self, row: (bool, i32), column: (bool, i32)) -> (i32, i32) {
        let along =
            |(absolute, value): (bool, i32), own| if absolute { value } else { own + value };
        (along(row, self.at.0), along(column, self.at.1))
    }

    fn node(&mut self, node: &Node) -> Kind {
        match node {
            &Node::ReferenceKind {
                sheet_index,
                absolute_row,
                absolute_column,
                row,
                column,
                ..
            } => {
                let (row, column) = self.place((absolute_row, row), (absolute_column, column));
                self.read(sheet_index, (row, row), (column, column));
                Kind::One
            }
            &Node::RangeKind {
                sheet_index,
                absolute_row1,
                absolute_column1,
                row1,
                column1,
                absolute_row2,
                absolute_column2,
                row2,
                column2,
                ..
            } => {
                let first = self.place((absolute_row1, row1), (absolute_column1, column1));
                let last = self.place((absolute_row2, row2), (absolute_column2, column2));
                self.read(sheet_index, (first.0, last.0), (first.1, last.1));
                Kind::Range
            }
            Node::OpRangeKind { left, right } => {
                self.shape.anywhere = true;
                self.node(left);
                self.node(right);
                Kind::Range
            }
            Node::OpConcatenateKind { left, right }
            | Node::OpSumKind { left, right, .. }
            | Node::OpProductKind { left, right, .. }
            | Node::OpPowerKind { left, right }
            | Node::CompareKind { left, right, .. } => {
                let both = self.node(left).max(self.node(right));
                spread(both)
            }
            Node::UnaryKind { right, .. } => spread(self.node(right)),
            Node::FunctionKind { kind, args } => {
                self.call(&format!("{kind:?}").to_ascii_uppercase(), args)
            }
            Node::LambdaDefKind { body, .. } => self.node(body),
            Node::LambdaCallKind { lambda, args } => {
                self.bind(args);
                self.node(lambda)
            }
            Node::NamedFunctionKind { args, .. } => {
                self.shape.anywhere = true;
                self.bind(args);
                self.variable()
            }
            Node::NamedVariableKind { .. } => self.variable(),
            Node::ImplicitIntersection { child, .. } => {
                self.node(child);
                Kind::One
            }
            Node::SpillRangeOperator { child } => {
                self.node(child);
                Kind::Array
            }
            Node::ArrayKind(_) => Kind::Array,
            Node::DefinedNameKind((_, _, formula)) => self.named(formula),
            Node::TableNameKind(_) => {
                self.shape.anywhere = true;
                Kind::Range
            }
            _ => Kind::One,
        }
    }

    fn call(&mut self, name: &str, args: &[Node]) -> Kind {
        let kinds: Vec<Kind> = args.iter().map(|arg| self.node(arg)).collect();
        let makes = MAKES.contains(&name);
        let takes = makes || TAKES.contains(&name);
        // the list these look through, which may be an array
        let searches = matches!(name, "MATCH" | "LOOKUP");
        self.shape.refused |= !takes
            && kinds
                .iter()
                .enumerate()
                .any(|(at, &kind)| kind == Kind::Array && !(searches && at == 1));
        // `a` in LET(a, value, …) and the row BYROW hands its lambda stand for several values
        self.shape.bound |= matches!(name, "BYROW" | "BYCOL")
            || (name == "LET" && kinds.iter().rev().skip(1).any(|&kind| kind != Kind::One));
        self.shape.anywhere |= matches!(name, "INDIRECT" | "OFFSET");
        if makes {
            return Kind::Array;
        }
        gives(name, args, &kinds)
    }

    fn bind(&mut self, args: &[Node]) {
        for arg in args {
            let kind = self.node(arg);
            self.shape.bound |= kind != Kind::One;
        }
    }

    fn variable(&self) -> Kind {
        if self.shape.bound {
            Kind::Array
        } else {
            Kind::One
        }
    }

    /// A name reads what its own text points at, or nothing when it is a constant.
    fn named(&mut self, formula: &str) -> Kind {
        let text = formula.trim_start_matches('=');
        if text.parse::<f64>().is_ok() || text.starts_with('"') {
            return Kind::One;
        }
        let found = text.rsplit_once('!').and_then(|(sheet, cells)| {
            let sheet = sheet.trim_matches('\'').replace("''", "'");
            let sheet = self
                .sheets
                .iter()
                .position(|worksheet| worksheet.name.eq_ignore_ascii_case(&sheet))?;
            Some((sheet as u32, parse_range_reference(cells)?))
        });
        let Some((sheet, area)) = found else {
            self.shape.anywhere = true;
            return Kind::Range;
        };
        self.read(
            sheet,
            (area.start_row as i32 + 1, area.end_row as i32 + 1),
            (area.start_column as i32 + 1, area.end_column as i32 + 1),
        );
        if area.start_row == area.end_row && area.start_column == area.end_column {
            Kind::One
        } else {
            Kind::Range
        }
    }
}

/// What a call that does not make an array comes to.
fn gives(name: &str, args: &[Node], kinds: &[Kind]) -> Kind {
    let first = kinds.first().copied().unwrap_or_default();
    let most = || kinds.iter().copied().max().unwrap_or_default();
    match name {
        // without a height and width it is as large as what it starts from
        "OFFSET" if args.len() < 4 => first,
        "OFFSET" => Kind::Range,
        "INDIRECT" if args.first().is_some_and(names) => Kind::One,
        "INDIRECT" => Kind::Range,
        "LET" => kinds.last().copied().unwrap_or_default(),
        "IF" | "IFS" | "IFERROR" | "IFNA" | "CHOOSE" | "SWITCH" => most(),
        // a row or column of zero, or none, is the whole of it
        "INDEX" if first == Kind::Range && !args[1..].iter().any(whole) => Kind::One,
        "INDEX" if args.len() == 3 && args[1..].iter().all(picks) => Kind::One,
        "INDEX" => first,
        _ if REDUCES.contains(&name) => Kind::One,
        "MATCH" | "LOOKUP" if first != Kind::Array => Kind::One,
        // any other call may spill what it is handed
        _ if kinds.contains(&Kind::Array) => Kind::Array,
        _ => Kind::One,
    }
}

/// An address written out that is one cell.
fn names(node: &Node) -> bool {
    let Node::StringKind(text) = node else {
        return false;
    };
    text.rsplit('!')
        .next()
        .and_then(parse_range_reference)
        .is_some_and(|area| area.start_row == area.end_row && area.start_column == area.end_column)
}

/// A row or column left out, or zero.
fn whole(node: &Node) -> bool {
    matches!(node, Node::EmptyArgKind) || matches!(node, Node::NumberKind(at) if *at == 0.0)
}

/// A row or column number that names one.
fn picks(node: &Node) -> bool {
    matches!(node, Node::NumberKind(at) if *at > 0.0)
}

/// An operator over several values gives several values.
fn spread(kind: Kind) -> Kind {
    if kind == Kind::One {
        Kind::One
    } else {
        Kind::Array
    }
}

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
            let mut walk = Walk {
                sheets: &model.workbook.worksheets,
                at: (row, column),
                shape: Shape::default(),
            };
            let mut kind = walk.node(node);
            // a name may be used before the walk learns that it holds several values
            if walk.shape.bound {
                walk.shape.reads.clear();
                kind = walk.node(node);
            }
            let filled = matches!(*cell, Cell::ArrayFormula { r, .. } if r != (1, 1));
            formulas.push(Formula {
                key: (sheet as u32, row, column),
                shape: walk.shape,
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
