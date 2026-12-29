//! What one formula reads, what it comes to, and whether a call in it gets an array
//! that it cannot take.

use std::panic::{AssertUnwindSafe, catch_unwind};

use ironcalc::base::Model;
use ironcalc::base::cell::CellValue;
use ironcalc::base::expressions::parser::Node;
use ironcalc::base::expressions::parser::static_analysis::add_implicit_intersection;

use crate::refs::parse_range_reference;
use crate::types::MergedRange;

/// The functions checked to give Excel's answer for an array made inside the formula.
/// `MATCH` and `LOOKUP` take one too, as the list they search.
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

/// What a part of a formula comes to.
#[derive(Clone, Copy, Default, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum Kind {
    #[default]
    One,
    Range,
    Array,
}

/// Sheet, then the first and last row and column.
#[derive(Clone, Copy)]
pub(super) struct Area {
    pub(super) sheet: u32,
    pub(super) top: i32,
    pub(super) bottom: i32,
    pub(super) left: i32,
    pub(super) right: i32,
}

#[derive(Default)]
pub(super) struct Shape {
    /// A call is handed an array it is not known to take.
    pub(super) refused: bool,
    /// What it reads cannot be told from its text.
    pub(super) anywhere: bool,
    /// A name inside the formula holds several values.
    pub(super) bound: bool,
    pub(super) reads: Vec<Area>,
}

pub(super) struct Walk<'a> {
    pub(super) model: &'a Model<'a>,
    pub(super) at: (i32, i32),
    pub(super) array: bool,
    pub(super) shape: Shape,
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

    pub(super) fn node(&mut self, node: &Node) -> Kind {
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
                self.call(node, &format!("{kind:?}").to_ascii_uppercase(), args)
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

    fn call(&mut self, node: &Node, name: &str, args: &[Node]) -> Kind {
        let scalar = scalars(node);
        let outer = self.array;
        let (kinds, raw): (Vec<Kind>, Vec<Kind>) = args
            .iter()
            .enumerate()
            .map(|(at, arg)| {
                self.array = outer || !scalar.get(at).copied().unwrap_or(true);
                let pair = match arg {
                    Node::ImplicitIntersection { child, .. } => {
                        let inner = self.node(child);
                        (Kind::One, if outer { inner } else { Kind::One })
                    }
                    _ => {
                        let kind = self.node(arg);
                        (kind, kind)
                    }
                };
                self.array = outer;
                pair
            })
            .unzip();
        let makes = makes(node, name);
        let takes = makes || TAKES.contains(&name);
        // the list these look through, which may be an array
        let searches = matches!(name, "MATCH" | "LOOKUP");
        // lookup functions do not broadcast over a range or array as the searched value
        let lookup = matches!(
            name,
            "MATCH" | "LOOKUP" | "XLOOKUP" | "XMATCH" | "VLOOKUP" | "HLOOKUP"
        );
        self.shape.refused |= (name == "INDEX" && raw.iter().skip(1).any(|&k| k != Kind::One))
            || (lookup && raw.first().is_some_and(|&k| k != Kind::One))
            || (!takes
                && kinds.iter().enumerate().any(|(at, &k)| {
                    (k == Kind::Array && !(searches && at == 1))
                        || (name != "REDUCE"
                            && raw[at] != Kind::One
                            && scalar.get(at).copied().unwrap_or(false))
                }));
        // `a` in LET(a, value, …) and the row BYROW hands its lambda stand for several values
        self.shape.bound |= matches!(name, "BYROW" | "BYCOL")
            || (name == "LET" && kinds.iter().rev().skip(1).any(|&k| k != Kind::One));
        self.shape.anywhere |= matches!(name, "INDIRECT" | "OFFSET");
        if makes {
            return Kind::Array;
        }
        self.gives(name, args, &kinds)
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
        let found = self.resolve(text);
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

    fn resolve(&self, text: &str) -> Option<(u32, MergedRange)> {
        let (sheet, cells) = text.rsplit_once('!')?;
        let sheet = sheet.trim_matches('\'').replace("''", "'");
        let sheet = self
            .model
            .workbook
            .worksheets
            .iter()
            .position(|worksheet| worksheet.name.eq_ignore_ascii_case(&sheet))?;
        Some((sheet as u32, parse_range_reference(cells)?))
    }

    /// What a call that does not make an array comes to.
    fn gives(&self, name: &str, args: &[Node], kinds: &[Kind]) -> Kind {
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
            "INDEX" if first == Kind::Range && !args[1..].iter().any(|arg| self.whole(arg)) => {
                Kind::One
            }
            "INDEX" if args.len() == 3 && args[1..].iter().all(picks) => Kind::One,
            "INDEX" => first,
            // SUMIF spills when its criteria is a range or array
            "SUMIF" if kinds.get(1).copied().unwrap_or_default() != Kind::One => Kind::Array,
            _ if REDUCES.contains(&name) => Kind::One,
            "MATCH" | "LOOKUP" if first == Kind::One => Kind::One,
            // any other call may spill what it is handed
            _ if kinds.contains(&Kind::Array) => Kind::Array,
            _ => Kind::One,
        }
    }

    /// A row or column left out, zero, or a cell whose evaluated value is zero or empty.
    fn whole(&self, node: &Node) -> bool {
        match node {
            Node::EmptyArgKind => true,
            Node::NumberKind(at) => at.trunc() == 0.0,
            &Node::ReferenceKind {
                sheet_index,
                absolute_row,
                absolute_column,
                row,
                column,
                ..
            } => {
                let (row, col) = self.place((absolute_row, row), (absolute_column, column));
                self.zero(sheet_index, row, col)
            }
            Node::DefinedNameKind((_, _, formula)) => {
                let text = formula.trim_start_matches('=');
                if let Ok(num) = text.parse::<f64>() {
                    return num.trunc() == 0.0;
                }
                let Some((sheet, area)) = self.resolve(text) else {
                    return false;
                };
                area.start_row == area.end_row
                    && area.start_column == area.end_column
                    && self.zero(sheet, area.start_row as i32 + 1, area.start_column as i32 + 1)
            }
            _ => false,
        }
    }

    fn zero(&self, sheet: u32, row: i32, col: i32) -> bool {
        match self.model.get_cell_value_by_index(sheet, row, col) {
            Ok(CellValue::None | CellValue::Boolean(false)) => true,
            Ok(CellValue::Number(num)) => num.trunc() == 0.0,
            _ => false,
        }
    }
}

/// Whether IronCalc's own static analysis marks this function call as non-scalar.
fn makes(node: &Node, name: &str) -> bool {
    if name == "LAMBDA" {
        return true;
    }
    if matches!(
        name,
        "INDEX" | "OFFSET" | "INDIRECT" | "CHOOSE" | "CELL" | "INFO" | "REDUCE" | "LET" | "SUMIF"
    ) {
        return false;
    }
    let mut probe = node.clone();
    catch_unwind(AssertUnwindSafe(|| add_implicit_intersection(&mut probe, true))).is_ok()
        && matches!(probe, Node::ImplicitIntersection { .. })
}

/// Which argument slots IronCalc expects to be a single value rather than a range.
fn scalars(node: &Node) -> Vec<bool> {
    let Node::FunctionKind { kind, args } = node else {
        return Vec::new();
    };
    let count = args.len();
    let dummy = Node::RangeKind {
        sheet_name: None,
        sheet_index: 0,
        absolute_row1: true,
        absolute_column1: true,
        row1: 1,
        column1: 1,
        absolute_row2: true,
        absolute_column2: true,
        row2: 2,
        column2: 1,
    };
    let mut probe = Node::FunctionKind {
        kind: kind.clone(),
        args: vec![dummy; count],
    };
    if catch_unwind(AssertUnwindSafe(|| add_implicit_intersection(&mut probe, false))).is_err() {
        return vec![false; count];
    }
    let Node::FunctionKind { args, .. } = probe else {
        return vec![false; count];
    };
    args.iter()
        .map(|arg| matches!(arg, Node::ImplicitIntersection { .. }))
        .collect()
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
