//! Names that stand for a formula or a constant, like `Total` for `Data!$A$1+Data!$A$2`.
//!
//! IronCalc evaluates a name that is a cell, a range or a LAMBDA; any other is `#NAME?`, so
//! each formula with one kept its old value. The name's own formula goes in its place here.

use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use ironcalc::base::expressions::parser::{
    new_parser_english, static_analysis::StaticResult, Node, Parser,
};
use ironcalc::base::expressions::types::CellReferenceRC;
use ironcalc::base::types::Cell;
use ironcalc::base::Model;

use crate::gaps;

/// Names that use others twice grow with each level. Past this many nodes in a workbook the
/// rest keep the name, and with it the value the file has.
const LIMIT: usize = 1_000_000;

struct Body {
    node: Node,
    size: usize,
}

struct Names<'a> {
    parser: Parser<'a>,
    /// A reference in a name counts from A1.
    origin: CellReferenceRC,
    /// What was found for the names so far; nothing for one that is still being read, as
    /// when it is in its own formula, and for one the engine evaluates as it is.
    bodies: HashMap<(String, Option<u32>), Option<Body>>,
    left: usize,
}

pub(crate) fn inline(model: &mut Model) {
    if model.workbook.defined_names.is_empty() {
        return;
    }
    let mut names = Names {
        parser: new_parser_english(
            model
                .workbook
                .worksheets
                .iter()
                .map(|sheet| sheet.name.clone())
                .collect(),
            model.workbook.get_defined_names_with_scope(),
            model.workbook.tables.clone(),
        ),
        origin: CellReferenceRC {
            sheet: String::new(),
            row: 1,
            column: 1,
        },
        bodies: HashMap::new(),
        left: LIMIT,
    };
    let mut replaced = Vec::new();
    for (at, (sheet, parsed)) in model
        .workbook
        .worksheets
        .iter()
        .zip(&model.parsed_formulas)
        .enumerate()
    {
        names.origin.sheet = sheet.name.clone();
        names.bodies.clear();
        let mut changed = HashMap::new();
        for (formula, (node, _)) in parsed.iter().enumerate() {
            let mut node = node.as_ref().clone();
            if names.replace(&mut node) {
                changed.insert(formula, node);
            }
        }
        if changed.is_empty() {
            continue;
        }
        let arrays: HashSet<usize> = sheet
            .sheet_data
            .cells()
            .filter(|(_, _, cell)| !matches!(**cell, Cell::CellFormula { .. }))
            .filter_map(|(_, _, cell)| cell.get_formula())
            .filter_map(|formula| usize::try_from(formula).ok())
            .collect();
        for (formula, node) in changed {
            if arrays.contains(&formula) {
                replaced.push((at, formula, node));
                continue;
            }
            // Only an array formula has room for several values. Any other that comes to them
            // keeps the name, and with it the value the file has.
            if gaps::single(model, &node) {
                let whole = Node::ImplicitIntersection {
                    automatic: true,
                    child: Box::new(node),
                };
                replaced.push((at, formula, whole));
            }
        }
    }
    for (at, formula, node) in replaced {
        model.parsed_formulas[at][formula] = (Arc::new(node), StaticResult::Unknown);
    }
}

impl Names<'_> {
    /// True when a name in it was replaced.
    fn replace(&mut self, node: &mut Node) -> bool {
        let Node::DefinedNameKind((name, scope, formula)) = node else {
            return children(node)
                .into_iter()
                .fold(false, |found, child| self.replace(child) || found);
        };
        let key = (name.to_lowercase(), *scope);
        if !self.bodies.contains_key(&key) {
            self.bodies.insert(key.clone(), None);
            let body = self.body(formula);
            self.bodies.insert(key.clone(), body);
        }
        let Some(Some(body)) = self.bodies.get(&key) else {
            return false;
        };
        if body.size > self.left {
            return false;
        }
        self.left -= body.size;
        *node = body.node.clone();
        true
    }

    fn body(&mut self, formula: &str) -> Option<Body> {
        let text = formula.strip_prefix('=').unwrap_or(formula);
        let mut node = self.parser.parse(text, &self.origin);
        if !computes(&mut node) {
            return None;
        }
        self.replace(&mut node);
        let size = size(&mut node);
        Some(Body { node, size })
    }
}

fn size(node: &mut Node) -> usize {
    1 + children(node).into_iter().map(size).sum::<usize>()
}

/// False for what the engine evaluates as a name, and for a LET or LAMBDA, whose variables
/// could be taken for those of the formula around it.
fn computes(node: &mut Node) -> bool {
    !matches!(node, Node::ReferenceKind { .. } | Node::RangeKind { .. }) && whole(node)
}

fn whole(node: &mut Node) -> bool {
    !matches!(
        node,
        Node::ParseErrorKind { .. }
            | Node::NamedVariableKind { .. }
            | Node::LambdaDefKind { .. }
            | Node::LambdaCallKind { .. }
    ) && children(node).into_iter().all(whole)
}

fn children(node: &mut Node) -> Vec<&mut Node> {
    match node {
        Node::OpRangeKind { left, right }
        | Node::OpConcatenateKind { left, right }
        | Node::OpSumKind { left, right, .. }
        | Node::OpProductKind { left, right, .. }
        | Node::OpPowerKind { left, right }
        | Node::CompareKind { left, right, .. } => vec![left, right],
        Node::UnaryKind { right, .. } => vec![right],
        Node::ImplicitIntersection { child, .. } | Node::SpillRangeOperator { child } => {
            vec![child]
        }
        Node::FunctionKind { args, .. } | Node::NamedFunctionKind { args, .. } => {
            args.iter_mut().collect()
        }
        Node::LambdaDefKind { body, .. } => vec![body],
        Node::LambdaCallKind { lambda, args } => {
            std::iter::once(lambda.as_mut()).chain(args).collect()
        }
        _ => Vec::new(),
    }
}

#[cfg(test)]
mod tests;
