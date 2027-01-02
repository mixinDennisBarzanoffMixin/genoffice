/**
 * Which names of a workbook the grid can calculate with.
 *
 * A formula of the file with a name in it kept the value the file has, so 2*Total with
 * Total = A1+A2 did not follow A1. Excel takes one cell of a name for several cells where a
 * formula wants one value, and the grid spills them over the cells next to it. So a name for
 * several cells counts only inside a function that makes one value of them.
 */
import { FORMULA_REFERENCE_PATTERN } from '@genoffice/xlsx-gateway/gateway/xlsx-structure'

import { formulaNames } from '../shared/formula-references'
import { extractFunctionNames } from './formula-functions'

/** As long as a formula can be. The grid puts the text of each name in the place of it. */
const LONGEST = 8192

const TEXTS = /"(?:[^"]|"")*"/g
const QUOTED_SHEETS = /'(?:[^']|'')*'!/g
/** With nothing but names, references and constants in it, so nothing is calculated before. */
const ONE_VALUE_OF_MANY =
  /(?<![\p{L}\p{N}_.])(?:SUM|AVERAGE|MIN|MAX|COUNT|COUNTA|PRODUCT|ROWS|COLUMNS)\([^()+\-*/^&=<>%{}[\]]*\)/giu
const SEVERAL = /[:{[]/
const FIXED = /^(?:\$[A-Z]{1,3})?(?:\$\d+)?$/
/** These give one value if they get only such. */
const ONE_VALUE = new Set([
  ...['IF', 'IFERROR', 'AND', 'OR', 'NOT', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'ABS', 'MOD'],
  ...['SQRT', 'DATE', 'YEAR', 'MONTH', 'DAY', 'TODAY', 'NOW', 'LEFT', 'RIGHT', 'MID', 'LEN'],
])

/** The formula without what makes one value of several cells. */
function outside(formula: string): string {
  let rest = formula.replace(TEXTS, '""').replace(QUOTED_SHEETS, 'S!')
  for (let before = ''; before !== rest;) {
    before = rest
    rest = rest.replace(ONE_VALUE_OF_MANY, ' 0 ')
  }
  return rest
}

/** A reference without $ or sheet means other cells for each cell that uses the name. */
function isFixed(definition: string): boolean {
  return [...definition.replace(TEXTS, '""').matchAll(FORMULA_REFERENCE_PATTERN)].every(
    ([, , sheet, cells]) => sheet && cells?.split(':').every((cell) => FIXED.test(cell)),
  )
}

export function computesNames(
  formula: string,
  definition: (name: string) => string | null,
  supported: (definition: string) => boolean,
): boolean {
  const lengths = new Map<string, number>()
  /** How long the formula is with all names written out, Infinity if one can't be. */
  const length = (text: string): number => {
    const names = formulaNames(text)
    if (!names) return Infinity
    return names.reduce((sum, name) => sum + written(name.toLowerCase()), text.length)
  }
  const written = (name: string): number => {
    const known = lengths.get(name)
    if (known !== undefined) return known
    // for a name that is in its own definition
    lengths.set(name, Infinity)
    const text = definition(name)
    const found = text !== null && isFixed(text) && supported(text) ? length(text) : Infinity
    lengths.set(name, found)
    return found
  }
  const isOneValue = (name: string): boolean => {
    const text = definition(name.toLowerCase())
    if (text === null) return false
    const rest = outside(text)
    return (
      !SEVERAL.test(rest) &&
      extractFunctionNames(rest).every((called) => ONE_VALUE.has(called)) &&
      onlyOneValues(rest)
    )
  }
  const onlyOneValues = (text: string): boolean =>
    [...new Set(formulaNames(text))].every((name) => isOneValue(name))
  return length(formula) <= LONGEST && onlyOneValues(outside(formula))
}
