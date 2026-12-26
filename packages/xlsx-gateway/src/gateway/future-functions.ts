/// Excel stores post-2007 function names in file formulas behind an
/// `_xlfn.` marker (worksheet-scope dynamic-array functions behind
/// `_xlfn._xlws.`) and shows the plain name in the UI. The sidecar strips
/// the markers on read; this restores them when a formula is serialized
/// back into sheet XML — without the marker Excel repairs the call to
/// #NAME?.

/// Functions Excel 2007 does not know, keyed by the marker they need.
const XLWS_FUNCTIONS = new Set(['FILTER', 'SORT'])

const XLFN_FUNCTIONS = new Set([
  // Excel 2010
  'AGGREGATE',
  'BETA.DIST',
  'BETA.INV',
  'BINOM.DIST',
  'BINOM.INV',
  'CEILING.PRECISE',
  'CHISQ.DIST',
  'CHISQ.DIST.RT',
  'CHISQ.INV',
  'CHISQ.INV.RT',
  'CHISQ.TEST',
  'CONFIDENCE.NORM',
  'CONFIDENCE.T',
  'COVARIANCE.P',
  'COVARIANCE.S',
  'ERF.PRECISE',
  'ERFC.PRECISE',
  'EXPON.DIST',
  'F.DIST',
  'F.DIST.RT',
  'F.INV',
  'F.INV.RT',
  'F.TEST',
  'FLOOR.PRECISE',
  'GAMMA.DIST',
  'GAMMA.INV',
  'GAMMALN.PRECISE',
  'HYPGEOM.DIST',
  'LOGNORM.DIST',
  'LOGNORM.INV',
  'MODE.MULT',
  'MODE.SNGL',
  'NEGBINOM.DIST',
  'NORM.DIST',
  'NORM.INV',
  'NORM.S.DIST',
  'NORM.S.INV',
  'PERCENTILE.EXC',
  'PERCENTILE.INC',
  'PERCENTRANK.EXC',
  'PERCENTRANK.INC',
  'POISSON.DIST',
  'QUARTILE.EXC',
  'QUARTILE.INC',
  'RANK.AVG',
  'RANK.EQ',
  'STDEV.P',
  'STDEV.S',
  'T.DIST',
  'T.DIST.2T',
  'T.DIST.RT',
  'T.INV',
  'T.INV.2T',
  'T.TEST',
  'VAR.P',
  'VAR.S',
  'WEIBULL.DIST',
  'Z.TEST',
  // Excel 2013
  'ACOT',
  'ACOTH',
  'ARABIC',
  'BASE',
  'BINOM.DIST.RANGE',
  'BITAND',
  'BITLSHIFT',
  'BITOR',
  'BITRSHIFT',
  'BITXOR',
  'CEILING.MATH',
  'COMBINA',
  'COT',
  'COTH',
  'CSC',
  'CSCH',
  'DAYS',
  'DECIMAL',
  'ENCODEURL',
  'FILTERXML',
  'FLOOR.MATH',
  'FORMULATEXT',
  'GAMMA',
  'GAUSS',
  'IFNA',
  'IMCOSH',
  'IMCOT',
  'IMCSC',
  'IMCSCH',
  'IMSEC',
  'IMSECH',
  'IMSINH',
  'IMTAN',
  'ISFORMULA',
  'ISOWEEKNUM',
  'MUNIT',
  'NUMBERVALUE',
  'PDURATION',
  'PERMUTATIONA',
  'PHI',
  'RRI',
  'SEC',
  'SECH',
  'SHEET',
  'SHEETS',
  'SKEW.P',
  'UNICHAR',
  'UNICODE',
  'WEBSERVICE',
  'XOR',
  // Excel 2016
  'CONCAT',
  'FORECAST.ETS',
  'FORECAST.ETS.CONFINT',
  'FORECAST.ETS.SEASONALITY',
  'FORECAST.ETS.STAT',
  'FORECAST.LINEAR',
  'IFS',
  'MAXIFS',
  'MINIFS',
  'SWITCH',
  'TEXTJOIN',
  // Microsoft 365
  'BYCOL',
  'BYROW',
  'CHOOSECOLS',
  'CHOOSEROWS',
  'DROP',
  'EXPAND',
  'GROUPBY',
  'HSTACK',
  'IMAGE',
  'ISOMITTED',
  'LAMBDA',
  'LET',
  'MAKEARRAY',
  'MAP',
  'PIVOTBY',
  'RANDARRAY',
  'REDUCE',
  'SCAN',
  'SEQUENCE',
  'SORTBY',
  'STOCKHISTORY',
  'TAKE',
  'TEXTAFTER',
  'TEXTBEFORE',
  'TEXTSPLIT',
  'TOCOL',
  'TOROW',
  'UNIQUE',
  'VSTACK',
  'WRAPCOLS',
  'WRAPROWS',
  'XLOOKUP',
  'XMATCH',
  'ARRAYTOTEXT',
  'PERCENTOF',
  'REGEXEXTRACT',
  'REGEXREPLACE',
  'REGEXTEST',
  'VALUETOTEXT',
  // Storage forms of the @ implicit-intersection and # spill operators.
  'SINGLE',
  'ANCHORARRAY',
])

/// Functions whose result spills into neighbouring cells. Excel 365 only
/// spills a stored formula that is marked as a dynamic array (`t="array"` on
/// the <f> plus `cm="1"` on the cell); an unmarked call is read as `@FILTER`
/// and returns one value.
const SPILL_FUNCTIONS = new Set([
  'BYCOL',
  'BYROW',
  'CHOOSECOLS',
  'CHOOSEROWS',
  'DROP',
  'EXPAND',
  'FILTER',
  'GROUPBY',
  'HSTACK',
  'LAMBDA',
  'MAKEARRAY',
  'MAP',
  'PIVOTBY',
  'RANDARRAY',
  'REDUCE',
  'REGEXEXTRACT',
  'SCAN',
  'SEQUENCE',
  'SORT',
  'SORTBY',
  'TAKE',
  'TEXTSPLIT',
  'TOCOL',
  'TOROW',
  'UNIQUE',
  'VSTACK',
  'WRAPCOLS',
  'WRAPROWS',
])

interface FormulaCall {
  start: number
  end: number
  name: string
  marked: boolean
}

function isNameCharacter(character: string): boolean {
  return (
    character === '_' ||
    character === '.' ||
    character === '\\' ||
    character === '$' ||
    /[\p{L}\p{N}]/u.test(character)
  )
}

function quotedEnd(formula: string, start: number): number {
  const quote = formula[start]
  let index = start + 1
  while (index < formula.length) {
    if (formula[index] === quote) {
      if (formula[index + 1] === quote) {
        index += 2
        continue
      }
      return index + 1
    }
    index += 1
  }
  return formula.length
}

function functionCalls(formula: string): FormulaCall[] {
  const calls: FormulaCall[] = []
  let cursor = 0
  while (cursor < formula.length) {
    const character = formula[cursor]!
    if (character === '"' || character === "'") {
      cursor = quotedEnd(formula, cursor)
      continue
    }
    const codePoint = formula.codePointAt(cursor)!
    const symbol = String.fromCodePoint(codePoint)
    if (!isNameCharacter(symbol)) {
      cursor += symbol.length
      continue
    }
    const start = cursor
    let end = cursor
    while (end < formula.length) {
      const current = String.fromCodePoint(formula.codePointAt(end)!)
      if (!isNameCharacter(current)) break
      end += current.length
    }
    let after = end
    while (after < formula.length && /\s/.test(formula[after]!)) after += 1
    if (formula[after] === '(') {
      const token = formula.slice(start, end)
      const marked = /^_xlfn\.(?:_xlws\.)?/i.test(token) || /^_xlws\./i.test(token)
      const name = token.replace(/^_xlfn\.(?:_xlws\.)?/i, '').replace(/^_xlws\./i, '')
      calls.push({ start, end, name, marked })
    }
    cursor = end
  }
  return calls
}

export function spillsDynamicArray(formula: string): boolean {
  return functionCalls(formula).some((call) => SPILL_FUNCTIONS.has(call.name.toUpperCase()))
}

/// Prefixes future-function calls and the names LET and LAMBDA bind with
/// their storage markers, outside string literals. Marked calls store the
/// canonical uppercase name.
export function withFutureFunctionMarkers(typed: string): string {
  const formula = withParameterMarkers(typed)
  let out = ''
  let cursor = 0
  for (const call of functionCalls(formula)) {
    out += formula.slice(cursor, call.start)
    const token = formula.slice(call.start, call.end)
    const canonical = call.name.toUpperCase()
    if (call.marked) {
      out += token
    } else if (XLWS_FUNCTIONS.has(canonical)) {
      out += `_xlfn._xlws.${canonical}`
    } else if (XLFN_FUNCTIONS.has(canonical)) {
      out += `_xlfn.${canonical}`
    } else {
      out += token
    }
    cursor = call.end
  }
  return out + formula.slice(cursor)
}

/// Excel stores `=LET(x,1,x+1)` as `_xlfn.LET(_xlpm.x,1,_xlpm.x+1)`: the
/// declaration and every use of a bound name carry `_xlpm.`. An optional
/// LAMBDA parameter, typed `[y]`, is declared `_xlop.y` and used as
/// `_xlpm.y`. The Rust writer, `format-xlsx/src/xlpm.rs`, does the same.
const PARAMETER = '_xlpm.'
const OPTIONAL = '_xlop.'
const MARKED = /^_xl(?:pm|op)\./i

interface Token {
  start: number
  text: string
}

interface Frame {
  binds: 'LET' | 'LAMBDA' | null
  args: number[]
}

/// Names, bracketed runs and single other characters; literals and blanks
/// are left out.
function tokens(formula: string): Token[] {
  const found: Token[] = []
  const pattern = /"[^"]*"?|'[^']*'?|\s+|[\p{L}\p{N}_.\\$]+|./gsu
  let match: RegExpExecArray | null
  while ((match = pattern.exec(formula)) !== null) {
    let text = match[0]
    if (text === '[') {
      let depth = 0
      let end = match.index
      do {
        if (formula[end] === '[') depth += 1
        if (formula[end] === ']') depth -= 1
        end += 1
      } while (depth > 0 && end < formula.length)
      text = formula.slice(match.index, end)
      pattern.lastIndex = end
    }
    if (!/^["'\s]/.test(text)) found.push({ start: match.index, text })
  }
  return found
}

/// A name without brackets or a marker it already has.
function bare(text: string): string {
  const name = text.startsWith('[') && text.endsWith(']') ? text.slice(1, -1).trim() : text
  return name.replace(MARKED, '')
}

/// Spelt like a column of a sheet: `A`, `$XFD`.
function isColumn(text: string | undefined): boolean {
  return text !== undefined && /^\$*[A-Za-z]{1,3}$/.test(text)
}

/// Whether the name at `index` stands for itself rather than for part of a
/// sheet name, a table or a column range.
function refers(found: readonly Token[], index: number): boolean {
  const before = found[index - 1]?.text
  const after = found[index + 1]?.text
  if (before === '!' || after === '!' || after?.startsWith('[')) return false
  const ranged =
    (before === ':' && isColumn(found[index - 2]?.text)) ||
    (after === ':' && isColumn(found[index + 2]?.text))
  return !(ranged && isColumn(found[index]!.text))
}

/// Marks the declarations of one finished LET or LAMBDA and their uses.
function markBound(found: readonly Token[], frame: Frame, end: number, marks: string[]): void {
  const count = frame.args.length
  // The last argument is the calculation; LET alternates names and values.
  if (frame.binds === null || (frame.binds === 'LET' && (count < 3 || count % 2 === 0))) return
  const step = frame.binds === 'LET' ? 2 : 1
  for (let argument = 0; argument < count - 1; argument += step) {
    const at = frame.args[argument]!
    if (frame.args[argument + 1]! - 1 !== at + 1) continue
    const text = found[at]!.text
    const name = bare(text)
    if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) continue
    const optional = frame.binds === 'LAMBDA' && (text.startsWith('[') || /^_xlop\./i.test(text))
    marks[at] = optional ? OPTIONAL : PARAMETER
    // A LET value cannot use the name it is the value of.
    const from = frame.args[frame.binds === 'LET' ? argument + 2 : count - 1]!
    for (let index = from; index < end; index += 1) {
      const use = found[index]!.text
      if (use.startsWith('[') || bare(use).toLowerCase() !== name.toLowerCase()) continue
      if (refers(found, index)) marks[index] = PARAMETER
    }
  }
}

function withParameterMarkers(formula: string): string {
  const found = tokens(formula)
  const marks: string[] = []
  const frames: Frame[] = []
  found.forEach((token, index) => {
    if (token.text === '(' || token.text === '{') {
      const called = token.text === '(' ? found[index - 1]?.text.replace(/^_xlfn\./i, '') : ''
      const name = called?.toUpperCase()
      const binds = name === 'LET' || name === 'LAMBDA' ? name : null
      frames.push({ binds, args: [index + 1] })
    }
    if (token.text === ',') frames.at(-1)?.args.push(index + 1)
    if (token.text === ')' || token.text === '}') {
      const frame = frames.pop()
      if (frame) markBound(found, frame, index, marks)
    }
  })
  let out = ''
  let cursor = 0
  found.forEach((token, index) => {
    const mark = marks[index]
    if (mark === undefined) return
    out += formula.slice(cursor, token.start) + mark + bare(token.text)
    cursor = token.start + token.text.length
  })
  return out + formula.slice(cursor)
}
