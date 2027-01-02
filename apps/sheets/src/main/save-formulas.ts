import { spillsDynamicArray } from '@genoffice/xlsx-gateway/gateway/future-functions'
import { movedFormulas } from './moved-formulas'
import { input } from '../shared/recalc-input'
import { containsUnresolvedNames, parseFormulaReferences, unquote } from '../shared/formula-references'
import { SharedFormulaLookup, indexedFormulas } from '../shared/shared-formula-index'
export { input } from '../shared/recalc-input'
import { z } from 'zod'
import { workbookFormulaCellsResultSchema, type WorkbookSaveRequest } from '../shared/desktop-api'
import type { XlsxSidecarClient } from './xlsx-sidecar-client'

const value = z.discriminatedUnion('kind', [
  z.object({ kind: z.literal('number'), value: z.number().finite() }).strict(),
  z.object({ kind: z.literal('string'), value: z.string() }).strict(),
  z.object({ kind: z.literal('boolean'), value: z.boolean() }).strict(),
  z.object({ kind: z.literal('error'), value: z.enum(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']) }).strict(),
])
export const recalculated = z.object({
  cells: z.array(z.object({
    sheet: z.string(), row: z.number().int().nonnegative(), column: z.number().int().nonnegative(),
    formatted: z.string(), number: z.number().finite().optional(), boolean: z.boolean().optional(), isError: z.boolean(), isFormula: z.boolean(),
    value: value.nullable(), reason: z.enum(['engine_gap', 'external_pinned', 'unavailable']).nullable(),
  }).strict()).max(20_000),
  cached: z.boolean(),
}).strict()

type Cache = { sheetName: string; cells: { row: number; column: number; value: string | number | boolean | null | { error: string } }[] }
type Value = Cache['cells'][number] & { sheet: string }
type Status = { kind: 'refreshed' | 'not_refreshed'; reason: 'complete' | 'structure' | 'inventory' | 'limit' | 'unsupported'; count: number }
const key = (sheet: string, row: number, column: number) => JSON.stringify([sheet, row, column])
const INDEX_POLLS = 50
const INDEX_POLL_MS = 20

// The existing canonical command permits 128 read rectangles; no cap expansion.
const READS = 128
type Cell = { sheet: string; row: number; column: number }
/** `spill` is the area the file says the formula fills. */
type Formula = Cell & { formula: string; spill?: string | undefined }
type Reference = ReturnType<typeof parseFormulaReferences>[number]

// names and computed addresses may point anywhere
const anywhere = (formula: string) => containsUnresolvedNames(formula) || /(?:INDIRECT|OFFSET)\s*\(/i.test(formula)
// these give one value whatever they are given
const SINGLE = /^=?\s*(?:SUM|COUNT|COUNTA|AVERAGE|MIN|MAX)\s*\(/i
/** Whether a typed formula may spill: `SUM(A1#)` only reads one, `IFERROR(FILTER(…))` may write one. */
const spills = (formula: string) => {
  if (!spillsDynamicArray(formula)) return false
  const call = SINGLE.exec(formula)
  if (!call) return true
  // text and quoted sheet names hide their brackets; the one call has to end the formula
  const rest = formula.slice(call[0].length).replace(/"[^"]*"|'[^']*'/g, '').trimEnd()
  let depth = 1
  return [...rest].findIndex(char => (depth += char === '(' ? 1 : char === ')' ? -1 : 0) === 0) !== rest.length - 1
}
// more cells than this in spill areas are not listed one by one
const SPILLED = 100_000

/** Whether a reference written in a formula on `sheet` takes in `cell`. */
function covers(sheet: string, { qualifier, token }: Reference, cell: Cell) {
  return (qualifier === undefined ? sheet : unquote(qualifier)).toLowerCase() === cell.sheet.toLowerCase() &&
    (token.startRow === null || token.endRow === null || (cell.row >= token.startRow && cell.row <= token.endRow)) &&
    (token.startColumn === null || token.endColumn === null || (cell.column >= token.startColumn && cell.column <= token.endColumn))
}

/**
 * The formulas to ask the server about: those the editor sent no value for, and
 * those that read one of them, since the editor calculated these from a result
 * it kept from the file. Stops once there are more than the server can answer.
 */
function unsettled(formulas: ReadonlyMap<string, Formula>, held: ReadonlyMap<string, unknown>) {
  const asked = new Map([...formulas].filter(([id]) => !held.has(id)))
  const rest = new Map([...formulas].filter(([id]) => held.has(id)).map(([id, cell]) => [id, {
    cell,
    loose: anywhere(cell.formula),
    references: parseFormulaReferences(cell.formula),
  }]))
  // a Map is walked in the order of insertion, so the cells added here are walked too
  for (const source of asked.values()) {
    if (asked.size > READS) break
    for (const [id, { cell, loose, references }] of rest) {
      if (!loose && !references.some(reference => covers(cell.sheet, reference, source))) continue
      rest.delete(id)
      asked.set(id, cell)
    }
  }
  return asked
}

/** A block of cells on a sheet; a whole row or column runs to Infinity. */
type Area = { sheet: string; top: number; bottom: number; left: number; right: number }

function area(sheet: string, { qualifier, token }: Reference): Area {
  const rows = token.startRow === null || token.endRow === null
  const columns = token.startColumn === null || token.endColumn === null
  return {
    sheet: (qualifier === undefined ? sheet : unquote(qualifier)).toLowerCase(),
    top: rows ? 0 : token.startRow, bottom: rows ? Infinity : token.endRow,
    left: columns ? 0 : token.startColumn, right: columns ? Infinity : token.endColumn,
  }
}

/** The area the file says a formula fills, when that is more than its own cell. */
function spilled({ sheet, spill }: Formula) {
  if (spill === undefined) return []
  return parseFormulaReferences(spill).map(reference => area(sheet, reference))
    .filter(found => found.top !== found.bottom || found.left !== found.right)
}

const extent = (found: Area) => (found.bottom - found.top + 1) * (found.right - found.left + 1)

const members = ({ sheet, top, bottom, left, right }: Area): Cell[] => Array.from({ length: bottom - top + 1 }, (_, row) =>
  Array.from({ length: right - left + 1 }, (_, column) => ({ sheet, row: top + row, column: left + column }))).flat()

/**
 * Items filed by sheet, column and row, so that an area finds its own without a
 * walk over all of them. `take` hands each item out once.
 */
function filed<T>(entries: readonly (readonly [Cell, T])[]) {
  const sheets = new Map<string, Map<number, { row: number; item: T }[]>>()
  for (const [{ sheet, row, column }, item] of entries) {
    const name = sheet.toLowerCase()
    const columns = sheets.get(name) || new Map<number, { row: number; item: T }[]>()
    sheets.set(name, columns)
    const rows = columns.get(column)
    if (rows) rows.push({ row, item })
    else columns.set(column, [{ row, item }])
  }
  for (const columns of sheets.values()) for (const rows of columns.values()) rows.sort((a, b) => a.row - b.row)
  const first = (rows: { row: number }[], row: number) => {
    let [low, high] = [0, rows.length]
    while (low < high) {
      const middle = (low + high) >> 1
      const found = rows[middle]
      if (found && found.row < row) low = middle + 1
      else high = middle
    }
    return low
  }
  // For each column, where to look on from a place whose item was taken; taken runs are skipped in one step.
  const skips = new Map<object, number[]>()
  const free = (skip: number[], at: number): number => {
    let found = at
    for (let next = skip[found]; next !== undefined; next = skip[found]) found = next
    for (let next = at, after = skip[at]; next !== found && after !== undefined; next = after, after = skip[next]) skip[next] = found
    return found
  }
  const within = ({ sheet, left, right }: Area) => {
    const columns = sheets.get(sheet)
    if (!columns) return []
    if (left !== right) return [...columns].filter(([column]) => column >= left && column <= right).map(([, rows]) => rows)
    const rows = columns.get(left)
    return rows ? [rows] : []
  }
  return {
    has: (found: Area) => within(found).some(rows => {
      const next = rows[first(rows, found.top)]
      return next !== undefined && next.row <= found.bottom
    }),
    take: (found: Area) => within(found).flatMap(rows => {
      const skip = skips.get(rows) || []
      skips.set(rows, skip)
      const items: T[] = []
      for (let at = free(skip, first(rows, found.top)); ; at = free(skip, at + 1)) {
        const next = rows[at]
        if (!next || next.row > found.bottom) break
        items.push(next.item)
        skip[at] = at + 1
      }
      return items
    }),
  }
}

/**
 * A spill kept in one cell may be a blocked one: its area is not known, so a cell
 * cleared anywhere below and right of it may have been what stood in its way.
 */
function unblocked(cell: Formula, emptied: readonly Cell[]) {
  if (cell.spill === undefined || spilled(cell).length || !spills(cell.formula)) return false
  return emptied.some(at => at.sheet.toLowerCase() === cell.sheet.toLowerCase() &&
    at.row >= cell.row && at.column >= cell.column && (at.row !== cell.row || at.column !== cell.column))
}

/**
 * Whether the file's result of one of `kept` may be out of date: it, or a
 * formula it reads, was written or reads a written cell. A spilled formula also
 * reads its own area, where a written cell turns its result into #SPILL!. A
 * formula typed to spill, one of `spilling`, may write anywhere below and right,
 * and one of `emptied` may let a blocked spill through.
 */
function outdated(formulas: readonly Formula[], written: readonly Cell[], kept: readonly Formula[], spilling: readonly Cell[], emptied: readonly Cell[]) {
  if (!written.length) return false
  const spills = formulas.flatMap(cell => spilled(cell).map(found => ({ cell, found })))
  if (spills.reduce((total, { found }) => total + extent(found), 0) > SPILLED) return true
  // a reference into a spill area leads to the formula that fills it
  const sources = filed([
    ...formulas.map(cell => [cell, cell] as const),
    ...spills.flatMap(({ cell, found }) => members(found).map(at => [at, cell] as const)),
  ])
  const changed = filed(written.map(cell => [cell, cell] as const))
  // a Set is walked in the order of insertion, so the formulas added here are walked too
  const read = new Set(kept)
  for (const cell of read) {
    if (anywhere(cell.formula) || unblocked(cell, emptied)) return true
    const references = [cell.formula, cell.spill === undefined ? '' : cell.spill].flatMap(parseFormulaReferences)
    // a quoted 'First:Last'!A1 names several sheets, which are not listed here
    if (references.some(reference => reference.qualifier !== undefined && reference.qualifier.includes(':'))) return true
    const own = { sheet: cell.sheet.toLowerCase(), top: cell.row, bottom: cell.row, left: cell.column, right: cell.column }
    for (const found of [own, ...references.map(reference => area(cell.sheet, reference))]) {
      if (changed.has(found)) return true
      if (spilling.some(at => at.sheet.toLowerCase() === found.sheet && found.bottom >= at.row && found.right >= at.column)) return true
      for (const next of sources.take(found)) read.add(next)
    }
  }
  return false
}

type Access = Pick<ReturnType<XlsxSidecarClient['forSave']>, 'formulas' | 'recalc'>

const grouped = (cells: Iterable<Value>): Cache[] => {
  const values = new Map<string, Cache['cells']>()
  for (const { sheet, ...cell } of cells) {
    const list = values.get(sheet) ?? []
    values.set(sheet, list)
    list.push(cell)
  }
  return [...values].map(([sheetName, cells]) => ({ sheetName, cells }))
}

/** What the server's engine gives for `wanted`, and the formulas it has no result for; null when it gives nothing. */
async function calculate(
  recalc: Access['recalc'],
  path: string,
  edits: Parameters<Access['recalc']>[0]['edits'],
  wanted: ReadonlyMap<string, Formula>,
) {
  // A workbook the engine cannot recalculate is still saved: its cached values stay and the person is told.
  const answer = await recalc({
    path, edits,
    reads: [...wanted.values()].map(cell => ({ sheet: cell.sheet, range: { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column } })),
  }).catch((error: unknown) => {
    console.warn('Formula values were not refreshed', error)
    return null
  })
  if (answer === null) return null
  const seen = new Set<string>()
  const found = new Map<string, Value>()
  const failed: Formula[] = []
  for (const cell of recalculated.parse(answer).cells) {
    const id = key(cell.sheet, cell.row, cell.column)
    const formula = wanted.get(id)
    if (!formula || seen.has(id)) throw new Error('Formula result coordinates mismatch')
    seen.add(id)
    const locale = formula.formula.split('"').some((text, index) => index % 2 === 0 && /(?:^|[^A-Z0-9_.])(?:NUMBERSTRING|DOLLAR)\s*\(/.test(text.toUpperCase()))
    if (!cell.isFormula || cell.value === null || cell.reason !== null || (cell.isError && (cell.formatted === '#NAME?' || cell.formatted === '#ERROR!')) || locale) { failed.push(formula); continue }
    found.set(id, { sheet: cell.sheet, row: cell.row, column: cell.column, value: cell.value.kind === 'error' ? { error: cell.value.value } : cell.value.value })
  }
  if (seen.size !== wanted.size) throw new Error('Formula result coordinates missing')
  return { found, failed }
}

/**
 * The results for the formulas that `refresh` left: the server's engine reads them from
 * the file as written, since it can't insert or delete rows itself.
 */
export async function complete(access: Pick<Access, 'recalc'>, path: string, rest: ReadonlyMap<string, Formula>): Promise<{ values: Cache[]; status: Status }> {
  const result = await calculate(access.recalc, path, [], rest)
  const left = result ? result.failed.length : rest.size
  return {
    values: result ? grouped(result.found.values()) : [],
    status: left ? { kind: 'not_refreshed', reason: 'unsupported', count: left } : { kind: 'refreshed', reason: 'complete', count: 0 },
  }
}

/**
 * The results a save stores, over the complete formula inventory of the
 * snapshot: the editor's own where it has them, the server's for the rest.
 * `rest` is what can only be asked once the file is written, see `complete`.
 */
export async function refresh(
  access: Access,
  session: { snapshotPath: string; sheetNames: ReadonlyMap<string, string> },
  request: WorkbookSaveRequest,
  meanwhile: () => Promise<unknown>,
): Promise<{ values: Cache[]; status: Status; rest?: ReadonlyMap<string, Formula> }> {
  const partial = (reason: Status['reason']) => ({ values: [], status: { kind: 'not_refreshed' as const, reason, count: 0 } })
  // The inventory is asked of the host, which may be a server, one sheet at a
  // time: only the waiting for it to index is bounded, never the asking.
  const scan = async () => {
    const found = []
    for (const [id, sheet] of session.sheetNames) {
      const read = async () =>
        workbookFormulaCellsResultSchema.parse(await access.formulas({ sessionId: request.sessionId, sheetId: id }))
      let result = await read()
      // The host indexes on its own, so what else the save reads is read before asking again.
      if (!result.indexingComplete) await meanwhile()
      for (let polls = 0; !result.indexingComplete && polls < INDEX_POLLS; polls++) {
        await new Promise(resolve => setTimeout(resolve, INDEX_POLL_MS))
        result = await read()
      }
      found.push({ sheet, result })
    }
    return found
  }
  // A save that moves cells or sheets only reads the inventory to word its
  // message, so a failed read must not stop that save.
  const moved = request.sheetOps.length > 0 || request.structuralOps.length > 0
  const inventory = moved
    ? await scan().catch(error => console.warn('[sheets] could not read the formulas', error))
    : await scan()
  if (!inventory) return partial('structure')
  // With no formula in the file and none written, nothing can be out of date.
  const none = inventory.every(({ result }) => result.indexingComplete && !result.truncated && !result.unsupported && !result.cells.length)
  if (none && !request.edits.some(cell => cell.writeValue && cell.formula)) return { values: [], status: { kind: 'refreshed', reason: 'complete', count: 0 } }
  if (request.sheetOps.length) return partial('structure')
  const name = (id: string) => {
    const sheet = session.sheetNames.get(id)
    if (sheet === undefined) throw new Error('Unknown formula worksheet')
    return sheet
  }
  // What the editor's own engine holds for a formula is what the person sees,
  // so it is stored; the server's engine answers only for the cells without it.
  const held = new Map(request.formulaValues.map(cell => {
    const sheet = name(cell.sheetId)
    return [key(sheet, cell.row, cell.column), { sheet, row: cell.row, column: cell.column, value: cell.value }]
  }))
  const save = (reason: Status['reason'], count = 0, found: Iterable<Value> = []) => ({
    values: grouped([...held.values(), ...found]),
    status: { kind: reason === 'complete' ? 'refreshed' as const : 'not_refreshed' as const, reason, count },
  })
  const moves = movedFormulas(request.structuralOps.flatMap(op => 'index' in op ? [{ sheet: name(op.sheetId), op }] : []))
  const formulas = new Map<string, Formula>()
  const list = (formula: Formula) => {
    const cell = moves.move(formula)
    if (cell) formulas.set(key(cell.sheet, cell.row, cell.column), cell)
  }
  for (const { sheet, result } of inventory) {
    if (!result.indexingComplete || result.truncated) return save('inventory')
    for (const cell of result.cells) {
      if (cell.formula === undefined) throw new Error('Formula inventory omitted formula')
      list({ sheet, row: cell.row, column: cell.column, formula: cell.formula, spill: cell.arrayRef })
    }
  }
  // A shared formula's followers are not in `formulas`: without a value from the editor they keep the file's result.
  const followers = inventory.flatMap(({ sheet, result }) =>
    indexedFormulas([], new SharedFormulaLookup(result.sharedGroups)).map(cell => ({ sheet, ...cell })))
  // After rows are moved they have a formula of their own, and no result.
  if (moves.any) followers.forEach(list)
  const edits: { sheet: string; row: number; column: number; input: string }[] = []
  // What a written cell held before: a spill it anchored changes with it.
  const cleared: Area[] = []
  const spilling: Cell[] = []
  const edit = (sheet: string, row: number, column: number, value: string | number | boolean | null, formula?: string) => {
    edits.push({ sheet, row, column, input: input(value, formula) })
    const old = formulas.get(key(sheet, row, column))
    if (old) cleared.push(...spilled(old))
    if (formula !== undefined && spills(formula)) spilling.push({ sheet, row, column })
    if (formula !== undefined && formula !== '') formulas.set(key(sheet, row, column), { sheet, row, column, formula })
    else formulas.delete(key(sheet, row, column))
  }
  for (const cell of request.edits) {
    if (cell.writeValue) edit(name(cell.sheetId), cell.row, cell.column, cell.value, cell.formula)
  }
  let size = edits.length
  for (const fill of request.bulkConstantFills ?? []) {
    size += (fill.endRow - fill.startRow + 1) * (fill.endColumn - fill.startColumn + 1)
    if (size > 10_000) break
    for (let row = fill.startRow; row <= fill.endRow; row++) for (let column = fill.startColumn; column <= fill.endColumn; column++) {
      edit(name(fill.sheetId), row, column, fill.value)
    }
  }
  const missing = unsettled(formulas, held)
  if (moves.any) {
    if (!missing.size) return save('complete')
    // The file as written has the moved rows, but the result of an array formula takes more than its own cell.
    const array = [...missing.values()].some(cell => cell.spill !== undefined)
    if (array || size > 10_000 || missing.size > READS) return save('structure', missing.size)
    return { ...save('structure', missing.size), rest: missing }
  }
  const written = new Set(edits.map(cell => key(cell.sheet, cell.row, cell.column)))
  const loose = followers.filter(cell => !held.has(key(cell.sheet, cell.row, cell.column)) && !written.has(key(cell.sheet, cell.row, cell.column)))
  if (!missing.size && !loose.length) return save('complete')
  // too large a fill is not listed cell by cell, so nothing is known to be untouched
  if (size > 10_000) return save('limit', missing.size)
  // these can change results without writing a cell that a formula names
  const reshaped = request.definedNamesState !== null || request.externalLinkOps !== null || [
    request.filterStates, request.tableAdditions, request.tableEdits, request.pivotAdditions, request.pivotRefreshUpdates,
  ].some(changes => changes !== undefined && changes.length > 0)
  // What was not calculated keeps the file's result, which only a change it reads makes wrong. A result the editor
  // sent is stored as shown, so it is wrong only through one of those.
  const settle = (reason: Status['reason'], failed: Formula[], found: Value[] = []) => {
    const kept = [...failed.filter(cell => !held.has(key(cell.sheet, cell.row, cell.column))), ...loose]
    const changed = () => cleared.reduce((total, found) => total + extent(found), 0) > SPILLED ||
      outdated([...followers, ...formulas.values()], [...edits, ...cleared.flatMap(members)], kept, spilling,
        edits.filter(cell => cell.input === ''))
    const stale = kept.length > 0 && (reshaped || changed())
    return stale ? save(reason, failed.length + loose.length, found) : save('complete', 0, found)
  }
  if (!missing.size) return settle('unsupported', [])
  // Shared, array and data-table formulas need coverage beyond ordinary formula coordinates.
  if (inventory.some(({ result }) => result.unsupported)) return settle('unsupported', [...missing.values()])
  if (missing.size > READS) return settle('limit', [...missing.values()])
  const result = await calculate(access.recalc, session.snapshotPath, edits, missing)
  if (!result) return settle('unsupported', [...missing.values()])
  // the server's answer replaces what the editor calculated from a kept result
  for (const id of result.found.keys()) held.delete(id)
  return settle('unsupported', result.failed, [...result.found.values()])
}
