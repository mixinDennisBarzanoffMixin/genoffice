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

/** The formulas in `all` that a reference takes in; one cell is looked up, so a long chain of formulas stays linear. */
function within(all: ReadonlyMap<string, Formula>, place: (cell: Cell) => string, sheet: string, reference: Reference) {
  const { startRow: row, endRow, startColumn: column, endColumn } = reference.token
  if (row === null || column === null || row !== endRow || column !== endColumn)
    return [...all.values()].filter(cell => covers(sheet, reference, cell))
  const found = all.get(place({ sheet: reference.qualifier === undefined ? sheet : unquote(reference.qualifier), row, column }))
  return found ? [found] : []
}

/**
 * Whether the file's result of one of `failed` may be out of date: it, or a
 * formula it reads, was written or reads a written cell. A spilled formula also
 * reads its own area, where a written cell turns its result into #SPILL!.
 */
function outdated(formulas: Iterable<Formula>, written: readonly Cell[], failed: readonly Formula[]) {
  if (!written.length) return false
  const place = (cell: Cell) => key(cell.sheet.toLowerCase(), cell.row, cell.column)
  const all = new Map([...formulas].map(cell => [place(cell), cell]))
  const changed = new Set(written.map(place))
  // a Map is walked in the order of insertion, so the cells added here are walked too
  const read = new Map(failed.map(cell => [place(cell), cell]))
  for (const [id, cell] of read) {
    if (changed.has(id) || anywhere(cell.formula)) return true
    for (const reference of [cell.formula, cell.spill === undefined ? '' : cell.spill].flatMap(parseFormulaReferences)) {
      if (written.some(source => covers(cell.sheet, reference, source))) return true
      for (const next of within(all, place, cell.sheet, reference)) read.set(place(next), next)
    }
  }
  return false
}

/**
 * The results a save stores, over the complete formula inventory of the
 * snapshot: the editor's own where it has them, the server's for the rest.
 */
export async function refresh(
  access: ReturnType<XlsxSidecarClient['forSave']>,
  session: { snapshotPath: string; sheetNames: ReadonlyMap<string, string> },
  request: WorkbookSaveRequest,
  meanwhile: () => Promise<unknown>,
): Promise<{ values: Cache[]; status: Status }> {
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
  if (request.sheetOps.length || request.structuralOps.length) return partial('structure')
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
  const save = (reason: Status['reason'], count = 0, found: Value[] = []) => {
    const values = new Map<string, Cache['cells']>()
    for (const { sheet, ...cell } of [...held.values(), ...found]) {
      let list = values.get(sheet)
      if (!list) { list = []; values.set(sheet, list) }
      list.push(cell)
    }
    return {
      values: [...values].map(([sheetName, cells]) => ({ sheetName, cells })),
      status: { kind: reason === 'complete' ? 'refreshed' as const : 'not_refreshed' as const, reason, count },
    }
  }
  const formulas = new Map<string, Formula>()
  for (const { sheet, result } of inventory) {
    if (!result.indexingComplete || result.truncated) return save('inventory')
    for (const cell of result.cells) {
      if (cell.formula === undefined) throw new Error('Formula inventory omitted formula')
      formulas.set(key(sheet, cell.row, cell.column), { sheet, row: cell.row, column: cell.column, formula: cell.formula, spill: cell.arrayRef })
    }
  }
  const edits: { sheet: string; row: number; column: number; input: string }[] = []
  const edit = (sheet: string, row: number, column: number, value: string | number | boolean | null, formula?: string) => {
    edits.push({ sheet, row, column, input: input(value, formula) })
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
  if (!missing.size) return save('complete')
  // too large a fill is not listed cell by cell, so nothing is known to be untouched
  if (size > 10_000) return save('limit', missing.size)
  // these can change results without writing a cell that a formula names
  const reshaped = request.definedNamesState !== null || request.externalLinkOps !== null || [
    request.filterStates, request.tableAdditions, request.tableEdits, request.pivotAdditions, request.pivotRefreshUpdates,
  ].some(changes => changes !== undefined && changes.length > 0)
  // What was not calculated keeps the file's result, which only a change it reads makes wrong. A result the editor
  // sent is stored as shown, so it is wrong only through one of those.
  const settle = (reason: Status['reason'], failed: Formula[], found: Value[] = []) => {
    const followers = inventory.flatMap(({ sheet, result }) =>
      indexedFormulas([], new SharedFormulaLookup(result.sharedGroups)).map(cell => ({ sheet, ...cell })))
    const kept = failed.filter(cell => !held.has(key(cell.sheet, cell.row, cell.column)))
    const stale = kept.length > 0 && (reshaped || outdated([...followers, ...formulas.values()], edits, kept))
    return stale ? save(reason, failed.length, found) : save('complete', 0, found)
  }
  // Shared, array and data-table formulas need coverage beyond ordinary formula coordinates.
  if (inventory.some(({ result }) => result.unsupported)) return settle('unsupported', [...missing.values()])
  if (missing.size > READS) return settle('limit', [...missing.values()])
  // A workbook the engine cannot recalculate is still saved: its cached values stay and the person is told.
  const answer = await access.recalc({
    path: session.snapshotPath, edits,
    reads: [...missing.values()].map(cell => ({ sheet: cell.sheet, range: { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column } })),
  }).catch((error: unknown) => {
    console.warn('Formula values were not refreshed', error)
    return null
  })
  if (answer === null) return settle('unsupported', [...missing.values()])
  const result = recalculated.parse(answer)
  const seen = new Set<string>()
  const found: Value[] = []
  const failed: Formula[] = []
  for (const cell of result.cells) {
    const id = key(cell.sheet, cell.row, cell.column)
    const formula = missing.get(id)
    if (!formula || seen.has(id)) throw new Error('Formula result coordinates mismatch')
    seen.add(id)
    const locale = formula.formula.split('"').some((text, index) => index % 2 === 0 && /(?:^|[^A-Z0-9_.])(?:NUMBERSTRING|DOLLAR)\s*\(/.test(text.toUpperCase()))
    if (!cell.isFormula || cell.value === null || cell.reason !== null || (cell.isError && (cell.formatted === '#NAME?' || cell.formatted === '#ERROR!')) || locale) { failed.push(formula); continue }
    // the server's answer replaces what the editor calculated from a kept result
    held.delete(id)
    found.push({ sheet: cell.sheet, row: cell.row, column: cell.column, value: cell.value.kind === 'error' ? { error: cell.value.value } : cell.value.value })
  }
  if (seen.size !== missing.size) throw new Error('Formula result coordinates missing')
  return settle('unsupported', failed, found)
}
