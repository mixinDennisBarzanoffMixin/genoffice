import { input } from '../shared/recalc-input'
import { containsUnresolvedNames, parseFormulaReferences, unquote } from '../shared/formula-references'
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
type Formula = { sheet: string; row: number; column: number; formula: string }

/**
 * The formulas to ask the server about: those the editor sent no value for, and
 * those that read one of them, since the editor calculated these from a result
 * it kept from the file. Stops once there are more than the server can answer.
 */
function unsettled(formulas: ReadonlyMap<string, Formula>, held: ReadonlyMap<string, unknown>) {
  const asked = new Map([...formulas].filter(([id]) => !held.has(id)))
  // names and computed addresses may point anywhere
  const rest = new Map([...formulas].filter(([id]) => held.has(id)).map(([id, cell]) => [id, {
    cell,
    anywhere: containsUnresolvedNames(cell.formula) || /(?:INDIRECT|OFFSET)\s*\(/i.test(cell.formula),
    references: parseFormulaReferences(cell.formula),
  }]))
  // a Map is walked in the order of insertion, so the cells added here are walked too
  for (const source of asked.values()) {
    if (asked.size > READS) break
    for (const [id, { cell, anywhere, references }] of rest) {
      const reads = anywhere || references.some(({ qualifier, token }) =>
        (qualifier === undefined ? cell.sheet : unquote(qualifier)).toLowerCase() === source.sheet.toLowerCase() &&
        (token.startRow === null || token.endRow === null || (source.row >= token.startRow && source.row <= token.endRow)) &&
        (token.startColumn === null || token.endColumn === null || (source.column >= token.startColumn && source.column <= token.endColumn)))
      if (!reads) continue
      rest.delete(id)
      asked.set(id, cell)
    }
  }
  return asked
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
      formulas.set(key(sheet, cell.row, cell.column), { sheet, row: cell.row, column: cell.column, formula: cell.formula })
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
  if (size > 10_000) return save('limit', missing.size)
  // Shared, array and data-table formulas need coverage beyond ordinary formula coordinates.
  if (inventory.some(({ result }) => result.unsupported)) return save('unsupported', missing.size)
  if (missing.size > READS) return save('limit', missing.size)
  // A workbook the engine cannot recalculate is still saved: its cached values stay and the person is told.
  const answer = await access.recalc({
    path: session.snapshotPath, edits,
    reads: [...missing.values()].map(cell => ({ sheet: cell.sheet, range: { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column } })),
  }).catch((error: unknown) => {
    console.warn('Formula values were not refreshed', error)
    return null
  })
  if (answer === null) return save('unsupported', missing.size)
  const result = recalculated.parse(answer)
  const seen = new Set<string>()
  const found: Value[] = []
  let count = 0
  for (const cell of result.cells) {
    const id = key(cell.sheet, cell.row, cell.column)
    const formula = missing.get(id)
    if (!formula || seen.has(id)) throw new Error('Formula result coordinates mismatch')
    seen.add(id)
    const locale = formula.formula.split('"').some((text, index) => index % 2 === 0 && /(?:^|[^A-Z0-9_.])(?:NUMBERSTRING|DOLLAR)\s*\(/.test(text.toUpperCase()))
    if (!cell.isFormula || cell.value === null || cell.reason !== null || (cell.isError && (cell.formatted === '#NAME?' || cell.formatted === '#ERROR!')) || locale) { count++; continue }
    // the server's answer replaces what the editor calculated from a kept result
    held.delete(id)
    found.push({ sheet: cell.sheet, row: cell.row, column: cell.column, value: cell.value.kind === 'error' ? { error: cell.value.value } : cell.value.value })
  }
  if (seen.size !== missing.size) throw new Error('Formula result coordinates missing')
  return save(count ? 'unsupported' : 'complete', count, found)
}
