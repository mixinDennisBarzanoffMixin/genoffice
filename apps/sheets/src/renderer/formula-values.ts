/**
 * Read back the values of formulas a batch just wrote.
 *
 * A formula's *text* lands synchronously, but the engine computes its result
 * asynchronously. An external caller that reads immediately therefore sees
 * `value: null` for a formula it just wrote correctly, and `apply_sheet_ops`
 * returning "ok" while `read_sheet` shows nothing is indistinguishable from a
 * silent failure — an agent can conclude the edit did not take.
 *
 * In-app callers never meet this: the user watches the cell fill in. So the
 * MCP path closes the gap here, polling the addressed cells until the engine has
 * written their values and reporting them alongside the apply result. Polling
 * (rather than waiting on the engine's calculationEnd event) keeps it precise:
 * a batch of plain values triggers no recalculation at all, and must not hold
 * the response for a timeout that will never be met.
 */
import { formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import type { CellState } from '@genoffice/xlsx-gateway/domain/workbook.types'
import type { ActiveWorkbook } from './univer-state'
import { engineResultKeepsCache, EXCEL_ERROR_LITERALS, modelCellValue } from './univer-sync'

/** one `set_formula` target extracted from a batch */
export interface FormulaTarget {
  readonly sheetId: string
  readonly address: string
}

/** a resolved formula cell, as reported back to the caller */
export interface FormulaValue {
  readonly sheetId: string
  readonly address: string
  readonly value: unknown
  readonly formula?: string
}

/**
 * The cells a batch is expected to leave holding a computed value: the
 * `set_formula` ops. Plain `set_cell` writes are readable immediately and need
 * no wait; conditional-format and data-validation formulas are rules, not cell
 * values, and are skipped.
 */
export function formulaTargetsFromOps(ops: readonly unknown[]): FormulaTarget[] {
  const targets: FormulaTarget[] = []
  const seen = new Set<string>()
  for (const raw of ops) {
    if (!raw || typeof raw !== 'object') continue
    const op = raw as { op?: unknown; sheetId?: unknown; address?: unknown; formula?: unknown }
    if (op.op !== 'set_formula') continue
    if (typeof op.sheetId !== 'string' || typeof op.address !== 'string') continue
    if (typeof op.formula !== 'string' || !op.formula.startsWith('=')) continue
    const key = `${op.sheetId}!${op.address}`
    if (seen.has(key)) continue
    seen.add(key)
    targets.push({ sheetId: op.sheetId, address: op.address })
  }
  return targets
}

/**
 * How long to keep polling. A formula over a few hundred cells settles in
 * milliseconds; the budget exists for a large workbook's first full pass. On
 * expiry the targets that never resolved are simply omitted — a partially
 * computed batch is still a successful write.
 */
const VALUE_TIMEOUT_MS = 4_000
const VALUE_POLL_MS = 25

/**
 * Poll `read` until every target reports a value (or the budget runs out), then
 * return what resolved. `read` takes one sheet's addresses because the readers
 * are per-worksheet; targets are grouped accordingly.
 */
export async function awaitFormulaValues(
  targets: readonly FormulaTarget[],
  read: (addresses: readonly string[], sheetId: string) => Record<string, CellState>,
): Promise<FormulaValue[]> {
  if (targets.length === 0) return []
  const bySheet = new Map<string, string[]>()
  for (const t of targets) {
    const list = bySheet.get(t.sheetId)
    if (list) list.push(t.address)
    else bySheet.set(t.sheetId, [t.address])
  }

  const resolved = new Map<string, FormulaValue>()
  const deadline = Date.now() + VALUE_TIMEOUT_MS
  for (;;) {
    for (const [sheetId, addresses] of bySheet) {
      let cells: Record<string, CellState>
      try {
        cells = read(addresses, sheetId)
      } catch {
        // a sheet removed by this very batch is not an error to report here
        continue
      }
      for (const address of addresses) {
        const key = `${sheetId}!${address}`
        if (resolved.has(key)) continue
        const cell = cells[address]
        // null means the engine has not written a result yet; '' or an error
        // string are real outcomes and count as settled.
        if (!cell || cell.value === null) continue
        const value = modelCellValue(cell)
        if (value === null) continue
        resolved.set(key, {
          sheetId,
          address,
          value,
          ...(cell.formula === undefined ? {} : { formula: cell.formula }),
        })
      }
    }
    if (resolved.size === targets.length || Date.now() >= deadline) break
    await new Promise((resolve) => setTimeout(resolve, VALUE_POLL_MS))
  }
  return [...resolved.values()]
}

/** the cached-value shape the save pipeline accepts for one formula cell */
export interface CachedFormulaValue {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly value: string | number | boolean | { error: string } | null
}

/**
 * What the grid's engine holds for every formula cell it calculates, for a save
 * to store: the server's engine does not know every function the grid does. Only
 * for a fully loaded workbook. A cell installed from the file's stored result has
 * no formula here, and the save asks the server about it and what reads it. A cell this engine
 * could not compute either (`#NAME?`, or the file's cached result shown over its
 * error) is left out, so the save reports it instead of storing it.
 */
export function engineFormulaValues(
  workbook: ActiveWorkbook,
  read: (addresses: string[], sheetId: string) => Record<string, CellState>,
): CachedFormulaValue[] {
  return workbook.getSheets().flatMap((sheet) => {
    const cells: { address: string; row: number; column: number; formula?: string }[] = []
    // the model, not a range's formulas: a shared formula's followers carry only `si`
    sheet
      .getSheet()
      .getCellMatrix()
      .forValue((row, column, cell) => {
        if (cell?.f || cell?.si) {
          cells.push({ address: formatAddress(row, column), row, column, formula: cell.f ?? '' })
        }
      })
    if (cells.length === 0) return []
    const sheetId = sheet.getSheetId()
    const live = read(
      cells.map((at) => at.address),
      sheetId,
    )
    return cells.flatMap((at) => {
      const cell = live[at.address]
      // the model value, not the rendered text; a withheld cell answers without one
      const value = cell?.rawValue
      if (value === undefined || value === null) return []
      if (isErrorResult(value) && cell?.value !== value) return []
      if (engineResultKeepsCache(String(value), at.formula)) return []
      if (typeof value === 'number' && !Number.isFinite(value)) return []
      // the save request refuses a longer string, and with it the whole save
      if (typeof value === 'string' && value.length > 10_000) return []
      return [
        {
          sheetId,
          row: at.row,
          column: at.column,
          value: isErrorResult(value) ? { error: value } : value,
        },
      ]
    })
  })
}

/**
 * `A1` -> zero-based row/column, matching the save path's coordinates.
 *
 * Exported because a reader that has to ask the redaction index about a cell
 * only has its address, and a second parser would be a second set of edges.
 */
export function parseAddressParts(address: string): { row: number; column: number } | null {
  const match = /^([A-Z]+)(\d+)$/.exec(address.toUpperCase())
  if (!match) return null
  const letters = match[1]!
  const digits = match[2]!
  let column = 0
  for (const ch of letters) column = column * 26 + (ch.charCodeAt(0) - 64)
  return { row: Number(digits) - 1, column: column - 1 }
}

/** true when the value a formula produced is an Excel error, not a literal */
export function isErrorResult(value: unknown): value is string {
  return typeof value === 'string' && EXCEL_ERROR_LITERALS.has(value)
}
