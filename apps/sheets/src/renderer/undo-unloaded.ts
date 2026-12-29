/**
 * For the undo of a write Univer keeps what the grid had. That is nothing for the rows of
 * the file that are not loaded, and a save then wrote blanks over them. So the undo of such a
 * write puts the edit journal back as it was. Once a save may have written the cells, that no
 * longer gives the file its old values back, and the step is dropped.
 */
import type { IRange } from '@univerjs/core'

import type { JournalEntry, StructuralJournalOp } from './edit-journal'
import { shiftArea } from './shift-pending'
import type { CarriedUndoItem } from './undo-carry'
import { lazySheetScreenExtent, type LazyWorkbookState } from './univer-state'
import { screenToFile } from './view-transform'

/** A write of cells, of number formats, or the removal of these. */
interface Write {
  subUnitId: string
  cellValue?: Record<string, Record<string, unknown> | null>
  values?: Record<string, { ranges: IRange[] }>
  ranges?: IRange[]
}

interface Before {
  sheet: string
  entries: ReadonlyMap<string, JournalEntry | undefined>
}

type Writes = Pick<CarriedUndoItem, 'redoMutations'>

/** By the params of a write, which its undo step holds too: what the journal had for the cells the grid lacked. */
const before = new WeakMap<object, Before>()

/** By the params of a row or column change: a write after it in the same step has the rows as they are then. */
const changes = new WeakMap<object, { sheet: string; op: StructuralJournalOp }>()

/** By the sheet's loaded ranges: what the grid holds of it during the command that changed its rows or columns. */
const holding = new WeakMap<LazyWorkbookState['loadedRanges'], Map<string, IRange>>()

const span = (start: number, end: number) =>
  Array.from({ length: Math.max(end - start + 1, 0) }, (_, at) => start + at)

/** The cells of a write that are in the file, which has `rows` and `columns`. */
function targets(write: Write, { rows, columns }: { rows: number; columns: number }) {
  const ranges = [
    ...(write.ranges || []),
    ...Object.values(write.values || {}).flatMap((group) => group.ranges),
  ]
  const formatted = ranges.flatMap((range) => {
    const across = span(range.startColumn, Math.min(range.endColumn, columns - 1))
    return span(range.startRow, Math.min(range.endRow, rows - 1)).flatMap((row) =>
      across.map((column) => [row, column] as const),
    )
  })
  const written = Object.entries(write.cellValue || {}).flatMap(([row, cells]) =>
    Object.keys(cells || {}).map((column) => [Number(row), Number(column)] as const),
  )
  return [...formatted, ...written.filter(([row, column]) => row < rows && column < columns)]
}

/** Called before a row or column change makes the workbook forget what is loaded. */
export function rememberChange(
  state: LazyWorkbookState,
  params: object,
  sheet: string,
  op: Extract<StructuralJournalOp, { index: number }>,
): void {
  changes.set(params, { sheet, op })
  const held = holding.get(state.loadedRanges) || new Map<string, IRange>()
  const range = state.loadedRanges.get(sheet) || held.get(sheet)
  const moved =
    range &&
    shiftArea(range, {
      axis: op.kind.endsWith('cols') ? 'column' : 'row',
      index: op.index,
      count: op.count,
      removing: op.kind.startsWith('remove'),
    })
  if (!moved) return
  holding.set(state.loadedRanges, held.set(sheet, moved))
  // The command writes the formulas that refer to the moved cells before this runs.
  queueMicrotask(() => holding.delete(state.loadedRanges))
}

/** Called before the write is journaled. */
export function rememberUnloaded(state: LazyWorkbookState, params: object): void {
  // A redo writes the same cells again, and its undo brings back the same blanks.
  if (state.flags.preloadComplete || before.has(params)) return
  const write = params as Write
  const sheet = write.subUnitId
  const extent = lazySheetScreenExtent(state, sheet)
  if (!extent) return
  const loaded = state.loadedRanges.get(sheet) || holding.get(state.loadedRanges)?.get(sheet)
  const journaled = state.editJournal.cells.get(sheet)
  const lacking = targets(write, extent).filter(
    ([row, column]) =>
      !loaded ||
      row < loaded.startRow ||
      row > loaded.endRow ||
      column < loaded.startColumn ||
      column > loaded.endColumn,
  )
  if (lacking.length === 0) return
  const entries = new Map(
    lacking.map(([row, column]) => [`${row}:${column}`, journaled?.get(`${row}:${column}`)]),
  )
  before.set(params, { sheet, entries })
}

/** Whether a step wrote cells of the file that the grid lacked. */
export function wroteUnloaded(step: Writes): boolean {
  return step.redoMutations.some(({ params }) => before.has(params as object))
}

/** Called after a step is undone. Gives the sheets whose grid shows blanks now. */
export function restoreUnloaded(state: LazyWorkbookState, step: Writes): Set<string> {
  const kept = step.redoMutations.flatMap(({ params }, at) => {
    const found = before.get(params as object)
    if (!found) return []
    const ops = step.redoMutations.slice(0, at).flatMap((earlier) => {
      const change = changes.get(earlier.params as object)
      return change && change.sheet === found.sheet ? [change.op] : []
    })
    return [{ ...found, ops }]
  })
  // The first write of a cell saw what to go back to, so it comes last.
  for (const { sheet, entries, ops } of kept.reverse()) {
    const journaled = state.editJournal.cells.get(sheet) || new Map<string, JournalEntry>()
    for (const [key, entry] of entries) {
      const [atRow, atColumn] = key.split(':').map(Number)
      // Where the cell is without the rows and columns of the step, if it is there at all.
      const row = screenToFile(ops, 'row', atRow!)
      const column = screenToFile(ops, 'column', atColumn!)
      if (row === null || column === null) continue
      if (entry) journaled.set(`${row}:${column}`, ops.length ? { ...entry, row, column } : entry)
      else journaled.delete(`${row}:${column}`)
    }
    if (journaled.size) state.editJournal.cells.set(sheet, journaled)
    else state.editJournal.cells.delete(sheet)
  }
  return new Set(kept.map(({ sheet }) => sheet))
}
