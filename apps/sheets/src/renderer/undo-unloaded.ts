/**
 * For the undo of a write Univer keeps what the grid had. That is nothing for the rows of
 * the file that are not loaded, and a save then wrote blanks over them. So the undo of such a
 * write puts the edit journal back as it was. Once a save may have written the cells, that no
 * longer gives the file its old values back, and the step is dropped.
 */
import type { IRange } from '@univerjs/core'

import type { JournalEntry } from './edit-journal'
import type { CarriedUndoItem } from './undo-carry'
import { lazySheetScreenExtent, type LazyWorkbookState } from './univer-state'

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

/** Called before the write is journaled. */
export function rememberUnloaded(state: LazyWorkbookState, params: object): void {
  // A redo writes the same cells again, and its undo brings back the same blanks.
  if (state.flags.preloadComplete || before.has(params)) return
  const write = params as Write
  const sheet = write.subUnitId
  const extent = lazySheetScreenExtent(state, sheet)
  if (!extent) return
  const loaded = state.loadedRanges.get(sheet)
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
  const kept = step.redoMutations.flatMap(({ params }) => before.get(params as object) || [])
  // The first write of a cell saw what to go back to, so it comes last.
  for (const { sheet, entries } of kept.reverse()) {
    const journaled = state.editJournal.cells.get(sheet)
    if (!journaled) continue
    for (const [key, entry] of entries) {
      if (entry) journaled.set(key, entry)
      else journaled.delete(key)
    }
    if (journaled.size === 0) state.editJournal.cells.delete(sheet)
  }
  return new Set(kept.map(({ sheet }) => sheet))
}
