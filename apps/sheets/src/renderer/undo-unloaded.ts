/**
 * For the undo of a write Univer keeps what the grid had. That is nothing for the rows of
 * the file that are not loaded, and a save then wrote blanks over them. So the undo of such a
 * write puts the edit journal back as it was. Once a save wrote the cells, that no longer
 * gives the file its old values back, and the step is dropped.
 */
import type { JournalEntry } from './edit-journal'
import type { CarriedUndoItem } from './undo-carry'
import { lazySheetScreenExtent, type LazyWorkbookState } from './univer-state'

interface Write {
  subUnitId: string
  cellValue?: Record<string, Record<string, unknown> | null>
}

type Writes = Pick<CarriedUndoItem, 'redoMutations'>

/** By the params of a write, which its undo step holds too: what the journal had for the cells the grid lacked. */
const before = new WeakMap<object, ReadonlyMap<string, JournalEntry | undefined>>()

const keys = (write: object) =>
  Object.entries((write as Write).cellValue || {}).flatMap(([row, cells]) =>
    Object.keys(cells || {}).map((column) => `${row}:${column}`),
  )

/** Called before the write is journaled. */
export function rememberUnloaded(state: LazyWorkbookState, write: object): void {
  // A redo writes the same cells again, and its undo brings back the same blanks.
  if (state.flags.preloadComplete || before.has(write)) return
  const { subUnitId } = write as Write
  const extent = lazySheetScreenExtent(state, subUnitId)
  if (!extent) return
  const loaded = state.loadedRanges.get(subUnitId)
  const journaled = state.editJournal.cells.get(subUnitId)
  const lacking = keys(write).filter((key) => {
    const [row = 0, column = 0] = key.split(':').map(Number)
    if (row >= extent.rows || column >= extent.columns) return false
    return (
      !loaded ||
      row < loaded.startRow ||
      row > loaded.endRow ||
      column < loaded.startColumn ||
      column > loaded.endColumn
    )
  })
  if (lacking.length > 0)
    before.set(write, new Map(lacking.map((key) => [key, journaled?.get(key)])))
}

/** Whether a step wrote cells of the file that the grid lacked. */
export function wroteUnloaded(step: Writes): boolean {
  return step.redoMutations.some(({ params }) => before.has(params as object))
}

/** Called after the undo of a write is journaled. Gives whether the grid shows blanks now. */
export function restoreUnloaded(state: LazyWorkbookState, step: Writes, undo: object): boolean {
  const { subUnitId } = undo as Write
  const kept = step.redoMutations.flatMap(({ params }) => {
    const entries = before.get(params as object)
    return entries && (params as Write).subUnitId === subUnitId ? [entries] : []
  })
  const journaled = state.editJournal.cells.get(subUnitId)
  if (!journaled || kept.length === 0) return false
  for (const key of keys(undo)) {
    // The first write of a cell saw what to go back to.
    const entries = kept.find((found) => found.has(key))
    if (!entries) continue
    const entry = entries.get(key)
    if (entry) journaled.set(key, entry)
    else journaled.delete(key)
  }
  if (journaled.size === 0) state.editJournal.cells.delete(subUnitId)
  return true
}
