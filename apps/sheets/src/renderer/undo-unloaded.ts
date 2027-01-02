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

/** What the journal had for a cell before a write, or null if the grid had the cell: then the undo of Univer is right. */
type Found = JournalEntry | undefined | null

interface Before {
  sheet: string
  cells: ReadonlyMap<string, Found>
}

type Writes = Pick<CarriedUndoItem, 'redoMutations'>

/** By the params of a write, which its undo step holds too: what it found. */
const before = new WeakMap<object, Before>()

/** By the params of a row or column change: a write after it in the same step has the rows as they are then. */
const changes = new WeakMap<
  object,
  { sheet: string; op: Extract<StructuralJournalOp, { index: number }>; partial: boolean }
>()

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
  changes.set(params, {
    sheet,
    op,
    partial: changes.get(params)?.partial || !state.flags.preloadComplete,
  })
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
  const cells = targets(write, extent).map(([row, column]): [string, Found] => {
    const key = `${row}:${column}`
    const held =
      loaded &&
      row >= loaded.startRow &&
      row <= loaded.endRow &&
      column >= loaded.startColumn &&
      column <= loaded.endColumn
    return [key, held ? null : journaled?.get(key)]
  })
  before.set(params, { sheet, cells: new Map(cells) })
}

/** Whether a step wrote cells of the file that the grid lacked. */
export function wroteUnloaded(step: Writes): boolean {
  return step.redoMutations.some(({ params }) => {
    const write = before.get(params as object)
    return write && [...write.cells.values()].some((cell) => cell !== null)
  })
}

/** Rows or columns deleted before a full load that Undo brings back without their cells. */
export function restoredPreloadGaps(
  step: Writes,
): {
  sheet: string
  op: { readonly kind: 'remove-rows' | 'remove-cols'; readonly index: number; readonly count: number }
}[] {
  return step.redoMutations.flatMap(({ params }) => {
    const change = changes.get(params as object)
    if (!change || !change.partial) return []
    const kind = change.op.kind
    if (kind !== 'remove-rows' && kind !== 'remove-cols') return []
    return [{ sheet: change.sheet, op: { kind, index: change.op.index, count: change.op.count } }]
  })
}

/** Called after a step is undone. Gives the sheets whose grid shows blanks now. */
export function restoreUnloaded(state: LazyWorkbookState, step: Writes): Set<string> {
  // By sheet, where each cell was before the step, and what the first write of the step found there.
  const sheets = new Map<string, Map<string, Found>>()
  const ops = new Map<string, StructuralJournalOp[]>()
  for (const { params } of step.redoMutations) {
    const change = changes.get(params as object)
    if (change) ops.set(change.sheet, [...(ops.get(change.sheet) || []), change.op])
    const write = before.get(params as object)
    if (!write) continue
    const moved = ops.get(write.sheet) || []
    const first = sheets.get(write.sheet) || new Map<string, Found>()
    sheets.set(write.sheet, first)
    for (const [key, cell] of write.cells) {
      const [atRow, atColumn] = key.split(':').map(Number)
      const row = screenToFile(moved, 'row', atRow!)
      const column = screenToFile(moved, 'column', atColumn!)
      // The step itself can have put the row or column there.
      if (row === null || column === null || first.has(`${row}:${column}`)) continue
      first.set(`${row}:${column}`, cell && moved.length ? { ...cell, row, column } : cell)
    }
  }
  const blank = new Set<string>()
  for (const [sheet, first] of sheets) {
    const journaled = state.editJournal.cells.get(sheet) || new Map<string, JournalEntry>()
    for (const [key, cell] of first) {
      if (cell === null) continue
      blank.add(sheet)
      if (cell) journaled.set(key, cell)
      else journaled.delete(key)
    }
    if (journaled.size) state.editJournal.cells.set(sheet, journaled)
    else state.editJournal.cells.delete(sheet)
  }
  return blank
}
