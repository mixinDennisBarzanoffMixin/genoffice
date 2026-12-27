import type { WorkbookFile } from '../shared/desktop-api'
import type { StructuralJournalOp } from './edit-journal'
import { COORDINATE_SHIFTING_OPS } from './formula-cached-fallback'
import type { LazyWorkbookState } from './univer-state'
import { fileRangeToScreenRange, fileToScreen } from './view-transform'

/// Rows, columns or the sheet order changed under a save the workbook stayed
/// installed for: takes what the saved file says, as a reopen would (sheets,
/// defined names such as print areas). The visuals on screen have followed the
/// grid already.
export function takeSavedShape(
  state: LazyWorkbookState,
  file: WorkbookFile,
  reshaped: ReadonlyMap<string, readonly StructuralJournalOp[]>,
): void {
  // The hash stays the one the workbook was opened with: its unit is named after it.
  state.file = { ...file, sha256: state.file.sha256, visuals: state.file.visuals }
  for (const [sheetId, ops] of reshaped) {
    if (!ops.some((op) => COORDINATE_SHIFTING_OPS.has(op.kind))) continue
    shiftFileState(state, sheetId, ops)
    if (!state.flags.preloadComplete) {
      forgetLoaded(state, sheetId)
      continue
    }
    const sheet = file.sheets.find((candidate) => candidate.id === sheetId)
    if (!sheet) continue
    state.hiddenRowsCoveredThrough.set(sheetId, sheet.rowCount - 1)
    state.loadedRanges.set(sheetId, {
      startRow: 0,
      endRow: sheet.rowCount - 1,
      startColumn: 0,
      endColumn: sheet.columnCount - 1,
    })
  }
}

/// Only part of the sheet is in the grid: it is read again from the saved file,
/// and what was on screen still takes typing meanwhile.
function forgetLoaded(state: LazyWorkbookState, sheetId: string): void {
  const range = state.loadedRanges.get(sheetId)
  const { seen } = state.flags
  if (range && seen !== 'all') state.flags.seen = new Map(seen).set(sheetId, range)
  state.loadedRanges.delete(sheetId)
  state.hiddenRowsCoveredThrough.delete(sheetId)
}

type Cells<T> = Map<string, Map<string, T>>

function moveCells<T>(
  sheets: Cells<T>,
  sheetId: string,
  ops: readonly StructuralJournalOp[],
): void {
  const held = sheets.get(sheetId)
  if (!held) return
  const moved = [...held].flatMap(([key, value]): [string, T][] => {
    const [atRow, atColumn] = key.split(':').map(Number)
    const row = fileToScreen(ops, 'row', atRow!)
    const column = fileToScreen(ops, 'column', atColumn!)
    return row === null || column === null ? [] : [[`${row}:${column}`, value]]
  })
  sheets.set(sheetId, new Map(moved))
}

/// Moves what is kept in screen coordinates along with a row or column change,
/// as it is made: a later read records the new positions only.
export function shiftScreenState(
  state: LazyWorkbookState,
  sheetId: string,
  op: StructuralJournalOp,
): void {
  moveCells(state.cachedFormulaValues, sheetId, [op])
  moveCells(state.hyperlinkTargets, sheetId, [op])
  const hidden = state.hiddenFileRows.get(sheetId)
  if (!hidden) return
  const rows = [...hidden].map((row) => fileToScreen([op], 'row', row))
  state.hiddenFileRows.set(sheetId, new Set(rows.filter((row) => row !== null)))
}

/// Moves what is kept in the coordinates of the file as it was opened through row
/// and column changes a save has written while the workbook stayed installed: the
/// saved file's coordinates are the grid's. Formula text is rekeyed, not
/// rewritten, so this is for workbooks whose cells hold their formulas.
export function shiftFileState(
  state: LazyWorkbookState,
  sheetId: string,
  ops: readonly StructuralJournalOp[],
): void {
  const row = (index: number) => fileToScreen(ops, 'row', index)
  const column = (index: number) => fileToScreen(ops, 'column', index)
  moveCells(state.formulaText, sheetId, ops)
  const breaks = state.sheetPageBreaks.get(sheetId)
  if (breaks) {
    state.sheetPageBreaks.set(sheetId, {
      rowBreaks: breaks.rowBreaks.map(row).filter((at) => at !== null),
      colBreaks: breaks.colBreaks.map(column).filter((at) => at !== null),
    })
  }
  const filter = state.filterOrigins.get(sheetId)
  const range = filter && fileRangeToScreenRange(ops, filter.range)
  if (filter && range) state.filterOrigins.set(sheetId, { origin: filter.origin, range })
  else state.filterOrigins.delete(sheetId)
  const span = state.restoredFilterSpans.get(sheetId)
  const rows = span && fileRangeToScreenRange(ops, { ...span, startColumn: 0, endColumn: 0 })
  if (rows) {
    state.restoredFilterSpans.set(sheetId, { startRow: rows.startRow, endRow: rows.endRow })
  } else state.restoredFilterSpans.delete(sheetId)
  // Read again when next asked for.
  state.sharedFormulaGroups.delete(sheetId)
  state.measuredWrapRows.delete(sheetId)
  state.appliedRowKeys.delete(sheetId)
  state.frozenStripKeys.delete(sheetId)
  state.frozenRowStripKeys.delete(sheetId)
}
