import type { WorkbookFile } from '../shared/desktop-api'
import type { StructuralJournalOp } from './edit-journal'
import { COORDINATE_SHIFTING_OPS } from './formula-cached-fallback'
import type { LazyWorkbookState } from './univer-state'
import { fileRangeToScreenRange, fileToScreen } from './view-transform'

/// Rows, columns or sheets changed under a save the workbook stayed installed
/// for: takes the saved file's sheets, as a reopen would. The visuals on screen
/// have followed the grid already.
export function takeSavedShape(
  state: LazyWorkbookState,
  file: WorkbookFile,
  reshaped: ReadonlyMap<string, readonly StructuralJournalOp[]>,
): void {
  const ids = new Set(file.sheets.map((sheet) => sheet.id))
  state.file = {
    ...state.file,
    styles: file.styles,
    sheets: file.sheets,
    visuals: state.file.visuals.filter((visual) => ids.has(visual.sheetId)),
  }
  for (const [sheetId, ops] of reshaped) {
    if (!ops.some((op) => COORDINATE_SHIFTING_OPS.has(op.kind))) continue
    shiftFileState(state, sheetId, ops)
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

/// Moves what was read from the file as it was opened through row and column
/// changes that a save has written while the workbook stayed installed: the
/// saved file's coordinates are the grid's. Formula text is rekeyed, not
/// rewritten, so this is for workbooks whose cells hold their formulas.
export function shiftFileState(
  state: LazyWorkbookState,
  sheetId: string,
  ops: readonly StructuralJournalOp[],
): void {
  const row = (index: number) => fileToScreen(ops, 'row', index)
  const column = (index: number) => fileToScreen(ops, 'column', index)
  const cells = <T>(sheets: Map<string, Map<string, T>>): void => {
    const held = sheets.get(sheetId)
    if (!held) return
    const moved = [...held].flatMap(([key, value]): [string, T][] => {
      const [atRow, atColumn] = key.split(':').map(Number)
      const to = [row(atRow!), column(atColumn!)]
      return to[0] === null || to[1] === null ? [] : [[`${to[0]}:${to[1]}`, value]]
    })
    sheets.set(sheetId, new Map(moved))
  }
  cells(state.formulaText)
  cells(state.cachedFormulaValues)
  cells(state.hyperlinkTargets)
  const hidden = state.hiddenFileRows.get(sheetId)
  if (hidden) {
    state.hiddenFileRows.set(sheetId, new Set([...hidden].map(row).filter((at) => at !== null)))
  }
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
  const rows =
    span &&
    fileRangeToScreenRange(ops, { ...span, startColumn: 0, endColumn: 0 })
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
