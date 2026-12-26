import { DeviceInputEventType } from '@univerjs/engine-render'
import { KeyCode } from '@univerjs/ui'
import { untilCellDone } from './cell-done'
import {
  carryLateJournalCells,
  journalSize,
  toSaveSheetOps,
  type EditJournal,
  type JournalCellSnapshot,
} from './edit-journal'
import { COORDINATE_SHIFTING_OPS } from './formula-cached-fallback'
import type { SaveContext } from './save-actions'
import { getScrollAnchor } from './univer-sync'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'
import type { WorkbookFile, WorkbookSaveRequest } from '../shared/desktop-api'

export interface ViewRestore {
  /** By name: a sheet added this session gets its id from the saved file. */
  readonly sheetName: string
  readonly row: number
  readonly column: number
  readonly viewRow: number
  readonly viewColumn: number
}

/**
 * Whether the installed grid already is what a stored save wrote, so that
 * reinstalling it, which drops whatever is typed meanwhile, can be skipped.
 * `written` is the request's cells, row and column changes and sheet changes;
 * `total` counts everything it wrote.
 */
export function keepsOpen(
  state: LazyWorkbookState,
  snapshot: JournalCellSnapshot,
  written: {
    cells: number
    total: number
    structuralOps: WorkbookSaveRequest['structuralOps']
    sheetOps: WorkbookSaveRequest['sheetOps']
  },
): boolean {
  const { structuralOps, sheetOps } = written
  if (written.total !== written.cells + structuralOps.length + sheetOps.length) return false
  if (structuralOps.length === 0 && sheetOps.length === 0) return true
  // The saved file numbers new sheets itself; the grid's ids would not match.
  if (sheetOps.some((op) => op.kind === 'add-sheet' || op.kind === 'duplicate-sheet')) return false
  // Changed again during the save: the second pass saves that first.
  if (JSON.stringify(toSaveSheetOps(state.editJournal)) !== snapshot.sheetOps) return false
  // Formula references follow moved cells only where the grid holds the formulas.
  const moved = structuralOps.some((op) => COORDINATE_SHIFTING_OPS.has(op.kind))
  if ((moved || sheetOps.length > 0) && !state.formulaMode) return false
  // A grid that still takes rows or merges from the file would apply the saved
  // layout again, over what was changed since.
  return (
    state.flags.preloadComplete &&
    state.file.sheets.every((sheet) => state.mergedSheets.has(sheet.id))
  )
}

/** Where the user is now, for the reinstall to go back to. */
export function currentView(ctx: SaveContext): ViewRestore | null {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()
  if (!workbook || !sheet) return null
  // A whole-column selection survives a row deletion with its old endRow,
  // and building its FRange then throws "Range is out of bounds" — the
  // view stash is cosmetic and must never block the save.
  const range = (() => {
    try {
      return workbook.getActiveRange()
    } catch {
      return null
    }
  })()
  // Capture the scroll anchor, not getVisibleRange: scrollToCell feeds the
  // same sheetViewStartRow/Column channel, so the restore round-trips
  // exactly — including RTL sheets (see getScrollAnchor). Fall back to the
  // selection cell while no scroll render controller exists yet.
  const anchor = getScrollAnchor(workbook, sheet)
  const row = range?.getRow() ?? 0
  const column = range?.getColumn() ?? 0
  return {
    sheetName: sheet.getSheetName(),
    row,
    column,
    viewRow: anchor?.row ?? row,
    viewColumn: anchor?.column ?? column,
  }
}

/**
 * A post-save reinstall puts the cursor back before anything else runs: keys
 * typed while it was busy arrive next, and go to the selected cell. Returns the
 * sheet, if it is still there.
 */
export function restoreSelection(runtime: UniverRuntime, view: ViewRestore | null) {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const sheet = view ? workbook?.getSheetByName(view.sheetName) : null
  if (!view || !workbook || !sheet) return null
  workbook.setActiveSheet(sheet)
  sheet.getRange(view.row, view.column, 1, 1).activate()
  return sheet
}

/**
 * Whether an edit refused because its cell has not streamed in again is typing
 * into a workbook a save has just reinstalled. What is typed replaces a cell the
 * user has already seen, and refusing it drops keystrokes. F2 and double-click
 * edit the content, so they still wait for it.
 */
export function typedAfterSave(
  state: LazyWorkbookState,
  event: { eventType: DeviceInputEventType; keycode?: KeyCode },
): boolean {
  return (
    state.flags.reopened === true &&
    event.eventType === DeviceInputEventType.Keyboard &&
    event.keycode !== KeyCode.F2
  )
}

/** The sheets of the installed grid by id, to find them again in a reinstalled one. */
function sheetNames(ctx: SaveContext): Map<string, string> {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  if (!workbook) return new Map()
  return new Map(workbook.getSheets().map((sheet) => [sheet.getSheetId(), sheet.getSheetName()]))
}

/**
 * Reinstalls the saved workbook without losing what is being typed: the open
 * cell is finished first, the view is the one the user has by then, and cells
 * edited while the save was in flight, which were not in the request, stay
 * pending in the new session (range installs overlay the journal).
 */
export async function reopenCarryingLateEdits(
  ctx: SaveContext,
  state: LazyWorkbookState,
  cellsAtSave: JournalCellSnapshot,
  file: WorkbookFile,
): Promise<boolean> {
  await untilCellDone(ctx.univerRef.current, () => ctx.lazyWorkbookRef.current === state)
  if (ctx.lazyWorkbookRef.current !== state) return true
  ctx.stashViewRestore(currentView(ctx))
  const names = sheetNames(ctx)
  if ((await ctx.openLazyWorkbook(file, { reason: 'saved' })) === false) return false
  const next = ctx.lazyWorkbookRef.current
  if (!next || next === state) return true
  if (carryLate(state.editJournal, cellsAtSave, next, names) > 0) {
    ctx.setPendingEdits?.(journalSize(next.editJournal))
  }
  return true
}

function carryLate(
  journal: EditJournal,
  snapshot: JournalCellSnapshot,
  next: LazyWorkbookState,
  names: ReadonlyMap<string, string>,
): number {
  return carryLateJournalCells(journal, snapshot, next.editJournal, (sheetId) => {
    if (!journal.sheets.added.has(sheetId)) return sheetId
    return next.file.sheets.find((sheet) => sheet.name === names.get(sheetId))?.id
  })
}
