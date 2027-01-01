import { DeviceInputEventType } from '@univerjs/engine-render'
import { KeyCode } from '@univerjs/ui'
import { untilCellDone } from './cell-done'
import { untilTyped } from './typed-before-load'
import {
  carryLateJournalCells,
  journalSize,
  toSaveSheetOps,
  type EditJournal,
  type JournalCellSnapshot,
  type StructuralJournalOp,
} from './edit-journal'
import { COORDINATE_SHIFTING_OPS } from './formula-cached-fallback'
import { growGridTo } from './grid-growth'
import { queriesStore } from './queries-store'
import { movedAnchors } from './saved-address'
import { forgetFileTableNames } from './table-design'
import { dropClosureUndo, dropUndo } from './undo-carry'
import { rebaseJournal, rekeyWritten, type SentSnapshot } from './saved-journal'
import type { SaveContext } from './save-actions'
import { getScrollAnchor } from './univer-sync'
import { journalSuppression, type LazyWorkbookState, type UniverRuntime } from './univer-state'
import type { WorkbookFile, WorkbookSaveRequest } from '../shared/desktop-api'
import type { SheetRedactionState } from '@genoffice/xlsx-gateway/gateway/xlsx-redaction'
import type { IRange } from '@univerjs/core'

export interface ViewRestore {
  /** By name: a sheet added this session gets its id from the saved file. */
  readonly sheetName: string
  readonly row: number
  readonly column: number
  readonly viewRow: number
  readonly viewColumn: number
}

const REINSTALLING_SHEET_OPS: ReadonlySet<string> = new Set([
  'add-sheet',
  'duplicate-sheet',
  'remove-sheet',
  'rename-sheet',
])

function holdsFileRanges(
  state: LazyWorkbookState,
  redactions: readonly SheetRedactionState[] | null | undefined,
): boolean {
  return (
    state.pivotDefinitions.size > 0 || redactions?.some((sheet) => sheet.marks.length > 0) === true
  )
}

/** Whether the tabs moved again after the order a save sent was read. */
export function movedTabs(
  ctx: SaveContext,
  state: LazyWorkbookState,
  sent: readonly string[],
): boolean {
  if (!state.editJournal.sheets.orderDirty) return false
  const tabs = ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getSheets()
  const now = tabs ? tabs.map((sheet) => sheet.getSheetId()) : []
  return now.join('\0') !== sent.join('\0')
}

type Written = {
  cells: number
  total: number
  structuralOps: WorkbookSaveRequest['structuralOps']
  sheetOps: WorkbookSaveRequest['sheetOps']
}

/**
 * Whether a save wrote nothing the grid does not already show as the file has
 * it: cells, row and column changes and sheet changes that need no reinstall.
 * New sheets are numbered by the saved file, a removed one has pending settings
 * and caches all over, and a renamed one is named in chart ranges, links and
 * redaction marks.
 */
export function gridHolds(written: Written): boolean {
  return (
    written.total === written.cells + written.structuralOps.length + written.sheetOps.length &&
    !written.sheetOps.some((op) => REINSTALLING_SHEET_OPS.has(op.kind))
  )
}

/**
 * Rows or sheets changed, undone included, while a stored save ran: a reinstall
 * would drop that. The grid stays and takes the saved file's session, the
 * journal keeps what the file lacks, and the caller saves once more.
 */
export function takeLate(
  ctx: SaveContext,
  state: LazyWorkbookState,
  sent: { snapshot: SentSnapshot; order: readonly string[] },
  file: WorkbookFile,
): void {
  const before = state.file
  const moved = movedTabs(ctx, state, sent.order)
  // Anchors the write took out of a drawing move the ones after them.
  const anchor = movedAnchors(sent.snapshot)
  const visuals = state.file.visuals.flatMap((visual) => {
    const next = anchor(visual)
    return next ? [next] : []
  })
  forgetFileTableNames(state)
  const drawn = rebaseJournal(state.editJournal, sent.snapshot, before, file, moved)
  ctx.rekeyRedactions?.((marks) => rekeyWritten(marks, state.editJournal, sent.snapshot, before))
  ctx.adoptSavedSession(file, sent.snapshot.structuralOps)
  // With what the write added: until a reinstall the grid shows it, and it can be changed again.
  state.file.visuals = [...visuals, ...drawn]
  ctx.setPendingEdits?.(journalSize(state.editJournal))
  // The file no longer has a removed sheet's cells, so no step may bring it
  // back, also when the save that follows fails and the grid stays.
  const { added, removed } = sent.snapshot.sheets
  if ([...removed].some((sheetId) => !added.has(sheetId))) dropUndo(ctx.univerRef.current)
  // Picture and chart steps restore the journal as it was before the write:
  // after it they would leave a picture in the cell and bring its drawing back.
  else if (sent.snapshot.drawings) dropClosureUndo(ctx.univerRef.current)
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
  written: Written & { redactions: readonly SheetRedactionState[] | null | undefined },
): boolean {
  const { structuralOps, sheetOps } = written
  if (state.flags.reinstall || !gridHolds(written)) return false
  if (structuralOps.length === 0 && sheetOps.length === 0) return true
  // Changed again during the save: the second pass saves that first.
  if (JSON.stringify(toSaveSheetOps(state.editJournal)) !== snapshot.sheetOps) return false
  // Formula references follow moved cells only where the grid holds the formulas.
  const moved = structuralOps.some((op) => COORDINATE_SHIFTING_OPS.has(op.kind))
  if ((moved || sheetOps.length > 0) && !state.formulaMode) return false
  // Kept in file coordinates and not moved here.
  if (moved && holdsFileRanges(state, written.redactions)) return false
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
  // The reinstalled grid is as large as the file needs; the one typed into may
  // have been scrolled further.
  growGridTo(runtime, sheet, view.row + 1, view.column + 1)
  // Putting the cursor back is not a click: a selected chart stays selected.
  const suppressed = journalSuppression.active
  journalSuppression.active = true
  try {
    sheet.getRange(view.row, view.column, 1, 1).activate()
  } finally {
    journalSuppression.active = suppressed
  }
  return sheet
}

/** What a reinstall after a save may treat as already on screen. */
export function seenBeforeSave(
  previous: LazyWorkbookState | null,
  reason: string | undefined,
): LazyWorkbookState['flags']['seen'] {
  if (reason !== 'saved' || !previous) return undefined
  return previous.flags.preloadComplete ? 'all' : new Map(previous.loadedRanges)
}

/**
 * Whether an edit refused because its cell has not streamed in again is typing
 * over a cell the user has seen: a save has just reinstalled the workbook, and
 * refusing it drops keystrokes. F2 and double-click edit the content, so they
 * still wait for it.
 */
export function typedAfterSave(
  state: LazyWorkbookState,
  sheetId: string,
  event: { row: number; column: number; eventType: DeviceInputEventType; keycode?: KeyCode },
): boolean {
  const { seen } = state.flags
  if (!seen || event.eventType !== DeviceInputEventType.Keyboard || event.keycode === KeyCode.F2) {
    return false
  }
  if (seen === 'all') return true
  const range: IRange | undefined = seen.get(sheetId)
  return (
    range !== undefined &&
    event.row >= range.startRow &&
    event.row <= range.endRow &&
    event.column >= range.startColumn &&
    event.column <= range.endColumn
  )
}

/**
 * A row or column change on a partly loaded sheet drops the loaded range until
 * the view is read again, while the cells on screen have only moved: they stay
 * typable meanwhile, so what is typed right after the change is not refused.
 */
export function keepSeen(state: LazyWorkbookState, sheetId: string, op: StructuralJournalOp): void {
  const { seen } = state.flags
  if (seen === 'all') return
  const range = state.loadedRanges.get(sheetId) || seen?.get(sheetId)
  if (!range) return
  // What moved into the far end of a removal was never on screen.
  const endRow = range.endRow - (op.kind === 'remove-rows' ? op.count : 0)
  const endColumn = range.endColumn - (op.kind === 'remove-cols' ? op.count : 0)
  state.flags.seen = new Map(seen).set(sheetId, { ...range, endRow, endColumn })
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
 * pending in the new session (range installs overlay the journal). It takes its
 * turn with the refreshes: one caught halfway would carry over without its rows.
 */
export function reopenCarryingLateEdits(
  ...args: Parameters<typeof reopen>
): Promise<boolean | 'late'> {
  return queriesStore.write(() => reopen(...args))
}

async function reopen(
  ctx: SaveContext,
  state: LazyWorkbookState,
  cellsAtSave: JournalCellSnapshot,
  file: WorkbookFile,
  canSwap?: () => boolean,
): Promise<boolean | 'late'> {
  await untilTyped()
  await untilCellDone(ctx.univerRef.current, () => ctx.lazyWorkbookRef.current === state)
  if (ctx.lazyWorkbookRef.current !== state) return true
  if (canSwap && !canSwap()) return 'late'
  ctx.stashViewRestore(currentView(ctx))
  const names = sheetNames(ctx)
  let late = false
  const beforeSwap = canSwap
    ? () => {
        if (canSwap()) return true
        late = true
        return false
      }
    : undefined
  if ((await ctx.openLazyWorkbook(file, { reason: 'saved', ...(beforeSwap ? { beforeSwap } : {}) })) === false) {
    return late ? 'late' : false
  }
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
    const saved = journal.aliases.get(sheetId)
    if (saved) return saved
    if (!journal.sheets.added.has(sheetId)) return sheetId
    return next.file.sheets.find((sheet) => sheet.name === names.get(sheetId))?.id
  })
}
