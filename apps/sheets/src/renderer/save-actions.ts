/**
 * The ⌘S save flow: serializes the edit journal and Univer-owned states
 * (filters, CF, DV, notes, defined names) into one saveWorkbookEdits call,
 * with the two-phase split when structural changes entangle additions.
 * Extracted from App.tsx; the App component passes a SaveContext built fresh
 * per call so refs and state never go stale.
 */
import type { WorkbookFile, WorkbookFilterState, WorkbookSaveRequest } from '../shared/desktop-api'
import {
  isSheetRemoved,
  journalSize,
  keepPictures,
  type JournalCellSnapshot,
  type StructuralJournalOp,
  toSaveChartEdits,
  toSaveBulkConstantFills,
  toSaveEdits,
  toSaveHyperlinkEdits,
  toSavePageSetupStates,
  toSavePivotAdds,
  toSaveSheetOps,
  toSaveSparklineAdds,
  toSaveStructuralOps,
  toSaveTableAdds,
  toSaveTableEdits,
  toSaveVisualAdds,
  toSaveVisualEdits,
  toSaveCellImageAdds,
  toSaveCellImageRemovals,
  markSending,
} from './edit-journal'
import {
  activeCsvSheet,
  cellPatternLookup,
  handleExportCsv,
  serializeActiveSheetCsv,
} from './csv-export'
import { untilCellDone } from './cell-done'
import { FORMULA_SETTLE_TIMEOUT_MS, settleFormulas } from './formula-settle'
import { formulasApplied } from './formula-stream-hold'
import { isManualCalculation } from './calc-options'
import {
  gridHolds,
  keepsOpen,
  movedTabs,
  reopenCarryingLateEdits,
  takeLate,
  type ViewRestore,
} from './save-handover'
import { untilTyped } from './typed-before-load'
import { takenBack } from './saved-address'
import { rebaseJournal, savedSheet, snapshotSent, underSavedIds } from './saved-journal'
import type { WorkbookTransition } from './formula-runtime'
import type { CellState } from '@genoffice/xlsx-gateway/domain/workbook.types'
import type { SheetRedactionState } from '@genoffice/xlsx-gateway/gateway/xlsx-redaction'
/// The slicerState member of a save request (zod: non-strict object shape).
type WorkbookSlicerSaveState = NonNullable<WorkbookSaveRequest['slicerState']>
import type { ExternalLinkOps } from '../shared/desktop-api'
import { engineFormulaValues, type CachedFormulaValue } from './formula-values'
import { COORDINATE_SHIFTING_OPS } from './formula-cached-fallback'
import { t } from './i18n/locale'
import { abortStagedEditsTransfer, stageEditsForSave, type StagedEdits } from './save-edits-staging'
import { showToast } from './toast-bus'
import {
  captureUndoCarry,
  clearedPicture,
  dropClosureUndo,
  hasPendingUndoCarry,
  stashUndoCarry,
} from './undo-carry'
import { wroteUnloaded } from './undo-unloaded'
import {
  collectCfStates,
  collectDefinedNamesState,
  collectDvStates,
  collectFilterStates,
  collectNoteStates,
} from './univer-sync'
import { pendingQueries } from './project-queries'
import { queriesStore } from './queries-store'
import type { LazyWorkbookState, PinnedClosureCell, UniverRuntime } from './univer-state'

export type WorkbookOpen = {
  reason: WorkbookTransition
  onInitialRangeLoaded?: () => void
  beforeSwap?: () => boolean
}

/** The App refs/state the save flow needs; built fresh per call. */
export interface SaveContext {
  univerRef: { readonly current: UniverRuntime | null }
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null }
  setMessage: (message: string) => void
  /** `continueChat`: the reopen is a session swap over the same document, so
      the AI conversation carries on rather than rehydrating from the store. */
  openLazyWorkbook: (opened: WorkbookFile, opts: WorkbookOpen) => void | Promise<boolean>
  /** Takes the saved file's session under the grid as it stands, without reinstalling it. */
  adoptSavedSession: (
    file: WorkbookFile,
    reshaped?: ReadonlyMap<string, readonly StructuralJournalOp[]>,
  ) => void
  /** pending-edit badge; the reopen resets it to 0 before late edits are carried over */
  setPendingEdits?: (count: number) => void
  /** live cell readout, for the cached values of formulas an MCP batch wrote (optional in tests) */
  readCells?: (addresses: string[], sheetId: string) => Record<string, CellState>
  /**
   * The cells the reader withheld from the model, keyed by sheet name as the
   * package part is. A save carries them even when nothing else is pending: a
   * workbook whose only change is a newly withheld cell is still one that has
   * to be written, and a save that dropped the marks would leave the file
   * claiming nothing is hidden.
   */
  redactionStates?: () => readonly SheetRedactionState[] | null
  /** Moves the marks, pending and as loaded, the way a save moved their cells. */
  rekeyRedactions?: (
    rekey: (marks: readonly SheetRedactionState[]) => SheetRedactionState[],
  ) => void
  /**
   * Slicer panels to persist as OOXML parts on this save, null when the
   * session changed nothing slicer-related (any file parts stay
   * byte-identical). Like redactionStates it can be the only change pending.
   * Timelines are session-only and never ride a save.
   */
  slicerState?: (() => WorkbookSlicerSaveState | null) | undefined
  /** Settles the panels against a written file while the grid stays. */
  slicersWritten?: (sent: WorkbookSlicerSaveState, file: WorkbookFile) => Promise<void>
  /** External-link breaks and source retargets pending this save (the links
      panel). Consumed with the save that carries them; the caller clears the
      pending state once the save settles. */
  externalLinkOps?: () => ExternalLinkOps | null
  /** The write that carried them is stored, whatever becomes of the rest of the save. */
  externalLinksWritten?: () => void
  /** Saving swaps the session and reinstalls the workbook, which resets the
      view to the first sheet's A1 — stash where the user was so the
      reinstall lands there instead. `viewRow`/`viewColumn` is the viewport's
      top-left (scrollToCell scrolls its target to the top-left corner, so
      restoring the selection cell would shift the whole view). */
  stashViewRestore: (view: ViewRestore | null) => void
}

/// CSV files whose "keep this format?" question was already answered with
/// "Continue as CSV" — asked once per file, like modern Excel's banner.
const confirmedCsvSaves = new Set<string>()

/// One formula cell's value a save request carries.
export type RecalculatedFormulaValue = CachedFormulaValue

/// One external-link overlay cell as a formula cache. A journaled formula is
/// excluded: the overlay may still hold the previous formula's result when the
/// user saves immediately after entering a replacement.
function formulaValueEntry(
  state: LazyWorkbookState,
  sheetId: string,
  key: string,
  cell: PinnedClosureCell,
): RecalculatedFormulaValue | null {
  // #ERROR! is IronCalc's own failure, never a value Excel would cache.
  if (cell.v === undefined || cell.v === '#ERROR!') return null
  if (state.editJournal.cells.get(sheetId)?.get(key)?.formula !== undefined) return null
  const [row, column] = key.split(':').map(Number)
  if (row === undefined || column === undefined) return null
  const value = cell.isError && typeof cell.v === 'string' ? { error: cell.v } : cell.v
  return { sheetId, row, column, value }
}

/**
 * The formula caches a save refreshes from the external-links panel's overlay:
 * a fresh sidecar computation, kept out of the engine overlay so an incomplete
 * engine run cannot release it. These are pending work of their own — a save
 * with nothing else to write still has to write them.
 */
export function externalLinkFormulaValues(state: LazyWorkbookState): RecalculatedFormulaValue[] {
  const values: RecalculatedFormulaValue[] = []
  for (const [sheetId, cells] of state.recalc?.externalOverlay ?? []) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    for (const [key, cell] of cells) {
      const entry = formulaValueEntry(state, sheetId, key, cell)
      if (entry !== null) values.push(entry)
    }
  }
  return values
}

/** How many external-link formula caches a save would write (see handleSave's total). */
export function externalLinkFormulaValueCount(state: LazyWorkbookState): number {
  return externalLinkFormulaValues(state).length
}

/** What a save actually did — the MCP bridge needs the outcome, fire-and-forget callers ignore it. */
export interface SaveOutcome {
  ok: boolean
  /** absolute path of the written file when ok */
  path?: string
  /** the main-process refusal, verbatim, when the save request itself failed */
  error?: string
  /**
   * `'no-edits'`: nothing was pending, so no save request was made. Callers
   * that only need the disk to match the grid (the external-links panel's
   * pre-Update save) treat this as a no-op success; every other caller keeps
   * treating it as a failed save.
   */
  reason?: 'no-edits'
}

/**
 * mode 'recovery': assemble the very same payload but hand it to the
 * crash-recovery writer instead of the save pipeline — no dialogs, no status
 * messages, no session swap, the opened file untouched.
 *
 * explicitTarget: MCP save_sheet — a dialog-free Save As to an exact path
 * (main enforces the overwrite policy; the request carries it). Callers pass
 * mode 'save-as' with it.
 */
const MAX_LATE_SAVE_PASSES = 5

export async function handleSave(...args: Parameters<typeof save>): Promise<SaveOutcome> {
  const [ctx, mode] = args
  const journal = ctx.lazyWorkbookRef.current?.editJournal
  try {
    return await save(...args)
  } finally {
    // a recovery copy runs beside a save and must not let go of its ops
    if (mode !== 'recovery') {
      journal?.sending.clear()
      journal?.deleting.clear()
    }
  }
}

type Changes = ReturnType<typeof collectChanges>

const EXCEL_MAX_ROW_HEIGHT_PT = 409.5

/// The height an auto-mode row shows, in points; undefined when the row is
/// fixed or at the sheet default (the grid never fits a row below it).
function fittedRowHeightPt(
  runtime: UniverRuntime | null,
  sheetId: string,
  row: number,
): number | undefined {
  const sheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getSheet()
  const data = sheet?.getRowManager().getRow(row)
  if (!sheet || !data || data.ia === 0) return undefined
  const pixels = typeof data.ah === 'number' && data.ah > 0 ? data.ah : data.h
  if (typeof pixels !== 'number' || pixels <= sheet.getConfig().defaultRowHeight) return undefined
  return Math.min(Math.round(pixels * 0.75 * 100) / 100, EXCEL_MAX_ROW_HEIGHT_PT)
}

/**
 * Everything a save writes besides cell values and formula results, as the
 * journal and the grid have it now. Throws when the filters cannot be read.
 */
function collectChanges(ctx: SaveContext, state: LazyWorkbookState) {
  const bulkConstantFills = toSaveBulkConstantFills(state.editJournal)
  const structuralOps = toSaveStructuralOps(state.editJournal, (sheetId, row) =>
    fittedRowHeightPt(ctx.univerRef.current, sheetId, row),
  )
  const chartEdits = toSaveChartEdits(state.editJournal)
  const visualEdits = toSaveVisualEdits(state.editJournal)
  const visualAdditions = toSaveVisualAdds(state.editJournal)
  const cellImageAdditions = toSaveCellImageAdds(state.editJournal)
  const cellImageRemovals = toSaveCellImageRemovals(state.editJournal)
  const tableAdditions = toSaveTableAdds(state.editJournal)
  const tableEdits = toSaveTableEdits(state.editJournal)
  const pivotAdditions = toSavePivotAdds(state.editJournal)
  const sparklineAdditions = toSaveSparklineAdds(state.editJournal)
  const sheetOps = toSaveSheetOps(state.editJournal)
  const hyperlinkEdits = toSaveHyperlinkEdits(state.editJournal)
  const filterStates: WorkbookFilterState[] = collectFilterStates(ctx.univerRef.current, state)
  const cfStates = collectCfStates(ctx.univerRef.current, state)
  const dvStates = collectDvStates(ctx.univerRef.current, state)
  const sheetProtections = [...state.editJournal.sheetProtection]
    .filter(([sheetId]) => !isSheetRemoved(state.editJournal, sheetId))
    .map(([sheetId, desired]) => ({
      sheetId,
      protected: desired.protected,
      allow: desired.allow,
      password: desired.password,
      verified: true,
    }))
  const pageSetupStates = toSavePageSetupStates(state.editJournal)
  const noteStates = collectNoteStates(ctx.univerRef.current, state)
  const pivotCacheRefreshPaths = [...state.editJournal.pivotCacheRefresh]
  const removedConnections = [...state.editJournal.removedConnections]
  const projectQueries = pendingQueries(ctx.univerRef.current, state.editJournal)
  // Output-area expansion after layout growth (location ref write-back); the
  // count folds into cacheRefresh.
  const pivotRefreshUpdates = [...state.editJournal.pivotRefreshUpdates].map(
    ([cachePath, update]) => ({
      cachePath,
      sheetId: update.sheetId,
      newOutputRef: update.newOutputRef,
      ...(update.relayout === undefined ? {} : { relayout: update.relayout }),
    }),
  )
  const definedNamesState = collectDefinedNamesState(ctx.univerRef.current, state)
  const workbookProtectionState =
    state.editJournal.workbookProtection.desired === null
      ? null
      : { lockStructure: state.editJournal.workbookProtection.desired }
  const protectedRangeStates = [...state.editJournal.protectedRangesDirty]
    .filter((sheetId) => !isSheetRemoved(state.editJournal, sheetId))
    .map((sheetId) => ({
      sheetId,
      ranges: (state.sheetProtectedRanges.get(sheetId) ?? []).map(({ name, sqref, password }) => ({
        name,
        sqref,
        ...(password ? { password } : {}),
      })),
    }))
  const themeState =
    state.editJournal.theme.colors === undefined && state.editJournal.theme.fonts === undefined
      ? null
      : {
          ...(state.editJournal.theme.colors === undefined
            ? {}
            : { colors: state.editJournal.theme.colors }),
          ...(state.editJournal.theme.fonts === undefined
            ? {}
            : { fonts: state.editJournal.theme.fonts }),
        }
  // Withheld cells travel in a package part of their own, so they ride with
  // this save rather than in the journal. Copied into the request's own shape
  // so the renderer never hands main a readonly view of its state.
  const redactionStates =
    (ctx.redactionStates?.() ?? null)?.map((state) => ({
      sheetName: state.sheetName,
      marks: state.marks.map((mark) => ({ ...mark })),
    })) ?? null
  // Slicer panels only ride the save when the session changed something
  // slicer-related (create/edit/delete); null keeps every file part raw.
  const slicerState = ctx.slicerState?.() ?? null
  // Sheet ops rebuild workbook.xml's tab list, so the save needs the final
  // on-screen order.
  const sheetOrder =
    sheetOps.length === 0
      ? []
      : (ctx.univerRef.current?.univerAPI
          .getActiveWorkbook()
          ?.getSheets()
          .map((sheet) => sheet.getSheetId()) ?? [])
  return {
    bulkConstantFills,
    structuralOps,
    chartEdits,
    visualEdits,
    visualAdditions,
    cellImageAdditions,
    cellImageRemovals,
    tableAdditions,
    tableEdits,
    pivotAdditions,
    sparklineAdditions,
    sheetOps,
    sheetOrder,
    hyperlinkEdits,
    filterStates,
    cfStates,
    dvStates,
    sheetProtections,
    pageSetupStates,
    noteStates,
    pivotCacheRefreshPaths,
    removedConnections,
    projectQueries,
    pivotRefreshUpdates,
    definedNamesState,
    workbookProtectionState,
    protectedRangeStates,
    themeState,
    redactionStates,
    slicerState,
  }
}

async function save(
  ctx: SaveContext,
  mode: 'save' | 'save-as' | 'recovery',
  quiet = false,
  explicitTarget?: { path: string; overwrite: boolean },
  defaultName?: string,
  pass = 0,
): Promise<SaveOutcome> {
  // The engine calculates after an edit lands: a save that reads it without
  // waiting would store the results from before the last edit.
  // In manual calculation an edit calculates nothing, so the server answers.
  const { state, calculated } = await queriesStore.landed(async () => {
    const state = ctx.lazyWorkbookRef.current
    const calculated =
      state?.formulaMode === true &&
      state.flags.preloadComplete &&
      !isManualCalculation(ctx.univerRef.current) &&
      ctx.univerRef.current !== null &&
      (await formulasApplied(ctx.univerRef.current, FORMULA_SETTLE_TIMEOUT_MS))
    return { state, calculated }
  })
  if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
  if (!state) {
    if (mode !== 'recovery') ctx.setMessage(t('appDemoNoSave'))
    return { ok: false }
  }
  const aliases = state.editJournal.aliases
  const kept = keepPictures(
    state.editJournal,
    toSaveEdits(state.editJournal),
    (sheetId) => savedSheet(state.editJournal, state.file, sheetId)?.cellImages ?? [],
  )
  const edits = underSavedIds(kept, aliases)
  const cellsAtSave = snapshotSent(state.editJournal)
  // From here an undo is a change of its own: the request already holds the op it takes back.
  if (mode !== 'recovery') markSending(state.editJournal, cellsAtSave)
  // A copy: the journal changes its objects in place, also while they are being written.
  let sent: Changes
  try {
    sent = structuredClone(collectChanges(ctx, state))
  } catch (error: unknown) {
    const failed = error instanceof Error ? error.message : t('appFilterSnapshotFailed')
    ctx.setMessage(failed)
    if (mode !== 'recovery' && !quiet) showToast(failed, 'error')
    return { ok: false }
  }
  const {
    bulkConstantFills,
    structuralOps,
    chartEdits,
    visualEdits,
    visualAdditions,
    cellImageAdditions,
    cellImageRemovals,
    tableAdditions,
    tableEdits,
    pivotAdditions,
    sparklineAdditions,
    sheetOps,
    sheetOrder,
    hyperlinkEdits,
    filterStates,
    cfStates,
    dvStates,
    sheetProtections,
    pageSetupStates,
    noteStates,
    pivotCacheRefreshPaths,
    removedConnections,
    projectQueries,
    pivotRefreshUpdates,
    definedNamesState,
    workbookProtectionState,
    protectedRangeStates,
    themeState,
    redactionStates,
    slicerState,
  } = sent
  if (mode !== 'recovery') {
    // The file may have these cells from here on, also when the answer gets lost.
    dropClosureUndo(ctx.univerRef.current, wroteUnloaded)
    for (const op of sheetOps) {
      if (op.kind === 'remove-sheet') state.editJournal.deleting.add(op.sheetId)
    }
    // A sheet added and removed again is in no op, and the write leaves out what it holds.
    for (const sheetId of state.editJournal.sheets.removed) {
      if (state.editJournal.sheets.added.has(sheetId)) state.editJournal.deleting.add(sheetId)
    }
  }
  // What the server's engine cannot calculate is stored from the grid's, which
  // holds a complete model only for a fully loaded workbook. The external-link
  // values are the fresher of the two, so they come last.
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  const formulaValues = [
    ...(calculated && workbook && ctx.readCells
      ? engineFormulaValues(workbook, ctx.readCells)
      : []),
    ...externalLinkFormulaValues(state),
  ]
  // External-link breaks/retargets are one-shot: the panel sets them, this
  // save carries them, and the caller clears them once it settles.
  const externalLinkOps = ctx.externalLinkOps?.() ?? null
  // The gateway fails closed when these additions ride with structural or
  // sheet changes (their coordinates entangle). Instead of bouncing the
  // user, hold them back and save in two sequential phases: structure
  // first, then the additions against the reopened session. Pre-existing
  // sheet ids are stable across saves (`sheet-<sheetId attr>`), so the
  // held ops stay addressable — ops on sheets created this session are
  // the exception and keep the explicit error.
  const sheetStructureOps = sheetOps.filter((op) => op.kind !== 'set-sheet-tab-color')
  const hasShifts = structuralOps.length > 0 || sheetStructureOps.length > 0
  const heldPivots = hasShifts ? pivotAdditions : []
  const heldTables = structuralOps.length > 0 ? tableAdditions : []
  // Only resizes pin coordinates; renames and style flags ride phase one.
  const heldTableEdits =
    structuralOps.length > 0 ? tableEdits.filter((edit) => edit.area !== undefined) : []
  const phaseOneTableEdits = tableEdits.filter((edit) => !heldTableEdits.includes(edit))
  const heldNames = hasShifts ? definedNamesState : null
  // Slicer parts address their host sheet by name; the same rename hazard as
  // pivots, so they ride phase two of a split save.
  const heldSlicerState = hasShifts ? slicerState : null
  // A new query names its sheet and cells as they are after this save's shifts.
  const heldQueries = hasShifts ? projectQueries : []
  const splitSave =
    heldPivots.length > 0 ||
    heldTables.length > 0 ||
    heldTableEdits.length > 0 ||
    heldNames !== null ||
    heldSlicerState !== null ||
    heldQueries.length > 0
  if (splitSave) {
    const addedSheetIds = state.editJournal.sheets.added
    const strandedHeld = [
      ...heldPivots.flatMap((pivot) => [pivot.sheetId, pivot.sourceSheetId]),
      ...heldTables.map((table) => table.sheetId),
      ...heldTableEdits.map((edit) => edit.sheetId),
    ].some((sheetId) => addedSheetIds.has(sheetId))
    if (strandedHeld) {
      if (mode !== 'recovery') {
        ctx.setMessage(t('appSaveHeldStranded'))
        if (!quiet) showToast(t('appSaveHeldStranded'), 'error')
      }
      return { ok: false }
    }
  }
  const total =
    edits.length +
    bulkConstantFills.length +
    structuralOps.length +
    chartEdits.length +
    sheetOps.length +
    filterStates.length +
    hyperlinkEdits.length +
    cfStates.length +
    dvStates.length +
    pageSetupStates.length +
    noteStates.length +
    pivotCacheRefreshPaths.length +
    removedConnections.length +
    projectQueries.length +
    sheetProtections.length +
    (definedNamesState === null ? 0 : 1) +
    (workbookProtectionState === null ? 0 : 1) +
    (themeState === null ? 0 : 1) +
    protectedRangeStates.length +
    visualAdditions.length +
    cellImageAdditions.length +
    cellImageRemovals.length +
    visualEdits.length +
    tableAdditions.length +
    tableEdits.length +
    pivotAdditions.length +
    sparklineAdditions.length +
    // A save with nothing else pending but newly withheld cells or a slicer
    // change is still a save: skipping it would drop the change.
    (redactionStates?.length ?? 0) +
    (slicerState === null ? 0 : 1) +
    // A link break/retarget is a file change on its own: the journal can be
    // clean (every referencing cell carries an error cache, so the literal
    // journal skips it) or only defined names may reference the link. Without
    // this the panel's ops would answer "No edits to save" and never reach
    // the file.
    (externalLinkOps === null ? 0 : 1) +
    // External-link values the panel applied are pending work too: without
    // this the post-Update save would be skipped as "no edits to save" and the
    // file would keep the old cached <v>s.
    externalLinkFormulaValueCount(state)
  // A restored crash-recovery session carries its changes in the workbook
  // bytes themselves, not the journal: a plain Save with nothing pending must
  // still write back to the original file (and clear the recovery copy).
  const restoreWriteBack = mode === 'save' && state.file.restoredFromRecovery === true
  // An unsaved new workbook's Save is its first Save As, journal or not: a
  // quiet AutoSave may already have moved the work into the backing file.
  const firstSaveAs = mode === 'save' && state.file.unsavedNew === true && !quiet
  if (total === 0 && mode !== 'save-as' && !restoreWriteBack && !firstSaveAs) {
    // A quiet save is background work (autosave, the links panel's pre-Update
    // save): nothing to write is a no-op there, not a status message.
    if (mode !== 'recovery' && !quiet) ctx.setMessage(t('appNoEditsToSave'))
    return { ok: false, reason: 'no-edits' }
  }
  // CSV session: Save keeps the CSV identity — Excel's "keep this format?"
  // question once per file, then the active sheet rides the save request as
  // serialized CSV text for the main process to write back.
  let csvContent: string | undefined
  if (mode === 'save' && state.file.csvPath !== undefined) {
    const csvPath = state.file.csvPath
    // The format question comes BEFORE the full-load guard: a large streamed
    // session never reaches preloadComplete, so guarding first dead-ended ⌘S
    // forever ("wait for loading to finish") with the Save-As-.xlsx escape
    // hatch unreachable. Streamed sessions that insist on CSV still get the
    // message (and are asked again next time instead of being remembered).
    if (!confirmedCsvSaves.has(csvPath)) {
      const choice = await window.desktopApi.confirmCsvSave()
      if (choice === 'cancel') {
        ctx.setMessage(t('appSaveCanceled'))
        return { ok: false }
      }
      if (choice === 'xlsx') {
        return await handleSave(ctx, 'save-as', quiet, explicitTarget)
      }
      if (state.flags.preloadComplete) confirmedCsvSaves.add(csvPath)
    }
    if (!state.flags.preloadComplete) {
      ctx.setMessage(t('appCsvExportNeedsFullLoad'))
      return { ok: false }
    }
    const runtime = ctx.univerRef.current
    await settleFormulas(runtime)
    if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
    const active = activeCsvSheet(runtime)
    const serialized =
      active === null || runtime === null
        ? null
        : serializeActiveSheetCsv(
            active.sheet,
            state,
            cellPatternLookup(runtime, active.sheet.getSheetId(), state.file.date1904 === true),
          )
    if (serialized === 'too-large') {
      ctx.setMessage(t('appCsvExportTooLarge'))
      return { ok: false }
    }
    if (serialized === null) {
      ctx.setMessage(t('appSaveFailed'))
      return { ok: false }
    }
    csvContent = serialized
  }
  if (sheetOps.length > 0 && sheetOrder.length === 0) {
    if (mode !== 'recovery') {
      ctx.setMessage(t('appSheetOrderReadFailed'))
      if (!quiet) showToast(t('appSheetOrderReadFailed'), 'error')
    }
    return { ok: false }
  }
  // Edit sets above the inline IPC cap are uploaded to the main process in
  // chunks first; the request then references the transfer instead.
  let staged: StagedEdits
  try {
    staged = await stageEditsForSave(window.desktopApi, state.file.sessionId, edits)
  } catch (error: unknown) {
    if (mode === 'recovery') return { ok: false }
    const message = stripIpcErrorWrapper(error instanceof Error ? error.message : '')
    const failed = message || t('appSaveFailed')
    ctx.setMessage(failed)
    if (!quiet) showToast(failed, 'error')
    return { ok: false }
  }
  const payload = {
    sessionId: state.file.sessionId,
    mode: mode === 'recovery' ? ('save' as const) : mode,
    // MCP explicit-path save: main skips the Save-As dialog and enforces the
    // overwrite policy from these two fields
    ...(explicitTarget
      ? { targetPath: explicitTarget.path, overwrite: explicitTarget.overwrite }
      : {}),
    edits: staged.edits,
    bulkConstantFills,
    ...(staged.editsTransferId === undefined ? {} : { editsTransferId: staged.editsTransferId }),
    structuralOps,
    chartEdits,
    visualEdits,
    visualAdditions,
    cellImageAdditions,
    cellImageRemovals,
    tableAdditions,
    tableEdits,
    pivotAdditions,
    sheetOps,
    sheetOrder,
    filterStates,
    hyperlinkEdits,
    cfStates,
    dvStates,
    pageSetupStates,
    noteStates,
    pivotCacheRefreshPaths,
    removedConnections,
    projectQueries,
    pivotRefreshUpdates,
    sheetProtections,
    sparklineAdditions,
    formulaValues,
    definedNamesState,
    themeState,
    workbookProtectionState,
    protectedRangeStates,
    redactionStates,
    slicerState,
    externalLinkOps,
  }
  if (mode === 'recovery') {
    // Best-effort; a failure only means this tick's copy is skipped — but an
    // unconsumed transfer must not sit in main-process memory until expiry.
    const written = await window.desktopApi
      .writeWorkbookRecovery(underSavedIds(payload, aliases))
      .catch(async () => {
        await abortStagedEditsTransfer(
          window.desktopApi,
          state.file.sessionId,
          staged.editsTransferId,
        )
        return { ok: false }
      })
    return { ok: written.ok === true }
  }
  try {
    ctx.setMessage(t('appSavingEdits', { count: total }))
    const result = await window.desktopApi.saveWorkbookEdits(
      underSavedIds(
        {
          sessionId: state.file.sessionId,
          mode,
          ...(restoreWriteBack ? { restoreWriteBack: true } : {}),
          ...(quiet ? { quiet: true } : {}),
          ...(csvContent === undefined ? {} : { csvContent }),
          // a name the reader (or the model, via the ribbon) chose for the dialog
          ...(defaultName === undefined ? {} : { defaultName }),
          // MCP explicit-path save: main skips the Save-As dialog for these
          ...(explicitTarget
            ? { targetPath: explicitTarget.path, overwrite: explicitTarget.overwrite }
            : {}),
          edits: staged.edits,
          bulkConstantFills,
          ...(staged.editsTransferId === undefined
            ? {}
            : { editsTransferId: staged.editsTransferId }),
          structuralOps,
          chartEdits,
          visualEdits,
          visualAdditions,
          cellImageAdditions,
          cellImageRemovals,
          tableAdditions: splitSave && heldTables.length > 0 ? [] : tableAdditions,
          tableEdits: phaseOneTableEdits,
          pivotAdditions: splitSave && heldPivots.length > 0 ? [] : pivotAdditions,
          sheetOps,
          sheetOrder,
          filterStates,
          hyperlinkEdits,
          cfStates,
          dvStates,
          pageSetupStates,
          noteStates,
          pivotCacheRefreshPaths,
          removedConnections,
          projectQueries: hasShifts ? [] : projectQueries,
          pivotRefreshUpdates,
          sheetProtections,
          sparklineAdditions,
          formulaValues,
          definedNamesState: splitSave ? null : definedNamesState,
          themeState,
          workbookProtectionState,
          protectedRangeStates,
          redactionStates,
          // Held slicers ride phase two (heldSlicerState carries them there).
          slicerState: hasShifts ? null : slicerState,
          externalLinkOps,
        },
        aliases,
      ),
    )
    await queriesStore.landed(() => Promise.resolve())
    if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
    if (result.canceled) {
      if (result.downloaded) {
        const message = t('appSaved')
        ctx.setMessage(message)
        if (!quiet) showToast(message, 'success')
        return { ok: true }
      }
      if (result.csvSaveAsPath !== undefined) {
        // The user picked CSV in the Save As dialog: no xlsx was written —
        // serialize the active sheet to the chosen path instead. The journal
        // stays pending; the session keeps its identity (a copy semantics).
        await handleExportCsv(
          {
            univerRef: ctx.univerRef,
            lazyWorkbookRef: ctx.lazyWorkbookRef,
            setMessage: ctx.setMessage,
            reportFullLoadGate: (_verdict, tooLarge) => ctx.setMessage(tooLarge),
            requestSaveAs: () => void handleSave(ctx, 'save-as', quiet),
          },
          result.csvSaveAsPath,
        )
        return { ok: false }
      }
      ctx.setMessage(t('appSaveCanceled'))
      return { ok: false }
    }
    if (externalLinkOps !== null) ctx.externalLinksWritten?.()
    const done = (): SaveOutcome => {
      const stale = result.formulaCache.kind === 'not_refreshed'
      const message = t(stale ? 'appSavedStale' : 'appSaved')
      ctx.setMessage(message)
      if (!quiet || stale) showToast(message, stale ? 'error' : 'success')
      return { ok: true, ...(result.file.path !== undefined ? { path: result.file.path } : {}) }
    }
    const written = { cells: edits.length, total, structuralOps, sheetOps }
    // What a save would write now. Nothing when something made meanwhile cannot be saved: the written
    // file is taken all the same, and the next pass says why, with nothing written.
    const current = () => {
      try {
        return collectChanges(ctx, state)
      } catch {
        return undefined
      }
    }
    // Undone or removed while it was being written, and no later save can say so.
    const kept = (now: Changes | undefined) =>
      now !== undefined && takenBack(state.editJournal, state.file, cellsAtSave, sent, now)
    // Said last: a later toast would take its place.
    const warn = (lost: boolean) => {
      if (lost) showToast(t('appUndoneKept'), 'error')
    }
    const unchanged = (baseline: Changes | undefined) => () => {
      const now = current()
      if (!baseline || !now) return false
      return !(Object.keys(baseline) as (keyof Changes)[]).some(
        (key) => JSON.stringify(now[key]) !== JSON.stringify(baseline[key]),
      )
    }
    const reopen = async (
      file: WorkbookFile,
      snapshot: JournalCellSnapshot,
      baseline: Changes | undefined,
      reinstall: boolean,
      stale: boolean,
    ): Promise<SaveOutcome | 'reopened' | 'failed'> => {
      const result = await reopenCarryingLateEdits(ctx, state, snapshot, file, unchanged(baseline))
      if (result === true) return 'reopened'
      if (result === false) return 'failed'
      stashUndoCarry(null)
      const follow = await again(file, reinstall, stale)
      if (follow) return follow
      return (await reopenCarryingLateEdits(ctx, state, snapshot, file)) ? 'reopened' : 'failed'
    }
    // Saves again what was done while `file` was being written, on the grid as
    // it stands: null when nothing needs that.
    const again = async (
      file: WorkbookFile,
      reinstall: boolean,
      stale: boolean,
    ): Promise<SaveOutcome | null> => {
      // A reinstall waits for the open cell, and ending that edit can change rows
      // or sheets: look for late changes only once it is done.
      await queriesStore.landed(async () => {
        await untilTyped()
        await untilCellDone(ctx.univerRef.current, () => ctx.lazyWorkbookRef.current === state)
      })
      if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
      // What the write does not hold must not go with the grid: read what a save
      // would write now, which covers every kind of change there is.
      const now = current()
      const late =
        now &&
        (Object.keys(sent) as (keyof Changes)[]).filter(
          (key) => JSON.stringify(now[key]) !== JSON.stringify(sent[key]),
        )
      if (late?.length === 0) return null
      // Only rows, columns and tabs are settled in a grid that stays; the rest is
      // read back by a reinstall, as are slicer parts and pivot ranges.
      if (
        reinstall ||
        slicerState !== null ||
        state.pivotDefinitions.size > 0 ||
        !late ||
        late.some((key) => !['structuralOps', 'sheetOps', 'sheetOrder'].includes(key))
      ) {
        state.flags.reinstall = true
      }
      const lost = kept(now)
      takeLate(ctx, state, { snapshot: cellsAtSave, order: sheetOrder }, file)
      if (slicerState !== null) await ctx.slicersWritten?.(slicerState, file)
      // A filter put on and taken off again leaves its sheet marked, with nothing to send for it.
      const left = current()
      for (const sheetId of left ? state.editJournal.filterDirty : []) {
        if (!left!.filterStates.some((item) => item.sheetId === sheetId)) {
          state.editJournal.filterDirty.delete(sheetId)
        }
      }
      // Given up only now: the journal has to say what the written file lacks.
      if (pass >= MAX_LATE_SAVE_PASSES) {
        const failed = t('appSaveFailed')
        ctx.setMessage(failed)
        if (!quiet) showToast(failed, 'error')
        warn(lost)
        return { ok: false, error: failed }
      }
      // Link changes are one-shot and this save wrote them. Save As goes on as
      // a plain save of the file it named.
      const next = await handleSave(
        { ...ctx, externalLinkOps: () => null },
        'save',
        quiet,
        undefined,
        undefined,
        pass + 1,
      )
      // What was done meanwhile can cancel out: the next pass has nothing to write, and the file as
      // written is shown.
      if (next.reason !== 'no-edits' || ctx.lazyWorkbookRef.current !== state) {
        warn(lost)
        return next
      }
      // From here, not from the write: what is typed during the reopen is carried over.
      const settled = snapshotSent(state.editJournal)
      const baseline = current()
      const reopened = await reopenCarryingLateEdits(ctx, state, settled, file, unchanged(baseline))
      if (reopened === 'late') {
        const follow = await handleSave(
          { ...ctx, externalLinkOps: () => null },
          'save',
          quiet,
          undefined,
          undefined,
          pass + 1,
        )
        warn(lost)
        return follow
      }
      if (!reopened) return { ok: false }
      const saved = t(stale ? 'appSavedStale' : 'appSaved')
      ctx.setMessage(saved)
      if (stale) showToast(saved, 'error')
      warn(lost)
      return { ok: true, ...(file.path !== undefined ? { path: file.path } : {}) }
    }
    if (!splitSave) {
      // A save the grid already matches: reinstalling it would drop whatever is
      // typed meanwhile and move the cursor back.
      const inPlace =
        keepsOpen(state, cellsAtSave, { ...written, redactions: ctx.redactionStates?.() }) &&
        !movedTabs(ctx, state, sheetOrder) &&
        csvContent === undefined &&
        !restoreWriteBack &&
        !state.file.unsavedNew &&
        !state.file.needsSaveAs &&
        result.file.path === state.file.path
      if (inPlace) {
        const reshaped =
          sheetOps.length > 0 || structuralOps.some((op) => COORDINATE_SHIFTING_OPS.has(op.kind))
        rebaseJournal(state.editJournal, cellsAtSave, state.file, result.file, false)
        // Undoing a column's default format only takes its op back out of the
        // journal, which a saved one has left: as after a reopen, that step goes.
        if (structuralOps.some((op) => op.kind === 'set-col-style')) {
          dropClosureUndo(ctx.univerRef.current)
        }
        // A redo that takes a picture out of a cell names the cell as the old file had it.
        if (reshaped) dropClosureUndo(ctx.univerRef.current, clearedPicture)
        ctx.adoptSavedSession(result.file, reshaped ? cellsAtSave.structuralOps : undefined)
        ctx.setPendingEdits?.(journalSize(state.editJournal))
        return done()
      }
      const more = await again(
        result.file,
        mode !== 'save' || !gridHolds(written),
        result.formulaCache.kind === 'not_refreshed',
      )
      if (more) return more
      // Cross-save undo: carry the Univer undo stack over the session swap.
      // Saves with sheet add/remove/rename ops opt out — sheets created this
      // session get their real ids assigned by the gateway, so carried
      // mutations could address the wrong sheet after the reopen. A still
      // pending stash means the previous reopen has not finished its undo
      // bookkeeping, so the stack is not capturable yet either.
      stashUndoCarry(
        sheetStructureOps.length === 0 &&
          state.editJournal.sheets.added.size === 0 &&
          state.editJournal.sheets.removed.size === 0 &&
          !state.flags.reinstall &&
          !hasPendingUndoCarry()
          ? captureUndoCarry(ctx.univerRef.current, result.file.sha256)
          : null,
      )
      const swap = await reopen(
        result.file,
        cellsAtSave,
        sent,
        mode !== 'save' || !gridHolds(written),
        result.formulaCache.kind === 'not_refreshed',
      )
      if (swap === 'failed') return { ok: false }
      if (swap !== 'reopened') return swap
      return done()
    }
    // The second write failed: the grid holds what it left out and what was done
    // since, so it stays and takes the first write's file, to be saved again.
    const keep = async (): Promise<boolean> => {
      await queriesStore.landed(() =>
        untilCellDone(ctx.univerRef.current, () => ctx.lazyWorkbookRef.current === state),
      )
      if (ctx.lazyWorkbookRef.current !== state) return false
      state.flags.reinstall = true
      const lost = kept(current())
      const held = new Set<unknown>([
        ...(heldPivots.length > 0 ? state.editJournal.pivotAdds : []),
        ...(heldTables.length > 0 ? state.editJournal.tableAdds : []),
        ...[...cellsAtSave.tableEdits.values()].filter(
          (edit) => heldTableEdits.length > 0 && edit.area !== undefined,
        ),
        ...(heldQueries.length > 0 ? state.editJournal.projectQueries.values() : []),
      ])
      const additions = new Set([...cellsAtSave.additions].filter((item) => !held.has(item)))
      takeLate(
        ctx,
        state,
        { snapshot: { ...cellsAtSave, additions }, order: sheetOrder },
        result.file,
      )
      return lost
    }
    // Two-phase saves reopen twice with structural entanglement; v1 does not
    // carry undo history across them (and clears any stale stash).
    stashUndoCarry(null)
    const second = await window.desktopApi
      .saveWorkbookEdits(
        underSavedIds(
          {
            sessionId: result.file.sessionId,
            mode: 'save',
            // an unsaved new workbook's quiet save writes its backing file in
            // place; without the flag the second phase would open Save As
            ...(quiet ? { quiet: true } : {}),
            edits: [],
            bulkConstantFills: [],
            structuralOps: [],
            chartEdits: [],
            visualEdits: [],
            visualAdditions: [],
            cellImageAdditions: [],
            cellImageRemovals: [],
            tableAdditions: heldTables,
            tableEdits: heldTableEdits,
            pivotAdditions: heldPivots,
            sheetOps: [],
            sheetOrder: [],
            filterStates: [],
            hyperlinkEdits: [],
            cfStates: [],
            dvStates: [],
            pageSetupStates: [],
            noteStates: [],
            pivotCacheRefreshPaths: [],
            removedConnections: [],
            projectQueries: heldQueries,
            pivotRefreshUpdates: [],
            sheetProtections: [],
            sparklineAdditions: [],
            slicerState: heldSlicerState,
            // The first phase already refreshed the cached values
            formulaValues: [],
            definedNamesState: heldNames,
            themeState: null,
            workbookProtectionState: null,
            protectedRangeStates: [],
            // Phase one already wrote the marks, re-keyed for the renames it
            // performed. Sending them again would rewrite the part under the names
            // this session loaded — the pre-rename ones — and orphan it.
            redactionStates: null,
            // link ops rode with the first phase; a second phase carries none
            externalLinkOps: null,
          },
          aliases,
        ),
      )
      .catch(async (error: unknown) => {
        if (ctx.lazyWorkbookRef.current !== state) return null
        const lost = await keep()
        const failed = t('appSaveSecondFailed', {
          reason: error instanceof Error ? error.message : String(error),
        })
        ctx.setMessage(failed)
        if (!quiet) showToast(failed, 'error')
        warn(lost)
        return null
      })
    if (!second) return { ok: false }
    if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
    if (second.canceled) {
      warn(await keep())
      ctx.setMessage(t('appSaveSecondCanceled'))
      return { ok: false }
    }
    const stale = [result.formulaCache.kind, second.formulaCache.kind].includes('not_refreshed')
    const more = await again(second.file, true, stale)
    if (more) return more
    const swap = await reopen(second.file, cellsAtSave, sent, true, stale)
    if (swap === 'failed') return { ok: false }
    if (swap !== 'reopened') return swap
    const saved = t(stale ? 'appSavedStale' : 'appSavedTwoPhase')
    ctx.setMessage(saved)
    if (!quiet || stale) showToast(saved, stale ? 'error' : 'success')
    return { ok: true, ...(second.file.path !== undefined ? { path: second.file.path } : {}) }
  } catch (error: unknown) {
    // The save may have failed before consuming the chunked transfer (e.g.
    // request validation); freeing it is a no-op when it was consumed.
    await abortStagedEditsTransfer(window.desktopApi, state.file.sessionId, staged.editsTransferId)
    const message = stripIpcErrorWrapper(error instanceof Error ? error.message : '')
    const failed = localizeSaveError(message) ?? (message || t('appSaveFailed'))
    ctx.setMessage(failed)
    if (!quiet) showToast(failed, 'error')
    return { ok: false, error: message || failed }
  }
}

/// Errors thrown by main-process handlers arrive wrapped as
/// "Error invoking remote method 'workbook:save': Error: <message>" —
/// only <message> is meant for the user.
export function stripIpcErrorWrapper(message: string): string {
  return message.replace(/^Error invoking remote method '[^']+': (?:Error: )?/, '')
}

/// Gateway save errors users can trigger through normal editing, keyed by a
/// stable substring; unmatched messages surface verbatim (English) as before.
const SAVE_ERROR_PATTERNS = [
  ['cannot shift here', 'appStructuralShiftBlocked'],
  ['Multi-select list rules', 'appSaveErrMultiSelectList'],
  ['extended conditional formatting (x14)', 'appSaveErrX14Cf'],
  ['data-bar extension format (x14)', 'appSaveErrX14Cf'],
  ['A new pivot cannot be saved together with sheet management', 'appSaveErrPivotWithSheetOps'],
  ['A new pivot cannot be saved together with row/column', 'appSaveErrPivotWithRowCol'],
  ['A new table cannot be saved together with row/column', 'appSaveErrTableWithRowCol'],
  ['Defined-name edits cannot be saved together', 'appSaveErrNamesWithStructural'],
  // Only the mid-save race from the gateway: the pre-save disk-changed error
  // arrives from the main process already localized (and advises Save As,
  // which stays usable), so it must pass through untouched.
  ['The workbook changed on disk while saving', 'appSaveErrChangedOnDisk'],
  ['The save target is locked by another program', 'appSaveErrTargetLocked'],
  ['style edits cannot be saved', 'appSaveErrStylesheetLimited'],
  ['Saving would change the workbook package structure', 'appSaveErrPackageGuard'],
  ['charts support', 'appSaveErrChartUnsupported'],
  ['Converting a', 'appSaveErrChartUnsupported'],
  ['Replacing series on a', 'appSaveErrChartUnsupported'],
  ['overlaps the moved rows', 'appSaveErrMoveOverlap'],
  ['Moving the header row of table', 'appSaveErrMoveOverlap'],
  ['Moving the totals row of table', 'appSaveErrMoveOverlap'],
] as const

export function localizeSaveError(message: string): string | null {
  const hit = SAVE_ERROR_PATTERNS.find(([pattern]) => message.includes(pattern))
  return hit ? t(hit[1]) : null
}
