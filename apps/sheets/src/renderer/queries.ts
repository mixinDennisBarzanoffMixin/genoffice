/**
 * The refresh of a query: fetch through main, write the rows, and grow or shrink
 * the range the query loads to so that every fetched row lands.
 */
import { Direction, IUndoRedoService, type ICellData, type IUndoRedoItem } from '@univerjs/core'
import {
  followSelectionOperation,
  InsertRowByRangeCommand,
  SetSelectionsOperation,
  SheetsSelectionsService,
} from '@univerjs/sheets'
import {
  planTableRefresh,
  type RefreshTarget,
} from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import type { WorkbookConnection } from '../shared/desktop-api'
import { MAX_SHEET_ROWS } from './formula-cost'
import { untilCellDone } from './cell-done'
import { finishOpenLoad } from './full-load'
import { ensureSheetFileState } from './univer-sync'
import { growGridTo } from './grid-growth'
import { ensureRowsLoaded, resizeTable } from './table-design-actions'
import { effectiveSheetProtection } from './sheet-protection'
import { isCellEditing, type UniverRuntime, type UniverWorksheet } from './univer-state'
import { writeRows, type RowStyles } from './refresh-rows'
import { queriesStore, type QueryFailure, type QueryState } from './queries-store'
import {
  a1,
  emptyRows,
  moveName,
  presentRange,
  queryNames,
  splits,
  type RefreshContext,
} from './query-place'

interface Fetched {
  readonly headers: string[]
  readonly rows: string[][]
  readonly truncated?: boolean
}

/**
 * Refreshes one query. A web query's address is resolved from the workbook by
 * main; a project query reads the project's data as this person. The rows replace the query's range, which grows when more rows
 * come back (rows are inserted when the cells below are taken, as Excel does)
 * and shrinks when fewer do, so no fetched row is dropped and no stale row
 * stays. A ListObject keeps its header cells and its totals row.
 */
export async function refreshQuery(
  ctx: RefreshContext,
  connection: WorkbookConnection,
): Promise<QueryState> {
  if (connection.kind === 'project') {
    const found = await queriesStore.read(() => window.desktopApi.loadProjectData(connection.data))
    if (!found.ok) return { phase: 'failed', reason: 'data', message: found.message }
    if (found.headers.length === 0) return { phase: 'failed', reason: 'empty' }
    return queriesStore.write(() => land(ctx, connection, found))
  }
  const result = await window.desktopApi.refreshWorkbookConnection({
    sessionId: ctx.sessionId,
    connectionId: connection.id,
  })
  if (!result.ok) {
    return result.status === undefined
      ? { phase: 'failed', reason: result.reason }
      : { phase: 'failed', reason: result.reason, status: result.status }
  }
  if (result.headers.length === 0 && result.rows.length === 0)
    return { phase: 'failed', reason: 'empty' }
  return queriesStore.write(() => land(ctx, connection, result))
}

/// The fetched columns in the order of a table's own header cells, which a refresh keeps. Null when the
/// table has a column the data lacks: its rows would land under the wrong names.
function underHeaders(
  worksheet: UniverWorksheet,
  target: RefreshTarget,
  header: number,
  result: Fetched,
): Fetched | null {
  const titles = worksheet
    .getRange(target.startRow + header - 1, target.startColumn, 1, target.width)
    .getDisplayValues()[0]
  if (!titles) return null
  const lower = result.headers.map((name) => name.toLowerCase())
  const order = titles.map((title) => lower.indexOf(title.toLowerCase()))
  if (order.includes(-1)) return null
  const rest = lower.map((_, index) => index).filter((index) => !order.includes(index))
  const pick = (row: string[]) => [...order, ...rest].map((index) => row[index] ?? '')
  return { ...result, headers: pick(result.headers), rows: result.rows.map(pick) }
}

function selectedCells(runtime: UniverRuntime, worksheet: UniverWorksheet) {
  const sheet = worksheet.getSheet()
  const selections = runtime.univer.__getInjector().get(SheetsSelectionsService)
  return selections
    .getWorkbookSelections(sheet.getUnitId())
    .getSelectionsOfWorksheet(sheet.getSheetId())
}

/** The styles of one row's cells by column, for rows inserted below it to look the same, as in Excel. */
function rowStyles(worksheet: UniverWorksheet, row: number): RowStyles {
  const cells = worksheet.getSheet().getCellMatrix().getMatrix()[row]
  return Object.fromEntries(
    Object.entries(cells ?? {}).flatMap(([column, cell]) =>
      cell?.s ? [[column, { s: cell.s }] as const] : [],
    ),
  )
}

/**
 * Inserts empty rows and leaves the selection on the cells it was on. Their styles come with the cells: for a
 * large refresh they are as much to write as the values.
 * False when a protected sheet or a PivotTable cancels it, which it does without throwing.
 */
function insertRows(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  at: number,
  count: number,
): boolean {
  const sheet = worksheet.getSheet()
  const unitId = sheet.getUnitId()
  const subUnitId = sheet.getSheetId()
  const selected = selectedCells(runtime, worksheet)
  const rows = sheet.getRowCount()
  runtime.univerAPI.syncExecuteCommand(InsertRowByRangeCommand.id, {
    unitId,
    subUnitId,
    direction: Direction.UP,
    range: {
      startRow: at,
      endRow: at + count - 1,
      startColumn: 0,
      endColumn: sheet.getColumnCount() - 1,
    },
  })
  if (sheet.getRowCount() === rows) return false
  const moved = (row: number): number => (row >= at ? row + count : row)
  runtime.univerAPI.syncExecuteCommand(SetSelectionsOperation.id, {
    unitId,
    subUnitId,
    selections: selected.map(({ range, primary, style }) => ({
      range: { ...range, startRow: moved(range.startRow), endRow: moved(range.endRow) },
      primary: primary
        ? {
            ...primary,
            actualRow: moved(primary.actualRow),
            startRow: moved(primary.startRow),
            endRow: moved(primary.endRow),
          }
        : primary,
      style,
    })),
  })
  return true
}

async function land(
  ctx: RefreshContext,
  connection: WorkbookConnection,
  fetched: Fetched,
): Promise<QueryState> {
  const runtime = ctx.tables.univerRef.current
  if (runtime) await finishOpenLoad(runtime, ctx.tables.lazyWorkbookRef, ctx.tables.setMessage)
  // The workbook as it is now: a save during the fetch reopened it under a new session.
  if (connection.table === undefined && runtime)
    await queryNames(runtime, ctx.tables.lazyWorkbookRef)
  // A load can end before a sheet's page breaks, filter and validations have arrived, and a row insert there is
  // then cancelled.
  const loaded = ctx.tables.lazyWorkbookRef.current
  const sheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetByName(connection.sheetName)
  if (
    runtime &&
    loaded &&
    sheet &&
    !(await ensureSheetFileState(loaded, sheet.getSheetId(), ctx.tables.lazyWorkbookRef, {
      runtime,
      worksheet: sheet,
    }))
  )
    return { phase: 'failed', reason: 'target' }
  // Rows inserted under an open cell editor take what has been typed with them.
  await untilCellDone(runtime, () => ctx.tables.lazyWorkbookRef.current === loaded)
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getSheetByName(connection.sheetName)
  const place = {
    ...connection,
    sheet: connection.sheetName,
    totalsRows: Math.max(0, connection.totalsRows),
  }
  // Read here, in turn: earlier refreshes, saves, edits and undo have all moved the sheet itself.
  const target = presentRange(ctx.tables, place)
  if (!runtime || !workbook || !worksheet || !target) return { phase: 'failed', reason: 'target' }
  const preserve = connection.hasTable && connection.headerRows > 0
  const top = preserve ? Math.min(connection.headerRows, target.height) : 0
  // A web page's columns are the query's own; a database table tied to other data may not be.
  const result =
    preserve && connection.kind === 'project'
      ? underHeaders(worksheet, target, top, fetched)
      : fetched
  if (!result) return { phase: 'failed', reason: 'columns' }
  const totals = place.totalsRows
  const body = preserve ? result.rows.length : result.rows.length + 1
  // A table keeps at least one data row; a range keeps at least its first row.
  const height = Math.max(top + Math.max(body, 1) + totals, totals > 0 ? target.height : 1)
  const grown: RefreshTarget = { ...target, height }
  const extra = height - target.height
  const sheetId = worksheet.getSheetId()
  const state = ctx.tables.lazyWorkbookRef.current
  if (!state) return { phase: 'failed', reason: 'target' }
  // Protection cancels cell writes without throwing, so a protected sheet takes no refresh.
  const protection = effectiveSheetProtection(state, sheetId)
  if (!protection || protection.protected) return { phase: 'failed', reason: 'locked' }
  // A table can only be resized where the file knows it to be, which unsaved row or column changes move.
  if (extra < 0 && connection.hasTable && state.editJournal.structuralOps.get(sheetId)?.length)
    return { phase: 'failed', reason: 'table' }
  // A table grows by rows inserted above its last data row: it, its totals row and whatever is below it
  // then move as one, here and in the save. A range gets rows below it, only when the cells there hold something.
  const below = target.startRow + target.height
  const at = connection.hasTable ? below - totals - 1 : below
  if (extra > 0 && !connection.hasTable) {
    // The grid ends at its row count, and a range past it cannot even be read.
    if (below + extra > MAX_SHEET_ROWS) return { phase: 'failed', reason: 'room' }
    growGridTo(runtime, worksheet, below + extra, worksheet.getMaxColumns())
    // Cells not streamed in yet read as empty, and would be written over.
    const read = await ensureRowsLoaded(
      ctx.tables,
      { runtime, state, worksheet, sheetId },
      {
        startRow: below,
        endRow: below + extra - 1,
        startColumn: target.startColumn,
        endColumn: target.startColumn + target.width - 1,
      },
    ).then(
      () => true,
      (err: unknown) => {
        console.error('queries: the rows below the query could not be read', err)
        return false
      },
    )
    if (!read) return { phase: 'failed', reason: 'target' }
    // What was typed or moved while those rows were read counts: everything above is then asked again.
    const now = isCellEditing(runtime) ? null : presentRange(ctx.tables, place)
    if (!now || a1(now) !== a1(target)) return land(ctx, connection, fetched)
  }
  const insert =
    extra > 0 && (connection.hasTable || !emptyRows(runtime, worksheet, below, extra, target))
  if (insert) {
    // The insert takes whole rows, so a table or query beside this one would be cut through.
    if (splits(ctx.tables, worksheet, connection.sheetName, at, target))
      return { phase: 'failed', reason: 'beside' }
    // A table or PivotTable waiting for the save is named by address, which rows inserted now would not move.
    const journal = state.editJournal
    const waiting =
      journal.pivotAdds.length > 0 ||
      journal.tableAdds.some((add) => add.sheetId === sheetId) ||
      [...journal.tableEdits.values()].some((edit) => edit.sheetId === sheetId && edit.area)
    if (waiting) return { phase: 'failed', reason: 'room' }
  }
  const unit = workbook.getId()
  const history = runtime.univer.__getInjector().get(IUndoRedoService) as unknown as {
    _pitchUndoElement(unit: string): IUndoRedoItem | null
    __tempBatchingUndoRedo(unit: string): { dispose(): void }
  }
  const filter = () => worksheet.getFilter()?.getRange().getRange()
  const filtered = filter()
  const selected = selectedCells(runtime, worksheet).at(-1)
  const previous = history._pitchUndoElement(unit)
  // How many undo mutations the row insert put first in the refresh's undo step.
  let last = 0
  const reshape = async (): Promise<QueryFailure | null> => {
    if (insert) {
      if (!insertRows(runtime, worksheet, at, extra)) return 'room'
      const step = history._pitchUndoElement(unit)
      last = step && step !== previous ? step.undoMutations.length : 0
    }
    if (extra < 0 && connection.hasTable) {
      const shown = workbook.getActiveSheet()
      const range = workbook.getActiveRange()
      workbook.setActiveSheet(worksheet)
      worksheet.getRange(target.startRow, target.startColumn, 1, 1).activate()
      const resized = await resizeTable(ctx.tables, a1(grown)).then(
        () => true,
        (err: unknown) => {
          console.error('queries: the table could not be resized', err)
          return false
        },
      )
      workbook.setActiveSheet(shown)
      if (range) workbook.setActiveRange(range)
      if (!resized) return 'table'
    }
    if (extra !== 0 && place.defined !== undefined)
      moveName(ctx.tables, { ...place, defined: place.defined }, sheetId, grown)
    return null
  }
  // Not beginUndoBatch: its budget for AI changes drops a large step and leaves older entries to run at
  // addresses the inserted rows have moved.
  const batch = history.__tempBatchingUndoRedo(unit)
  const failed = await reshape().finally(() => batch.dispose())
  if (failed) return { phase: 'failed', reason: failed }
  const step = history._pitchUndoElement(unit)
  // Univer undoes a batch in the order it was done. The inserted rows must be taken out last, after the cells
  // around them are restored, or that restore empties the rows that moved back up.
  if (step && step !== previous) step.undoMutations.push(...step.undoMutations.splice(0, last))
  const plan = planTableRefresh(grown, result, {
    headerRows: connection.headerRows,
    totalsRows: connection.totalsRows,
    hasTable: connection.hasTable,
  })
  const cleared: ICellData = { v: null, f: null, si: null, p: null, custom: null }
  const written = await writeRows({
    runtime,
    worksheet,
    current: () =>
      ctx.tables.univerRef.current?.univerAPI
        .getActiveWorkbook()
        ?.getSheetBySheetId(sheetId)
        ?.getSheet() === worksheet.getSheet(),
    row: plan.startRow,
    column: target.startColumn,
    cells: [
      ...plan.values.map((row) =>
        row.map((value): ICellData => ({ v: value, f: null, si: null, p: null })),
      ),
      // Rows that no longer come back.
      ...Array.from({ length: Math.max(0, -extra) }, () =>
        Array.from({ length: target.width }, () => cleared),
      ),
    ],
    inserted: insert ? { start: at, end: at + extra, styles: rowStyles(worksheet, at - 1) } : null,
    step: step && step !== previous ? { item: step, last } : null,
    finish: (item) => {
      const sheet = worksheet.getSheet()
      const book = workbook.getWorkbook()
      if (selected) item.undoMutations.push(followSelectionOperation(selected.range, book, sheet))
      const area = worksheet.getRange(grown.startRow, grown.startColumn, height, grown.width)
      item.redoMutations.push(followSelectionOperation(area.getRange(), book, sheet))
      // The sheet's filter stretches over written rows without an undo of its own.
      const now = filter()
      if (!filtered || !now) return
      const set = (range: typeof now) => ({
        id: 'sheet.mutation.set-filter-range',
        params: { unitId: unit, subUnitId: sheetId, range },
      })
      item.undoMutations.push(set(filtered))
      item.redoMutations.push(set(now))
    },
  })
  if (!written) return { phase: 'failed', reason: 'target' }
  return {
    phase: 'done',
    at: Date.now(),
    rows: result.rows.length,
    dropped: plan.droppedColumns,
    truncated: result.truncated === true,
  }
}
