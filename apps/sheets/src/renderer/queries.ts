/**
 * The refresh of a query: fetch through main, write the rows, and grow or shrink
 * the range the query loads to so that every fetched row lands.
 */
import { IUndoRedoService, type ICellData } from '@univerjs/core'
import {
  planTableRefresh,
  type RefreshTarget,
} from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import type { WorkbookConnection } from '../shared/desktop-api'
import { MAX_SHEET_ROWS } from './formula-cost'
import { finishOpenLoad } from './full-load'
import { ensureSheetFileState } from './univer-sync'
import { growGridTo } from './grid-growth'
import { ensureRowsLoaded, resizeTable } from './table-design-actions'
import { effectiveSheetProtection } from './sheet-protection'
import type { UniverWorksheet } from './univer-state'
import { queriesStore, type QueryState } from './queries-store'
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
  const history = runtime.univer.__getInjector().get(IUndoRedoService) as unknown as {
    _pitchUndoElement(unit: string): { undoMutations: unknown[]; redoMutations: unknown[] } | null
    __tempBatchingUndoRedo(unit: string): { dispose(): void }
  }
  const unit = workbook.getId()
  const filter = () => worksheet.getFilter()?.getRange().getRange()
  const filtered = filter()
  const previous = history._pitchUndoElement(unit)
  // How many undo mutations the row insert put first in the refresh's undo step.
  let inserted = 0
  // One undo takes back the whole refresh: its rows, the inserted ones and the name.
  const write = async (): Promise<QueryState> => {
    // A table can only be resized where the file knows it to be, which unsaved row or column changes move.
    if (extra < 0 && connection.hasTable && state.editJournal.structuralOps.get(sheetId)?.length) {
      return { phase: 'failed', reason: 'table' }
    }
    if (extra > 0) {
      // A table grows by rows inserted above its last data row: it, its totals row and whatever is below it
      // then move as one, here and in the save. A range gets rows below it, only when the cells there hold something.
      const below = target.startRow + target.height
      const at = connection.hasTable ? below - totals - 1 : below
      if (!connection.hasTable) {
        // The grid ends at its row count, and a range past it cannot even be read.
        if (below + extra > MAX_SHEET_ROWS) return { phase: 'failed', reason: 'room' }
        growGridTo(runtime, worksheet, below + extra, worksheet.getMaxColumns())
        // Cells not streamed in yet read as empty, and would be written over.
        const loaded = await ensureRowsLoaded(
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
        if (!loaded) return { phase: 'failed', reason: 'target' }
      }
      if (connection.hasTable || !emptyRows(worksheet, below, extra, target)) {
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
        const rows = worksheet.getMaxRows()
        worksheet.insertRowsBefore(at, extra)
        // A protected sheet or a PivotTable cancels the insert without throwing.
        if (worksheet.getMaxRows() === rows) return { phase: 'failed', reason: 'room' }
        const step = history._pitchUndoElement(unit)
        inserted = step && step !== previous ? step.undoMutations.length : 0
      }
    }
    const plan = planTableRefresh(grown, result, {
      headerRows: connection.headerRows,
      totalsRows: connection.totalsRows,
      hasTable: connection.hasTable,
    })
    if (plan.values.length > 0) {
      const matrix: ICellData[][] = plan.values.map((row) =>
        row.map((value) => ({ v: value, f: null, si: null, p: null })),
      )
      worksheet
        .getRange(plan.startRow, target.startColumn, plan.values.length, target.width)
        .setValues(matrix)
    }
    if (extra < 0) {
      worksheet
        .getRange(target.startRow + height, target.startColumn, -extra, target.width)
        .clearContent()
    }
    if (extra < 0 && connection.hasTable) {
      workbook.setActiveSheet(worksheet)
      worksheet.getRange(target.startRow, target.startColumn, 1, 1).activate()
      const resized = await resizeTable(ctx.tables, a1(grown)).then(
        () => true,
        (err: unknown) => {
          console.error('queries: the table could not be resized', err)
          return false
        },
      )
      if (!resized) return { phase: 'failed', reason: 'table' }
    }
    if (extra !== 0 && place.defined !== undefined)
      moveName(ctx.tables, { ...place, defined: place.defined }, sheetId, grown)
    return {
      phase: 'done',
      at: Date.now(),
      rows: result.rows.length,
      dropped: plan.droppedColumns,
      truncated: result.truncated === true,
    }
  }
  // Not beginUndoBatch: its budget for AI changes drops a large step and leaves older entries to run at
  // addresses the inserted rows have moved.
  const batch = history.__tempBatchingUndoRedo(unit)
  return write().finally(() => {
    const step = history._pitchUndoElement(unit)
    if (step && step !== previous) {
      // Univer undoes a batch in the order it was done. The inserted rows must be taken out last, after the cells
      // written in them are restored, or that restore empties the rows that moved back up.
      step.undoMutations.push(...step.undoMutations.splice(0, inserted))
      // The sheet's filter stretches over written rows without an undo of its own.
      const now = filter()
      if (filtered && now) {
        const set = (range: typeof now) => ({
          id: 'sheet.mutation.set-filter-range',
          params: { unitId: unit, subUnitId: sheetId, range },
        })
        step.undoMutations.push(set(filtered))
        step.redoMutations.push(set(now))
      }
    }
    batch.dispose()
  })
}
