/**
 * Data › Queries & Connections: what the pane knows about each query in this
 * session (refreshing, failed and why, refreshed when and how many rows), and
 * the refresh itself — fetch through main, write the rows, and grow or shrink
 * the range the query loads to so that every fetched row lands.
 */
import type { ICellData } from '@univerjs/core'
import {
  a1RangeToTarget,
  planTableRefresh,
  type RefreshTarget,
} from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import { formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'

import type { WorkbookConnection, WorkbookQueriesResult } from '../shared/desktop-api'
import { MAX_SHEET_ROWS } from './formula-cost'
import { growGridTo } from './grid-growth'
import { ensureRowsLoaded, resizeTable, type TableDesignContext } from './table-design-actions'
import { effectiveSheetProtection } from './sheet-protection'
import { univerDefinedNames } from './univer-sync'
import type { UniverWorksheet } from './univer-state'

export type Query = WorkbookQueriesResult[number]

export type QueryFailure =
  | 'blocked'
  | 'room'
  | 'locked'
  | 'insecure'
  | 'unreachable'
  | 'tooLarge'
  | 'status'
  | 'notTable'
  | 'missing'
  | 'empty'
  | 'target'
  | 'table'

export type QueryState =
  | { readonly phase: 'idle' }
  | { readonly phase: 'refreshing' }
  | { readonly phase: 'failed'; readonly reason: QueryFailure; readonly status?: number }
  | { readonly phase: 'done'; readonly at: number; readonly rows: number; readonly range: string }

type Listener = () => void

/// One pane per editor frame: the ribbon's Refresh menu and the pane read and
/// write the same states.
class QueriesStore {
  private open = false
  private states = new Map<string, QueryState>()
  private ranges = new Map<string, string>()
  private version = 0
  private listeners = new Set<Listener>()

  subscribe = (listener: Listener): (() => void) => {
    this.listeners.add(listener)
    return () => void this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  isOpen(): boolean {
    return this.open
  }

  toggle(): void {
    this.open = !this.open
    this.emit()
  }

  show(): void {
    this.open = true
    this.emit()
  }

  close(): void {
    this.open = false
    this.emit()
  }

  state(id: string): QueryState {
    const state = this.states.get(id)
    return state ? state : { phase: 'idle' }
  }

  set(id: string, state: QueryState): void {
    this.states.set(id, state)
    if (state.phase === 'done') this.ranges.set(id, state.range)
    this.emit()
  }

  /// The range a query fills now: a refresh this session may have grown it.
  range(id: string, stored: string): string {
    const range = this.ranges.get(id)
    return range ? range : stored
  }

  /// A query's cells moved without it being refreshed.
  move(id: string, range: string): void {
    this.ranges.set(id, range)
    this.emit()
  }

  private writing: Promise<unknown> = Promise.resolve()

  /// Rows land one query at a time: a row insert moves the ranges the next one reads.
  write<T>(work: () => Promise<T>): Promise<T> {
    const next = this.writing.then(work, work)
    this.writing = next
    return next
  }

  private file: string | undefined

  /// The workbook's session changed. A save reopens the same file, which keeps
  /// the pane and its states; the saved ranges are then the stored ones.
  reopened(file: string | undefined): void {
    this.ranges.clear()
    if (file !== this.file) {
      this.states.clear()
      this.open = false
    }
    this.file = file
    this.emit()
  }

  private emit(): void {
    this.version += 1
    for (const listener of this.listeners) listener()
  }
}

export const queriesStore = new QueriesStore()

/// `'My Sheet'!A1:C21`, the form Go To resolves.
export function qualifiedRange(sheet: string, range: string): string {
  return `'${sheet.replaceAll("'", "''")}'!${range}`
}

/// The refreshable connection behind a listed query, if it is one.
export function connectionOf(
  query: Query,
  connections: readonly WorkbookConnection[],
): WorkbookConnection | undefined {
  return connections.find((c) => c.id === query.id)
}

export interface RefreshContext {
  readonly sessionId: string
  readonly tables: TableDesignContext
  /// Every refreshable query of the workbook: inserting rows for one moves those below it.
  readonly connections: readonly WorkbookConnection[]
}

function a1(target: RefreshTarget): string {
  const start = formatAddress(target.startRow, target.startColumn)
  const end = formatAddress(target.startRow + target.height - 1, target.startColumn + target.width - 1)
  return `${start}:${end}`
}

function emptyRows(worksheet: UniverWorksheet, row: number, count: number, target: RefreshTarget): boolean {
  const values = worksheet.getRange(row, target.startColumn, count, target.width).getValues()
  return values.every((cells) => cells.every((value) => value === null || value === undefined || value === ''))
}

/// Points the query's `ExternalData_N` name at its new range, so the next
/// refresh and the saved file find every row.
function moveName(tables: TableDesignContext, sheet: string, from: string, to: string): void {
  const names = univerDefinedNames(tables.univerRef.current)
  const old = from.replaceAll('$', '').toUpperCase()
  const name = names.find((defined) => {
    const ref = defined.getFormulaOrRefString().replace(/^=/, '')
    const bang = ref.lastIndexOf('!')
    const owner = ref.slice(0, bang).replace(/^'|'$/g, '').replaceAll("''", "'")
    // Queries on other sheets may fill the same cells.
    return (
      /^ExternalData_/i.test(defined.getName()) &&
      owner === sheet &&
      ref.slice(bang + 1).replaceAll('$', '').toUpperCase() === old
    )
  })
  if (!name) return
  const absolute = to
    .split(':')
    .map((cell) => cell.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2'))
    .join(':')
  name.setRef(`${qualifiedRange(sheet, absolute)}`)
}

/**
 * Refreshes one web query. Main resolves the address from the workbook and
 * fetches it; the rows replace the query's range, which grows when more rows
 * come back (rows are inserted when the cells below are taken, as Excel does)
 * and shrinks when fewer do, so no fetched row is dropped and no stale row
 * stays. A ListObject keeps its header cells and its totals row.
 */
export async function refreshQuery(
  ctx: RefreshContext,
  connection: WorkbookConnection,
): Promise<QueryState> {
  const result = await window.desktopApi.refreshWorkbookConnection({
    sessionId: ctx.sessionId,
    connectionId: connection.id,
  })
  if (!result.ok) {
    return result.status === undefined
      ? { phase: 'failed', reason: result.reason }
      : { phase: 'failed', reason: result.reason, status: result.status }
  }
  if (result.headers.length === 0 && result.rows.length === 0) return { phase: 'failed', reason: 'empty' }
  return queriesStore.write(() => land(ctx, connection, result))
}

async function land(
  ctx: RefreshContext,
  listed: WorkbookConnection,
  result: { readonly headers: string[]; readonly rows: string[][] },
): Promise<QueryState> {
  // The range as it is now: an earlier refresh may have grown or moved it.
  const connection = { ...listed, range: queriesStore.range(`connection:${listed.id}`, listed.range) }
  const runtime = ctx.tables.univerRef.current
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getSheetByName(connection.sheetName)
  const target = a1RangeToTarget(connection.range, connection.sheetName)
  if (!runtime || !workbook || !worksheet || !target) return { phase: 'failed', reason: 'target' }
  const preserve = connection.hasTable && connection.headerRows > 0
  const top = preserve ? Math.min(connection.headerRows, target.height) : 0
  const totals = Math.max(0, connection.totalsRows)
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
      for (const other of ctx.connections) {
        if (other.id === connection.id || other.sheetName !== connection.sheetName) continue
        const id = `connection:${other.id}`
        const area = a1RangeToTarget(queriesStore.range(id, other.range), other.sheetName)
        if (area && area.startRow >= at) queriesStore.move(id, a1({ ...area, startRow: area.startRow + extra }))
      }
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
    worksheet.getRange(plan.startRow, target.startColumn, plan.values.length, target.width).setValues(matrix)
  }
  if (extra < 0) {
    worksheet
      .getRange(target.startRow + height, target.startColumn, -extra, target.width)
      .clearContent()
  }
  const range = a1(grown)
  if (extra < 0 && connection.hasTable) {
    workbook.setActiveSheet(worksheet)
    worksheet.getRange(target.startRow, target.startColumn, 1, 1).activate()
    const resized = await resizeTable(ctx.tables, range).then(
      () => true,
      (err: unknown) => {
        console.error('queries: the table could not be resized', err)
        return false
      },
    )
    if (!resized) return { phase: 'failed', reason: 'table' }
  }
  if (extra !== 0 && !connection.hasTable) moveName(ctx.tables, connection.sheetName, connection.range, range)
  // Before the next one in the queue reads it.
  queriesStore.move(`connection:${connection.id}`, range)
  return { phase: 'done', at: Date.now(), rows: result.rows.length, range }
}
