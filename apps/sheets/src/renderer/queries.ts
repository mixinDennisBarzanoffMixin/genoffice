/**
 * Data › Queries & Connections: what the pane knows about each query in this
 * session (refreshing, failed and why, refreshed when and how many rows), and
 * the refresh itself — fetch through main, write the rows, and grow or shrink
 * the range the query loads to so that every fetched row lands.
 */
import { IUndoRedoService, type ICellData } from '@univerjs/core'
import type { z } from 'zod'
import {
  a1RangeToTarget,
  planTableRefresh,
  type RefreshTarget,
} from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import { formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'

import type {
  WorkbookConnection,
  WorkbookQueriesResult,
  WorkbookSaveRequest,
  projectTargetSchema,
} from '../shared/desktop-api'
import { recordProjectQuery, type EditJournal } from './edit-journal'
import { MAX_SHEET_ROWS } from './formula-cost'
import { growGridTo } from './grid-growth'
import { fileTableId } from './file-tables'
import { ensureRowsLoaded, resizeTable, type TableDesignContext } from './table-design-actions'
import { effectiveSheetProtection } from './sheet-protection'
import {
  installQueryName,
  installQueryNames,
  queryAnchors,
  queryDestination,
  univerDefinedNames,
} from './univer-sync'
import type { LazyWorkbookState, UniverRuntime, UniverWorksheet } from './univer-state'

export type Query = WorkbookQueriesResult[number]
export type ProjectTarget = z.infer<typeof projectTargetSchema>

export type QueryFailure =
  | 'blocked'
  | 'room'
  | 'beside'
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
  | 'occupied'
  | 'columns'
  | 'data'

export type QueryState =
  | { readonly phase: 'idle' }
  | { readonly phase: 'refreshing' }
  /// `message` is the data service's own, written for the person who asked.
  | { readonly phase: 'failed'; readonly reason: QueryFailure; readonly status?: number; readonly message?: string }
  /// `dropped` counts fetched columns the query has no room for.
  | {
      readonly phase: 'done'
      readonly at: number
      readonly rows: number
      readonly dropped: number
      /// The data holds more rows than one query loads.
      readonly truncated: boolean
    }

type Listener = () => void

/// One pane per editor frame: the ribbon's Refresh menu and the pane read and
/// write the same states.
class QueriesStore {
  private open = false
  private states = new Map<string, QueryState>()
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
    this.emit()
  }

  private writing: Promise<unknown> = Promise.resolve()

  private reading: Promise<unknown> = Promise.resolve()

  /// Project data is read one query at a time: the data service admits few calls at once on a connection.
  read<T>(work: () => Promise<T>): Promise<T> {
    const next = this.reading.then(work, work)
    this.reading = next
    return next
  }

  /// Rows land one query at a time: a row insert moves what the next one reads.
  write<T>(work: () => Promise<T>): Promise<T> {
    const next = this.writing.then(work, work)
    this.writing = next
    return next
  }

  private file: string | undefined

  /// The workbook's session changed. A save reopens the same file, which keeps
  /// the pane and its states.
  reopened(file: string | undefined): void {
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
}

/// What holds a query's rows in the sheet.
export interface QueryPlace {
  readonly sheet: string
  readonly table?: string | undefined
  readonly defined?: string | undefined
  readonly totalsRows: number
}

interface SheetTable {
  readonly id: string
  readonly range: { readonly startRow: number; readonly endRow: number; readonly startColumn: number; readonly endColumn: number }
}

function sheetTables(worksheet: UniverWorksheet): SheetTable[] {
  return (worksheet as unknown as { getSubTableInfos(): SheetTable[] }).getSubTableInfos()
}

/// A defined name's `'My Sheet'!$A$1:$B$4`, split.
function reference(formula: string): { sheet: string; range: string } {
  const ref = formula.replace(/^=/, '')
  const bang = ref.lastIndexOf('!')
  return {
    sheet: ref.slice(0, bang).replace(/^'|'$/g, '').replaceAll("''", "'"),
    range: ref.slice(bang + 1).replaceAll('$', '').toUpperCase(),
  }
}

/**
 * Where a query's rows are now, as the sheet holds them: its table, or else its
 * defined name. Rows inserted, deleted, undone and redone move both, so nothing
 * keeps a copy of the range. Null when the sheet no longer holds either.
 */
export function presentRange(tables: TableDesignContext, place: QueryPlace): RefreshTarget | null {
  const worksheet = tables.univerRef.current?.univerAPI.getActiveWorkbook()?.getSheetByName(place.sheet)
  const state = tables.lazyWorkbookRef.current
  if (!worksheet || !state) return null
  const sheetId = worksheet.getSheetId()
  if (place.table === undefined) {
    if (place.defined === undefined) return null
    const name = queryDestination(tables.univerRef.current, { id: sheetId, name: place.sheet }, place.defined)
    return name ? a1RangeToTarget(reference(name.getFormulaOrRefString()).range, place.sheet) : null
  }
  const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
  if (!sheet) return null
  const id = fileTableId(sheetId, sheet.tables.findIndex((table) => table.name === place.table))
  const found = sheetTables(worksheet).find((table) => table.id === id)
  if (!found) return null
  // Univer's table ends above the totals row.
  return a1RangeToTarget(
    `${formatAddress(found.range.startRow, found.range.startColumn)}:${formatAddress(found.range.endRow + place.totalsRows, found.range.endColumn)}`,
    place.sheet,
  )
}

/// Whether rows inserted at `at` would land inside another table or query than the one at `own`.
function splits(
  tables: TableDesignContext,
  worksheet: UniverWorksheet,
  sheet: string,
  at: number,
  own: RefreshTarget,
): boolean {
  const sheetId = worksheet.getSheetId()
  const areas = [
    ...sheetTables(worksheet).map((table) => table.range),
    ...[
      ...univerDefinedNames(tables.univerRef.current).filter((defined) => /^ExternalData_/i.test(defined.getName())),
      ...queryAnchors(tables.univerRef.current).map((anchor) => anchor.defined),
    ].flatMap((defined) => {
      const found = reference(defined.getFormulaOrRefString())
      const scope = defined.getLocalSheetId()
      if (scope === undefined || scope === 'AllDefaultWorkbook' ? found.sheet !== sheet : scope !== sheetId) return []
      const area = a1RangeToTarget(found.range, sheet)
      if (!area) return []
      return [{ startRow: area.startRow, endRow: area.startRow + area.height - 1, startColumn: area.startColumn }]
    }),
  ]
  return areas.some(
    (area) =>
      (area.startRow !== own.startRow || area.startColumn !== own.startColumn) &&
      area.startRow < at &&
      area.endRow >= at,
  )
}

export function a1(target: RefreshTarget): string {
  const start = formatAddress(target.startRow, target.startColumn)
  const end = formatAddress(target.startRow + target.height - 1, target.startColumn + target.width - 1)
  return `${start}:${end}`
}

function emptyRows(worksheet: UniverWorksheet, row: number, count: number, target: RefreshTarget): boolean {
  const values = worksheet.getRange(row, target.startColumn, count, target.width).getValues()
  return values.every((cells) => cells.every((value) => value === null || value === undefined || value === ''))
}

/// Points the query's defined name at its new range, so the next refresh and the saved file find every row.
function moveName(
  tables: TableDesignContext,
  place: QueryPlace & { readonly defined: string },
  sheetId: string,
  to: RefreshTarget,
): void {
  const name = queryDestination(tables.univerRef.current, { id: sheetId, name: place.sheet }, place.defined)
  if (!name) return
  const absolute = a1(to)
    .split(':')
    .map((cell) => cell.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2'))
    .join(':')
  name.setRef(`${qualifiedRange(place.sheet, absolute)}`)
}

const names = new WeakMap<LazyWorkbookState, Promise<void>>()

/** Has Univer hold where this opening of the workbook's queries load, read once. */
export function queryNames(runtime: UniverRuntime, ref: { readonly current: LazyWorkbookState | null }): Promise<void> {
  const state = ref.current
  if (!state) return Promise.resolve()
  const known = names.get(state)
  if (known) return known
  const next = window.desktopApi.readWorkbookQueries({ sessionId: state.file.sessionId }).then(
    (queries) => {
      // The workbook may have been closed or reopened while its queries were read.
      if (ref.current === state) installQueryNames(runtime, state, queries)
    },
    (err: unknown) => {
      names.delete(state)
      throw err
    },
  )
  names.set(state, next)
  return next
}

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
  if (result.headers.length === 0 && result.rows.length === 0) return { phase: 'failed', reason: 'empty' }
  return queriesStore.write(() => land(ctx, connection, result))
}

/// The fetched columns in the order of a table's own header cells, which a refresh keeps. Null when the
/// table has a column the data lacks: its rows would land under the wrong names.
function underHeaders(worksheet: UniverWorksheet, target: RefreshTarget, header: number, result: Fetched): Fetched | null {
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
  // The workbook as it is now: a save during the fetch reopened it under a new session.
  if (connection.table === undefined && runtime) await queryNames(runtime, ctx.tables.lazyWorkbookRef)
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getSheetByName(connection.sheetName)
  const place = { ...connection, sheet: connection.sheetName, totalsRows: Math.max(0, connection.totalsRows) }
  // Read here, in turn: earlier refreshes, saves, edits and undo have all moved the sheet itself.
  const target = presentRange(ctx.tables, place)
  if (!runtime || !workbook || !worksheet || !target) return { phase: 'failed', reason: 'target' }
  const preserve = connection.hasTable && connection.headerRows > 0
  const top = preserve ? Math.min(connection.headerRows, target.height) : 0
  // A web page's columns are the query's own; a database table tied to other data may not be.
  const result = preserve && connection.kind === 'project' ? underHeaders(worksheet, target, top, fetched) : fetched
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
        if (splits(ctx.tables, worksheet, connection.sheetName, at, target)) return { phase: 'failed', reason: 'beside' }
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
      worksheet.getRange(plan.startRow, target.startColumn, plan.values.length, target.width).setValues(matrix)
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
    if (extra !== 0 && place.defined !== undefined) moveName(ctx.tables, { ...place, defined: place.defined }, sheetId, grown)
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

const MAX_COLUMNS = 16_384

/// The next `ExternalData_N` no query of this workbook loads to.
function freeName(runtime: UniverRuntime): string {
  const used = [
    ...univerDefinedNames(runtime).map((defined) => defined.getName()),
    ...queryAnchors(runtime).map((anchor) => anchor.name),
  ].map((name) => Number(/^ExternalData_(\d+)$/i.exec(name)?.[1]))
  return `ExternalData_${Math.max(0, ...used.filter(Number.isFinite)) + 1}`
}

/**
 * Loads project data into empty cells as a new query. The journal holds it for
 * the next save, which writes the connection and the name its rows are found by.
 */
export async function addQuery(
  ctx: RefreshContext,
  input: {
    readonly name: string
    readonly data: ProjectTarget
    /// Asked once the rows are here, so a failed read adds no sheet.
    readonly destination: () => { readonly sheet: string; readonly row: number; readonly column: number } | null
  },
): Promise<QueryState> {
  const found = await queriesStore.read(() => window.desktopApi.loadProjectData(input.data))
  if (!found.ok) return { phase: 'failed', reason: 'data', message: found.message }
  if (found.headers.length === 0) return { phase: 'failed', reason: 'empty' }
  return queriesStore.write(async () => {
    const runtime = ctx.tables.univerRef.current
    if (runtime) await queryNames(runtime, ctx.tables.lazyWorkbookRef)
    const state = ctx.tables.lazyWorkbookRef.current
    const at = input.destination()
    const worksheet = at && runtime?.univerAPI.getActiveWorkbook()?.getSheetByName(at.sheet)
    if (!runtime || !at || !worksheet || !state) return { phase: 'failed', reason: 'target' }
    const sheetId = worksheet.getSheetId()
    // A sheet this session added has no protection to read yet.
    const protection = effectiveSheetProtection(state, sheetId)
    if (protection?.protected) return { phase: 'failed', reason: 'locked' }
    const target: RefreshTarget = {
      sheetName: at.sheet,
      startRow: at.row,
      startColumn: at.column,
      height: found.rows.length + 1,
      width: found.headers.length,
    }
    if (target.startRow + target.height > MAX_SHEET_ROWS || target.startColumn + target.width > MAX_COLUMNS) {
      return { phase: 'failed', reason: 'room' }
    }
    growGridTo(
      runtime,
      worksheet,
      Math.max(worksheet.getMaxRows(), target.startRow + target.height),
      Math.max(worksheet.getMaxColumns(), target.startColumn + target.width),
    )
    if (!state.editJournal.sheets.added.has(sheetId)) {
      await ensureRowsLoaded(
        ctx.tables,
        { runtime, state, worksheet, sheetId },
        {
          startRow: target.startRow,
          endRow: target.startRow + target.height - 1,
          startColumn: target.startColumn,
          endColumn: target.startColumn + target.width - 1,
        },
      )
    }
    const taken = sheetTables(worksheet).some(
      ({ range }) =>
        range.startRow < target.startRow + target.height &&
        range.endRow >= target.startRow &&
        range.startColumn < target.startColumn + target.width &&
        range.endColumn >= target.startColumn,
    )
    if (taken || !emptyRows(worksheet, target.startRow, target.height, target)) {
      return { phase: 'failed', reason: 'occupied' }
    }
    const defined = freeName(runtime)
    const values = planTableRefresh(target, found, { headerRows: 1, totalsRows: 0, hasTable: false }).values
    worksheet
      .getRange(target.startRow, target.startColumn, values.length, target.width)
      .setValues(values.map((row) => row.map((value): ICellData => ({ v: value, f: null, si: null, p: null }))))
    installQueryName(runtime, { id: sheetId, name: at.sheet }, defined, a1(target))
    recordProjectQuery(state.editJournal, { kind: 'add', name: input.name, defined, sheetId, data: input.data })
    return { phase: 'done', at: Date.now(), rows: found.rows.length, dropped: 0, truncated: found.truncated }
  })
}

/// The queries the next save writes: a new one says where its rows are now, and one undone is dropped.
export function pendingQueries(
  runtime: UniverRuntime | null,
  journal: EditJournal,
): WorkbookSaveRequest['projectQueries'] {
  return [...journal.projectQueries.values()].flatMap((change): WorkbookSaveRequest['projectQueries'] => {
    if (change.kind === 'tie') return [change]
    const worksheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(change.sheetId)
    if (!worksheet) return []
    const sheet = worksheet.getSheetName()
    const name = queryDestination(runtime, { id: change.sheetId, name: sheet }, change.defined)
    if (!name) return []
    const target = a1RangeToTarget(reference(name.getFormulaOrRefString()).range, sheet)
    if (!target || emptyRows(worksheet, target.startRow, target.height, target)) return []
    return [{ kind: 'add', name: change.name, defined: change.defined, sheet, range: a1(target), data: change.data }]
  })
}
