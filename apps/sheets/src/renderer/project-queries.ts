/**
 * A new query over the project's data: loaded into empty cells, and held in the
 * journal until a save writes it into the file.
 */
import type { z } from 'zod'
import type { ICellData } from '@univerjs/core'
import {
  a1RangeToTarget,
  planTableRefresh,
  type RefreshTarget,
} from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import type { WorkbookSaveRequest, projectTargetSchema } from '../shared/desktop-api'
import { recordProjectQuery, type EditJournal } from './edit-journal'
import { MAX_SHEET_ROWS } from './formula-cost'
import { finishOpenLoad } from './full-load'
import { growGridTo } from './grid-growth'
import { ensureRowsLoaded } from './table-design-actions'
import { effectiveSheetProtection } from './sheet-protection'
import { installQueryName, queryDestination, queryAnchors, univerDefinedNames } from './univer-sync'
import type { UniverRuntime } from './univer-state'
import { queriesStore, type QueryState } from './queries-store'
import {
  a1,
  emptyRows,
  queryNames,
  reference,
  sheetTables,
  type RefreshContext,
} from './query-place'

export type ProjectTarget = z.infer<typeof projectTargetSchema>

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
    readonly destination: () => {
      readonly sheet: string
      readonly row: number
      readonly column: number
    } | null
  },
): Promise<QueryState> {
  const found = await queriesStore.read(() => window.desktopApi.loadProjectData(input.data))
  if (!found.ok) return { phase: 'failed', reason: 'data', message: found.message }
  if (found.headers.length === 0) return { phase: 'failed', reason: 'empty' }
  return queriesStore.write(async () => {
    const runtime = ctx.tables.univerRef.current
    if (runtime) {
      await finishOpenLoad(runtime, ctx.tables.lazyWorkbookRef, ctx.tables.setMessage)
      await queryNames(runtime, ctx.tables.lazyWorkbookRef)
    }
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
    if (
      target.startRow + target.height > MAX_SHEET_ROWS ||
      target.startColumn + target.width > MAX_COLUMNS
    ) {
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
    if (taken || !emptyRows(runtime, worksheet, target.startRow, target.height, target)) {
      return { phase: 'failed', reason: 'occupied' }
    }
    const defined = freeName(runtime)
    const values = planTableRefresh(target, found, {
      headerRows: 1,
      totalsRows: 0,
      hasTable: false,
    }).values
    worksheet
      .getRange(target.startRow, target.startColumn, values.length, target.width)
      .setValues(
        values.map((row) =>
          row.map((value): ICellData => ({ v: value, f: null, si: null, p: null })),
        ),
      )
    installQueryName(runtime, { id: sheetId, name: at.sheet }, defined, a1(target))
    recordProjectQuery(state.editJournal, {
      kind: 'add',
      name: input.name,
      defined,
      sheetId,
      data: input.data,
    })
    return {
      phase: 'done',
      at: Date.now(),
      rows: found.rows.length,
      dropped: 0,
      truncated: found.truncated,
    }
  })
}

/// The queries the next save writes: a new one says where its rows are now, and one undone is dropped.
export function pendingQueries(
  runtime: UniverRuntime | null,
  journal: EditJournal,
): WorkbookSaveRequest['projectQueries'] {
  return [...journal.projectQueries.values()].flatMap(
    (change): WorkbookSaveRequest['projectQueries'] => {
      if (change.kind === 'tie') return [change]
      const worksheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(change.sheetId)
      if (!runtime || !worksheet) return []
      const sheet = worksheet.getSheetName()
      const name = queryDestination(runtime, { id: change.sheetId, name: sheet }, change.defined)
      if (!name) return []
      const target = a1RangeToTarget(reference(name.getFormulaOrRefString()).range, sheet)
      if (!target || emptyRows(runtime, worksheet, target.startRow, target.height, target))
        return []
      return [
        {
          kind: 'add',
          name: change.name,
          defined: change.defined,
          sheet,
          range: a1(target),
          data: change.data,
        },
      ]
    },
  )
}
