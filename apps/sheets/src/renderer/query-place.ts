/**
 * Where a query's rows are in the sheet, and the names Univer holds them by.
 */
import {
  a1RangeToTarget,
  type RefreshTarget,
} from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import type { WorkbookConnection } from '../shared/desktop-api'
import { fileTableId } from './file-tables'
import type { TableDesignContext } from './table-design-actions'
import {
  installQueryNames,
  queryDestination,
  queryAnchors,
  univerDefinedNames,
} from './univer-sync'
import type { LazyWorkbookState, UniverRuntime, UniverWorksheet } from './univer-state'
import type { Query } from './queries-store'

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

export interface SheetTable {
  readonly id: string
  readonly range: {
    readonly startRow: number
    readonly endRow: number
    readonly startColumn: number
    readonly endColumn: number
  }
}

export function sheetTables(worksheet: UniverWorksheet): SheetTable[] {
  return (worksheet as unknown as { getSubTableInfos(): SheetTable[] }).getSubTableInfos()
}

/// A defined name's `'My Sheet'!$A$1:$B$4`, split.
export function reference(formula: string): { sheet: string; range: string } {
  const ref = formula.replace(/^=/, '')
  const bang = ref.lastIndexOf('!')
  return {
    sheet: ref.slice(0, bang).replace(/^'|'$/g, '').replaceAll("''", "'"),
    range: ref
      .slice(bang + 1)
      .replaceAll('$', '')
      .toUpperCase(),
  }
}

/**
 * Where a query's rows are now, as the sheet holds them: its table, or else its
 * defined name. Rows inserted, deleted, undone and redone move both, so nothing
 * keeps a copy of the range. Null when the sheet no longer holds either.
 */
export function presentRange(tables: TableDesignContext, place: QueryPlace): RefreshTarget | null {
  const worksheet = tables.univerRef.current?.univerAPI
    .getActiveWorkbook()
    ?.getSheetByName(place.sheet)
  const state = tables.lazyWorkbookRef.current
  if (!worksheet || !state) return null
  const sheetId = worksheet.getSheetId()
  if (place.table === undefined) {
    if (place.defined === undefined) return null
    const name = queryDestination(
      tables.univerRef.current,
      { id: sheetId, name: place.sheet },
      place.defined,
    )
    return name ? a1RangeToTarget(reference(name.getFormulaOrRefString()).range, place.sheet) : null
  }
  const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
  if (!sheet) return null
  const id = fileTableId(
    sheetId,
    sheet.tables.findIndex((table) => table.name === place.table),
  )
  const found = sheetTables(worksheet).find((table) => table.id === id)
  if (!found) return null
  // Univer's table ends above the totals row.
  return a1RangeToTarget(
    `${formatAddress(found.range.startRow, found.range.startColumn)}:${formatAddress(found.range.endRow + place.totalsRows, found.range.endColumn)}`,
    place.sheet,
  )
}

/// Whether rows inserted at `at` would land inside another table or query than the one at `own`.
export function splits(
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
      ...univerDefinedNames(tables.univerRef.current).filter((defined) =>
        /^ExternalData_/i.test(defined.getName()),
      ),
      ...queryAnchors(tables.univerRef.current).map((anchor) => anchor.defined),
    ].flatMap((defined) => {
      const found = reference(defined.getFormulaOrRefString())
      const scope = defined.getLocalSheetId()
      if (
        scope === undefined || scope === 'AllDefaultWorkbook'
          ? found.sheet !== sheet
          : scope !== sheetId
      )
        return []
      const area = a1RangeToTarget(found.range, sheet)
      if (!area) return []
      return [
        {
          startRow: area.startRow,
          endRow: area.startRow + area.height - 1,
          startColumn: area.startColumn,
        },
      ]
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
  const end = formatAddress(
    target.startRow + target.height - 1,
    target.startColumn + target.width - 1,
  )
  return `${start}:${end}`
}

/// Read from the cells as they are stored, and from what array formulas spill: a refresh looks at a lot of them.
export function emptyRows(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  row: number,
  count: number,
  target: RefreshTarget,
): boolean {
  const sheet = worksheet.getSheet()
  const cells = sheet.getCellMatrix().getMatrix()
  const spilled = runtime.univer.__getInjector().get(FormulaDataModel).getArrayFormulaCellData()[
    sheet.getUnitId()
  ]?.[sheet.getSheetId()]
  const columns = Array.from({ length: target.width }, (_, index) => target.startColumn + index)
  for (let at = row; at < row + count; at += 1) {
    const taken = columns.some((column) =>
      [cells[at]?.[column], spilled?.[at]?.[column]].some(
        (cell) =>
          cell?.p ||
          cell?.f ||
          cell?.si ||
          (cell?.v !== undefined && cell.v !== null && cell.v !== ''),
      ),
    )
    if (taken) return false
  }
  return true
}

/// Points the query's defined name at its new range, so the next refresh and the saved file find every row.
export function moveName(
  tables: TableDesignContext,
  place: QueryPlace & { readonly defined: string },
  sheetId: string,
  to: RefreshTarget,
): void {
  const name = queryDestination(
    tables.univerRef.current,
    { id: sheetId, name: place.sheet },
    place.defined,
  )
  if (!name) return
  const absolute = a1(to)
    .split(':')
    .map((cell) => cell.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2'))
    .join(':')
  name.setRef(`${qualifiedRange(place.sheet, absolute)}`)
}

const names = new WeakMap<LazyWorkbookState, Promise<void>>()

/** Has Univer hold where this opening of the workbook's queries load, read once. */
export function queryNames(
  runtime: UniverRuntime,
  ref: { readonly current: LazyWorkbookState | null },
): Promise<void> {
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
