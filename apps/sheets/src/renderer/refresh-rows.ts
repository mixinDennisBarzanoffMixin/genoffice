/**
 * Writes the rows of a refresh a part at a time, so that the page answers between the parts. All of them are one
 * undo step. What the person does meanwhile lands as if every row had been there already: the rows an edit touches
 * are written before it, and before anything else that changes the sheet all that are left. The row of the active
 * cell is written when it is selected: a later write under an open cell editor would replace what is typed in it.
 */
import {
  CommandType,
  ICommandService,
  IUndoRedoService,
  type IAccessor,
  type ICellData,
  type ICommand,
  type ICommandInfo,
  type IExecutionOptions,
  type IMutationInfo,
  type IUndoRedoItem,
} from '@univerjs/core'
import {
  SetRangeValuesCommand,
  SetRangeValuesMutation,
  SetRangeValuesUndoMutationFactory,
  SetSelectionsOperation,
  SetWorksheetRowAutoHeightMutation,
  SetWorksheetRowAutoHeightMutationFactory,
  SheetInterceptorService,
  SheetsSelectionsService,
  type ISelectionWithStyle,
  type ISetSelectionsOperationParams,
} from '@univerjs/sheets'
import { afterTask } from './after-task'
import { queriesStore } from './queries-store'
import { rowHeights } from './refresh-row-heights'
import { journalSuppression, type UniverRuntime, type UniverWorksheet } from './univer-state'

/** A refresh of no more cells is one write, as an edit is. */
const WHOLE_CELLS = 6_000
/** The first part of a larger one: nothing is warm yet, so its cells take the longest. */
const FIRST_CELLS = 1_500
const MIN_CELLS = 500
const MAX_CELLS = 60_000
/** How long one part may keep the page busy; the next part is sized by what the last one took. */
const PART_MS = 300

/** Commands that show or select something, whatever the cells hold, or type into the open editor. */
export const VIEWING = new RegExp(
  [
    /^(docs?|formula|ui-sheet)\./,
    /^sheet\.command\.(scroll|set-scroll|move-selection|expand-selection|select-range$|set-worksheet-activate|change-zoom|set-zoom)/,
    /^genoffice\.command\.(select-(sheet-home|row-home|whole-row|whole-column)|expand-(row|sheet)-home|activate-adjacent-sheet)$/,
  ]
    .map((part) => part.source)
    .join('|'),
)

/**
 * Univer names the innermost running command as the trigger of a mutation, and leaves formulas alone when that one
 * only formats. Rows written ahead of such a command carry this name instead.
 */
const LAND_ROWS_COMMAND_ID = 'genoffice.command.land-refresh-rows'

export type RowStyles = Readonly<Record<string, Pick<ICellData, 's'>>>

export interface RefreshRows {
  readonly runtime: UniverRuntime
  readonly worksheet: UniverWorksheet
  /** False once the workbook has been closed or opened again. */
  readonly current: () => boolean
  readonly row: number
  readonly column: number
  readonly cells: readonly (readonly ICellData[])[]
  /** The rows the refresh inserted and what their cells look like. Undo takes them out whole, not emptied first. */
  readonly inserted: {
    readonly start: number
    readonly end: number
    readonly styles: RowStyles
  } | null
  /** What the refresh did before, and how many of its undo mutations have to stay last. */
  readonly step: { readonly item: IUndoRedoItem; readonly last: number } | null
  /** Called with the finished undo step, before anything done after the refresh. */
  readonly finish: (item: IUndoRedoItem) => void
}

interface Span {
  readonly start: number
  readonly end: number
}

/** The rows a cell edit writes, or null when it does not say. */
function touched(params: unknown): Span | null {
  const edit = params as
    { range?: { startRow: number; endRow: number }; value?: unknown } | undefined
  if (edit?.range) return { start: edit.range.startRow, end: edit.range.endRow + 1 }
  return null
}

/** False when the workbook went away before every row was written. */
export async function writeRows(rows: RefreshRows): Promise<boolean> {
  const injector = rows.runtime.univer.__getInjector()
  const commands = injector.get(ICommandService)
  const interceptors = injector.get(SheetInterceptorService)
  const sheet = rows.worksheet.getSheet()
  const unitId = sheet.getUnitId()
  const subUnitId = sheet.getSheetId()
  const width = rows.cells[0] ? rows.cells[0].length : 0
  const end = rows.column + width - 1
  const heights = rowHeights(rows.runtime, rows.worksheet)
  const fresh = (row: number): boolean =>
    rows.inserted !== null && row >= rows.inserted.start && row < rows.inserted.end
  let item = rows.step?.item
  const last = rows.step ? rows.step.last : 0
  let left: Span[] = rows.cells.length
    ? [{ start: rows.row, end: rows.row + rows.cells.length }]
    : []
  let writing = false

  const keep = (undo: IMutationInfo[], redo: IMutationInfo[]): void => {
    if (!item) {
      item = { unitID: unitId, undoMutations: undo, redoMutations: redo }
      injector.get(IUndoRedoService).pushUndoRedo(item)
      return
    }
    item.undoMutations.splice(item.undoMutations.length - last, 0, ...undo)
    item.redoMutations.push(...redo)
  }

  const write = (span: Span): void => {
    const lines = rows.cells
      .slice(span.start - rows.row, span.end - rows.row)
      .map((cells, index) => {
        const row = span.start + index
        const styles = fresh(row) ? rows.inserted?.styles : undefined
        const values = cells.map((cell, offset) => {
          const column = rows.column + offset
          return [column, { ...styles?.[column], ...cell }] as const
        })
        return {
          row,
          value: { ...styles, ...Object.fromEntries(values) },
          before: heights.tallest(row, rows.column, end),
        }
      })
    const matrix = (list: typeof lines) =>
      Object.fromEntries(list.map((line) => [line.row, line.value]))
    const params = { unitId, subUnitId, cellValue: matrix(lines) }
    const kept = lines.filter((line) => !fresh(line.row))
    const old = kept.length
      ? SetRangeValuesUndoMutationFactory(injector as IAccessor, {
          unitId,
          subUnitId,
          cellValue: matrix(kept),
        })
      : null
    commands.syncExecuteCommand(SetRangeValuesMutation.id, params)
    // What Univer's own command does with a written cell besides: links, formats and the like.
    const more = interceptors.onCommandExecute({ id: SetRangeValuesCommand.id, params })
    for (const redo of more.redos) commands.syncExecuteCommand(redo.id, redo.params)
    const info = {
      unitId,
      subUnitId,
      rowsAutoHeightInfo: lines.flatMap((line) => {
        const fitted = heights.fitted(line.row, rows.column, end, line.before)
        return fitted ? [fitted] : []
      }),
    }
    // Univer walks the whole sheet for each write, also for one of no cells.
    const undo = [...(old ? [{ id: SetRangeValuesMutation.id, params: old }] : []), ...more.undos]
    const redo = [{ id: SetRangeValuesMutation.id, params }, ...more.redos]
    if (info.rowsAutoHeightInfo.length > 0) {
      const id = SetWorksheetRowAutoHeightMutation.id
      undo.push({ id, params: SetWorksheetRowAutoHeightMutationFactory(info, sheet) })
      redo.push({ id, params: info })
      commands.syncExecuteCommand(id, info)
    }
    keep(undo, redo)
  }

  /** Writes those of the given rows that are still to come. */
  const take = (span: Span): void => {
    const due = left.flatMap((open) => {
      const part = { start: Math.max(open.start, span.start), end: Math.min(open.end, span.end) }
      return part.start < part.end ? [part] : []
    })
    if (due.length === 0) return
    left = left
      .flatMap((open) => [
        { start: open.start, end: Math.min(open.end, span.start) },
        { start: Math.max(open.start, span.end), end: open.end },
      ])
      .filter((part) => part.start < part.end)
    writing = true
    try {
      commands.syncExecuteCommand(LAND_ROWS_COMMAND_ID, { due })
    } finally {
      writing = false
    }
    if (left.length === 0 && item) rows.finish(item)
  }

  const land: ICommand<{ due: Span[] }> = {
    id: LAND_ROWS_COMMAND_ID,
    type: CommandType.COMMAND,
    handler: (_, params) => {
      params?.due.forEach(write)
      return true
    },
  }
  const landing = commands.registerCommand(land)

  const all = (): void => take({ start: 0, end: Infinity })

  const selected = (selections: readonly Pick<ISelectionWithStyle, 'primary'>[]): void => {
    for (const { primary } of selections)
      if (primary) take({ start: primary.actualRow, end: primary.actualRow + 1 })
  }

  const ahead = commands.beforeCommandExecuted(
    (info: ICommandInfo, options?: IExecutionOptions) => {
      if (writing || left.length === 0) return
      if (info.id === SetSelectionsOperation.id && rows.current()) {
        const params = info.params as ISetSelectionsOperationParams
        return params.subUnitId === subUnitId ? selected(params.selections) : undefined
      }
      if (info.type !== CommandType.COMMAND) return
      if (journalSuppression.active || options?.fromFormula || VIEWING.test(info.id)) return
      if (!rows.current()) return
      if (info.id !== SetRangeValuesCommand.id) return all()
      const params = info.params as { subUnitId?: string } | undefined
      if (params?.subUnitId !== undefined && params.subUnitId !== subUnitId) return
      const span = touched(params)
      return span ? take(span) : all()
    },
  )
  const run = async (): Promise<boolean> => {
    if (left.length === 0 && item) rows.finish(item)
    const whole = rows.cells.length * width <= WHOLE_CELLS
    let size = whole ? WHOLE_CELLS : FIRST_CELLS
    if (!whole) {
      const selections = injector.get(SheetsSelectionsService).getWorkbookSelections(unitId)
      selected(selections.getSelectionsOfWorksheet(subUnitId))
      await afterTask()
    }
    for (let next = left[0]; next; next = left[0]) {
      if (!rows.current()) return false
      const began = performance.now()
      take({ start: next.start, end: next.start + Math.max(1, Math.floor(size / width)) })
      size = Math.min(
        MAX_CELLS,
        Math.max(MIN_CELLS, (size * PART_MS) / Math.max(1, performance.now() - began)),
      )
      if (left.length > 0) await afterTask()
    }
    return true
  }
  queriesStore.rest = () => {
    if (rows.current()) all()
  }
  return run().finally(() => {
    queriesStore.rest = null
    ahead.dispose()
    landing.dispose()
  })
}
