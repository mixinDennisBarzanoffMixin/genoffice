/**
 * A list Excel spilled is shown from the file: the formula's cell knows its size
 * (`SPILL_KEY`) and the cells below or beside it hold plain values. Writing over
 * or clearing that cell has to take the old list away, as Excel does. Left there,
 * its values stood in the way of the new formula, which then showed and saved #SPILL!.
 */
import {
  ICommandService,
  ObjectMatrix,
  type ICellData,
  type IMutationInfo,
  type IObjectMatrixPrimitiveType,
  type IRange,
  type Nullable,
} from '@univerjs/core'
import {
  ClearSelectionAllCommand,
  ClearSelectionContentCommand,
  SetRangeValuesCommand,
  SetRangeValuesMutation,
  SheetInterceptorService,
  SheetsSelectionsService,
} from '@univerjs/sheets'
import { spillsDynamicArray } from '@genoffice/xlsx-gateway/gateway/future-functions'

import { journalCellContentAt } from './edit-journal'
import { shows } from './formula-kept'
import { SPILL_KEY } from './formula-spill-ref'
import { journalSuppression, type LazyWorkbookState, type UniverRuntime } from './univer-state'

/** On a list value an undo put back: the value, which is no edit of the person's. */
const LISTED_KEY = 'listed'

const EMPTY = { v: null, p: null, t: null, f: null, si: null }

type Cells = ObjectMatrix<Nullable<ICellData>>
type Patch = IObjectMatrixPrimitiveType<Nullable<ICellData>>
interface Target {
  readonly unitId: string
  readonly subUnitId: string
  readonly cellValue?: Patch
  readonly ranges?: IRange[]
}

function patch(cells: readonly { row: number; column: number; cell: ICellData }[]): Patch {
  const found = new ObjectMatrix<Nullable<ICellData>>()
  cells.forEach(({ row, column, cell }) => found.setValue(row, column, cell))
  return found.getMatrix()
}

interface Anchor {
  readonly row: number
  readonly column: number
  readonly size: readonly [rows: number, columns: number, value: ICellData['v']]
}

/** The cells of `at` that show the first value of a stored list. */
function anchors(cells: Cells, at: readonly { row: number; column: number }[]): Anchor[] {
  return at.flatMap(({ row, column }) => {
    const cell = cells.getValue(row, column)
    if (cell?.f || cell?.si) return []
    const size = cell?.custom?.[SPILL_KEY] as Anchor['size'] | undefined
    return cell && size && shows(cell, size[2] === undefined ? null : size[2])
      ? [{ row, column, size }]
      : []
  })
}

/** The cells of a write that get new content. */
function written(patch: Patch) {
  const found: { row: number; column: number }[] = []
  new ObjectMatrix(patch).forValue((row, column, cell) => {
    if (!cell || ['v', 'p', 'f', 'si'].some((name) => name in cell)) found.push({ row, column })
  })
  return found
}

/** The filled cells in `ranges`; a whole selected sheet has far more empty ones. */
function filled(cells: Cells, ranges: readonly IRange[]) {
  const found: { row: number; column: number }[] = []
  cells.forValue((row, column) => {
    // a whole row or column may have no bounds (NaN), which nothing is outside of
    const outside = (range: IRange) =>
      row < range.startRow ||
      row > range.endRow ||
      column < range.startColumn ||
      column > range.endColumn
    if (!ranges.every(outside)) found.push({ row, column })
  })
  return found
}

export function installSpillRelease(
  runtime: UniverRuntime,
  ref: { readonly current: LazyWorkbookState | null },
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const matrix = ({ unitId, subUnitId }: Target) =>
    runtime.univerAPI.getWorkbook(unitId)?.getSheetBySheetId(subUnitId)?.getSheet().getCellMatrix()
  // A written cell has lost its size when the command asks what else to do, and
  // one command can write more than once.
  let before: Anchor[] = []
  const watch = injector.get(ICommandService).beforeCommandExecuted(({ id, params }) => {
    if (id === SetRangeValuesCommand.id) before = []
    // what a load installs is no edit
    if (id !== SetRangeValuesMutation.id || journalSuppression.active) return
    const target = params as Target
    const cells = matrix(target)
    if (cells && target.cellValue) before.push(...anchors(cells, written(target.cellValue)))
  })
  const release = (id: string, params: Target | undefined) => {
    const none = { redos: [], undos: [] }
    const state = ref.current
    const book = runtime.univerAPI.getActiveWorkbook()
    if (!state || !book || journalSuppression.active) return none
    const target = {
      unitId: book.getId(),
      subUnitId: book.getActiveSheet().getSheetId(),
      ...params,
    }
    const cells = matrix(target)
    if (!cells) return none
    const wrote = id === SetRangeValuesCommand.id
    const selected = injector.get(SheetsSelectionsService).getCurrentSelections()
    const found = wrote
      ? before.filter(({ row, column }) => {
          const formula = cells.getValue(row, column)?.f
          // any other formula may still stand for the whole array Excel stored
          return !formula || spillsDynamicArray(formula)
        })
      : anchors(
          cells,
          filled(cells, target.ranges ? target.ranges : selected.map(({ range }) => range)),
        )
    if (found.length === 0) return none
    const listed = found.flatMap(({ row, column, size: [rows, columns] }) =>
      filled(cells, [
        { startRow: row, startColumn: column, endRow: row + rows, endColumn: column + columns },
      ]).flatMap((at) => {
        const cell = cells.getValue(at.row, at.column)
        if (!cell || cell.f || cell.si || (at.row === row && at.column === column)) return []
        if (target.cellValue?.[at.row]?.[at.column]) return []
        const typed =
          journalCellContentAt(state.editJournal, target.subUnitId, at.row, at.column).found &&
          cell.custom?.[LISTED_KEY] !== cell.v
        return typed ? [] : [{ ...at, cell }]
      }),
    )
    const write = (cellValue: Patch): IMutationInfo => ({
      id: SetRangeValuesMutation.id,
      params: { unitId: target.unitId, subUnitId: target.subUnitId, cellValue },
    })
    const gone = listed.map((at) => ({ ...at, cell: EMPTY }))
    // a typed value keeps the cell's `custom`; the command's own undo gives it back whole.
    // The engine forgets a formula whose cell is written without it, and needs no such care.
    const stale = found.flatMap(({ row, column }) => {
      const cell = cells.getValue(row, column)
      const custom = cell?.custom
      if (!wrote || cell?.f || !custom?.[SPILL_KEY]) return []
      const { [SPILL_KEY]: _size, ...rest } = custom
      return [{ row, column, cell: { custom: Object.keys(rest).length > 0 ? rest : null } }]
    })
    const back = listed.map(({ cell: { s: _style, custom, ...content }, ...at }) => ({
      ...at,
      cell: { ...EMPTY, ...content, custom: { ...custom, [LISTED_KEY]: content.v } },
    }))
    return { redos: [write(patch([...gone, ...stale]))], undos: [write(patch(back))] }
  }
  const commands = [
    SetRangeValuesCommand.id,
    ClearSelectionContentCommand.id,
    ClearSelectionAllCommand.id,
  ]
  const hook = injector.get(SheetInterceptorService).interceptCommand({
    getMutations: ({ id, params }) =>
      commands.includes(id) ? release(id, params as Target | undefined) : { redos: [], undos: [] },
  })
  return {
    dispose() {
      watch.dispose()
      hook.dispose()
    },
  }
}
