/**
 * A list Excel spilled is shown from the file: the formula's cell knows its size
 * (`SPILL_KEY`) and the cells below or beside it hold plain values. Writing over
 * or clearing that cell has to take the old list away, as Excel does. Left there,
 * its values stood in the way of the new formula, which then showed and saved #SPILL!.
 * Once a workbook is loaded, the cells of each list are marked in `ICellData.custom`
 * with the value the file has. An undo restores the mark with the cell, and a cell
 * that shows something else is the person's own.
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
  getVisibleRanges,
  SetRangeValuesCommand,
  SetRangeValuesMutation,
  SheetInterceptorService,
  SheetsSelectionsService,
} from '@univerjs/sheets'
import { spillsDynamicArray } from '@genoffice/xlsx-gateway/gateway/future-functions'

import { journalCellContentAt, type EditJournal } from './edit-journal'
import { content, KEPT_KEY, restoredFormula } from './formula-kept'
import { SPILL_KEY } from './formula-spill-ref'
import { journalSuppression, type UniverRuntime } from './univer-state'

const LISTED_KEY = 'listed'

const EMPTY = { v: null, p: null, t: null, f: null, si: null }

type Cells = ObjectMatrix<Nullable<ICellData>>
type Patch = IObjectMatrixPrimitiveType<Nullable<ICellData>>

/** The list a cell belongs to, how far it is from the first cell, and what the file has in it. */
interface Listed {
  readonly list: string
  readonly row: number
  readonly column: number
  readonly value: ReturnType<typeof content>
}

/** The first cell of a stored list, which stands for the formula. */
interface Head {
  readonly list: string
  readonly row: number
  readonly column: number
  readonly rows: number
  readonly columns: number
}

interface Target {
  readonly unitId: string
  readonly subUnitId: string
  readonly cellValue?: Patch
  readonly ranges?: IRange[]
}

function listedIn(cell: Nullable<ICellData>): Listed | undefined {
  return cell?.custom?.[LISTED_KEY] as Listed | undefined
}

function sizeOf(cell: Nullable<ICellData>) {
  return cell?.custom?.[SPILL_KEY] as readonly [rows: number, columns: number] | undefined
}

/** Marks the cells of every list Excel spilled, once a workbook is loaded whole. */
export function markLists(cells: Cells, sheet: string, journal: EditJournal): void {
  cells.forValue((top, left, head) => {
    const size = sizeOf(head)
    if (!size) return
    const list = `${sheet}:${top}:${left}`
    for (let row = 0; row <= size[0]; row += 1)
      for (let column = 0; column <= size[1]; column += 1) {
        const cell = cells.getValue(top + row, left + column)
        const first = row === 0 && column === 0
        if (!cell || cell.f || cell.si || (!first && cell.custom?.[KEPT_KEY])) continue
        const value = content(cell)
        if (value === null) continue
        // typed while the workbook was loading
        if (journalCellContentAt(journal, sheet, top + row, left + column).found) continue
        cell.custom = { ...cell.custom, [LISTED_KEY]: { list, row, column, value } }
      }
  })
}

function headAt(cells: Cells, sheet: string, row: number, column: number): Head[] {
  const cell = cells.getValue(row, column)
  const size = sizeOf(cell)
  const listed = listedIn(cell)
  if (!cell || !size || !listed || !restoredFormula(cell, [sheet, row, column])) return []
  return [{ list: listed.list, row, column, rows: size[0], columns: size[1] }]
}

/** The first cells that `ranges` cover. */
function headsIn(cells: Cells, sheet: string, ranges: readonly IRange[]): Head[] {
  const found: Head[] = []
  cells.forValue((row, column, cell) => {
    // a whole row or column may have no bounds (NaN), which nothing is outside of
    const outside = (range: IRange) =>
      row < range.startRow ||
      row > range.endRow ||
      column < range.startColumn ||
      column > range.endColumn
    if (sizeOf(cell) && !ranges.every(outside)) found.push(...headAt(cells, sheet, row, column))
  })
  return found
}

/** The first cells a write gives new content. */
function headsWritten(cells: Cells, sheet: string, patch: Patch): Head[] {
  const found: Head[] = []
  new ObjectMatrix(patch).forValue((row, column, cell) => {
    if (!cell || ['v', 'p', 'f', 'si'].some((name) => name in cell))
      found.push(...headAt(cells, sheet, row, column))
  })
  return found
}

/** The other cells of a list that still show what the file has in them. */
function rest(cells: Cells, head: Head) {
  const found: { row: number; column: number; cell: ICellData }[] = []
  for (let down = 0; down <= head.rows; down += 1)
    for (let right = down === 0 ? 1 : 0; right <= head.columns; right += 1) {
      const row = head.row + down
      const column = head.column + right
      const cell = cells.getValue(row, column)
      const listed = listedIn(cell)
      if (!cell || !listed || cell.f || cell.si || cell.custom?.[KEPT_KEY]) continue
      if (listed.list !== head.list || listed.row !== down || listed.column !== right) continue
      if (content(cell) === listed.value) found.push({ row, column, cell })
    }
  return found
}

function patch(cells: ReturnType<typeof rest>): Patch {
  const found = new ObjectMatrix<Nullable<ICellData>>()
  cells.forEach(({ row, column, cell }) => found.setValue(row, column, cell))
  return found.getMatrix()
}

export function installSpillRelease(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const matrix = ({ unitId, subUnitId }: Target) =>
    runtime.univerAPI.getWorkbook(unitId)?.getSheetBySheetId(subUnitId)?.getSheet().getCellMatrix()
  // A write has already replaced the first cell when its command asks what else to
  // do. Other commands ask in its name about a write that has not run.
  const wrote = new WeakMap<Patch, Head[]>()
  // The formula engine writes a typed formula itself, from inside the command's own write.
  let command: Head[] = []
  const watch = injector.get(ICommandService).beforeCommandExecuted(({ id, params }) => {
    if (id === SetRangeValuesCommand.id) command = []
    // what a load installs is no edit
    if (id !== SetRangeValuesMutation.id || journalSuppression.active) return
    const target = params as Target
    const cells = matrix(target)
    if (!cells || !target.cellValue) return
    const { cellValue } = target
    command.push(...headsWritten(cells, target.subUnitId, cellValue))
    const heads = command.filter(({ row, column }) => column in (cellValue[row] || {}))
    if (heads.length > 0) wrote.set(cellValue, heads)
  })
  const release = (heads: Head[], cells: Cells, target: Target) => {
    const listed = heads
      .flatMap((head) => rest(cells, head))
      .filter(({ row, column }) => !target.cellValue?.[row]?.[column])
    if (listed.length === 0) return { redos: [], undos: [] }
    const write = (cellValue: Patch): IMutationInfo => ({
      id: SetRangeValuesMutation.id,
      params: { unitId: target.unitId, subUnitId: target.subUnitId, cellValue },
    })
    const back = listed.map(({ cell: { s: _style, ...held }, ...at }) => ({
      ...at,
      cell: { ...EMPTY, ...held },
    }))
    return {
      redos: [write(patch(listed.map((at) => ({ ...at, cell: EMPTY }))))],
      undos: [write(patch(back))],
    }
  }
  const written = (target: Target) => {
    const cells = matrix(target)
    const heads = target.cellValue && wrote.get(target.cellValue)
    if (!cells || !heads) return { redos: [], undos: [] }
    // any other formula may still stand for the whole array Excel stored
    const gone = heads.filter(({ row, column }) => {
      const formula = cells.getValue(row, column)?.f
      return !formula || spillsDynamicArray(formula)
    })
    return release(gone, cells, target)
  }
  const cleared = (params: Partial<Target> | undefined) => {
    const book = runtime.univerAPI.getActiveWorkbook()
    if (!book || journalSuppression.active) return { redos: [], undos: [] }
    const target = {
      unitId: book.getId(),
      subUnitId: book.getActiveSheet().getSheetId(),
      ...params,
    }
    const cells = matrix(target)
    if (!cells) return { redos: [], undos: [] }
    const selected = injector.get(SheetsSelectionsService).getCurrentSelections()
    const ranges = target.ranges ? target.ranges : selected.map(({ range }) => range)
    // the command leaves filtered rows alone
    const visible = getVisibleRanges(ranges, injector, target.unitId, target.subUnitId)
    return release(headsIn(cells, target.subUnitId, visible), cells, target)
  }
  const hook = injector.get(SheetInterceptorService).interceptCommand({
    getMutations: ({ id, params }) => {
      if (id === SetRangeValuesCommand.id) return written(params as Target)
      if (id === ClearSelectionContentCommand.id || id === ClearSelectionAllCommand.id)
        return cleared(params as Partial<Target> | undefined)
      return { redos: [], undos: [] }
    },
  })
  return {
    dispose() {
      watch.dispose()
      hook.dispose()
    },
  }
}
