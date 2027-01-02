/**
 * The selection is a block of cells that the sheet has.
 *
 * The Name Box selects `2:5` without columns and `B:C` without rows: these are NaN, so Delete row
 * threw "Invalid column index" and deleted nothing.
 *
 * Deleting rows or columns leaves the selection as it was, so a long one reached past the last
 * row. Everything that asks for the selected range then threw "Range is out of bounds", and what
 * was still to be done after the delete wasn't done.
 */
import { IUniverInstanceService, UniverInstanceType, type Workbook } from '@univerjs/core'
import { SheetsSelectionsService, type ISelectionWithStyle } from '@univerjs/sheets'

import type { UniverRuntime } from './univer-state'

interface Size {
  readonly rows: number
  readonly columns: number
}

/** What both ends are on an axis of `count` rows or columns; NaN stands for the whole axis. */
function ends(start: number, end: number, count: number): [start: number, end: number] {
  if (Number.isNaN(start) || Number.isNaN(end)) return [0, count - 1]
  return [Math.min(start, count - 1), Math.min(end, count - 1)]
}

/** The cells of `range` that the sheet has, or its last cells when it has none of them. */
export function withinSheet<
  T extends { startRow: number; endRow: number; startColumn: number; endColumn: number },
>(range: T, { rows, columns }: Size): T {
  const isInside =
    range.startRow >= 0 &&
    range.startColumn >= 0 &&
    range.endRow < rows &&
    range.endColumn < columns
  if (isInside) return range
  const [startRow, endRow] = ends(range.startRow, range.endRow, rows)
  const [startColumn, endColumn] = ends(range.startColumn, range.endColumn, columns)
  return { ...range, startRow, endRow, startColumn, endColumn }
}

export function installSelectionBounds(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instances = injector.get(IUniverInstanceService)
  const service = injector.get(SheetsSelectionsService)
  const { getCurrentSelections } = service
  service.getCurrentSelections = function () {
    const selections = getCurrentSelections.call(service)
    const sheet = instances
      .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
      ?.getActiveSheet()
    if (!sheet) return selections
    const size = { rows: sheet.getRowCount(), columns: sheet.getColumnCount() }
    const inside = (selection: ISelectionWithStyle): ISelectionWithStyle => {
      const range = withinSheet(selection.range, size)
      if (range === selection.range) return selection
      if (!selection.primary) return { ...selection, range }
      const [actualRow] = ends(selection.primary.actualRow, selection.primary.actualRow, size.rows)
      const [actualColumn] = ends(
        selection.primary.actualColumn,
        selection.primary.actualColumn,
        size.columns,
      )
      const primary = { ...withinSheet(selection.primary, size), actualRow, actualColumn }
      return { ...selection, range, primary }
    }
    return selections.some((selection) => inside(selection) !== selection)
      ? selections.map(inside)
      : selections
  }
  return {
    dispose() {
      service.getCurrentSelections = getCurrentSelections
    },
  }
}
