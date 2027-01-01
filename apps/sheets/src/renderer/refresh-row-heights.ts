/**
 * The row heights a refresh changes, by Univer's own rule for written cells. Univer composes and measures every
 * cell on its own, twice. Here cells of one style on one line are measured once; whatever can change a height in
 * another way (rich or rotated text, merges, validation, conditional formats, spilled values) still goes to Univer.
 */
import {
  BooleanNumber,
  WrapStrategy,
  type ICellData,
  type IRange,
  type IStyleData,
} from '@univerjs/core'
import { FormulaDataModel } from '@univerjs/engine-formula'
import type { UniverRuntime, UniverWorksheet } from './univer-state'
import { createStyleMeasurer, type RowAutoHeight } from './wrap-row-height-batch'

/// Univer's MAXIMUM_ROW_HEIGHT.
const MAX_ROW_HEIGHT_PX = 2000

export interface RowHeights {
  /** The tallest of the given columns in a row, as the cells are now. */
  tallest(row: number, start: number, end: number): number
  /** The height a row takes once its cells are written, when it changes; `before` is what `tallest` said until then. */
  fitted(row: number, start: number, end: number, before: number): RowAutoHeight | null
}

function ruled(worksheet: UniverWorksheet): IRange[] {
  const sheet = worksheet as unknown as {
    getConditionalFormattingRules(): { ranges: IRange[] }[]
    getDataValidations(): { rule: { ranges: IRange[] } }[]
  }
  return [
    ...sheet.getConditionalFormattingRules().flatMap((rule) => rule.ranges),
    ...sheet.getDataValidations().flatMap((item) => item.rule.ranges),
  ]
}

export function rowHeights(runtime: UniverRuntime, worksheet: UniverWorksheet): RowHeights {
  const sheet = worksheet.getSheet()
  const config = sheet.getConfig()
  const measurer = createStyleMeasurer()
  const styles = new Map<string, IStyleData>()
  const special = [...ruled(worksheet), ...sheet.getMergeData()]
  const spilled = runtime.univer.__getInjector().get(FormulaDataModel).getArrayFormulaCellData()[
    sheet.getUnitId()
  ]?.[sheet.getSheetId()]

  const composed = (row: number, column: number, cell: ICellData): IStyleData => {
    const own = cell.s
    const line = sheet.getRowManager().getRow(row)?.s
    if ((own && typeof own === 'object') || (line && typeof line === 'object'))
      return sheet.getComposedCellStyleByCellData(row, column, cell)
    const key = `${column}|${line}|${own}`
    const known = styles.get(key)
    if (known) return known
    const next = sheet.getComposedCellStyleByCellData(row, column, cell)
    styles.set(key, next)
    return next
  }

  const cellHeight = (row: number, column: number): number => {
    const exact =
      spilled?.[row]?.[column] !== undefined ||
      special.some(
        (range) =>
          row >= range.startRow &&
          row <= range.endRow &&
          column >= range.startColumn &&
          column <= range.endColumn,
      )
    if (exact) return sheet.getCellHeight(row, column)
    const cell = sheet.getCellRaw(row, column)
    if (!cell) return 0
    if (cell.p) return sheet.getCellHeight(row, column)
    if (cell.v === undefined || cell.v === null) return 0
    const style = composed(row, column, cell)
    if (style.tr?.a || style.tr?.v) return sheet.getCellHeight(row, column)
    if (style.tb !== WrapStrategy.WRAP) return measurer.height(style, null, 0)
    // A wrapped number breaks as it is shown, which its number format decides.
    if (typeof cell.v !== 'string') return sheet.getCellHeight(row, column)
    const width = config.columnData[column]?.w ?? config.defaultColumnWidth
    return measurer.height(style, cell.v, width)
  }

  const tallest = (row: number, start: number, end: number, empty: number): number => {
    let height = 0
    for (let column = start; column <= end; column += 1)
      height = Math.max(height, cellHeight(row, column) || empty)
    return height
  }

  const whole = (row: number): number => {
    const cells = sheet.getCellMatrix().getMatrix()[row]
    const columns = new Set([...Object.keys(cells ?? {}), ...Object.keys(spilled?.[row] ?? {})])
    return Math.min(
      MAX_ROW_HEIGHT_PX,
      Math.max(
        config.defaultRowHeight,
        ...[...columns].map((column) => cellHeight(row, Number(column))),
      ),
    )
  }

  return {
    tallest: (row, start, end) => tallest(row, start, end, 0),
    fitted(row, start, end, before) {
      // Set by hand: it stays.
      if (sheet.getRowManager().getRow(row)?.ia === BooleanNumber.FALSE) return null
      const current = sheet.getRowHeight(row)
      const next = tallest(row, start, end, config.defaultRowHeight)
      // Something else than these cells made the row taller than they were.
      if (before < current && next < current) return null
      const height = next >= current ? next : whole(row)
      return height === current ? null : { row, autoHeight: height }
    },
  }
}
