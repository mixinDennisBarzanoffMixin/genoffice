/**
 * A selection never cuts through a merged cell, as in Excel. Clicking and
 * dragging in the grid already select whole merges, but the Name Box (and
 * defined names) select exactly the typed reference: E5 of a merged E5:F6
 * boxed E5 alone.
 */
import { ICommandService, IUniverInstanceService, RANGE_TYPE, UniverInstanceType } from '@univerjs/core'
import type { IRange, Workbook } from '@univerjs/core'
import { SetSelectionsOperation } from '@univerjs/sheets'
import type { ISetSelectionsOperationParams } from '@univerjs/sheets'

import type { UniverRuntime } from './univer-state'

/** `range` grown until no merge `touching` it reaches outside; merges pulled in can pull in more. */
export function coverMerges(range: IRange, touching: (range: IRange) => readonly IRange[]): IRange {
  const grown = touching(range).reduce(
    (all, merge) => ({
      ...all,
      startRow: Math.min(all.startRow, merge.startRow),
      startColumn: Math.min(all.startColumn, merge.startColumn),
      endRow: Math.max(all.endRow, merge.endRow),
      endColumn: Math.max(all.endColumn, merge.endColumn),
    }),
    range,
  )
  if (
    grown.startRow === range.startRow &&
    grown.startColumn === range.startColumn &&
    grown.endRow === range.endRow &&
    grown.endColumn === range.endColumn
  ) {
    return range
  }
  return coverMerges(grown, touching)
}

export function installMergeSelection(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  return injector.get(ICommandService).beforeCommandExecuted((command) => {
    if (command.id !== SetSelectionsOperation.id) return
    const params = command.params as ISetSelectionsOperationParams
    const sheet = injector
      .get(IUniverInstanceService)
      .getUnit<Workbook>(params.unitId, UniverInstanceType.UNIVER_SHEET)
      ?.getSheetBySheetId(params.subUnitId)
    if (!sheet) return
    for (const selection of params.selections) {
      // whole rows and columns keep the headers the user picked
      const type = selection.range.rangeType
      if (type !== undefined && type !== RANGE_TYPE.NORMAL) continue
      // mutated in place: the Name Box scrolls to this same object afterwards
      selection.range = coverMerges(selection.range, (range) =>
        sheet.getMergedCellRange(range.startRow, range.startColumn, range.endRow, range.endColumn),
      )
    }
  })
}
