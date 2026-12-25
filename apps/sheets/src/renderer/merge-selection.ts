/**
 * A selection never cuts through a merged cell, as in Excel. Clicking and
 * dragging in the grid already select whole merges, but a reference typed in
 * the Name Box selects exactly its cells: E5 of a merged E5:F6 boxed E5 alone.
 */
import { ICommandService, IUniverInstanceService, RANGE_TYPE, UniverInstanceType } from '@univerjs/core'
import type { Workbook } from '@univerjs/core'
import { SetSelectionsOperation, alignToMergedCellsBorders } from '@univerjs/sheets'
import type { ISetSelectionsOperationParams } from '@univerjs/sheets'

import type { UniverRuntime } from './univer-state'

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
      const at = selection.range
      // whole rows and columns keep the headers the user picked
      if (at.rangeType !== undefined && at.rangeType !== RANGE_TYPE.NORMAL) continue
      // the alignment walks every cell, and a drag runs this on each move
      if (!sheet.getMergedCellRange(at.startRow, at.startColumn, at.endRow, at.endColumn).length) continue
      // mutated in place: the Name Box scrolls to this same object afterwards
      selection.range = alignToMergedCellsBorders(at, sheet, true)
    }
  })
}
