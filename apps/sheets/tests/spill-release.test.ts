import type { ICellData } from '@univerjs/core'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { createEditJournal, recordSetRangeValues, toSaveEdits } from '../src/renderer/edit-journal'
import { SPILL_KEY } from '../src/renderer/formula-spill-ref'
import { installSpillRelease } from '../src/renderer/spill-release'
import {
  journalSuppression,
  type LazyWorkbookState,
  type UniverRuntime,
} from '../src/renderer/univer-state'
import { workbook } from './formula-workbook'

const NEW = '=UNIQUE(A1:A5)'

/** C1 as the installer leaves the first cell of a list Excel spilled to C1:C3; A1:A5 is its input. */
function open() {
  const first: ICellData = { v: 3, custom: { [SPILL_KEY]: [2, 0, 3] } }
  const book = workbook({
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Sheet1',
        rowCount: 9,
        columnCount: 5,
        cellData: {
          0: { 0: { v: 3 }, 2: first },
          1: { 0: { v: 1 }, 2: { v: 1 } },
          2: { 0: { v: 2 }, 2: { v: 2 } },
          3: { 0: { v: 5 }, 2: { v: 'below' } },
          4: { 0: { v: 7 } },
        },
      },
    },
  })
  const journal = createEditJournal()
  const watch = book.api.addEvent(book.api.Event.CommandExecuted, ({ id, params }) => {
    if (id !== 'sheet.mutation.set-range-values' || journalSuppression.active) return
    recordSetRangeValues(journal, 's1', (params as { cellValue: unknown }).cellValue)
  })
  const runtime = { univer: book.univer, univerAPI: book.api } as unknown as UniverRuntime
  const state = { current: { editJournal: journal } as LazyWorkbookState }
  const release = installSpillRelease(runtime, state)
  const active = book.api.getActiveWorkbook()!
  const sheet = active.getActiveSheet()
  return {
    range: (cell: string) => sheet.getRange(cell),
    list: () => sheet.getRange('C1:C4').getValues().flat(),
    undo: () => active.undo(),
    redo: () => active.redo(),
    edits: () =>
      toSaveEdits(journal).map(({ row, column, value, formula }) => [row, column, value, formula]),
    close: () => {
      release.dispose()
      watch.dispose()
      book.dispose()
    },
  }
}

describe('writing over the first cell of a list Excel spilled', () => {
  let book: ReturnType<typeof open>
  beforeEach(() => {
    book = open()
  })
  afterEach(() => book.close())

  const listed = [3, 1, 2, 'below']

  it('takes the old list away for a typed value and gives it back', () => {
    book.range('C1').setValue(9)
    expect(book.list()).toEqual([9, null, null, 'below'])
    book.undo()
    expect(book.list()).toEqual(listed)
    book.redo()
    expect(book.list()).toEqual([9, null, null, 'below'])
  })

  it('saves the new formula and empties the old cells', () => {
    book.range('C1').setValue({ f: NEW })
    expect(book.edits()).toEqual([
      [0, 2, null, NEW],
      [1, 2, null, undefined],
      [2, 2, null, undefined],
    ])
  })

  it('takes the list away again after an undo', () => {
    book.range('C1').setValue(9)
    book.undo()
    book.range('C1').clearContent()
    expect(book.list()).toEqual([null, null, null, 'below'])
    book.undo()
    expect(book.list()).toEqual(listed)
  })

  it('gives the list back after the whole sheet was cleared', () => {
    book.range('A1:E9').clearContent()
    expect(book.list()).toEqual([null, null, null, null])
    book.undo()
    expect(book.list()).toEqual(listed)
  })

  it('leaves a cell of the list the person has typed in', () => {
    book.range('C2').setValue(40)
    book.range('C1').setValue(9)
    expect(book.list()).toEqual([9, 40, null, 'below'])
  })

  it('leaves the list when another of its cells or only a format changes', () => {
    book.range('C3').setValue(8)
    book.range('C1').setFontWeight('bold')
    expect(book.list()).toEqual([3, 1, 8, 'below'])
  })

  it('leaves the list under a formula that may stand for the whole array', () => {
    book.range('C1').setValue({ f: '=A1:A3*2' })
    expect(book.list().slice(1)).toEqual([1, 2, 'below'])
  })

  it('leaves the list when the installer writes the cell', () => {
    journalSuppression.active = true
    book.range('C1').setValue(3)
    journalSuppression.active = false
    expect(book.list()).toEqual(listed)
  })
})
