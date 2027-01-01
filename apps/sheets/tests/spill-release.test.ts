// @vitest-environment jsdom
import type { ICellData } from '@univerjs/core'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { createEditJournal, recordSetRangeValues, toSaveEdits } from '../src/renderer/edit-journal'
import { installKeptFormulas, keptFormula } from '../src/renderer/formula-kept'
import { SPILL_KEY } from '../src/renderer/formula-spill-ref'
import { installSpillRelease, markLists } from '../src/renderer/spill-release'
import { journalSuppression, type UniverRuntime } from '../src/renderer/univer-state'
import { applyJournalOverlay } from '../src/renderer/univer-sync'
import { workbook } from './formula-workbook'

const NEW = '=UNIQUE(A1:A5)'

/** A list Excel spilled to C1:C3 as a loaded workbook holds it, over A1:A5; the second sheet has plain values there. */
function open() {
  const first = (): ICellData => ({
    v: 3,
    custom: {
      ...keptFormula({ formula: 'UNIQUE(A1:A4)', value: 3, array: true, home: ['s1', 0, 2] }),
      [SPILL_KEY]: [2, 0, 3],
    },
  })
  const book = workbook({
    id: 'wb',
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Sheet1',
        rowCount: 9,
        columnCount: 5,
        cellData: {
          0: { 0: { v: 3 }, 2: first() },
          1: { 0: { v: 1 }, 2: { v: 1 } },
          2: { 0: { v: 2 }, 2: { v: 2 } },
          3: { 0: { v: 5 }, 2: { v: 'below' } },
          4: { 0: { v: 7 } },
        },
      },
      s2: {
        id: 's2',
        name: 'Sheet2',
        rowCount: 9,
        columnCount: 5,
        cellData: { 0: { 2: { v: 100 } }, 1: { 2: { v: 1 } }, 2: { 2: { v: 2 } } },
      },
    },
  })
  const journal = createEditJournal()
  const watch = book.api.addEvent(book.api.Event.CommandExecuted, ({ id, params }) => {
    if (id !== 'sheet.mutation.set-range-values' || journalSuppression.active) return
    const { subUnitId, cellValue } = params as { subUnitId: string; cellValue: unknown }
    recordSetRangeValues(journal, subUnitId, cellValue)
  })
  const runtime = { univer: book.univer, univerAPI: book.api } as unknown as UniverRuntime
  const kept = installKeptFormulas(runtime)
  const release = installSpillRelease(runtime)
  const active = book.api.getActiveWorkbook()!
  const sheet = active.getActiveSheet()
  const list = (name: string) =>
    active.getSheetBySheetId(name)!.getRange('C1:C4').getValues().flat()
  markLists(sheet.getSheet().getCellMatrix(), 's1', journal)
  return {
    range: (cell: string) => sheet.getRange(cell),
    list: () => list('s1'),
    marks: () =>
      ['C1', 'C2', 'C3'].map((cell) => sheet.getRange(cell).getCellData()?.custom?.['listed']),
    // the rows come in again: what the file has, the unsaved edits over it, then the marks
    stream: () => {
      const range = { startRow: 0, endRow: 8, startColumn: 0, endColumn: 4 }
      journalSuppression.active = true
      sheet.getRange('C1:C3').setValues([[first()], [{ v: 1 }], [{ v: 2 }]])
      applyJournalOverlay(sheet, journal, range)
      journalSuppression.active = false
      markLists(sheet.getSheet().getCellMatrix(), 's1', journal)
    },
    other: () => list('s2'),
    // Insert Cells asks what else to do in the name of a write
    insert: async (name: string) => {
      active.setActiveSheet(active.getSheetBySheetId(name)!)
      const range = { startRow: 7, endRow: 7, startColumn: 4, endColumn: 4 }
      await book.api.executeCommand('sheet.command.insert-range-move-down', { range })
    },
    hide: (hidden: number) =>
      book.univer
        .__getInjector()
        .get(SheetInterceptorService)
        .intercept(INTERCEPTOR_POINT.ROW_FILTERED, {
          handler: (filtered, { row }, next) => row === hidden || next(filtered),
        }),
    undo: () => active.undo(),
    redo: () => active.redo(),
    edits: () =>
      toSaveEdits(journal).map(({ row, column, value, formula }) => [row, column, value, formula]),
    close: () => {
      release.dispose()
      kept.dispose()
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

  it('keeps an unsaved retype when its rows are streamed in again', () => {
    book.range('C1').setValue({ f: NEW })
    const edits = book.edits()
    book.stream()
    expect(book.range('C1').getCellData()?.f).toBe(NEW)
    expect(book.list().slice(1)).toEqual([null, null, 'below'])
    expect(book.marks()).toEqual([undefined, undefined, undefined])
    expect(book.edits()).toEqual(edits)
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
    const body = { dataStream: 'two\rlines\r\n' }
    book.range('C3').setValue({ v: null, p: { id: 'p', body, documentStyle: {} } })
    book.range('C1').setValue(9)
    expect(book.list()[1]).toBe(40)
    expect(book.range('C3').getCellData()?.p?.body?.dataStream).toBe(body.dataStream)
  })

  it('takes away a cell whose edit was undone', () => {
    book.range('C2').setValue(40)
    book.undo()
    book.range('C1:C3').clearContent()
    book.undo()
    book.range('C1').setValue({ f: NEW })
    expect(book.list().slice(1)).toEqual([null, null, 'below'])
  })

  it('leaves everything alone when cells are inserted later', async () => {
    book.range('C1').setValue(9)
    book.undo()
    await book.insert('s1')
    await book.insert('s2')
    expect(book.list()).toEqual(listed)
    expect(book.other().slice(0, 3)).toEqual([100, 1, 2])
  })

  it('leaves the list when a filter keeps its first cell from being cleared', () => {
    book.hide(0)
    book.range('C1:C2').clearContent()
    expect(book.list()).toEqual([3, null, 2, 'below'])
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
