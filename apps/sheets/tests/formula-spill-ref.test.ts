import type { ICellData, IObjectMatrixPrimitiveType } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import {
  spillsDynamicArray,
  withFutureFunctionMarkers,
} from '../../../packages/xlsx-gateway/src/gateway/future-functions'
import { installExcel365Functions } from '../src/renderer/excel-365-functions'
import { computeFormulaClosure } from '../src/renderer/formula-closure'
import { keptSpill, toRichTextDocument } from '../src/renderer/univer-sync'
import type { UniverRuntime } from '../src/renderer/univer-state'
import { workbook } from './formula-workbook'

async function open(
  id: string,
  cellData: IObjectMatrixPrimitiveType<ICellData> = { 0: { 6: { v: 3 }, 7: { v: 5 } } },
) {
  const book = workbook({
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Sheet1',
        rowCount: 20,
        columnCount: 10,
        cellData,
      },
    },
  })
  const installed = installExcel365Functions({ univer: book.univer } as unknown as UniverRuntime)
  const sheet = book.api.getActiveWorkbook()!.getActiveSheet()
  const settle = () => new Promise((resolve) => setTimeout(resolve, 500))
  await new Promise((resolve) => setTimeout(resolve, 0))
  return {
    dispose: () => {
      installed.dispose()
      book.dispose()
    },
    set: async (at: string, formula: string) => {
      sheet.getRange(at).setFormula(formula)
      await settle()
    },
    value: async (at: string, next: number) => {
      sheet.getRange(at).setValue(next)
      await settle()
    },
    fill: async (from: string, to: string) => {
      await sheet.getRange(from).autoFill(sheet.getRange(to))
      await settle()
    },
    insert: async (row: number) => {
      sheet.insertRowBefore(row)
      await settle()
    },
    remove: async (row: number) => {
      sheet.deleteRow(row)
      await settle()
    },
    move: async (from: string, to: string) => {
      await book.api.executeCommand('sheet.command.move-range', {
        fromRange: sheet.getRange(from).getRange(),
        toRange: sheet.getRange(to).getRange(),
      })
      await settle()
    },
    // swaps the first and last rows of the range: what a sort ends in
    reorder: async (at: string) => {
      const range = sheet.getRange(at).getRange()
      await book.api.executeCommand('sheet.mutation.reorder-range', {
        unitId: 'wb',
        subUnitId: 's1',
        range,
        order: { [range.startRow]: range.endRow, [range.endRow]: range.startRow },
      })
      await settle()
    },
    shift: async (at: string) => {
      await sheet.getRange(at).activate()
      await book.api.executeCommand('sheet.command.insert-range-move-right', {
        range: sheet.getRange(at).getRange(),
      })
      await settle()
    },
    read: (at: string) => sheet.getRange(at).getCellData()?.v,
  }
}

describe('a spill reference', () => {
  it('reads the whole spill and follows its size', async () => {
    const book = await open('spill')
    // G1 = 3 is the length of the spill
    await book.set('A1', '=SEQUENCE(G1)')
    await book.set('B1', '=SUM(A1#)')
    await book.set('C1', '=SUM(ANCHORARRAY(A1))')
    await book.set('D1', '=A1#')
    expect(['B1', 'C1', 'D1', 'D3'].map(book.read)).toEqual([6, 6, 1, 3])
    // a formula that is the reference alone reaches the parser in one piece
    await book.set('E1', '=Sheet1!A1#')
    await book.set('F1', '=-A1#')
    expect(['E3', 'F3'].map(book.read)).toEqual([3, -3])
    await book.value('G1', 4)
    expect(['B1', 'C1', 'D4'].map(book.read)).toEqual([10, 10, 4])
    await book.value('G1', 2)
    expect(['B1', 'C1', 'D3'].map(book.read)).toEqual([3, 3, undefined])
    await book.value('G1', 1)
    expect(['B1', 'C1'].map(book.read)).toEqual([1, 1])
    book.dispose()
  }, 10_000)

  it('is #REF! for a cell without a formula, and computes once it gets one', async () => {
    const book = await open('plain')
    await book.set('B1', '=SUM(A1#)')
    await book.set('C1', '=SUM(H1#)')
    expect(['B1', 'C1'].map(book.read)).toEqual(['#REF!', '#REF!'])
    await book.set('A1', '=SEQUENCE(3)')
    expect(book.read('B1')).toBe(6)
    book.dispose()
  }, 5_000)

  it('follows a filled formula, and a range is no anchor', async () => {
    const book = await open('filled')
    await book.set('A1', '=SEQUENCE(3)')
    await book.set('C1', '=SUM($A$1#)')
    await book.fill('C1', 'C1:C4')
    expect(['C1', 'C2', 'C3', 'C4'].map(book.read)).toEqual([6, 6, 6, 6])
    await book.set('D1', '=SUM(A:A#)')
    await book.set('E1', '=1+1')
    expect(['D1', 'E1', 'A3'].map(book.read)).toEqual(['#REF!', 2, 3])
    book.dispose()
  }, 10_000)

  it('reads a spill the file stored', async () => {
    // Excel's values with no formula: the anchor carries the size
    const book = await open('kept', {
      0: { 0: { v: 1, custom: { spill: [2, 0, 1] } } },
      1: { 0: { v: 2 } },
      2: { 0: { v: 3 } },
    })
    await book.set('B1', '=SUM(A1#)')
    expect(book.read('B1')).toBe(6)
    // typed over, the cell is a constant and spills nothing
    await book.value('A1', 7)
    expect(book.read('B1')).toBe('#REF!')
    book.dispose()
  }, 5_000)

  it('reads a stored spill whose first cell holds its text as a document', async () => {
    // wrapped or formatted text: the cell has no `v`
    const book = await open('document', {
      0: { 0: { p: toRichTextDocument('a\r\nb'), custom: { spill: [1, 0, 'a\r\nb'] } } },
      1: { 0: { v: 'c' } },
    })
    await book.set('B1', '=ROWS(A1#)')
    await book.set('C1', '=INDEX(A1#,2)')
    expect(['B1', 'C1'].map(book.read)).toEqual([2, 'c'])
    book.dispose()
  }, 5_000)

  it.each([
    { way: 'cut and pasted', from: 'A2', to: 'F9' },
    { way: 'moved into another column', from: 'A2', to: 'B2' },
  ])('spills once the cell in its way is $way', async ({ from, to }) => {
    const book = await open('vacated')
    await book.value('A2', 9)
    await book.set('A1', '=SEQUENCE(3)')
    expect(book.read('A1')).toBe('#SPILL!')
    await book.move(from, to)
    expect(['A1', 'A2', 'A3'].map(book.read)).toEqual([1, 2, 3])
    book.dispose()
  }, 5_000)

  it('forgets a stored spill that rows or columns change inside', async () => {
    const stored = {
      0: { 0: { v: 1, custom: { spill: [2, 0, 1] } } },
      1: { 0: { v: 2 } },
      2: { 0: { v: 3 } },
    }
    const below = await open('below', structuredClone(stored))
    await below.set('C1', '=SUM(A1#)')
    await below.insert(8)
    await below.value('A2', 5)
    expect(below.read('C1')).toBe(9)
    below.dispose()
    const inside = await open('inside', structuredClone(stored))
    await inside.set('C1', '=SUM(A1#)')
    await inside.insert(1)
    expect(inside.read('C1')).toBe('#REF!')
    inside.dispose()
    const cut = await open('cut', structuredClone(stored))
    await cut.set('C1', '=SUM(A1#)')
    await cut.remove(2)
    expect(cut.read('C1')).toBe('#REF!')
    cut.dispose()
    const moved = await open('moved', structuredClone(stored))
    await moved.set('D5', '=SUM(A1#)')
    await moved.move('A1', 'F1')
    expect(moved.read('D5')).toBe('#REF!')
    moved.dispose()
    const pushed = await open('pushed', structuredClone(stored))
    await pushed.set('D5', '=SUM(A1#)')
    await pushed.shift('A1')
    expect(pushed.read('D5')).toBe('#REF!')
    pushed.dispose()
    const sorted = await open('sorted', structuredClone(stored))
    await sorted.set('D5', '=SUM(A1#)')
    await sorted.reorder('A1:A3')
    expect(sorted.read('D5')).toBe('#REF!')
    sorted.dispose()
  }, 20_000)

  it('keeps the size of any array formula the file stored with its spill', () => {
    const cell = { row: 0, column: 0, value: 1, formula: '=TRANSPOSE(D1:F1)', arrayRef: 'A1:A3' }
    expect(keptSpill(cell)).toEqual({ spill: [2, 0, 1] })
    expect(keptSpill({ ...cell, arrayRef: 'A1' })).toEqual({})
    const insert = (at: number) => [{ kind: 'insert-rows', index: at, count: 1 }] as const
    expect(keptSpill(cell, insert(9))).toEqual({ spill: [2, 0, 1] })
    expect(keptSpill(cell, insert(1))).toEqual({})
  })

  it('gives up the streamed-workbook closure for a formula that reads a spill', () => {
    for (const formula of ['=SUM(A1#)', '=SUM(ANCHORARRAY(Data!A1))'])
      expect(
        computeFormulaClosure(
          [
            {
              id: 's',
              name: 'Data',
              rowCount: 9,
              columnCount: 9,
              formulas: [{ row: 0, column: 1, formula }],
            },
          ],
          100,
        ),
      ).toEqual({ ok: false, reason: 'formula reads a whole spill' })
  })

  it('is stored the way Excel spells it', () => {
    const stored = (typed: string) => withFutureFunctionMarkers(typed)
    expect(stored('SUM(A1#)')).toBe('SUM(_xlfn.ANCHORARRAY(A1))')
    expect(stored("'My sheet'!$B$2#&Other!C3#")).toBe(
      "_xlfn.ANCHORARRAY('My sheet'!$B$2)&_xlfn.ANCHORARRAY(Other!C3)",
    )
    expect(stored('IF(A1="B2#",#N/A,Table1[Col A1#])')).toBe('IF(A1="B2#",#N/A,Table1[Col A1#])')
    expect(stored('SUM(DATA1#)+Sales2024#')).toBe(
      'SUM(_xlfn.ANCHORARRAY(DATA1))+_xlfn.ANCHORARRAY(Sales2024)',
    )
    expect(stored("'Week1#'!B2+rate_a1")).toBe("'Week1#'!B2+rate_a1")
    // the `#` after a call, whose own brackets may be nested or quoted
    expect(stored('SUM(INDIRECT("A1")#)')).toBe('SUM(_xlfn.ANCHORARRAY(INDIRECT("A1")))')
    expect(stored('OFFSET(INDIRECT("a(1")#,0,0)#&")#"')).toBe(
      '_xlfn.ANCHORARRAY(OFFSET(_xlfn.ANCHORARRAY(INDIRECT("a(1")),0,0))&")#"',
    )
    expect(stored("_xlfn.XLOOKUP(1,'a)#'!A1:A2,B1#)#")).toBe(
      "_xlfn.ANCHORARRAY(_xlfn.XLOOKUP(1,'a)#'!A1:A2,_xlfn.ANCHORARRAY(B1)))",
    )
    expect(spillsDynamicArray('A1#')).toBe(true)
  })
})
