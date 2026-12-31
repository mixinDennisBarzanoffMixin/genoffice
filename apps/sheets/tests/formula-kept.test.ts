import { IUniverInstanceService, type ICellData, type Workbook } from '@univerjs/core'
import { SheetInterceptorService } from '@univerjs/sheets'
import { describe, expect, it } from 'vitest'

import {
  createEditJournal,
  markSaved,
  markSending,
  recordStructuralOp,
  recordNeutralStyleEdit,
  recordSetRangeValues,
  recordSheetRename,
  snapshotJournalCells,
  toSaveEdits,
} from '../src/renderer/edit-journal'
import { installKeptFormulas, keptFormula } from '../src/renderer/formula-kept'
import type { UniverRuntime } from '../src/renderer/univer-state'
import { workbook } from './formula-workbook'

const FORMULA = 'SUM(PLAIN)'
const SHIFTS: Record<string, 'insert-rows' | 'remove-rows'> = {
  'sheet.mutation.insert-row': 'insert-rows',
  'sheet.mutation.remove-rows': 'remove-rows',
}

/** A grid as the installer leaves it: A1 shows the file's result of a formula and does not hold it. */
function open(cell: ICellData = { v: 13 }, stored: string | number | boolean = 13, array = false) {
  const book = workbook({
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Sheet1',
        rowCount: 5,
        columnCount: 5,
        cellData: {
          0: {
            0: {
              ...cell,
              custom: keptFormula({ formula: FORMULA, value: stored, array, home: ['s1', 0, 0] }),
            },
          },
        },
      },
    },
  })
  let journal = createEditJournal()
  const watch = book.api.addEvent(book.api.Event.CommandExecuted, ({ id, params }) => {
    const { range } = params as { range?: { startRow: number; endRow: number } }
    const kind = SHIFTS[id]
    if (kind && range) {
      const count = range.endRow - range.startRow + 1
      recordStructuralOp(journal, 's1', { kind, index: range.startRow, count })
    }
    if (id !== 'sheet.mutation.set-range-values') return
    recordSetRangeValues(journal, 's1', (params as { cellValue: unknown }).cellValue)
  })
  const active = book.api.getActiveWorkbook()!
  const kept = installKeptFormulas({ univer: book.univer } as unknown as UniverRuntime)
  const sheet = book.univer.__getInjector().get(IUniverInstanceService).getUnit<Workbook>('wb')!
  return {
    rename: () => recordSheetRename(journal, 's1', 'Data', 'Sheet1'),
    // as the cell editor commits: the cell it found with the typed text in it
    type: (typed: Partial<ICellData>) => {
      const grid = sheet.getActiveSheet()
      const value = book.univer
        .__getInjector()
        .get(SheetInterceptorService)
        .onWriteCell(sheet, grid, 0, 0, { ...grid.getCellRaw(0, 0), ...typed } as ICellData)
      active
        .getActiveSheet()
        .getRange('A1')
        .setValue(value as ICellData)
    },
    range: active.getActiveSheet().getRange('A1'),
    sheet: active.getActiveSheet(),
    // a paste sends the copied cell whole
    paste: (cell: string) => {
      const copied = structuredClone(sheet.getActiveSheet().getCellRaw(0, 0)!)
      active.getActiveSheet().getRange(cell).setValue(copied)
    },
    undo: () => active.undo(),
    edits: () =>
      toSaveEdits(journal).map(({ writeValue, value, formula }) => ({
        writeValue,
        value,
        formula,
      })),
    lock: () => recordNeutralStyleEdit(journal, 's1', 0, 0, { protectionLocked: false }),
    save: () => {
      const sent = snapshotJournalCells(journal)
      markSending(journal, sent)
      return () => markSaved(journal, sent)
    },
    reinstall: () => {
      journal = createEditJournal(journal)
    },
    close: () => {
      watch.dispose()
      kept.dispose()
      book.dispose()
    },
  }
}

describe('undoing an edit of a formula that shows its stored result', () => {
  for (const [name, cell, stored] of [
    ['a number', { v: 13 }, 13],
    ['a text', { v: 'yes', t: 1 }, 'yes'],
    ['a boolean', { v: 1, t: 3 }, true],
  ] as const) {
    it(`leaves the formula in the file: ${name}`, () => {
      const book = open(cell, stored)
      book.range.setValue(5)
      expect(book.edits()).toEqual([{ writeValue: true, value: 5, formula: undefined }])
      book.undo()
      expect(book.edits()).toEqual([{ writeValue: false, value: null, formula: undefined }])
      book.range.clearContent()
      book.undo()
      expect(book.edits()).toEqual([{ writeValue: false, value: null, formula: undefined }])
      book.close()
    })
  }

  const written = { writeValue: true, value: 13, formula: `=${FORMULA}` }

  it('writes the formula and its result again once a save has replaced them', () => {
    const book = open()
    book.range.setValue(5)
    book.save()()
    book.undo()
    expect(book.edits()).toEqual([written])
    book.close()
  })

  it('writes them again when the undo comes while the save runs', () => {
    const book = open()
    book.range.setValue(5)
    const done = book.save()
    book.undo()
    done()
    expect(book.edits()).toEqual([written])
    book.close()
  })

  it('writes them again when the save has installed the workbook anew', () => {
    const book = open()
    book.range.setValue(5)
    book.save()()
    book.reinstall()
    book.undo()
    expect(book.edits()).toEqual([written])
    book.close()
  })

  it('writes them again after a protection change in between', () => {
    const book = open()
    book.range.clearContent()
    book.save()()
    book.lock()
    book.undo()
    expect(book.edits()).toEqual([written])
    book.close()
  })

  it('writes the number that then moves onto the cell', () => {
    const book = open()
    book.range.clearContent()
    book.save()()
    book.undo()
    book.range.setValue({ v: 5 })
    expect(book.edits()).toEqual([{ writeValue: true, value: 5, formula: undefined }])
    book.close()
  })

  it('writes the result alone where a save replaced an array formula', () => {
    const book = open({ v: 13 }, 13, true)
    book.range.setValue(5)
    book.save()()
    book.undo()
    expect(book.edits()).toEqual([{ ...written, formula: undefined }])
    book.close()
  })

  it('does not write a formula whose sheet was renamed since', () => {
    const book = open()
    book.range.setValue(5)
    book.save()()
    book.rename()
    book.undo()
    expect(book.edits()).toEqual([{ writeValue: true, value: 13, formula: undefined }])
    book.close()
  })

  it('writes a pasted copy as the number it shows', () => {
    const book = open()
    book.paste('B2')
    expect(book.edits()).toEqual([{ writeValue: true, value: 13, formula: undefined }])
    book.close()
  })

  it('leaves the formula in the file below a new row', () => {
    const book = open()
    book.sheet.insertRowBefore(0)
    book.sheet.getRange('A2').clearContent()
    book.undo()
    expect(book.edits()).toEqual([{ writeValue: false, value: null, formula: undefined }])
    book.close()
  })

  it('writes the formula again when its deleted row comes back', () => {
    for (const saved of [false, true]) {
      const book = open()
      book.sheet.deleteRow(0)
      if (saved) book.save()()
      book.undo()
      expect(book.edits()).toContainEqual(written)
      book.close()
    }
  })

  it('takes the same number typed over the result as a number', () => {
    const book = open()
    book.type({ v: 13, f: null, si: null, p: null })
    expect(book.edits()).toEqual([{ writeValue: true, value: 13, formula: undefined }])
    book.undo()
    expect(book.edits()).toEqual([{ writeValue: false, value: null, formula: undefined }])
    book.close()
  })
})
