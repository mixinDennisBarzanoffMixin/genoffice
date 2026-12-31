// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'

import {
  createEditJournal,
  recordNeutralStyleEdit,
  recordSetRangeValues,
} from '../src/renderer/edit-journal'
import { applyJournalOverlay } from '../src/renderer/univer-sync'
import { workbook } from './formula-workbook'

describe('applyJournalOverlay', () => {
  it('writes every kind of unsaved edit onto a streamed window in one command each', () => {
    const book = workbook({
      id: 'book',
      sheetOrder: ['s'],
      sheets: {
        s: {
          id: 's',
          cellData: {
            0: {
              0: { v: 'old', s: { bl: 1 } },
              1: { v: 'gone' },
              3: { v: 'reset', s: { bl: 1 } },
              4: { v: 'locked', custom: { kept: true } },
            },
            1: { 1: { v: 'untouched', s: { bl: 1 } } },
          },
        },
      },
    })
    const journal = createEditJournal()
    recordSetRangeValues(journal, 's', {
      0: { 0: { v: 'new' }, 1: { v: null }, 2: { f: '=1+1' }, 3: { s: null } },
      2: { 0: { v: 'first\nsecond' } },
    })
    recordNeutralStyleEdit(journal, 's', 0, 3, { italic: true })
    recordNeutralStyleEdit(journal, 's', 0, 4, { protectionLocked: false })
    let writes = 0
    const listener = book.api.onCommandExecuted((command) => {
      if (command.id === 'sheet.mutation.set-range-values') writes += 1
    })
    const sheet = book.api.getActiveWorkbook()!.getSheetBySheetId('s')!

    applyJournalOverlay(sheet, journal, {
      startRow: 0,
      endRow: 9,
      startColumn: 0,
      endColumn: 9,
    })

    const cell = (row: number, column: number) => sheet.getSheet().getCellRaw(row, column)
    const style = (row: number, column: number) =>
      sheet.getSheet().getComposedCellStyle(row, column)
    expect(cell(0, 0)?.v).toBe('new')
    expect(style(0, 0).bl).toBe(1)
    expect(cell(0, 1)?.v ?? null).toBeNull()
    expect(cell(0, 2)?.f).toBe('=1+1')
    expect(style(0, 3).bl).toBeUndefined()
    expect(style(0, 3).it).toBe(1)
    expect(cell(0, 4)?.custom).toEqual({ kept: true, xlsxLocked: false })
    expect(cell(2, 0)?.p?.body?.dataStream).toContain('first\rsecond')
    expect(cell(1, 1)).toMatchObject({ v: 'untouched', s: { bl: 1 } })
    // values, style resets, styles and protection flags
    expect(writes).toBe(4)
    listener.dispose()
    book.dispose()
  })
})
