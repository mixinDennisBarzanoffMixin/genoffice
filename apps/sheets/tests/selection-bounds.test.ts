import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { SheetsSelectionsService, UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { installSelectionBounds, withinSheet } from '../src/renderer/selection-bounds'
import type { UniverRuntime } from '../src/renderer/univer-state'

describe('the selection after a delete', () => {
  let univer: Univer
  let installed: { dispose(): void }
  const book = () => FUniver.newAPI(univer).getActiveWorkbook()!
  const selected = () => book().getActiveRange()?.getA1Notation()

  beforeEach(() => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverSheetsPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Data', rowCount: 100, columnCount: 20, cellData: {} } },
    })
    installed = installSelectionBounds({ univer } as unknown as UniverRuntime)
  })

  afterEach(() => {
    installed.dispose()
    univer.dispose()
  })

  it('ends at the last row', () => {
    const sheet = book().getActiveSheet()
    sheet.getRange('A2:B90').activate()
    sheet.deleteRows(1, 60)
    expect(selected()).toBe('A2:B40')
  })

  it('is the last row if all its rows are gone', () => {
    const sheet = book().getActiveSheet()
    sheet.getRange('C80:C100').activate()
    sheet.deleteRows(79, 21)
    expect(selected()).toBe('C79')
    expect(book().getActiveCell()?.getA1Notation()).toBe('C79')
    const [selection] = univer.__getInjector().get(SheetsSelectionsService).getCurrentSelections()
    expect(selection?.primary).toMatchObject({ actualRow: 78, actualColumn: 2 })
  })

  it('ends at the last column', () => {
    const sheet = book().getActiveSheet()
    sheet.getRange('B1:T3').activate()
    sheet.deleteColumns(1, 15)
    expect(selected()).toBe('B1:E3')
  })

  it('has all columns or rows when the Name Box selects whole rows or columns', () => {
    const area = { startRow: 14, endRow: 15, startColumn: 0, endColumn: 19 }
    expect(
      withinSheet({ ...area, startColumn: NaN, endColumn: NaN }, { rows: 100, columns: 20 }),
    ).toEqual(area)
    const columns = { startRow: NaN, endRow: NaN, startColumn: 1, endColumn: 2 }
    expect(withinSheet(columns, { rows: 100, columns: 20 })).toEqual({
      ...columns,
      startRow: 0,
      endRow: 99,
    })
  })

  it('stays as it is inside of the sheet', () => {
    const sheet = book().getActiveSheet()
    sheet.getRange('A2:B30').activate()
    sheet.deleteRows(1, 29)
    expect(selected()).toBe('A2:B30')
  })
})
