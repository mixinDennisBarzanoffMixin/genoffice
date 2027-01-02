import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'

import { installMissingSheetFix } from '../src/renderer/missing-sheet'

/// W3 is 7 on the sheet with the formulas, and 8 on Other.
const values: [formula: string, expected: number | string][] = [
  ['=NoSuchSheet!W3', '#REF!'],
  ['=W3', 7],
  ['=Other!W3', 8],
  ['=ROW(NoSuchSheet!W3)', '#REF!'],
  ['=COLUMN(NoSuchSheet!W3)', '#REF!'],
  ['=ROW(INDIRECT("NoSuchSheet!W3"))', '#REF!'],
  ['=COLUMN(INDIRECT("NoSuchSheet!W3"))', '#REF!'],
  ['=SUM(NoSuchSheet!W3:X4)', '#REF!'],
  // what Univer's SUMIF gives for whatever is not a range
  ['=SUMIF(NoSuchSheet!W3:W4,">0")', '#VALUE!'],
  ['=-NoSuchSheet!W3+1', '#REF!'],
  ['=IFERROR(NoSuchSheet!W3,"none")', 'none'],
  ['=ISERROR(ROW(NoSuchSheet!W3))', 1],
  ['=ROW(W3)', 3],
  ['=COLUMN(Other!W3)', 23],
  ['=ROW(INDIRECT("Other!W3"))', 3],
  ['=SUM(W3:X4)', 7],
]

describe('a sheet that is not there', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }

  beforeAll(() => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const sheet = (id: string, name: string, v: number) => ({
      id,
      name,
      rowCount: 40,
      columnCount: 30,
      cellData: { 2: { 22: { v } } },
    })
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1', 's2'],
      sheets: { s1: sheet('s1', 'Data', 7), s2: sheet('s2', 'Other', 8) },
    })
    installed = installMissingSheetFix()
    api = FUniver.newAPI(univer)
  })

  afterAll(() => {
    installed.dispose()
    univer.dispose()
  })

  it('makes each formula that refers to it #REF!, and no other', async () => {
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    values.forEach(([f], row) => sheet.getRange(row, 0).setValue({ f }))
    await vi.waitFor(() => {
      const found = values.map(([f], row) => [f, sheet.getSheet().getCellRaw(row, 0)?.v])
      expect(found).toEqual(values)
    }, 10_000)
  }, 20_000)
})
