import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { expect, it } from 'vitest'

import { installFormulaRuntime } from '../src/renderer/formula-runtime'

it('shows zero for formulas returning empty cells', async () => {
  const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'book',
    sheetOrder: ['result', 'source'],
    sheets: {
      result: { id: 'result', name: 'Result', rowCount: 10, columnCount: 10, cellData: {} },
      source: {
        id: 'source',
        name: 'Source',
        rowCount: 10,
        columnCount: 10,
        cellData: { 2: { 1: { v: null, s: { bg: { rgb: '#ff0000' } } } } },
      },
    },
  })
  const runtime = installFormulaRuntime(univer, 'editable')
  try {
    const api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()?.getSheetByName('Result')
    if (!sheet) throw new Error('Result sheet is missing')
    await new Promise<void>((resolve) => {
      const listener = api.getFormula().calculationEnd(() => {
        listener.dispose()
        resolve()
      })
      sheet.getRange('A1').setFormula('=Source!B3')
    })
    expect(sheet.getSheet().getCell(0, 0)?.v).toBe(0)
  } finally {
    runtime.dispose()
    univer.dispose()
  }
})
