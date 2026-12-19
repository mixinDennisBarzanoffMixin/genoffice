import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { expect, it } from 'vitest'

import { installFormulaCycles } from '../src/renderer/formula-cycle'

it('reports circular formulas and recalculates when the cycle is broken', async () => {
  const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'book',
    sheetOrder: ['data', 'other'],
    sheets: {
      data: { id: 'data', name: 'Data', rowCount: 20, columnCount: 10, cellData: {} },
      other: { id: 'other', name: 'Other', rowCount: 20, columnCount: 10, cellData: {} },
    },
  })

  const api = FUniver.newAPI(univer)
  const book = api.getActiveWorkbook()
  const data = book?.getSheetByName('Data')
  const other = book?.getSheetByName('Other')
  if (!data || !other) throw new Error('Test workbook sheets are missing')
  const patch = installFormulaCycles(univer)
  const wait = () =>
    new Promise<void>((resolve) => {
      const listener = api.getFormula().calculationEnd(() => {
        listener.dispose()
        resolve()
      })
    })

  try {
    let ready = wait()
    data.getRange('A2').setValue(8)
    data.getRange('B4').setFormula('=$A$2+Other!B9+SUM(B:B)&"A1"')
    data.getRange('D4').setFormula('=6*7')
    data.getRange('E4').setFormula('="#CYCLE!"')
    await ready

    expect(data.getSheet().getCell(3, 1)?.v).toBe('#CIRC!')
    expect(data.getSheet().getCell(3, 3)?.v).toBe(42)
    expect(data.getSheet().getCell(3, 4)?.v).toBe('#CYCLE!')

    ready = wait()
    data.getRange('B4').setFormula('=Other!B1')
    other.getRange('B1').setFormula('=Data!B4')
    data.getRange('C4').setFormula('=IFERROR(B4,42)')
    await ready

    expect(data.getSheet().getCell(3, 1)?.v).toBe('#CIRC!')
    expect(other.getSheet().getCell(0, 1)?.v).toBe('#CIRC!')
    expect(data.getSheet().getCell(3, 2)?.v).toBe(42)

    ready = wait()
    other.getRange('B1').setValue(7)
    await ready

    expect(data.getSheet().getCell(3, 1)?.v).toBe(7)
  } finally {
    patch.dispose()
    univer.dispose()
  }
})
