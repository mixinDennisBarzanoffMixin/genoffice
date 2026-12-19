import { expect, it } from 'vitest'

import { workbook } from './formula-workbook'

it('reports circular formulas and recalculates when the cycle is broken', async () => {
  const run = workbook({
    id: 'book',
    sheetOrder: ['data', 'other'],
    sheets: {
      data: { id: 'data', name: 'Data', rowCount: 20, columnCount: 10, cellData: {} },
      other: { id: 'other', name: 'Other', rowCount: 20, columnCount: 10, cellData: {} },
    },
  })

  try {
    const book = run.api.getActiveWorkbook()
    const data = book?.getSheetByName('Data')
    const other = book?.getSheetByName('Other')
    if (!data || !other) throw new Error('Test workbook sheets are missing')
    await run.recalc(() => {
      data.getRange('A2').setValue(8)
      data.getRange('B4').setFormula('=$A$2+Other!B9+SUM(B:B)&"A1"')
      data.getRange('D4').setFormula('=6*7')
      data.getRange('E4').setFormula('="#CYCLE!"')
    })

    expect(data.getSheet().getCell(3, 1)?.v).toBe('#CIRC!')
    expect(data.getSheet().getCell(3, 3)?.v).toBe(42)
    expect(data.getSheet().getCell(3, 4)?.v).toBe('#CYCLE!')

    await run.recalc(() => {
      data.getRange('B4').setFormula('=Other!B1')
      other.getRange('B1').setFormula('=Data!B4')
      data.getRange('C4').setFormula('=IFERROR(B4,42)')
    })

    expect(data.getSheet().getCell(3, 1)?.v).toBe('#CIRC!')
    expect(other.getSheet().getCell(0, 1)?.v).toBe('#CIRC!')
    expect(data.getSheet().getCell(3, 2)?.v).toBe(42)

    await run.recalc(() => other.getRange('B1').setValue(7))

    expect(data.getSheet().getCell(3, 1)?.v).toBe(7)
  } finally {
    run.dispose()
  }
})
