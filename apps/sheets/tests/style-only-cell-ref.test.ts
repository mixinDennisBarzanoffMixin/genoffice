import { expect, it } from 'vitest'

import { workbook } from './formula-workbook'

it('shows zero for formulas returning empty cells', async () => {
  const run = workbook({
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
  try {
    const sheet = run.api.getActiveWorkbook()?.getSheetByName('Result')
    if (!sheet) throw new Error('Result sheet is missing')
    await run.recalc(() => sheet.getRange('A1').setFormula('=Source!B3'))
    expect(sheet.getSheet().getCell(0, 0)?.v).toBe(0)
  } finally {
    run.dispose()
  }
})
