import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installExcel365Functions } from '../src/renderer/excel-365-functions'
import type { UniverRuntime } from '../src/renderer/univer-state'
import { workbook } from './formula-workbook'

// B1 = 10, C1 is blank.
const formulas: [formula: string, expected: unknown][] = [
  ['=LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(5)', 5],
  ['=LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(5,2)', 7],
  ['=LAMBDA(a,[b],a+b)(5)', 5],
  ['=LAMBDA(a,[b],[c],ISOMITTED(b)&ISOMITTED(c))(1,,3)', 'TRUEFALSE'],
  ['=LAMBDA(a,[b],ISOMITTED(b))(1,C1)', 'FALSE'],
  ['=LET(n,B1,LAMBDA(a,[b],IF(ISOMITTED(b),a,a*b))(n,3))', 30],
  ['=SUM(MAP(B1:B2,LAMBDA(x,[y],x+1)))', 12],
  ['=LAMBDA(a,[b],a)()', '#VALUE!'],
  ['=LAMBDA(a,[b],a)(1,2,3)', '#VALUE!'],
  ['=LAMBDA(a,b,a)(1)', '#VALUE!'],
]

describe('LAMBDA with optional parameters', () => {
  let book: ReturnType<typeof workbook>
  let installed: { dispose(): void }

  beforeAll(async () => {
    book = workbook({
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          rowCount: 20,
          columnCount: 10,
          cellData: { 0: { 1: { v: 10 } } },
        },
      },
    })
    installed = installExcel365Functions({ univer: book.univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    const sheet = book.api.getActiveWorkbook()!.getActiveSheet()
    formulas.forEach(([formula], row) => sheet.getRange(row, 4).setFormula(formula))
    await new Promise((resolve) => setTimeout(resolve, 500))
  }, 5_000)

  afterAll(() => {
    installed.dispose()
    book.dispose()
  })

  it.each(formulas.map(([formula, expected], row) => ({ formula, expected, row })))(
    '$formula',
    ({ expected, row }) => {
      const cell = book.api.getActiveWorkbook()!.getActiveSheet().getRange(row, 4).getCellData()
      // booleans joined into text read as TRUE/FALSE; a bare one is stored as 1/0
      const value = expected === 'FALSE' ? (cell?.v === 0 ? 'FALSE' : cell?.v) : cell?.v
      expect(value).toBe(expected)
    },
  )
})
