import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'

import { installDefinedNameCacheFix } from '../src/renderer/defined-name-cache'
import { installDefinedNameOperandFix } from '../src/renderer/defined-name-operand'
import { installExcel365Functions } from '../src/renderer/excel-365-functions'
import { installFailedFormulaFix } from '../src/renderer/failed-formula'
import { installFormulaLexerFix } from '../src/renderer/formula-lexer-fix'
import { installOffsetFix } from '../src/renderer/offset-function'
import type { UniverRuntime } from '../src/renderer/univer-state'
import { workbook } from './formula-workbook'

const names = {
  FACTORIAL: '=LAMBDA(n,IF(n<2,1,n*FACTORIAL(n-1)))',
  ADDS: '=LAMBDA(n,IF(n<1,Total,1+ADDS(n-1)))',
  BREAKS: '=LAMBDA(n,IF(n<1,BASE(5,2,1E+15),BREAKS(n-1)))',
  Total: '=Sheet1!$B$1+Sheet1!$B$2',
}

// B1 = 10, B2 = 5
const formulas: [formula: string, expected: unknown][] = [
  ['=2*Total', 30],
  ['=-Total', -15],
  ['=FACTORIAL(4)', 24],
  ['=-FACTORIAL(3)*2', -12],
  ['=- FACTORIAL( 3 ) * 2', -12],
  ['=2*FACTORIAL(3)-Total', -3],
  ['=Total - FACTORIAL(3)', 9],
  ['=2*ADDS(3)', 36],
  ['=LET(f,LAMBDA(a,a+Total),f(2)*2)', 34],
  ['=-ADDS(1)', -16],
  ['=5*-Sheet1!FACTORIAL(3)', -30],
  // these throw inside Univer
  ['=BASE(5,2,1E+15)', '#VALUE!'],
  ['=BREAKS(3)', '#VALUE!'],
  ['=OFFSET(B1,1.5,0)', 5],
  ['=FACTORIAL(5)', 120],
  ['=IFERROR(BREAKS(2),0)+ADDS(2)', '#VALUE!'],
]

describe('a LAMBDA that calls itself beside the other fixes for names and failures', () => {
  let book: ReturnType<typeof workbook>
  let installed: { dispose(): void }[]
  const sheet = () => book.api.getActiveWorkbook()!.getActiveSheet()
  const value = (row: number) => sheet().getRange(row, 4).getCellData()?.v

  beforeAll(async () => {
    vi.spyOn(console, 'error').mockImplementation(() => undefined)
    book = workbook({
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          rowCount: 80,
          columnCount: 10,
          cellData: { 0: { 1: { v: 10 } }, 1: { 1: { v: 5 } } },
        },
      },
    })
    const runtime = { univer: book.univer } as unknown as UniverRuntime
    installed = [
      installOffsetFix,
      installFailedFormulaFix,
      installDefinedNameCacheFix,
      installExcel365Functions,
      installFormulaLexerFix,
      installDefinedNameOperandFix,
    ].map((install) => install(runtime))
    await new Promise((resolve) => setTimeout(resolve, 0))
    for (const [name, text] of Object.entries(names))
      book.api.getActiveWorkbook()!.insertDefinedName(name, text)
    for (const [row, [formula]] of formulas.entries())
      await book.recalc(() => sheet().getRange(row, 4).setFormula(formula))
  }, 30_000)

  afterAll(() => {
    for (const fix of installed) fix.dispose()
    book.dispose()
    vi.restoreAllMocks()
  })

  it.each(formulas.map(([formula, expected], row) => ({ formula, expected, row })))(
    '$formula',
    ({ expected, row }) => expect(value(row)).toBe(expected),
  )

  it('calculates them again after a change, and after a name got another text', async () => {
    await book.recalc(() => sheet().getRange(0, 1).setValue(20))
    expect([0, 1, 2, 7].map(value)).toEqual([50, -25, 24, 56])
    await book.recalc(() =>
      book.api.getActiveWorkbook()!.getDefinedName('Total')!.setFormula('Sheet1!$B$1-1'),
    )
    expect([0, 1, 2, 7].map(value)).toEqual([38, -19, 24, 44])
  })
})
