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
  // a lambda named in LET
  ['=LET(f,LAMBDA(a,b,a+b),f(1,2))', 3],
  ['=LET(k,2,f,LAMBDA(x,x*k),f(f(3))+f(1))', 14],
  ['=LET(f,LAMBDA(x,x*2),x,5,f(x+1)+x)', 17],
  ['=LET(f,LAMBDA(a,b,a-b),a,10,b,3,f(b,a))', -7],
  ['=LET(f,LAMBDA(a,a+1),g,LAMBDA(a,f(a)*10),g(B1))', 110],
  ['=LET(f,LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b)),f(1)&f(1,2))', '13'],
  ['=LET(f,LAMBDA(x,SUM(x)),f(B1:B2))', 10],
  ['=LET(f,LAMBDA(x,LET(y,x+1,y*y)),f(2))', 9],
  ['=SUM(MAP(B1:B2,LET(f,LAMBDA(a,a+1),LAMBDA(x,f(x)))))', 12],
  ['=LET(f,LAMBDA(a,a+1),SUM(MAP(B1:B2,f)))', 12],
  ['=LET(f,LAMBDA(a,b,a+b),f(1))', '#VALUE!'],
  // a name bound around the call does not capture one the lambda's body uses
  ['=LET(k,2,f,LAMBDA(x,x*k),g,LAMBDA(k,f(k)),g(5))', 10],
  ['=LET(k,2,f,LAMBDA(x,x*k),SUM(MAP(B1:B2,LAMBDA(k,f(k)))))', 20],
  ['=LET(k,2,f,LAMBDA(x,x*k),LET(k,10,f(k)))', 20],
  ['=LET(f,LAMBDA(x,LET(x,x+1,x*2)),f(3))', 8],
  ['=LET(x,3,LET(x,x+1,x*2))', 8],
  ['=LAMBDA(k,LET(f,LAMBDA(x,x*k),f(3)))(2)', 6],
  // ranges with a computed end, and names that are also functions, compute as before
  ['=LET(n,1,SUM(B1:INDEX(B:B,n)))', 10],
  ['=LET(max,MAX(B1:B2),max+MAX(B1))', 20],
  ['=LET(b,1,SUM(B:B)+b)', 11],
  ['=LET(f,LAMBDA(a,a+1),g,f,g(1))', 2],
  // a minus on a bound name
  ['=LET(x,2,-x)', -2],
  ['=LET(x,2,-x^2)', 4],
  ['=LET(x,2,--x)', 2],
  ['=LET(x,2,3*-x+1)', -5],
  ['=LET(x,50,-x%)', -0.5],
  ['=LET(x,2,SUM(-x,10))', 8],
  ['=LET(f,LAMBDA(a,a+1),-f(1))', -2],
  ['=SUM(MAP(B1:B2,LAMBDA(x,-x)))', -10],
  // a called lambda that reads a LET name, or was handed over, or is what a call gave
  ['=LET(k,2,LAMBDA(x,x*k)(3))', 6],
  ['=LET(g,LAMBDA(f,f(2)),g(LAMBDA(x,x+1)))', 3],
  ['=LAMBDA(f,f(2))(LAMBDA(x,x+1))', 3],
  ['=LET(g,LAMBDA(f,-f(2)),h,LAMBDA(x,x+1),g(h))', -3],
  ['=LET(f,LAMBDA(x,LAMBDA(y,x+y)),f(1)(2))', 3],
  ['=LAMBDA(x,LAMBDA(y,x+y))(1)(2)', 3],
  ['=LAMBDA(x,LAMBDA(y,LAMBDA(z,x&y&z)))(1)(2)(3)', '123'],
  ['=LET(add,LAMBDA(x,LAMBDA(y,x+y)),add(B1)(5)*2)', 30],
  // a lambda without parameters
  ['=LAMBDA(42)()', 42],
  ['=LET(f,LAMBDA(42),f())', 42],
  ['=LET(f,LAMBDA(B1+1),f()*2)', 22],
  // one that hands itself over never ends: the engine is left with the call
  ['=LET(f,LAMBDA(g,g(g)),f(f))', '#NAME?'],
  // a parameter of the caller stays usable where an inner LET only reads it
  ['=LET(f,LAMBDA(x,x+1),g,LAMBDA(y,LET(z,y,f(z)+y)),g(2))', 5],
]

describe('LAMBDA with optional parameters and LET names', () => {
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
          rowCount: 80,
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
