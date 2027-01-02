import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installExcel365Functions } from '../src/renderer/excel-365-functions'
import type { UniverRuntime } from '../src/renderer/univer-state'
import { workbook } from './formula-workbook'

const names = {
  FACTORIAL: '=LAMBDA(n,IF(n<2,1,n*FACTORIAL(n-1)))',
  SUMTO: '=LAMBDA(n,IF(n=0,0,n+SUMTO(n-1)))',
  FIB: '=LAMBDA(n,IF(n<2,n,FIB(n-1)+FIB(n-2)))',
  GCDX: '=LAMBDA(a,b,IF(b=0,a,GCDX(b,MOD(a,b))))',
  ISEVENX: '=LAMBDA(n,IF(n=0,TRUE,ISODDX(n-1)))',
  ISODDX: '=LAMBDA(n,IF(n=0,FALSE,ISEVENX(n-1)))',
  STRIP: '=LAMBDA(t,c,IF(c="",t,STRIP(SUBSTITUTE(t,LEFT(c,1),""),MID(c,2,9))))',
  ENDLESS: '=LAMBDA(n,ENDLESS(n+1))',
  BYIFS: '=LAMBDA(n,IFS(n<2,1,TRUE,n*BYIFS(n-1)))',
  BYSWITCH: '=LAMBDA(n,SWITCH(n,0,1,1,1,n*BYSWITCH(n-1)))',
  BYCHOOSE: '=LAMBDA(n,CHOOSE(MIN(n,2),1,n*BYCHOOSE(n-1)))',
  RESCUE: '=LAMBDA(n,IFERROR(1/(n<3)+n,RESCUE(n-1)))',
  BYLET: '=LAMBDA(n,LET(m,n-1,IF(m<1,1,n*BYLET(m))))',
  NEG: '=LAMBDA(n,IF(n<1,0,-NEG(n-1)+1))',
  READS: '=LAMBDA(n,IF(n=0,Sheet1!$B$1,READS(n-1)+1))',
  MAPPED: '=LAMBDA(n,IF(n<1,1,SUM(MAP(SEQUENCE(2),LAMBDA(x,x*MAPPED(n-1))))))',
  OPT: '=LAMBDA(n,[t],IF(n=0,t+0,OPT(n-1,t+n)))',
  MAPDEEP: '=LAMBDA(n,IF(n<1,0,SUM(MAP(n,LAMBDA(x,MAPDEEP(x-1))))+1))',
  MISS: '=LAMBDA(n,a,IF(n=0,IF(ISNA(a),100,200),MISS(n-1,a)))',
  ISBAD: '=LAMBDA(v,IF(ISNA(v),100,200))',
  HELPED: '=LAMBDA(n,a,LET(b,a,IF(n=0,ISBAD(b),HELPED(n-1,b))))',
  GROWS: '=LAMBDA(t,GROWS(t&t))',
  FEE: '=Sheet1!$B$1',
  WITHFEE: '=LAMBDA(a,a*FEE)',
  PLAIN: '=LAMBDA(a,a+1)',
  TESTS: '=LAMBDA(n,IFS(n=0,1,TESTS(n-1)=1,2,TESTS(n+1)=1,3))',
  BADTEST: '=LAMBDA(n,IFS(n=0,1,1/0,2,BADTEST(n+1),3))',
  ROWTESTS: '=LAMBDA(n,SUM(IFS(SEQUENCE(3)>n,1,SEQUENCE(3)>n-1,ROWTESTS(n-1)*10,TRUE,100)))',
  CASES: '=LAMBDA(n,SWITCH(n,0,1,CASES(n-1)+n-1,2,CASES(n+1),3))',
  OTHER: '=LAMBDA(n,SWITCH(n,0,1,OTHER(n-1),5,"other"))',
  SALES: '=Sheet1!$B$1',
  BOTH: '=Sheet1!$B$1+Sheet1!$B$2',
  LIST: '=Sheet1!$B$1:$B$2',
  TOTAL: '=SUM(Sheet1!$B$1:$B$2)',
  OWED: '=-SALES',
  GONE: '=Sheet1!#REF!',
  OWES: '=LAMBDA(a,a*-SALES)',
  LOOPA: '=LOOPB+1',
  LOOPB: '=LOOPA+1',
}

// B1 = 10, B2 = 5
const formulas: [formula: string, expected: unknown][] = [
  ['=FACTORIAL(5)', 120],
  ['=FACTORIAL(0)', 1],
  ['=factorial(B2)+1', 121],
  ['=-FACTORIAL(3)', -6],
  ['=10-FACTORIAL(3)', 4],
  ['=FACTORIAL(FACTORIAL(3))', 720],
  ['=SUMTO(511)', 130816],
  // Excel allows 1024 calls inside each other, divided among the parameter and the call
  ['=SUMTO(512)', '#NUM!'],
  ['=ENDLESS(1)', '#NUM!'],
  ['=IFERROR(ENDLESS(1),7)', 7],
  ['=FACTORIAL()', '#VALUE!'],
  ['=FACTORIAL(1,2)', '#VALUE!'],
  ['=FIB(15)', 610],
  // more calls than we make: an IFERROR must not turn that into a number
  ['=IFERROR(FIB(40),0)', '#NUM!'],
  ['=GCDX(48,18)', 6],
  ['=ISEVENX(10)&ISODDX(10)', 'TRUEFALSE'],
  ['=ISODDX(7)&""', 'TRUE'],
  ['=STRIP("a-b.c","-.")', 'abc'],
  ['=BYIFS(5)', 120],
  ['=BYSWITCH(5)', 120],
  ['=BYCHOOSE(5)', 120],
  ['=RESCUE(6)', 3],
  ['=BYLET(5)', 120],
  ['=NEG(3)', 1],
  ['=READS(3)', 13],
  ['=MAPPED(3)', 27],
  ['=SUM(MAP(B1:B2,LAMBDA(x,FACTORIAL(x))))', 3628920],
  ['=SUM(FACTORIAL(B1:B2))', 3628920],
  ['=OPT(4)', 10],
  ['=MAPDEEP(20)', 20],
  ['=IFERROR(MAPDEEP(100),0)', '#NUM!'],
  ['=MISS(0,NA())', 100],
  ['=MISS(3,NA())', 100],
  ['=HELPED(3,NA())', 100],
  ['=HELPED(3,1)', 200],
  ['=GROWS("ab")', '#VALUE!'],
  ['=WITHFEE(2)', 20],
  ['=PLAIN(1)', 2],
  ['=-PLAIN(1)*2', -4],
  ['=3-PLAIN(1)', 1],
  // a condition is asked only when those before it were false, or these would never end
  ['=TESTS(1)', 2],
  ['=CASES(1)', 2],
  ['=OTHER(2)', 'other'],
  ['=BADTEST(1)', '#DIV/0!'],
  ['=ROWTESTS(1)', 32],
  ['=IFS(TRUE,1,ENDLESS(1)>0,2)', 1],
  ['=SWITCH(2,1,5,ENDLESS(1),2)', '#NUM!'],
  // a minus belongs to the whole name, whatever its text is, and comes before ^ and %
  ['=-SALES', -10],
  ['=5*-SALES', -50],
  ['=-SALES%', -0.1],
  ['=-SALES^2', 100],
  ['=5--SALES', 15],
  ['=+SALES', 10],
  ['=- sales', -10],
  ['=-Sheet1!SALES', -10],
  ['=SUM(-SALES:B2)', -15],
  ['=-BOTH', -15],
  ['=-BOTH*2', -30],
  ['=-BOTH%', -0.15],
  ['=SUM(-LIST)', -15],
  ['=-TOTAL', -15],
  ['=-OWED', 10],
  ['=-GONE', '#REF!'],
  ['=-NOSUCH', '#NAME?'],
  ['=5*-PLAIN(1)', -10],
  ['=+PLAIN(1)', 2],
  ['=OWES(2)', -20],
  ['=LOOPA', '#NAME?'],
  ['=SUM(B1:B2)', 15],
]

describe('a named LAMBDA that calls itself', () => {
  let book: ReturnType<typeof workbook>
  let installed: { dispose(): void }
  const value = (row: number) =>
    book.api.getActiveWorkbook()!.getActiveSheet().getRange(row, 4).getCellData()?.v

  beforeAll(async () => {
    book = workbook({
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          rowCount: 120,
          columnCount: 10,
          cellData: { 0: { 1: { v: 10 } }, 1: { 1: { v: 5 } } },
        },
      },
    })
    installed = installExcel365Functions({ univer: book.univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    const active = book.api.getActiveWorkbook()!
    for (const [name, text] of Object.entries(names)) active.insertDefinedName(name, text)
    for (const [row, [formula]] of formulas.entries()) {
      await book.recalc(() => active.getActiveSheet().getRange(row, 4).setFormula(formula))
    }
  }, 30_000)

  afterAll(() => {
    installed.dispose()
    book.dispose()
  })

  it.each(formulas.map(([formula, expected], row) => ({ formula, expected, row })))(
    '$formula',
    ({ expected, row }) => expect(value(row)).toBe(expected),
  )

  it('follows a new text of the name, also of one it calls', async () => {
    const active = book.api.getActiveWorkbook()!
    const at = (formula: string) => formulas.findIndex(([text]) => text === formula)
    await book.recalc(() =>
      active.getDefinedName('SUMTO')!.setFormula('LAMBDA(n,IF(n=0,100,n+SUMTO(n-1)))'),
    )
    expect(value(at('=SUMTO(511)'))).toBe(130916)
    await book.recalc(() =>
      active.getDefinedName('ISODDX')!.setFormula('LAMBDA(n,IF(n=0,"no",ISEVENX(n-1)))'),
    )
    expect(value(at('=ISEVENX(10)&ISODDX(10)'))).toBe('TRUEno')
    await book.recalc(() => active.getDefinedName('PLAIN')!.setFormula('LAMBDA(a,a+5)'))
    expect(value(at('=PLAIN(1)'))).toBe(6)
    // FEE is in the text of WITHFEE only
    await book.recalc(() => active.getDefinedName('FEE')!.setFormula('Sheet1!$B$2'))
    expect(value(at('=WITHFEE(2)'))).toBe(10)
  })
})
