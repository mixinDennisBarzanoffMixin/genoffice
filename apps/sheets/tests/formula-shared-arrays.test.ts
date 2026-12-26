import { describe, expect, it } from 'vitest'

import { workbook } from './formula-workbook'

// B2:B4 = 30, 10, 20: unsorted, so a list sorted in place shows.
const ROWS = [30, 10, 20]

const readers: [formula: string, expected: number[]][] = [
  ['=INDEX(B2:B4,1)', [30]],
  ['=SUM(B2:B4*{1;2;3})', [110]],
  ['=SUMIF(B2:B4,">15")', [50]],
  ['=FILTER(B2:B4,B2:B4>15)', [30, 20]],
  ['=LET(big,FILTER(B2:B4,B2:B4>15),SUM(big))', [50]],
  ['=LET(a,B2:B4,b,LET(c,a,c),AVERAGE(FILTER(a,b>15)))', [25]],
  ['=LAMBDA(x,SUM(FILTER(x,x>15)))(B2:B4)', [50]],
  ['=SUM(MAP(B2:B4,LAMBDA(x,x*(x>15))))', [50]],
  ['=SUM(BYROW(B2:B4,LAMBDA(r,SUM(r)*(SUM(r)>15))))', [50]],
]

// Each sits in row 2 of its own column, E onwards, four columns apart.
async function open(formulas: string[]) {
  const book = workbook({
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Sheet1',
        rowCount: 20,
        columnCount: 80,
        cellData: Object.fromEntries(ROWS.map((v, row) => [row + 1, { 1: { v } }])),
      },
    },
  })
  const sheet = book.api.getActiveWorkbook()!.getActiveSheet()
  const settle = () => new Promise((resolve) => setTimeout(resolve, 500))
  await new Promise((resolve) => setTimeout(resolve, 0))
  formulas.forEach((formula, at) => sheet.getRange(1, 4 + at * 4).setFormula(formula))
  await settle()
  return {
    sheet,
    settle,
    dispose: () => book.dispose(),
    values: (at: number, count: number) =>
      Array.from(
        { length: count },
        (_, row) => sheet.getRange(1 + row, 4 + at * 4).getCellData()?.v,
      ),
  }
}

describe('formulas of one recalculation do not change each other', () => {
  it.each([
    '=SORT(B2:B4)',
    '=SORT(B2:B4,1,-1)',
    '=LET(a,B2:B4,SUM(SORT(a)))',
    '=SUM((SORT(B2:B4)>15)*1)',
  ])(
    'leaves a range in sheet order after %s, also after an edit',
    async (sorter) => {
      // The first comparison indexes the column before the sort runs.
      const book = await open([
        '=SUM((B2:B4>15)*1)',
        sorter,
        ...readers.map(([formula]) => formula),
      ])
      const read = () => readers.map(([, expected], at) => book.values(at + 2, expected.length))
      expect(read()).toEqual(readers.map(([, expected]) => expected))
      book.sheet.getRange('B3').setValue(40)
      await book.settle()
      expect(read()).toEqual([[30], [170], [90], [30, 40], [90], [30], [90], [90], [90]])
      book.dispose()
    },
    5_000,
  )

  it.each([
    '=SUM((SORT(B2:B4)>15)*1)',
    '=SUM((UNIQUE(B2:B4)>15)*1)',
    '=SUM((TOCOL(B2:B4)>15)*1)',
    '=SUM((MAP(B2:B4,LAMBDA(x,x))>15)*1)',
  ])(
    'does not count the items of %s as cells below it',
    async (computed) => {
      // E2:E4 holds one number, the result in E2, and two blanks.
      const book = await open([computed, '=SUM((E2:E4>15)*1)'])
      expect([book.values(0, 1), book.values(1, 1)]).toEqual([[2], [0]])
      book.dispose()
    },
    5_000,
  )
})
