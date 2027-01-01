/**
 * A formula around an array result has to say the same before saving, in the saved
 * file and after opening it again: each is typed into the grid's engine, saved through
 * the sidecar with that engine's results, read back and installed as the editor does.
 */
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { saveWorkbookViaSidecar } from '@genoffice/xlsx-gateway/gateway/xlsx-package-io'

import { XlsxSidecarClient } from '../src/main/xlsx-sidecar-client'
import { installExcel365Functions } from '../src/renderer/excel-365-functions'
import { engineFormulaValues } from '../src/renderer/formula-values'
import type { ActiveWorkbook, UniverRuntime } from '../src/renderer/univer-state'
import { collectArrayFollowers, patchWorksheetRangeInner } from '../src/renderer/univer-sync'
import type { WorkbookRangeResult } from '../src/shared/desktop-api'
import { workbook } from './formula-workbook'

// The expected values are Excel's for a list of 1, 2 and 3: plain arithmetic over what
// Microsoft documents MAP, FILTER, SORT, UNIQUE, SEQUENCE, BYROW, SCAN and LET to return
// (support.microsoft.com, one page per function).
const lists = (source: string) => [
  `MAP(${source},LAMBDA(x,x))`,
  `FILTER(${source},${source}>0)`,
  `SORT(${source})`,
  `UNIQUE(${source})`,
  `SEQUENCE(ROWS(${source}))`,
  `BYROW(${source},LAMBDA(r,SUM(r)))`,
  `SCAN(0,${source},LAMBDA(a,x,x))`,
  `LET(a,${source},a)`,
]

const wrappers: [wrap: (list: string) => string, value: number | string][] = [
  [(list) => `SUM(${list})`, 6],
  [(list) => `AVERAGE(${list})`, 2],
  [(list) => `COUNT(${list})`, 3],
  [(list) => `MAX(${list})`, 3],
  [(list) => `INDEX(${list},3)`, 3],
  [(list) => `TEXTJOIN(",",TRUE,${list})`, '1,2,3'],
  [(list) => `SUM(IF(${list}>1,${list}))`, 5],
  [(list) => `SUMPRODUCT(${list})`, 6],
]

// C1 is =SEQUENCE(3), so it spills 1, 2, 3 into C1:C3. F1 is =MAP(C1:C3,LAMBDA(x,x*10)).
const others: [formula: string, value: number | string][] = [
  ['=REDUCE(0,C1:C3,LAMBDA(a,x,a+x))', 6],
  ['=REDUCE(0,C1#,LAMBDA(a,x,a+x))', 6],
  ['=REDUCE(0,C2:C3,LAMBDA(a,x,a+x))', 5],
  ['=SUM(MAP(C2:C3,LAMBDA(x,x)))', 5],
  ['=SUM(SCAN(0,C1:C3,LAMBDA(a,x,a+x)))', 10],
  ['=SUM(BYCOL(C1:C3,LAMBDA(c,SUM(c))))', 6],
  ['=SUM(MAKEARRAY(3,1,LAMBDA(r,c,INDEX(C1:C3,r))))', 6],
  ['=SUM(MAP(C1:C3,C1:C3,LAMBDA(x,y,x*y)))', 14],
  ['=SUM(MAP(OFFSET(C1,0,0,3,1),LAMBDA(x,x)))', 6],
  ['=SUM(MAP(INDIRECT("C1:C3"),LAMBDA(x,x)))', 6],
  ['=LET(f,LAMBDA(x,x),SUM(MAP(C1:C3,f)))', 6],
  ['=SUM(MAP(Other!A1:A3,LAMBDA(x,x)))', 6],
  ['=IF(SUM(MAP(C1:C3,LAMBDA(x,x)))>5,"over","under")', 'over'],
  ['=IFERROR(SUM(MAP(C1:C3,LAMBDA(x,x))),-1)', 6],
  ['=SUM(F1#)', 60],
  ['=SUM(MAP(F1#,LAMBDA(x,x)))', 60],
  ['=SUM(MAP(F1:F3,LAMBDA(x,x)))', 60],
  // an array worked out inside the formula
  ['=COUNT(C1:C3*1)', 3],
  ['=SUM(IF(C1:C3>1,C1:C3))', 5],
  ['=COUNT(SEQUENCE(3))', 3],
  ['=SUM(IFERROR(C1:C3*1,0))', 6],
  ['=SUM(IFERROR(MAP(C1:C3,LAMBDA(x,x)),0))', 6],
  ['=IFERROR(SUM(SORT(C1:C3)),"")', 6],
  ['=IF(C1=1,SUM(FILTER(C1:C3,C1:C3>1)),0)', 5],
  ['=ROUND(SUM(FILTER(C1:C3,C1:C3>1)),2)', 5],
  ['=ROUND(SUMPRODUCT((C1:C3>1)*C1:C3),1)', 5],
  ['=INDEX(C1:C3,MATCH(1,(C1:C3=2)*(C1:C3=2),0))', 2],
  ['=COUNT(INDEX(SORT(C1:C3),0,1))', 3],
  ['=IF(INDEX(C1:C3,MATCH(2,C1:C3,0))>1,"y","n")', 'y'],
  ['=ROUND(C1*Factor,2)', 1],
  ['=ROUND(INDIRECT("C2")*2,0)', 4],
  ['=IF(OFFSET(C1,1,0)>1,"y","n")', 'y'],
  ['=LOOKUP(2,1/(C1:C3>1),C1:C3)', 3],
  // formulas over one of the results above
  ['=E1*2', 12],
  // E3 is =COUNT(MAP(…)), which the server's engine gets wrong
  ['=E3*2', 6],
  ['=IFERROR(E3,-1)', 3],
  ['=Factor*2', 2],
  ['=SUM(F20:F25)+7', 7],
]

const typed: [formula: string, value: number | string][] = [
  ...['C1:C3', 'C1#'].flatMap((source) =>
    lists(source).flatMap((list) =>
      wrappers.map(([wrap, value]): [string, number | string] => [`=${wrap(list)}`, value]),
    ),
  ),
  ...others,
]

const sml = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SHEETS = ['Data', 'Other']

async function blank(path: string) {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${SHEETS.map((_, at) => `<Override PartName="/xl/worksheets/sheet${at + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${sml}" xmlns:r="${office}"><sheets>${SHEETS.map((name, at) => `<sheet name="${name}" sheetId="${at + 1}" r:id="rId${at + 1}"/>`).join('')}</sheets><definedNames><definedName name="Factor">Data!$C$1</definedName></definedNames></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${rel}">${SHEETS.map((_, at) => `<Relationship Id="rId${at + 1}" Type="${office}/worksheet" Target="worksheets/sheet${at + 1}.xml"/>`).join('')}</Relationships>`,
  )
  SHEETS.forEach((_, at) =>
    zip.file(`xl/worksheets/sheet${at + 1}.xml`, `<worksheet xmlns="${sml}"><sheetData/></worksheet>`),
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

/** The two sheets in the grid's engine, with what the editor installs around it. */
async function grid() {
  const book = workbook({
    id: 'wb',
    sheetOrder: SHEETS,
    sheets: Object.fromEntries(
      SHEETS.map((name) => [name, { id: name, name, rowCount: 200, columnCount: 10, cellData: {} }]),
    ),
  })
  const installed = installExcel365Functions({ univer: book.univer } as unknown as UniverRuntime)
  await new Promise((resolve) => setTimeout(resolve, 0))
  const active = book.api.getActiveWorkbook()!
  active.insertDefinedName('Factor', 'Data!$C$1')
  return {
    active,
    recalc: book.recalc,
    sheet: (name: string) => active.getSheetBySheetId(name)!,
    dispose: () => {
      installed.dispose()
      book.dispose()
    },
  }
}

// What spills, typed in this order; then E holds the formulas under test.
const sources = [
  [{ sheet: 'Data', row: 0, column: 2, formula: '=SEQUENCE(3)' }],
  [{ sheet: 'Other', row: 0, column: 0, formula: '=SEQUENCE(3)' }],
  [{ sheet: 'Data', row: 0, column: 5, formula: '=MAP(C1:C3,LAMBDA(x,x*10))' }],
]
const tested = typed.map(([formula], row) => ({ sheet: 'Data', row, column: 4, formula }))
const cells = [...sources.flat(), ...tested]

const binary =
  process.env.XLSX_SIDECAR_PATH ??
  fileURLToPath(new URL('../native/xlsx-engine/target/release/xlsx-sidecar', import.meta.url))

describe('a formula around an array result, saved and opened again', () => {
  const before: unknown[] = []
  const file: unknown[] = []
  const after: unknown[] = []
  let server: { value: { value: unknown } | null; reason: string | null }[] = []

  beforeAll(async () => {
    const dir = await mkdtemp(join(tmpdir(), 'xlsx-array-wrap-'))
    const source = join(dir, 'source.xlsx')
    const target = join(dir, 'saved.xlsx')
    const client = new XlsxSidecarClient(binary)
    try {
      await blank(source)
      const first = await grid()
      // a person types a formula over what already spills
      for (const step of [...sources, tested]) {
        await first.recalc(() =>
          step.forEach((cell) =>
            first.sheet(cell.sheet).getRange(cell.row, cell.column).setFormula(cell.formula),
          ),
        )
      }
      typed.forEach((_, row) => before.push(first.sheet('Data').getRange(row, 4).getCellData()?.v))
      const values = engineFormulaValues(
        first.active as unknown as ActiveWorkbook,
        (addresses, sheetId) =>
          Object.fromEntries(
            addresses.map((address) => {
              const value = first.sheet(sheetId).getRange(address).getCellData()?.v ?? null
              return [address, { value, rawValue: value }]
            }),
          ),
      )
      await saveWorkbookViaSidecar({
        client,
        sourcePath: source,
        targetPath: target,
        edits: cells.map((cell) => ({
          sheetName: cell.sheet,
          row: cell.row,
          column: cell.column,
          writeValue: true,
          cell: { value: null, formula: cell.formula },
        })),
        formulaValues: SHEETS.map((name) => ({
          sheetName: name,
          cells: values.filter((value) => value.sheetId === name),
        })),
      })
      first.dispose()

      const xml = await (await JSZip.loadAsync(await readFile(target)))
        .file('xl/worksheets/sheet1.xml')!
        .async('string')
      typed.forEach((_, row) => {
        const cell = new RegExp(`<c r="E${row + 1}"[^>]*>(?:(?!</c>).)*</c>`).exec(xml)![0]
        const value = /<v>(.*?)<\/v>/.exec(cell)?.[1]
        file.push(cell.includes(' t="str"') || cell.includes(' t="e"') ? value : Number(value))
      })

      // what the server's engine answers when the grid has not calculated
      const answer = await client.recalcCells({
        path: target,
        edits: [],
        reads: [
          {
            sheet: 'Data',
            range: { startRow: 0, endRow: typed.length - 1, startColumn: 4, endColumn: 4 },
          },
        ],
      })
      server = (answer as unknown as { cells: typeof server }).cells

      const opened = (await client.open(target)) as { sessionId: string; sheets: { id: string }[] }
      const second = await grid()
      const reads = await Promise.all(
        SHEETS.map(async (name, at) => {
          // a read may not reach past what the sheet holds
          const own = cells.filter((cell) => cell.sheet === name)
          const range = {
            startRow: 0,
            endRow: Math.max(...own.map((cell) => cell.row)),
            startColumn: 0,
            endColumn: Math.max(...own.map((cell) => cell.column)),
          }
          const read = (await client.readRange({
            sessionId: opened.sessionId,
            sheetId: opened.sheets[at]!.id,
            range,
          })) as WorkbookRangeResult
          return { name, range, read }
        }),
      )
      await second.recalc(() => {
        reads.forEach((entry) => {
          const followers = new Set<string>()
          collectArrayFollowers(followers, entry.read.cells, [])
          patchWorksheetRangeInner(
            second.sheet(entry.name) as never,
            undefined,
            entry.range,
            entry.read.cells,
            [],
            [],
            [],
            null,
            true,
            followers,
          )
        })
      })
      typed.forEach((_, row) => after.push(second.sheet('Data').getRange(row, 4).getCellData()?.v))
      second.dispose()
      await client.close(opened.sessionId)
    } finally {
      client.stop()
      await rm(dir, { recursive: true, force: true })
    }
  }, 20_000)

  it.each(typed.map(([formula, value], row) => ({ formula, value, row })))(
    '$formula',
    ({ value, row }) => {
      expect({ before: before[row], file: file[row], after: after[row] }).toEqual({
        before: value,
        file: value,
        after: value,
      })
    },
  )

  it.each(typed.map(([formula, value], row) => ({ formula, value, row })))(
    'the server answers $formula with that, or not at all',
    ({ value, row }) => {
      const cell = server[row]!
      const answered = cell.reason === null && cell.value !== null
      // an error keeps the stored value too: the save and the grid both treat it so
      if (!answered || String(cell.value!.value).startsWith('#')) return
      expect(cell.value!.value).toBe(value)
    },
  )

  it('the server still answers what it computes rightly', () => {
    const answered = (formula: string) =>
      server[typed.findIndex(([typed]) => typed === formula)]?.value?.value
    expect(
      [
        '=SUM(MAP(C1:C3,LAMBDA(x,x)))',
        '=SUM(SORT(C1:C3))',
        '=INDEX(UNIQUE(C1:C3),3)',
        '=REDUCE(0,C1:C3,LAMBDA(a,x,a+x))',
        '=IF(SUM(MAP(C1:C3,LAMBDA(x,x)))>5,"over","under")',
        '=IF(C1=1,SUM(FILTER(C1:C3,C1:C3>1)),0)',
        '=ROUND(SUM(FILTER(C1:C3,C1:C3>1)),2)',
        '=ROUND(SUMPRODUCT((C1:C3>1)*C1:C3),1)',
        '=INDEX(C1:C3,MATCH(1,(C1:C3=2)*(C1:C3=2),0))',
        '=IF(INDEX(C1:C3,MATCH(2,C1:C3,0))>1,"y","n")',
        '=ROUND(C1*Factor,2)',
        '=LOOKUP(2,1/(C1:C3>1),C1:C3)',
        // none of these reads a cell the engine gets wrong
        '=Factor*2',
        '=SUM(F20:F25)+7',
      ].map(answered),
    ).toEqual([6, 6, 3, 6, 'over', 5, 5, 5, 2, 'y', 1, 3, 2, 7])
  })
})
