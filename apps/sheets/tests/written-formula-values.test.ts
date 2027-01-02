/** Rows are moved by the save itself, so results the editor does not have come from the file just written. */
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { fitsTwice, saveWorkbookViaSidecar } from '@genoffice/xlsx-gateway/gateway/xlsx-package-io'

import { complete } from '../src/main/save-formulas'
import { XlsxSidecarClient } from '../src/main/xlsx-sidecar-client'

const sml = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const types = 'http://schemas.openxmlformats.org/package/2006/content-types'
const rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

// The results in the file are wrong on purpose: 1 and 2 can only have been kept.
const parts = {
  '[Content_Types].xml': `<Types xmlns="${types}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${mime}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${mime}.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${mime}.worksheet+xml"/></Types>`,
  '_rels/.rels': `<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  'xl/workbook.xml': `<workbook xmlns="${sml}" xmlns:r="${office}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${office}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${office}/styles" Target="styles.xml"/></Relationships>`,
  'xl/styles.xml': `<styleSheet xmlns="${sml}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`,
  'xl/worksheets/sheet1.xml': `<worksheet xmlns="${sml}"><sheetData><row r="1"><c r="A1"><v>10</v></c></row><row r="3"><c r="A3"><v>20</v></c><c r="B3"><f>A1+A3</f><v>1</v></c></row><row r="4"><c r="B4"><f>B3*2</f><v>2</v></c></row></sheetData></worksheet>`,
}

let folder = ''
let source = ''
let client: XlsxSidecarClient

beforeAll(async () => {
  folder = await mkdtemp(join(tmpdir(), 'written-values-'))
  source = join(folder, 'source.xlsx')
  const zip = new JSZip()
  Object.entries(parts).forEach(([name, text]) => zip.file(name, text))
  await writeFile(source, await zip.generateAsync({ type: 'nodebuffer' }))
  client = new XlsxSidecarClient(
    process.env.XLSX_SIDECAR_PATH ??
      fileURLToPath(new URL('../native/xlsx-engine/target/release/xlsx-sidecar', import.meta.url)),
  )
})

afterAll(async () => {
  client.stop()
  await rm(folder, { recursive: true, force: true })
})

const ops = [{ sheetName: 'Data', ops: [{ kind: 'insert-rows' as const, index: 1, count: 1 }] }]
const rest = new Map(
  [
    { sheet: 'Data', row: 3, column: 1, formula: '=A1+A4' },
    { sheet: 'Data', row: 4, column: 1, formula: '=B4*2' },
  ].map((cell) => [JSON.stringify([cell.sheet, cell.row, cell.column]), cell]),
)

it('stores the results of moved formulas in the same save', async () => {
  const targetPath = join(folder, 'saved.xlsx')
  const saved = await saveWorkbookViaSidecar({
    client,
    sourcePath: source,
    targetPath,
    edits: [],
    structuralOps: ops,
    writtenFormulaValues: async (path) =>
      (await complete({ recalc: (args) => client.recalcCells(args) }, path, rest)).values,
  })
  expect(saved.touchedEntries).toContain('xl/worksheets/sheet1.xml')
  const sheet = (await JSZip.loadAsync(await readFile(targetPath))).file('xl/worksheets/sheet1.xml')
  if (!sheet) throw new Error('The saved workbook has no sheet')
  const xml = await sheet.async('string')
  expect(xml).toMatch(/<c r="B4"[^>]*><f>A1\+A4<\/f><v>30<\/v><\/c>/)
  expect(xml).toMatch(/<c r="B5"[^>]*><f>B4\*2<\/f><v>60<\/v><\/c>/)
  expect((await readdir(folder)).sort()).toEqual(['saved.xlsx', 'source.xlsx'])
})

it('leaves the workbook as it was when the results do not fit the file', async () => {
  const targetPath = join(folder, 'kept.xlsx')
  await writeFile(targetPath, 'before')
  const wrong = { recalc: async () => ({ cells: [], cached: false }) }
  await expect(
    saveWorkbookViaSidecar({
      client,
      sourcePath: source,
      targetPath,
      edits: [],
      structuralOps: ops,
      writtenFormulaValues: async (path) => (await complete(wrong, path, rest)).values,
    }),
  ).rejects.toThrow('coordinates missing')
  expect(await readFile(targetPath, 'utf8')).toBe('before')
  expect((await readdir(folder)).sort()).toEqual(['kept.xlsx', 'saved.xlsx', 'source.xlsx'])
})

it('writes a second time only what the host has room for', () => {
  const mib = 1024 * 1024
  const entry = { name: 'xl/media/image1.png', crc32: 0, uncompressedSize: 0 }
  const plan = (text: string, image: number) => ({
    replaced: new Map([['xl/worksheets/sheet1.xml', text]]),
    added: new Map<string, string>(),
    addedBinary: new Map([['xl/media/image2.png', new Uint8Array(image)]]),
  })
  const small = [{ ...entry, compressedSize: mib }]
  expect(fitsTwice(plan('a'.repeat(4 * mib), mib), small)).toBe(true)
  expect(fitsTwice(plan('數'.repeat(6 * mib), 0), small)).toBe(false)
  expect(fitsTwice(plan('a', 20 * mib), small)).toBe(false)
  expect(fitsTwice(plan('a', 0), [{ ...entry, compressedSize: 35 * mib }])).toBe(false)
})
