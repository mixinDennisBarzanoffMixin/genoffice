import { describe, expect, it } from 'vitest'
import { removeConnections } from '../src/gateway/xlsx-connection-remove'
import { listWorkbookQueries } from '../src/gateway/xlsx-connections'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rel = (kind: string, target: string, id = 'rId1') =>
  `<Relationship Id="${id}" Type="${REL}/${kind}" Target="${target}"/>`

/// A table query on "Rates" and a plain range query on "Codes".
function workbook(): Map<string, string> {
  return new Map(
    Object.entries({
      '[Content_Types].xml':
        '<Types><Override PartName="/xl/connections.xml" ContentType="c"/><Override PartName="/xl/queryTables/queryTable1.xml" ContentType="q"/><Override PartName="/xl/queryTables/queryTable2.xml" ContentType="q"/></Types>',
      'xl/connections.xml':
        '<connections><connection id="1" name="Rates" type="4"><webPr url="https://a.test/1"/></connection><connection id="2" name="Codes" type="4"><webPr url="https://a.test/2"/></connection></connections>',
      'xl/workbook.xml': `<workbook xmlns:r="${REL}"><sheets><sheet name="Rates" sheetId="1" r:id="rId1"/><sheet name="Codes" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="ExternalData_2" localSheetId="1">Codes!$A$1:$B$3</definedName></definedNames></workbook>`,
      'xl/_rels/workbook.xml.rels': `<Relationships>${rel('worksheet', 'worksheets/sheet1.xml')}${rel('worksheet', 'worksheets/sheet2.xml', 'rId2')}${rel('connections', 'connections.xml', 'rId3')}</Relationships>`,
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships>${rel('table', '../tables/table1.xml')}</Relationships>`,
      'xl/worksheets/_rels/sheet2.xml.rels': `<Relationships>${rel('queryTable', '../queryTables/queryTable2.xml')}</Relationships>`,
      'xl/tables/table1.xml':
        '<table id="1" displayName="Rates" ref="A1:B3" tableType="queryTable"><tableColumns count="1"><tableColumn id="1" uniqueName="1" name="Code" queryTableFieldId="1"/></tableColumns></table>',
      'xl/tables/_rels/table1.xml.rels': `<Relationships>${rel('queryTable', '../queryTables/queryTable1.xml')}</Relationships>`,
      'xl/queryTables/queryTable1.xml': '<queryTable name="ExternalData_1" connectionId="1"/>',
      'xl/queryTables/queryTable2.xml': '<queryTable name="ExternalData_2" connectionId="2"/>',
    }),
  )
}

async function remove(parts: Map<string, string>, ids: string[]) {
  const workbookXml = await removeConnections(
    {
      paths: async () => [...parts.keys()],
      has: async (path) => parts.has(path),
      readText: async (path) => parts.get(path)!,
      write: (path, content) => void parts.set(path, content),
      remove: (path) => void parts.delete(path),
    },
    ids,
    parts.get('xl/workbook.xml')!,
    new Set(),
  )
  parts.set('xl/workbook.xml', workbookXml)
  return parts
}

const list = (parts: Map<string, string>) => listWorkbookQueries(async (path) => parts.get(path))

describe('removeConnections', () => {
  it('leaves a plain table and keeps the other query', async () => {
    const parts = await remove(workbook(), ['1'])
    expect((await list(parts)).map((query) => query.name)).toEqual(['Codes'])
    expect(parts.has('xl/queryTables/queryTable1.xml')).toBe(false)
    expect(parts.get('xl/tables/table1.xml')).toBe(
      '<table id="1" displayName="Rates" ref="A1:B3"><tableColumns count="1"><tableColumn id="1" name="Code"/></tableColumns></table>',
    )
    expect(parts.get('[Content_Types].xml')).not.toContain('queryTable1')
    expect(parts.get('xl/workbook.xml')).toContain('ExternalData_2')
  })

  it("drops a range query's name, and the connections part with the last connection", async () => {
    const parts = await remove(workbook(), ['1', '2'])
    expect(parts.has('xl/connections.xml')).toBe(false)
    expect(parts.get('xl/_rels/workbook.xml.rels')).not.toContain('connections')
    expect(parts.get('xl/workbook.xml')).not.toContain('definedName')
    expect(await list(parts)).toEqual([])
  })
})
