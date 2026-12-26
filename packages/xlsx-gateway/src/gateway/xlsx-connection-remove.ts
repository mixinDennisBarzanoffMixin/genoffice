/**
 * Removing a query from a workbook: its `<connection>`, the query tables that
 * load from it and what points at them. The loaded cells stay as they are, and
 * a table stays a table, only no longer one a query fills.
 */
import { resolveRelTarget } from './xlsx-drawing-add'
import {
  decodeAttribute,
  parseRelationships,
  parseSheetElements,
  readAttribute,
  removePartOverride,
  removeRelationshipById,
} from './xlsx-sheets'

interface Package {
  paths(): Promise<readonly string[]>
  has(path: string): Promise<boolean>
  readText(path: string): Promise<string>
  write(path: string, content: string): void
  remove(path: string): void
}

const CONNECTIONS = 'xl/connections.xml'
const CONTENT_TYPES = '[Content_Types].xml'
const WORKBOOK_RELS = 'xl/_rels/workbook.xml.rels'
/** The relationship parts that can point at a query table. */
const OWNER_RELS = /^xl\/(worksheets|tables)\/_rels\/([^/]+)\.rels$/

/** Removes the connections with these ids and returns the workbook part without their names. */
export async function removeConnections(
  pkg: Package,
  ids: readonly string[],
  workbookXml: string,
  touched: Set<string>,
): Promise<string> {
  const wanted = new Set(ids)
  const write = (path: string, content: string) => {
    pkg.write(path, content)
    touched.add(path)
  }
  const drop = async (path: string) => {
    pkg.remove(path)
    touched.add(path)
    write(CONTENT_TYPES, removePartOverride(await pkg.readText(CONTENT_TYPES), path))
  }

  let left = 0
  const connections = (await pkg.readText(CONNECTIONS)).replace(
    /<connection\b[^>]*?(?:\/>|>[\s\S]*?<\/connection>)/g,
    (xml) => {
      const id = readAttribute(/<connection\b[^>]*>/.exec(xml)?.[0] ?? xml, 'id')
      if (id !== undefined && wanted.has(id)) return ''
      left += 1
      return xml
    },
  )
  if (left > 0) write(CONNECTIONS, connections)
  else {
    await drop(CONNECTIONS)
    const rels = await pkg.readText(WORKBOOK_RELS)
    const own = parseRelationships(rels).find((rel) => /\/connections$/.test(rel.type))
    if (own?.id) write(WORKBOOK_RELS, removeRelationshipById(rels, own.id))
  }

  const paths = await pkg.paths()
  const tables = new Map<string, string>()
  for (const path of paths.filter((path) => /^xl\/queryTables\/[^/]+\.xml$/.test(path))) {
    const open = /<queryTable\b[^>]*>/.exec(await pkg.readText(path))?.[0] ?? ''
    const id = readAttribute(open, 'connectionId')
    if (id !== undefined && wanted.has(id)) tables.set(path, decodeAttribute(readAttribute(open, 'name') ?? ''))
  }

  const sheets = parseSheetElements(workbookXml)
  const workbookRels = parseRelationships(await pkg.readText(WORKBOOK_RELS))
  const names: { name: string; sheet: number }[] = []
  for (const relsPath of paths) {
    const match = OWNER_RELS.exec(relsPath)
    if (!match) continue
    const owner = `xl/${match[1]}/${match[2]}`
    const rels = await pkg.readText(relsPath)
    for (const rel of parseRelationships(rels)) {
      if (rel.external || !rel.id || !/\/queryTable$/.test(rel.type)) continue
      const target = resolveRelTarget(owner, rel.target)
      const name = tables.get(target)
      if (name === undefined) continue
      write(relsPath, removeRelationshipById(await pkg.readText(relsPath), rel.id))
      if (match[1] === 'tables') {
        write(
          owner,
          (await pkg.readText(owner))
            .replace(/(<table\b[^>]*?)\s+tableType="queryTable"/, '$1')
            .replace(/<tableColumn\b[^>]*>/g, (column) =>
              column.replace(/\s+(?:queryTableFieldId|uniqueName)="[^"]*"/g, ''),
            ),
        )
        continue
      }
      const sheet = sheets.findIndex((sheet) =>
        workbookRels.some(
          (item) => item.id === sheet.relationshipId && resolveRelTarget('xl/workbook.xml', item.target) === owner,
        ),
      )
      names.push({ name, sheet })
    }
  }
  for (const path of tables.keys()) await drop(path)

  return names
    .reduce(
      (xml, { name, sheet }) =>
        xml.replace(/<definedName\b([^>]*)>[^<]*<\/definedName>\s*/g, (element, open: string) =>
          decodeAttribute(readAttribute(open, 'name') ?? '') === name &&
          readAttribute(open, 'localSheetId') === String(sheet)
            ? ''
            : element,
        ),
      workbookXml,
    )
    .replace(/<definedNames>\s*<\/definedNames>|<definedNames\/>/, '')
}
