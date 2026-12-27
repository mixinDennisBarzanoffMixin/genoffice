/**
 * Queries a workbook loads from its project's data. A `<connection>` names the
 * project's source and the table or saved query it reads, never a server or a
 * password, in an extension Excel carries along untouched.
 */
import {
  allocatePartPath,
  appendRelationship,
  registerContentTypeOverride,
  relativeTarget,
  relsPathFor,
  resolveRelTarget,
  type MutablePackage,
} from './xlsx-drawing-add'
import {
  decodeAttribute,
  parseRelationships,
  parseSheetElements,
  readAttribute,
} from './xlsx-sheets'
import { appendDefinedNames, escapeXmlText } from './xlsx-defined-names'

/** What a query loads: a table of a project data connection, or a cleaned table saved over one. */
export interface ProjectData {
  readonly source: string
  readonly table?: { readonly schema: string; readonly table: string } | undefined
  readonly dataset?: string | undefined
}

export type ProjectQueryChange =
  /** A new query, its rows already on the sheet. */
  | {
      readonly kind: 'add'
      readonly name: string
      readonly defined: string
      readonly sheet: string
      readonly range: string
      readonly data: ProjectData
    }
  /** A database connection of the file, now read from the project instead. */
  | { readonly kind: 'tie'; readonly connectionId: string; readonly data: ProjectData }

export class ProjectQueryError extends Error {}

const CONNECTIONS = 'xl/connections.xml'
const WORKBOOK = 'xl/workbook.xml'
const WORKBOOK_RELS = 'xl/_rels/workbook.xml.rels'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SPREADSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const URI = '{5E0B1D3A-2C7F-4B8E-9A41-6D0C8F2B7E15}'
const NAMESPACE = 'https://veritly.com/spreadsheetml/project-data'

const escape = (value: string) => escapeXmlText(value).replaceAll('"', '&quot;')

/** The project data a `<connection>` element names, if it names any. */
export function projectDataOf(connectionXml: string): ProjectData | undefined {
  const open = /<veritly:projectData\b[^>]*>/.exec(connectionXml)?.[0]
  if (!open) return undefined
  const read = (name: string) => {
    const value = readAttribute(open, name)
    return value === undefined ? undefined : decodeAttribute(value)
  }
  const source = read('source')
  if (!source) return undefined
  const dataset = read('dataset')
  if (dataset) return { source, dataset }
  const schema = read('schema')
  const table = read('table')
  return schema && table ? { source, table: { schema, table } } : undefined
}

function extension(data: ProjectData): string {
  const target = data.table
    ? `schema="${escape(data.table.schema)}" table="${escape(data.table.table)}"`
    : `dataset="${escape(data.dataset ?? '')}"`
  return (
    `<ext uri="${URI}" xmlns:veritly="${NAMESPACE}">` +
    `<veritly:projectData source="${escape(data.source)}" ${target}/></ext>`
  )
}

/** The element with its project data set, whatever it named before. */
function tied(connectionXml: string, data: ProjectData): string {
  const bare = connectionXml.replace(new RegExp(`<ext uri="\\${URI}"[\\s\\S]*?</ext>`), '')
  if (bare.includes('</extLst>')) return bare.replace('</extLst>', () => `${extension(data)}</extLst>`)
  const list = `<extLst>${extension(data)}</extLst>`
  if (bare.endsWith('/>')) return `${bare.slice(0, -2)}>${list}</connection>`
  return bare.replace(/<\/connection>$/, () => `${list}</connection>`)
}

async function sheetPart(pkg: MutablePackage, workbookXml: string, sheetName: string) {
  const sheets = parseSheetElements(workbookXml)
  const at = sheets.findIndex((sheet) => sheet.name === sheetName)
  const rel = parseRelationships(await pkg.readText(WORKBOOK_RELS)).find(
    (item) => item.id === sheets[at]?.relationshipId,
  )
  if (!rel) throw new ProjectQueryError(`The sheet "${sheetName}" a query loads to is gone.`)
  return { at, path: resolveRelTarget(WORKBOOK, rel.target) }
}

async function connectionsPart(pkg: MutablePackage, touched: Set<string>): Promise<string> {
  if (await pkg.has(CONNECTIONS)) return pkg.readText(CONNECTIONS)
  await registerContentTypeOverride(pkg, CONNECTIONS, `${SPREADSHEET}.connections+xml`, touched)
  await appendRelationship(pkg, WORKBOOK_RELS, `${RELS}/connections`, 'connections.xml')
  touched.add(WORKBOOK_RELS)
  const empty = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><connections xmlns="${MAIN}"></connections>`
  pkg.add(CONNECTIONS, empty)
  return empty
}

/** Writes new and re-tied project queries, and returns the workbook part with the new names. */
export async function applyProjectQueries(
  pkg: MutablePackage,
  changes: readonly ProjectQueryChange[],
  workbookXml: string,
  touched: Set<string>,
): Promise<string> {
  let workbook = workbookXml
  for (const change of changes) {
    const connections = await connectionsPart(pkg, touched)
    touched.add(CONNECTIONS)
    if (change.kind === 'tie') {
      let found = false
      pkg.write(
        CONNECTIONS,
        connections.replace(/<connection\b[^>]*?(?:\/>|>[\s\S]*?<\/connection>)/g, (element) => {
          const open = /<connection\b[^>]*>/.exec(element)?.[0] ?? element
          if (readAttribute(open, 'id') !== change.connectionId) return element
          found = true
          return tied(element, change.data)
        }),
      )
      if (!found) throw new ProjectQueryError('The connection to tie is gone from the workbook.')
      continue
    }
    const ids = [...connections.matchAll(/<connection\b[^>]*\bid="(\d+)"/g)].map((match) =>
      Number(match[1]),
    )
    const id = Math.max(0, ...ids) + 1
    // Excel tells connections apart by name.
    const taken = [...connections.matchAll(/<connection\b[^>]*\bname="([^"]*)"/g)].map((match) =>
      decodeAttribute(match[1] ?? '').toLowerCase(),
    )
    let name = change.name
    for (let copy = 2; taken.includes(name.toLowerCase()); copy++) name = `${change.name} (${copy})`
    const element =
      `<connection id="${id}" name="${escape(name)}" type="5" refreshedVersion="8" saveData="1">` +
      `<dbPr connection="Provider=Veritly" command="${escape(name)}"/>` +
      `<extLst>${extension(change.data)}</extLst></connection>`
    pkg.write(
      CONNECTIONS,
      connections.includes('</connections>')
        ? connections.replace('</connections>', () => `${element}</connections>`)
        : connections.replace(
            /<connections\b([^>]*)\/>/,
            (_, attrs: string) => `<connections${attrs}>${element}</connections>`,
          ),
    )

    const sheet = await sheetPart(pkg, workbook, change.sheet)
    const part = await allocatePartPath(pkg, 'xl/queryTables/queryTable', '.xml')
    pkg.add(
      part,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><queryTable xmlns="${MAIN}" name="${escape(change.defined)}" connectionId="${id}" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0"/>`,
    )
    touched.add(part)
    await registerContentTypeOverride(pkg, part, `${SPREADSHEET}.queryTable+xml`, touched)
    const rels = relsPathFor(sheet.path)
    await appendRelationship(pkg, rels, `${RELS}/queryTable`, relativeTarget(sheet.path, part))
    touched.add(rels)

    const range = change.range.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
    const reference = `'${change.sheet.replaceAll("'", "''")}'!${range}`
    workbook = appendDefinedNames(
      workbook,
      `<definedName name="${escape(change.defined)}" localSheetId="${sheet.at}" hidden="1">${escapeXmlText(reference)}</definedName>`,
    )
  }
  return workbook
}
