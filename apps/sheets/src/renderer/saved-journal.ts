/**
 * Re-expresses the journal against a file a save has just written, while the
 * grid stays as it is: what the save wrote leaves the journal, and whatever was
 * done meanwhile, an undo included, stays as a change to that file.
 */
import type { WorkbookFile } from '../shared/desktop-api'
import {
  markSaved,
  snapshotJournalCells,
  type EditJournal,
  type JournalCellSnapshot,
  type SheetJournal,
} from './edit-journal'

export interface SentSnapshot extends JournalCellSnapshot {
  readonly sheets: SheetJournal
  /** Entries that would be written twice if a later save sent them again. */
  readonly additions: ReadonlySet<unknown>
}

function additions(journal: EditJournal): unknown[] {
  return [
    ...journal.tableAdds,
    ...journal.tableEdits.values(),
    ...journal.pivotAdds,
    ...journal.chartEdits.values(),
    ...journal.visualEdits.values(),
    ...journal.cellImageAdds,
    // Rows moving under these replaces the object, so they go by id.
    ...journal.visualAdds.map((visual) => visual.id),
    ...journal.sparklineAdds.map((sparkline) => sparkline.id),
    ...[...journal.bulkConstantFills.values()].flat().map((fill) => fill.journalId),
    ...journal.removedConnections,
  ]
}

export function snapshotSent(journal: EditJournal): SentSnapshot {
  return {
    ...snapshotJournalCells(journal),
    sheets: {
      added: new Map(journal.sheets.added),
      removed: new Set(journal.sheets.removed),
      renamed: new Map(journal.sheets.renamed),
      hidden: new Map(journal.sheets.hidden),
      tabColor: new Map(journal.sheets.tabColor),
      orderDirty: journal.sheets.orderDirty,
    },
    additions: new Set(additions(journal)),
  }
}

function drop<T>(items: T[], gone: (item: T) => boolean): void {
  items.splice(0, items.length, ...items.filter((item) => !gone(item)))
}

function forget(journal: EditJournal, sent: SentSnapshot): void {
  const held = (item: unknown) => sent.additions.has(item)
  drop(journal.tableAdds, held)
  drop(journal.pivotAdds, held)
  drop(journal.cellImageAdds, held)
  drop(journal.visualAdds, (visual) => held(visual.id))
  drop(journal.sparklineAdds, (sparkline) => held(sparkline.id))
  for (const map of [journal.tableEdits, journal.chartEdits, journal.visualEdits]) {
    for (const [key, value] of map) if (held(value)) map.delete(key)
  }
  for (const [sheetId, fills] of journal.bulkConstantFills) {
    const left = fills.filter((fill) => !held(fill.journalId))
    if (left.length === 0) journal.bulkConstantFills.delete(sheetId)
    else journal.bulkConstantFills.set(sheetId, left)
  }
  for (const id of journal.removedConnections) if (held(id)) journal.removedConnections.delete(id)
}

/** A setting that differs from what was written stays; one put back is set back. */
function settle<T>(
  now: Map<string, T>,
  wrote: ReadonlyMap<string, T>,
  original: (sheetId: string) => T,
): void {
  for (const [sheetId, value] of wrote) {
    const current = now.get(sheetId)
    if (current === value) now.delete(sheetId)
    else if (current === undefined) now.set(sheetId, original(sheetId))
  }
}

/**
 * `before` is the file the save started from, `file` the one it wrote; `moved`
 * says whether the tabs moved again. A sheet the save added goes on under its
 * grid id, so its id in the file is noted for later requests.
 */
export function rebaseJournal(
  journal: EditJournal,
  sent: SentSnapshot,
  before: WorkbookFile,
  file: WorkbookFile,
  moved: boolean,
): void {
  markSaved(journal, sent)
  forget(journal, sent)
  const sheets = journal.sheets
  const find = (workbook: WorkbookFile, sheetId: string) => {
    const saved = journal.aliases.has(sheetId) ? journal.aliases.get(sheetId) : sheetId
    return workbook.sheets.find((sheet) => sheet.id === saved)
  }
  const original = (sheetId: string) => find(before, sheetId)
  for (const [sheetId, sheet] of sent.sheets.added) {
    if (sent.sheets.removed.has(sheetId)) continue
    const saved = file.sheets.find((candidate) => candidate.name === sheet.name)
    if (saved) journal.aliases.set(sheetId, saved.id)
    const name = sheets.added.get(sheetId)?.name
    sheets.added.delete(sheetId)
    if (name !== undefined && name !== sheet.name) sheets.renamed.set(sheetId, name)
  }
  // A removal that is written cannot be undone while it is (see `deleting`).
  for (const sheetId of sent.sheets.removed) {
    if (!sent.sheets.added.has(sheetId)) sheets.removed.delete(sheetId)
  }
  settle(sheets.renamed, sent.sheets.renamed, (sheetId) => original(sheetId)!.name)
  // Back under its old name: nothing to rename.
  for (const [sheetId, name] of sheets.renamed) {
    if (find(file, sheetId)?.name === name) {
      sheets.renamed.delete(sheetId)
    }
  }
  settle(sheets.hidden, sent.sheets.hidden, (sheetId) => original(sheetId)?.hidden === true)
  settle(sheets.tabColor, sent.sheets.tabColor, (sheetId) => {
    const color = original(sheetId)?.tabColor
    return color === undefined ? null : color
  })
  sheets.orderDirty = moved
}

/** A save request in the ids the file has: sheets added by an earlier save keep their grid ids. */
export function underSavedIds<T>(request: T, aliases: ReadonlyMap<string, string>): T {
  if (aliases.size === 0) return request
  const saved = (value: unknown): unknown =>
    typeof value === 'string' && aliases.has(value) ? aliases.get(value) : value
  const walk = (value: unknown): unknown => {
    if (Array.isArray(value)) return value.map(walk)
    if (typeof value !== 'object' || value === null) return value
    return Object.fromEntries(
      Object.entries(value).map(([key, item]) => {
        if (key === 'sheetId' || key === 'sourceSheetId') return [key, saved(item)]
        if (key === 'sheetOrder' && Array.isArray(item)) return [key, item.map(saved)]
        return [key, walk(item)]
      }),
    )
  }
  return walk(request) as T
}
