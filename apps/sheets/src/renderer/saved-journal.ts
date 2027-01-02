/**
 * Re-expresses the journal against a file a save has just written, while the
 * grid stays as it is: what the save wrote leaves the journal, and whatever was
 * done meanwhile, an undo included, stays as a change to that file.
 */
import {
  rekeyRedactionStates,
  type SheetRedactionState,
} from '@genoffice/xlsx-gateway/gateway/xlsx-redaction'
import type {
  WorkbookFile,
  WorkbookPivotAdd,
  WorkbookTableAdd,
  WorkbookTableEdit,
  WorkbookVisualObject,
} from '../shared/desktop-api'
import {
  markSaved,
  snapshotJournalCells,
  type EditJournal,
  type JournalCellSnapshot,
  type SheetJournal,
  type VisualEditEntry,
} from './edit-journal'
import { readdress } from './saved-address'
import { forgetRemoved } from './shift-pending'

export interface SentSnapshot extends JournalCellSnapshot {
  readonly sheets: SheetJournal
  /** Entries that would be written twice if a later save sent them again. */
  readonly additions: ReadonlySet<unknown>
  /** The write carries picture or chart changes, whose undo steps go stale. */
  readonly drawings: boolean
  /** The added sparklines, pictures in cells and fills it writes: taken back, they stay in the file. */
  readonly placed: readonly Placed[]
  /** Added tables, pivot tables and visuals as they were written: the journal's own change in place. */
  readonly tables: ReadonlyMap<WorkbookTableAdd, WorkbookTableAdd>
  readonly pivots: ReadonlyMap<WorkbookPivotAdd, WorkbookPivotAdd>
  readonly visuals: ReadonlyMap<string, WorkbookVisualObject>
  /** Changes to what the file held, under the keys a later change of them merges into. */
  readonly tableEdits: ReadonlyMap<string, WorkbookTableEdit>
  readonly visualEdits: ReadonlyMap<string, VisualEditEntry>
  /** Pictures taken out of cells, by their cell in the file the save started from. */
  readonly pictures: ReadonlyMap<string, ReadonlySet<string>>
}

/** A sheet added and removed before any save: nothing on it rides this write. */
function unsent(journal: EditJournal, sheetId: string): boolean {
  return journal.sheets.added.has(sheetId) && journal.sheets.removed.has(sheetId)
}

/** What would be written twice if a later save sent it again. */
function additions(journal: EditJournal): unknown[] {
  const sent = (sheetId: string) => !unsent(journal, sheetId)
  return [
    ...journal.tableAdds.filter((table) => sent(table.sheetId)),
    ...journal.pivotAdds.filter((pivot) => sent(pivot.sheetId) && sent(pivot.sourceSheetId)),
    // Rows moving under these replaces the object, so they go by id.
    // One cleared with its cell was not sent, and an undo may still bring it back.
    ...journal.cellImageAdds
      .filter((image) => !image.cleared && sent(image.sheetId))
      .map((image) => image.id),
    ...journal.visualAdds.filter((visual) => sent(visual.sheetId)).map((visual) => visual.id),
    ...journal.sparklineAdds
      .filter((sparkline) => sent(sparkline.sheetId))
      .map((sparkline) => sparkline.id),
    ...[...journal.bulkConstantFills]
      .filter(([sheetId]) => sent(sheetId))
      .flatMap(([, fills]) => fills)
      .map((fill) => fill.journalId),
    ...journal.projectQueries.values(),
    ...journal.removedConnections,
    ...[...journal.tableEdits.values()].filter((edit) => sent(edit.sheetId)),
    ...journal.chartEdits.values(),
    ...[...journal.visualEdits.values()].filter((edit) => sent(edit.sheetId)),
  ]
}

export interface Placed {
  readonly id: string | number
  readonly sheetId: string
  /** Set for a picture in a cell. */
  readonly row?: number
  readonly column?: number
}

export function placed(journal: EditJournal): Placed[] {
  const sent = (sheetId: string) => !unsent(journal, sheetId)
  return [
    ...journal.sparklineAdds
      .filter((sparkline) => sent(sparkline.sheetId))
      .map(({ id, sheetId }) => ({ id, sheetId })),
    ...journal.cellImageAdds
      .filter((image) => !image.cleared && sent(image.sheetId))
      .map(({ id, sheetId, row, column }) => ({ id, sheetId, row, column })),
    ...[...journal.bulkConstantFills]
      .filter(([sheetId]) => sent(sheetId))
      .flatMap(([, fills]) => fills)
      .map((fill) => ({ id: fill.journalId, sheetId: fill.sheetId })),
  ]
}

export function snapshotSent(journal: EditJournal): SentSnapshot {
  const sent = (sheetId: string) => !unsent(journal, sheetId)
  const visuals = journal.visualAdds.filter((visual) => sent(visual.sheetId))
  const visualEdits = [...journal.visualEdits].filter(([, edit]) => sent(edit.sheetId))
  const images = journal.cellImageAdds.filter((image) => !image.cleared && sent(image.sheetId))
  return {
    ...snapshotJournalCells(journal),
    sheets: {
      added: new Map(journal.sheets.added),
      removed: new Set(journal.sheets.removed),
      renamed: new Map([...journal.sheets.renamed].filter(([sheetId]) => sent(sheetId))),
      hidden: new Map([...journal.sheets.hidden].filter(([sheetId]) => sent(sheetId))),
      tabColor: new Map([...journal.sheets.tabColor].filter(([sheetId]) => sent(sheetId))),
      orderDirty: journal.sheets.orderDirty,
    },
    additions: new Set(additions(journal)),
    placed: placed(journal),
    tables: new Map(
      journal.tableAdds
        .filter((table) => sent(table.sheetId))
        .map((table) => [table, structuredClone(table)]),
    ),
    pivots: new Map(
      journal.pivotAdds
        .filter((pivot) => sent(pivot.sheetId) && sent(pivot.sourceSheetId))
        .map((pivot) => [pivot, structuredClone(pivot)]),
    ),
    visuals: new Map(visuals.map((visual) => [visual.id, structuredClone(visual)])),
    tableEdits: new Map([...journal.tableEdits].filter(([, edit]) => sent(edit.sheetId))),
    visualEdits: new Map(visualEdits),
    pictures: new Map(
      [...journal.cellImageRemovals].map(([sheetId, cells]) => [sheetId, new Set(cells)]),
    ),
    drawings:
      visuals.length > 0 ||
      visualEdits.length > 0 ||
      images.length > 0 ||
      journal.cellImageRemovals.size > 0 ||
      journal.chartEdits.size > 0,
  }
}

function drop<T>(items: T[], gone: (item: T) => boolean): void {
  items.splice(0, items.length, ...items.filter((item) => !gone(item)))
}

function forget(journal: EditJournal, sent: SentSnapshot, again: ReadonlySet<string>): void {
  const held = (item: unknown) => sent.additions.has(item)
  forgetRemoved(journal, held)
  drop(journal.tableAdds, held)
  drop(journal.pivotAdds, held)
  drop(journal.cellImageAdds, (image) => held(image.id))
  drop(journal.visualAdds, (visual) => held(visual.id) && !again.has(visual.id))
  drop(journal.sparklineAdds, (sparkline) => held(sparkline.id))
  for (const map of [
    journal.tableEdits,
    journal.chartEdits,
    journal.visualEdits,
    journal.projectQueries,
  ]) {
    for (const [key, value] of map) if (held(value)) map.delete(key)
  }
  for (const [sheetId, fills] of journal.bulkConstantFills) {
    const left = fills.filter((fill) => !held(fill.journalId))
    if (left.length === 0) journal.bulkConstantFills.delete(sheetId)
    else journal.bulkConstantFills.set(sheetId, left)
  }
  for (const id of journal.removedConnections) if (held(id)) journal.removedConnections.delete(id)
}

/** Drops everything pending for a sheet the file no longer has. */
function purge(journal: EditJournal, sheetId: string): void {
  for (const held of [
    journal.cells,
    journal.cellImageRemovals,
    journal.bulkConstantFills,
    journal.structuralOps,
    journal.hyperlinks,
    journal.pageSetup,
    journal.sheetProtection,
    journal.protectedRangesDirty,
    journal.filterDirty,
    journal.cfDirty,
    journal.dvDirty,
    journal.noteDirty,
    journal.sheets.renamed,
    journal.sheets.hidden,
    journal.sheets.tabColor,
  ]) {
    held.delete(sheetId)
  }
  drop(journal.notePictures, (note) => note.sheetId === sheetId)
  for (const [path, update] of journal.pivotRefreshUpdates) {
    if (update.sheetId === sheetId) journal.pivotRefreshUpdates.delete(path)
  }
}

/** A sheet as a workbook lists it; one an earlier save added goes by its alias there. */
export function savedSheet(journal: EditJournal, workbook: WorkbookFile, sheetId: string) {
  const saved = journal.aliases.has(sheetId) ? journal.aliases.get(sheetId) : sheetId
  return workbook.sheets.find((sheet) => sheet.id === saved)
}

function must(journal: EditJournal, workbook: WorkbookFile, sheetId: string) {
  const sheet = savedSheet(journal, workbook, sheetId)
  if (!sheet) throw new Error(`The saved workbook has no sheet ${sheetId}`)
  return sheet
}

/**
 * The marks that withhold cells, moved as the save moved those cells: the next
 * save sends them in the written file's rows, columns and sheet names.
 */
export function rekeyWritten(
  marks: readonly SheetRedactionState[],
  journal: EditJournal,
  sent: SentSnapshot,
  before: WorkbookFile,
): SheetRedactionState[] {
  const { added, removed, renamed } = sent.sheets
  const name = (sheetId: string) => must(journal, before, sheetId).name
  const held = (sheetId: string) => !added.has(sheetId)
  return rekeyRedactionStates(
    marks,
    [...renamed]
      .filter(([sheetId]) => held(sheetId))
      .map(([sheetId, newName]) => ({ sheetName: name(sheetId), newName })),
    [...removed].filter(held).map(name),
    [...sent.structuralOps]
      .filter(([sheetId]) => held(sheetId))
      .map(([sheetId, ops]) => ({
        sheetName: renamed.has(sheetId) ? renamed.get(sheetId)! : name(sheetId),
        ops,
      })),
  )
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
): WorkbookVisualObject[] {
  const sheets = journal.sheets
  const original = (sheetId: string) => savedSheet(journal, before, sheetId)
  for (const [sheetId, sheet] of sent.sheets.added) {
    if (sent.sheets.removed.has(sheetId)) continue
    const saved = file.sheets.find((candidate) => candidate.name === sheet.name)
    if (!saved) throw new Error(`The saved workbook has no sheet ${sheet.name}`)
    journal.aliases.set(sheetId, saved.id)
    const name = sheets.added.get(sheetId)?.name
    sheets.added.delete(sheetId)
    if (name !== undefined && name !== sheet.name) sheets.renamed.set(sheetId, name)
  }
  // Read while the written ops still say which came later.
  const { again, drawn } = readdress(journal, sent, file)
  markSaved(journal, sent)
  forget(journal, sent, again)
  settle(sheets.renamed, sent.sheets.renamed, (sheetId) => must(journal, before, sheetId).name)
  // Back under its old name: nothing to rename.
  for (const [sheetId, name] of sheets.renamed) {
    if (savedSheet(journal, file, sheetId)?.name === name) {
      sheets.renamed.delete(sheetId)
    }
  }
  settle(sheets.hidden, sent.sheets.hidden, (sheetId) => original(sheetId)?.hidden === true)
  settle(sheets.tabColor, sent.sheets.tabColor, (sheetId) => {
    const color = original(sheetId)?.tabColor
    return color === undefined ? null : color
  })
  // After the settings, which may name a removed sheet again. A removal that is written cannot be undone while it is (see `deleting`).
  for (const sheetId of sent.sheets.removed) {
    if (sent.sheets.added.has(sheetId)) continue
    sheets.removed.delete(sheetId)
    purge(journal, sheetId)
  }
  sheets.orderDirty = moved
  return drawn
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
