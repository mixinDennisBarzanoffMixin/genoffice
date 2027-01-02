/**
 * A change made while a save was writing the thing it changes: the file now
 * names it otherwise than the journal does. A table is under its new name, an
 * added table, picture or pivot table is one of the file's own, and drawing
 * anchors after a removed one have moved up. The change is put in those terms,
 * so the next save writes it.
 */
import { columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'
import type { WorkbookFile, WorkbookTableEdit, WorkbookVisualObject } from '../shared/desktop-api'
import {
  recordPivotCacheRefresh,
  recordPivotRefreshUpdate,
  recordTableEdit,
  shiftVisualForStructuralOp,
  type EditJournal,
  type StructuralJournalOp,
} from './edit-journal'
import { placed, type SentSnapshot } from './saved-journal'
import { shiftPending, type PendingRanges } from './shift-pending'
import { fileToScreen } from './view-transform'

type Sheet = WorkbookFile['sheets'][number]
type Anchored = {
  readonly drawingPath?: string | undefined
  readonly drawingIndex?: number | undefined
}

const same = (left: unknown, right: unknown): boolean =>
  JSON.stringify(left) === JSON.stringify(right)

/** The fields of `now` that the write of `then` does not have. */
function changed<T extends object>(then: T, now: T): Partial<T> {
  return Object.fromEntries(
    Object.entries(now).filter(([key, value]) => !same(then[key as keyof T], value)),
  ) as Partial<T>
}

/**
 * Where a written anchor is now; null once it was removed. Anchors after a
 * removed one move up, and those given a z-order permute among their places.
 */
export function movedAnchors(sent: SentSnapshot): <T extends Anchored>(anchor: T) => T | null {
  const edits = [...sent.visualEdits.values()].filter((edit) => sent.additions.has(edit))
  return (anchor) => {
    const { drawingPath, drawingIndex } = anchor
    if (drawingPath === undefined || drawingIndex === undefined) return anchor
    const here = edits.filter((edit) => edit.drawingPath === drawingPath)
    if (here.some((edit) => edit.remove && edit.drawingIndex === drawingIndex)) return null
    const ordered = here.filter((edit) => !edit.remove && edit.zIndex !== undefined)
    const places = ordered.map((edit) => edit.drawingIndex).sort((a, b) => a - b)
    const stack = ordered
      .sort((a, b) => a.zIndex! - b.zIndex! || a.drawingIndex - b.drawingIndex)
      .map((edit) => edit.drawingIndex)
    const at = stack.indexOf(drawingIndex)
    const place = at < 0 ? drawingIndex : places[at]!
    const above = here.filter((edit) => edit.remove && edit.drawingIndex < place).length
    return { ...anchor, drawingIndex: place - above }
  }
}

/** A pending table or pivot table as the row and column changes since the write would leave it. */
function shifted<T extends object>(
  kind: 'tableAdds' | 'pivotAdds',
  entry: T,
  late: ReadonlyMap<string, readonly StructuralJournalOp[]>,
): T | undefined {
  const pending: PendingRanges = { tableAdds: [], tableEdits: new Map(), pivotAdds: [] }
  const held = pending[kind] as unknown as T[]
  held.push(structuredClone(entry))
  for (const [sheetId, ops] of late) {
    for (const op of ops) {
      if (!('index' in op) || op.kind === 'move-rows') continue
      shiftPending(pending, sheetId, {
        axis: op.kind === 'insert-cols' || op.kind === 'remove-cols' ? 'column' : 'row',
        index: op.index,
        count: op.count,
        removing: op.kind === 'remove-rows' || op.kind === 'remove-cols',
      })
    }
  }
  return held[0]
}

function tables(
  journal: EditJournal,
  sent: SentSnapshot,
  late: ReadonlyMap<string, readonly StructuralJournalOp[]>,
): void {
  // All written ones leave first: with chained renames, one's new name is another's old one.
  const renamed = [...sent.tableEdits].flatMap(([key, edit]) => {
    if (!sent.additions.has(edit)) return []
    const now = journal.tableEdits.get(key)
    if (now === edit) journal.tableEdits.delete(key)
    if (!now || now === edit || edit.name === undefined) return []
    journal.tableEdits.delete(key)
    return [
      { ...changed<WorkbookTableEdit>(edit, now), sheetId: now.sheetId, tableName: edit.name },
    ]
  })
  for (const edit of renamed) recordTableEdit(journal, edit)
  for (const [add, written] of sent.tables) {
    if (!sent.additions.has(add)) continue
    const then = shifted('tableAdds', written, late)
    const now = journal.tableAdds.includes(add) ? add : undefined
    if (same(then, now) || !then) continue
    const { sheetId: _sheet, ...fields } = now ? changed(then, now) : {}
    recordTableEdit(journal, {
      ...(now ? fields : { remove: true }),
      sheetId: written.sheetId,
      tableName: written.name,
    })
  }
}

function pivots(
  journal: EditJournal,
  sent: SentSnapshot,
  late: ReadonlyMap<string, readonly StructuralJournalOp[]>,
  sheet: (sheetId: string) => Sheet,
): void {
  for (const [add, written] of sent.pivots) {
    if (!sent.additions.has(add) || !journal.pivotAdds.includes(add)) continue
    if (same(shifted('pivotAdds', written, late), add)) continue
    const ref = ({ startRow, startColumn, endRow, endColumn }: typeof add.location) =>
      `${columnLabel(startColumn)}${startRow + 1}:${columnLabel(endColumn)}${endRow + 1}`
    const pivot = sheet(written.sheetId).pivotTables.find(
      (item) => item.outputRef === ref(written.location),
    )
    if (!pivot?.cachePath) throw new Error(`The saved workbook has no pivot table ${written.name}`)
    // Now the file's own: its new layout goes as that pivot table's.
    journal.pivotAdds.splice(journal.pivotAdds.indexOf(add), 1)
    recordPivotCacheRefresh(journal, pivot.cachePath)
    recordPivotRefreshUpdate(journal, pivot.cachePath, add.sheetId, ref(add.location), add)
  }
}

/**
 * `again` holds the added visuals that go again, the written ones being taken out; `drawn` those that
 * are now the file's, under the ids the grid knows them by.
 */
function visuals(
  journal: EditJournal,
  sent: SentSnapshot,
  late: ReadonlyMap<string, readonly StructuralJournalOp[]>,
  sheet: (sheetId: string) => Sheet,
  file: WorkbookFile,
): { again: Set<string>; drawn: WorkbookVisualObject[] } {
  const moved = movedAnchors(sent)
  // Every change still pending, also one first made during the save, counts its anchor as the written file does.
  for (const [id, edit] of journal.visualEdits) {
    if (sent.additions.has(edit)) continue
    const next = moved(edit)
    if (next) journal.visualEdits.set(id, next)
    else journal.visualEdits.delete(id)
  }
  const again = new Set<string>()
  const drawn: WorkbookVisualObject[] = []
  const inFile = (sheetId: string): boolean => {
    const alias = journal.aliases.get(sheetId)
    return file.sheets.some((item) => item.id === (alias ? alias : sheetId))
  }
  // What was added to a sheet removed since went with the sheet.
  const written = [...sent.visuals.values()].filter(
    (visual) => sent.additions.has(visual.id) && inFile(visual.sheetId),
  )
  // A sheet added during the save has no drawing in the file for its rows to move.
  const ops = [...late].filter(([sheetId]) => inFile(sheetId))
  for (const sheetId of new Set(written.map((visual) => visual.sheetId))) {
    // A save appends what it adds to the sheet's drawing, in the order sent.
    const beside = written.filter((visual) => visual.sheetId === sheetId)
    const id = sheet(sheetId).id
    const anchors = file.visuals
      .filter((item) => item.sheetId === id && item.drawingIndex !== undefined)
      .sort((a, b) => a.drawingIndex! - b.drawingIndex!)
      .slice(-beside.length)
    const now = journal.visualAdds.filter((item) => beside.some((visual) => visual.id === item.id))
    // From the first one that differs, in itself or in its place, they are all added again: that
    // alone keeps their order.
    const from = beside.findIndex((visual, at) => {
      const then = ops.reduce(
        (item: WorkbookVisualObject, [changedId, list]) =>
          list.reduce(
            (held, op) => shiftVisualForStructuralOp(held, changedId, sheet(changedId).name, op),
            item,
          ),
        visual,
      )
      return !same(then, now[at])
    })
    for (const [at, visual] of beside.entries()) {
      const anchor = anchors[at]
      if (from < 0 || at < from) {
        if (anchor) {
          const { drawingPath, drawingIndex } = anchor
          // The chart part is what a later edit of a chart is filed under.
          const { chartPath } = anchor
          drawn.push({
            ...now[at]!,
            drawingPath,
            drawingIndex,
            ...(chartPath === undefined ? {} : { chartPath }),
          })
        }
        continue
      }
      if (!anchor?.drawingPath || anchor.drawingIndex === undefined) {
        throw new Error(`The saved workbook does not show where ${visual.id} went`)
      }
      journal.visualEdits.set(`written:${visual.id}`, {
        sheetId: visual.sheetId,
        drawingPath: anchor.drawingPath,
        drawingIndex: anchor.drawingIndex,
        remove: true,
      })
      again.add(visual.id)
    }
  }
  return { again, drawn }
}

/**
 * Pictures in cells: one cleared since the write leaves the written file by its cell there, and one
 * the write took out has nothing left to remove.
 */
function pictures(journal: EditJournal, sent: SentSnapshot): void {
  for (const [sheetId, cells] of [...journal.cellImageRemovals]) {
    const ops = sent.structuralOps.get(sheetId) ?? []
    const late = [...cells].flatMap((cell) => {
      if (sent.pictures.get(sheetId)?.has(cell)) return []
      const [row, column] = cell.split(':').map(Number)
      const at = [fileToScreen(ops, 'row', row!), fileToScreen(ops, 'column', column!)]
      return at.includes(null) ? [] : [at.join(':')]
    })
    if (late.length === 0) journal.cellImageRemovals.delete(sheetId)
    else journal.cellImageRemovals.set(sheetId, new Set(late))
  }
  for (const item of sent.placed) {
    if (item.row === undefined) continue
    if (!journal.cellImageAdds.some((image) => image.id === item.id && image.cleared)) continue
    const held = journal.cellImageRemovals.get(item.sheetId)
    journal.cellImageRemovals.set(
      item.sheetId,
      new Set([...(held ? held : []), `${item.row}:${item.column}`]),
    )
  }
}

type Item = Record<string, unknown>

/** What tells one written change from another, and whether a later one only adds to its fields. */
const KEPT = {
  chartEdits: { patch: true, deep: true, id: ['chartPath'] },
  visualEdits: { patch: true, id: ['drawingPath', 'drawingIndex'] },
  tableEdits: { patch: true, id: ['sheetId', 'tableName'] },
  pageSetupStates: { patch: true, id: ['sheetId'] },
  sheetProtections: { patch: false, id: ['sheetId'] },
  filterStates: { patch: false, id: ['sheetId'] },
  pivotRefreshUpdates: { patch: false, id: ['cachePath'] },
} as const

const WHOLE = ['definedNamesState', 'workbookProtectionState', 'themeState'] as const

/** A new set of series replaces what was set per series, which is no undo. */
const REPLACED = ['series', 'seriesColors', 'pointColors', 'pointExplosions']

/** Whether `now` lacks a field `then` has, at any depth; lists of series go by their index. */
function lacks(then: unknown, now: unknown): boolean {
  if (Array.isArray(then)) {
    return then.some((item: { index?: number }) => {
      if (item?.index === undefined) return false
      const match = (now as { index?: number }[]).find((other) => other.index === item.index)
      return !match || lacks(item, match)
    })
  }
  if (typeof then !== 'object' || then === null) return false
  const later = now as Item
  return Object.entries(then).some(([key, value]) =>
    value === undefined ? false : !(key in later) || lacks(value, later[key]),
  )
}

/**
 * Whether something the write holds was taken back during it in a way no later save says: its entry
 * left the journal, or lost a field of it. The file keeps it. What the next save removes anyway, with
 * its sheet, chart or row, does not count. `before` is the file the write started from.
 */
export function takenBack(
  journal: EditJournal,
  before: WorkbookFile,
  snapshot: SentSnapshot,
  sent: Readonly<Record<string, unknown>>,
  now: Readonly<Record<string, unknown>>,
): boolean {
  const sheetGone = (sheetId: unknown): boolean => {
    if (typeof sheetId !== 'string') return false
    if (journal.sheets.removed.has(sheetId)) return true
    const alias = journal.aliases.get(sheetId)
    const id = alias ? alias : sheetId
    return !journal.sheets.added.has(sheetId) && !before.sheets.some((sheet) => sheet.id === id)
  }
  const chartGone = (path: unknown): boolean =>
    before.visuals.some(
      (visual) =>
        visual.chartPath !== undefined &&
        visual.chartPath === path &&
        (sheetGone(visual.sheetId) || journal.visualEdits.get(visual.id)?.remove === true),
    )
  const entry = Object.entries(KEPT).some(([key, rule]) => {
    const later = now[key] as readonly Item[]
    const id = (item: Item) => JSON.stringify(rule.id.map((field) => item[field]))
    return (sent[key] as readonly Item[]).some((item) => {
      // A file picture's edit is sent without its sheet.
      const sheetId =
        key === 'visualEdits'
          ? [...snapshot.visualEdits.values()].find(
              (edit) =>
                edit.drawingPath === item.drawingPath && edit.drawingIndex === item.drawingIndex,
            )?.sheetId
          : item.sheetId
      if (sheetGone(sheetId) || chartGone(item.chartPath)) return false
      const match = later.find((other) => id(other) === id(item))
      if (!match) return true
      if (!rule.patch || match.remove === true) return false
      const then =
        'seriesSet' in match
          ? Object.fromEntries(Object.entries(item).filter(([field]) => !REPLACED.includes(field)))
          : item
      // Only a chart edit merges within a field; elsewhere a later value replaces the field whole.
      return 'deep' in rule
        ? lacks(then, match)
        : Object.keys(then).some((field) => !(field in match))
    })
  })
  if (entry || WHOLE.some((key) => sent[key] !== null && now[key] === null)) return true
  const restored = [...snapshot.pictures].some(
    ([sheetId, cells]) =>
      !sheetGone(sheetId) &&
      [...cells].some((cell) => !journal.cellImageRemovals.get(sheetId)?.has(cell)),
  )
  if (restored) return true
  // One cleared since leaves with the next save.
  const cleared = journal.cellImageAdds.filter((image) => image.cleared).map((image) => image.id)
  const held = new Set([...placed(journal).map((item) => item.id), ...cleared])
  const written = new Set([...snapshot.structuralOps.values()].flat())
  return snapshot.placed.some((item) => {
    if (held.has(item.id) || sheetGone(item.sheetId)) return false
    // A sparkline stays where it is; a fill and a picture in a cell also leave with their rows.
    if (item.row === undefined && typeof item.id === 'string') return true
    const replaced = journal.cellImageAdds.some(
      (other) =>
        other.sheetId === item.sheetId && other.row === item.row && other.column === item.column,
    )
    // A picture in a cell also leaves when another takes its cell.
    const cut = journal.structuralOps
      .get(item.sheetId)
      ?.some((op) => !written.has(op) && (op.kind === 'remove-rows' || op.kind === 'remove-cols'))
    return !replaced && !cut
  })
}

/**
 * Puts the changes made since `sent` in the terms of the written `file`, before
 * what it wrote leaves the journal. Returns what of `sent` must stay pending, and what it added.
 */
export function readdress(
  journal: EditJournal,
  sent: SentSnapshot,
  file: WorkbookFile,
): ReturnType<typeof visuals> {
  const written = new Set([...sent.structuralOps.values()].flat())
  const late = new Map(
    [...journal.structuralOps].map(([sheetId, ops]) => [
      sheetId,
      ops.filter((op) => !written.has(op)),
    ]),
  )
  const sheet = (sheetId: string): Sheet => {
    const alias = journal.aliases.get(sheetId)
    const found = file.sheets.find((item) => item.id === (alias ? alias : sheetId))
    if (!found) throw new Error(`The saved workbook has no sheet ${sheetId}`)
    return found
  }
  tables(journal, sent, late)
  pivots(journal, sent, late, sheet)
  pictures(journal, sent)
  return visuals(journal, sent, late, sheet, file)
}
