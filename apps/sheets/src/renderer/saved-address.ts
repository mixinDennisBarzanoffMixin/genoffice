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
import type { SentSnapshot } from './saved-journal'
import { shiftPending, type PendingRanges } from './shift-pending'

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
  for (const [key, edit] of sent.tableEdits) {
    const now = journal.tableEdits.get(key)
    if (!sent.additions.has(edit) || !now || now === edit || edit.name === undefined) continue
    journal.tableEdits.delete(key)
    recordTableEdit(journal, {
      ...changed<WorkbookTableEdit>(edit, now),
      sheetId: now.sheetId,
      tableName: edit.name,
    })
  }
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

/** Returns the added visuals that go again, the written ones being taken out. */
function visuals(
  journal: EditJournal,
  sent: SentSnapshot,
  late: ReadonlyMap<string, readonly StructuralJournalOp[]>,
  sheet: (sheetId: string) => Sheet,
  file: WorkbookFile,
): Set<string> {
  const moved = movedAnchors(sent)
  for (const [id, edit] of sent.visualEdits) {
    const now = journal.visualEdits.get(id)
    if (!sent.additions.has(edit) || !now || now === edit) continue
    const next = moved(now)
    if (next) journal.visualEdits.set(id, next)
    else journal.visualEdits.delete(id)
  }
  const again = new Set<string>()
  const written = [...sent.visuals.values()].filter((visual) => sent.additions.has(visual.id))
  for (const visual of written) {
    const now = journal.visualAdds.find((item) => item.id === visual.id)
    const then = [...late].reduce(
      (at: WorkbookVisualObject, [sheetId, ops]) =>
        ops.reduce(
          (item, op) => shiftVisualForStructuralOp(item, sheetId, sheet(sheetId).name, op),
          at,
        ),
      visual,
    )
    if (same(then, now)) continue
    // A save appends what it adds to the sheet's drawing, in the order sent.
    const beside = written.filter((item) => item.sheetId === visual.sheetId)
    const id = sheet(visual.sheetId).id
    const anchor = file.visuals
      .filter((item) => item.sheetId === id && item.drawingIndex !== undefined)
      .sort((a, b) => a.drawingIndex! - b.drawingIndex!)
      .slice(-beside.length)[beside.indexOf(visual)]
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
  return again
}

/**
 * Puts the changes made since `sent` in the terms of the written `file`, before
 * what it wrote leaves the journal. Returns what of `sent` must stay pending.
 */
export function readdress(
  journal: EditJournal,
  sent: SentSnapshot,
  file: WorkbookFile,
): Set<string> {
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
  return visuals(journal, sent, late, sheet, file)
}
