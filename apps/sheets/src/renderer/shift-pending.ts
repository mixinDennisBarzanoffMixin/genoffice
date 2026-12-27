/**
 * Tables and pivot tables not yet in the file are kept as screen ranges, so row
 * and column changes move them like the cells under them. An entry is changed in
 * place: a running save knows what it sent by the object itself.
 */
import type { WorkbookPivotAdd, WorkbookTableAdd, WorkbookTableEdit } from '../shared/desktop-api'

type Area = WorkbookPivotAdd['location']
type Axis = 'row' | 'column'

export interface Shift {
  axis: Axis
  index: number
  count: number
  removing: boolean
}

export interface PendingRanges {
  readonly tableAdds: WorkbookTableAdd[]
  readonly tableEdits: Map<string, WorkbookTableEdit>
  readonly pivotAdds: WorkbookPivotAdd[]
}

/** The range after the change; null when every line of it was removed. */
export function shiftArea(area: Area, { axis, index, count, removing }: Shift): Area | null {
  const [from, to] =
    axis === 'row'
      ? (['startRow', 'endRow'] as const)
      : (['startColumn', 'endColumn'] as const)
  const start = area[from]
  const end = area[to]
  if (!removing) {
    return {
      ...area,
      [from]: start >= index ? start + count : start,
      [to]: end >= index ? end + count : end,
    }
  }
  const nextStart = start < index ? start : Math.max(index, start - count)
  const nextEnd = end < index ? end : Math.max(index - 1, end - count)
  return nextEnd < nextStart ? null : { ...area, [from]: nextStart, [to]: nextEnd }
}

/** A table's column names after columns were put into or taken out of it. */
function shiftNames(names: string[], start: number, { index, count, removing }: Shift): string[] {
  if (removing) return names.filter((_, at) => start + at < index || start + at >= index + count)
  const at = index - start
  if (at <= 0 || at >= names.length) return names
  return [...names.slice(0, at), ...Array<string>(count).fill(''), ...names.slice(at)]
}

/** A change inside a pivot's columns would renumber its fields, which this does not do. */
function movesColumns(area: Area, { index, count, removing }: Shift): boolean {
  return removing ? index > area.endColumn || index + count <= area.startColumn
    : index <= area.startColumn || index > area.endColumn
}

/** What a row or column change can alter in a pending entry; null once it is gone. */
type Extent = { [key: string]: unknown } | null

/** The pending entries of one sort: how to find, move, add and drop them. */
interface Sort<T extends object> {
  all: () => T[]
  same: (a: T, b: T) => boolean
  extent: (entry: T) => Exclude<Extent, null>
  moved: (entry: T, sheetId: string, shift: Shift) => Extent
  add: (entry: T) => void
  drop: (entry: T) => void
}

function removes({ index, count, removing }: Shift, line: number): boolean {
  return removing && line >= index && line < index + count
}

/** A table's range and column names after the change. */
function movedTable(
  table: { sheetId: string; area?: Area | undefined; columnNames?: string[] | undefined },
  sheetId: string,
  shift: Shift,
): Extent {
  const { area, columnNames } = table
  const names = columnNames ? { columnNames } : {}
  if (table.sheetId !== sheetId || !area) return { area, ...names }
  const next = shiftArea(area, shift)
  // Without its header row there is no table left to write.
  if (!next || (shift.axis === 'row' && removes(shift, area.startRow))) return null
  return {
    area: next,
    ...(columnNames && shift.axis === 'column'
      ? { columnNames: shiftNames(columnNames, area.startColumn, shift) }
      : names),
  }
}

function movedPivot(pivot: WorkbookPivotAdd, sheetId: string, shift: Shift): Extent {
  const side = (area: Area, owner: string): Area | null => {
    if (owner !== sheetId) return area
    if (shift.axis === 'column' && !movesColumns(area, shift)) return area
    if (shift.axis === 'row' && removes(shift, area.startRow)) return null
    return shiftArea(area, shift)
  }
  const location = side(pivot.location, pivot.sheetId)
  const sourceArea = side(pivot.sourceArea, pivot.sourceSheetId)
  return location && sourceArea ? { location, sourceArea } : null
}

const named = (a: { sheetId: string; name: string }, b: { sheetId: string; name: string }) =>
  a.sheetId === b.sheetId && a.name.toLowerCase() === b.name.toLowerCase()

function drop<T>(items: T[], entry: T): void {
  const at = items.indexOf(entry)
  if (at >= 0) items.splice(at, 1)
}

function sorts(journal: PendingRanges) {
  const tables: Sort<WorkbookTableAdd> = {
    all: () => [...journal.tableAdds],
    same: named,
    extent: ({ area, columnNames }) => ({ area, columnNames }),
    moved: movedTable,
    add: (entry) => journal.tableAdds.push(entry),
    drop: (entry) => drop(journal.tableAdds, entry),
  }
  const edits: Sort<WorkbookTableEdit> = {
    all: () => [...journal.tableEdits.values()].filter((edit) => edit.area),
    same: (a, b) => a.sheetId === b.sheetId && a.tableName === b.tableName,
    extent: ({ area, columnNames }) => ({ area, ...(columnNames ? { columnNames } : {}) }),
    // A change to a table of the file stays, whatever happens to its rows.
    moved: (edit, sheetId, shift) =>
      movedTable(edit, sheetId, shift) ?? { area: edit.area, columnNames: edit.columnNames },
    add: () => {},
    drop: () => {},
  }
  const pivots: Sort<WorkbookPivotAdd> = {
    all: () => [...journal.pivotAdds],
    same: named,
    extent: ({ location, sourceArea }) => ({ location, sourceArea }),
    moved: movedPivot,
    add: (entry) => journal.pivotAdds.push(entry),
    drop: (entry) => drop(journal.pivotAdds, entry),
  }
  return [tables, edits, pivots] as unknown as Sort<object>[]
}

/** What one change did to one entry. */
interface Cut {
  sort: number
  entry: object
  was: Extent
  is: Extent
}

interface Change {
  sheetId: string
  shift: Shift
  cuts: Cut[]
}

/** Row and column changes made, newest last, and those taken back since. */
const histories = new WeakMap<PendingRanges, { past: Change[]; future: Change[] }>()

const equal = (a: Extent, b: Extent): boolean => JSON.stringify(a) === JSON.stringify(b)

const sameLines = (change: Change | undefined, sheetId: string, shift: Shift): boolean =>
  change !== undefined &&
  change.sheetId === sheetId &&
  change.shift.axis === shift.axis &&
  change.shift.index === shift.index &&
  change.shift.count === shift.count

/**
 * Moves the pending ranges with a row or column change. Shifting alone cannot
 * regrow what a removal cut, so a change that takes back the newest one, as its
 * undo does, or makes it again, as redo does, first puts back exactly what that
 * one left. Only entries nothing has touched since: the rest shift.
 */
export function shiftPending(journal: PendingRanges, sheetId: string, shift: Shift): void {
  const history = histories.get(journal) ?? { past: [], future: [] }
  histories.set(journal, history)
  const { past, future } = history
  const undo = sameLines(past.at(-1), sheetId, shift) && past.at(-1)!.shift.removing !== shift.removing
  const redo =
    !undo && sameLines(future.at(-1), sheetId, shift) && future.at(-1)!.shift.removing === shift.removing
  const change = (undo ? past.pop() : redo ? future.pop() : undefined) ?? { sheetId, shift, cuts: [] }
  const all = sorts(journal)
  const done = new Set<object>()
  // Only what is replayed stays in the change, holding the entry as it is now: an
  // entry changed, replaced or removed since must not come back on a later replay.
  for (const cut of change.cuts.splice(0)) {
    const sort = all[cut.sort]!
    const [from, to] = undo ? [cut.is, cut.was] : [cut.was, cut.is]
    const current = sort.all().find((entry) => sort.same(entry, cut.entry))
    if (!equal(current ? sort.extent(current) : null, from)) continue
    if (!current) sort.add(cut.entry)
    const entry = current ?? cut.entry
    if (to) Object.assign(entry, to)
    else sort.drop(entry)
    done.add(entry)
    change.cuts.push({ ...cut, entry })
  }
  for (const [index, sort] of all.entries()) {
    for (const entry of sort.all()) {
      if (done.has(entry)) continue
      const before = sort.extent(entry)
      const after = sort.moved(entry, sheetId, shift)
      if (equal(before, after)) continue
      if (after) Object.assign(entry, after)
      else sort.drop(entry)
      // A change taken back is kept as it was made, so this is recorded in its direction.
      change.cuts.push(
        undo
          ? { sort: index, entry, was: after, is: before }
          : { sort: index, entry, was: before, is: after },
      )
    }
  }
  if (undo) {
    future.push(change)
    return
  }
  past.push(change)
  if (!redo) future.length = 0
}

/** A save wrote these entries: undoing a change must not make them pending again. */
export function forgetRemoved(journal: PendingRanges, written: (entry: object) => boolean): void {
  const history = histories.get(journal)
  for (const change of [...(history?.past ?? []), ...(history?.future ?? [])]) {
    change.cuts = change.cuts.filter((cut) => !written(cut.entry))
  }
}
