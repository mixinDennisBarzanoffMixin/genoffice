/**
 * Typing into a cell that has not streamed in yet. The edit cannot start there,
 * because it would overwrite content nobody has read and undo would bring back
 * an empty cell. Right after a jump the first keys arrive ahead of the rows, so
 * they are held, with whatever follows them, and typed once the cell is there.
 */
import { Direction, DOCS_NORMAL_EDITOR_UNIT_ID_KEY } from '@univerjs/core'
import { IEditorService } from '@univerjs/docs-ui'
import { DeviceInputEventType } from '@univerjs/engine-render'
import {
  MoveSelectionCommand,
  MoveSelectionEnterAndTabCommand,
  SetCellEditVisibleOperation,
} from '@univerjs/sheets-ui'
import { KeyCode } from '@univerjs/ui'
import { isCellEditing, type LazyWorkbookState, type UniverRuntime } from './univer-state'
import { pinnedColumnBand, pinnedPanes, pinnedRowBand } from './pinned-panes'
import { netAxisDelta, screenToFile } from './view-transform'

/** How often a held cell is looked at while its rows are on the way. */
const LOOK_MS = 30
/** Between a read that came back without the cell and asking again. */
const REREAD_MS = 250
/** A cell still missing after this long is not coming: the keyboard is handed back. */
const GIVE_UP_MS = 15_000

export type HeldKey = Pick<KeyboardEvent, 'key' | 'shiftKey' | 'altKey'>

/** What the held keys did to one cell: the text typed and the move that ended it. */
export interface TypedCell {
  text: string | null
  /** `key` names the key that left the cell. */
  move: { rows: number; columns: number; key: string } | null
  rest: HeldKey[]
}

const ARROWS: Record<string, [number, number]> = {
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1],
}

function moveFor({ key, shiftKey, altKey }: HeldKey): TypedCell['move'] {
  const back = shiftKey ? -1 : 1
  if (key === 'Enter' && !altKey) return { rows: back, columns: 0, key }
  if (key === 'Tab') return { rows: 0, columns: back, key }
  const arrow = ARROWS[key]
  return arrow ? { rows: arrow[0], columns: arrow[1], key } : null
}

/** Reads the held keys up to the first one that leaves the cell. */
export function typedCell(keys: readonly HeldKey[]): TypedCell {
  let text: string | null = null
  for (const [index, key] of keys.entries()) {
    const move = moveFor(key)
    if (move) return { text, move, rest: keys.slice(index + 1) }
    if (key.key === 'Escape') text = null
    else if (key.key === 'Enter') text = `${text ?? ''}\n`
    else if (key.key === 'Backspace') text = text === null ? null : text.slice(0, -1)
    else if (key.key.length === 1) text = `${text ?? ''}${key.key}`
  }
  return { text, move: null, rest: [] }
}

export interface CellToType {
  sheetId: string
  row: number
  column: number
}

/**
 * Whether what a cell holds in the file is in the grid. Beyond the file's used
 * range every cell is genuinely empty, and so are rows and columns inserted this
 * session, which nothing streams into. Bounds are screen-space: structural
 * operations shift the data extent.
 */
export function cellArrived(
  state: LazyWorkbookState,
  sheet: LazyWorkbookState['file']['sheets'][number],
  row: number,
  column: number,
): boolean {
  if (state.flags.preloadComplete) return true
  const ops = state.editJournal.structuralOps.get(sheet.id) ?? []
  if (
    row >= sheet.rowCount + netAxisDelta(ops, 'row') ||
    column >= sheet.columnCount + netAxisDelta(ops, 'column')
  ) {
    return true
  }
  if (
    ops.length > 0 &&
    (screenToFile(ops, 'row', row) === null || screenToFile(ops, 'column', column) === null)
  ) {
    return true
  }
  const loaded = state.loadedRanges.get(sheet.id)
  if (loaded === undefined) return false
  const inLoaded =
    row >= loaded.startRow &&
    row <= loaded.endRow &&
    column >= loaded.startColumn &&
    column <= loaded.endColumn
  // Frozen rows and columns, or the panes of a split, stay loaded.
  const panes = pinnedPanes(state, sheet.id, sheet)
  const rows = pinnedRowBand(panes)
  const columns = pinnedColumnBand(panes)
  return (
    inLoaded ||
    (rows !== null && row >= rows[0] && row <= rows[1]) ||
    (columns !== null && column >= columns[0] && column <= columns[1])
  )
}

export interface Typing {
  runtime: UniverRuntime
  /** False once the workbook the keys were typed into has been replaced. */
  current: () => boolean
  arrived: (cell: CellToType) => boolean
  /** Reads the rows around a cell. */
  load: (cell: CellToType) => Promise<void>
  /** `entered` is false when the cell never arrived and the typing was not put in. */
  done: (entered: boolean) => void
}

let typed: KeyboardEvent | null = null
/** Takes the keys for a cell that is on its way; a click ends that before it arrives. */
let taking: ((event: KeyboardEvent) => void) | null = null
let holding: Promise<void> | null = null

/**
 * Listens for the keys a held cell takes. Call it before the editor runtime is
 * created: the editor listens on the window too and moves on Tab and Enter, so
 * a listener added after its own cannot keep a held key from it.
 */
export function watchTypedKeys(): () => void {
  const down = (event: KeyboardEvent): void => {
    if (taking) taking(event)
    // A refused edit does not say what was typed, so the key is remembered.
    else typed = event
  }
  const up = (): void => {
    typed = null
  }
  window.addEventListener('keydown', down, true)
  window.addEventListener('keyup', up, true)
  return () => {
    window.removeEventListener('keydown', down, true)
    window.removeEventListener('keyup', up, true)
  }
}

/** Resolves once held keys have reached their cells; a reinstall waits for it. */
export async function untilTyped(): Promise<void> {
  while (holding) await holding
}

function isShortcut(event: KeyboardEvent): boolean {
  return (event.ctrlKey || event.metaKey) && !event.getModifierState('AltGraph')
}

const pause = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms))

/**
 * Takes over the typing that a not-yet-loaded cell has just refused. False when
 * the refused edit did not come from a printable key, so there is nothing to hold.
 */
export function holdTyping(typing: Typing, cell: CellToType): boolean {
  const first = typed
  typed = null
  if (taking || !first || first.key.length !== 1 || isShortcut(first)) return false
  const keys: HeldKey[] = [first]
  let clicked = false
  const hold = (event: KeyboardEvent): void => {
    if (isShortcut(event)) return
    event.preventDefault()
    event.stopImmediatePropagation()
    keys.push({ key: event.key, shiftKey: event.shiftKey, altKey: event.altKey })
  }
  let held = true
  const release = (): void => {
    if (!held) return
    held = false
    if (taking === hold) taking = null
    window.removeEventListener('pointerdown', click, true)
  }
  // What is typed after a click belongs where the click went.
  const click = (): void => {
    clicked = true
    release()
  }
  taking = hold
  window.addEventListener('pointerdown', click, true)
  const run: Promise<void> = (holding ?? Promise.resolve())
    .then(() => enter(typing, cell, keys, () => clicked, release))
    .then(typing.done)
    .finally(() => {
      release()
      if (holding === run) holding = null
    })
  holding = run
  return true
}

/** Waits for the cell's rows; false when they do not come or the typing was taken back. */
async function waitFor(typing: Typing, at: CellToType, keys: readonly HeldKey[]): Promise<boolean> {
  const since = Date.now()
  let reading: Promise<void> | null = null
  while (typing.current() && !typing.arrived(at)) {
    // Escape before the rows arrive takes back everything typed here.
    const pending = typedCell(keys)
    if ((pending.text === null && !pending.move) || Date.now() - since > GIVE_UP_MS) return false
    reading ??= typing
      .load(at)
      .then(() => (typing.arrived(at) ? undefined : pause(REREAD_MS)))
      .finally(() => {
        reading = null
      })
    await Promise.race([reading, pause(LOOK_MS)])
  }
  return typing.current()
}

/**
 * Moves on from the selected cell as the key would have, with the editor's own
 * commands: they step over merged cells, and Enter after a run of Tabs returns
 * to the column the run started in, also when only some keys were held.
 */
async function leave(
  runtime: UniverRuntime,
  at: CellToType,
  move: NonNullable<TypedCell['move']>,
): Promise<CellToType> {
  const direction =
    move.rows > 0
      ? Direction.DOWN
      : move.rows < 0
        ? Direction.UP
        : move.columns > 0
          ? Direction.RIGHT
          : Direction.LEFT
  if (move.key === 'Tab' || move.key === 'Enter') {
    await runtime.univerAPI.executeCommand(MoveSelectionEnterAndTabCommand.id, {
      direction,
      keycode: move.key === 'Tab' ? KeyCode.TAB : KeyCode.ENTER,
    })
  } else {
    await runtime.univerAPI.executeCommand(MoveSelectionCommand.id, { direction })
  }
  const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
  return range ? { ...at, row: range.getRow(), column: range.getColumn() } : at
}

/**
 * Closes the editor on what it holds without moving. Closing it as Enter does
 * would move by itself and forget the column a run of Tabs started in.
 */
async function commit(runtime: UniverRuntime, unitId: string): Promise<void> {
  await runtime.univerAPI.executeCommand(SetCellEditVisibleOperation.id, {
    visible: false,
    eventType: DeviceInputEventType.Keyboard,
    keycode: KeyCode.UNKNOWN,
    unitId,
  })
  await pause(0)
}

/** Types the held keys into their cells, loading each one first. */
async function enter(
  typing: Typing,
  cell: CellToType,
  keys: HeldKey[],
  clicked: () => boolean,
  release: () => void,
): Promise<boolean> {
  const { runtime } = typing
  let at = cell
  for (;;) {
    if (!(await waitFor(typing, at, keys))) {
      const left = typedCell(keys)
      return left.text === null && !left.move
    }
    // After a click the user may already be typing elsewhere: that is finished first.
    while (
      clicked() &&
      typing.current() &&
      (isCellEditing(runtime) || document.activeElement instanceof HTMLInputElement)
    ) {
      await pause(LOOK_MS)
    }
    if (!typing.current()) return false
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(at.sheetId)
    if (!workbook || !sheet) return false
    const shown = workbook.getActiveSheet()
    const elsewhere = clicked() ? workbook.getActiveRange() : null
    // A merged cell is selected whole, as a click selects it: a move from one
    // cell of it alone would stay inside the merge.
    const select = (target: CellToType): void => {
      const merge = sheet.getSheet().getMergedCell(target.row, target.column)
      workbook.setActiveSheet(sheet)
      workbook.setActiveRange(
        merge
          ? sheet.getRange(
              merge.startRow,
              merge.startColumn,
              merge.endRow - merge.startRow + 1,
              merge.endColumn - merge.startColumn + 1,
            )
          : sheet.getRange(target.row, target.column),
      )
    }
    const selected = workbook.getActiveRange()
    if (
      shown.getSheetId() !== at.sheetId ||
      selected?.getRow() !== at.row ||
      selected.getColumn() !== at.column
    ) {
      select(at)
    }
    const batch = keys.splice(0)
    const { text, move, rest } = typedCell(batch)
    keys.push(...rest)
    if (text !== null) {
      await runtime.univerAPI.executeCommand(SetCellEditVisibleOperation.id, {
        visible: true,
        eventType: DeviceInputEventType.Keyboard,
        keycode: text.toUpperCase().charCodeAt(0),
        unitId: workbook.getId(),
      })
      if (!isCellEditing(runtime)) return false
      runtime.univer
        .__getInjector()
        .get(IEditorService)
        .getEditor(DOCS_NORMAL_EDITOR_UNIT_ID_KEY)
        ?.replaceText(text, true)
    }
    if (move || elsewhere) {
      if (isCellEditing(runtime)) await commit(runtime, workbook.getId())
      if (move) {
        select(at)
        at = await leave(typing.runtime, at, move)
      }
    }
    // Back to where the user clicked, also between cells: the next look reads it.
    if (elsewhere) {
      workbook.setActiveSheet(shown)
      workbook.setActiveRange(elsewhere)
    }
    if (keys.length) continue
    // Typing goes on natively from here, in the open editor or the new cell.
    release()
    return true
  }
}
