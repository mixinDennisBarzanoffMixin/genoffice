/**
 * A formula whose stored result is shown, because the engine is not trusted with
 * it (it uses a name, a function the engine lacks, or is a spill Excel stored),
 * has no formula in the grid. Undoing an edit of such a cell writes back that
 * result alone, and the save then put a constant where the file had the formula.
 * So the formula rides along in `ICellData.custom`, which an undo restores. A
 * paste, a sort or a dragged range carries it too, so it names the cell it
 * belongs to and counts nowhere else.
 */
import { ICommandService, IUniverInstanceService } from '@univerjs/core'
import type { ICellData, Nullable, Workbook } from '@univerjs/core'
import {
  AFTER_CELL_EDIT,
  InsertColMutation,
  InsertRowMutation,
  MoveColsMutation,
  MoveRowsMutation,
  RemoveColMutation,
  RemoveRowMutation,
  SheetInterceptorService,
} from '@univerjs/sheets'

import type { UniverRuntime } from './univer-state'

export const KEPT_KEY = 'kept'

type Stored = string | number | boolean | null
type Home = readonly [sheet: string, row: number, column: number]
interface Kept {
  readonly formula: string
  readonly value: Stored
  /** An array formula in the file: it means something else as an ordinary one. */
  readonly array: boolean
  readonly home: Home
}

export function keptFormula({
  value,
  ...kept
}: Omit<Kept, 'value'> & { value: Stored | undefined }): { [KEPT_KEY]: Kept } {
  return { [KEPT_KEY]: { ...kept, value: value === undefined ? null : value } }
}

function keptIn(cell: Nullable<Partial<ICellData>>): Kept | undefined {
  return cell?.custom?.[KEPT_KEY] as Kept | undefined
}

function without(cell: Partial<ICellData>): ICellData['custom'] {
  const { [KEPT_KEY]: _kept, ...custom } = cell.custom!
  return Object.keys(custom).length > 0 ? custom : null
}

function at(kept: Kept, home: Home): boolean {
  return kept.home.every((part, index) => part === home[index])
}

/** `custom` for a kept formula whose shown result another engine calculated anew. */
export function recalculated(
  cell: Nullable<ICellData>,
  value: Stored | undefined,
): Pick<ICellData, 'custom'> {
  const kept = keptIn(cell)
  if (!kept) return {}
  return { custom: { ...cell?.custom, ...keptFormula({ ...kept, value }) } }
}

/** What a cell shows: a text with line breaks is held as a document. */
export function content(cell: Partial<ICellData>): Stored {
  if (cell.v !== undefined && cell.v !== null) return cell.v
  const text = cell.p?.body?.dataStream
  return text === undefined ? null : text.replace(/\r\n$/, '').replace(/\r\n?/g, '\n')
}

/** Whether a cell shows `value`: booleans are held as 0 and 1. */
function shows(cell: Partial<ICellData>, value: Stored): boolean {
  return content(cell) === (typeof value === 'boolean' ? Number(value) : value)
}

/** The formula and stored result a write gives back to its cell. */
export function restoredFormula(
  cell: Partial<ICellData>,
  home: Home,
): Pick<Kept, 'formula' | 'value' | 'array'> | undefined {
  const kept = keptIn(cell)
  if (!kept || !at(kept, home) || cell.f || cell.si || !shows(cell, kept.value)) return undefined
  const { value, array } = kept
  return { formula: `=${kept.formula.replace(/^=/, '')}`, value, array }
}

const SHIFTS = [
  InsertRowMutation.id,
  InsertColMutation.id,
  RemoveRowMutation.id,
  RemoveColMutation.id,
  MoveRowsMutation.id,
  MoveColsMutation.id,
]

export function installKeptFormulas(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const commands = injector.get(ICommandService)
  const books = injector.get(IUniverInstanceService)
  /** Rows and columns that come, go or move take the formulas in them along. */
  const each = (
    command: { id: string; params?: object },
    change: (cell: ICellData, kept: Kept, home: Home) => void,
  ) => {
    if (!SHIFTS.includes(command.id)) return
    const { unitId, subUnitId } = command.params as { unitId: string; subUnitId: string }
    const sheet = books.getUnit<Workbook>(unitId)?.getSheetBySheetId(subUnitId)
    sheet?.getCellMatrix().forValue((row, column, cell) => {
      const kept = keptIn(cell)
      if (cell && kept) change(cell, kept, [subUnitId, row, column])
    })
  }
  const before = commands.beforeCommandExecuted((command) =>
    each(command, (cell, kept, home) => {
      if (!at(kept, home)) cell.custom = without(cell)
    }),
  )
  const after = commands.onCommandExecuted((command) =>
    each(command, (cell, kept, home) => {
      cell.custom = { ...cell.custom, ...keptFormula({ ...kept, home }) }
    }),
  )
  // The cell editor commits a copy of the cell with the typed text in it: that replaces the formula.
  const typed = injector
    .get(SheetInterceptorService)
    .writeCellInterceptor.intercept(AFTER_CELL_EDIT, {
      handler: (cell, _context, next) =>
        next(cell && keptIn(cell) ? { ...cell, custom: without(cell) } : cell),
    })
  return {
    dispose() {
      before.dispose()
      after.dispose()
      typed()
    },
  }
}
