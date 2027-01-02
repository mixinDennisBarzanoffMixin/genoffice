/**
 * `A1#` is the range the formula in A1 spills into. Univer parses it and then
 * answers #VALUE! for every one. Excel stores it as ANCHORARRAY(A1).
 */
import {
  ICommandService,
  IUniverInstanceService,
  type IRange,
  type Univer,
  type Workbook,
} from '@univerjs/core'
import {
  AstTreeBuilder,
  BaseFunction,
  ErrorType,
  ErrorValueObject,
  FormulaDataModel,
  IActiveDirtyManagerService,
  LexerNode,
  SuffixNodeFactory,
  type BaseValueObject,
  type FunctionVariantType,
} from '@univerjs/engine-formula'
import {
  InsertColMutation,
  InsertRowMutation,
  MoveColsMutation,
  MoveRangeMutation,
  MoveRowsMutation,
  RemoveColMutation,
  RemoveRowMutation,
  ReorderRangeMutation,
  type IRemoveRowsMutationParams,
} from '@univerjs/sheets'

type Areas<T> = Record<string, Record<string, Record<number, Record<number, T>>> | undefined>
type Sheets<T> = Record<string, Record<string, T | undefined> | undefined>

/**
 * A spill Excel stored is shown from the file's values, so its first cell has no
 * formula: `ICellData.custom` keeps `[rows, columns, value]`, the size past that
 * cell and what the file showed in it.
 */
export const SPILL_KEY = 'spill'

interface Anchor {
  isCell(): boolean
  getRangePosition(): { startRow: number; startColumn: number }
  getUnitId(): string
  getSheetId(): string
  getRuntimeData(): Sheets<{ getValue(row: number, column: number): unknown }>
  getRuntimeArrayFormulaRange(): Areas<object>
  getArrayFormulaRange(): Areas<object>
  getUnitData(): Sheets<{ cellData: { getValue(row: number, column: number): unknown } }>
  _createRange(range: object): FunctionVariantType & { setRefOffset(x: number, y: number): void }
}

interface Factory {
  checkAndCreateNodeType(param: LexerNode | string): { _handlerPound: typeof spilled } | undefined
}

interface Builder {
  parse(lexer: LexerNode): unknown
}

// The lexer leaves a formula that is one reference whole, `#` and all.
function split(root: LexerNode) {
  const children = root.getChildren()
  const only = children.length === 1 ? children[0] : undefined
  // one sign may come along; a minus is written back as a subtraction from zero
  const found = typeof only === 'string' ? /^([-+]?)([^-+@].*)#$/.exec(only) : null
  if (!found) return
  const suffix = new LexerNode()
  suffix.setToken('#')
  suffix.setParent(root)
  suffix.getChildren().push(found[2]!)
  children.splice(0, 1, ...(found[1] === '-' ? ['0', suffix, '-'] : [suffix]))
}

/** A wrapped or formatted cell holds its text as a document only; its breaks are `\r`. */
function shown(cell: { v?: unknown; p?: { body?: { dataStream?: string } } | null }) {
  const text = cell.v === undefined || cell.v === null ? cell.p?.body?.dataStream : undefined
  return String(text === undefined ? cell.v : text.replace(/\r\n$/, '')).replace(/\r\n?/g, '\n')
}

function spilled(value: FunctionVariantType): FunctionVariantType {
  if (value.isError()) return value
  if (!value.isReferenceObject()) return ErrorValueObject.create(ErrorType.VALUE)
  const anchor = value as unknown as Anchor
  // the error still names what was asked for, which the engine waits on
  const missing = () => {
    const error = ErrorValueObject.create(ErrorType.REF)
    error.toUnitRange = () => value.toUnitRange()
    return error
  }
  // `A:A#`, or a name for a range: only one cell spills
  if (!anchor.isCell()) return missing()
  const { startRow: row, startColumn: column } = anchor.getRangePosition()
  const unit = anchor.getUnitId()
  const sheet = anchor.getSheetId()
  // an anchor computed in this run may have stopped spilling, so its stored area is stale
  const fresh = anchor.getRuntimeData()[unit]?.[sheet]?.getValue(row, column)
  const areas = fresh ? anchor.getRuntimeArrayFormulaRange() : anchor.getArrayFormulaRange()
  const area = areas[unit]?.[sheet]?.[row]?.[column]
  const spill = (range: object) => {
    const found = anchor._createRange(range)
    // the anchor already sits where a filled formula points, so the area must not shift again
    found.setRefOffset(0, 0)
    return found
  }
  if (area) return spill(area)
  const cell = anchor.getUnitData()[unit]?.[sheet]?.cellData.getValue(row, column) as
    | {
        f?: string
        si?: string
        v?: unknown
        p?: { body?: { dataStream?: string } }
        custom?: { [SPILL_KEY]?: [number, number, unknown] }
      }
    | undefined
  // a one-cell result has no area
  if (cell?.f || cell?.si) return value
  const kept = cell?.custom?.[SPILL_KEY]
  if (kept && shown(cell) === shown({ v: kept[2] }))
    return spill({
      startRow: row,
      startColumn: column,
      endRow: row + kept[0],
      endColumn: column + kept[1],
    })
  return missing()
}

interface Change {
  unitId: string
  subUnitId?: string
  from?: { subUnitId: string }
  to?: {
    value: Record<number, Record<number, { custom?: { [SPILL_KEY]?: unknown } | null } | null>>
  }
  range?: { startRow: number; endRow: number; startColumn: number; endColumn: number }
}

/**
 * A kept size cannot follow rows or columns that come or go inside its spill, so
 * it is dropped and `A1#` reads #REF!. A move drops every size on the sheet.
 */
function forget(univer: Univer, id: string, change: Change) {
  const rows = id === InsertRowMutation.id || id === RemoveRowMutation.id
  const inserted = id === InsertRowMutation.id || id === InsertColMutation.id
  // a sort reorders cells, so it counts as a move
  const moved = [
    MoveRowsMutation.id,
    MoveColsMutation.id,
    MoveRangeMutation.id,
    ReorderRangeMutation.id,
  ].includes(id)
  if (!rows && !moved && !inserted && id !== RemoveColMutation.id) return
  // a moved range arrives as a copy made before this runs, size and all
  for (const row of Object.values(change.to?.value || {}))
    for (const cell of Object.values(row)) delete cell?.custom?.[SPILL_KEY]
  const name = change.subUnitId ? change.subUnitId : change.from?.subUnitId
  if (!name) return
  const sheet = univer
    .__getInjector()
    .get(IUniverInstanceService)
    .getUnit<Workbook>(change.unitId)
    ?.getSheetBySheetId(name)
  sheet?.getCellMatrix().forValue((row, column, cell) => {
    const custom = cell?.custom as { [SPILL_KEY]?: [number, number, unknown] } | undefined
    const kept = custom?.[SPILL_KEY]
    if (!kept) return
    const first = rows ? row : column
    const last = first + kept[rows ? 0 : 1]
    const start = rows ? change.range?.startRow : change.range?.startColumn
    const end = rows ? change.range?.endRow : change.range?.endColumn
    const crossed =
      moved ||
      start === undefined ||
      end === undefined ||
      (inserted ? first < start && start <= last : start <= last && end >= first)
    if (crossed) delete custom[SPILL_KEY]
  })
}

const MOVES = [MoveRangeMutation.id, MoveRowsMutation.id, MoveColsMutation.id]

interface Move {
  unitId: string
  subUnitId?: string
  sourceRange?: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  from?: { subUnitId: string; value: Record<number, Record<number, unknown>> }
}

/** The spills that reach into the cells a move took away. */
function vacated(model: FormulaDataModel, { unitId, subUnitId, sourceRange, from }: Move) {
  const sheetId = from ? from.subUnitId : subUnitId!
  const rows = Object.keys(from ? from.value : {}).map(Number)
  const columns = Object.values(from ? from.value : {}).flatMap((row) => Object.keys(row).map(Number))
  const left = sourceRange
    ? sourceRange
    : {
        startRow: Math.min(...rows),
        endRow: Math.max(...rows),
        startColumn: Math.min(...columns),
        endColumn: Math.max(...columns),
      }
  const areas = (model.getArrayFormulaRange() as Areas<IRange>)[unitId]?.[sheetId]
  return Object.values(areas || {}).flatMap((row) =>
    Object.values(row).flatMap((area) => {
      if (
        area.startRow > left.endRow ||
        area.endRow < left.startRow ||
        area.startColumn > left.endColumn ||
        area.endColumn < left.startColumn
      )
        return []
      const { startRow, startColumn } = area
      const range = { startRow, startColumn, endRow: startRow, endColumn: startColumn }
      return [{ unitId, sheetId, range }]
    }),
  )
}

type Conversion = Parameters<IActiveDirtyManagerService['register']>[1]

/**
 * What Univer says to calculate again once rows are removed. Its own answer lists every cell of them one by one to
 * get at the same range, over a second for 40,000 rows.
 */
function removal(books: IUniverInstanceService, model: FormulaDataModel): Conversion {
  return {
    commandId: RemoveRowMutation.id,
    getDirtyData: (command) => {
      const { unitId, subUnitId, range } = command.params as IRemoveRowsMutationParams
      const sheet = books.getUnit<Workbook>(unitId)?.getSheetBySheetId(subUnitId)
      const { startRow, endRow } = range
      const endColumn = sheet ? sheet.getColumnCount() - 1 : -1
      const gone = { startRow, endRow, startColumn: 0, endColumn }
      return {
        dirtyRanges: sheet
          ? [
              { unitId, sheetId: subUnitId, range: gone },
              ...vacated(model, { unitId, subUnitId, sourceRange: gone }),
            ]
          : [],
        clearDependencyTreeCache: { [unitId]: { [subUnitId]: '1' } },
      }
    },
  }
}

/**
 * Univer asks a blocked spill again when a cell in its way is written or deleted,
 * not when it is cut, dragged or moved away with its row: #SPILL! then stayed.
 */
function recheck(univer: Univer) {
  const injector = univer.__getInjector()
  const dirty = injector.get(IActiveDirtyManagerService)
  const model = injector.get(FormulaDataModel)
  const register = dirty.register
  const originals = new Map<string, Conversion>()
  dirty.register = (id, conversion) => {
    if (id === RemoveRowMutation.id) {
      originals.set(id, conversion)
      return register.call(dirty, id, removal(injector.get(IUniverInstanceService), model))
    }
    if (!MOVES.includes(id)) return register.call(dirty, id, conversion)
    originals.set(id, conversion)
    register.call(dirty, id, {
      commandId: id,
      getDirtyData: (command) => {
        const data = conversion.getDirtyData(command)
        const again = vacated(model, command.params as Move)
        return { ...data, dirtyRanges: [...(data.dirtyRanges || []), ...again] }
      },
    })
  }
  // sheets-formula registers these when it is ready, which may be before or after this
  for (const id of [...MOVES, RemoveRowMutation.id]) {
    const found = dirty.get(id)
    if (found) dirty.register(id, found)
  }
  return {
    dispose() {
      dirty.register = register
      for (const [id, conversion] of originals) register.call(dirty, id, conversion)
    },
  }
}

export class AnchorArray extends BaseFunction {
  override minParams = 1
  override maxParams = 1
  override needsReferenceObject = true

  override calculate(value: FunctionVariantType): BaseValueObject {
    return spilled(value) as BaseValueObject
  }
}

export function installSpillReference(univer: Univer): { dispose(): void } {
  const watch = univer
    .__getInjector()
    .get(ICommandService)
    .beforeCommandExecuted((command) => forget(univer, command.id, command.params as Change))
  const factory = SuffixNodeFactory.prototype as unknown as Factory
  const original = factory.checkAndCreateNodeType
  if (!original) throw new Error('Univer no longer has the suffix nodes patched here')
  const builder = AstTreeBuilder.prototype as unknown as Builder
  const parse = builder.parse
  if (!parse) throw new Error('Univer no longer has the formula parser patched here')
  const whole: Builder['parse'] = function (this: Builder, lexer) {
    split(lexer)
    return parse.call(this, lexer)
  }
  const create: Factory['checkAndCreateNodeType'] = function (this: Factory, param) {
    const node = original.call(this, param)
    if (node && typeof param !== 'string' && param.getToken().trim() === '#')
      node._handlerPound = spilled
    return node
  }
  builder.parse = whole
  factory.checkAndCreateNodeType = create
  const moves = recheck(univer)
  return {
    dispose() {
      moves.dispose()
      watch.dispose()
      if (builder.parse === whole) builder.parse = parse
      if (factory.checkAndCreateNodeType === create) factory.checkAndCreateNodeType = original
    },
  }
}
