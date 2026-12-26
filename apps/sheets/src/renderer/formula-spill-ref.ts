/**
 * `A1#` is the range the formula in A1 spills into. Univer parses it and then
 * answers #VALUE! for every one. Excel stores it as ANCHORARRAY(A1).
 */
import {
  AstTreeBuilder,
  BaseFunction,
  ErrorType,
  ErrorValueObject,
  LexerNode,
  SuffixNodeFactory,
  type BaseValueObject,
  type FunctionVariantType,
} from '@univerjs/engine-formula'

type Areas<T> = Record<string, Record<string, Record<number, Record<number, T>>> | undefined>
type Sheets<T> = Record<string, Record<string, T | undefined> | undefined>

interface Anchor {
  getRangePosition(): { startRow: number; startColumn: number }
  getUnitId(): string
  getSheetId(): string
  getRuntimeData(): Sheets<{ getValue(row: number, column: number): unknown }>
  getRuntimeArrayFormulaRange(): Areas<object>
  getArrayFormulaRange(): Areas<object>
  getUnitData(): Sheets<{ cellData: { getValue(row: number, column: number): unknown } }>
  _createRange(range: object): FunctionVariantType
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

function spilled(value: FunctionVariantType): FunctionVariantType {
  if (value.isError()) return value
  if (!value.isReferenceObject()) return ErrorValueObject.create(ErrorType.VALUE)
  const anchor = value as unknown as Anchor
  const { startRow: row, startColumn: column } = anchor.getRangePosition()
  const unit = anchor.getUnitId()
  const sheet = anchor.getSheetId()
  // an anchor computed in this run may have stopped spilling, so its stored area is stale
  const fresh = anchor.getRuntimeData()[unit]?.[sheet]?.getValue(row, column)
  const areas = fresh ? anchor.getRuntimeArrayFormulaRange() : anchor.getArrayFormulaRange()
  const area = areas[unit]?.[sheet]?.[row]?.[column]
  if (area) return anchor._createRange(area)
  const cell = anchor.getUnitData()[unit]?.[sheet]?.cellData.getValue(row, column) as
    { f?: string; si?: string } | undefined
  // a one-cell result has no area; a cell without a formula spills nothing
  if (cell?.f || cell?.si) return value
  // the engine asks the result for the cells to wait on, so the error still names the anchor
  const missing = ErrorValueObject.create(ErrorType.REF)
  missing.toUnitRange = () => value.toUnitRange()
  return missing
}

export class AnchorArray extends BaseFunction {
  override minParams = 1
  override maxParams = 1
  override needsReferenceObject = true

  override calculate(value: FunctionVariantType): BaseValueObject {
    return spilled(value) as BaseValueObject
  }
}

export function installSpillReference(): { dispose(): void } {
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
  return {
    dispose() {
      if (builder.parse === whole) builder.parse = parse
      if (factory.checkAndCreateNodeType === create) factory.checkAndCreateNodeType = original
    },
  }
}
