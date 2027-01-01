/**
 * Excel's optional LAMBDA parameters, `LAMBDA(a,[b],…)`, and ISOMITTED.
 * Univer takes `[b]` as a parameter of that name and requires every argument.
 * Here `[b]` declares `b`, a call may leave it out, and it then reads as blank.
 */
import {
  BaseFunction,
  BaseReferenceObject,
  BooleanValueObject,
  DEFAULT_TOKEN_TYPE_LAMBDA_PARAMETER,
  DEFAULT_TOKEN_TYPE_PARAMETER,
  LambdaNodeFactory,
  LambdaValueObjectObject,
  LexerNode,
  NullValueObject,
  type BaseValueObject,
  type ErrorValueObject,
} from '@univerjs/engine-formula'
import type { IRange } from '@univerjs/core'

interface Factory {
  create(node: LexerNode): { _lambdaPrivacyVarKeys?: string[] }
}

interface Cutter {
  createReferenceObject(
    reference: BaseReferenceObject,
    range: IRange,
  ): BaseReferenceObject | ErrorValueObject
}

interface Lambda {
  _lambdaPrivacyVarKeys: string[]
  execute(...args: BaseValueObject[]): unknown
}

/** By a lambda's parameter names: how many arguments it cannot do without. */
const needed = new WeakMap<string[], number>()

/** Declares `[b]` as `b` and fills the arguments a direct call left out. Returns the least it needs. */
function declare(node: LexerNode) {
  const children = node.getChildren()
  // [call arguments?, parameter..., body]
  const first = children[0]
  const call =
    first instanceof LexerNode && first.getToken() === DEFAULT_TOKEN_TYPE_LAMBDA_PARAMETER
      ? first
      : undefined
  let required = 0
  let count = 0
  for (const parameter of children.slice(call ? 1 : 0, -1)) {
    if (!(parameter instanceof LexerNode)) continue
    count += 1
    const name = String(parameter.getChildren()[0]).trim()
    const optional = /^\[(.*)\]$/.exec(name)
    if (optional) parameter.setChildren([optional[1]!.trim()])
    else required = count
  }
  if (call && call.getChildren().length >= required) {
    while (call.getChildren().length < count) {
      // An empty argument, as in f(1,).
      const empty = new LexerNode()
      empty.setToken(DEFAULT_TOKEN_TYPE_PARAMETER)
      empty.setParent(call)
      call.addChildren(empty)
    }
  }
  return required
}

/** A call's arguments with blanks for the optional ones it left out; nothing when the count is wrong. */
export function filled(keys: string[], args: BaseValueObject[]): BaseValueObject[] | undefined {
  const required = needed.get(keys)
  if (args.length > keys.length || args.length < (required === undefined ? keys.length : required))
    return undefined
  const missing = Array.from({ length: keys.length - args.length }, () => NullValueObject.create())
  return [...args, ...missing]
}

export function installLambdaFix(): { dispose(): void } {
  const factory = LambdaNodeFactory.prototype as unknown as Factory
  const lambda = LambdaValueObjectObject.prototype as unknown as Lambda
  const cutter = BaseFunction.prototype as unknown as Cutter
  const original = {
    create: factory.create,
    execute: lambda.execute,
    cut: cutter.createReferenceObject,
  }
  if (!original.create || !original.execute || !original.cut)
    throw new Error('Univer no longer has the LAMBDA methods patched here')

  const create: Factory['create'] = function (this: Factory, node) {
    const required = declare(node)
    const result = original.create.call(this, node)
    if (result._lambdaPrivacyVarKeys) needed.set(result._lambdaPrivacyVarKeys, required)
    return result
  }
  const execute: Lambda['execute'] = function (this: Lambda, ...args) {
    const all = filled(this._lambdaPrivacyVarKeys, args)
    return original.execute.apply(this, all || args)
  }

  // FILTER, and MAP and the others that hand cells to a lambda, cut them out of a range.
  // Univer leaves out what spilled in this very calculation, so those cells read as blank:
  // a sum over a spill became its first value once the workbook was opened again.
  const cut: Cutter['createReferenceObject'] = function (this: Cutter, reference, range) {
    const result = original.cut.call(this, reference, range)
    if (result instanceof BaseReferenceObject) {
      result.setRuntimeArrayFormulaCellData(reference.getRuntimeArrayFormulaCellData())
      result.setArrayFormulaRange(reference.getArrayFormulaRange())
      result.setRuntimeArrayFormulaRange(reference.getRuntimeArrayFormulaRange())
      result.setRuntimeFeatureCellData(reference.getRuntimeFeatureCellData())
    }
    return result
  }

  factory.create = create
  lambda.execute = execute
  cutter.createReferenceObject = cut
  return {
    dispose() {
      if (factory.create === create) factory.create = original.create
      if (lambda.execute === execute) lambda.execute = original.execute
      if (cutter.createReferenceObject === cut) cutter.createReferenceObject = original.cut
    },
  }
}

export class IsOmitted extends BaseFunction {
  override minParams = 1
  override maxParams = 1

  override calculate(value: BaseValueObject): BaseValueObject {
    // A blank cell arrives as an array; only a missing argument is a bare blank.
    return BooleanValueObject.create(!value.isArray() && value.isNull())
  }
}
