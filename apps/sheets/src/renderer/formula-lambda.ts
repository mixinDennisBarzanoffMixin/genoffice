/**
 * Excel's optional LAMBDA parameters, `LAMBDA(a,[b],…)`, and ISOMITTED.
 * Univer takes `[b]` as a parameter of that name and requires every argument.
 * Here `[b]` declares `b`, a call may leave it out, and it then reads as blank.
 */
import {
  BaseFunction,
  BooleanValueObject,
  LambdaNodeFactory,
  LambdaValueObjectObject,
  LexerNode,
  NullValueObject,
  type BaseValueObject,
} from '@univerjs/engine-formula'

interface Factory {
  create(node: LexerNode): { _lambdaPrivacyVarKeys?: string[] }
}

interface Lambda {
  _lambdaPrivacyVarKeys: string[]
  execute(...args: BaseValueObject[]): unknown
}

const factory = LambdaNodeFactory.prototype as unknown as Factory
const lambda = LambdaValueObjectObject.prototype as unknown as Lambda
const create = factory.create
const execute = lambda.execute
if (!create || !execute) throw new Error('Univer no longer has the LAMBDA methods patched here')

/** By a lambda's parameter names: how many arguments it cannot do without. */
const needed = new WeakMap<string[], number>()

factory.create = function (this: Factory, node) {
  const children = node.getChildren()
  // [call arguments?, parameter..., body]
  const first = children[0]
  const call = first instanceof LexerNode && first.getToken() === 'L_1' ? first : undefined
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
      empty.setToken('P_1')
      empty.setParent(call)
      call.addChildren(empty)
    }
  }
  const result = create.call(this, node)
  if (result._lambdaPrivacyVarKeys) needed.set(result._lambdaPrivacyVarKeys, required)
  return result
}

lambda.execute = function (this: Lambda, ...args) {
  const keys = this._lambdaPrivacyVarKeys
  const required = needed.get(keys)
  if (required === undefined || args.length < required) return execute.apply(this, args)
  const missing = Array.from({ length: keys.length - args.length }, () => NullValueObject.create())
  return execute.apply(this, [...args, ...missing])
}

export class IsOmitted extends BaseFunction {
  override minParams = 1
  override maxParams = 1

  override calculate(value: BaseValueObject): BaseValueObject {
    // A blank cell arrives as an array; only a missing argument is a bare blank.
    return BooleanValueObject.create(!value.isArray() && value.isNull())
  }
}
