/**
 * A named LAMBDA may call itself, `=FACTORIAL(5)`. Univer writes the text of a name
 * in its place, which never ended for such a name: nothing calculated or saved any
 * more. Here a name met inside its own text stays a call, and running that call runs
 * the text again with its arguments. IF and its like run only the branch they give,
 * or no such name would come to an end. One that never does is #NUM!, as in Excel.
 */
import type { Univer } from '@univerjs/core'
import {
  type ArrayValueObject,
  AstTreeBuilder,
  BaseFunction,
  type BaseReferenceObject,
  type BaseValueObject,
  ErrorType,
  ErrorValueObject,
  type FunctionVariantType,
  generateExecuteAstNodeData,
  IFunctionService,
  Interpreter,
  isReferenceStringWithEffectiveColumn,
  LexerNode,
  LexerTreeBuilder,
  NullValueObject,
  StringValueObject,
} from '@univerjs/engine-formula'

import { filled } from './formula-lambda'
import { copied } from './formula-let-calls'

/** Ends the name of a call that stays one; no name in a workbook can hold it. */
const MARK = '‡'
/** Excel's limit for calls inside calls, shared among the parameters and the call itself. */
const DEPTH = 1024
/** All calls one formula may make: a name that calls itself twice doubles them at every depth. */
const CALLS = 50_000
/** How deep calls may go through MAP and its like, which take the browser's own stack. */
const NEST = 32
/** Excel's longest text in a cell. */
const TEXT = 32_767
/** What Univer calls a parameter where a lambda uses it. */
const PARAMETER = 'LR_1'

/** A minus that Univer leaves on the name behind it. */
const MINUS = /^\s*-\s*/

interface Content {
  id: string
  name: string
  formulaOrRefString: string
}

interface Names {
  unitId?: string | null
  getDirtyDefinedNameMap(): Record<string, object | undefined>
  getValueByName(unit: string, name: string): Content | null | undefined
}

type Expanded = { sequenceString: string; definedNames: string[] } | string

interface Lexer {
  _handleDefinedName(sequence: unknown, names: Names): Expanded
  _handleNestedDefinedName(text: string, names: Names): Expanded
  _getHasSheetNameDefinedName(token: string, unit: string, names: Names): string
  _simpleCheckDefinedName(formula: string, names: Names): boolean
}

interface Node {
  getToken(): string
  getChildren(): Node[]
  getValue(): FunctionVariantType
  setValue(value: FunctionVariantType): void
  execute(): void
  isEmptyParamFunction?(): boolean
}

interface Parameter extends Node {
  getLambdaParameter(): string
  getCurrentLambdaPrivacyVar(): Map<string, Node | null>
}

interface Body extends Node {
  setNotEmpty(state: boolean): void
}

interface Lambda {
  _lambdaNode: Body
  _lambdaPrivacyVarKeys: string[]
  _setLambdaPrivacyValueMap(values: BaseValueObject[]): void
  _setLambdaNodeValue(node: Node): void
}

interface Runner {
  _runtimeService: { isStopExecution(): boolean }
  execute(data: unknown): FunctionVariantType
  _execute(node: Node, x?: number, y?: number): number
}

/** Work that hands out its parts, so that deep calls do not use up the browser's stack. */
type Steps = Generator<Steps, void, void>

function run(first: Steps) {
  const stack = [first]
  while (stack.length) {
    const step = stack.at(-1)!.next()
    if (step.done) stack.pop()
    else stack.push(step.value)
  }
}

/** The arguments a function may give back, of which it only needs the one it does. */
function branches(token: string, count: number): number[] {
  const all = Array.from({ length: count }, (_, index) => index)
  if (['IF', 'CHOOSE', 'IFERROR', 'IFNA'].includes(token)) return all.slice(1)
  if (token === 'IFS') return all.filter((index) => index % 2 === 1)
  // SWITCH(value, case, result, …, otherwise)
  if (token === 'SWITCH')
    return all.filter((index) => index > 1 && (index % 2 === 0 || index === count - 1))
  return []
}

/**
 * A name's text with the minus that stood before the name. A reference can still be part of a
 * range, and a function may be a lambda that is called, `-DOUBLE(2)`: they keep a plain minus.
 * Any other text would lose it to its first part.
 */
function negated(text: string) {
  const tree = new LexerTreeBuilder().treeBuilder(`=${text}`, false)
  const parts = tree instanceof LexerNode ? tree.getChildren() : []
  const call =
    parts.length === 1 && parts[0] instanceof LexerNode && /^\s*[A-Z_]/i.test(parts[0].getToken())
  return call || isReferenceStringWithEffectiveColumn(text.trim()) ? `-${text}` : `MINUS(0,${text})`
}

const plain = (value: FunctionVariantType) =>
  value.isReferenceObject()
    ? (value as BaseReferenceObject).toArrayValueObject()
    : (value as BaseValueObject)

/** Whether a value has more text than Excel lets a cell hold. */
const tooLong = (value: FunctionVariantType) =>
  !value.isReferenceObject() &&
  values(value).some((cell) => typeof cell === 'string' && cell.length > TEXT)

/** Whether a node stands for a parameter that a call has just set to an error. */
function gaveError(node: Node) {
  if (node.getToken() !== PARAMETER) return false
  const up = (at: Node) =>
    (at as Parameter).getCurrentLambdaPrivacyVar().get((at as Parameter).getLambdaParameter())
  // a LET name or a lambda in the text may only hand on a parameter of the call
  let bound = up(node)
  while (bound?.getToken() === PARAMETER) bound = up(bound)
  const value = node.getValue()
  return (
    !bound && Boolean(value) && !value.isReferenceObject() && (value as BaseValueObject).isError()
  )
}

/** What a result holds, cell by cell. */
function values(result: FunctionVariantType): unknown[] {
  const value = plain(result)
  if (!value.isArray()) return [value.getValue()]
  return (value as ArrayValueObject)
    .getArrayValue()
    .flatMap((row) => row.map((cell) => cell?.getValue()))
}

// Editable frames only, like the runtime this is installed with.
export function installRecursion(univer: Univer): { dispose(): void } {
  const injector = univer.__getInjector()
  const functions = injector.get(IFunctionService)
  const builder = injector.get(LexerTreeBuilder)
  const trees = injector.get(AstTreeBuilder)
  const interpreter = injector.get(Interpreter)
  const lexer = builder as unknown as Lexer
  const runner = interpreter as unknown as Runner
  const original = {
    names: lexer._handleDefinedName,
    nested: lexer._handleNestedDefinedName,
    sheet: lexer._getHasSheetNameDefinedName,
    changed: lexer._simpleCheckDefinedName,
    visit: runner._execute,
    execute: runner.execute,
  }
  if (Object.values(original).some((method) => !method))
    throw new Error('Univer no longer has the methods for defined names patched here')

  /** What the formula being calculated has used. */
  const used = { nest: 0, depth: 0, calls: 0, over: false }

  /** The call of a name inside its own text. */
  class SelfCall extends BaseFunction {
    override needsReferenceObject = true
    // the nodes of a text hold the values of one run, so calls inside calls need one each
    private idle: Lambda[] = []

    constructor(
      name: string,
      readonly text: string,
    ) {
      super(name)
    }

    override calculate(...args: BaseValueObject[]): BaseValueObject {
      let result: BaseValueObject = NullValueObject.create()
      run(
        this.call(args, (value) => {
          result = value
        }),
      )
      return result
    }

    *call(args: BaseValueObject[], give: (value: BaseValueObject) => void): Steps {
      used.calls += 1
      used.over ||= used.calls > CALLS || used.nest > NEST
      // the call in the cell is the first of these levels
      if (used.over || used.depth + 2 > DEPTH / (args.length + 1))
        return give(ErrorValueObject.create(ErrorType.NUM))
      // one that doubles its text would outgrow the browser's strings long before the depth ends it
      if (args.some(tooLong)) return give(ErrorValueObject.create(ErrorType.VALUE))
      const lambda = this.idle.pop() || this.build()
      const given = lambda && filled(lambda._lambdaPrivacyVarKeys, args)
      if (!given) return give(ErrorValueObject.create(ErrorType.VALUE))
      const body = lambda._lambdaNode
      lambda._setLambdaPrivacyValueMap(given)
      lambda._setLambdaNodeValue(body)
      body.setNotEmpty(false)
      used.depth += 1
      yield walk(body)
      used.depth -= 1
      body.setNotEmpty(true)
      give(plain(body.getValue()))
      this.idle.push(lambda)
    }

    private build(): Lambda | undefined {
      const tree = builder.treeBuilder(`=${this.text}`)
      const root = tree instanceof LexerNode ? trees.parse(copied(tree)) : undefined
      if (!root) return undefined
      const value = original.execute.call(runner, generateExecuteAstNodeData(root))
      return !value.isReferenceObject() && (value as BaseValueObject).isLambda()
        ? (value as unknown as Lambda)
        : undefined
    }
  }

  interface Plan {
    /** What a call of a name in its own text is called. */
    self: string | undefined
    /** The arguments to hold back until it is known which one is given; the others are its conditions. */
    branches: number[] | undefined
  }

  /** By a name's id: what its calls inside its own text are called. */
  const tokens = new Map<string, string>()
  const tokenOf = ({ id, name }: Content) => {
    const token = tokens.get(id) || `${name.toUpperCase()}${MARK}${tokens.size + 1}`
    tokens.set(id, token)
    return token
  }
  /** The names whose text is being written out, and whether they came up again in it. */
  const open: { content: Content; again: boolean }[] = []
  let found: { content: Content; minus: boolean } | undefined
  const watched = new WeakSet<Names>()

  lexer._handleDefinedName = function (this: Lexer, sequence, names) {
    if (watched.has(names)) return original.names.call(this, sequence, names)
    const watch: Names = {
      ...names,
      getValueByName(unit, name) {
        // `-Sales` comes here with its minus
        const minus = MINUS.test(name)
        const content = names.getValueByName(unit, name.replace(MINUS, ''))
        if (!content) return undefined
        const outer = open.find((entry) => entry.content.id === content.id)
        if (outer) outer.again = true
        found = { content, minus }
        return outer ? { ...content, formulaOrRefString: tokenOf(content) } : content
      },
    }
    watched.add(watch)
    return original.names.call(this, sequence, watch)
  }
  // Univer drops the minus of `-Sheet1!Sales`
  lexer._getHasSheetNameDefinedName = function (this: Lexer, token, unit, names) {
    const name = original.sheet.call(this, token.replace(MINUS, ''), unit, names)
    return MINUS.test(token) ? `-${name}` : name
  }
  // Univer reads a cell again only when it has a changed name in its own text, not one
  // inside another name, and the tree it kept is already rewritten for the engine.
  lexer._simpleCheckDefinedName = (_formula, names) =>
    names.unitId != null && names.getDirtyDefinedNameMap()[names.unitId] !== undefined
  lexer._handleNestedDefinedName = function (this: Lexer, text, names) {
    // the one just looked up
    const { content, minus } = found!
    if (text.includes(MARK)) return minus ? `-${text}` : text
    const entry = { content, again: false }
    open.push(entry)
    const result = original.nested.call(this, text, names)
    open.pop()
    if (typeof result === 'string') return result
    const written = result.sequenceString.replace(/^=/, '')
    const signed = {
      ...result,
      sequenceString: minus ? negated(written) : written,
      // Univer leaves the name itself out, and a cell then kept its value when the name changed
      definedNames: [...result.definedNames, content.name],
    }
    if (!entry.again) return signed
    const token = tokenOf(content)
    const known = functions.getExecutor(token)
    if (!(known instanceof SelfCall) || known.text !== result.sequenceString)
      functions.registerExecutors(new SelfCall(token, result.sequenceString))
    return signed
  }

  /** What there is to do for a node with such a call in it; null for any other. */
  const plans = new WeakMap<Node, Plan | null>()
  const plan = (node: Node): Plan | null => {
    const known = plans.get(node)
    if (known !== undefined) return known
    const token = node.getToken().trim().toUpperCase()
    const children = node.getChildren()
    const within = children.map((child) => plan(child) !== null)
    const may = branches(token, children.length)
    const self = token.includes(MARK) ? token : undefined
    const made =
      self || within.includes(true)
        ? { self, branches: may.length && within.includes(true, 1) ? may : undefined }
        : null
    plans.set(node, made)
    return made
  }

  /** Runs a node, and by itself what has no such call in it. */
  function* walk(node: Node, x?: number, y?: number): Steps {
    const todo = plan(node)
    if (!todo) {
      runner._execute(node, x, y)
      return
    }
    if (runner._runtimeService.isStopExecution()) return
    // a lambda that is handed over, to MAP or LET, runs when it is called
    if (node.isEmptyParamFunction?.()) return node.execute()
    const children = node.getChildren()
    const may = todo.branches
    if (!may) {
      for (const child of children) yield walk(child, x, y)
      // looked up at every call: the name may have a new text by then
      const self = todo.self && functions.getExecutor(todo.self)
      if (!(self instanceof SelfCall)) return node.execute()
      const args = children.map((child) => child.getValue() as BaseValueObject)
      yield self.call(args, (value) => node.setValue(value))
      return
    }
    // With a mark in place of each branch the function itself tells which it gives. IFS and SWITCH
    // pass over an empty condition, so one they have not come to is left empty.
    const held = children.map((child) => child.getValue())
    const restore = (index: number) => children[index]!.setValue(held[index]!)
    const conditions = [...children.keys()].filter((index) => !may.includes(index))
    for (const index of may) children[index]!.setValue(StringValueObject.create(MARK + index))
    for (const index of conditions) children[index]!.setValue(NullValueObject.create())
    // what SWITCH gives when no case fits has no case before it
    const last = children.length - 1
    const otherwise = may.includes(last - 1) ? MARK + last : undefined
    let given: unknown[] = []
    while (conditions.length) {
      const index = conditions.shift()!
      restore(index)
      yield walk(children[index]!, x, y)
      node.execute()
      given = values(node.getValue())
      const open = given.some((cell) => cell === ErrorType.NA || cell === otherwise)
      if (!open || plain(children[index]!.getValue()).isError()) break
    }
    const chosen = may.filter((index) => given.includes(MARK + index))
    const rest = may.filter((index) => !chosen.includes(index))
    // none for an error, or for the value IFERROR was given
    if (chosen.length) {
      for (const index of chosen) {
        restore(index)
        yield walk(children[index]!, x, y)
      }
      for (const index of rest) children[index]!.setValue(NullValueObject.create())
      node.execute()
    }
    for (const index of [...rest, ...conditions]) restore(index)
  }

  runner._execute = function (this: Runner, node, x, y) {
    // Univer makes #NAME? of an error a lambda was given; it keeps its own, for IFNA and ISNA
    if (gaveError(node)) return 0
    if (!plan(node)) return original.visit.call(this, node, x, y)
    run(walk(node, x, y))
    return 0
  }

  runner.execute = function (this: Runner, data) {
    if (used.nest === 0) Object.assign(used, { depth: 0, calls: 0, over: false })
    used.nest += 1
    try {
      const result = original.execute.call(this, data)
      // A formula over our limits is #NUM! as a whole: an IFERROR in it must not make that a number.
      return used.nest === 1 && used.over ? ErrorValueObject.create(ErrorType.NUM) : result
    } finally {
      used.nest -= 1
    }
  }

  return {
    dispose() {
      lexer._handleDefinedName = original.names
      lexer._handleNestedDefinedName = original.nested
      lexer._getHasSheetNameDefinedName = original.sheet
      lexer._simpleCheckDefinedName = original.changed
      runner._execute = original.visit
      runner.execute = original.execute
      functions.unregisterExecutors(...tokens.values())
    },
  }
}
