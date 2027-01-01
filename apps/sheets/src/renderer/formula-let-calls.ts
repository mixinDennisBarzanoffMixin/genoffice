/**
 * Excel calls a lambda that LET has named, `LET(f,LAMBDA(a,a+1),f(2))`, or that
 * came as an argument, and calls a result again, `f(1)(2)`. Univer looks `f` up
 * among its functions and answers #NAME?. Before Univer builds such a formula,
 * every name LET and LAMBDA bind in it is made unique, so no name can capture
 * another, and each of those calls becomes a LET that binds the parameters to
 * the arguments around a copy of the body.
 */
import { AstTreeBuilder, LexerNode, LexerTreeBuilder } from '@univerjs/engine-formula'

interface Builder {
  parse(lexer: LexerNode): unknown
}

type Child = LexerNode | string

interface Lambda {
  parameters: { name: string; optional: boolean }[]
  body: LexerNode
}

interface Binding {
  name: string
  /** Set when a call of the name can be written out. */
  lambda: Lambda | undefined
  /** A LAMBDA parameter: what it is called with is only known once its body is copied. */
  parameter: boolean
}

type Scope = ReadonlyMap<string, Binding>

let serial = 0

const word = (token: string) =>
  token
    .trim()
    .replace(/^_xl(?:fn|pm|op)\./i, '')
    .toUpperCase()

function fresh(name: string) {
  serial += 1
  return `${word(name).replace(/·\d+$/, '')}·${serial}`
}

// calls written inside calls; a lambda that is handed itself would never end
const DEPTH = 32
// All the bodies one formula may copy: one that calls itself twice doubles at every depth.
const NODES = 10_000

const size = (lexer: LexerNode): number =>
  lexer
    .getChildren()
    .reduce((sum: number, child: Child) => sum + (child instanceof LexerNode ? size(child) : 1), 1)

/** A token's unary prefix, `-x` or `@x`, and the name behind it. */
function parts(token: string) {
  const match = /^([-@\s]*)(.*)$/s.exec(token)!
  return { prefix: match[1]!, name: word(match[2]!) }
}

function renamed(token: string, names: ReadonlyMap<string, string>) {
  const { prefix, name } = parts(token)
  const next = names.get(name)
  return next === undefined ? token : prefix + next
}

function node(token: string, children: Child[]) {
  const made = new LexerNode()
  made.setToken(token)
  made.setChildren(children)
  for (const child of children) if (child instanceof LexerNode) child.setParent(made)
  return made
}

/** A copy of a body with the parameters under their names for this call. */
function copy(lexer: LexerNode, names: ReadonlyMap<string, string>): LexerNode {
  const children = lexer
    .getChildren()
    .map((child: Child) =>
      child instanceof LexerNode ? copy(child, names) : renamed(child, names),
    )
  return node(renamed(lexer.getToken(), names), children)
}

/** A copy of a formula: the lexer hands the same tree to the engine, which changes it. */
export const copied = (lexer: LexerNode) => copy(lexer, new Map())

/** The lambda a node is, called or not. */
function lambda(made: LexerNode): Lambda {
  const children = (made.getChildren() as LexerNode[]).filter(
    (child) => child.getToken() !== 'L_1',
  )
  const parameters = children.slice(0, -1).map((child) => {
    const name = String(child.getChildren()[0]).trim()
    const optional = /^\[(.*)\]$/.exec(name)
    return { name: word(optional ? optional[1]! : name), optional: optional !== null }
  })
  return { parameters, body: children.at(-1)! }
}

const called = (made: LexerNode) =>
  (made.getChildren()[0] as LexerNode | undefined)?.getToken?.() === 'L_1'

/** The lambda a LET value is, when it is written out there. */
function literal(value: LexerNode): Lambda | undefined {
  const only: Child[] = value.getChildren()
  const child = only[0]
  if (only.length !== 1 || !(child instanceof LexerNode) || word(child.getToken()) !== 'LAMBDA')
    return undefined
  // `LAMBDA(…)(…)` is a call already
  return called(child) ? undefined : lambda(child)
}

/**
 * Calls what an expression gives with more arguments, `(2)` in `f(1)(2)`. False
 * when the expression does not say which lambda that is.
 */
function apply(value: LexerNode, more: LexerNode): boolean {
  const only: Child[] = value.getChildren()
  const child = only[0]
  if (only.length !== 1 || child === undefined) return false
  if (!(child instanceof LexerNode)) {
    const made = node(child, more.getChildren() as Child[])
    made.setParent(value)
    only[0] = made
    return true
  }
  if (word(child.getToken()) === 'LET') return apply(child.getChildren().at(-1) as LexerNode, more)
  if (called(child)) return apply(child.getChildren()[0] as LexerNode, more)
  // IF or CHOOSE picking a lambda is no call: the arguments would land among its own
  if (word(child.getToken()) !== 'LAMBDA' && !child.getToken().includes('·')) return false
  more.setParent(child)
  ;(child.getChildren() as Child[]).unshift(more)
  return true
}

/**
 * A call written out: what takes its place in the list it stands in, or nothing
 * when the engine has to be left with the call.
 */
function call(target: Lambda, list: Child[]): Child[] | undefined {
  // `(1)(2)` arrives as the second call's arguments ahead of the first's
  const first = list[0]
  const more = first instanceof LexerNode && first.getToken() === 'L_1' ? first : undefined
  const args = more ? list.slice(1) : list
  const required = target.parameters.reduce(
    (least, parameter, index) => (parameter.optional ? least : index + 1),
    0,
  )
  if (args.length < required || args.length > target.parameters.length) return ['#VALUE!']
  const names = new Map(
    target.parameters.map((parameter) => [parameter.name, fresh(parameter.name)]),
  )
  const body = copy(target.body, names)
  if (more && !apply(body, more)) return undefined
  // without parameters there is no LET to write; the list is in postfix order, so the body's own goes in as it is
  if (!target.parameters.length) return body.getChildren() as Child[]
  return [
    node('LET', [
      ...target.parameters.flatMap((parameter, index) => [
        node('P_1', [names.get(parameter.name)!]),
        // A left-out argument is an empty one, which ISOMITTED sees as omitted.
        (args[index] as LexerNode | undefined) ?? node('P_1', []),
      ]),
      body,
    ]),
  ]
}

/** A range end that is only a column or row, as in `A:A` or `2:2`. */
function wholeAxis(end: Child) {
  if (!(end instanceof LexerNode)) return false
  const only: Child[] = end.getChildren()
  return (
    only.length === 1 &&
    typeof only[0] === 'string' &&
    /^\$?([A-Z]{1,3}|\d+)$/i.test(only[0].trim())
  )
}

/** Whether a formula has a LET or a LAMBDA, which is where Univer needs the help. */
const needsRewrite = (lexer: LexerNode): boolean =>
  ['LET', 'LAMBDA'].includes(parts(lexer.getToken()).name) ||
  lexer.getChildren().some((child: Child) => child instanceof LexerNode && needsRewrite(child))

/** Whether an expression still names `name`. */
const names = (lexer: LexerNode, name: string): boolean =>
  parts(lexer.getToken()).name === word(name) ||
  lexer
    .getChildren()
    .some((child: Child) =>
      child instanceof LexerNode ? names(child, name) : parts(child).name === word(name),
    )

/** A call of a bound name that nothing wrote out. */
const leftOver = (lexer: LexerNode): boolean =>
  lexer.getToken().includes('·') ||
  lexer.getChildren().some((child: Child) => child instanceof LexerNode && leftOver(child))

/** Univer finds no bound name behind a minus, so `-x` becomes `0-x`. */
function signed(prefix: string, operand: Child[]): Child[] {
  const signs = prefix.replace(/[^-]/g, '').length
  return [...Array<string>(signs).fill('0'), ...operand, ...Array<string>(signs).fill('-')]
}

/**
 * Rewrites a formula with calls Univer cannot make, in place. False when it
 * calls a bound name that stays a call: the engine cannot compute that one.
 */
function rewrite(root: LexerNode): boolean {
  if (!needsRewrite(root)) return true
  let complete = true
  let room = NODES

  const walk = (lexer: LexerNode, scope: Scope, depth: number) => {
    const kind = word(lexer.getToken())
    const children: Child[] = lexer.getChildren()
    // `A:A` names columns, whatever LET binds; a computed end is walked like any other
    if (kind === ':' && children.every(wholeAxis)) return
    if (kind === 'LET') return walkLet(children as LexerNode[], scope, depth)
    if (kind === 'LAMBDA') return walkLambda(children as LexerNode[], scope, depth)
    children.splice(0, children.length, ...children.flatMap((child) => walkChild(child, lexer, scope, depth)))
  }

  /** What a child of `parent` becomes, which may be several places of its list. */
  const walkChild = (child: Child, parent: LexerNode, scope: Scope, depth: number): Child[] => {
    if (!(child instanceof LexerNode)) {
      const { prefix, name } = parts(child)
      const binding = scope.get(name)
      if (!binding) return [child]
      return prefix.includes('-') ? signed(prefix, [binding.name]) : [prefix + binding.name]
    }
    walk(child, scope, depth)
    const { prefix, name } = parts(child.getToken())
    // `LAMBDA(…)(…)`: the call stands where the lambda is
    const direct = name === 'LAMBDA' && called(child)
    const binding = scope.get(name)
    if (!direct) {
      if (!binding) return [child]
      // A LET name that holds no lambda leaves the call to the function of that name.
      if (!binding.lambda && !binding.parameter) {
        complete = false
        return [child]
      }
      child.setToken(prefix + binding.name)
    }
    const target = direct ? lambda(child) : binding!.lambda
    const list = direct
      ? ((child.getChildren()[0] as LexerNode).getChildren() as Child[])
      : (child.getChildren() as Child[])
    if (target) room -= size(target.body)
    const made = target && depth < DEPTH && room >= 0 ? call(target, list) : undefined
    if (!made) {
      // a written-out `LAMBDA(…)(…)` left as it is has no bound name for leftOver to find
      if (room < 0 || direct) complete = false
      return [child]
    }
    const walked = made.flatMap((item) => walkChild(item, parent, scope, depth + 1))
    for (const item of walked) if (item instanceof LexerNode) item.setParent(parent)
    return prefix.includes('-') ? signed(prefix, walked) : walked
  }

  /** LET's names in order: a value sees only those declared before it. */
  const walkLet = (children: LexerNode[], outer: Scope, depth: number) => {
    let scope = outer
    const lambdas: { name: string; at: number }[] = []
    for (let index = 0; index + 1 < children.length; index += 2) {
      const declaration = children[index]!.getChildren() as Child[]
      const value = children[index + 1]!
      const only: Child[] = value.getChildren()
      // `g,f` names the same lambda again
      const alias =
        only.length === 1 && typeof only[0] === 'string'
          ? scope.get(parts(only[0]).name)?.lambda
          : undefined
      walk(value, scope, depth)
      const name = String(declaration[0])
      const binding = { name: fresh(name), lambda: alias ?? literal(value), parameter: false }
      declaration[0] = binding.name
      if (binding.lambda) lambdas.push({ name: binding.name, at: index + 1 })
      // a copy of a body names what it reads from around it by these new names
      scope = new Map(scope).set(word(name), binding).set(word(binding.name), binding)
    }
    walk(children.at(-1)!, scope, depth)
    // A lambda whose calls are all written out is not left for the engine: it cannot read every one.
    for (const { name, at } of lambdas.reverse()) {
      if (!children.slice(at + 1).some((child) => names(child, name)))
        (children[at]!.getChildren() as Child[]).splice(0, Infinity, '0')
    }
  }

  const walkLambda = (children: LexerNode[], outer: Scope, depth: number) => {
    const first = children[0]!
    // the arguments of `LAMBDA(…)(…)` belong to the caller
    const start = first.getToken() === 'L_1' ? 1 : 0
    if (start) walk(first, outer, depth)
    const scope = new Map(outer)
    for (const child of children.slice(start, -1)) {
      const declaration = child.getChildren() as Child[]
      const text = String(declaration[0]).trim()
      const optional = /^\[(.*)\]$/.exec(text)
      const name = optional ? optional[1]!.trim() : text
      const binding = { name: fresh(name), lambda: undefined, parameter: true }
      declaration[0] = optional ? `[${binding.name}]` : binding.name
      scope.set(word(name), binding).set(word(binding.name), binding)
    }
    walk(children.at(-1)!, scope, depth)
  }

  // the root holds the formula's own list, so a call or a minus at the top is written out too
  walk(root, new Map(), 0)
  return complete && !leftOver(root)
}

/** Whether every call this formula makes of a name it binds is one the engine gets to compute. */
export function computesNamedCalls(formula: string): boolean {
  // without a LET or a LAMBDA nothing is written out
  if (!/\b(?:LET|LAMBDA)\s*\(/i.test(formula)) return false
  const tree = new LexerTreeBuilder().treeBuilder(`=${formula.replace(/^=/, '')}`)
  return tree instanceof LexerNode && rewrite(copied(tree))
}

export function installLetCalls(): { dispose(): void } {
  const builder = AstTreeBuilder.prototype as unknown as Builder
  const original = builder.parse
  if (!original) throw new Error('Univer no longer has the formula parser patched here')
  const parse: Builder['parse'] = function (this: Builder, lexer) {
    rewrite(lexer)
    return original.call(this, lexer)
  }
  builder.parse = parse
  return {
    dispose() {
      if (builder.parse === parse) builder.parse = original
    },
  }
}
