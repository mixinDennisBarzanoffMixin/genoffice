/**
 * Excel calls a lambda that LET has named, `LET(f,LAMBDA(a,a+1),f(2))`.
 * Univer looks `f` up among its functions and answers #NAME?. Before Univer
 * builds such a formula, every name LET and LAMBDA bind in it is made unique,
 * so no name can capture another, and each call of a named lambda becomes a LET
 * that binds the parameters to the arguments around a copy of the body.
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

/** The lambda a LET value is, when it is written out there. */
function literal(value: LexerNode): Lambda | undefined {
  const only: Child[] = value.getChildren()
  const lambda = only[0]
  if (only.length !== 1 || !(lambda instanceof LexerNode) || word(lambda.getToken()) !== 'LAMBDA')
    return undefined
  const children = lambda.getChildren() as LexerNode[]
  // `LAMBDA(…)(…)` is a call already; without parameters there is no LET to write.
  if (children.length < 2 || children[0]!.getToken() === 'L_1') return undefined
  const parameters = children.slice(0, -1).map((child) => {
    const name = String(child.getChildren()[0]).trim()
    const optional = /^\[(.*)\]$/.exec(name)
    return { name: word(optional ? optional[1]! : name), optional: optional !== null }
  })
  return { parameters, body: children.at(-1)! }
}

function call(lambda: Lambda, args: Child[]): Child {
  const required = lambda.parameters.reduce(
    (least, parameter, index) => (parameter.optional ? least : index + 1),
    0,
  )
  if (args.length < required || args.length > lambda.parameters.length) return '#VALUE!'
  const names = new Map(
    lambda.parameters.map((parameter) => [parameter.name, fresh(parameter.name)]),
  )
  return node('LET', [
    ...lambda.parameters.flatMap((parameter, index) => [
      node('P_1', [names.get(parameter.name)!]),
      // A left-out argument is an empty one, which ISOMITTED sees as omitted.
      (args[index] as LexerNode | undefined) ?? node('P_1', []),
    ]),
    copy(lambda.body, names),
  ])
}

const hasLet = (lexer: LexerNode): boolean =>
  word(lexer.getToken()) === 'LET' ||
  lexer.getChildren().some((child: Child) => child instanceof LexerNode && hasLet(child))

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

/**
 * Rewrites a formula with a LET, in place. False when it calls a bound name
 * that stays a call: the engine cannot compute that one.
 */
function rewrite(root: LexerNode): boolean {
  if (!hasLet(root)) return true
  let complete = true

  const walk = (lexer: LexerNode, scope: Scope) => {
    const kind = word(lexer.getToken())
    const children: Child[] = lexer.getChildren()
    // `A:A` names columns, whatever LET binds; a computed end is walked like any other
    if (kind === ':' && children.every(wholeAxis)) return
    if (kind === 'LET') return walkLet(children as LexerNode[], scope)
    if (kind === 'LAMBDA') return walkLambda(children as LexerNode[], scope)
    const names = new Map([...scope].map(([name, binding]) => [name, binding.name]))
    children.forEach((child, index) => {
      if (!(child instanceof LexerNode)) {
        children[index] = renamed(child, names)
        return
      }
      walk(child, scope)
      const { prefix, name } = parts(child.getToken())
      const binding = scope.get(name)
      // A name that holds no lambda leaves the call to the function of that name.
      if (!binding?.lambda) {
        if (binding) complete = false
        return
      }
      const args: Child[] = child.getChildren()
      // a prefixed call, `-f(1)`, and a second call of the result, `f(1)(2)`, stay
      const curried = args.some((arg) => arg instanceof LexerNode && arg.getToken() === 'L_1')
      if (prefix || curried) {
        complete = false
        child.setToken(prefix + binding.name)
        return
      }
      const made = call(binding.lambda, args)
      if (made instanceof LexerNode) made.setParent(lexer)
      children[index] = made
    })
  }

  /** LET's names in order: a value sees only those declared before it. */
  const walkLet = (children: LexerNode[], outer: Scope) => {
    let scope = outer
    for (let index = 0; index + 1 < children.length; index += 2) {
      const declaration = children[index]!.getChildren() as Child[]
      const value = children[index + 1]!
      const only: Child[] = value.getChildren()
      // `g,f` names the same lambda again
      const alias =
        only.length === 1 && typeof only[0] === 'string'
          ? scope.get(parts(only[0]).name)?.lambda
          : undefined
      walk(value, scope)
      const name = String(declaration[0])
      const binding = { name: fresh(name), lambda: alias ?? literal(value) }
      declaration[0] = binding.name
      scope = new Map(scope).set(word(name), binding)
    }
    walk(children.at(-1)!, scope)
  }

  const walkLambda = (children: LexerNode[], outer: Scope) => {
    const first = children[0]!
    // the arguments of `LAMBDA(…)(…)` belong to the caller
    const start = first.getToken() === 'L_1' ? 1 : 0
    if (start) walk(first, outer)
    const scope = new Map(outer)
    for (const child of children.slice(start, -1)) {
      const declaration = child.getChildren() as Child[]
      const text = String(declaration[0]).trim()
      const optional = /^\[(.*)\]$/.exec(text)
      const name = optional ? optional[1]!.trim() : text
      const binding = { name: fresh(name), lambda: undefined }
      declaration[0] = optional ? `[${binding.name}]` : binding.name
      scope.set(word(name), binding)
    }
    walk(children.at(-1)!, scope)
  }

  walk(root, new Map())
  return complete
}

/** Whether every call this formula makes of a name it binds is one the engine gets to compute. */
export function computesNamedCalls(formula: string): boolean {
  // without a LET nothing is written out, so a called parameter stays a call
  if (!/\bLET\s*\(/i.test(formula)) return false
  const tree = new LexerTreeBuilder().treeBuilder(`=${formula.replace(/^=/, '')}`)
  // the lexer hands the same tree to the engine, so the check rewrites a copy
  return tree instanceof LexerNode && rewrite(copy(tree, new Map()))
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
