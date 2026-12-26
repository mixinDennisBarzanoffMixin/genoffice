/**
 * Excel calls a lambda that LET has named, `LET(f,LAMBDA(a,a+1),f(2))`.
 * Univer looks `f` up among its functions and answers #NAME?. Each such call is
 * rewritten, before Univer builds the formula, into a LET that binds the
 * lambda's parameters to the arguments around a copy of its body.
 */
import { AstTreeBuilder, LexerNode } from '@univerjs/engine-formula'

interface Builder {
  _changeLetToLambda(node: LexerNode): LexerNode | undefined
}

type Child = LexerNode | string

interface Lambda {
  parameters: { name: string; optional: boolean }[]
  body: LexerNode
}

/** A parameter is renamed per call, so it cannot capture a name its argument uses. */
let calls = 0

const word = (token: string) =>
  token
    .trim()
    .replace(/^_xl(?:fn|pm|op)\./i, '')
    .toUpperCase()

function node(token: string, children: Child[]) {
  const made = new LexerNode()
  made.setToken(token)
  made.setChildren(children)
  for (const child of children) if (child instanceof LexerNode) child.setParent(made)
  return made
}

/** The names a LET or LAMBDA declares itself; inside it they shadow outer ones. */
function declared(lexer: LexerNode): string[] {
  const kind = word(lexer.getToken())
  if (kind !== 'LET' && kind !== 'LAMBDA') return []
  return lexer
    .getChildren()
    .slice(0, -1)
    .flatMap((child, index) => {
      // LET alternates names and values
      if (kind === 'LET' && index % 2 === 1) return []
      if (!(child instanceof LexerNode) || child.getToken() !== 'P_1') return []
      const only = child.getChildren()
      return only.length === 1 && typeof only[0] === 'string'
        ? [word(only[0].replace(/^\[(.*)\]$/, '$1'))]
        : []
    })
}

/** A copy of a body with the parameters under their names for this call. */
function copy(lexer: LexerNode, names: ReadonlyMap<string, string>): LexerNode {
  const shadowed = declared(lexer)
  const visible = new Map([...names].filter(([name]) => !shadowed.includes(name)))
  const rename = (token: string) => visible.get(word(token)) ?? token
  const children = lexer
    .getChildren()
    .map((child) => (child instanceof LexerNode ? copy(child, visible) : rename(child)))
  return node(rename(lexer.getToken()), children)
}

/** The lambda a LET value is, when it is written out there. */
function literal(value: LexerNode): Lambda | undefined {
  const only = value.getChildren()
  const lambda = only[0]
  if (only.length !== 1 || !(lambda instanceof LexerNode) || word(lambda.getToken()) !== 'LAMBDA')
    return undefined
  const parts = lambda.getChildren()
  const body = parts.at(-1)
  // `LAMBDA(…)(…)` is a call already, not a lambda to name.
  if (!(body instanceof LexerNode) || (parts[0] as LexerNode).getToken() === 'L_1') return undefined
  const parameters = parts.slice(0, -1).map((part) => {
    const name = String((part as LexerNode).getChildren()[0]).trim()
    const optional = /^\[(.*)\]$/.exec(name)
    return { name: word(optional ? optional[1]! : name), optional: optional !== null }
  })
  return { parameters, body }
}

function call(lambda: Lambda, args: Child[]): Child {
  const required = lambda.parameters.reduce(
    (least, parameter, index) => (parameter.optional ? least : index + 1),
    0,
  )
  if (args.length < required || args.length > lambda.parameters.length) return '#VALUE!'
  calls += 1
  const names = new Map(
    lambda.parameters.map((parameter) => [parameter.name, `${parameter.name}·${calls}`]),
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

/** Rewrites, in place, the calls of named lambdas under `lexer`. */
function expand(lexer: LexerNode, lambdas: ReadonlyMap<string, Lambda>) {
  const shadowed = declared(lexer)
  const visible = new Map([...lambdas].filter(([name]) => !shadowed.includes(name)))
  const children: Child[] = lexer.getChildren()
  children.forEach((child, index) => {
    if (!(child instanceof LexerNode)) return
    expand(child, visible)
    const lambda = visible.get(word(child.getToken()))
    // With no parameters there is no LET to write; the call stays as it is.
    if (!lambda?.parameters.length) return
    const made = call(lambda, child.getChildren())
    if (made instanceof LexerNode) made.setParent(lexer)
    children[index] = made
  })
}

/** Takes the LET's names in order: a value can call the lambdas named before it. */
function inline(letNode: LexerNode) {
  const parts = letNode.getChildren()
  if (parts.length % 2 !== 1 || !parts.every((part) => part instanceof LexerNode)) return
  const lambdas = new Map<string, Lambda>()
  parts.forEach((part, index) => {
    if (index % 2 === 0 && index !== parts.length - 1) return
    const value = part as LexerNode
    expand(value, lambdas)
    if (index === parts.length - 1) return
    const lambda = literal(value)
    if (lambda) lambdas.set(word(String((parts[index - 1] as LexerNode).getChildren()[0])), lambda)
  })
}

export function installLetCalls(): { dispose(): void } {
  const builder = AstTreeBuilder.prototype as unknown as Builder
  const original = builder._changeLetToLambda
  if (!original) throw new Error('Univer no longer has the LET method patched here')
  const change: Builder['_changeLetToLambda'] = function (this: Builder, letNode) {
    inline(letNode)
    return original.call(this, letNode)
  }
  builder._changeLetToLambda = change
  return {
    dispose() {
      if (builder._changeLetToLambda === change) builder._changeLetToLambda = original
    },
  }
}
