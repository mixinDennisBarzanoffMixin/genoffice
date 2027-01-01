/**
 * Gives pasted blocks what only the document can: a list item its list and a
 * heading its style, so that they look at once as they do after saving. It is
 * part of the paste's own transaction: one undo takes both back.
 */
import {
  builtInHeadingStyleUpsert,
  type CustomNumberingLevel,
  type StyleInfo,
  type StyleUpsert,
} from '@genoffice/docx-engine'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type Transaction } from '@tiptap/pm/state'
import { defaultParagraphStyleId, headingStyleId } from '../style-gallery'
import type { PastedList } from './paste-word-lists'
import { TRACK_IGNORE } from './revisions'
import { PHASED_APPEND } from './streaming-tail-guard'
import { touchesNode } from './touched-blocks'

type Kind = 'bullet' | 'ordered'

export interface PasteFillHost {
  /** adds a list with these levels and gives its w:numId */
  makeList(levels: CustomNumberingLevel[]): string | null
  /** adds a plain list and gives its w:numId */
  listOf(kind: Kind): string | null
  styles(): Map<string, StyleInfo> | undefined
  defineStyle(up: StyleUpsert): void
}

/** marks a transaction that loads a file or takes back an edit: nothing in it was pasted */
const NOT_PASTED = ['preventUpdate', PHASED_APPEND, 'history$']

const isListItem = (node: PmNode): boolean => node.type.name === 'docListItem'
/** a heading whose look saving takes from its level's style */
const isBareHeading = (node: PmNode): boolean =>
  node.type.name === 'docHeading' && !node.attrs.styleId && !node.attrs.outlineOnly

/** Word's items get the list they came with; others join a list of their kind, or a new one */
function fillLists(tr: Transaction, host: PasteFillHost): void {
  const missing: Array<{ pos: number; node: PmNode }> = []
  const plain = new Map<Kind, string | null>()
  tr.doc.descendants((node, pos) => {
    if (!isListItem(node)) return
    if (node.attrs.numId === null) missing.push({ pos, node })
    else if (!plain.has(node.attrs.kind)) plain.set(node.attrs.kind, String(node.attrs.numId))
  })
  const made = new Map<string, string | null>()
  for (const { pos, node } of missing) {
    const { pastedList, ...attrs } = node.attrs
    let numId: string | null | undefined
    if (pastedList) {
      const list = JSON.parse(pastedList) as PastedList
      if (!made.has(list.key)) made.set(list.key, host.makeList(list.levels))
      numId = made.get(list.key)
    } else {
      const kind = attrs.kind as Kind
      if (!plain.has(kind)) plain.set(kind, host.listOf(kind))
      numId = plain.get(kind)
    }
    if (numId) tr.setNodeMarkup(pos, undefined, { ...attrs, numId })
  }
}

/** A level the document has no style for gets Word's built-in one, as saving gives it */
function styleHeadings(tr: Transaction, host: PasteFillHost): void {
  const styles = host.styles()
  const made = new Map<number, string>()
  tr.doc.forEach((node, pos) => {
    if (!isBareHeading(node)) return
    const level = Number(node.attrs.level)
    let styleId = headingStyleId(styles, level) ?? made.get(level)
    if (!styleId) {
      const up = builtInHeadingStyleUpsert(level, defaultParagraphStyleId(styles))
      host.defineStyle(up)
      styleId = up.styleId
      made.set(level, styleId)
    }
    tr.setNodeMarkup(pos, undefined, { ...node.attrs, styleId })
  })
}

export function pasteFill(host: PasteFillHost): Plugin {
  return new Plugin({
    key: new PluginKey('pasteFill'),
    appendTransaction(transactions, _old, state) {
      if (transactions.some((tr) => NOT_PASTED.some((key) => tr.getMeta(key)))) return null
      // both can only appear in a range a step touched: walking the whole document on
      // every keystroke made long documents lag (issue #2781)
      const edits = transactions.filter((tr) => tr.docChanged)
      const tr = state.tr.setMeta(TRACK_IGNORE, true)
      if (edits.some((edit) => touchesNode(edit, isListItem))) fillLists(tr, host)
      if (edits.some((edit) => touchesNode(edit, isBareHeading))) styleHeadings(tr, host)
      return tr.docChanged ? tr : null
    },
  })
}
