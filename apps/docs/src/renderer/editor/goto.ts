/**
 * Word's Edit ▸ Go To: resolve a target (page, section, line, bookmark, comment,
 * note, field, table, graphic, equation, object, heading) to a document position. Document-structure targets are
 * read from the ProseMirror doc; page / section / line targets need the last
 * pagination pass (`PageLayout`), which App feeds through a ref.
 */
import type { Mark, Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import type { FlowCarry, PageCut, PageLead } from '../pagination-cuts'
import {
  createLineRectsCache,
  nextLineAnchor,
  outerTableRows,
  posFromAnchor,
  type DomLineRectsFn,
} from '../pagination-lines'
import { drawsPage } from '../pagination-slices'
import { canvasZoomOf } from './pagination-gaps'
import type { PreparedFlow } from '../pagination-pass'
import type {
  BlockBox,
  FloatBox,
  FloatVShiftPatch,
  PageNoteItem,
  PageSlice,
  RowSplitPatch,
  SectionGeom,
  SectionHfHeights,
} from '../pagination-types'

export type GoToTarget =
  | 'page'
  | 'section'
  | 'line'
  | 'bookmark'
  | 'comment'
  | 'footnote'
  | 'endnote'
  | 'field'
  | 'table'
  | 'graphic'
  | 'equation'
  | 'object'
  | 'heading'

export const GOTO_TARGETS: readonly GoToTarget[] = [
  'page',
  'section',
  'line',
  'bookmark',
  'comment',
  'footnote',
  'endnote',
  'field',
  'table',
  'graphic',
  'equation',
  'object',
  'heading',
]

export interface GoToItem {
  pos: number
  label: string
}

export interface PageLayout {
  /** pass counter of this layout (a preview printing it reports the generation it saw) */
  passGen: number
  blocks: BlockBox[]
  slices: PageSlice[]
  sections: Array<{ firstBlockIndex: number }>
  /** the pass's PageCut list (one per slice), geometry and row splits: what the preview sheets print */
  cuts: PageCut[]
  geoms: SectionGeom[]
  hfHeights: SectionHfHeights[]
  /** pages the editor counts, a long footnote's extra sheets included, and each page's section's */
  pageCount: number
  sectionPages: number[]
  /** printed number of each page the canvas draws */
  numbers: number[]
  rowSplits: RowSplitPatch[]
  /** float-carry spacers of split floating tables (flow displacement, flowOffsetAt) */
  carries: FlowCarry[]
  /** the measured floating boxes the cuts index (`PageCut.boxes`) */
  floats: FloatBox[]
  /** anchor paragraphs whose side-wrapped drawings the slicer pulled up (sliceFlow applied them to the pass's floats) */
  floatPullUps: FloatVShiftPatch[]
  /** the prepared flow the pass sliced (sections, endnotes, spill, geometry) */
  flow?: PreparedFlow
  /** each page's footnote entries, placed once by the pass (the preview prints them as is) */
  pageNotes: PageNoteItem[][]
}

const FIELD_MARKS = new Set(['instrField', 'refField'])

/** Word's Graphic: pictures, charts and diagrams; an embedded OLE object is an Object instead */
const isGraphic = (node: PmNode): boolean =>
  !node.attrs.oleProgId &&
  !node.attrs.decorative &&
  (node.attrs.blockType === 'image' ||
    !!node.attrs.chartDisplay ||
    !!node.attrs.genChart ||
    !!node.attrs.diagramDisplay)

/** structural targets in document order (bookmarks carry their name as label) */
export function listGoToItems(doc: PmNode, target: GoToTarget): GoToItem[] {
  const items: GoToItem[] = []
  const seenComments = new Set<string>()
  let lastField: Mark | null = null
  doc.descendants((node, pos) => {
    const sealed = node.type.name === 'docProtected'
    switch (target) {
      case 'field': {
        const mark = node.marks.find((m) => FIELD_MARKS.has(m.type.name)) ?? null
        // one field can span several text nodes (formatting changes inside its result)
        if (mark && !(lastField && mark.eq(lastField)))
          items.push({ pos, label: node.text?.slice(0, 60) ?? '' })
        lastField = node.isInline ? mark : null
        if (
          node.type.name === 'docEqLayout' ||
          node.type.name === 'docMathTypeField' ||
          (sealed && node.attrs.fieldDisplay)
        )
          items.push({
            pos,
            label: String(node.attrs.text ?? node.attrs.previewText ?? '').slice(0, 60),
          })
        return !sealed
      }
      case 'graphic':
        if (node.type.name === 'docInlineImage' || (sealed && isGraphic(node)))
          items.push({ pos, label: String(node.attrs.imageAlt ?? node.attrs.label ?? '') })
        return !sealed
      case 'equation':
        if (node.type.name === 'docInlineMath' || (sealed && node.attrs.formulaDisplay))
          items.push({ pos, label: String(node.attrs.text ?? node.attrs.previewText ?? '') })
        return !sealed
      case 'object':
        if (sealed && node.attrs.oleProgId) items.push({ pos, label: String(node.attrs.oleProgId) })
        return !sealed
      case 'heading':
        if (node.type.name === 'docHeading')
          items.push({ pos, label: node.textContent.slice(0, 60) })
        return true
      case 'table':
        if (node.type.name === 'docTable') {
          items.push({ pos, label: node.textContent.slice(0, 60) })
          return false
        }
        return true
      case 'footnote':
      case 'endnote':
        if (node.type.name === 'docNoteRef' && node.attrs.kind === target)
          items.push({ pos, label: String(node.attrs.num ?? '') })
        return true
      case 'bookmark': {
        const names = node.attrs?.bookmarks as string[] | null | undefined
        if (Array.isArray(names)) for (const name of names) items.push({ pos, label: name })
        return true
      }
      case 'comment': {
        if (!node.isText) return true
        for (const mark of node.marks) {
          if (mark.type.name !== 'comment') continue
          for (const id of String(mark.attrs.ids ?? '').split(' ')) {
            if (!id || seenComments.has(id)) continue
            seenComments.add(id)
            items.push({ pos, label: node.text?.slice(0, 60) ?? '' })
          }
        }
        return true
      }
      default:
        return false
    }
  })
  return items
}

/** the pages Go To can land on, with the number each prints: a blank page holds no
 *  text, but the one a closing page break leaves holds the end of the document */
export function goToPages(layout: PageLayout): Array<{ lead: PageLead; number: number }> {
  const drawn = layout.cuts.filter((_, i) => drawsPage(layout.cuts, i))
  return drawn.flatMap((cut, i) =>
    cut.blank && cut.lead.kind !== 'tail' ? [] : [{ lead: cut.lead, number: layout.numbers[i] }],
  )
}

const blockPos = (view: EditorView, block: BlockBox | undefined): number | null => {
  if (!block?.el || !view.dom.contains(block.el)) return null
  try {
    return view.posAtDOM(block.el, 0)
  } catch {
    return null
  }
}

/** index of the block whose DOM element contains `pos`, or -1 */
export function blockIndexAtPos(view: EditorView, layout: PageLayout, pos: number): number {
  let node: Node | null
  try {
    node = view.domAtPos(pos).node
  } catch {
    return -1
  }
  return layout.blocks.findIndex((b) => b.el && b.el.contains(node))
}

/** where a page's first content stands in the document: a block, a table row, or the
 *  line a paragraph or a cell goes on with */
function leadPosition(
  view: EditorView,
  layout: PageLayout,
  lead: PageLead,
  rectsOf: DomLineRectsFn,
): number | null {
  if (lead.kind === 'tail') return view.state.doc.content.size
  const block = layout.blocks[lead.block]
  const start = blockPos(view, block)
  if (start === null || lead.kind === 'block' || !block.el) return start
  if (lead.kind === 'row') {
    const row = outerTableRows(block.el)[lead.row ?? -1]
    return row ? view.posAtDOM(row, 0) : null
  }
  const zoom = canvasZoomOf(block.el.closest<HTMLElement>('.doc-zoom'), 1)
  const anchor = nextLineAnchor(block.el, lead.lineOffset ?? 0, zoom, rectsOf)
  return anchor ? (posFromAnchor(view, anchor) ?? null) : null
}

export function sectionPositions(view: EditorView, layout: PageLayout): Array<number | null> {
  return layout.sections.map((s) => {
    const block =
      layout.blocks.find((b) => b.docxIndex === s.firstBlockIndex) ??
      layout.blocks[Math.min(s.firstBlockIndex, layout.blocks.length - 1)]
    return blockPos(view, block)
  })
}

/** cumulative measured lines per block (a block without line boxes counts as one line) */
export function lineCounts(layout: PageLayout): number[] {
  return layout.blocks.map((b) => Math.max(1, b.lineBoxes?.length ?? 1))
}

/** index of the line box containing a vertical offset inside the block (clamped) */
export function lineAtOffset(
  lineBoxes: Array<{ offsetInBlock: number; height: number }> | undefined,
  offsetInBlock: number,
): number {
  if (!lineBoxes || lineBoxes.length === 0) return 0
  let idx = 0
  for (let i = 0; i < lineBoxes.length; i++) {
    if (offsetInBlock >= lineBoxes[i].offsetInBlock) idx = i
  }
  return idx
}

/** 0-based document line under the caret: lines of the blocks before it plus its line within the block */
export function lineIndexAtPos(view: EditorView, layout: PageLayout, pos: number): number {
  const bi = blockIndexAtPos(view, layout, pos)
  if (bi < 0) return 0
  const counts = lineCounts(layout)
  const before = counts.slice(0, bi).reduce((a, b) => a + b, 0)
  const block = layout.blocks[bi]
  if (!block.el || block.height <= 0) return before
  let caretTop: number
  try {
    const c = view.coordsAtPos(pos)
    caretTop = (c.top + c.bottom) / 2
  } catch {
    return before
  }
  const rect = block.el.getBoundingClientRect()
  const zoom = rect.height / block.height
  return before + lineAtOffset(block.lineBoxes, (caretTop - rect.top) / zoom)
}

/** document position of the 1-based `line`, via the block's DOM box and the line's offset */
export function linePosition(view: EditorView, layout: PageLayout, line: number): number | null {
  const counts = lineCounts(layout)
  let acc = 0
  for (let i = 0; i < counts.length; i++) {
    if (line <= acc + counts[i]) {
      const block = layout.blocks[i]
      const start = blockPos(view, block)
      if (start === null || !block.el) return null
      const box = block.lineBoxes?.[line - acc - 1]
      if (!box || block.height <= 0) return start
      const rect = block.el.getBoundingClientRect()
      const zoom = rect.height / block.height
      const hit = view.posAtCoords({
        left: rect.left + 2,
        top: rect.top + (box.offsetInBlock + box.height / 2) * zoom,
      })
      return hit ? hit.pos : start
    }
    acc += counts[i]
  }
  return null
}

/**
 * Word's Go To input: a plain number is absolute (1-based), `+N` / `-N` move
 * from `current`; empty means "next". Returns the 0-based index into `count`
 * items, clamped, or null when nothing parses.
 */
export function resolveGoToIndex(
  input: string,
  current: number,
  count: number,
  dir: 1 | -1 = 1,
): number | null {
  if (count <= 0) return null
  const s = input.trim()
  const clamp = (i: number) => Math.max(0, Math.min(count - 1, i))
  if (!s) return clamp(current + dir)
  const rel = /^([+-])(\d+)$/.exec(s)
  if (rel) return clamp(current + (rel[1] === '+' ? 1 : -1) * Number(rel[2]))
  if (/^\d+$/.test(s)) return clamp(Number(s) - 1)
  return null
}

function lastAtOrBefore(positions: Array<number | null>, caret: number): number {
  let idx = -1
  positions.forEach((p, i) => {
    if (p !== null && p <= caret) idx = i
  })
  return idx
}

/**
 * Where Go To lands from the caret: the next or previous target, or the one
 * `input` names (a number, a +/- offset, a bookmark). Null when there is none
 * or the target needs a layout that is not there.
 */
export function goToPosition(
  view: EditorView,
  layout: PageLayout | null,
  target: GoToTarget,
  dir: 1 | -1,
  input = '',
): number | null {
  const caret = view.state.selection.from
  if (target === 'page') {
    if (!layout) return null
    const pages = goToPages(layout)
    const rectsOf = createLineRectsCache()
    const at = (i: number) => (pages[i] ? leadPosition(view, layout, pages[i].lead, rectsOf) : null)
    // a typed page number is a printed one, and the numbers only grow: one on a
    // footnote's extra sheet or a blank page goes to the page before it
    if (/^\d+$/.test(input.trim()))
      return at(Math.max(0, pages.filter((p) => p.number <= Number(input)).length - 1))
    const current = Math.max(
      0,
      lastAtOrBefore(
        pages.map((_, i) => at(i)),
        caret,
      ),
    )
    const idx = resolveGoToIndex(input, current, pages.length, dir)
    return idx === null ? null : at(idx)
  }
  let positions: Array<number | null>
  let current: number
  if (target === 'section') {
    if (!layout) return null
    positions = sectionPositions(view, layout)
    current = Math.max(0, lastAtOrBefore(positions, caret))
  } else if (target === 'line') {
    if (!layout) return null
    const total = lineCounts(layout).reduce((a, b) => a + b, 0)
    const line = resolveGoToIndex(input, lineIndexAtPos(view, layout, caret), total, dir)
    return line === null ? null : linePosition(view, layout, line + 1)
  } else {
    const items = listGoToItems(view.state.doc, target)
    positions = items.map((i) => i.pos)
    current = lastAtOrBefore(positions, caret)
    if (target === 'bookmark' && input) {
      const named = items.find((i) => i.label === input)
      return named ? named.pos : null
    }
  }
  const idx = resolveGoToIndex(input, current, positions.length, dir)
  return idx === null ? null : (positions[idx] ?? null)
}

/** place the caret at `pos` (nearest valid text position) and bring it on screen; a picture or other sealed object is selected whole */
export function jumpTo(view: EditorView, pos: number): void {
  const { state } = view
  const clamped = Math.max(0, Math.min(pos, state.doc.content.size))
  const $pos = state.doc.resolve(clamped)
  const at = $pos.nodeAfter
  const whole = at && at.isAtom && !at.isText && NodeSelection.isSelectable(at)
  const sel = whole ? NodeSelection.create(state.doc, clamped) : TextSelection.near($pos, 1)
  view.dispatch(state.tr.setSelection(sel).scrollIntoView())
  const el = whole ? view.nodeDOM(clamped) : null
  if (el instanceof HTMLElement) {
    el.scrollIntoView({ block: 'center' })
    return
  }
  // the line, not its paragraph: that one can run over several pages
  const scroller = view.dom.closest('.editor-scroll')
  if (!scroller) return
  const line = view.coordsAtPos(sel.from, 1)
  const box = scroller.getBoundingClientRect()
  scroller.scrollTop += (line.top + line.bottom - box.top - box.bottom) / 2
}

/** what Word's Browse Next / Previous steps through: pages until a Find or a Go To says otherwise */
export type BrowseObject = GoToTarget | 'find'

let browseObject: BrowseObject = 'page'

export const currentBrowseObject = (): BrowseObject => browseObject

export function setBrowseObject(next: BrowseObject): void {
  browseObject = next
}
