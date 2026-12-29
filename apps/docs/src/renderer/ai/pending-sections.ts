import type { Editor } from '@tiptap/core'
import type { Node as PmDocNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { sectionFromSectPr, type SectionInfo } from '@genoffice/docx-engine'
import { topBlockSections } from '../editor/section-endnotes'
import { markDocSeen } from './tools'

/**
 * Section owning a top-level block. Blocks are mapped by the docxIndex of the
 * nearest original block at or before them; a section-break paragraph inserted
 * this session (`pendingBreak`, its sectPr in a generated paragraph's genXml)
 * ends its section, so blocks after it belong to the following one, also the
 * second half of a paragraph split by Enter, which keeps the first half's docxIndex.
 */
export function sectionIndexAtBlock(
  pmDoc: PmDocNode,
  sections: SectionInfo[],
  topIndex: number,
): number {
  if (sections.length === 0) return 0
  const at = Math.min(topIndex, pmDoc.childCount - 1)
  // where a break sits among blocks of one docxIndex only the walk from the top tells
  if (sections.some((s) => s.pendingBreak))
    return topBlockSections(pmDoc, sections).sectionOf[at] ?? 0
  let docxIndex: number | null = null
  for (let i = at; i >= 0 && docxIndex === null; i--)
    docxIndex = (pmDoc.child(i).attrs?.docxIndex as number | null | undefined) ?? null
  const s = docxIndex === null ? 0 : sections.findIndex((sec) => docxIndex! <= sec.lastBlockIndex)
  return s >= 0 ? s : sections.length - 1
}

/**
 * A break after top-level block `index` can stay unsaved on the page when the
 * file tells the blocks on its two sides apart. Between the halves of a
 * paragraph split by Enter, or in front of a block made in this session, the
 * page still draws the next block in the section before the break.
 */
export function breakStandsBetweenFileBlocks(pmDoc: PmDocNode, index: number): boolean {
  const indexOf = (i: number) =>
    (pmDoc.maybeChild(i)?.attrs?.docxIndex as number | null | undefined) ?? null
  let before: number | null = null
  for (let i = Math.min(index, pmDoc.childCount - 1); i >= 0 && before === null; i--)
    before = indexOf(i)
  const after = indexOf(index + 1)
  return before !== null && after !== null && after > before
}

/**
 * Rewrite the sectPr of an unsaved section break in place (the generated
 * paragraph's genXml). Copies of one sectPr can sit in several break
 * paragraphs, so the paragraph is matched by the section it closes, not by
 * its XML alone. False when the paragraph is gone.
 */
export function patchPendingSectPr(
  editor: Editor,
  sections: SectionInfo[],
  index: number,
  nextXml: string,
  joined = false,
): boolean {
  const tr = editor.state.tr
  if (!rewritePendingGenXml(tr, sections, index, nextXml)) return false
  if (joined) tr.setMeta('appendedTransaction', tr)
  editor.view.dispatch(tr)
  markDocSeen(editor)
  return true
}

/** puts the rewrite into `tr`, which leaves every block where it was */
function rewritePendingGenXml(
  tr: Transaction,
  sections: SectionInfo[],
  index: number,
  nextXml: string,
): boolean {
  const sec = sections[index]
  if (!sec?.pendingBreak) return false
  const pmDoc = tr.doc
  let pos = 0
  for (let i = 0; i < pmDoc.childCount; i++) {
    const node = pmDoc.child(i)
    const genXml = node.attrs.genXml
    if (
      node.type.name === 'docProtected' &&
      typeof genXml === 'string' &&
      genXml.includes(sec.sectPrXml) &&
      sectionIndexAtBlock(pmDoc, sections, i) === index
    ) {
      tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        genXml: genXml.replace(sec.sectPrXml, nextXml),
      })
      return true
    }
    pos += node.nodeSize
  }
  return false
}

/** ids of sections behind unsaved breaks, clear of every block index */
let pendingIds = -1

/**
 * The document as a save writes it: each unsaved break's paragraph holds the sectPr `xmlOf`
 * gives its section. `json` is `pmDoc` as JSON.
 */
export function withPendingSectPrs<T extends { content?: T[]; attrs?: Record<string, unknown> }>(
  json: T,
  pmDoc: PmDocNode,
  sections: SectionInfo[],
  xmlOf: (sec: SectionInfo) => string,
): T {
  if (!sections.some((s) => s.pendingBreak)) return json
  const { sectionOf } = topBlockSections(pmDoc, sections)
  return {
    ...json,
    content: json.content?.map((node, i) => {
      const sec = sections[sectionOf[i] ?? 0]
      const genXml = node.attrs?.genXml
      if (!sec?.pendingBreak || typeof genXml !== 'string' || !genXml.includes(sec.sectPrXml))
        return node
      return {
        ...node,
        attrs: { ...node.attrs, genXml: genXml.replace(sec.sectPrXml, () => xmlOf(sec)) },
      }
    }),
  }
}

/**
 * A break inserted after a non-pending section's closing paragraph: the original
 * paragraph keeps its own sectPr above this one, so this break closes a new section
 * after `owner` with no original docxIndex blocks of its own.
 */
export function pendingClosingSection(
  owner: SectionInfo,
  sectPrXml: string,
  startType: SectionInfo['startType'],
): SectionInfo {
  return {
    ...owner,
    pendingBreak: true,
    pendingId: --pendingIds,
    keepsNextStart: true,
    sectPrXml,
    startType,
    firstBlockIndex: owner.lastBlockIndex + 1,
    lastBlockIndex: owner.lastBlockIndex,
  }
}

/**
 * Model section-break paragraphs already in `pmDoc` that `sections` does not list yet
 * (such as breaks carried in by Insert > File). Returns the updated section list and a
 * reindex function for dirty-section index lists, or null when every break is already listed.
 */
export function adoptCarriedBreaks(
  pmDoc: PmDocNode,
  sections: SectionInfo[],
  gutterAtTop?: boolean,
): { sections: SectionInfo[]; reindex: (list: number[]) => number[] } | null {
  if (sections.length === 0) return null
  const out = [...sections]
  const added: number[] = []
  const nextDocxAt: number[] = new Array(pmDoc.childCount).fill(Infinity)
  let upcoming = Infinity
  for (let i = pmDoc.childCount - 1; i >= 0; i--) {
    nextDocxAt[i] = upcoming
    const di = pmDoc.child(i).attrs?.docxIndex as number | null | undefined
    if (di !== null && di !== undefined) upcoming = di
  }
  let cur = 0
  let floor = 0
  let lastDocx = -1
  let afterClosed = false
  pmDoc.forEach((node, _offset, idx) => {
    const di = node.attrs?.docxIndex as number | null | undefined
    if (di !== null && di !== undefined) {
      lastDocx = di
      const s = out.findIndex((sec) => di <= sec.lastBlockIndex)
      cur = Math.max(s >= 0 ? s : Math.max(out.length - 1, 0), floor)
      afterClosed =
        cur < out.length - 1 && out[cur]?.lastBlockIndex === di && !out[cur]?.pendingBreak
      if (afterClosed) cur += 1
      return
    }
    const genXml = node.attrs?.genXml
    if (typeof genXml !== 'string' || !genXml.includes('<w:sectPr')) return
    const existing = out[cur]
    const nextDocx = nextDocxAt[idx] ?? Infinity
    const fits = (end: number) =>
      nextDocx > lastDocx ? lastDocx <= end && nextDocx > end : lastDocx === end
    if (
      existing?.pendingBreak &&
      genXml.includes(existing.sectPrXml) &&
      fits(existing.lastBlockIndex)
    ) {
      cur = Math.min(cur + 1, Math.max(out.length - 1, 0))
      floor = cur
      afterClosed = false
      return
    }
    const match = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/.exec(genXml)
    const owner = out[cur]
    if (!match || (!afterClosed && !owner)) return
    const end = afterClosed
      ? lastDocx
      : lastDocx >= owner!.firstBlockIndex
        ? lastDocx
        : owner!.firstBlockIndex - 1
    const first = afterClosed ? lastDocx + 1 : owner!.firstBlockIndex
    out.splice(cur, 0, {
      ...sectionFromSectPr(match[0], first, end, gutterAtTop),
      pendingBreak: true,
      pendingId: --pendingIds,
      keepsNextStart: true,
    })
    if (!afterClosed) out[cur + 1] = { ...owner!, firstBlockIndex: end + 1 }
    added.push(cur)
    cur += 1
    floor = cur
  })
  if (added.length === 0) return null
  return {
    sections: out,
    reindex: (list) => list.map((i) => added.reduce((j, at) => (j >= at ? j + 1 : j), i)),
  }
}

/**
 * The section a break inserted after top-level block `afterBlock` closes: it
 * owns the owner's blocks up to the break (by docxIndex), the owner keeps the
 * rest. Modelled until a save re-reads the file.
 */
export function pendingSectionAt(
  pmDoc: PmDocNode,
  owner: SectionInfo,
  afterBlock: number,
  sectPrXml: string,
): SectionInfo {
  let lastDocx: number | null = null
  for (let i = Math.min(afterBlock, pmDoc.childCount - 1); i >= 0; i--) {
    const di = pmDoc.child(i).attrs?.docxIndex as number | null | undefined
    if (di !== null && di !== undefined) {
      lastDocx = di
      break
    }
  }
  const { keepsNextStart: _keep, ...base } = owner
  return {
    ...base,
    pendingBreak: true,
    pendingId: --pendingIds,
    sectPrXml,
    lastBlockIndex: lastDocx ?? owner.firstBlockIndex - 1,
  }
}

/**
 * A Layout-tab edit on sections behind unsaved breaks: the save's dirty list
 * rewrites parsed break paragraphs only, so these are written into the
 * generated paragraphs now, in one step of the history. `joined`: the command
 * has edited the document already, and the two undo together. Returns the list
 * with the sectPr each now holds.
 */
export function rewritePendingSectPrs(
  editor: Editor,
  sections: SectionInfo[],
  xmlOf: (sec: SectionInfo, index: number) => string | null,
  joined = false,
): SectionInfo[] {
  const next = [...sections]
  const tr = editor.state.tr
  sections.forEach((sec, i) => {
    if (!sec.pendingBreak) return
    const xml = xmlOf(sec, i)
    if (xml && xml !== sec.sectPrXml && rewritePendingGenXml(tr, next, i, xml))
      next[i] = { ...sec, sectPrXml: xml }
  })
  if (!tr.docChanged) return next
  if (joined) tr.setMeta('appendedTransaction', tr)
  editor.view.dispatch(tr)
  return next
}

/**
 * The unsaved sections that still have a break paragraph. List and paragraphs stand in the same
 * order, so the two are aligned: as many sections as find a paragraph, then as many as find their
 * own sectPr in it (the model can trail a patch), then the older ones: a later break's section
 * has a lower id, and an undo takes the newer back.
 */
function paragraphsHeld(
  breaks: { after: number; before: number; xml: string }[],
  sections: SectionInfo[],
) {
  const none = { held: [] as SectionInfo[], own: 0, age: 0 }
  type Choice = typeof none
  const better = (a: Choice, b: Choice) =>
    (a.held.length - b.held.length || a.own - b.own || a.age - b.age) >= 0 ? a : b
  // `after[j]`: the best the later sections make of the paragraphs from `j` on
  const best = sections
    .filter((sec) => sec.pendingBreak)
    .reduceRight<Choice[]>(
      (after, sec) =>
        breaks.reduceRight<Choice[]>(
          (row, b, j) => {
            const skipped = better(after[j]!, row[0]!)
            const end = sec.lastBlockIndex
            // a break between the halves of a split paragraph has one docxIndex on both sides
            if (!(b.before > b.after ? b.after <= end && b.before > end : b.after === end))
              return [skipped, ...row]
            const rest = after[j + 1]!
            const taken = {
              held: [...rest.held, sec],
              own: rest.own + Number(b.xml.includes(sec.sectPrXml)),
              age: rest.age + (sec.pendingId ?? 0),
            }
            return [better(taken, skipped), ...row]
          },
          [none],
        ),
      Array<Choice>(breaks.length + 1).fill(none),
    )
  return new Set(best[0]!.held)
}

/**
 * The model without the unsaved sections whose break paragraph left the
 * document (undo, deletion); the next section takes their blocks back. Breaks
 * are counted by position, not by sectPr text: the model can trail a patch.
 * Null when every modelled break is still there.
 */
export function dropRemovedPendingSections(
  pmDoc: PmDocNode,
  sections: SectionInfo[],
): { sections: SectionInfo[]; dropped: number[] } | null {
  if (!sections.some((s) => s.pendingBreak)) return null
  const breaks: Array<{ after: number; before: number; xml: string }> = []
  let lastDocx = -1
  pmDoc.forEach((node) => {
    const di = node.attrs?.docxIndex as number | null | undefined
    if (di !== null && di !== undefined) {
      for (const b of breaks) if (b.before === Infinity) b.before = di
      lastDocx = di
      return
    }
    const genXml = node.attrs?.genXml
    if (typeof genXml === 'string' && genXml.includes('<w:sectPr'))
      breaks.push({ after: lastDocx, before: Infinity, xml: genXml })
  })
  const held = paragraphsHeld(breaks, sections)
  const out: SectionInfo[] = []
  const dropped: number[] = []
  let carry: Partial<Pick<SectionInfo, 'firstBlockIndex' | 'startType'>> | null = null
  sections.forEach((s, i) => {
    if (s.pendingBreak && !held.has(s)) {
      dropped.push(i)
      const next: Partial<Pick<SectionInfo, 'firstBlockIndex' | 'startType'>> = {}
      if (s.firstBlockIndex <= s.lastBlockIndex && carry?.firstBlockIndex === undefined)
        next.firstBlockIndex = s.firstBlockIndex
      if (!s.keepsNextStart && carry?.startType === undefined) next.startType = s.startType
      if (Object.keys(next).length > 0) carry = { ...carry, ...next }
      return
    }
    out.push(carry ? { ...s, ...carry } : s)
    carry = null
  })
  return dropped.length > 0 ? { sections: out, dropped } : null
}

/** a section whose break paragraph left the document, kept so that an undo lists it again */
export interface GoneBreak {
  index: number
  section: SectionInfo
  /** how the section after it started while the break was there */
  startType: SectionInfo['startType']
}

/** the list with each gone section whose break paragraph is back */
function withReturnedSections(pmDoc: PmDocNode, sections: SectionInfo[], gone: GoneBreak[]) {
  const holding: string[] = []
  pmDoc.forEach((node) => {
    if (typeof node.attrs.genXml === 'string') holding.push(node.attrs.genXml)
  })
  // of two that fit one place the one gone last is the one an undo brings back
  return gone
    .slice()
    .reverse()
    .sort((a, b) => a.index - b.index)
    .reduce<{ sections: SectionInfo[]; added: number[] }>(
      (out, { index, section, startType }) => {
        const list = out.sections
        const listed = list.filter((s) => s.pendingBreak && s.sectPrXml === section.sectPrXml)
        if (list.some((s) => s.pendingId === section.pendingId)) return out
        if (holding.filter((xml) => xml.includes(section.sectPrXml)).length <= listed.length)
          return out
        const at = Math.min(index, list.length - 1)
        const next = [
          ...list.slice(0, at),
          section,
          {
            ...list[at]!,
            firstBlockIndex: section.lastBlockIndex + 1,
            ...(section.keepsNextStart ? {} : { startType }),
          },
          ...list.slice(at + 1),
        ]
        // the paragraph has to stand where this section ends, and in its place among the breaks
        // hold its sectPr: another gone one can fit the spot
        const place = next.filter((s) => s.pendingBreak).indexOf(section)
        const own = holding.filter((xml) => xml.includes('<w:sectPr'))[place]
        if (!own?.includes(section.sectPrXml) || dropRemovedPendingSections(pmDoc, next)) return out
        return { sections: next, added: [...out.added, at] }
      },
      { sections, added: [] },
    )
}

/**
 * A section that takes another start type with the list change: the save writes it from the list,
 * which for the last section is the app's own `trailingStartType`.
 */
function startChanges(before: SectionInfo[], after: SectionInfo[]) {
  const started = new Map(before.map((s) => [s.pendingId ?? s.lastBlockIndex, s.startType]))
  const changed = after.flatMap((s, i) => {
    const was = started.get(s.pendingId ?? s.lastBlockIndex)
    return was !== undefined && was !== s.startType ? [i] : []
  })
  const last = after.length - 1
  return {
    dirtied: changed.filter((i) => i < last && !after[i]!.pendingBreak),
    trailingStartType: changed.includes(last) ? after[last]!.startType : undefined,
  }
}

/**
 * The section list as the document's break paragraphs have it: an unsaved break undone or
 * deleted takes its section along, and one that comes back brings it back. `reindex` carries
 * indexes into the old list over to the new one. Null when the list already fits.
 */
export function settlePendingSections(
  pmDoc: PmDocNode,
  sections: SectionInfo[],
  gone: GoneBreak[],
): {
  sections: SectionInfo[]
  gone: GoneBreak[]
  reindex: (d: number[]) => number[]
  dirtied: number[]
  trailingStartType: SectionInfo['startType'] | undefined
} | null {
  const live = dropRemovedPendingSections(pmDoc, sections)
  if (live) {
    const left = live.dropped.map((index) => ({
      index,
      section: sections[index]!,
      startType: sections[index + 1]?.startType ?? sections[index]!.startType,
    }))
    const kept = gone.filter((g) => !left.some((l) => l.section.pendingId === g.section.pendingId))
    return {
      sections: live.sections,
      ...startChanges(sections, live.sections),
      gone: [...kept, ...left],
      reindex: (d) =>
        d
          .filter((i) => !live.dropped.includes(i))
          .map((i) => i - live.dropped.filter((at) => at < i).length),
    }
  }
  const back = withReturnedSections(pmDoc, sections, gone)
  if (back.added.length === 0) return null
  return {
    sections: back.sections,
    ...startChanges(sections, back.sections),
    gone,
    reindex: (d) => d.map((i) => back.added.reduce((j, at) => (j >= at ? j + 1 : j), i)),
  }
}
