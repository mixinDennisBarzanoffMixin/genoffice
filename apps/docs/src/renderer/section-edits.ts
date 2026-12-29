/**
 * What the section commands do to the section list and the break paragraphs. App holds the
 * list in state and applies what these return.
 */
import type { Editor } from '@tiptap/core'
import {
  applyPageNumType,
  applySectionSettings,
  applySectionStartType,
  applyTitlePg,
  defaultSectPrXml,
  type PageNumberChapter,
  type SectionInfo,
  type SectionSettings,
} from '@genoffice/docx-engine'
import {
  patchPendingSectPr,
  pendingClosingSection,
  pendingSectionAt,
  rewritePendingSectPrs,
} from './ai/pending-sections'
import { patchSections, type PageSetupPatch } from './editor/page-setup-history'
import { withoutUnlinked } from './hf-sections'

type Sections = (prev: SectionInfo[]) => SectionInfo[]

const shifted = (from: number) => (list: number[]) => list.map((i) => (i >= from ? i + 1 : i))

/** what a save would write that the section's parsed sectPr does not hold yet */
export interface UnsavedSetup {
  sections: SectionInfo[]
  sectionsDirty: number[]
  pgNumDirtySections: number[]
  /** the last section's settings, which App holds apart from the list */
  section: SectionSettings | null
  sectionDirty: boolean
  titlePg: boolean
  titlePgDirty: boolean
  trailingStartType: SectionInfo['startType'] | null
  pgNumEdit: { fmt?: string; start?: number; chapter?: PageNumberChapter | null } | null
}

/**
 * A section's sectPr as save would write it now: unsaved Layout-tab / AI edits applied on top
 * of the parsed XML (a break copies this, not the stale file bytes).
 */
export function effectiveSectPrXml(setup: UnsavedSetup, idx: number): string | null {
  const sec = setup.sections[idx]
  if (!sec) return null
  if (sec.pendingBreak) return sec.sectPrXml
  const isLast = idx === setup.sections.length - 1
  // a body without a w:sectPr: the properties it is read with, so a break has something to copy
  let xml = sec.sectPrXml || defaultSectPrXml(sec.settings)
  if (isLast ? setup.sectionDirty : setup.sectionsDirty.includes(idx)) {
    xml = applySectionSettings(xml, (isLast && setup.section) || sec.settings)
    xml = applyTitlePg(xml, isLast ? setup.titlePg : sec.titlePg)
    if (!isLast) xml = applySectionStartType(xml, sec.startType)
  } else if (isLast && setup.titlePgDirty) {
    xml = applyTitlePg(xml, setup.titlePg)
  }
  if (isLast && setup.trailingStartType) xml = applySectionStartType(xml, setup.trailingStartType)
  if (isLast ? setup.pgNumEdit !== null : setup.pgNumDirtySections.includes(idx)) {
    const pg = isLast
      ? setup.pgNumEdit
      : {
          fmt: sec.pageNumberFmt,
          start: sec.pageNumberStart,
          chapter: sec.pageNumberChapter ?? null,
        }
    xml = applyPageNumType(xml, pg?.fmt, pg?.start, pg?.chapter)
  }
  return xml
}

export interface BreakInsert {
  type: SectionInfo['startType']
  /** the section list as it stands, which an AI turn holds fresher than the app */
  sections: SectionInfo[]
  /** the section the break goes into */
  target: number
  /** the top-level block the break follows; the caret's when absent */
  afterBlockIndex?: number
  /** the properties the new break paragraph takes */
  sectPr: string
  /** `sections[target]` with the header and footer parts made in this session named */
  shared: SectionInfo | undefined
  /** false: a ribbon break in a never-saved document, which the list takes on the first save */
  modelled: boolean
  /** the command has edited the document already, and the two undo together */
  joined?: boolean
  /** what else the new paragraph's sectPr takes when it closes the half after the caret */
  closed?: (sectPr: string) => string
}

/**
 * Puts the break paragraph into the document and says what becomes of the section state:
 * the list, the indexes marked dirty and the Link to Previous switches.
 */
export function insertBreakParagraph(editor: Editor, insert: BreakInsert) {
  const { type, sections, target, afterBlockIndex, sectPr, shared, modelled } = insert
  const closed = insert.closed ?? ((xml: string) => xml)
  const pmDoc = editor.state.doc
  const current = sections[target]
  const { $head } = editor.state.selection
  const breakAfter = afterBlockIndex ?? ($head.depth > 0 ? $head.index(0) : pmDoc.childCount - 1)
  // a paragraph that carries its section's break keeps it above the new one, so the new paragraph
  // closes a new section after `target` with no original docxIndex blocks of its own.
  const closing =
    target < sections.length - 1 &&
    !current?.pendingBreak &&
    pmDoc.maybeChild(breakAfter)?.attrs.docxIndex === current?.lastBlockIndex
  // an unsaved section's sectPr lives in its own break paragraph: write the
  // type there before the copy goes in (the copy carries the same XML)
  const pendingXml = current?.pendingBreak ? applySectionStartType(current.sectPrXml, type) : null
  const patched =
    !!pendingXml && patchPendingSectPr(editor, sections, target, pendingXml, insert.joined)
  let pos = $head.depth > 0 ? $head.after(1) : $head.pos
  if (afterBlockIndex !== undefined) {
    pos = 0
    for (let i = 0; i <= afterBlockIndex && i < pmDoc.childCount; i++)
      pos += pmDoc.child(i).nodeSize
  }
  const breakXml = closing ? closed(applySectionStartType(sectPr, type)) : sectPr
  const chain = editor.chain().focus()
  if (patched || insert.joined) chain.setMeta('appendedTransaction', editor.state.tr)
  chain
    .insertContentAt(pos, {
      type: 'docProtected',
      attrs: {
        blockType: 'passthrough',
        label: 'Section break paragraph',
        previewText: '',
        genXml: `<w:p><w:pPr>${breakXml}</w:pPr></w:p>`,
      },
    })
    .run()
  // modelled now, not when the save re-reads the file: a save that races
  // further edits skips the reload, and a whole-document page setup would
  // miss the section
  const created =
    current && modelled
      ? closing
        ? pendingClosingSection(shared!, breakXml, type)
        : pendingSectionAt(pmDoc, shared!, breakAfter, sectPr)
      : null
  // the section after the break is terminated by the "original current section sectPr",
  // whose w:type decides how the new section starts: always write the chosen type back
  // (including a nextPage reset, so a leftover continuous from the original section doesn't linger)
  const trailing = !pendingXml && (sections.length === 0 || target === sections.length - 1)
  const listed: Sections = (prev) => {
    const next = prev.map((s, i) => {
      if (i !== target || trailing || closing) return s
      return { ...s, startType: type, ...(pendingXml ? { sectPrXml: pendingXml } : {}) }
    })
    if (!created) return next
    const { headerRefs, footerRefs } = shared!
    next[target] = { ...next[target]!, headerRefs, footerRefs }
    if (closing) {
      next.splice(target + 1, 0, created)
      return next
    }
    next.splice(target, 0, created)
    if (next[target + 1]) {
      next[target + 1] = {
        ...next[target + 1]!,
        firstBlockIndex: created.lastBlockIndex + 1,
        startType: type,
      }
    }
    return next
  }
  return {
    created,
    /** the new paragraph closes a new section after `target` */
    closing,
    sections: listed,
    /** how the last section starts now; undefined: unchanged */
    trailingStartType: trailing ? type : undefined,
    /** the section whose parsed sectPr the save has to rewrite */
    dirtied: !pendingXml && !trailing && !closing ? target : undefined,
    /** carries dirty indexes over to the new list */
    reindex: created ? shifted(closing ? target + 1 : target) : null,
    links: (links: Record<string, boolean>) => (created ? withoutUnlinked(links, shared!) : links),
  }
}

/** Layout-tab settings per section; one behind an unsaved break has them written into its break paragraph */
export function settingsApplied(
  editor: Editor | null,
  sections: SectionInfo[],
  settingsOf: (s: SectionInfo, i: number) => SectionSettings | null,
): Sections {
  const patched = editor
    ? rewritePendingSectPrs(editor, sections, (s, i) => {
        const next = settingsOf(s, i)
        return next && applySectionSettings(s.sectPrXml, next)
      })
    : sections
  return (prev) =>
    prev.map((s, i) => {
      const next = settingsOf(s, i)
      return next ? { ...s, settings: next, sectPrXml: patched[i]?.sectPrXml ?? s.sectPrXml } : s
    })
}

/** how section `idx` starts; `dirtied` is the index the save has to rewrite from the list */
export function startTypeApplied(
  editor: Editor | null,
  sections: SectionInfo[],
  idx: number,
  type: SectionInfo['startType'],
) {
  const sec = sections[idx]
  // behind an unsaved break the type is written into the break's paragraph
  const sectPrXml = sec?.pendingBreak ? applySectionStartType(sec.sectPrXml, type) : null
  if (sectPrXml && editor) patchPendingSectPr(editor, sections, idx, sectPrXml)
  const last = sections.length <= 1 || idx === sections.length - 1
  return {
    sections: ((prev) =>
      prev.map((s, i) =>
        i === idx ? { ...s, startType: type, ...(sectPrXml ? { sectPrXml } : {}) } : s,
      )) as Sections,
    trailingStartType: !sectPrXml && last ? type : undefined,
    dirtied: !sectPrXml && !last ? idx : undefined,
  }
}

/**
 * Page setup "This point forward": a break at the caret, then `change` on everything after it.
 * `insert` puts the break in; `joined` says the document is edited already, `closed` is what a
 * paragraph closing the half after the caret takes, which the list then does not show.
 */
export function pointForwardApplied(
  editor: Editor | null,
  forward: {
    sections: SectionInfo[]
    /** the caret's section */
    at: number
    type: SectionInfo['startType']
    change: (s: SectionSettings) => SectionSettings
  },
  insert: (joined: boolean, closed: (sectPr: string) => string) => SectionInfo | null,
) {
  const { sections, at, type, change } = forward
  const changed = (s: SectionInfo, xml = s.sectPrXml) =>
    applySectionSettings(xml, change(s.settings))
  // a later section behind an unsaved break saves from its break paragraph: written there too
  const patched = editor
    ? rewritePendingSectPrs(editor, sections, (s, i) => (i > at ? changed(s) : null))
    : sections
  const behind = sections[at]
  let closing = false
  const made = insert(
    patched.some((s, i) => s !== sections[i]),
    (sectPr) => {
      closing = true
      return changed(behind!, sectPr)
    },
  )
  // the caret's section was behind an unsaved break: what follows the new one saves from
  // that break's paragraph
  const rewritten =
    made && editor && behind?.pendingBreak
      ? rewritePendingSectPrs(
          editor,
          [
            ...sections.slice(0, at),
            made,
            { ...behind, sectPrXml: applySectionStartType(behind.sectPrXml, type) },
            ...sections.slice(at + 1),
          ],
          (s, i) => (i === at + 1 ? changed(s) : null),
          true,
        )[at + 1]!.sectPrXml
      : null
  // the break's own section takes the caret's index (or at + 1 for a closing break), and everything after it changes
  const shift = made ? 1 : 0
  const from = closing ? at + 1 : at + shift
  const count = sections.length + shift
  return {
    made: !!made,
    closing,
    sections: ((prev) =>
      prev.map((s, i) =>
        i < from
          ? s
          : {
              ...s,
              settings: change(s.settings),
              sectPrXml:
                (i === from && rewritten) ||
                (i > from && patched[i - shift]?.sectPrXml) ||
                s.sectPrXml,
            },
      )) as Sections,
    /** the sections before the last that the save has to rewrite from the list */
    dirtied: Array.from({ length: count - 1 - from }, (_, k) => from + k).filter(
      (i) => !(closing && i === from),
    ),
  }
}

/** what an undo or redo of a page setup step does to the section list */
export function replayedSections(sections: SectionInfo[], patch: PageSetupPatch) {
  // a break made again puts its section back in the list: the patch counts with it in
  const made = patch.madeBreak?.index ?? -1
  const last = sections.length - (made >= 0 ? 0 : 1)
  // the list the patch counts in: with the break's section when it is made again
  const listed = made >= 0 ? patchSections(sections, patch) : sections
  // the last section and one behind an unsaved break are not written from the dirty list
  const dirtied = Object.keys(patch.sections ?? {})
    .map(Number)
    .filter((i) => i < last && !listed[i]?.pendingBreak)
  return {
    last,
    sections:
      patch.sections || made >= 0 ? (((prev) => patchSections(prev, patch)) as Sections) : null,
    reindex: made >= 0 ? shifted(made) : null,
    dirtied,
    numbered: dirtied.filter((i) => patch.sections?.[i]?.pgNum),
  }
}
