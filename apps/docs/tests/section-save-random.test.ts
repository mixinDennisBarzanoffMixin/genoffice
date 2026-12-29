/**
 * Random section and header/footer commands over documents a browser host saves from the opened
 * base. After every save the file, read by the real parser, shows what the editor shows.
 *
 * SECTION_SEEDS and SECTION_FROM run more or other seeds; a failure prints its seed and steps.
 */
import { readFile } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { closeHistory } from '@tiptap/pm/history'
import {
  docxRootNamespaces,
  parseDocx,
  readSectionSettings,
  readSections,
  type SectionInfo,
  type SectionSettings,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  adoptCarriedBreaks,
  type GoneBreak,
  sectionIndexAtBlock,
  settlePendingSections,
} from '../src/renderer/ai/pending-sections'
import { hfVariantsFromParsed, type HfView } from '../src/renderer/doc-state'
import { save } from '../src/renderer/file-actions'
import { isDocDirty } from '../src/renderer/doc-dirty'
import {
  pageSetupChange,
  type PageSetupPatch,
  type PageSetupState,
  recordPageSetupChange,
  replayedPageSetup,
} from '../src/renderer/editor/page-setup-history'
import {
  docStripsOf,
  type HfKind,
  hfLinked,
  type HfSectionState,
  resolveHf,
  sectionId,
  withHfEdit,
  withHfLink,
  withNewPartRefs,
} from '../src/renderer/hf-sections'
import { liveSections } from '../src/renderer/pagination-sections'
import {
  effectiveSectPrXml,
  type BreakInsert,
  insertBreakParagraph,
  pointForwardApplied,
  replayedSections,
  settingsApplied,
  startTypeApplied,
} from '../src/renderer/section-edits'
import { type Doc, open, stored } from './helpers/app-save'

const KINDS: HfKind[] = ['header', 'footer']
const VIEWS: HfView[] = ['default', 'first', 'even']
const STARTS: SectionInfo['startType'][] = ['nextPage', 'continuous', 'evenPage', 'oddPage']

const p = (text: string, sectPr = '') =>
  `<w:p>${sectPr ? `<w:pPr>${sectPr}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`
const PAGE =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

/** the header and footer parts `name` of a section, in the slots it has of its own */
function parts(name: string, views: HfView[]) {
  return KINDS.flatMap((kind) =>
    views.map((view) => {
      const [tag, type] = kind === 'header' ? ['hdr', 'header'] : ['ftr', 'footer']
      const id = `rId-${kind}-${view}-${name}`
      const file = `${kind}-${view}-${name}.xml`
      return {
        ref: `<w:${kind}Reference w:type="${view}" r:id="${id}"/>`,
        rel: `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${file}"/>`,
        part: {
          path: `word/${file}`,
          contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml`,
          xml: `<w:${tag} ${W}>${p(`${kind} ${view} ${name}`)}</w:${tag}>`,
        },
      }
    }),
  )
}

/** a document with one section per entry: the parts it names, none when it inherits */
function document(sections: ReturnType<typeof parts>[]) {
  const all = [...new Map(sections.flat().map((part) => [part.ref, part])).values()]
  const sectPr = (i: number) =>
    `<w:sectPr>${sections[i]!.map((part) => part.ref).join('')}${PAGE}<w:titlePg/></w:sectPr>`
  const body = sections.flatMap((_, i) => [
    p(`Section ${i} first words`),
    p(`Section ${i} more words`),
    p(`Section ${i} last words`, i < sections.length - 1 ? sectPr(i) : ''),
  ])
  return buildDocx({
    bodyXml: body.join(''),
    sectPrXml: sectPr(sections.length - 1),
    extraRels: all.map((part) => part.rel).join(''),
    extraParts: all.map((item) => item.part),
  })
}

const STARTING = {
  'one section': () => document([parts('A', ['default'])]),
  'one section without parts': () => document([[]]),
  'sections with their own parts': () =>
    document([parts('A', VIEWS), parts('B', ['default']), parts('C', ['default', 'first'])]),
  'sections sharing a part': () =>
    document([parts('A', ['default']), parts('A', ['default']), parts('B', VIEWS)]),
  'sections that inherit': () => document([parts('A', ['default', 'even']), [], []]),
}

/** mulberry32 */
function rng(seed: number) {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) | 0
    let t = Math.imul(a ^ (a >>> 15), 1 | a)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

type Strip = { text?: string; paras?: { runs: { text: string }[] }[] } | null
const words = (strip: Strip) =>
  strip?.paras?.map((para) => para.runs.map((run) => run.text).join('')).join('/') ??
  strip?.text ??
  ''

const strips = (state: HfSectionState, si: number) =>
  Object.fromEntries(
    KINDS.flatMap((kind) =>
      VIEWS.map((view) => [`${kind} ${view}`, words(resolveHf(state, si, kind, view).value)]),
    ),
  )

const page = (set: SectionSettings) => [
  set.pageWidth,
  set.pageHeight,
  set.marginLeft,
  set.headerDist,
]

/** The App's side of the section commands, around the functions the App calls. */
function app(doc: Doc) {
  const { ctx, editor } = doc
  let gone: { of: unknown; breaks: GoneBreak[] } = { of: null, breaks: [] }

  const present = () => {
    const out: { docxIndex: number }[] = []
    editor.state.doc.forEach((node) => {
      if (typeof node.attrs.docxIndex === 'number') out.push({ docxIndex: node.attrs.docxIndex })
    })
    return out
  }
  const listed = (): SectionInfo[] => liveSections(ctx.sections, present() as never)
  const hf = (sections = listed()): HfSectionState => ({
    sections,
    saved: ctx.sections,
    edits: ctx.sectionHfEdits,
    links: ctx.hfLinks,
    docStrips: docStripsOf(ctx.sections, {
      header: ctx.header,
      footer: ctx.footer,
      variants: ctx.hfVariants,
    }),
    parsed: ctx.doc!.parsed,
  })
  /** the last section's settings are held apart from the list */
  const settingsAt = (i: number): SectionSettings =>
    i === ctx.sections.length - 1 ? ctx.section! : ctx.sections[i]!.settings

  const settle = () => {
    if (gone.of !== ctx.doc!.parsed) gone = { of: ctx.doc!.parsed, breaks: [] }
    for (;;) {
      const next = settlePendingSections(editor.state.doc, ctx.sections, gone.breaks)
      if (!next) return
      gone.breaks = next.gone
      ctx.sections = next.sections
      ctx.sectionsDirty = next.reindex(ctx.sectionsDirty)
      next.dirtied.forEach(dirty)
      if (next.trailingStartType) ctx.trailingStartType = next.trailingStartType
      ctx.pgNumDirtySections = next.reindex(ctx.pgNumDirtySections)
    }
  }

  const dirty = (index: number) => {
    if (!ctx.sectionsDirty.includes(index)) ctx.sectionsDirty = [...ctx.sectionsDirty, index]
  }

  const replay = (patch: PageSetupPatch) => {
    const replayed = replayedSections(ctx.sections, patch)
    if (replayed.reindex) ctx.sectionsDirty = replayed.reindex(ctx.sectionsDirty)
    if (replayed.sections) ctx.sections = replayed.sections(ctx.sections)
    replayed.dirtied.forEach(dirty)
    if (patch.section) {
      ctx.section = { ...ctx.section!, ...patch.section }
      ctx.sectionDirty = true
    }
    if ('trailingStartType' in patch)
      ctx.trailingStartType =
        patch.trailingStartType ?? patch.sections?.[replayed.last]?.startType ?? null
  }
  editor.on('transaction', ({ transaction }) => {
    for (const patch of replayedPageSetup(transaction)) replay(patch)
  })

  const setup = (): PageSetupState => ({
    section: ctx.section,
    sections: ctx.sections,
    trailingStartType: ctx.trailingStartType,
    mirrorMargins: false,
    gutterAtTop: false,
    titlePg: true,
    evenOddHf: false,
    notes: { footnote: {}, endnote: {} },
    sectionNotes: ctx.sections.map(() => ({ footnote: {}, endnote: {} })),
    autoHyphenation: false,
    hyphenation: {} as never,
    pageColor: null,
    watermark: { text: null, style: null, picture: null, dirty: false },
    typography: {
      spacingControl: 'doNotCompress' as never,
      strictKinsoku: false,
      kinsokuCustom: null,
    },
  })
  /** a page setup command: what it changes becomes one undo step, as App's armed effect records it */
  const command = (run: () => number | undefined | void) => {
    editor.view.dispatch(closeHistory(editor.state.tr))
    const before = setup()
    const document = editor.state.doc
    const made = run()
    const change = pageSetupChange(before, setup(), made ?? -1)
    if (change) recordPageSetupChange(editor, change, editor.state.doc !== document)
  }

  /** caret at the end of a body paragraph */
  const caret = (pick: (n: number) => number) => {
    const ends: number[] = []
    editor.state.doc.forEach((node, offset) => {
      if (node.type.name !== 'docProtected' && node.isTextblock)
        ends.push(offset + node.nodeSize - 1)
    })
    if (ends.length === 0) return false
    editor.commands.setTextSelection(ends[pick(ends.length)]!)
    return true
  }

  /** a section the page shows, by its place in the list that holds it */
  const shown = (pick: (n: number) => number) => {
    const live = listed()
    const id = sectionId(live[pick(live.length)]!)
    return ctx.sections.findIndex((s: SectionInfo) => sectionId(s) === id)
  }

  /** a break the list does not show yet: the App saves at once, which reads it from the file */
  let unlisted = false
  const due = () => {
    const was = unlisted
    unlisted = false
    return was
  }
  /** margins of the sections above the last "This point forward" break, checked again after save */
  let above: { count: number; pages: ReturnType<typeof page>[] } | null = null
  const kept = () => {
    const check = above
    above = null
    return check
  }

  /** App's insertSectionBreak: the break at the caret, and what it does to the section state */
  const breakAtCaret = (
    type: SectionInfo['startType'],
    target: number,
    command?: Pick<BreakInsert, 'joined' | 'closed'>,
  ) => {
    const shared = withNewPartRefs(hf(ctx.sections), target)
    const sectPr = effectiveSectPrXml(
      {
        sections: ctx.sections,
        sectionsDirty: ctx.sectionsDirty,
        pgNumDirtySections: ctx.pgNumDirtySections,
        section: ctx.section,
        sectionDirty: ctx.sectionDirty,
        titlePg: true,
        titlePgDirty: false,
        trailingStartType: ctx.trailingStartType,
        pgNumEdit: null,
      },
      target,
    )!
    const inserted = insertBreakParagraph(editor, {
      type,
      sections: ctx.sections,
      target,
      sectPr,
      shared,
      modelled: true,
      ...command,
    })
    ctx.sections = inserted.sections(ctx.sections)
    ctx.hfLinks = inserted.links(ctx.hfLinks)
    if (inserted.trailingStartType !== undefined) ctx.trailingStartType = inserted.trailingStartType
    if (inserted.dirtied !== undefined) dirty(inserted.dirtied)
    if (inserted.reindex) ctx.sectionsDirty = inserted.reindex(ctx.sectionsDirty)
    return inserted.created
  }
  const caretSection = () =>
    sectionIndexAtBlock(editor.state.doc, ctx.sections, editor.state.selection.$head.index(0))

  const COMMANDS: Record<string, (pick: (n: number) => number, n: number) => string | null> = {
    insertBreak: (pick) => {
      if (!caret(pick)) return null
      const type = STARTS[pick(STARTS.length)]!
      const target = caretSection()
      command(() => {
        const created = breakAtCaret(type, target)
        return created && created.firstBlockIndex > created.lastBlockIndex ? target + 1 : target
      })
      return `insert a ${type} break in section ${target}`
    },
    pointForward: (pick) => {
      if (!caret(pick)) return null
      const type = STARTS[pick(STARTS.length)]!
      const at = caretSection()
      const live = listed().findIndex((s) => sectionId(s) === sectionId(ctx.sections[at]!))
      const pages = screen()
        .slice(0, live + 1)
        .map((s) => s.page)
      const marginLeft = 2000 + 100 * pick(9)
      const change = (s: SectionSettings) => ({ ...s, marginLeft })
      command(() => {
        const forward = pointForwardApplied(
          editor,
          { sections: ctx.sections, at, type, change },
          (joined, closed) => breakAtCaret(type, at, { joined, closed }),
        )
        ctx.sections = forward.sections(ctx.sections)
        forward.dirtied.forEach(dirty)
        ctx.section = change(ctx.section!)
        ctx.sectionDirty = true
        return forward.made ? at + (forward.closing ? 1 : 0) : undefined
      })
      expect(
        screen()
          .slice(0, live + 1)
          .map((s) => s.page),
        'sections above keep their margins',
      ).toEqual(pages)
      above = { count: live + 1, pages }
      return `margin ${marginLeft} from a ${type} break in section ${at} forward`
    },
    deleteBreak: (pick) => {
      const ends = new Set(
        ctx.sections
          .slice(0, -1)
          .flatMap((s: SectionInfo) => (s.pendingBreak ? [] : [s.lastBlockIndex])),
      )
      const breaks: { from: number; to: number }[] = []
      editor.state.doc.forEach((node, from) => {
        if (
          String(node.attrs.genXml).includes('<w:sectPr') ||
          ends.has(node.attrs.docxIndex as number)
        )
          breaks.push({ from, to: from + node.nodeSize })
      })
      if (breaks.length === 0) return null
      const at = pick(breaks.length)
      editor.view.dispatch(closeHistory(editor.state.tr))
      editor.commands.deleteRange(breaks[at]!)
      return `delete break ${at}`
    },
    typeParagraph: (pick, n) => {
      if (!caret(pick)) return null
      editor.view.dispatch(closeHistory(editor.state.tr))
      editor.chain().splitBlock().insertContent(`typed ${n}`).run()
      return 'type a paragraph'
    },
    undo: () => (editor.commands.undo() ? 'undo' : null),
    redo: () => (editor.commands.redo() ? 'redo' : null),
    editStrip: (pick, n) => {
      const state = hf()
      const si = pick(state.sections.length)
      const kind = KINDS[pick(2)]!
      const view = VIEWS[pick(3)]!
      const text = `edit ${n}`
      const { owner } = resolveHf(state, si, kind, view)
      const next = withHfEdit(
        state,
        si,
        kind,
        view,
        { text, pageNumber: false, paras: [{ runs: [{ text }] }] },
        owner,
      )
      if (!next) return null
      ctx.sectionHfEdits = next.edits
      return `type "${text}" in the ${view} ${kind} of section ${si}`
    },
    linkToPrevious: (pick) => {
      const state = hf()
      const si = pick(state.sections.length)
      const kind = KINDS[pick(2)]!
      const view = VIEWS[pick(3)]!
      const linked = hfLinked(state, si, kind, view)
      if (linked === null) return null
      const on = !linked
      const next = withHfLink(state, si, kind, view, on)
      if (!next) return null
      ctx.sectionHfEdits = next.edits
      ctx.hfLinks = next.links
      return `Link to Previous ${on ? 'on' : 'off'} for the ${view} ${kind} of section ${si}`
    },
    margins: (pick) => {
      const index = shown(pick)
      const next = {
        ...settingsAt(index),
        marginLeft: 1000 + 100 * pick(9),
        headerDist: 500 + pick(300),
      }
      command(() => {
        ctx.sections = settingsApplied(editor, ctx.sections, (_s, i) =>
          i === index ? next : null,
        )(ctx.sections)
        if (index === ctx.sections.length - 1) {
          ctx.section = next
          ctx.sectionDirty = true
        } else dirty(index)
      })
      return `set margins of section ${index}`
    },
    startType: (pick) => {
      const index = shown(pick)
      const type = STARTS[pick(STARTS.length)]!
      command(() => {
        const started = startTypeApplied(editor, ctx.sections, index, type)
        ctx.sections = started.sections(ctx.sections)
        if (started.trailingStartType !== undefined)
          ctx.trailingStartType = started.trailingStartType
        if (started.dirtied !== undefined) dirty(started.dirtied)
      })
      return `start section ${index} as ${type}`
    },
  }

  /** what the editor shows of every section */
  const screen = () => {
    const state = hf()
    return state.sections.map((s, i) => {
      const index = ctx.sections.findIndex((o: SectionInfo) => sectionId(o) === sectionId(s))
      const last = index === ctx.sections.length - 1
      return {
        ...strips(state, i),
        page: page(settingsAt(index)),
        start: (last ? ctx.trailingStartType : null) ?? s.startType ?? 'nextPage',
      }
    })
  }

  return { COMMANDS, settle, screen, due, kept }
}

/** what the saved file shows of every section, read as opening it would */
async function file(path: string) {
  const bytes = await readFile(path)
  const parsed = await parseDocx(bytes)
  const sections = readSections(parsed)
  const strip = (text?: string | null, paras?: unknown) =>
    text || paras ? ({ text: text ?? '', paras } as never) : null
  const state: HfSectionState = {
    sections,
    edits: {},
    links: {},
    docStrips: {
      header: strip(parsed.headerText, parsed.headerParas),
      footer: strip(parsed.footerText, parsed.footerParas),
      variants: hfVariantsFromParsed(parsed),
    },
    parsed,
  }
  return sections.map((s, i) => ({
    ...strips(state, i),
    page: page(i === sections.length - 1 ? readSectionSettings(parsed) : s.settings),
    start: s.startType ?? 'nextPage',
  }))
}

/** every header and footer reference leads to a part the package has */
async function references(path: string) {
  const zip = await JSZip.loadAsync(await readFile(path))
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? ''
  const xml = await text('word/document.xml')
  const rels = await text('word/_rels/document.xml.rels')
  const placeholders = (await Promise.all(Object.keys(zip.files).map(text))).filter((part) =>
    part.includes('aidocs-new-hf-'),
  )
  expect(placeholders, 'no placeholder reference is stored').toEqual([])
  for (const [, id] of xml.matchAll(/<w:(?:header|footer)Reference\b[^>]*r:id="([^"]+)"/g)) {
    const rel = new RegExp(`<Relationship\\b[^>]*Id="${id}"[^>]*>`).exec(rels)?.[0]
    const target = /Target="\/?(?:word\/)?([^"]+)"/.exec(rel ?? '')?.[1]
    expect(zip.file(`word/${target}`), `${id} names a part`).not.toBeNull()
  }
}

async function session(seed: number, steps: string[]) {
  const next = rng(seed)
  const pick = (n: number) => Math.floor(next() * n)
  const names = Object.keys(STARTING) as (keyof typeof STARTING)[]
  const start = names[seed % names.length]!
  steps.push(`open ${start}`)
  const doc = await open(true, await STARTING[start]())
  const { COMMANDS, settle, screen, due, kept } = app(doc)
  const commands = Object.keys(COMMANDS)

  const check = async () => {
    const margins = kept()
    // the App saves a document it reads as changed
    if (isDocDirty(doc.ctx)) expect(await save(doc.ctx, false, true), 'saved').toBe(true)
    settle()
    steps.push('save')
    await references(doc.path)
    const saved = await file(doc.path)
    expect(saved, 'the file shows what the editor shows').toEqual(screen())
    if (margins)
      expect(
        saved.slice(0, margins.count).map((s) => s.page),
        'saved sections above keep their margins',
      ).toEqual(margins.pages)
    const first = await stored(doc.path)
    doc.ctx.dirtyRef.current = true
    expect(await save(doc.ctx, false, true), 'saved again').toBe(true)
    expect(await stored(doc.path), 'saving again changes nothing').toEqual(first)
  }

  for (let n = 0; n < 24; n++) {
    const name = commands[pick(commands.length)]!
    if (name !== 'pointForward') kept()
    const done = COMMANDS[name]!(pick, n)
    if (done === null) continue
    steps.push(done)
    settle()
    const chance = pick(3) === 0
    if (due() || chance || process.env.SECTION_EVERY) await check()
  }
  await check()
  doc.editor.destroy()
}

const FROM = Number(process.env.SECTION_FROM ?? 1)
const SEEDS = Array.from({ length: Number(process.env.SECTION_SEEDS ?? 60) }, (_, i) => FROM + i)

describe('a file saved after section and header commands shows what the editor shows', () => {
  it.each(SEEDS)(
    'seed %i',
    async (seed) => {
      const steps: string[] = []
      await session(seed, steps).catch((error: Error) => {
        error.message = `seed ${seed}\n  ${steps.join('\n  ')}\n${error.message}`
        throw error
      })
    },
    30_000,
  )

  it('keeps undo across closing breaks (including two in a row) and preserves the next section startType', async () => {
    const s0 = `<w:sectPr>${PAGE}</w:sectPr>`
    const s1 = `<w:sectPr><w:type w:val="evenPage"/>${PAGE}</w:sectPr>`
    const bytes = await buildDocx({
      bodyXml: p('Section zero lead') + p('Section zero end', s0) + p('Section one'),
      sectPrXml: s1,
    })
    const doc = await open(true, bytes)
    const { ctx, editor } = doc
    const base = ctx.doc!.parsed
    const { settle } = app(doc)

    // Edit before the break
    editor.view.dispatch(closeHistory(editor.state.tr))
    editor.commands.insertContentAt(18, ' edited')
    expect(await save(ctx, false, true)).toBe(true)
    expect(ctx.doc!.parsed, 'base kept after edit').toBe(base)

    // Insert two closing breaks in a row at the very end of section 0
    for (const type of ['continuous', 'oddPage'] as const) {
      editor.view.dispatch(closeHistory(editor.state.tr))
      let endPos = -1
      editor.state.doc.forEach((node, offset) => {
        if (node.attrs.docxIndex === 1) endPos = offset + node.nodeSize - 1
      })
      editor.commands.setTextSelection(endPos)
      const inserted = insertBreakParagraph(editor, {
        type,
        sections: ctx.sections,
        target: 0,
        sectPr: effectiveSectPrXml(
          {
            sections: ctx.sections,
            sectionsDirty: ctx.sectionsDirty,
            pgNumDirtySections: ctx.pgNumDirtySections,
            section: ctx.section,
            sectionDirty: ctx.sectionDirty,
            titlePg: false,
            titlePgDirty: false,
            trailingStartType: ctx.trailingStartType,
            pgNumEdit: null,
          },
          0,
        )!,
        shared: withNewPartRefs(
          { sections: ctx.sections, edits: ctx.sectionHfEdits, links: ctx.hfLinks },
          0,
        ),
        modelled: true,
      })
      ctx.sections = inserted.sections(ctx.sections)
      if (inserted.reindex) ctx.sectionsDirty = inserted.reindex(ctx.sectionsDirty)
      settle()
      expect(await save(ctx, false, true)).toBe(true)
      expect(ctx.doc!.parsed, 'base kept after closing break').toBe(base)
    }
    expect((await file(doc.path)).map((s) => s.start)).toEqual([
      'nextPage',
      'oddPage',
      'continuous',
      'evenPage',
    ])

    // Undo both closing breaks and the earlier edit, step by step
    expect(editor.commands.undo()).toBe(true)
    settle()
    expect(await save(ctx, false, true)).toBe(true)
    expect((await file(doc.path)).map((s) => s.start)).toEqual([
      'nextPage',
      'continuous',
      'evenPage',
    ])

    expect(editor.commands.undo()).toBe(true)
    settle()
    expect(await save(ctx, false, true)).toBe(true)
    expect((await file(doc.path)).map((s) => s.start)).toEqual(['nextPage', 'evenPage'])

    expect(editor.commands.undo()).toBe(true)
    settle()
    expect(await save(ctx, false, true)).toBe(true)
    expect(editor.state.doc.textContent).not.toContain('edited')
    expect(
      (await parseDocx(await readFile(doc.path))).blocks
        .flatMap((b) => b.runs?.map((r) => r.text) ?? [])
        .join(' '),
    ).not.toContain('edited')

    // Redo all three steps
    expect(editor.commands.redo()).toBe(true)
    expect(editor.commands.redo()).toBe(true)
    expect(editor.commands.redo()).toBe(true)
    settle()
    expect(await save(ctx, false, true)).toBe(true)
    expect((await file(doc.path)).map((s) => s.start)).toEqual([
      'nextPage',
      'oddPage',
      'continuous',
      'evenPage',
    ])
    doc.editor.destroy()
  })

  it('keeps undo across Insert > File bringing multiple section breaks', async () => {
    class FakeDT {
      private data = new Map<string, string>()
      setData(t: string, v: string) {
        this.data.set(t, v)
      }
      getData(t: string) {
        return this.data.get(t) ?? ''
      }
      get types() {
        return [...this.data.keys()]
      }
    }
    class FakeCE extends Event {
      clipboardData: FakeDT | null
      constructor(t: string, init?: { clipboardData?: FakeDT }) {
        super(t)
        this.clipboardData = init?.clipboardData ?? null
      }
    }
    const g = globalThis as Record<string, unknown>
    g.DataTransfer ??= FakeDT
    g.ClipboardEvent ??= FakeCE
    const { insertFileBody } = await import('../src/renderer/editor/insert-file')

    const s0 = `<w:sectPr>${PAGE}</w:sectPr>`
    const s1 = `<w:sectPr><w:type w:val="oddPage"/>${PAGE}</w:sectPr>`
    const hostBytes = await buildDocx({
      bodyXml: p('Host lead') + p('Host end', s0) + p('Host second'),
      sectPrXml: s1,
    })
    const landscape =
      '<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' +
      '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="708" w:footer="708" w:gutter="0"/>' +
      '</w:sectPr></w:pPr></w:p>'
    const otherBytes = await buildDocx({
      bodyXml: p('Carried one') + landscape + p('Carried two') + landscape + p('Carried three'),
    })
    const other = {
      parsed: await parseDocx(otherBytes),
      namespaces: await docxRootNamespaces(otherBytes),
    }

    const doc = await open(true, hostBytes)
    const { ctx, editor } = doc
    const base = ctx.doc!.parsed
    const { settle } = app(doc)

    // Edit before Insert > File
    editor.view.dispatch(closeHistory(editor.state.tr))
    editor.commands.insertContentAt(10, ' typed')
    expect(await save(ctx, false, true)).toBe(true)
    expect(ctx.doc!.parsed, 'base kept after edit').toBe(base)

    // Insert file with two landscape section breaks
    editor.view.dispatch(closeHistory(editor.state.tr))
    editor.commands.setTextSelection(16)
    const count = { count: 0 }
    expect(insertFileBody(editor, { ...other, sections: count })).toBe(0)
    expect(count.count).toBe(2)
    const adopted = adoptCarriedBreaks(editor.state.doc, ctx.sections, false)
    expect(adopted).not.toBeNull()
    ctx.sections = adopted!.sections
    ctx.sectionsDirty = adopted!.reindex(ctx.sectionsDirty)
    settle()

    expect(await save(ctx, false, true)).toBe(true)
    expect(ctx.doc!.parsed, 'base kept after Insert > File with breaks').toBe(base)
    const afterInsert = await file(doc.path)
    expect(afterInsert).toHaveLength(4)
    expect(afterInsert[0]!.page[0]).toBe(16838)
    expect(afterInsert[1]!.page[0]).toBe(16838)

    // Undo Insert > File, then undo earlier edit
    expect(editor.commands.undo()).toBe(true)
    settle()
    expect(await save(ctx, false, true)).toBe(true)
    expect((await file(doc.path)).map((s) => s.start)).toEqual(['nextPage', 'oddPage'])
    expect(editor.state.doc.textContent).not.toContain('Carried')

    expect(editor.commands.undo()).toBe(true)
    settle()
    expect(await save(ctx, false, true)).toBe(true)
    expect(editor.state.doc.textContent).not.toContain('typed')

    // Redo both
    expect(editor.commands.redo()).toBe(true)
    expect(editor.commands.redo()).toBe(true)
    settle()
    expect(await save(ctx, false, true)).toBe(true)
    const afterRedo = await file(doc.path)
    expect(afterRedo).toHaveLength(4)
    expect(afterRedo[0]!.page[0]).toBe(16838)
    expect(afterRedo[1]!.page[0]).toBe(16838)
    doc.editor.destroy()
  })
})
