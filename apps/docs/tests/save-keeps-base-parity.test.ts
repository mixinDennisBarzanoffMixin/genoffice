/**
 * A browser host keeps the opened document as the base of every save (`keepsBase`), the desktop
 * reloads what it wrote. Both must store the same document: the same seeded edits run in each
 * mode, a save after every one, and every part of the two files is compared.
 */
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { applyPageNumType, applySectionSettings, applyTitlePg } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { loadFile, save, type FileActionContext } from '../src/renderer/file-actions'
import { isDocDirty } from '../src/renderer/doc-dirty'
import { pendingNumberingDirty } from '../src/renderer/doc-state'
import { executeTool } from '../src/renderer/ai/tools'
import { insertNoteRef } from '../src/renderer/ai/note-ops'
import {
  addCommentAt,
  deleteComment,
  editComment,
  replyToComment,
  resolveComment,
} from '../src/renderer/review-actions'
import { allocateListNumId, restartNumbering } from '../src/renderer/numbering-actions'
import { withHfEdit, withNewPartRefs } from '../src/renderer/hf-sections'
import { closeHistory } from '@tiptap/pm/history'
import {
  dropRemovedPendingSections,
  type GoneBreak,
  pendingSectionAt,
  settlePendingSections,
} from '../src/renderer/ai/pending-sections'
import { insertPictureAtSelection } from '../src/renderer/editor/insert-picture'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR4nGP4z8DwHwyBNBgAAEnICfdK1HHtAAAAAElFTkSuQmCC'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const p = (text: string, pPr = '', rPr = '') =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const cell = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`
const item = (text: string, numId: number) =>
  p(
    text,
    `<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`,
  )
const picture =
  '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
  '<pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>' +
  '</wp:inline></w:drawing></w:r></w:p>'
const note = (kind: 'footnote' | 'endnote', text: string) =>
  `<w:${kind}s ${W}><w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}>` +
  `<w:${kind} w:id="1">${p(text)}</w:${kind}></w:${kind}s>`

const BODY = [
  p('Report title', '<w:pStyle w:val="Heading1"/>'),
  p('Alpha paragraph with words.'),
  p('Bravo formatted.', '<w:jc w:val="center"/>', '<w:b/><w:color w:val="FF0000"/>'),
  '<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rIdL1"><w:r><w:t>the link</w:t></w:r></w:hyperlink></w:p>',
  item('First bullet', 1),
  item('First number', 2),
  item('Second number', 2),
  `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell('Cell one')}${cell('Cell two')}</w:tr></w:tbl>`,
  picture,
  '<w:p><w:r><w:t xml:space="preserve">Noted</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
  '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Commented words</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>',
  '<w:p><w:ins w:id="7" w:author="Other" w:date="2026-01-01T00:00:00Z"><w:r><w:t>Tracked insertion</w:t></w:r></w:ins></w:p>',
  p('Charlie closing.'),
].join('')

const source = (bare = false) =>
  buildDocx({
    bodyXml: BODY,
    withNumbering: true,
    ...(bare ? {} : { headerXml: p('Head line'), footerXml: p('Foot line') }),
    extraRels:
      '<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' +
      '<Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>' +
      '<Relationship Id="rIdC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' +
      '<Relationship Id="rIdN1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
    extraParts: [
      {
        path: 'word/comments.xml',
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
        // with the paragraph id a reply points to, as Word writes it
        xml: `<w:comments ${W} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:comment w:id="0" w:author="Other" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="0A0B0C0D"><w:r><w:t>Old remark</w:t></w:r></w:p></w:comment></w:comments>`,
      },
      {
        path: 'word/footnotes.xml',
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
        xml: note('footnote', 'Old note'),
      },
    ],
    binaryParts: [
      { path: 'word/media/image1.png', base64: PNG, extension: 'png', contentType: 'image/png' },
    ],
  })

const dirs: string[] = []
afterAll(async () => {
  for (const dir of dirs) await rm(dir, { recursive: true, force: true })
})

type State = Record<string, any>

/** The App's side of a file action: every setter stores what it is given, as React state does. */
async function open(keepsBase: boolean, bare = false) {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-parity-'))
  dirs.push(dir)
  const path = join(dir, 'rich.docx')
  const bytes = await source(bare)
  await writeFile(path, bytes)
  const dirtyRef = { current: false }
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    editorProps: { handleScrollToSelection: () => true },
    onUpdate: () => {
      dirtyRef.current = true
    },
  })
  const state: State = {
    editor,
    doc: null,
    dirtyRef,
    saveInFlightRef: { current: false },
    saveIncompleteRef: { current: false },
    writtenRef: { current: null },
    keepsBase,
    rerender: () => {},
    numIdFloorRef: { current: 0 },
    sectionsDirty: [],
    pgNumDirtySections: [],
  }
  const noop = () => {}
  const ctx = new Proxy(state, {
    get(target, prop: string) {
      if (prop === 'numberingDirty')
        return !!target.pendingNumbering && pendingNumberingDirty(target.pendingNumbering)
      if (prop in target) return target[prop]
      // what these set is not part of the App's file context
      if (/^set(Status|Recent|AiPanelKey|DocCss|DocLoading|ReadMode|LargeDocSpellOff)$/.test(prop))
        return noop
      if (/^set[A-Z]/.test(prop)) {
        const key = prop[3].toLowerCase() + prop.slice(4)
        return (value: unknown) => {
          target[key] = typeof value === 'function' ? value(target[key]) : value
        }
      }
      if (/^(on|end|bump|prompt)[A-Z]/.test(prop)) return noop
      return undefined
    },
  }) as unknown as FileActionContext & State
  window.desktop = new Proxy(
    {
      saveDocx: async (target: string, data: ArrayBuffer) => {
        await writeFile(target, new Uint8Array(data))
        return { ok: true }
      },
    } as State,
    { get: (target, prop: string) => target[prop] ?? (async () => undefined) },
  ) as unknown as typeof window.desktop
  const reopen = async () =>
    expect(
      await loadFile(ctx, {
        path,
        name: 'rich.docx',
        dataUrl: `data:application/octet-stream;base64,${(await readFile(path)).toString('base64')}`,
        hash: 'rich',
      } as never),
    ).toBe('ok')
  await reopen()
  return { editor, ctx, path, reopen }
}

type Doc = Awaited<ReturnType<typeof open>>

/** Position of `text` in the body. */
function at(editor: Editor, text: string) {
  let found = -1
  editor.state.doc.descendants((node, pos) => {
    if (found < 0 && node.isText && node.text!.includes(text))
      found = pos + node.text!.indexOf(text)
  })
  expect(found, `"${text}" is in the body`).toBeGreaterThanOrEqual(0)
  return found
}

const type = (doc: Doc, after: string, text: string) =>
  doc.editor.commands.insertContentAt(at(doc.editor, after) + after.length, { type: 'text', text })

const select = (doc: Doc, text: string) => {
  const from = at(doc.editor, text)
  doc.editor.commands.setTextSelection({ from, to: from + text.length })
}

async function tool(doc: Doc, name: string, input: State) {
  // the tools refuse block indexes until the document was read after the last edit
  await executeTool(
    doc.editor,
    { id: 'read', name: 'get_document_context', input: {} },
    { bullet: '1', ordered: '2' },
  )
  const result = await executeTool(
    doc.editor,
    { id: 'parity', name, input },
    { bullet: '1', ordered: '2' },
  )
  expect(result.isError, result.output).toBeFalsy()
}

const blockOf = (editor: Editor, text: string) =>
  editor.state.doc.resolve(at(editor, text)).index(0)

const hfState = (doc: Doc) => ({
  sections: doc.ctx.sections,
  edits: doc.ctx.sectionHfEdits,
  links: doc.ctx.hfLinks,
})

const header = (
  doc: Doc,
  kind: 'header' | 'footer',
  text: string,
  section = doc.ctx.sections.length - 1,
) => {
  const next = withHfEdit(hfState(doc), section, kind, 'default', {
    text,
    pageNumber: false,
    paras: [{ runs: [{ text }] }],
  } as never)
  expect(next).not.toBeNull()
  doc.ctx.sectionHfEdits = next!.edits
}

/** Each edit goes the way the App makes it; `body` ones are on the undo stack. */
const EDITS: Record<string, { body?: boolean; run: (doc: Doc, n: number) => unknown }> = {
  typing: { body: true, run: (doc, n) => type(doc, 'Alpha', ` typed${n}`) },
  bold: {
    body: true,
    run: (doc) => {
      select(doc, 'paragraph')
      doc.editor.commands.toggleMark('bold')
    },
  },
  heading: {
    body: true,
    run: (doc) =>
      tool(doc, 'apply_ops', {
        ops: [
          {
            op: 'setHeadingLevel',
            target: { blockIndexes: [blockOf(doc.editor, 'Charlie')] },
            level: 2,
          },
        ],
      }),
  },
  cell: { body: true, run: (doc, n) => type(doc, 'Cell one', ` filled${n}`) },
  insertBlocks: {
    body: true,
    run: (doc, n) =>
      tool(doc, 'insert_content', {
        afterBlockIndex: blockOf(doc.editor, 'Charlie'),
        html: `<p>Added ${n} <a href="https://example.org/${n}">new link ${n}</a></p><table><tr><td>t${n}a</td><td>t${n}b</td></tr></table>`,
      }),
  },
  list: {
    body: true,
    run: (doc, n) => {
      const numId = allocateListNumId(doc.ctx as never, 'ordered')
      const pos = doc.editor.state.doc.content.size
      doc.editor.commands.insertContentAt(pos, {
        type: 'docListItem',
        attrs: { numId, ilvl: 0, kind: 'ordered' },
        content: [{ type: 'text', text: `New list ${n}` }],
      })
    },
  },
  restart: {
    body: true,
    run: (doc) => {
      doc.editor.commands.setTextSelection(at(doc.editor, 'Second number'))
      restartNumbering(doc.ctx as never)
    },
  },
  addPicture: {
    body: true,
    run: (doc) => {
      doc.editor.commands.setTextSelection(at(doc.editor, 'Charlie'))
      insertPictureAtSelection(doc.editor, {
        dataUrl: `data:image/png;base64,${PNG}`,
        base64: PNG,
        mime: 'image/png',
        widthPx: 40,
        heightPx: 30,
        label: 'Picture',
      })
    },
  },
  deletePicture: {
    body: true,
    run: (doc) => {
      let found: { from: number; to: number } | null = null
      doc.editor.state.doc.descendants((node, pos) => {
        if (!found && (node.attrs.blockType === 'image' || node.type.name === 'docInlineImage'))
          found = { from: pos, to: pos + node.nodeSize }
      })
      if (found) doc.editor.commands.deleteRange(found)
    },
  },
  comment: {
    run: (doc, n) => {
      const from = at(doc.editor, 'Bravo')
      expect(
        addCommentAt(doc.ctx as never, { from, to: from + 5 }, `remark ${n}`, 'Me'),
      ).not.toBeNull()
    },
  },
  reply: {
    run: (doc, n) => replyToComment(doc.ctx as never, doc.ctx.comments[0].id, `reply ${n}`),
  },
  footnote: {
    run: (doc, n) => {
      const id = String(10 + n)
      doc.ctx.footnotes = [...doc.ctx.footnotes, { id, text: `Note ${n}` }]
      doc.ctx.notesDirty = true
      insertNoteRef(doc.editor, 'footnote', id, at(doc.editor, 'Charlie') + 7)
    },
  },
  editNote: {
    run: (doc, n) => {
      doc.ctx.footnotes = doc.ctx.footnotes.map((f) =>
        f.id === '1' ? { id: '1', text: `Changed note ${n}` } : f,
      )
      doc.ctx.notesDirty = true
    },
  },
  header: { run: (doc, n) => header(doc, 'header', `Head ${n}`) },
  footer: { run: (doc, n) => header(doc, 'footer', `Foot ${n}`) },
  // the strip of the first section: the one before the break, once there is a break
  headerBefore: { run: (doc, n) => header(doc, 'header', `Before ${n}`, 0) },
  tracked: {
    run: (doc, n) => {
      doc.editor.storage.trackChanges.enabled = true
      type(doc, 'Charlie', ` tracked${n}`)
      doc.editor.storage.trackChanges.enabled = false
    },
  },
  pageSetup: {
    run: (doc, n) => {
      doc.ctx.section = { ...doc.ctx.section!, marginLeft: 1000 + n }
      doc.ctx.sectionDirty = true
    },
  },
  pageColor: {
    run: (doc, n) => {
      doc.ctx.pageColor = n % 2 ? 'FFEECC' : 'CCEEFF'
      doc.ctx.pageColorDirty = true
    },
  },
  watermark: {
    run: (doc, n) => {
      doc.ctx.watermark = `DRAFT ${n}`
      doc.ctx.watermarkDirty = true
    },
  },
  fonts: {
    run: (doc, n) => {
      doc.ctx.defaultFonts = { font: n % 2 ? 'Arial' : 'Georgia' }
    },
  },
  style: {
    run: (doc, n) => {
      doc.ctx.styleUpserts = {
        ...doc.ctx.styleUpserts,
        Custom: { styleId: 'Custom', name: `Custom ${n}`, type: 'paragraph', rPr: { bold: true } },
      }
    },
  },
  properties: {
    run: (doc, n) => {
      doc.ctx.propertyChanges = { core: { title: `Title ${n}` } }
      doc.ctx.dirtyRef.current = true
    },
  },
  editComment: { run: (doc, n) => editComment(doc.ctx as never, '0', `Old remark ${n}`) },
  resolveComment: { run: (doc) => resolveComment(doc.ctx as never, '0', true) },
  deleteComment: {
    run: (doc, n) => {
      const from = at(doc.editor, 'closing')
      const id = addCommentAt(doc.ctx as never, { from, to: from + 7 }, `short lived ${n}`, 'Me')!
      deleteComment(doc.ctx as never, id)
    },
  },
  endnote: {
    run: (doc, n) => {
      const id = String(20 + n)
      doc.ctx.endnotes = [...doc.ctx.endnotes, { id, text: `End ${n}` }]
      doc.ctx.notesDirty = true
      insertNoteRef(doc.editor, 'endnote', id, at(doc.editor, 'Alpha') + 5)
    },
  },
  theme: {
    run: (doc, n) => {
      doc.ctx.themeFonts = { major: `Major ${n}`, minor: 'Georgia' }
      doc.ctx.themeFontsDirty = true
      doc.ctx.themeColors = { accent1: n % 2 ? '112233' : '445566', accent2: 'AA0000' }
      doc.ctx.themeColorsDirty = true
    },
  },
  protection: {
    run: (doc, n) => {
      doc.ctx.protection = { edit: n % 2 ? 'comments' : 'trackedChanges', enforced: false }
      doc.ctx.protectionDirty = true
      doc.ctx.writeProtection = { recommended: true }
      doc.ctx.writeProtectionDirty = true
    },
  },
  settings: {
    run: (doc, n) => {
      Object.assign(doc.ctx, {
        autoHyphenation: true,
        autoHyphenationDirty: true,
        hyphenationEdit: { caps: false, zoneTwips: 300 + n },
        defaultTabStopEdit: 500 + n,
        gutterAtTopEdit: true,
        mirrorMargins: true,
        mirrorMarginsDirty: true,
        hideGrammar: true,
        hideGrammarDirty: true,
        trackMovesEdit: false,
        strictKinsokuEdit: true,
        kinsokuCustomEdit: { lang: 'ja-JP', before: '!', after: '(' },
        drawingGridEdit: { horizontalSpacing: 180 + n },
        notePropsEdit: { footnote: { numFmt: 'lowerRoman' } },
      })
    },
  },
  pageNumbers: {
    run: (doc, n) => {
      doc.ctx.titlePg = true
      doc.ctx.titlePgDirty = true
      doc.ctx.evenOddHf = true
      doc.ctx.evenOddHfDirty = true
      doc.ctx.pgNumEdit = { fmt: 'lowerRoman', start: n + 1 }
    },
  },
  source: {
    run: (doc, n) => {
      doc.ctx.sources = [
        ...doc.ctx.sources,
        { tag: `Tag${n}`, type: 'Book', author: 'Someone', title: `Work ${n}`, year: '2026' },
      ]
      doc.ctx.sourcesDirty = true
    },
  },
  // what was put beside the body is taken away again
  removals: {
    run: (doc) => {
      for (const c of doc.ctx.comments as State[])
        if (c.id !== '0' && c.parentId !== '0') deleteComment(doc.ctx as never, c.id)
      Object.assign(doc.ctx, {
        watermark: null,
        watermarkDirty: true,
        pageColor: null,
        pageColorDirty: true,
        sources: [],
        sourcesDirty: true,
        protection: null,
        protectionDirty: true,
      })
    },
  },
  sectionBreak: {
    body: true,
    run: (doc) => {
      const index = blockOf(doc.editor, 'Bravo')
      // as the App's effectiveSectPrXml: the break copies the section as it stands, unsaved page setup included
      const base = doc.ctx.sections[0].sectPrXml
      const setup = doc.ctx.sectionDirty ? applySectionSettings(base, doc.ctx.section!) : base
      const titled = doc.ctx.titlePgDirty ? applyTitlePg(setup, doc.ctx.titlePg) : setup
      const pg = doc.ctx.pgNumEdit
      const sectPr = pg ? applyPageNumType(titled, pg.fmt, pg.start, pg.chapter) : titled
      let pos = 0
      for (let i = 0; i <= index; i++) pos += doc.editor.state.doc.child(i).nodeSize
      const shared = withNewPartRefs(hfState(doc), 0)
      const sec = pendingSectionAt(doc.editor.state.doc, shared, index, sectPr)
      doc.editor.commands.insertContentAt(pos, {
        type: 'docProtected',
        attrs: {
          blockType: 'passthrough',
          label: 'Section break paragraph',
          previewText: '',
          genXml: `<w:p><w:pPr>${sectPr}</w:pPr></w:p>`,
        },
      })
      doc.ctx.sections = [sec, shared, ...doc.ctx.sections.slice(1)]
    },
  },
}

// jsdom keeps every parsed document listening to its window, so each parse is slower than the last:
// a part is checked once
const wellFormed = new Set<string>()

/**
 * The parts of a file, without what a save is free to choose. Ignored, each a generated id or clock:
 * relationship ids (rId…) and the names of media and header/footer parts they point to, drawing ids
 * (wp:docPr / pic:cNvPr id), paragraph ids (w14:paraId, w14:textId, w:rsid…), revision and
 * bookmark ids, w:date stamps. Comment and list instance numbers are kept. Also ignored on a page
 * without a colour: settings.xml w:displayBackgroundShape, which a save that reloads leaves behind when
 * the colour is removed again and one from the opened base never writes.
 */
async function stored(path: string) {
  const zip = await JSZip.loadAsync(await readFile(path))
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? ''
  for (const name of Object.keys(zip.files).filter((n) => /\.(xml|rels)$/.test(n))) {
    const xml = await text(name)
    if (wellFormed.has(xml)) continue
    const parsed = new DOMParser().parseFromString(xml, 'application/xml')
    expect(parsed.getElementsByTagName('parsererror').length, `${name} is well-formed`).toBe(0)
    wellFormed.add(xml)
  }
  const targets = new Map<string, string>()
  for (const name of Object.keys(zip.files).filter((n) => n.endsWith('.rels'))) {
    for (const found of (await text(name)).matchAll(/<Relationship\b[^>]*>/g)) {
      const id = /\bId="([^"]+)"/.exec(found[0])![1]
      const target = /\bTarget="([^"]+)"/.exec(found[0])![1]
      const file = zip.file(`word/${target}`)
      targets.set(
        `${name}:${id}`,
        /media\//.test(target)
          ? `media:${await file!.async('base64')}`
          : /(header|footer)\d*\.xml$/.test(target)
            ? `part:${normal(await file!.async('string'))}`
            : target,
      )
    }
  }
  // every part has a content type, or Word asks to repair the file
  const types = await text('[Content_Types].xml')
  for (const name of Object.keys(zip.files).filter((n) => !zip.files[n].dir))
    expect(
      types.includes(`PartName="/${name}"`) ||
        types.includes(`Extension="${name.split('.').at(-1)}"`),
      `${name} has a content type`,
    ).toBe(true)
  const resolve = (name: string, xml: string) =>
    xml.replace(/r:(id|embed|link)="([^"]+)"/g, (_, attr, id) => {
      const rels = name.replace(/([^/]+)$/, '_rels/$1.rels')
      const target = targets.get(`${rels}:${id}`)
      expect(target, `${name} names ${id}, which is in ${rels}`).toBeDefined()
      return `r:${attr}="${target}"`
    })
  const parts: Record<string, string> = {}
  for (const name of Object.keys(zip.files).sort()) {
    if (
      zip.files[name].dir ||
      /\.rels$|media\/|(header|footer)\d*\.xml$|\[Content_Types\]/.test(name)
    )
      continue
    const part = normal(resolve(name, await text(name)))
    const plain =
      name === 'word/settings.xml' && !parts['word/document.xml'].includes('<w:background')
    parts[name] = plain ? part.replace('<w:displayBackgroundShape/>', '') : part
  }
  return parts
}

function normal(xml: string) {
  // comment paragraph ids are generated: numbered in the order they appear, so who replies to whom still shows
  const ids: string[] = []
  // a root declares the namespaces the writer had at hand; every part is parsed, so a used one is there
  return xml
    .replace(/^<\?xml[^>]*\?>\s*/, '')
    .replace(/ xmlns(:\w+)?="[^"]*"| mc:Ignorable="[^"]*"/g, '')
    .replace(/(w1[56]\w*:(?:paraId|paraIdParent|durableId))="([^"]*)"/g, (_, attr, id) => {
      if (!ids.includes(id)) ids.push(id)
      return `${attr}="${ids.indexOf(id)}"`
    })
    .replace(/ (w14:paraId|w14:textId|w:rsid\w*)="[^"]*"/g, '')
    .replace(/ w:date="[^"]*"/g, '')
    .replace(/<(wp:docPr|pic:cNvPr)([^>]*?) id="\d+"/g, '<$1$2')
    .replace(
      /<(w:ins|w:del|w:rPrChange|w:pPrChange|w:bookmarkStart|w:bookmarkEnd)\b([^>]*?) w:id="\d+"/g,
      '<$1$2',
    )
    .replace(/<dcterms:modified[^>]*>[^<]*<\/dcterms:modified>/g, '')
}

async function write(doc: Doc, label: string) {
  expect(isDocDirty(doc.ctx), `${label}: AutoSave sees the edit`).toBe(true)
  expect(await save(doc.ctx, false, true), `${label}: saved`).toBe(true)
  expect(isDocDirty(doc.ctx), `${label}: saved document reads as saved`).toBe(false)
  return stored(doc.path)
}

const withoutWatermarkStrips = (parts: Record<string, string>) => ({
  ...parts,
  'word/document.xml': parts['word/document.xml'].replace(
    /<w:headerReference w:type="(first|even)" r:id="part:(?:(?!<\/w:hdr>)[\s\S])*<\/w:hdr>\s*"\/>/g,
    (strip) => (strip.includes('textpath') ? '' : strip),
  ),
})

// A watermark on first and even pages needs headers there. Once it is removed, a save that reloads
// keeps them as blank strips, which one from the opened base never writes: they show the same.
const withoutBlankStrips = (parts: Record<string, string>) => ({
  ...parts,
  'word/document.xml': parts['word/document.xml'].replace(
    /<w:headerReference w:type="(first|even)" r:id="part:<w:hdr><w:p><w:pPr><w:jc w:val="center"\/><\/w:pPr><\/w:p><\/w:hdr>"\/>/g,
    '',
  ),
})

/** What opening the saved file shows, and what saving it again stores. */
async function read(doc: Doc) {
  await doc.reopen()
  const { ctx } = doc
  const parsed = ctx.doc!.parsed
  const shown = {
    body: doc.editor.getJSON(),
    comments: ctx.comments.map(({ paraId, ...rest }: State) => rest),
    footnotes: ctx.footnotes,
    endnotes: ctx.endnotes,
    sections: ctx.sections.map((s: State) => [
      s.settings,
      s.titlePg,
      s.pageNumberFmt,
      s.pageNumberStart,
    ]),
    header: parsed.headerText,
    footer: parsed.footerText,
    pageColor: ctx.pageColor,
    watermark: ctx.watermark,
    fonts: ctx.defaultFonts,
    styles: parsed.styles,
  }
  ctx.dirtyRef.current = true
  // ignored as above: relationship ids (a link keeps its href) and date stamps
  const plain = JSON.parse(
    JSON.stringify(shown, (key, value) => (key === 'rId' || key === 'date' ? undefined : value)),
  ) as typeof shown
  return { ...plain, saved: await write(doc, 'saved again') }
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

function order(seed: number) {
  const next = rng(seed)
  const names = [...Object.keys(EDITS), 'typing', 'header', 'comment', 'deletePicture']
  for (let i = names.length - 1; i > 0; i--) {
    const j = Math.floor(next() * (i + 1))
    ;[names[i], names[j]] = [names[j], names[i]]
  }
  return names
}

/** Runs the edits in one mode; returns the file after each save, and after a last reopen and save. */
async function run(seed: number, keepsBase: boolean) {
  const doc = await open(keepsBase)
  const names = order(seed)
  const files: Array<Record<string, string>> = []
  for (const [n, name] of names.entries()) {
    const label = `seed ${seed} ${keepsBase ? 'keeps' : 'reload'} #${n} ${name}`
    const before = doc.editor.state.doc
    await EDITS[name].run(doc, n)
    if (!isDocDirty(doc.ctx)) {
      expect(
        name === 'deletePicture' && doc.editor.state.doc.eq(before),
        `${label}: the edit is seen`,
      ).toBe(true)
      files.push(await stored(doc.path))
      continue
    }
    files.push(await write(doc, label))
    // undo and redo of what was just saved, each saved: back and forth again gives the same file
    if (keepsBase && EDITS[name].body && doc.editor.can().undo()) {
      const edited = doc.editor.state.doc
      const sections = doc.ctx.sections
      doc.editor.commands.undo()
      if (!doc.editor.state.doc.eq(edited)) {
        // as the App: a break taken back takes its section along, and redoing it brings it back
        const live = dropRemovedPendingSections(doc.editor.state.doc, sections)
        if (live) doc.ctx.sections = live.sections
        await write(doc, `${label} undone`)
        doc.editor.commands.redo()
        doc.ctx.sections = sections
        expect(await write(doc, `${label} redone`), `${label}: redo restores the file`).toEqual(
          files[n],
        )
      }
    }
  }
  return { doc, names, files }
}

describe('a save that keeps its base stores what a save that reloads stores', () => {
  for (const seed of [1, 2, 3, 4, 5, 6]) {
    it(`seed ${seed}`, async () => {
      const reload = await run(seed, false)
      const keeps = await run(seed, true)
      for (const [n, name] of keeps.names.entries()) {
        const label = `seed ${seed}: after #${n} ${name} (${keeps.names.slice(0, n)})`
        const until = keeps.names.slice(0, n + 1)
        // Not ignored but expected to differ: a watermark set before "different first / even pages"
        // is put on those new headers too with the base kept, the reloading save leaves them out.
        const spread =
          until.includes('watermark') && until.indexOf('watermark') < until.indexOf('pageNumbers')
        const removed =
          until.includes('removals') && until.indexOf('watermark') < until.indexOf('removals')
        const shown = removed ? withoutBlankStrips : (parts: Record<string, string>) => parts
        expect(
          shown(spread ? withoutWatermarkStrips(keeps.files[n]) : keeps.files[n]),
          label,
        ).toEqual(shown(reload.files[n]))
      }
      const reopened = await read(keeps.doc)
      const names = keeps.names
      const spread =
        names.includes('watermark') && names.indexOf('watermark') < names.indexOf('pageNumbers')
      const rewritten = await read(reload.doc)
      expect(
        {
          ...reopened,
          saved: withoutBlankStrips(
            spread ? withoutWatermarkStrips(reopened.saved) : reopened.saved,
          ),
        },
        `seed ${seed}: reopened`,
      ).toEqual({ ...rewritten, saved: withoutBlankStrips(rewritten.saved) })
      expect(reopened.comments.filter((c: State) => c.parentId === '0')).toHaveLength(1)
    }, 60_000)
  }

  // the break copies the base's section properties, which must name a header added since the open
  it('a header added and saved stays on both sides of a later section break', async () => {
    const files = []
    for (const keepsBase of [false, true]) {
      const doc = await open(keepsBase, true)
      await EDITS.header.run(doc, 1)
      await write(doc, 'header')
      await EDITS.sectionBreak.run(doc, 2)
      files.push(await write(doc, 'break'))
    }
    expect(files[1]).toEqual(files[0])
  }, 60_000)

  // typing over a break takes its section along; the undo brings it back with its header
  it('a saved break deleted, saved and undone keeps the header typed before it', async () => {
    const doc = await open(true)
    const settle = (gone: GoneBreak[]) => {
      const next = settlePendingSections(doc.editor.state.doc, doc.ctx.sections, gone)!
      doc.ctx.sections = next.sections
      return next.gone
    }
    doc.editor.commands.setTextSelection(at(doc.editor, 'closing'))
    // a break made and undone at the same place first: it is not the one that comes back later
    await EDITS.sectionBreak.run(doc, 0)
    doc.editor.commands.undo()
    const undone = settle([])
    doc.editor.view.dispatch(closeHistory(doc.editor.state.tr))
    await EDITS.sectionBreak.run(doc, 1)
    await write(doc, 'break')
    await EDITS.headerBefore.run(doc, 2)
    const headed = await write(doc, 'header')
    let pos = 0
    let index = 0
    for (; !doc.editor.state.doc.child(index).attrs.genXml?.includes('<w:sectPr'); index++)
      pos += doc.editor.state.doc.child(index).nodeSize
    // saves here take less than the history's grouping delay; a person is slower
    doc.editor.view.dispatch(closeHistory(doc.editor.state.tr))
    doc.editor.commands.deleteRange({
      from: pos,
      to: pos + doc.editor.state.doc.child(index).nodeSize,
    })
    const gone = settle(undone)
    await write(doc, 'break deleted')
    doc.editor.commands.undo()
    settle(gone)
    expect(await write(doc, 'break back')).toEqual(headed)
  }, 60_000)

  // the break ends on the block its own section ends on: the two stay apart all the same
  it.each([true, false])(
    'a header typed before a saved break is stored there (header there before: %s)',
    async (headed) => {
      const files = []
      for (const keepsBase of [false, true]) {
        const doc = await open(keepsBase, !headed)
        doc.editor.commands.setTextSelection(at(doc.editor, 'closing'))
        await EDITS.sectionBreak.run(doc, 1)
        await write(doc, 'break')
        await EDITS.headerBefore.run(doc, 2)
        files.push(await write(doc, 'header'))
      }
      expect(files[1]).toEqual(files[0])
    },
    60_000,
  )

  it('undo to the start gives the opened document back', async () => {
    const doc = await open(true)
    const opened = await (async () => {
      doc.ctx.dirtyRef.current = true
      return write(doc, 'opened')
    })()
    const json = doc.editor.getJSON()
    const body = [
      'typing',
      'bold',
      'cell',
      'insertBlocks',
      'addPicture',
      'deletePicture',
      'typing',
      'heading',
    ]
    for (const [n, name] of body.entries()) {
      await EDITS[name].run(doc, n)
      await write(doc, name)
    }
    while (doc.editor.can().undo()) doc.editor.commands.undo()
    expect(doc.editor.getJSON()).toEqual(json)
    expect(await write(doc, 'all undone')).toEqual(opened)
  }, 60_000)
})
