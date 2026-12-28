/** A document open as the App holds it, and what its saves leave in the file. */
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, expect } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../../src/renderer/editor/extensions'
import { loadFile, save, type FileActionContext } from '../../src/renderer/file-actions'
import { isDocDirty } from '../../src/renderer/doc-dirty'
import { pendingNumberingDirty } from '../../src/renderer/doc-state'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const dirs: string[] = []
afterAll(async () => {
  for (const dir of dirs) await rm(dir, { recursive: true, force: true })
})

export type State = Record<string, any>

/** The App's side of a file action: every setter stores what it is given, as React state does. */
export async function open(keepsBase: boolean, bytes: Uint8Array) {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-parity-'))
  dirs.push(dir)
  const path = join(dir, 'rich.docx')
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

export type Doc = Awaited<ReturnType<typeof open>>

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
export async function stored(path: string) {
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

export async function write(doc: Doc, label: string) {
  expect(isDocDirty(doc.ctx), `${label}: AutoSave sees the edit`).toBe(true)
  expect(await save(doc.ctx, false, true), `${label}: saved`).toBe(true)
  expect(isDocDirty(doc.ctx), `${label}: saved document reads as saved`).toBe(false)
  return stored(doc.path)
}
