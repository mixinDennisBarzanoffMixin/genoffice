/**
 * What Word and other programs put on the clipboard: their lists become lists of
 * the document, a table keeps its lines, and a heading gets its level's style.
 */
import { Editor } from '@tiptap/core'
import { DOMParser as PmDOMParser, type Node as PmNode } from '@tiptap/pm/model'
import type { CustomNumberingLevel, StyleInfo, StyleUpsert } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { WORD_TABLE_BORDERS } from '../src/renderer/editor/new-table'
import { pasteFill } from '../src/renderer/editor/paste-fill'
import { wordLists } from '../src/renderer/editor/paste-word-lists'

const made: CustomNumberingLevel[][] = []
const defined: StyleUpsert[] = []
const styles = new Map<string, StyleInfo>([
  [
    'berschrift1',
    { styleId: 'berschrift1', name: 'heading 1', type: 'paragraph', headingLevel: 1 },
  ],
])
const open = (html: string) => {
  made.length = 0
  defined.length = 0
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content: [{ type: 'docParagraph' }] },
  })
  editor.registerPlugin(
    pasteFill({
      makeList: (levels) => String(40 + made.push(levels)),
      listOf: () => '7',
      styles: () => styles,
      defineStyle: (up) => defined.push(up),
    }),
  )
  const dom = new window.DOMParser().parseFromString(html, 'text/html')
  const doc = PmDOMParser.fromSchema(editor.schema).parse(dom.body)
  editor.view.dispatch(editor.state.tr.replaceWith(0, editor.state.doc.content.size, doc.content))
  return editor
}
const blocks = (doc: PmNode) => doc.children.filter((node) => node.textContent !== '')

const item = (list: string, label: string, text: string) =>
  `<p class=MsoListParagraph style='margin-left:36.0pt;text-indent:-18.0pt;mso-list:${list}'>` +
  `<![if !supportLists]><span><span style='mso-list:Ignore'>${label}<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp; </span></span></span><![endif]>` +
  `<span>${text}</span></p>`
const RULES = `<style><!--
@list l0 {mso-list-id:6;mso-list-type:hybrid;}
@list l0:level1 {mso-level-start-at:3;mso-level-tab-stop:none;text-indent:-18.0pt;}
@list l0:level2 {mso-level-number-format:alpha-lower;mso-level-text:"%2\\)";margin-left:90.0pt;text-indent:-9.0pt;}
@list l1:level1 {mso-level-number-format:bullet;mso-level-text:\\F0B7;font-family:Symbol;}
--></style>`

describe('wordLists', () => {
  it('makes a list of each of Word’s, with its own numbering and levels', () => {
    const editor = open(
      wordLists(
        RULES +
          item('l0 level1 lfo1', '3.', 'First') +
          item('l0 level2 lfo1', 'a)', 'Below') +
          item('l1 level1 lfo2', '·', 'Dot') +
          item('l0 level1 lfo3', '3.', 'Other'),
      ),
    )
    const seen = blocks(editor.state.doc).map((node) => [
      node.type.name,
      node.textContent,
      node.attrs.kind,
      node.attrs.ilvl,
      node.attrs.numId,
    ])
    expect(seen).toEqual([
      ['docListItem', 'First', 'ordered', 0, '41'],
      ['docListItem', 'Below', 'ordered', 1, '41'],
      ['docListItem', 'Dot', 'bullet', 0, '42'],
      ['docListItem', 'Other', 'ordered', 0, '43'],
    ])
    expect(made[0]![0]).toMatchObject({ numFmt: 'decimal', lvlText: '%1.', start: 3 })
    expect(made[0]![1]).toMatchObject({
      numFmt: 'lowerLetter',
      lvlText: '%2)',
      indentLeft: 1800,
      hanging: 180,
    })
    expect(made[1]![0]).toMatchObject({ numFmt: 'bullet', lvlText: '', font: 'Symbol' })
    editor.commands.undo()
    expect(blocks(editor.state.doc)).toEqual([])
    editor.destroy()
  })

  it('leaves a list the clipboard does not describe as it is', () => {
    const html = item('l7 level1 lfo1', '1.', 'Undescribed')
    expect(wordLists(html)).toBe(html)
    expect(wordLists(RULES + html)).toContain('mso-list:Ignore')
  })
})

it('does not fail on HTML that only looks like Word’s', () => {
  const rule = '<style>@list l0:level1 {mso-level-text:"\\FFFFFF%1";}</style>'
  const editor = open(
    wordLists(rule + item('l0 level1 lfo1', '1.', 'Odd sign')) +
      '<div class="doc-li" data-pasted-list="{broken">Foreign</div>',
  )
  expect(made[0]![0]).toMatchObject({ lvlText: '\ufffd%1' })
  expect(blocks(editor.state.doc).map((node) => node.textContent)).toEqual(['Odd sign', 'Foreign'])
  editor.destroy()
})

describe('pasted tables', () => {
  const table = (attrs: string, cell: string) => {
    const editor = open(`<table ${attrs}><tr><td ${cell}>x</td></tr></table>`)
    const node = blocks(editor.state.doc)[0]!
    editor.destroy()
    return { table: node.attrs.borders, cell: node.child(0).child(0).attrs.borders }
  }
  const none = { style: 'none' }

  it('keeps the lines its cells state, as thin as Word has them', () => {
    const seen = table(
      'border=1 style="border:none"',
      'style="border:solid windowtext 1.0pt;border-left:none;mso-border-alt:solid windowtext .5pt"',
    )
    const line = { style: 'single', szEighths: 4, color: 'auto' }
    expect(seen.cell).toEqual({ top: line, bottom: line, right: line })
    expect(seen.table).toMatchObject({ top: none, insideH: none })
  })

  it('has no lines when it says so, and the grid saving writes when it says nothing', () => {
    expect(table('border=0', '').table).toMatchObject({ top: none, insideV: none })
    expect(table('', '').table).toEqual(WORD_TABLE_BORDERS)
    expect(table('border=0', 'class=xl65').table).toEqual(WORD_TABLE_BORDERS)
  })

  it('keeps its lines when it is copied inside the document', () => {
    const first = open(
      '<table border=1><tr><td style="border:solid windowtext 1.0pt;mso-border-alt:solid windowtext .5pt">x</td><td>y</td></tr></table>',
    )
    const shown = first.view.dom.querySelector('table')!.outerHTML
    first.destroy()
    const again = open(shown)
    const copy = blocks(again.state.doc)[0]!
    again.destroy()
    const line = { style: 'single', szEighths: 4, color: 'auto' }
    expect(copy.attrs.borders).toMatchObject({ top: none, insideH: none })
    expect(copy.child(0).child(0).attrs.borders).toMatchObject({ top: line, right: line })
  })
})

describe('pasted headings', () => {
  it('get the document’s style, and a missing one Word’s', () => {
    const editor = open('<h1>One</h1><h2>Two</h2><h2>Three</h2>')
    expect(blocks(editor.state.doc).map((node) => node.attrs.styleId)).toEqual([
      'berschrift1',
      'Heading2',
      'Heading2',
    ])
    expect(defined.map((up) => up.styleId)).toEqual(['Heading2'])
    editor.destroy()
  })
})
