import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { editorExtensions } from '../src/renderer/editor/extensions'

describe('a key that overtakes selectionchange after a click', () => {
  it('acts where the caret is, not on the block selected before', () => {
    const element = document.body.appendChild(document.createElement('div'))
    const editor = new Editor({
      element,
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          { type: 'docProtected', attrs: { blockType: 'image', label: 'Image' } },
          {
            type: 'docParagraph',
            attrs: { docxIndex: null },
            content: [{ type: 'text', text: 'words' }],
          },
        ],
      },
    })
    editor.view.focus()
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
    // the browser's caret has moved into the words; selectionchange has not run yet
    const words = editor.view.dom.querySelector('p')!
    const node = document.createTreeWalker(words, NodeFilter.SHOW_TEXT).nextNode()!
    window.getSelection()!.collapse(node, 2)

    editor.view.dom.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', bubbles: true }))

    expect(editor.state.selection).not.toBeInstanceOf(NodeSelection)
    expect(editor.state.selection.from).toBe(editor.state.doc.child(0).nodeSize + 3)
    editor.destroy()
    element.remove()
  })
})
