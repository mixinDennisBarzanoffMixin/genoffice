import { Extension } from '@tiptap/core'
import { Plugin } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'

/**
 * A click moves the browser's caret at once, but ProseMirror learns of it from `selectionchange`,
 * which a key already waiting overtakes (a busy main thread, or typing right away). The key would
 * then act on the selection from before the click: with a picture selected, typing replaced it.
 * So the browser's selection is read before a key is handled.
 */
export const PointerSelectionExtension = Extension.create({
  name: 'pointerSelection',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        props: {
          handleDOMEvents: {
            keydown: (view) => {
              // reading in the middle of an IME composition would break it
              if (!view.composing) readDomSelection(view)
              return false
            },
          },
        },
      }),
    ]
  },
})

/** ProseMirror's own read of the DOM selection, which its key handling only runs when one is scheduled. */
function readDomSelection(view: EditorView) {
  ;(view as unknown as { domObserver: { flush(): void } }).domObserver.flush()
}
