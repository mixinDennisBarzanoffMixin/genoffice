/**
 * Excel's rule for the function list under a formula: only Tab, a click or a
 * picked entry takes a suggestion; typing on never does. Univer computes the
 * list after a 300 ms pause, leaves it open while the typing goes on and takes
 * the first entry on Enter. So `=LET(q,B2,q`, a short pause, `+B3)` and Enter
 * stored `=LET(q,B2,QUOTIENT(+B3)`: the list made for `q` replaced it.
 *
 * The list offers no hook of its own, only the shortcuts it registers while it
 * is open, so their preconditions are set here: a list takes no key once the
 * text differs from the one it was made for, and Enter takes an entry only
 * after the arrows chose it. A stale list is also closed, so that it cannot be
 * clicked.
 *
 * Univer also keeps the highlight's place from the list before and drops it
 * when the mouse leaves, so Tab took another entry or none at all: a new list
 * starts at its first entry, and the mouse leaving keeps the entry it was on.
 *
 * And it places the caret after a taken entry on a 30 ms timer: keys typed
 * before it, or a timer a busy page runs late, went into the wrong place
 * (`SUBBTOTAL2:B3)(`). The caret is placed here, with the entry.
 */
import { ICommandService, type IDisposable } from '@univerjs/core'
import { RichTextEditingMutation } from '@univerjs/docs'
import { IEditorService, ReplaceTextRunsCommand } from '@univerjs/docs-ui'
import { IShortcutService, KeyCode } from '@univerjs/ui'

import type { UniverRuntime } from './univer-state'

/** What the text rewrite of a taken entry is told: the new text, and where the caret goes in it. */
type ReplaceTextRuns = {
  unitId: string
  body: { dataStream: string }
  textRanges?: { startOffset: number; endOffset: number; collapsed: boolean }[]
}

/** The id of the list's shortcuts: this prefix, then its editor's unit id. */
const SEARCH = 'sheet.formula-embedding-editor.search_function.'
/** The most entries Univer's list has. */
const ENTRIES = 10
const LIST = 'ul[data-u-comp="sheets-formula-editor"]'

export function installFormulaSuggestFix(runtime: UniverRuntime): IDisposable {
  const injector = runtime.univer.__getInjector()
  const shortcuts = injector.get(IShortcutService)
  const commands = injector.get(ICommandService)
  const editors = injector.get(IEditorService)
  const register = shortcuts.registerShortcut
  let picked = false
  // The editor the open list belongs to.
  let owner = ''

  // The entry being taken: its editor, and the caret and text length before it.
  let taking: { id: string; caret: number; length: number } | undefined

  // Univer takes an entry in one call: it reads the caret to time its own placing of it, then rewrites the
  // text. That read is answered with no caret, so there is no timer, and the rewrite itself carries the caret.
  const take = (id: string) => {
    const editor = editors.getEditor(id)
    const caret = editor?.getSelectionRanges()[0]
    const body = editor?.getDocumentData().body
    if (!editor || !caret || !body) return
    // The text ends with a paragraph and a section mark, which the rewrite leaves out.
    taking = { id, caret: caret.startOffset, length: body.dataStream.length - 2 }
    const restore = () => Reflect.deleteProperty(editor, 'getSelectionRanges')
    Object.assign(editor, {
      getSelectionRanges: () => {
        restore()
        return []
      },
    })
    setTimeout(() => {
      restore()
      taking = undefined
    })
  }
  const keys = commands.beforeCommandExecuted((command) => {
    if (command.id === ReplaceTextRunsCommand.id && taking) {
      const params = command.params as ReplaceTextRuns
      if (params.unitId !== taking.id) return
      const offset = taking.caret + params.body.dataStream.length - taking.length
      params.textRanges = [{ startOffset: offset, endOffset: offset, collapsed: true }]
      taking = undefined
      return
    }
    if (!command.id.startsWith(SEARCH)) return
    const key = (command.params as { keyCode: KeyCode }).keyCode
    if (key === KeyCode.TAB || key === KeyCode.ENTER) take(command.id.slice(SEARCH.length))
  })
  // Both before React, which listens below the document.
  const click = (event: MouseEvent) => {
    if ((event.target as Element).closest(`${LIST} li`)) take(owner)
  }
  // From an entry to anything but an entry, the list's own padding and scrollbar included.
  const leave = (event: MouseEvent) => {
    const entry = (node: EventTarget | null) => (node as Element | null)?.closest(`${LIST} li`)
    if (entry(event.target) && !entry(event.relatedTarget)) event.stopPropagation()
  }
  document.addEventListener('click', click, true)
  document.addEventListener('mouseout', leave, true)

  shortcuts.registerShortcut = (item) => {
    if (!item.id.startsWith(SEARCH)) return register.call(shortcuts, item)
    const id = item.id.slice(SEARCH.length)
    const text = () => editors.getEditor(id)?.getDocumentData().body?.dataStream
    const listed = text()
    picked = false
    const shortcut = register.call(shortcuts, {
      ...item,
      preconditions: () => {
        if (item.binding === KeyCode.ESC) return true
        if (text() !== listed) return false
        if (item.binding === KeyCode.ENTER) return picked
        if (item.binding !== KeyCode.TAB) picked = true
        return true
      },
    })
    if (item.binding !== KeyCode.ESC) return shortcut
    // Each list registers its keys once. Up as often as it has entries leaves the first one highlighted.
    owner = id
    Array.from({ length: ENTRIES }).forEach(() =>
      commands.syncExecuteCommand(item.id, { keyCode: KeyCode.ARROW_UP }),
    )
    // Taking an entry edits the text too: closed here, while the list's command is still registered.
    const watch = commands.onCommandExecuted((command) => {
      if (command.id !== RichTextEditingMutation.id || text() === listed) return
      watch.dispose()
      commands.syncExecuteCommand(item.id, { keyCode: KeyCode.ESC })
    })
    return {
      dispose: () => {
        watch.dispose()
        shortcut.dispose()
      },
    }
  }
  return {
    dispose: () => {
      shortcuts.registerShortcut = register
      keys.dispose()
      document.removeEventListener('click', click, true)
      document.removeEventListener('mouseout', leave, true)
    },
  }
}
