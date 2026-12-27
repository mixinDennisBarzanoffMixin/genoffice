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
 */
import { ICommandService, type IDisposable } from '@univerjs/core'
import { RichTextEditingMutation } from '@univerjs/docs'
import { IEditorService } from '@univerjs/docs-ui'
import { IShortcutService, KeyCode } from '@univerjs/ui'

import type { UniverRuntime } from './univer-state'

/** The id of the list's shortcuts: this prefix, then its editor's unit id. */
const SEARCH = 'sheet.formula-embedding-editor.search_function.'

export function installFormulaSuggestFix(runtime: UniverRuntime): IDisposable {
  const injector = runtime.univer.__getInjector()
  const shortcuts = injector.get(IShortcutService)
  const commands = injector.get(ICommandService)
  const editors = injector.get(IEditorService)
  const register = shortcuts.registerShortcut
  let picked = false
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
    // Only an edit: taking an entry writes the text another way, and closing after it would move the caret back.
    const watch = commands.onCommandExecuted((command) => {
      if (command.id !== RichTextEditingMutation.id || text() === listed) return
      watch.dispose()
      // After the edit has placed its caret: closing gives the editor the focus again.
      queueMicrotask(() => commands.syncExecuteCommand(item.id, { keyCode: KeyCode.ESC }))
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
    },
  }
}
