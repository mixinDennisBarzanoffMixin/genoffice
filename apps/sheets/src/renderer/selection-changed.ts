import { SetSelectionsOperation } from '@univerjs/sheets'
import type { UniverRuntime } from './univer-state'

/// Calls `run` whenever the grid's selection moves: by click, keyboard, Name
/// Box or code. Use this, not Univer's `SelectionChanged` event: that one does
/// not fire here, so the ribbon kept showing the format of an earlier cell.
export function onSelectionChanged(runtime: UniverRuntime, run: () => void) {
  return runtime.univerAPI.addEvent(runtime.univerAPI.Event.CommandExecuted, ({ id }) => {
    if (id === SetSelectionsOperation.id) run()
  })
}
