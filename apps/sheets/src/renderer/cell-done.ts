import type { UniverRuntime } from './univer-state'

/** How often an open cell editor is looked at while something waits for it. */
const EDITOR_WAIT_MS = 30

/**
 * Waits while a cell is being typed into: installing cells under an open editor,
 * or reinstalling the workbook, resets what has been typed. Returns in the same
 * tick as the last look, so what follows runs before the next key.
 */
export async function untilCellDone(
  runtime: UniverRuntime | null,
  current: () => boolean,
): Promise<void> {
  while (current() && isCellEditing(runtime)) {
    await new Promise((resolve) => setTimeout(resolve, EDITOR_WAIT_MS))
  }
}

function isCellEditing(runtime: UniverRuntime | null): boolean {
  const workbook = runtime?.univerAPI.getActiveWorkbook() as
    { isCellEditing?(): boolean } | null | undefined
  return workbook?.isCellEditing?.() === true
}
