import { describe, expect, it } from 'vitest'
import type { WorkbookFile } from '../src/shared/desktop-api'
import {
  createEditJournal,
  recordSheetInsert,
  recordSheetRemove,
  recordSheetRename,
  toSaveSheetOps,
} from '../src/renderer/edit-journal'
import { rebaseJournal, snapshotSent, underSavedIds } from '../src/renderer/saved-journal'

const workbook = (...sheets: Array<[string, string]>) =>
  ({ sheets: sheets.map(([id, name]) => ({ id, name })) }) as unknown as WorkbookFile

describe('rebaseJournal', () => {
  it('removes and renames in the saved file what was undone while it was written', () => {
    const journal = createEditJournal()
    recordSheetInsert(journal, 'grid-1', 'Added')
    recordSheetRename(journal, 'sheet-1', 'Revenue', 'Sheet 1')
    const sent = snapshotSent(journal)
    // Undo, twice, during the save.
    recordSheetRename(journal, 'sheet-1', 'Sheet 1', 'Sheet 1')
    recordSheetRemove(journal, 'grid-1')

    const written = workbook(['sheet-1', 'Revenue'], ['sheet-2', 'Added'])
    rebaseJournal(journal, sent, workbook(['sheet-1', 'Sheet 1']), written, false)

    expect(underSavedIds(toSaveSheetOps(journal), journal.aliases)).toEqual(
      expect.arrayContaining([
        { kind: 'remove-sheet', sheetId: 'sheet-2' },
        { kind: 'rename-sheet', sheetId: 'sheet-1', newName: 'Sheet 1' },
      ]),
    )
    expect(toSaveSheetOps(journal)).toHaveLength(2)
  })
})
