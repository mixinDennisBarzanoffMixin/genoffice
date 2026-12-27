import { describe, expect, it } from 'vitest'
import type { WorkbookFile } from '../src/shared/desktop-api'
import {
  createEditJournal,
  journalSize,
  recordCellImageAdd,
  recordHyperlinkEdit,
  recordConnectionRemoval,
  recordPivotAdd,
  recordTableAdd,
  updateTableAdd,
  recordProjectQuery,
  recordSetRangeValues,
  recordStructuralOp,
  recordSheetDuplicate,
  recordSheetHidden,
  recordSheetInsert,
  recordSheetRemove,
  recordSheetRename,
  recordSheetTabColor,
  toSaveHyperlinkEdits,
  toSaveSheetOps,
} from '../src/renderer/edit-journal'
import {
  hasLateAdditions,
  rebaseJournal,
  rekeyWritten,
  snapshotSent,
  underSavedIds,
} from '../src/renderer/saved-journal'

const workbook = (...sheets: Array<[string, string]>) =>
  ({ sheets: sheets.map(([id, name]) => ({ id, name })) }) as unknown as WorkbookFile

describe('rebaseJournal', () => {
  it('does not send again a new query that a save has written', () => {
    const journal = createEditJournal()
    recordProjectQuery(journal, {
      kind: 'add',
      name: 'orders',
      defined: 'ExternalData_1',
      sheetId: 'sheet-1',
      data: { source: 'source_1', table: { schema: 'public', table: 'orders' } },
    })
    const sent = snapshotSent(journal)
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 1 })
    const file = workbook(['sheet-1', 'Sheet 1'])
    rebaseJournal(journal, sent, file, file, false)

    expect(journal.projectQueries.size).toBe(0)
  })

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

  it('sends nothing more for a removed sheet, and no row change twice for a copied one', () => {
    const journal = createEditJournal()
    recordHyperlinkEdit(journal, 'sheet-2', 0, 0, 'https://example.com')
    recordSheetRename(journal, 'sheet-2', 'Gone', 'Sheet 2')
    recordSheetHidden(journal, 'sheet-2', true, false)
    recordSheetTabColor(journal, 'sheet-2', '#FF0000', undefined)
    recordSheetRemove(journal, 'sheet-2')
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 1 })
    const sent = snapshotSent(journal)
    recordSheetDuplicate(journal, 'grid-1', 'Copy', 'sheet-1')

    const before = workbook(['sheet-1', 'Sheet 1'], ['sheet-2', 'Sheet 2'])
    rebaseJournal(journal, sent, before, workbook(['sheet-1', 'Sheet 1']), false)

    expect(toSaveHyperlinkEdits(journal)).toEqual([])
    expect([...journal.structuralOps]).toEqual([])
    expect(toSaveSheetOps(journal)).toEqual([expect.objectContaining({ kind: 'duplicate-sheet' })])
  })

  it('moves the marks that withhold cells with the rows the save wrote', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 1 })
    const mark = { startRow: 2, endRow: 2, startColumn: 0, endColumn: 0, label: 'phone' }

    const marks = rekeyWritten(
      [{ sheetName: 'Sheet 1', marks: [mark] }],
      journal,
      snapshotSent(journal),
      workbook(['sheet-1', 'Sheet 1']),
    )

    expect(marks[0]!.marks).toEqual([{ ...mark, startRow: 3, endRow: 3 }])
  })

  it('sends a picture in a cell once when a row is inserted above it during the save', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 2: { 5: { v: null } } })
    recordCellImageAdd(journal, {
      id: 'picture',
      sheetId: 'sheet-1',
      row: 2,
      column: 5,
      mediaType: 'image/png',
      dataUrl: 'data:image/png;base64,AA==',
    })
    const sent = snapshotSent(journal)
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 1 })

    const written = workbook(['sheet-1', 'Sheet 1'])
    rebaseJournal(journal, sent, written, written, false)

    expect(journal.cellImageAdds).toEqual([])
    expect(journalSize(journal)).toBe(1)
  })
})

describe('hasLateAdditions', () => {
  it.each([
    ['a table', (journal) => recordTableAdd(journal, { sheetId: 'sheet-1' } as never)],
    ['a pivot table', (journal) => recordPivotAdd(journal, { sheetId: 'sheet-1' } as never)],
    ['a connection removal', (journal) => recordConnectionRemoval(journal, '2')],
  ] as Array<[string, (journal: ReturnType<typeof createEditJournal>) => void]>)(
    'sees %s made after the write was sent',
    (_, act) => {
      const journal = createEditJournal()
      const sent = snapshotSent(journal)
      expect(hasLateAdditions(journal, sent)).toBe(false)
      act(journal)
      expect(hasLateAdditions(journal, sent)).toBe(true)
      expect(hasLateAdditions(journal, snapshotSent(journal))).toBe(false)
    },
  )

  it('does not count a sent table restyled meanwhile, which would be written twice', () => {
    const journal = createEditJournal()
    recordTableAdd(journal, { sheetId: 'sheet-1', name: 'Table1' } as never)
    const sent = snapshotSent(journal)
    updateTableAdd(journal, 'sheet-1', 'Table1', { style: 'TableStyleLight1' })
    expect(hasLateAdditions(journal, sent)).toBe(false)
  })
})
