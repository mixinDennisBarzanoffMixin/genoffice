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
  recordBulkConstantFill,
  recordChartEdit,
  recordVisualEdit,
  toSaveChartEdits,
  toSaveVisualEdits,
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
import { takenBack } from '../src/renderer/saved-address'
import {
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

describe('what is made while a save writes', () => {
  const written = workbook(['sheet-1', 'Sheet 1'])

  it.each([
    ['a table', (journal) => recordTableAdd(journal, { sheetId: 'sheet-1' } as never)],
    ['a pivot table', (journal) => recordPivotAdd(journal, { sheetId: 'sheet-1' } as never)],
    ['a connection removal', (journal) => recordConnectionRemoval(journal, '2')],
  ] as Array<[string, (journal: ReturnType<typeof createEditJournal>) => void]>)(
    'keeps %s for the next save',
    (_, act) => {
      const journal = createEditJournal()
      const sent = snapshotSent(journal)
      act(journal)
      rebaseJournal(journal, sent, written, written, false)
      expect(journalSize(journal)).toBe(1)
    },
  )

  it('turns a sent table restyled meanwhile into a change of the written one', () => {
    const journal = createEditJournal()
    recordTableAdd(journal, { sheetId: 'sheet-1', name: 'Table1' } as never)
    const sent = snapshotSent(journal)
    updateTableAdd(journal, 'sheet-1', 'Table1', { style: 'TableStyleLight1' })
    rebaseJournal(journal, sent, written, written, false)
    expect(journal.tableAdds).toEqual([])
    expect([...journal.tableEdits.values()]).toEqual([
      { sheetId: 'sheet-1', tableName: 'Table1', style: 'TableStyleLight1' },
    ])
  })
})

describe('takenBack', () => {
  const file = workbook(['sheet-1', 'Sheet 1'], ['sheet-2', 'Sheet 2'])
  Object.assign(file, { visuals: [] })
  const request = (journal: ReturnType<typeof createEditJournal>) => ({
    chartEdits: toSaveChartEdits(journal),
    visualEdits: toSaveVisualEdits(journal),
    tableEdits: [],
    pageSetupStates: [],
    sheetProtections: [],
    filterStates: [],
    pivotRefreshUpdates: [],
    definedNamesState: null,
    workbookProtectionState: null,
    themeState: null,
  })
  const after = (
    before: (journal: ReturnType<typeof createEditJournal>) => void,
    during: (journal: ReturnType<typeof createEditJournal>) => void,
  ) => {
    const journal = createEditJournal()
    before(journal)
    const snapshot = snapshotSent(journal)
    const sent = request(journal)
    during(journal)
    return takenBack(journal, file, snapshot, sent, request(journal))
  }
  const picture = { id: 'v', sheetId: 'sheet-2', drawingPath: 'd.xml', drawingIndex: 0 }
  const fill = {
    sheetId: 'sheet-1',
    startRow: 1,
    endRow: 2,
    startColumn: 3,
    endColumn: 3,
    value: 1,
  }

  it('is quiet about a changed picture whose sheet is removed', () => {
    expect(
      after(
        (journal) => recordVisualEdit(journal, picture as never, { remove: true }),
        (journal) => recordSheetRemove(journal, 'sheet-2'),
      ),
    ).toBe(false)
  })

  it('is quiet about series settings that new series replace', () => {
    expect(
      after(
        (journal) =>
          recordChartEdit(journal, 'c.xml', {
            series: [{ index: 0, name: 'a' }],
            seriesColors: { '0': '#000000' },
          } as never),
        (journal) => recordChartEdit(journal, 'c.xml', { seriesSet: [] } as never),
      ),
    ).toBe(false)
  })

  it('says one series colour taken back beside another that stays', () => {
    expect(
      after(
        (journal) =>
          recordChartEdit(journal, 'c.xml', { seriesColors: { '0': '#000000', '1': '#FFFFFF' } }),
        (journal) => journal.chartEdits.set('c.xml', { seriesColors: { '0': '#000000' } }),
      ),
    ).toBe(true)
  })

  it.each([
    ['cleared', { center: 'Draft' }, null],
    ['moved to another section', { left: 'Draft' }, { center: 'Draft' }],
    ['emptied of one section', { left: 'A', right: 'B' }, { left: 'A' }],
  ])('is quiet about a header %s', (_, from, to) => {
    const journal = createEditJournal()
    const snapshot = snapshotSent(journal)
    const states = (header: unknown) => ({
      ...request(journal),
      pageSetupStates: [{ sheetId: 'sheet-1', header }],
    })
    expect(takenBack(journal, file, snapshot, states(from), states(to))).toBe(false)
  })

  it('is quiet about a fill that goes with its column, and says one undone', () => {
    const made = (journal: ReturnType<typeof createEditJournal>) =>
      void recordBulkConstantFill(journal, fill)
    expect(
      after(made, (journal) =>
        recordStructuralOp(journal, 'sheet-1', { kind: 'remove-cols', index: 3, count: 1 }),
      ),
    ).toBe(false)
    expect(after(made, (journal) => journal.bulkConstantFills.clear())).toBe(true)
  })
})
