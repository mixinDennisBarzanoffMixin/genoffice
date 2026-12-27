import { describe, expect, it } from 'vitest'
import {
  createEditJournal,
  recordStructuralOp,
  recordTableAdd,
  removeTableAdd,
  type EditJournal,
  updateTableAdd,
} from '../src/renderer/edit-journal'

const table = () => ({
  sheetId: 's',
  area: { startRow: 0, startColumn: 0, endRow: 5, endColumn: 1 },
  name: 'Table1',
  columnNames: ['Region', 'Amount'],
  bandedRows: true,
})

describe('pending tables under row changes', () => {
  it('move with an inserted row, keeping the same entry for a running save', () => {
    const journal = createEditJournal()
    recordTableAdd(journal, table())
    const entry = journal.tableAdds[0]
    recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 0, count: 1 })
    expect(journal.tableAdds[0]).toBe(entry)
    expect(entry!.area).toMatchObject({ startRow: 1, endRow: 6 })
  })

  it('come back whole when removals are undone in turn', () => {
    for (const index of [0, 4]) {
      const journal = createEditJournal()
      recordTableAdd(journal, table())
      for (const count of [1, 1]) {
        recordStructuralOp(journal, 's', { kind: 'remove-rows', index, count })
      }
      for (const count of [1, 1]) {
        recordStructuralOp(journal, 's', { kind: 'insert-rows', index, count })
      }
      expect(journal.tableAdds).toEqual([table()])
    }
  })

  it('come back whole when a removal and a later insert are both undone', () => {
    for (const index of [0, 5]) {
      const journal = createEditJournal()
      recordTableAdd(journal, table())
      recordStructuralOp(journal, 's', { kind: 'remove-rows', index, count: 1 })
      recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 0, count: 2 })
      recordStructuralOp(journal, 's', { kind: 'remove-rows', index: 0, count: 2 })
      recordStructuralOp(journal, 's', { kind: 'insert-rows', index, count: 1 })
      expect(journal.tableAdds).toEqual([table()])
    }
  })

  it('come back when an insert made before the table is taken back and made again', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 0, count: 1 })
    recordTableAdd(journal, table())
    recordStructuralOp(journal, 's', { kind: 'remove-rows', index: 0, count: 1 })
    recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 0, count: 1 })
    expect(journal.tableAdds).toEqual([table()])
  })

  it('keep a row appended to the table through undo and redo', () => {
    const journal = createEditJournal()
    recordTableAdd(journal, table())
    recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 6, count: 1 })
    updateTableAdd(journal, 's', 'Table1', { area: { ...table().area, endRow: 6 } })
    recordStructuralOp(journal, 's', { kind: 'remove-rows', index: 6, count: 1 })
    recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 6, count: 1 })
    expect(journal.tableAdds[0]!.area.endRow).toBe(6)
  })

  it('never come back from before a change made between two removals', () => {
    const edits = [
      (journal: EditJournal) => removeTableAdd(journal, 's', 'Table1'),
      (journal: EditJournal) => updateTableAdd(journal, 's', 'Table1', { name: 'New' }),
    ]
    for (const edit of edits) {
      const journal = createEditJournal()
      recordTableAdd(journal, table())
      recordStructuralOp(journal, 's', { kind: 'remove-rows', index: 0, count: 1 })
      recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 0, count: 1 })
      edit(journal)
      const edited = structuredClone(journal.tableAdds)
      recordStructuralOp(journal, 's', { kind: 'remove-rows', index: 0, count: 1 })
      recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 0, count: 1 })
      expect(journal.tableAdds).toEqual(edited)
    }
  })

  it('still move for an insert that only looks like an undo', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 's', { kind: 'remove-rows', index: 0, count: 1 })
    recordTableAdd(journal, table())
    recordStructuralOp(journal, 's', { kind: 'insert-rows', index: 0, count: 1 })
    expect(journal.tableAdds[0]!.area).toMatchObject({ startRow: 1, endRow: 6 })
  })
})
