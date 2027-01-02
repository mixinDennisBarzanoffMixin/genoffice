import { describe, expect, it } from 'vitest'

import {
  createEditJournal,
  recordHyperlinkEdit,
  recordRemoveNumfmt,
  recordSetNumfmt,
  recordSetRangeValues,
  recordStructuralOp,
} from '../src/renderer/edit-journal'
import { carriableSuffix } from '../src/renderer/undo-carry'
import {
  rememberChange,
  rememberUnloaded,
  restoredPreloadGaps,
  restoreUnloaded,
  wroteUnloaded,
} from '../src/renderer/undo-unloaded'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

const SHEET = 'sheet-1'
const SET = 'sheet.mutation.set-range-values'

function workbook(flags: Partial<LazyWorkbookState['flags']> = {}) {
  return {
    file: { sheets: [{ id: SHEET, rowCount: 1000, columnCount: 5 }] },
    editJournal: createEditJournal(),
    loadedRanges: new Map([[SHEET, { startRow: 0, endRow: 9, startColumn: 0, endColumn: 4 }]]),
    flags: { preloadComplete: false, preloadRunning: false, ...flags },
  } as unknown as LazyWorkbookState
}

function write(state: LazyWorkbookState, rows: number[], value: string) {
  const all = (cell: unknown) => Object.fromEntries(rows.map((row) => [row, { 0: cell }]))
  const redo = { subUnitId: SHEET, cellValue: all({ v: value }) }
  // What Univer keeps: the grid's cell, or nothing where it has none.
  const old = { subUnitId: SHEET, cellValue: all(null) }
  rememberUnloaded(state, redo)
  recordSetRangeValues(state.editJournal, SHEET, redo.cellValue)
  const step = {
    unitID: 'book',
    redoMutations: [{ id: SET, params: redo }],
    undoMutations: [{ id: SET, params: old }],
  }
  return {
    step,
    redo() {
      rememberUnloaded(state, redo)
      recordSetRangeValues(state.editJournal, SHEET, redo.cellValue)
    },
    undo() {
      recordSetRangeValues(state.editJournal, SHEET, old.cellValue)
      return restoreUnloaded(state, step).size > 0
    },
  }
}

const journaled = (state: LazyWorkbookState, row: number) =>
  state.editJournal.cells.get(SHEET)?.get(`${row}:0`)

describe('the undo of a write to rows that are not loaded', () => {
  it('leaves nothing to save', () => {
    const state = workbook()
    expect(write(state, [500, 501], 'pasted').undo()).toBe(true)
    expect(state.editJournal.cells.has(SHEET)).toBe(false)
  })

  it('goes back one write at a time, also after a redo', () => {
    const state = workbook()
    const first = write(state, [500], 'first')
    const second = write(state, [500], 'second')
    second.undo()
    expect(journaled(state, 500)?.value).toBe('first')
    second.redo()
    expect(journaled(state, 500)?.value).toBe('second')
    second.undo()
    first.undo()
    expect(journaled(state, 500)).toBeUndefined()
  })

  it('leaves loaded rows, and those below the file, to the grid', () => {
    const state = workbook()
    write(state, [9, 10, 1000], 'pasted').undo()
    expect(journaled(state, 9)).toMatchObject({ hasValue: true, value: null })
    expect(journaled(state, 10)).toBeUndefined()
    expect(journaled(state, 1000)).toMatchObject({ hasValue: true, value: null })
  })

  it('leaves the number formats of the file', () => {
    const state = workbook()
    const range = { startRow: 8, endRow: 2000, startColumn: 0, endColumn: 9 }
    const percent = {
      subUnitId: SHEET,
      refMap: { 0: { pattern: '0%' } },
      values: { 0: { ranges: [range] } },
    }
    rememberUnloaded(state, percent)
    recordSetNumfmt(state.editJournal, SHEET, percent)
    recordRemoveNumfmt(state.editJournal, SHEET, { ranges: [range] })
    restoreUnloaded(state, {
      redoMutations: [{ id: 'sheet.mutation.set.numfmt', params: percent }],
    })
    expect(journaled(state, 9)).toMatchObject({ hasValue: false })
    expect(journaled(state, 10)).toBeUndefined()
    expect(journaled(state, 999)).toBeUndefined()
  })

  /** Inserts a row, as its command does, and writes a formula again that refers to a moved cell. */
  function insertRow(state: LazyWorkbookState, index: number, row: number) {
    const change = { subUnitId: SHEET, range: { startRow: index, endRow: index } }
    const op = { kind: 'insert-rows', index, count: 1 } as const
    recordStructuralOp(state.editJournal, SHEET, op)
    rememberChange(state, change, SHEET, op)
    state.loadedRanges.delete(SHEET)
    const moved = { subUnitId: SHEET, cellValue: { [row]: { 0: { f: '=B6*2' } } } }
    rememberUnloaded(state, moved)
    recordSetRangeValues(state.editJournal, SHEET, moved.cellValue)
    return { redoMutations: [change, moved].map((params) => ({ id: SET, params })) }
  }

  it('leaves the formulas of a row change to the grid, which holds them', () => {
    const step = insertRow(workbook(), 2, 5)
    expect(wroteUnloaded(step)).toBe(false)
  })

  it('finds the cell where it was before the rows of the same step moved', () => {
    const state = workbook()
    recordSetRangeValues(state.editJournal, SHEET, { 500: { 0: { f: '=B500*2' } } })
    const step = insertRow(state, 2, 501)
    expect(wroteUnloaded(step)).toBe(true)
    recordStructuralOp(state.editJournal, SHEET, { kind: 'remove-rows', index: 2, count: 1 })
    restoreUnloaded(state, step)
    expect(journaled(state, 500)).toMatchObject({ row: 500, formula: '=B500*2' })
    expect(journaled(state, 501)).toBeUndefined()
  })

  it('leaves a cell that the same step wrote twice as the first write found it', async () => {
    const state = workbook()
    recordSetRangeValues(state.editJournal, SHEET, { 4: { 0: { f: '=B5*2' } } })
    const step = insertRow(state, 2, 5)
    // The changes of the AI are one step, but not one command.
    await Promise.resolve()
    const again = { subUnitId: SHEET, cellValue: { 5: { 0: { f: '=B6*2+1' } } } }
    rememberUnloaded(state, again)
    recordSetRangeValues(state.editJournal, SHEET, again.cellValue)
    recordStructuralOp(state.editJournal, SHEET, { kind: 'remove-rows', index: 2, count: 1 })
    recordSetRangeValues(state.editJournal, SHEET, { 4: { 0: { f: '=B5*2' } } })
    restoreUnloaded(state, {
      redoMutations: [...step.redoMutations, { id: SET, params: again }],
    })
    expect(journaled(state, 4)).toMatchObject({ row: 4, formula: '=B5*2' })
  })

  it('has nothing to do once the workbook is loaded', () => {
    const { step, undo } = write(workbook({ preloadComplete: true }), [500], 'pasted')
    expect(wroteUnloaded(step)).toBe(false)
    expect(undo()).toBe(false)
  })

  it('does not outlive a save, and neither do the steps before it', () => {
    const state = workbook()
    const steps = [[2], [500], [3]].map((rows) => write(state, rows, 'typed').step)
    expect(carriableSuffix(steps)).toEqual([steps[2]])
  })

  it('tracks rows or columns deleted before a full load and ignores post-load deletes', () => {
    const partial = workbook()
    const full = workbook({ preloadComplete: true })
    const preDelete = { subUnitId: SHEET }
    const preInsert = { subUnitId: SHEET }
    const postDelete = { subUnitId: SHEET }
    rememberChange(partial, preDelete, SHEET, { kind: 'remove-rows', index: 1, count: 20 })
    rememberChange(partial, preInsert, SHEET, { kind: 'insert-rows', index: 1, count: 2 })
    rememberChange(full, postDelete, SHEET, { kind: 'remove-rows', index: 1, count: 5 })
    // Redo after full load replays the same params object and must keep partial=true.
    rememberChange(full, preDelete, SHEET, { kind: 'remove-rows', index: 1, count: 20 })
    expect(
      restoredPreloadGaps({
        redoMutations: [preDelete, preInsert, postDelete].map((params) => ({ id: SET, params })),
      }),
    ).toEqual([{ sheet: SHEET, op: { kind: 'remove-rows', index: 1, count: 20 } }])
  })

  it('restores cleared cells, edits and hyperlinks dropped by remove-rows on Undo, but not on manual insert', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, SHEET, { 4: { 0: { v: 'EditedA5' }, 1: null } })
    recordHyperlinkEdit(journal, SHEET, 4, 3, 'https://veritly.ai/row5')

    recordStructuralOp(journal, SHEET, { kind: 'remove-rows', index: 4, count: 1 })
    expect(journal.cells.get(SHEET)?.has('4:1')).toBe(false)
    expect(journal.hyperlinks.get(SHEET)?.has('4:3')).toBe(false)

    // Undo cancels remove + insert and restores the dropped cell clear, edit and hyperlink.
    recordStructuralOp(journal, SHEET, { kind: 'insert-rows', index: 4, count: 1 }, undefined, 'undo')
    expect(journal.structuralOps.get(SHEET)).toBeUndefined()
    expect(journal.cells.get(SHEET)?.get('4:0')?.value).toBe('EditedA5')
    expect(journal.cells.get(SHEET)?.get('4:1')).toMatchObject({ hasValue: true, value: null })
    expect(journal.hyperlinks.get(SHEET)?.get('4:3')).toBe('https://veritly.ai/row5')

    // Manual delete + manual insert (no 'undo' source) must NOT cancel or restore dropped entries.
    recordStructuralOp(journal, SHEET, { kind: 'remove-rows', index: 4, count: 1 })
    recordStructuralOp(journal, SHEET, { kind: 'insert-rows', index: 4, count: 1 })
    expect(journal.structuralOps.get(SHEET)).toHaveLength(2)
    expect(journal.cells.get(SHEET)?.has('4:1')).toBe(false)
  })
})
