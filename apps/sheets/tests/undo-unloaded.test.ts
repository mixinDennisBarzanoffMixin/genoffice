import { describe, expect, it } from 'vitest'

import {
  createEditJournal,
  recordRemoveNumfmt,
  recordSetNumfmt,
  recordSetRangeValues,
} from '../src/renderer/edit-journal'
import { carriableSuffix } from '../src/renderer/undo-carry'
import { rememberUnloaded, restoreUnloaded, wroteUnloaded } from '../src/renderer/undo-unloaded'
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
})
