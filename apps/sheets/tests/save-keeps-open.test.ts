/**
 * A save that shifts rows or columns, or changes the sheets, must not cost what
 * is typed while it runs: the workbook stays installed where it can, and a
 * reinstall waits for the open cell and keeps what the request did not hold.
 */
import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  createEditJournal,
  journalSize,
  recordSetRangeValues,
  recordSheetInsert,
  recordSheetRemove,
  recordStructuralOp,
  toSaveSheetOps,
  type EditJournal,
} from '../src/renderer/edit-journal'
import { handleSave, type SaveContext } from '../src/renderer/save-actions'
import { shiftFileState } from '../src/renderer/saved-shift'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

const saveWorkbookEdits = vi.fn()
const formulaCache = { kind: 'refreshed', reason: 'complete', count: 0 }
const file = { sessionId: '22222222-2222-4222-8222-222222222222', path: '/tmp/a.xlsx', sha256: 'b' }

beforeEach(() => {
  saveWorkbookEdits.mockReset()
  ;(globalThis as unknown as { window: unknown }).window = {
    desktopApi: {
      saveWorkbookEdits,
      writeWorkbookRecovery: vi.fn().mockResolvedValue({ ok: true }),
    },
  }
})

function stateWith(journal: EditJournal, sheets: { id: string; name: string }[] = []) {
  return {
    editJournal: journal,
    formulaMode: true,
    recalc: { timer: null, generation: 0, failed: false, formulaCells: new Map(), overlay: new Map() },
    flags: { preloadComplete: true },
    mergedSheets: new Set<string>(),
    file: {
      sessionId: '11111111-1111-4111-8111-111111111111',
      path: '/tmp/a.xlsx',
      needsSaveAs: false,
      restoredFromRecovery: false,
      sheets,
    },
  }
}

/** A grid that knows the given sheets, with a cell being typed into for `busy` looks. */
function grid(sheets: [string, string][], busy = 0) {
  let looks = 0
  return {
    univerAPI: {
      getActiveWorkbook: () => ({
        isCellEditing: () => looks++ < busy,
        getActiveSheet: () => null,
        getId: () => 'workbook',
        getSheets: () =>
          sheets.map(([id, name]) => ({ getSheetId: () => id, getSheetName: () => name })),
      }),
    },
    univer: { __getInjector: () => ({ get: () => ({ clearUndoRedo: () => {} }) }) },
    looks: () => looks,
  }
}

function context(state: ReturnType<typeof stateWith>, runtime: ReturnType<typeof grid> | null) {
  const ref = { current: state }
  const next = stateWith(createEditJournal(), [{ id: 'sheet-2', name: 'Added' }])
  const editingAtOpen: boolean[] = []
  const openLazyWorkbook = vi.fn(async () => {
    editingAtOpen.push(runtime?.univerAPI.getActiveWorkbook().isCellEditing() === true)
    ref.current = next
    return true
  })
  const adoptSavedSession = vi.fn()
  const ctx: SaveContext = {
    univerRef: { current: runtime as never },
    stashViewRestore: () => {},
    lazyWorkbookRef: ref as never,
    setMessage: () => {},
    openLazyWorkbook,
    adoptSavedSession,
  }
  return { ctx, next, openLazyWorkbook, adoptSavedSession, editingAtOpen }
}

const insert = { kind: 'insert-rows', index: 1, count: 1 } as const

describe('a save that moved rows or changed the sheets', () => {
  it('keeps the workbook installed and moves it into the saved coordinates', async () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', insert)
    saveWorkbookEdits.mockImplementation(async () => {
      recordSetRangeValues(journal, 'sheet-1', { 4: { 0: { v: 'late' } } })
      return { canceled: false, file, formulaCache }
    })
    const { ctx, openLazyWorkbook, adoptSavedSession } = context(stateWith(journal), null)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(adoptSavedSession).toHaveBeenCalledWith(file, new Map([['sheet-1', [insert]]]))
    expect(journal.structuralOps.size).toBe(0)
    expect(journalSize(journal)).toBe(1)
    expect(journal.sending.size).toBe(0)
  })

  it('stays open after a sheet was removed, leaving nothing of it to save', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-2', { 0: { 0: { v: 'gone' } } })
    recordSheetRemove(journal, 'sheet-2')
    saveWorkbookEdits.mockResolvedValue({ canceled: false, file, formulaCache })
    const { ctx, openLazyWorkbook } = context(stateWith(journal), grid([['sheet-1', 'Sheet 1']]))
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(toSaveSheetOps(journal)).toEqual([])
    expect(journalSize(journal)).toBe(0)
  })

  it('reopens for an added sheet only once the cell is typed, and keeps what was typed into it', async () => {
    const journal = createEditJournal()
    recordSheetInsert(journal, 'made-by-grid', 'Added')
    saveWorkbookEdits.mockImplementation(async () => {
      recordSetRangeValues(journal, 'made-by-grid', { 2: { 3: { v: 'late' } } })
      return { canceled: false, file, formulaCache }
    })
    const runtime = grid([['made-by-grid', 'Added']], 3)
    const { ctx, next, openLazyWorkbook, editingAtOpen } = context(stateWith(journal), runtime)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(openLazyWorkbook).toHaveBeenCalledTimes(1)
    expect(editingAtOpen).toEqual([false])
    expect(next.editJournal.cells.get('sheet-2')?.get('2:3')?.value).toBe('late')
  })

  it('keeps everything pending when the save fails', async () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', insert)
    saveWorkbookEdits.mockImplementation(async () => {
      recordSetRangeValues(journal, 'sheet-1', { 4: { 0: { v: 'late' } } })
      throw new Error('the file changed on disk')
    })
    const { ctx, openLazyWorkbook, adoptSavedSession } = context(stateWith(journal), null)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: false })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(adoptSavedSession).not.toHaveBeenCalled()
    expect(journalSize(journal)).toBe(2)
    expect(journal.sending.size).toBe(0)
  })
})

describe('undo of a row insert while it is being saved', () => {
  it('records the removal instead of cancelling the insert the file is getting', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', insert)
    journal.sending.add(journal.structuralOps.get('sheet-1')![0]!)
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 1, count: 1 })
    expect(journal.structuralOps.get('sheet-1')?.map((op) => op.kind)).toEqual([
      'insert-rows',
      'remove-rows',
    ])
  })
})

describe('shiftFileState', () => {
  it('moves what was read from the file to where the saved file has it', () => {
    const state = {
      formulaText: new Map([['sheet-1', new Map([['0:0', 'A'], ['1:0', 'B'], ['2:1', 'C']])]]),
      cachedFormulaValues: new Map(),
      hyperlinkTargets: new Map(),
      hiddenFileRows: new Map([['sheet-1', new Set([1, 5])]]),
      sheetPageBreaks: new Map([['sheet-1', { rowBreaks: [5], colBreaks: [2] }]]),
      filterOrigins: new Map(),
      restoredFilterSpans: new Map([['sheet-1', { startRow: 3, endRow: 6 }]]),
      sharedFormulaGroups: new Map([['sheet-1', {}]]),
      measuredWrapRows: new Map(),
      appliedRowKeys: new Map(),
      frozenStripKeys: new Map(),
      frozenRowStripKeys: new Map(),
    } as unknown as LazyWorkbookState
    shiftFileState(state, 'sheet-1', [{ kind: 'remove-rows', index: 1, count: 1 }])
    expect([...state.formulaText.get('sheet-1')!]).toEqual([['0:0', 'A'], ['1:1', 'C']])
    expect([...state.hiddenFileRows.get('sheet-1')!]).toEqual([4])
    expect(state.sheetPageBreaks.get('sheet-1')).toEqual({ rowBreaks: [4], colBreaks: [2] })
    expect(state.restoredFilterSpans.get('sheet-1')).toEqual({ startRow: 2, endRow: 5 })
    expect(state.sharedFormulaGroups.has('sheet-1')).toBe(false)
  })
})
