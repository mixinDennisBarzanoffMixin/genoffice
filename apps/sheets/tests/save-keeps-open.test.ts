/**
 * A save that shifts rows or columns, or changes the sheets, must not cost what
 * is typed while it runs: the workbook stays installed where it can, and a
 * reinstall waits for the open cell and keeps what the request did not hold.
 */
import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  createEditJournal,
  journalSize,
  recordPageSetup,
  recordSetRangeValues,
  recordSheetInsert,
  recordSheetOrderChange,
  recordSheetRemove,
  recordSheetTabColor,
  recordStructuralOp,
  type EditJournal,
} from '../src/renderer/edit-journal'
import { handleSave, type SaveContext } from '../src/renderer/save-actions'
import { restoreSelection } from '../src/renderer/save-handover'
import { shiftFileState, shiftScreenState, takeSavedShape } from '../src/renderer/saved-shift'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

const saveWorkbookEdits = vi.fn()
const formulaCache = { kind: 'refreshed', reason: 'complete', count: 0 }
const file = {
  sessionId: '22222222-2222-4222-8222-222222222222',
  path: '/tmp/a.xlsx',
  sha256: 'b',
  sheets: [],
  visuals: [],
}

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
    recalc: {
      timer: null,
      generation: 0,
      failed: false,
      formulaCells: new Map(),
      overlay: new Map(),
    },
    flags: { preloadComplete: true },
    mergedSheets: new Set<string>(sheets.map((sheet) => sheet.id)),
    pivotDefinitions: new Map(),
    file: {
      sessionId: '11111111-1111-4111-8111-111111111111',
      path: '/tmp/a.xlsx',
      needsSaveAs: false,
      restoredFromRecovery: false,
      sheets,
      visuals: [],
    },
  }
}

/**
 * A grid that knows the given sheets, with a cell being typed into for `busy`
 * looks; `done` happens as that edit ends.
 */
function grid(sheets: [string, string][], busy = 0, done: () => void = () => {}) {
  let looks = 0
  return {
    univerAPI: {
      getActiveWorkbook: () => ({
        isCellEditing: () => {
          if (looks === busy - 1) done()
          return looks++ < busy
        },
        getActiveSheet: () => null,
        getId: () => 'workbook',
        getSheets: () =>
          sheets.map(([id, name]) => ({ getSheetId: () => id, getSheetName: () => name })),
      }),
      getFormula: () => ({ onCalculationResultApplied: () => Promise.resolve() }),
    },
    univer: {
      __getInjector: () => ({
        get: () => ({ clearUndoRedo: () => {}, beforeCommandExecuted: () => {} }),
      }),
    },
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

  it('reinstalls after a sheet was removed, so nothing pending for it is sent again', async () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 'sheet-2', { zoomScale: 150 })
    recordSheetRemove(journal, 'sheet-2')
    saveWorkbookEdits.mockResolvedValue({ canceled: false, file, formulaCache })
    const runtime = grid([['sheet-1', 'Sheet 1']])
    const { ctx, next, openLazyWorkbook } = context(stateWith(journal), runtime)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(openLazyWorkbook).toHaveBeenCalledTimes(1)
    expect(journalSize(next.editJournal)).toBe(0)
  })

  it('saves a row inserted by the click that ended the cell the reinstall waited for', async () => {
    const journal = createEditJournal()
    recordSheetInsert(journal, 'made-by-grid', 'Added')
    const written = { ...file, sheets: [{ id: 'sheet-2', name: 'Added' }] }
    saveWorkbookEdits.mockResolvedValue({ canceled: false, file: written, formulaCache })
    const runtime = grid([['made-by-grid', 'Added']], 3, () =>
      recordStructuralOp(journal, 'sheet-1', insert),
    )
    const { ctx, openLazyWorkbook } = context(stateWith(journal), runtime)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(saveWorkbookEdits).toHaveBeenCalledTimes(2)
    expect(saveWorkbookEdits.mock.calls[1]![0].structuralOps).toContainEqual(
      expect.objectContaining(insert),
    )
    expect(openLazyWorkbook).toHaveBeenCalledTimes(1)
  })

  it('saves a tab order changed again during the save', async () => {
    const journal = createEditJournal()
    recordSheetOrderChange(journal)
    let tabs: [string, string][] = [
      ['sheet-2', 'B'],
      ['sheet-1', 'A'],
    ]
    saveWorkbookEdits.mockImplementationOnce(async () => {
      tabs = [
        ['sheet-1', 'A'],
        ['sheet-2', 'B'],
      ]
      return { canceled: false, file, formulaCache }
    })
    saveWorkbookEdits.mockResolvedValue({ canceled: false, file, formulaCache })
    const runtime = grid([])
    const workbook = runtime.univerAPI.getActiveWorkbook()
    runtime.univerAPI.getActiveWorkbook = () => ({
      ...workbook,
      getSheets: () =>
        tabs.map(([id, name]) => ({ getSheetId: () => id, getSheetName: () => name })),
    })
    const { ctx } = context(stateWith(journal), runtime)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(saveWorkbookEdits.mock.calls.map((call) => call[0].sheetOrder)).toEqual([
      ['sheet-2', 'sheet-1'],
      ['sheet-1', 'sheet-2'],
    ])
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

  it('keeps a tab colour picked during a save of cells pending', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    saveWorkbookEdits.mockImplementation(async () => {
      recordSheetTabColor(journal, 'sheet-1', '#ff0000', undefined)
      return { canceled: false, file, formulaCache }
    })
    const { ctx, openLazyWorkbook } = context(stateWith(journal), null)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(journal.sheets.tabColor.size).toBe(1)
    expect(journalSize(journal)).toBe(1)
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

const slicers = (caches: number[]) => ({ slicers: [], caches }) as never

describe('a slicer changed or a write refused while a save runs', () => {
  it('keeps the row change made while the refused second write ran', async () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', insert)
    saveWorkbookEdits
      .mockResolvedValueOnce({ canceled: false, file, formulaCache })
      .mockImplementationOnce(async () => {
        recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 7, count: 1 })
        throw new Error('the file changed on disk')
      })
    const state = stateWith(journal)
    const { ctx, openLazyWorkbook, adoptSavedSession } = context(state, null)
    const save = handleSave({ ...ctx, slicerState: () => slicers([1]) }, 'save')
    await expect(save).resolves.toMatchObject({ ok: false })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(adoptSavedSession).toHaveBeenCalledTimes(1)
    expect(journal.structuralOps.get('sheet-1')).toEqual([
      expect.objectContaining({ kind: 'insert-rows', index: 7 }),
    ])
  })

  it('says a link break is written although the second write is refused', async () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', insert)
    saveWorkbookEdits
      .mockResolvedValueOnce({ canceled: false, file, formulaCache })
      .mockRejectedValueOnce(new Error('the file changed on disk'))
    const { ctx } = context(stateWith(journal), null)
    const written = vi.fn()
    const links = { broken: [1], retargets: [] }
    await handleSave(
      {
        ...ctx,
        slicerState: () => slicers([1]),
        externalLinkOps: () => links,
        externalLinksWritten: written,
      },
      'save',
    )
    expect(written).toHaveBeenCalledTimes(1)
  })

  it('saves a slicer changed while the save ran', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    let shown: ReturnType<typeof slicers> | null = slicers([1])
    saveWorkbookEdits
      .mockImplementationOnce(async () => {
        shown = slicers([2])
        return { canceled: false, file, formulaCache }
      })
      .mockImplementationOnce(async () => {
        throw new Error('stop here')
      })
    const { ctx } = context(stateWith(journal), null)
    await handleSave({ ...ctx, slicerState: () => shown }, 'save')
    expect(saveWorkbookEdits.mock.calls[1]![0].slicerState).toEqual(slicers([2]))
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

describe('moving what was read from the file', () => {
  const remove = { kind: 'remove-rows', index: 1, count: 1 } as const

  it('moves screen positions as the change is made, so a later read is not moved twice', () => {
    const state = {
      cachedFormulaValues: new Map(),
      hyperlinkTargets: new Map([
        [
          'sheet-1',
          new Map([
            ['1:0', 'gone'],
            ['2:0', 'kept'],
          ]),
        ],
      ]),
      hiddenFileRows: new Map([['sheet-1', new Set([1, 5])]]),
    } as unknown as LazyWorkbookState
    shiftScreenState(state, 'sheet-1', remove)
    expect([...state.hyperlinkTargets.get('sheet-1')!]).toEqual([['1:0', 'kept']])
    expect([...state.hiddenFileRows.get('sheet-1')!]).toEqual([4])
  })

  it('moves file positions once the save has written the change', () => {
    const state = {
      formulaText: new Map([
        [
          'sheet-1',
          new Map([
            ['0:0', 'A'],
            ['1:0', 'B'],
            ['2:1', 'C'],
          ]),
        ],
      ]),
      sheetPageBreaks: new Map([['sheet-1', { rowBreaks: [5], colBreaks: [2] }]]),
      filterOrigins: new Map(),
      restoredFilterSpans: new Map([['sheet-1', { startRow: 3, endRow: 6 }]]),
      sharedFormulaGroups: new Map([['sheet-1', {}]]),
      measuredWrapRows: new Map(),
      appliedRowKeys: new Map(),
      frozenStripKeys: new Map(),
      frozenRowStripKeys: new Map(),
    } as unknown as LazyWorkbookState
    shiftFileState(state, 'sheet-1', [remove])
    expect([...state.formulaText.get('sheet-1')!]).toEqual([
      ['0:0', 'A'],
      ['1:1', 'C'],
    ])
    expect(state.sheetPageBreaks.get('sheet-1')).toEqual({ rowBreaks: [4], colBreaks: [2] })
    expect(state.restoredFilterSpans.get('sheet-1')).toEqual({ startRow: 2, endRow: 5 })
    expect(state.sharedFormulaGroups.has('sheet-1')).toBe(false)
  })
})

describe('a partly loaded workbook that a save leaves installed', () => {
  it('reads a shifted sheet again instead of counting it as loaded', () => {
    const state = stateWith(createEditJournal(), [{ id: 'sheet-1', name: 'Data' }])
    const range = { startRow: 0, endRow: 99, startColumn: 0, endColumn: 9 }
    const partly = {
      ...state,
      flags: { preloadComplete: false },
      loadedRanges: new Map([['sheet-1', range]]),
      hiddenRowsCoveredThrough: new Map(),
      formulaText: new Map(),
      sheetPageBreaks: new Map(),
      filterOrigins: new Map(),
      restoredFilterSpans: new Map(),
      sharedFormulaGroups: new Map(),
      measuredWrapRows: new Map(),
      appliedRowKeys: new Map(),
      frozenStripKeys: new Map(),
      frozenRowStripKeys: new Map(),
    } as unknown as LazyWorkbookState
    const saved = { ...file, sheets: [{ id: 'sheet-1', rowCount: 5000, columnCount: 10 }] }
    takeSavedShape(partly, saved as never, new Map([['sheet-1', [insert]]]))
    expect(partly.loadedRanges.has('sheet-1')).toBe(false)
    expect(partly.flags.seen).toEqual(new Map([['sheet-1', range]]))
  })
})

describe('the cursor after a reinstall', () => {
  it('goes back to a cell beyond what the saved file needs', () => {
    let rows = 1000
    const activate = vi.fn()
    const sheet = {
      getSheet: () => ({ getUnitId: () => 'unit' }),
      getSheetId: () => 'sheet-1',
      getMaxRows: () => rows,
      getMaxColumns: () => 26,
      getRange: (row: number) => {
        if (row >= rows) throw new Error('Range is out of bounds')
        return { activate }
      },
    }
    const runtime = {
      univerAPI: {
        getActiveWorkbook: () => ({ getSheetByName: () => sheet, setActiveSheet: () => {} }),
        syncExecuteCommand: (_id: string, params: { rowCount: number }) => {
          rows = params.rowCount
        },
      },
    }
    const view = { sheetName: 'A', row: 1000, column: 0, viewRow: 990, viewColumn: 0 }
    expect(restoreSelection(runtime as never, view)).toBe(sheet)
    expect(activate).toHaveBeenCalled()
  })
})
