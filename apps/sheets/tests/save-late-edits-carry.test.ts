/**
 * A cell edit committed while the save IPC is in flight is not in the
 * request; the reopened session must carry it as a pending edit instead of
 * dropping it with the old session.
 */
import { beforeEach, describe, expect, it, vi } from 'vitest'
import { handleSave, type SaveContext } from '../src/renderer/save-actions'
import {
  carryLateJournalCells,
  createEditJournal,
  recordPageSetup,
  recordSetRangeValues,
  recordSheetInsert,
  recordSheetRemove,
  recordSheetRename,
  recordSparklineAdd,
  recordStructuralOp,
  journalSize,
  snapshotJournalCells,
  toSaveEdits,
  toSaveSparklineAdds,
  toSaveStructuralOps,
  type EditJournal,
} from '../src/renderer/edit-journal'

const saveWorkbookEdits = vi.fn()
const writeWorkbookRecovery = vi.fn()
const formulaCache = { kind: 'refreshed', reason: 'complete', count: 0 }

beforeEach(() => {
  saveWorkbookEdits.mockReset()
  writeWorkbookRecovery.mockReset().mockResolvedValue({ ok: true })
  ;(globalThis as unknown as { window: unknown }).window = {
    desktopApi: { saveWorkbookEdits, writeWorkbookRecovery },
  }
})

function stateWith(journal: EditJournal, sessionId: string) {
  return {
    editJournal: journal,
    recalc: {
      timer: null,
      generation: 0,
      failed: false,
      formulaCells: new Map(),
      overlay: new Map(),
    },
    flags: { preloadComplete: true },
    mergedSheets: new Set<string>(),
    pivotDefinitions: new Map(),
    file: { sessionId, needsSaveAs: false, restoredFromRecovery: false, sheets: [], visuals: [] },
  }
}

describe('carryLateJournalCells', () => {
  it('copies only entries recorded after the snapshot', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'saved' } } })
    const snapshot = snapshotJournalCells(journal)
    recordSetRangeValues(journal, 'sheet-1', { 1: { 0: { v: 'late' } } })
    recordSetRangeValues(journal, 'sheet-2', { 0: { 0: { v: 'late too' } } })
    const into = createEditJournal()
    expect(carryLateJournalCells(journal, snapshot, into)).toBe(2)
    expect(into.cells.get('sheet-1')?.get('0:0')).toBeUndefined()
    expect(into.cells.get('sheet-1')?.get('1:0')?.value).toBe('late')
    expect(into.cells.get('sheet-2')?.get('0:0')?.value).toBe('late too')
  })

  it('a re-edit of an already saved cell carries the merged entry', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'saved' } } })
    const snapshot = snapshotJournalCells(journal)
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'changed again' } } })
    const into = createEditJournal()
    expect(carryLateJournalCells(journal, snapshot, into)).toBe(1)
    expect(into.cells.get('sheet-1')?.get('0:0')?.value).toBe('changed again')
  })

  it('skips a sheet whose rows shifted after the snapshot', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 5: { 0: { v: 'saved' } } })
    recordSetRangeValues(journal, 'sheet-2', { 0: { 0: { v: 'saved' } } })
    const snapshot = snapshotJournalCells(journal)
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 2 })
    recordSetRangeValues(journal, 'sheet-2', { 1: { 0: { v: 'late' } } })
    const into = createEditJournal()
    expect(carryLateJournalCells(journal, snapshot, into)).toBe(1)
    expect(into.cells.has('sheet-1')).toBe(false)
    expect(into.cells.get('sheet-2')?.get('1:0')?.value).toBe('late')
  })

  it('carries nothing when the journal did not change', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'saved' } } })
    const into = createEditJournal()
    expect(carryLateJournalCells(journal, snapshotJournalCells(journal), into)).toBe(0)
    expect(into.cells.size).toBe(0)
  })
})

describe('handleSave keeps edits made while the save IPC is pending', () => {
  function run(editDuringSave: boolean) {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'saved' } } })
    const lazyWorkbookRef = { current: stateWith(journal, '11111111-1111-4111-8111-111111111111') }
    const reopened = stateWith(createEditJournal(), '22222222-2222-4222-8222-222222222222')
    const file = { sessionId: reopened.file.sessionId, path: '/tmp/a.xlsx', sha256: 'b', sheets: [], visuals: [] }
    saveWorkbookEdits.mockImplementation(async () => {
      if (editDuringSave) {
        recordSetRangeValues(journal, 'sheet-1', { 1: { 0: { v: 'late' } } })
      }
      return { canceled: false, file, formulaCache }
    })
    const setPendingEdits = vi.fn()
    const ctx: SaveContext = {
      univerRef: { current: null },
      stashViewRestore: () => {},
      lazyWorkbookRef: lazyWorkbookRef as never,
      setMessage: () => {},
      setPendingEdits,
      adoptSavedSession: vi.fn(),
      openLazyWorkbook: vi.fn(async () => {
        lazyWorkbookRef.current = reopened
        setPendingEdits(0)
        return true
      }),
    }
    return { ctx, reopened, setPendingEdits }
  }

  it('carries the late cell into the reopened journal and marks it pending', async () => {
    const { ctx, reopened, setPendingEdits } = run(true)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(reopened.editJournal.cells.get('sheet-1')?.get('1:0')?.value).toBe('late')
    expect(reopened.editJournal.cells.get('sheet-1')?.has('0:0')).toBe(false)
    expect(setPendingEdits).toHaveBeenLastCalledWith(1)
  })

  it('leaves the reopened journal empty when nothing changed during the save', async () => {
    const { ctx, reopened, setPendingEdits } = run(false)
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(reopened.editJournal.cells.size).toBe(0)
    expect(setPendingEdits).toHaveBeenLastCalledWith(0)
  })
})

describe('handleSave after a save that wrote only cells', () => {
  it('takes the new session without reopening, and keeps only what was typed meanwhile', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'saved' } } })
    const state = stateWith(journal, '11111111-1111-4111-8111-111111111111')
    const lazyWorkbookRef = { current: { ...state, file: { ...state.file, path: '/tmp/a.xlsx' } } }
    const file = { sessionId: '22222222-2222-4222-8222-222222222222', path: '/tmp/a.xlsx', sha256: 'b', sheets: [], visuals: [] }
    saveWorkbookEdits.mockImplementation(async () => {
      recordSetRangeValues(journal, 'sheet-1', { 1: { 0: { v: 'late' } } })
      return { canceled: false, file, formulaCache }
    })
    const openLazyWorkbook = vi.fn(async () => true)
    const adoptSavedSession = vi.fn()
    const ctx: SaveContext = {
      univerRef: { current: null },
      stashViewRestore: () => {},
      lazyWorkbookRef: lazyWorkbookRef as never,
      setMessage: () => {},
      openLazyWorkbook,
      adoptSavedSession,
    }
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(adoptSavedSession).toHaveBeenCalledWith(file, undefined)
    // The saved cell keeps overriding the file as it was opened; only the late one is pending.
    expect([...journal.cells.get('sheet-1')!.keys()]).toEqual(['0:0', '1:0'])
    expect(toSaveEdits(journal).map((edit) => edit.row)).toEqual([1])
    expect(journalSize(journal)).toBe(1)
  })
})

describe('handleSave after a save that renumbered no cell', () => {
  it('takes the written layout out of the journal and keeps what was done meanwhile', async () => {
    const journal = createEditJournal()
    const merge = { startRow: 4, endRow: 5, startColumn: 4, endColumn: 5 }
    recordStructuralOp(journal, 'sheet-1', { kind: 'merge-cells', range: merge })
    const state = stateWith(journal, '11111111-1111-4111-8111-111111111111')
    const lazyWorkbookRef = { current: { ...state, file: { ...state.file, path: '/tmp/a.xlsx' } } }
    const file = { sessionId: '22222222-2222-4222-8222-222222222222', path: '/tmp/a.xlsx', sha256: 'b', sheets: [], visuals: [] }
    saveWorkbookEdits.mockImplementation(async () => {
      recordStructuralOp(journal, 'sheet-1', { kind: 'unmerge-cells', range: merge })
      return { canceled: false, file, formulaCache }
    })
    const openLazyWorkbook = vi.fn(async () => true)
    const ctx: SaveContext = {
      univerRef: { current: null },
      stashViewRestore: () => {},
      lazyWorkbookRef: lazyWorkbookRef as never,
      setMessage: () => {},
      openLazyWorkbook,
      adoptSavedSession: vi.fn(),
    }
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: true })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(journal.structuralOps.get('sheet-1')?.map((op) => op.kind)).toEqual(['unmerge-cells'])
    expect(journalSize(journal)).toBe(1)
  })
})

describe("handleSave preserves late structural and sheet ops made during an ordinary save", () => {
  it("runs a follow-up save pass before reopening when a row insert, sheet rename, and shifted cell happen mid-save", async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, "sheet-1", { 1: { 1: { v: 1500 } } })
    const lazyWorkbookRef = { current: stateWith(journal, "11111111-1111-4111-8111-111111111111") }
    const reopened = stateWith(createEditJournal(), "33333333-3333-4333-8333-333333333333")
    const file1 = { sessionId: "22222222-2222-4222-8222-222222222222", path: "/tmp/a.xlsx", sha256: "b", sheets: [], visuals: [] }
    const file2 = { sessionId: reopened.file.sessionId, path: "/tmp/a.xlsx", sha256: "c", sheets: [], visuals: [] }
    let calls = 0
    saveWorkbookEdits.mockImplementation(async () => {
      calls++
      if (calls === 1) {
        recordStructuralOp(journal, "sheet-1", { kind: "insert-rows", index: 1, count: 1 })
        recordSheetRename(journal, "sheet-1", "Revenue", "Sheet 1")
        recordSetRangeValues(journal, "sheet-1", { 1: { 2: { v: 700 } } })
        return { canceled: false, file: file1, formulaCache }
      }
      return { canceled: false, file: file2, formulaCache }
    })
    const openLazyWorkbook = vi.fn(async () => {
      lazyWorkbookRef.current = reopened
      return true
    })
    const ctx: SaveContext = {
      univerRef: {
        current: {
          // An empty undo history.
          univer: { __getInjector: () => ({ get: () => ({}) }) },
          univerAPI: {
            getActiveWorkbook: () => ({
              getId: () => 'file-a',
              getActiveSheet: () => null,
              getSheets: () => [{ getSheetId: () => "sheet-1", getSheetName: () => "Sheet 1" }],
            }),
          },
        } as never,
      },
      stashViewRestore: () => {},
      lazyWorkbookRef: lazyWorkbookRef as never,
      setMessage: () => {},
      setPendingEdits: vi.fn(),
      openLazyWorkbook,
      adoptSavedSession: vi.fn(),
    }
    await expect(handleSave(ctx, "save")).resolves.toMatchObject({ ok: true })
    expect(saveWorkbookEdits).toHaveBeenCalledTimes(2)
    expect(openLazyWorkbook).toHaveBeenCalledTimes(1)
    expect(openLazyWorkbook).toHaveBeenCalledWith(file2, expect.objectContaining({ reason: "saved" }))
  })

  it("saves a non-cell edit made while the reopened workbook is waiting to swap", async () => {
    const journal = createEditJournal()
    recordSheetRename(journal, "sheet-1", "Revenue", "Sheet 1")
    const lazyWorkbookRef = { current: stateWith(journal, "11111111-1111-4111-8111-111111111111") }
    const file1 = {
      sessionId: "22222222-2222-4222-8222-222222222222",
      path: "/tmp/a.xlsx",
      sha256: "b",
      sheets: [{ id: "sheet-1", name: "Revenue", rowCount: 10, columnCount: 10, merges: [], columnWidths: [], rowHeights: [], visuals: [], tables: [], pivotTables: [], sparklines: [] }],
      visuals: [],
    }
    const file2 = { ...file1, sessionId: "33333333-3333-4333-8333-333333333333", sha256: "c" }
    const reopened = stateWith(createEditJournal(), file2.sessionId)
    let calls = 0
    saveWorkbookEdits.mockImplementation(async () => ({
      canceled: false,
      file: ++calls === 1 ? file1 : file2,
      formulaCache,
    }))
    let opens = 0
    const openLazyWorkbook = vi.fn(async (_file: unknown, opts: { beforeSwap?: () => boolean }) => {
      if (++opens === 1) {
        recordPageSetup(journal, "sheet-1", { orientation: "landscape" })
        if (opts.beforeSwap && !opts.beforeSwap()) return false
      }
      lazyWorkbookRef.current = reopened
      return true
    })
    const ctx: SaveContext = {
      univerRef: {
        current: {
          // An empty undo history.
          univer: { __getInjector: () => ({ get: () => ({}) }) },
          univerAPI: {
            getActiveWorkbook: () => ({
              getId: () => 'file-a',
              getActiveSheet: () => null,
              getSheets: () => [{ getSheetId: () => "sheet-1", getSheetName: () => "Revenue" }],
            }),
          },
        } as never,
      },
      stashViewRestore: () => {},
      lazyWorkbookRef: lazyWorkbookRef as never,
      setMessage: () => {},
      setPendingEdits: vi.fn(),
      openLazyWorkbook,
      adoptSavedSession: vi.fn(),
    }
    await expect(handleSave(ctx, "save")).resolves.toMatchObject({ ok: true })
    expect(saveWorkbookEdits).toHaveBeenCalledTimes(2)
    expect(openLazyWorkbook).toHaveBeenCalledTimes(2)
    expect(lazyWorkbookRef.current).toBe(reopened)
  })

  it("keeps a never-saved deleted sheet's edits unsaved across an in-place save so undo restores all of it", async () => {
    const journal = createEditJournal()
    recordSheetInsert(journal, "sheet-new", "Scratch")
    recordSetRangeValues(journal, "sheet-new", { 0: { 0: { v: "keep" } } })
    recordStructuralOp(journal, "sheet-new", { kind: "insert-rows", index: 0, count: 1 })
    recordSparklineAdd(journal, {
      id: "sp-1",
      sheetId: "sheet-new",
      type: "line",
      cells: [{ cell: "C1", sourceRef: "Scratch!A1:B1" }],
    })
    recordSheetRemove(journal, "sheet-new")
    recordSetRangeValues(journal, "sheet-1", { 0: { 0: { v: "saved" } } })
    const base = stateWith(journal, "11111111-1111-4111-8111-111111111111")
    const state = { ...base, file: { ...base.file, path: "/tmp/a.xlsx" } }
    const file1 = {
      sessionId: "22222222-2222-4222-8222-222222222222",
      path: "/tmp/a.xlsx",
      sha256: "b",
      sheets: [],
      visuals: [],
    }
    saveWorkbookEdits.mockResolvedValueOnce({ canceled: false, file: file1, formulaCache })
    const ctx: SaveContext = {
      univerRef: { current: null },
      stashViewRestore: () => {},
      lazyWorkbookRef: { current: state } as never,
      setMessage: () => {},
      setPendingEdits: vi.fn(),
      openLazyWorkbook: vi.fn(async () => true),
      adoptSavedSession: vi.fn(),
    }
    await expect(handleSave(ctx, "save")).resolves.toMatchObject({ ok: true })
    // Undo the deletion of the never-saved sheet.
    recordSheetInsert(journal, "sheet-new", "Scratch")
    expect(toSaveEdits(journal)).toEqual([
      expect.objectContaining({ sheetId: "sheet-new", row: 1, column: 0, value: "keep" }),
    ])
    expect(toSaveStructuralOps(journal)).toEqual([
      { sheetId: "sheet-new", kind: "insert-rows", index: 0, count: 1 },
    ])
    expect(toSaveSparklineAdds(journal)).toHaveLength(1)
  })

  it("fails closed without reopening when late structural edits never stop", async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, "sheet-1", { 0: { 0: { v: 1 } } })
    const lazyWorkbookRef = { current: stateWith(journal, "11111111-1111-4111-8111-111111111111") }
    const file1 = { sessionId: "22222222-2222-4222-8222-222222222222", path: "/tmp/a.xlsx", sha256: "b", sheets: [], visuals: [] }
    saveWorkbookEdits.mockImplementation(async () => {
      recordStructuralOp(journal, "sheet-1", { kind: "insert-rows", index: 0, count: 1 })
      return { canceled: false, file: file1, formulaCache }
    })
    const openLazyWorkbook = vi.fn(async () => true)
    const ctx: SaveContext = {
      univerRef: { current: null },
      stashViewRestore: () => {},
      lazyWorkbookRef: lazyWorkbookRef as never,
      setMessage: () => {},
      setPendingEdits: vi.fn(),
      openLazyWorkbook,
      adoptSavedSession: vi.fn(),
    }
    await expect(handleSave(ctx, "save")).resolves.toMatchObject({ ok: false })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
  })
})
