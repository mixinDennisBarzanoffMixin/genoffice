import { afterEach, describe, expect, it, vi } from 'vitest'

import type { WorkbookOperation } from '@genoffice/xlsx-gateway/domain/workbook-dsl'
import { cellKey } from '../src/renderer/formula-closure'
import {
  carryCopyFormulasPlan,
  collectStreamedFormulaPrecedents,
  proposeOperations,
  streamedPinBudgetError,
  type PlanContext,
  type StreamedRefSheet,
} from '../src/renderer/plan-operations'
import { CLOSURE_MAX_CELLS, type LazyWorkbookState } from '../src/renderer/univer-state'
import { activateFormulaClosure, pinStreamedPrecedents } from '../src/renderer/univer-sync'
import { SPILL_KEY } from '../src/renderer/formula-spill-ref'

/// Streaming-mode formula handling: written formulas stay LIVE — the apply
/// path loads & pins their referenced file cells into the engine — within a
/// session budget shared with closure mode. Batches whose references exceed
/// the budget fail closed with alternatives (they would otherwise evaluate
/// against partially loaded data and display silently wrong results).

const sheets: StreamedRefSheet[] = [
  { id: 'd1', name: 'Data', fileExtent: { rows: 20_000, columns: 6 } },
  { id: 'small1', name: 'Small', fileExtent: { rows: 500, columns: 4 } },
  { id: 'new1', name: 'ja' },
]

function collect(
  formula: string,
  hostSheetId: string,
  alreadyPinned?: ReadonlyMap<string, ReadonlyMap<string, unknown>>,
): Map<string, Set<number>> {
  const out = new Map<string, Set<number>>()
  collectStreamedFormulaPrecedents(formula, hostSheetId, sheets, out, alreadyPinned)
  return out
}

const totalOf = (needs: ReadonlyMap<string, ReadonlySet<number>>): number =>
  [...needs.values()].reduce((sum, cells) => sum + cells.size, 0)

describe('collectStreamedFormulaPrecedents', () => {
  it('collects the referenced file-sheet cells', () => {
    const needs = collect('=SUM(Data!A1:A100)', 'new1')
    expect(needs.get('d1')?.size).toBe(100)
    expect(needs.get('d1')?.has(cellKey(0, 0))).toBe(true)
    expect(needs.get('d1')?.has(cellKey(99, 0))).toBe(true)
  })

  it('clamps whole-column refs to the file extent', () => {
    expect(totalOf(collect('=SUM(Small!A:A)', 'new1'))).toBe(500)
    expect(totalOf(collect('=SUM(Small!A2:A99999)', 'new1'))).toBe(499)
  })

  it('resolves unqualified refs against the host sheet', () => {
    const needs = collect('=SUM(A1:B10)', 'd1')
    expect(needs.get('d1')?.size).toBe(20)
  })

  it('skips session-added sheets and already-pinned cells', () => {
    expect(totalOf(collect('=SUM(ja!A1:A50000)', 'd1'))).toBe(0)
    expect(totalOf(collect('=SUM(A1:A50000)', 'new1'))).toBe(0)
    const pinned = new Map([['d1', new Map([['0:0', { v: 1 }]])]])
    const needs = collect('=SUM(Data!A1:A10)', 'new1', pinned)
    expect(needs.get('d1')?.size).toBe(9)
    expect(needs.get('d1')?.has(cellKey(0, 0))).toBe(false)
  })

  it('dedupes overlapping references and resolves quoted qualifiers', () => {
    const spaced: StreamedRefSheet[] = [
      { id: 'd1', name: 'My Data', fileExtent: { rows: 20_000, columns: 6 } },
    ]
    const out = new Map<string, Set<number>>()
    collectStreamedFormulaPrecedents(
      "=SUM('My Data'!A1:A50)+AVERAGE('My Data'!A1:A50)",
      'd1',
      spaced,
      out,
    )
    expect(out.get('d1')?.size).toBe(50)
  })

  it('resolves case-variant sheet qualifiers (Excel refs are case-insensitive)', () => {
    // Skipping a case-variant spelling would bypass the pin AND the budget,
    // letting the formula evaluate against the streamed viewport.
    const cased = collect('=SUM(DATA!A1:A50)', 'new1')
    expect(cased.get('d1')?.size).toBe(50)
    const quotedCased = collect("=SUM('dAtA'!A1:A50)", 'new1')
    expect(quotedCased.get('d1')?.size).toBe(50)
  })

  it('stops materializing keys just past the session budget', () => {
    // 20000×6 = 120k referenced cells — collection must cap out instead of
    // building the full key set (the budget check rejects the batch anyway).
    const needs = collect('=FILTER(Data!A1:F20000,Data!D1:D20000="ja")', 'new1')
    expect(totalOf(needs)).toBeGreaterThan(CLOSURE_MAX_CELLS)
    expect(totalOf(needs)).toBeLessThanOrEqual(CLOSURE_MAX_CELLS + 2)
  })
})

function stateWithPinned(pinnedCount: number): LazyWorkbookState {
  const pinned = new Map<string, { v: number }>()
  for (let index = 0; index < pinnedCount; index += 1) pinned.set(`${index}:0`, { v: index })
  return {
    closure: { status: 'unavailable', pinned: new Map([['d1', pinned]]) },
  } as unknown as LazyWorkbookState
}

describe('streamedPinBudgetError', () => {
  const needsOf = (count: number): Map<string, Set<number>> => {
    const cells = new Set<number>()
    for (let index = 0; index < count; index += 1) cells.add(cellKey(index, 1))
    return new Map([['d1', cells]])
  }

  it('is silent within the budget and for formula-free batches', () => {
    expect(streamedPinBudgetError(stateWithPinned(0), new Map())).toBeNull()
    expect(streamedPinBudgetError(stateWithPinned(0), needsOf(20_000))).toBeNull()
  })

  it('rejects past the budget, counting already-pinned cells', () => {
    const error = streamedPinBudgetError(stateWithPinned(40_000), needsOf(20_000))
    expect(error).toContain('session budget')
    expect(error).toContain('aggregate_range')
    expect(error).toContain('filterColumn')
    expect(streamedPinBudgetError(stateWithPinned(40_000), needsOf(9_000))).toBeNull()
  })
})

describe('carryCopyFormulasPlan', () => {
  const state = {
    file: {
      sheets: [{ id: 'd1', name: 'Data', rowCount: 20_000, columnCount: 26, pivotRanges: [] }],
      visuals: [],
    },
    closure: { status: 'unavailable', pinned: new Map() },
  } as unknown as LazyWorkbookState
  const workbook = {
    getSheets: () => [{ getSheetId: () => 'd1', getSheetName: () => 'Data' }],
  }
  it('carries small sets, pinning the offset references', () => {
    // =SUM(A2:A100) offsets to =SUM(H2:H100). In-block references pin like
    // any other precedent: copied cells are plain journal cells, and
    // eviction would otherwise wipe the ones outside the current window.
    const plan = carryCopyFormulasPlan(
      state,
      workbook,
      'd1',
      'Data',
      new Map([['1:0', '=SUM(A2:A100)']]),
      0,
      7,
    )
    expect(plan.ok).toBe(true)
    if (plan.ok) {
      expect(plan.needs.get('d1')?.size).toBe(99)
      expect(plan.needs.get('d1')?.has(cellKey(1, 7))).toBe(true)
      expect(plan.needs.get('d1')?.has(cellKey(99, 7))).toBe(true)
    }
  })

  it('skips already-pinned cells', () => {
    const pinnedState = {
      ...state,
      closure: { status: 'unavailable', pinned: new Map([['d1', new Map([['1:7', { v: 1 }]])]]) },
    } as unknown as LazyWorkbookState
    const plan = carryCopyFormulasPlan(
      pinnedState,
      workbook,
      'd1',
      'Data',
      new Map([['1:0', '=SUM(A2:A100)']]),
      0,
      7,
    )
    expect(plan.ok).toBe(true)
    if (plan.ok) expect(plan.needs.get('d1')?.size).toBe(98)
  })

  it('refuses when the offset references exceed the session pin budget', () => {
    const plan = carryCopyFormulasPlan(
      state,
      workbook,
      'd1',
      'Data',
      new Map([['0:0', '=SUM($A$1:$Z$20000)']]),
      0,
      7,
    )
    expect(plan.ok).toBe(false)
    if (!plan.ok) expect(plan.reason).toContain('session budget')
  })

  it('refuses quadratic criteria formulas', () => {
    const plan = carryCopyFormulasPlan(
      state,
      workbook,
      'd1',
      'Data',
      new Map([['0:0', '=SUMPRODUCT(1/COUNTIF($A$2:$A$20000,$A$2:$A$20000))']]),
      0,
      7,
    )
    expect(plan.ok).toBe(false)
    if (!plan.ok) expect(plan.reason).toContain('too expensive')
  })
})

describe('proposeOperations: streaming-mode budget rejection (lazy workbook)', () => {
  function streamedState(): LazyWorkbookState {
    return {
      file: {
        sessionId: 'session-1',
        sheets: [{ id: 'd1', name: 'Data', rowCount: 20_000, columnCount: 6, pivotRanges: [] }],
        visuals: [],
      },
      editJournal: {
        cells: new Map(),
        structuralOps: new Map(),
        sheets: { added: new Set(['new1']), removed: new Set() },
        visualAdds: [],
        tableAdds: [],
      },
      loadedRanges: new Map(),
      formulaMode: false,
      flags: { preloadComplete: false },
      filterOrigins: new Map(),
      appliedDvSheets: new Set(),
      closure: { status: 'unavailable', pinned: new Map() },
    } as unknown as LazyWorkbookState
  }

  function lazyContext(state: LazyWorkbookState): PlanContext {
    const worksheets = new Map(
      [
        { id: 'd1', name: 'Data', rows: 20_000, columns: 6 },
        { id: 'new1', name: 'ja', rows: 7000, columns: 6 },
      ].map((sheet) => [
        sheet.id,
        {
          getSheetId: () => sheet.id,
          getSheetName: () => sheet.name,
          getMaxRows: () => sheet.rows,
          getMaxColumns: () => sheet.columns,
          getRange: () => ({ getValue: () => null, getRawValue: () => null }),
        },
      ]),
    )
    const workbook = {
      getActiveSheet: () => worksheets.get('d1'),
      getSheetBySheetId: (id: string) => worksheets.get(id) ?? null,
      getSheets: () => [...worksheets.values()],
    }
    return {
      adapterRef: { current: { getSnapshot: () => ({ revision: 0, sheets: [] }) } },
      univerRef: { current: { univerAPI: { getActiveWorkbook: () => workbook } } },
      lazyWorkbookRef: { current: state },
      lazyPreviewRef: { current: null },
      setPreview: vi.fn(),
      autoApplySafePlan: vi.fn().mockResolvedValue({ ok: true }),
    } as unknown as PlanContext
  }

  function propose(operation: WorkbookOperation) {
    return proposeOperations(lazyContext(streamedState()), [operation], 'test')
  }

  it('rejects set_formula whose refs exceed the pin budget', () => {
    const outcome = propose({
      op: 'set_formula',
      sheetId: 'new1',
      address: 'A2',
      formula: '=FILTER(Data!A2:F20000,Data!D2:D20000="ja")',
    })
    expect(outcome.ok).toBe(false)
    if (!outcome.ok) {
      expect(outcome.error).toContain('session budget')
      expect(outcome.error).toContain('aggregate_range')
    }
  })

  it('rejects "="-strings smuggled in through set_range past the budget', () => {
    const outcome = propose({
      op: 'set_range',
      sheetId: 'new1',
      start: 'A2',
      values: [['=SUM(Data!A1:F20000)']],
    })
    expect(outcome.ok).toBe(false)
    if (!outcome.ok) expect(outcome.error).toContain('session budget')
  })
})

describe('stored spills in streamed closure and precedent pinning', () => {
  afterEach(() => {
    delete (globalThis as { window?: unknown }).window
  })

  const meta = (id: string, name: string, rowCount = 20_000) => ({
    id,
    name,
    rowCount,
    columnCount: 10,
    tables: [],
    pivotTables: [],
    freeze: null,
    columnWidths: [],
  })

  function makeState(
    cells?: Map<string, Map<string, { hasValue?: boolean; value?: unknown; formula?: string }>>,
  ): LazyWorkbookState {
    return {
      formulaMode: false,
      file: {
        sessionId: 'session-1',
        styles: [],
        sheets: [meta('sheet-1', 'Sheet 1')],
      },
      editJournal: {
        structuralOps: new Map(),
        cells: cells ? cells : new Map(),
        bulkConstantFills: new Map(),
      },
      closure: { status: 'idle', pinned: new Map() },
      formulaText: new Map(),
      sharedFormulaGroups: new Map(),
      cachedFormulaValues: new Map(),
      rowColStyleKeys: new Map(),
      hiddenFileRows: new Map(),
      hiddenRowsCoveredThrough: new Map(),
      recalc: { overlay: new Map() },
    } as unknown as LazyWorkbookState
  }

  function makeWorksheet(id: string) {
    const grid = new Map<string, Record<string, unknown>>()
    const apply = (startRow: number, startCol: number, values: unknown) => {
      if (Array.isArray(values)) {
        for (let r = 0; r < values.length; r += 1) {
          const line = values[r] as Record<string, unknown>[]
          for (let c = 0; c < line.length; c += 1) {
            const cell = line[c]
            if (cell && Object.keys(cell).length > 0) {
              grid.set(`${startRow + r}:${startCol + c}`, {
                ...grid.get(`${startRow + r}:${startCol + c}`),
                ...cell,
              })
            } else {
              grid.set(`${startRow + r}:${startCol + c}`, {})
            }
          }
        }
        return
      }
      const sparse = values as Record<number, Record<number, Record<string, unknown>>>
      for (const [r, row] of Object.entries(sparse)) {
        for (const [c, cell] of Object.entries(row)) {
          grid.set(`${Number(r)}:${Number(c)}`, {
            ...grid.get(`${Number(r)}:${Number(c)}`),
            ...cell,
          })
        }
      }
    }
    const worksheet = {
      getSheetId: () => id,
      getSheet: () => ({
        getSheetId: () => id,
        getUnitId: () => 'unit-1',
        getCellRaw: (row: number, col: number) => grid.get(`${row}:${col}`),
      }),
      getRange: (row: number, col: number) => ({
        setValues: (values: unknown) => apply(row, col, values),
      }),
    }
    const runtime = {
      univerAPI: {
        getActiveWorkbook: () => ({
          getActiveSheet: () => worksheet,
          getSheetBySheetId: (target: string) => (target === id ? worksheet : null),
        }),
      },
    }
    return { grid, runtime }
  }

  function rangeReply(
    cells: { row: number; column: number; formula?: string; arrayRef?: string; value?: unknown }[],
  ) {
    return {
      cells,
      rows: [],
      merges: [],
      hyperlinks: [],
      conditionalRules: [],
      dataValidations: [],
      autoFilter: null,
      sheetProtection: null,
      indexedThroughRow: 20_000,
      indexingComplete: true,
    }
  }

  it('activateFormulaClosure pins spilled cells without overwriting an overlapping live formula', async () => {
    // A1=SEQUENCE(3) (A1:A3), C1=SEQUENCE(3) (C1:C3), B2=1+1 sits inside the spill bounding box A2:C3.
    const allCells = [
      { row: 0, column: 0, formula: 'SEQUENCE(3)', arrayRef: 'A1:A3', value: 1 },
      { row: 1, column: 0, value: 2 },
      { row: 2, column: 0, value: 3 },
      { row: 1, column: 1, formula: '1+1', value: 2 },
      { row: 0, column: 2, formula: 'SEQUENCE(3)', arrayRef: 'C1:C3', value: 1 },
      { row: 1, column: 2, value: 2 },
      { row: 2, column: 2, value: 3 },
    ]
    ;(globalThis as { window?: unknown }).window = {
      desktopApi: {
        readWorkbookFormulas: async () => ({
          truncated: false,
          indexingComplete: true,
          cells: [
            { row: 0, column: 0, formula: 'SEQUENCE(3)' },
            { row: 1, column: 1, formula: '1+1' },
            { row: 0, column: 2, formula: 'SEQUENCE(3)' },
          ],
          sharedGroups: [],
        }),
        readWorkbookRange: async ({ range }: { range: { startRow: number; endRow: number; startColumn: number; endColumn: number } }) =>
          rangeReply(
            allCells.filter(
              (cell) =>
                cell.row >= range.startRow &&
                cell.row <= range.endRow &&
                cell.column >= range.startColumn &&
                cell.column <= range.endColumn,
            ),
          ),
      },
    }
    const state = makeState()
    const { grid, runtime } = makeWorksheet('sheet-1')

    await activateFormulaClosure(runtime as never, { current: state }, () => undefined)

    expect(state.closure.status).toBe('active')
    const pinned = state.closure.pinned.get('sheet-1')
    expect(pinned?.get('1:0')).toEqual({ v: 2 })
    expect(pinned?.get('2:0')).toEqual({ v: 3 })
    expect(pinned?.get('1:2')).toEqual({ v: 2 })
    expect(pinned?.get('2:2')).toEqual({ v: 3 })
    expect(pinned?.get('1:1')).toEqual({ f: '1+1', v: 2 })
    // B2's live formula in the grid must stay intact after the spill band installs.
    expect(grid.get('1:1')?.f).toBe('1+1')
  })

  it('activateFormulaClosure accepts a stored spill already counted in closure and gives up past budget', async () => {
    const state = makeState()
    const { runtime } = makeWorksheet('sheet-1')
    // Pre-pin cells so remaining budget is 0; D1=SUM(A1:A3) already counts A1:A3 in closure.
    const prePinned = new Map<string, { v: number }>()
    for (let i = 0; i < CLOSURE_MAX_CELLS - 4; i += 1) prePinned.set(`${i + 10}:0`, { v: 0 })
    state.closure.pinned.set('sheet-1', prePinned)
    const allCells = [
      { row: 0, column: 0, formula: 'SEQUENCE(3)', arrayRef: 'A1:A3', value: 1 },
      { row: 1, column: 0, value: 2 },
      { row: 2, column: 0, value: 3 },
      { row: 0, column: 3, formula: 'SUM(A1:A3)', value: 6 },
    ]
    ;(globalThis as { window?: unknown }).window = {
      desktopApi: {
        readWorkbookFormulas: async () => ({
          truncated: false,
          indexingComplete: true,
          cells: [
            { row: 0, column: 0, formula: 'SEQUENCE(3)' },
            { row: 0, column: 3, formula: 'SUM(A1:A3)' },
          ],
          sharedGroups: [],
        }),
        readWorkbookRange: async () => rangeReply(allCells),
      },
    }

    await activateFormulaClosure(runtime as never, { current: state }, () => undefined)
    expect(state.closure.status).toBe('active')

    // Now test a stored spill whose extra cells genuinely exceed CLOSURE_MAX_CELLS.
    const overState = makeState()
    ;(globalThis as { window?: unknown }).window = {
      desktopApi: {
        readWorkbookFormulas: async () => ({
          truncated: false,
          indexingComplete: true,
          cells: [{ row: 0, column: 0, formula: 'SEQUENCE(60000)' }],
          sharedGroups: [],
        }),
        readWorkbookRange: async () =>
          rangeReply([
            { row: 0, column: 0, formula: 'SEQUENCE(60000)', arrayRef: 'A1:A60000', value: 1 },
          ]),
      },
    }
    await activateFormulaClosure(runtime as never, { current: overState }, () => undefined)
    expect(overState.closure.status).toBe('unavailable')
  })

  it('pinStreamedPrecedents pins spilled cells, fails closed past budget, and skips journaled anchors', async () => {
    const allCells = [
      { row: 9999, column: 0, formula: 'SEQUENCE(3)', arrayRef: 'A10000:A10002', value: 1 },
      { row: 10000, column: 0, value: 2 },
      { row: 10001, column: 0, value: 3 },
    ]
    ;(globalThis as { window?: unknown }).window = {
      desktopApi: {
        readWorkbookRange: async ({ range }: { range: { startRow: number; endRow: number } }) =>
          rangeReply(
            allCells.filter((cell) => cell.row >= range.startRow && cell.row <= range.endRow),
          ),
      },
    }
    const state = makeState()
    const { grid, runtime } = makeWorksheet('sheet-1')
    const needs = new Map([['sheet-1', new Set([cellKey(9999, 0)])]])

    const ok = await pinStreamedPrecedents(runtime as never, { current: state }, needs)

    expect(ok).toBe(true)
    expect(state.closure.pinned.get('sheet-1')?.get('10000:0')).toEqual({ v: 2 })
    expect(state.closure.pinned.get('sheet-1')?.get('10001:0')).toEqual({ v: 3 })
    expect((grid.get('9999:0')?.custom as Record<string, unknown>)?.[SPILL_KEY]).toEqual([2, 0, 1])

    // Failure path: journaled anchor must not have its edit clobbered or regain custom.spill.
    const journaled = new Map([['sheet-1', new Map([['9999:0', { hasValue: true, value: 99 }]])]])
    const jState = makeState(journaled)
    const { grid: jGrid, runtime: jRuntime } = makeWorksheet('sheet-1')
    jGrid.set('9999:0', { v: 99 })
    expect(await pinStreamedPrecedents(jRuntime as never, { current: jState }, needs)).toBe(true)
    expect(jGrid.get('9999:0')?.custom).not.toHaveProperty('spill')
    expect(jState.closure.pinned.get('sheet-1')?.has('9999:0')).toBe(false)

    // Failure path: spill exceeding remaining budget fails closed without patching.
    const bState = makeState()
    const full = new Map<string, { v: number }>()
    for (let i = 0; i < CLOSURE_MAX_CELLS - 1; i += 1) full.set(`${i}:1`, { v: 0 })
    bState.closure.pinned.set('sheet-1', full)
    const { grid: bGrid, runtime: bRuntime } = makeWorksheet('sheet-1')
    expect(await pinStreamedPrecedents(bRuntime as never, { current: bState }, needs)).toBe(false)
    expect(bGrid.size).toBe(0)
  })
})
